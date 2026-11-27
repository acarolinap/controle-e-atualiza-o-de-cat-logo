"""Fase 4b - Preenche o nome em português dos cards do banco que ainda estão sem nome.

A Fase 3 usa COALESCE(catalogo_produtos.nome_pt, catalogo_cards.nome_pt). Os cards que vêm só
do catálogo em mandarim não têm nome em português em nenhuma das duas. Esta fase resolve isso
com a MESMA memória da Fase 4 (traducoes_pt.csv): SKU -> nome chinês -> outro card do banco com
o mesmo nome chinês -> API (opcional) -> pendência. Traduz-se cada nome chinês uma vez só.

Uso:
  python fase4b_nomes_base.py                 # simulação: relatório + pendencias_nomes.csv
  python fase4b_nomes_base.py --aplicar       # backup de catalogo_cards + grava nome_pt
  python fase4b_nomes_base.py --traduzir-api  # tenta a API para o que a memória não cobre

Fluxo das pendências: abra saida_atualizacoes/nomes_base/pendencias_nomes.csv (ordenado pelos
nomes que mais se repetem), preencha a coluna nome_pt e rode de novo; o que você preencheu vai
para a memória traducoes_pt.csv e vale também para as próximas atualizações.
Nunca sobrescreve nome que já existe em catalogo_cards ou catalogo_produtos.
"""
import argparse
import csv
import re
from collections import Counter
from datetime import datetime
from pathlib import Path

import fase4_atualizacao as f4

SQL_SEM_NOME = """
    SELECT c.pagina, c.posicao, c.sku, c.nome_cn, c.imagem,
           COALESCE(NULLIF(p.nome_pt, ''), NULLIF(c.nome_pt, '')) AS nome_pt
    FROM catalogo_cards c LEFT JOIN catalogo_produtos p ON p.sku = c.sku
    ORDER BY c.pagina, c.posicao
"""


def montar_itens(linhas):
    """linhas: dicts com pagina, posicao, sku, nome_cn, imagem, nome_pt (já com o COALESCE).
    Retorna (itens_sem_nome, referencia_com_nome)."""
    itens, ref = [], []
    for r in linhas:
        if r.get("nome_pt"):
            ref.append({"sku": r["sku"], "nome_cn": r["nome_cn"], "nome_pt": r["nome_pt"]})
        else:
            itens.append({"pagina": r["pagina"], "posicao": r["posicao"], "sku": (r["sku"] or "").upper() or None,
                          "nome_cn": r["nome_cn"], "nome_pt": None, "imagem": r["imagem"], "avisos": []})
    return itens, ref


def salvar_pendencias(caminho, pendentes):
    cont = Counter(u["nome_cn"] or u["sku"] for u in pendentes)
    exemplo = {}
    for u in pendentes:
        exemplo.setdefault(u["nome_cn"] or u["sku"], u)
    Path(caminho).parent.mkdir(parents=True, exist_ok=True)
    with open(caminho, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["chave", "nome_pt", "qtd_cards", "sku_exemplo", "nome_cn", "foto"])
        for chave, q in cont.most_common():
            u = exemplo[chave]
            w.writerow([chave, "", q, u["sku"], u["nome_cn"] or "(só na foto)", u["imagem"] or ""])
    return len(cont)


def main():
    ap = argparse.ArgumentParser(description="Preenche nome em português dos cards sem nome.")
    ap.add_argument("--aplicar", action="store_true")
    ap.add_argument("--traducoes", default="traducoes_pt.csv")
    ap.add_argument("--traduzir-api", action="store_true")
    ap.add_argument("--saida", default="saida_atualizacoes/nomes_base")
    a = ap.parse_args()

    import psycopg2
    from psycopg2.extras import RealDictCursor
    conn = psycopg2.connect(**f4.DB_CONFIG)
    pasta = Path(a.saida)
    try:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            cur.execute(SQL_SEM_NOME)
            linhas = cur.fetchall()
        itens, ref = montar_itens(linhas)
        print(f"{len(linhas)} cards no banco | {len(itens)} sem nome em português")

        arq_pend = pasta / "pendencias_nomes.csv"
        preenchidas = f4.ler_traducoes(arq_pend)
        if preenchidas:
            f4.salvar_traducoes(a.traducoes, {k: (v, "manual") for k, v in preenchidas.items()})
        pendentes, da_api = f4.resolver_nomes(itens, ref, f4.ler_traducoes(a.traducoes),
                                              f4.traduzir_api if a.traduzir_api else None)
        if da_api:
            f4.salvar_traducoes(a.traducoes, da_api)
        resolvidos = [u for u in itens if u["nome_pt"]]
        print("Resolvidos: " + (", ".join(f"{k}: {v}" for k, v in
                                          Counter(u["nome_origem"] for u in resolvidos).items()) or "nenhum")
              + f" | pendentes: {len(pendentes)} cards")
        if pendentes:
            n = salvar_pendencias(arq_pend, pendentes)
            print(f"  {n} nomes distintos para traduzir -> {arq_pend}")
        sem_sku = [u for u in itens if not u["sku"]]
        if sem_sku:
            print("  cards sem SKU (não resolvidos): " + ", ".join(f"pág {u['pagina']}#{u['posicao']}" for u in sem_sku))
        with open(pasta / "relatorio_nomes.csv", "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f, delimiter=";")
            w.writerow(["pagina", "posicao", "sku", "nome_cn", "nome_pt", "origem"])
            for u in resolvidos:
                w.writerow([u["pagina"], u["posicao"], u["sku"], u["nome_cn"] or "", u["nome_pt"], u["nome_origem"]])
        if not a.aplicar:
            print(f"\nSIMULAÇÃO: nada gravado. Relatório: {pasta / 'relatorio_nomes.csv'}")
            return
        if not resolvidos:
            print("Nada a gravar.")
            return
        from psycopg2 import sql
        sufixo = datetime.now().strftime("%Y%m%d_%H%M%S")
        with conn.cursor() as cur:
            bkp = f"catalogo_cards_bkp_nomes_{sufixo}"
            cur.execute(sql.SQL("CREATE TABLE {} AS SELECT * FROM catalogo_cards").format(sql.Identifier(bkp)))
            cur.executemany("UPDATE catalogo_cards SET nome_pt = %s WHERE pagina = %s AND posicao = %s "
                            "AND COALESCE(nome_pt, '') = ''",
                            [(u["nome_pt"], u["pagina"], u["posicao"]) for u in resolvidos])
        conn.commit()
        print(f"\nGRAVADO: nome_pt em {len(resolvidos)} cards. Backup: {bkp}")
    except Exception as erro:
        conn.rollback()
        print(f"Erro (nada foi gravado): {erro}")
        raise SystemExit(1)
    finally:
        conn.close()


if __name__ == "__main__":
    main()