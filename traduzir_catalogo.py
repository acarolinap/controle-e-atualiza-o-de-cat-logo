"""Traduz (chinês -> português) os nomes de produto do catálogo que ainda não têm
nome_pt, usando a API gratuita do DeepL.

Por que existe: o fase4_atualizacao.py já traduz os itens de CADA atualização nova,
mas o catálogo BASE (carregado pela Fase 2c, antes de existir a Fase 4) ficou com
~700 SKUs sem nome_pt. Este script varre catalogo_produtos inteiro, não só uma
atualização, e preenche só o que está vazio - nunca sobrescreve um nome_pt que já
existe (mesma regra do Fase 4).

Uso:
  python traduzir_catalogo.py                 (simulação: só gera/atualiza o CSV
                                                 e mostra o resumo, não grava no banco)
  python traduzir_catalogo.py --aplicar        (grava no banco os nomes já traduzidos
                                                 e sem pendência de revisão)
  python traduzir_catalogo.py --aplicar --incluir-revisar
                                                (grava também os marcados 'revisar':
                                                 use só depois de olhar o CSV)

Memória: traducoes_pt.csv (mesmo arquivo que o fase4_atualizacao.py usa e alimenta).
Chave por SKU; se um SKU não estiver na memória, busca por nome_cn (nomes de produto
chinês costumam repetir entre SKUs variantes, ex. cores diferentes do mesmo modelo).
Um nome encontrado na memória NUNCA é traduzido de novo nem reenviado à API.

Pré-requisito: DEEPL_API_KEY no .env (chave termina em ':fx' no plano gratuito).
Instalar antes: pip install deepl python-dotenv psycopg2-binary

Relatório: saida_traducoes/<data>/relatorio.csv
"""
import argparse
import csv
import os
import re
import unicodedata
from datetime import datetime
from pathlib import Path

from dotenv import load_dotenv

load_dotenv()

DB_CONFIG = {
    "dbname": os.getenv("DB_NAME", "lukton_catalog"),
    "user": os.getenv("DB_USER", "admin"),
    "password": os.getenv("DB_PASSWORD", "admin"),
    "host": os.getenv("DB_HOST", "localhost"),
    "port": os.getenv("DB_PORT", "5432"),
}

MEMORIA_CSV = "traducoes_pt.csv"             # mesma memória do fase4_atualizacao.py
PASTA_SAIDA = "saida_traducoes"
LOTE_DEEPL = 50                              # a API aceita várias "text=" por request

CJK_RE = re.compile(r"[\u2e80-\u9fff\uf900-\ufaff\uff00-\uffef]")


# ------------------------------------------------------------------- memória
def ler_memoria(caminho):
    """-> ({sku: linha}, {nome_cn: linha}). As duas vistas apontam pro mesmo dict."""
    por_sku, por_nome_cn = {}, {}
    p = Path(caminho)
    if not p.exists():
        return por_sku, por_nome_cn
    with open(p, newline="", encoding="utf-8-sig") as f:
        for linha in csv.DictReader(f, delimiter=";"):
            if linha.get("sku"):
                por_sku[linha["sku"].strip().upper()] = linha
            if linha.get("nome_cn"):
                por_nome_cn.setdefault(linha["nome_cn"].strip(), linha)
    return por_sku, por_nome_cn


def gravar_memoria(caminho, por_sku):
    linhas = sorted(por_sku.values(), key=lambda l: l.get("sku", ""))
    with open(caminho, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=["sku", "nome_cn", "nome_pt", "origem", "revisar"], delimiter=";")
        w.writeheader()
        for l in linhas:
            w.writerow({k: l.get(k, "") for k in w.fieldnames})


# ------------------------------------------------------------------- banco
def buscar_pendentes():
    """SKUs de catalogo_produtos com nome_cn preenchido e nome_pt vazio."""
    import psycopg2
    from psycopg2.extras import RealDictCursor
    conn = psycopg2.connect(**DB_CONFIG)
    try:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            cur.execute("""
                SELECT sku, nome_cn FROM catalogo_produtos
                WHERE (nome_pt IS NULL OR nome_pt = '')
                  AND nome_cn IS NOT NULL AND nome_cn <> ''
                ORDER BY sku
            """)
            return cur.fetchall()
    finally:
        conn.close()


def fazer_backup_e_gravar(traducoes):
    """traducoes: [(sku, nome_pt), ...]. Faz backup de catalogo_produtos antes de
    gravar, e só grava onde nome_pt ainda está vazio (nunca sobrescreve)."""
    import psycopg2
    from psycopg2.extras import execute_values
    conn = psycopg2.connect(**DB_CONFIG)
    rotulo = datetime.now().strftime("%Y_%m_%d_%H%M%S")
    tabela_bkp = f"catalogo_produtos_bkp_{rotulo}"
    try:
        with conn.cursor() as cur:
            cur.execute(f"CREATE TABLE {tabela_bkp} AS SELECT * FROM catalogo_produtos")
            execute_values(cur, """
                UPDATE catalogo_produtos AS p SET nome_pt = dados.nome_pt
                FROM (VALUES %s) AS dados(sku, nome_pt)
                WHERE p.sku = dados.sku AND (p.nome_pt IS NULL OR p.nome_pt = '')
            """, traducoes)
            atualizados = cur.rowcount
        conn.commit()
        return tabela_bkp, atualizados
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


# ------------------------------------------------------------------- DeepL
def traduzir_lote_deepl(textos, chave):
    """[texto_zh, ...] -> [texto_pt, ...], na mesma ordem. Uma chamada por lote."""
    import deepl
    endpoint = "https://api-free.deepl.com" if chave.endswith(":fx") else "https://api.deepl.com"
    tradutor = deepl.Translator(chave, server_url=endpoint)
    resultados = tradutor.translate_text(
        textos, source_lang="ZH", target_lang="PT-BR",
        formality="less",  # catálogo de produto: tom direto, não formal
    )
    return [r.text for r in resultados]


def precisa_revisar(nome_cn, nome_pt):
    """Heurística: sinaliza quando a tradução provavelmente não presta sozinha."""
    if not nome_pt or not nome_pt.strip():
        return True, "tradução vazia"
    if CJK_RE.search(nome_pt):
        return True, "ainda tem caractere chinês no resultado"
    if unicodedata.normalize("NFKD", nome_pt).strip().lower() == \
            unicodedata.normalize("NFKD", nome_cn).strip().lower():
        return True, "DeepL devolveu igual ao original (não traduziu)"
    if len(nome_pt.strip()) <= 2:
        return True, "resultado suspeito (muito curto)"
    if re.fullmatch(r"[A-Za-z0-9/\-. ]+", nome_pt.strip()):
        return True, "resultado só com letras/números (pode ser código de modelo, não nome)"
    return False, ""


# ------------------------------------------------------------------- relatório
def salvar_relatorio(caminho, linhas):
    Path(caminho).parent.mkdir(parents=True, exist_ok=True)
    with open(caminho, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["sku", "nome_cn", "nome_pt", "origem", "revisar", "motivo_revisao"])
        w.writerows(linhas)


def main():
    ap = argparse.ArgumentParser(description="Traduz o catálogo completo (zh -> pt) via DeepL.")
    ap.add_argument("--aplicar", action="store_true", help="grava no banco (padrão: só simula)")
    ap.add_argument("--incluir-revisar", action="store_true",
                     help="com --aplicar, grava também os marcados 'revisar' (não recomendado sem conferir)")
    ap.add_argument("--memoria", default=MEMORIA_CSV)
    a = ap.parse_args()

    chave = os.getenv("DEEPL_API_KEY")
    if not chave:
        raise SystemExit("DEEPL_API_KEY não encontrada no .env. Veja o cabeçalho deste arquivo.")

    por_sku, por_nome_cn = ler_memoria(a.memoria)
    pendentes = buscar_pendentes()
    print(f"SKUs sem nome em português no banco: {len(pendentes)}")

    resolvidos, a_traduzir = [], []
    for p in pendentes:
        sku, nome_cn = p["sku"].strip().upper(), p["nome_cn"].strip()
        achado = por_sku.get(sku) or por_nome_cn.get(nome_cn)
        if achado and achado.get("nome_pt"):
            resolvidos.append((sku, nome_cn, achado["nome_pt"], "memória", achado.get("revisar") == "sim", ""))
        else:
            a_traduzir.append((sku, nome_cn))
    print(f"Já resolvidos pela memória ({a.memoria}): {len(resolvidos)}")
    print(f"Precisam ir pro DeepL: {len(a_traduzir)}")

    traduzidos = []
    for i in range(0, len(a_traduzir), LOTE_DEEPL):
        lote = a_traduzir[i:i + LOTE_DEEPL]
        print(f"  traduzindo {i + 1}-{i + len(lote)} de {len(a_traduzir)}...")
        textos = [nome_cn for _, nome_cn in lote]
        traduzidos_lote = traduzir_lote_deepl(textos, chave)
        for (sku, nome_cn), nome_pt in zip(lote, traduzidos_lote):
            revisar, motivo = precisa_revisar(nome_cn, nome_pt)
            traduzidos.append((sku, nome_cn, nome_pt, "deepl", revisar, motivo))

    todos = resolvidos + traduzidos
    # atualiza a memória (novas traduções entram; as que já vieram da memória ficam como estavam)
    for sku, nome_cn, nome_pt, origem, revisar, _ in traduzidos:
        por_sku[sku] = {"sku": sku, "nome_cn": nome_cn, "nome_pt": nome_pt,
                         "origem": origem, "revisar": "sim" if revisar else ""}
    gravar_memoria(a.memoria, por_sku)

    rotulo = datetime.now().strftime("%Y-%m-%d_%H%M%S")
    caminho_relatorio = Path(PASTA_SAIDA) / rotulo / "relatorio.csv"
    salvar_relatorio(caminho_relatorio, [(s, c, p, o, "sim" if r else "", m) for s, c, p, o, r, m in todos])

    n_revisar = sum(1 for *_, r, _ in todos if r)
    print(f"\nTotal traduzido: {len(todos)} | marcados para revisar: {n_revisar}")
    print(f"Relatório: {caminho_relatorio}")
    print(f"Memória atualizada: {a.memoria}")

    if not a.aplicar:
        print("\nSimulação: nada foi gravado no banco. Confira o relatório e rode de novo com --aplicar.")
        return

    prontos = [(s, p) for s, c, p, o, r, m in todos if a.incluir_revisar or not r]
    ignorados = len(todos) - len(prontos)
    if ignorados:
        print(f"{ignorados} itens marcados 'revisar' NÃO serão gravados (use --incluir-revisar para forçar).")
    if not prontos:
        print("Nada a gravar.")
        return

    tabela_bkp, atualizados = fazer_backup_e_gravar(prontos)
    print(f"\nGRAVADO: {atualizados} nomes em português gravados em catalogo_produtos.")
    print(f"Backup antes da gravação: {tabela_bkp}")
    print(f"Para desfazer: UPDATE catalogo_produtos p SET nome_pt = b.nome_pt "
          f"FROM {tabela_bkp} b WHERE p.sku = b.sku;")


if __name__ == "__main__":
    main()