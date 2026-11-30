"""Traduz (chinês -> português) os nomes de produto do catálogo que ainda não têm
nome_pt, usando a API gratuita do DeepL.

Por que existe: o fase4_atualizacao.py já traduz os itens de CADA atualização nova,
mas o catálogo BASE (carregado pela Fase 2c, antes de existir a Fase 4) ficou com
~700 SKUs sem nome_pt. Este script varre catalogo_produtos inteiro, não só uma
atualização, e preenche só o que está vazio - nunca sobrescreve um nome_pt que já
existe (mesma regra do Fase 4).

Também suporta extrair e traduzir nomes em chinês de planilhas de NOVIDADES
(--planilha) para alimentar a memória traducoes_pt.csv usada pelo gerar_novidades.py.

Uso:
  python traduzir_catalogo.py                 (simulação: só gera/atualiza o CSV
                                                 e mostra o resumo, não grava no banco)
  python traduzir_catalogo.py --aplicar        (grava no banco os nomes já traduzidos
                                                 e sem pendência de revisão)
  python traduzir_catalogo.py --aplicar --incluir-revisar
                                                (grava também os marcados 'revisar':
                                                 use só depois de olhar o CSV)
  python traduzir_catalogo.py --planilha "caminho\planilha.xlsx"
                                                (lê nomes em chinês de uma planilha de
                                                 novidades, traduz novos e atualiza traducoes_pt.csv)

Memória: traducoes_pt.csv (mesmo arquivo que o fase4_atualizacao.py usa e alimenta).
Chave por SKU; se um SKU não estiver na memória, busca por nome_cn (nomes de produto
chinês costumam repetir entre SKUs variantes, ex. cores diferentes do mesmo modelo).
Um nome encontrado na memória NUNCA é traduzido de novo nem reenviado à API.

Pré-requisito: DEEPL_API_KEY no .env (chave termina em ':fx' no plano gratuito).
Instalar antes: pip install deepl python-dotenv psycopg2-binary

Relatório: saida_traducoes/<data>/relatorio.csv (ou relatorio_novidades.csv com --planilha)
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

ALIASES_NOVIDADES = {
    "codigo":  {"codigo", "sku", "modelo", "ref", "referencia"},
    "codigo2": {"codigo2", "codigo_2", "cod_fornecedor", "lfj", "codigo_lfj", "sku2"},
    "nome_cn": {"nome_cn", "nome_chines", "nome_zh", "chines", "nome", "品名", "中文品名"},
    "nome_pt": {"nome_pt", "nome_portugues", "portugues"},
}

STATUS_NOVIDADES_RE = re.compile(r"(?<![A-Za-z])(Desmontado|montado)(?![A-Za-z])|散装|包好", re.I)
SKU_FIM_NOVIDADES_RE = re.compile(r"/?\s*[A-Za-z]{1,6}\d{0,5}(?:-[A-Za-z0-9]{1,8})+\s*$")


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


# ------------------------------------------------------------------- novidades (planilha)
def _chave_nov(txt):
    t = unicodedata.normalize("NFKD", str(txt or "")).encode("ascii", "ignore").decode()
    return re.sub(r"[^a-z0-9]+", "_", t.lower()).strip("_")


def _celula_nov(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def limpar_nome_cn_novidades(nome_cn):
    """Remove status e código/SKU colados no fim do nome em chinês."""
    t = STATUS_NOVIDADES_RE.sub(" ", str(nome_cn or ""))
    t = SKU_FIM_NOVIDADES_RE.sub("", t.strip())
    t = re.sub(r"\s*/\s*$", "", re.sub(r"^\s*/\s*", "", t))
    return re.sub(r"\s+", " ", t).strip()


def ler_planilha_novidades(caminho_planilha):
    """Lê itens de uma planilha (.xlsx, .xlsm ou .csv) para extrair nomes em chinês."""
    caminho = Path(caminho_planilha)
    if not caminho.is_file():
        raise SystemExit(f"Planilha não encontrada: {caminho}")

    if caminho.suffix.lower() == ".csv":
        with open(caminho, newline="", encoding="utf-8-sig") as f:
            amostra = f.read(4096)
            f.seek(0)
            delim = ";" if amostra.count(";") > amostra.count(",") else ","
            linhas = [list(r) for r in csv.reader(f, delimiter=delim)]
    else:
        import openpyxl
        wb = openpyxl.load_workbook(caminho, data_only=True)
        ws = wb.active
        linhas = [list(r) for r in ws.iter_rows(values_only=True)]
        wb.close()

    linhas = [l for l in linhas if any(c is not None and str(c).strip() != "" for c in l)]
    if not linhas:
        return []

    cabecalho = [_chave_nov(c) for c in linhas[0]]
    colunas = {}
    for campo, nomes in ALIASES_NOVIDADES.items():
        for i, h in enumerate(cabecalho):
            if h in nomes or any(n in h for n in nomes):
                colunas[campo] = i
                break

    itens = []
    for l in linhas[1:]:
        primeiro = _celula_nov(l[0]) if l else ""
        if primeiro in ("合计", "总计") or primeiro.lower() == "total":
            continue
        item = {
            campo: (_celula_nov(l[idx]) if idx is not None and idx < len(l) else "")
            for campo, idx in colunas.items()
        }
        item.setdefault("codigo", "")
        item.setdefault("codigo2", "")
        item.setdefault("nome_cn", "")
        item.setdefault("nome_pt", "")
        if item["codigo"] or item["nome_cn"]:
            itens.append(item)
    return itens


def traduzir_planilha_novidades(caminho_planilha, memoria_csv, pasta_saida=PASTA_SAIDA, simular=False):
    """Extrai nomes em chinês da planilha de novidades, traduz os novos e grava na memória."""
    itens = ler_planilha_novidades(caminho_planilha)
    por_sku, por_nome_cn = ler_memoria(memoria_csv)

    resolvidos = 0
    a_traduzir = []
    registros_rel = []

    for it in itens:
        sku = (it["codigo"] or it["codigo2"]).strip().upper()
        nome_cn_bruto = it["nome_cn"].strip()
        nome_cn_limpo = limpar_nome_cn_novidades(nome_cn_bruto) or nome_cn_bruto

        if it["nome_pt"]:
            resolvidos += 1
            registros_rel.append((sku, nome_cn_bruto, it["nome_pt"], "planilha", "", ""))
            continue

        if not nome_cn_limpo:
            registros_rel.append((sku, nome_cn_bruto, "", "", "sim", "sem nome em chinês"))
            continue

        achado = por_sku.get(sku) or por_nome_cn.get(nome_cn_bruto) or por_nome_cn.get(nome_cn_limpo)
        if achado and achado.get("nome_pt"):
            resolvidos += 1
            rev_sim = achado.get("revisar") == "sim"
            registros_rel.append((sku, nome_cn_bruto, achado["nome_pt"], "memória", "sim" if rev_sim else "", ""))
        else:
            a_traduzir.append((sku, nome_cn_bruto, nome_cn_limpo))

    unicos_cn = list(dict.fromkeys(limpo for _, _, limpo in a_traduzir))
    print(f"Planilha novidades: {len(itens)} itens | Resolvidos: {resolvidos} | Novos para DeepL: {len(unicos_cn)}")

    if simular:
        print("Simulação: nada foi enviado ao DeepL nem gravado na memória.")
        return

    chave = os.getenv("DEEPL_API_KEY")
    if unicos_cn and not chave:
        raise SystemExit("DEEPL_API_KEY não encontrada no .env. Veja o cabeçalho deste arquivo.")

    traduzidos_por_cn = {}
    for i in range(0, len(unicos_cn), LOTE_DEEPL):
        lote = unicos_cn[i:i + LOTE_DEEPL]
        print(f"  traduzindo {i + 1}-{i + len(lote)} de {len(unicos_cn)}...")
        for cn_limpo, pt in zip(lote, traduzir_lote_deepl(lote, chave)):
            traduzidos_por_cn[cn_limpo] = pt.strip()

    for sku, nome_cn_bruto, nome_cn_limpo in a_traduzir:
        pt = traduzidos_por_cn.get(nome_cn_limpo, "")
        revisar, motivo = precisa_revisar(nome_cn_limpo, pt)
        flag_rev = "sim" if revisar else ""
        chave_mem = sku or f"CN_{abs(hash(nome_cn_limpo))}"
        por_sku[chave_mem] = {
            "sku": sku,
            "nome_cn": nome_cn_limpo,
            "nome_pt": pt,
            "origem": "deepl-novidades",
            "revisar": flag_rev,
        }
        por_nome_cn.setdefault(nome_cn_limpo, por_sku[chave_mem])
        registros_rel.append((sku, nome_cn_bruto, pt, "deepl-novidades", flag_rev, motivo))

    gravar_memoria(memoria_csv, por_sku)

    rotulo = datetime.now().strftime("%Y-%m-%d_%H%M%S")
    caminho_relatorio = Path(pasta_saida) / rotulo / "relatorio_novidades.csv"
    salvar_relatorio(caminho_relatorio, registros_rel)
    print(f"Relatório: {caminho_relatorio}")
    print(f"Memória atualizada: {memoria_csv}")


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
    ap.add_argument("--planilha", help="extrai e traduz nomes em chinês de uma planilha de novidades")
    ap.add_argument("--simular", action="store_true", help="com --planilha, só conta sem traduzir nem gravar")
    ap.add_argument("--pasta-saida", default=PASTA_SAIDA, help="pasta base de saída dos relatórios")
    a = ap.parse_args()

    if a.planilha:
        traduzir_planilha_novidades(a.planilha, a.memoria, pasta_saida=a.pasta_saida, simular=a.simular)
        return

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
    caminho_relatorio = Path(a.pasta_saida) / rotulo / "relatorio.csv"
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