"""Traduz com DeepL (zh -> pt-BR) o arquivo de pendências da Fase 4b, SEM mexer no banco.

Por que existe: o traduzir_catalogo.py lê catalogo_produtos, cujo nome_cn (vindo do extrator
antigo) é a legenda inteira do card ("montado 桌面排插/ 包好/CB-080 110V-250V") e cujo SKU, em
parte das linhas, está errado ("1.5M", "200", ...). A tradução sai com "Embalada / CB-080" no
meio do nome e fica presa ao SKU errado. Aqui a fonte é o pendencias_nomes.csv da Fase 4b, cujo
nome_cn vem dos cards (catalogo_cards), já limpo e com o SKU certo.

Fluxo:
  1. python fase4b_nomes_base.py                      # gera pendencias_nomes.csv
  2. python traduzir_pendencias.py --simular          # só conta o que iria para o DeepL
  3. python traduzir_pendencias.py                    # preenche a coluna nome_pt do CSV
  4. confira o CSV (coluna obs marca o que pede revisão) e corrija o que precisar
  5. python fase4b_nomes_base.py                      # simulação com os nomes preenchidos
  6. python fase4b_nomes_base.py --aplicar            # grava (faz backup antes)

Regras:
  * Só traduz linhas com nome_pt vazio; nunca sobrescreve o que você já preencheu.
  * Nome que já é o código do modelo (só letras/números/hífen, sem chinês) é copiado como está.
  * Restos de status/SKU no nome ("Desmontado", "包好", "散装", "/ CB-080") são removidos antes
    de enviar ao DeepL.
  * Cada nome chinês distinto é traduzido uma vez só (o CSV já vem agrupado).
  * Antes de gravar, guarda uma cópia: pendencias_nomes.csv.bak
Pré-requisito: DEEPL_API_KEY no .env  |  pip install deepl python-dotenv
"""
import argparse
import csv
import os
import re
import shutil
import unicodedata
from pathlib import Path

CJK_RE = re.compile(r"[\u2e80-\u9fff\uf900-\ufaff\uff00-\uffef]")
CODIGO_RE = re.compile(r"[A-Za-z0-9][A-Za-z0-9/\-. ]*")
STATUS_RE = re.compile(r"(?<![A-Za-z])(Desmontado|montado)(?![A-Za-z])|散装|包好", re.I)
SKU_FIM_RE = re.compile(r"/?\s*[A-Za-z]{1,6}\d{0,5}(?:-[A-Za-z0-9]{1,8})+\s*$")
LOTE = 50
PADRAO = "saida_atualizacoes/nomes_base/pendencias_nomes.csv"


def limpar(nome_cn):
    """Tira status e SKU que sobraram colados ao nome."""
    t = STATUS_RE.sub(" ", nome_cn)
    t = SKU_FIM_RE.sub("", t.strip())
    t = re.sub(r"\s*/\s*$", "", re.sub(r"^\s*/\s*", "", t))
    return re.sub(r"\s+", " ", t).strip()


def e_codigo(nome):
    return bool(CODIGO_RE.fullmatch(nome)) and not CJK_RE.search(nome)


def precisa_revisar(original, traduzido):
    if not traduzido or not traduzido.strip():
        return "tradução vazia"
    if CJK_RE.search(traduzido):
        return "ainda tem caractere chinês"
    norm = lambda s: unicodedata.normalize("NFKD", s).strip().lower()
    if norm(traduzido) == norm(original):
        return "DeepL devolveu igual ao original"
    if len(traduzido.strip()) <= 2:
        return "resultado muito curto"
    if len(traduzido) > 80:
        return "resultado muito longo (conferir)"
    return ""


def traduzir_lote(textos, chave):
    import deepl
    servidor = "https://api-free.deepl.com" if chave.endswith(":fx") else "https://api.deepl.com"
    cls = getattr(deepl, "DeepLClient", None) or deepl.Translator
    cli = cls(chave, server_url=servidor)
    res = cli.translate_text(textos, source_lang="ZH", target_lang="PT-BR", formality="less")
    return [r.text for r in res]


def ler_csv(caminho):
    with open(caminho, newline="", encoding="utf-8-sig") as f:
        leitor = csv.DictReader(f, delimiter=";")
        return leitor.fieldnames, list(leitor)


def planejar(linhas):
    """-> (copiar_codigo, a_traduzir, ignoradas). Cada item é (indice_da_linha, texto_para_enviar)."""
    copiar, enviar, ignoradas = [], [], []
    for i, l in enumerate(linhas):
        if (l.get("nome_pt") or "").strip():
            continue                                    # já preenchido: não toca
        cn = (l.get("nome_cn") or "").strip()
        if not cn or cn.startswith("(só na foto"):
            ignoradas.append(i)
            continue
        limpo = limpar(cn) or cn
        if e_codigo(limpo):
            copiar.append((i, limpo))
        else:
            enviar.append((i, limpo))
    return copiar, enviar, ignoradas


def main():
    ap = argparse.ArgumentParser(description="Traduz pendencias_nomes.csv (Fase 4b) com o DeepL.")
    ap.add_argument("--csv", default=PADRAO)
    ap.add_argument("--simular", action="store_true", help="só conta; não chama o DeepL nem grava")
    a = ap.parse_args()

    if not Path(a.csv).is_file():
        raise SystemExit(f"Não achei {a.csv}. Rode antes: python fase4b_nomes_base.py")
    campos, linhas = ler_csv(a.csv)
    copiar, enviar, ignoradas = planejar(linhas)
    print(f"{len(linhas)} linhas | já preenchidas: "
          f"{len(linhas) - len(copiar) - len(enviar) - len(ignoradas)} | "
          f"código do modelo (copiados): {len(copiar)} | a traduzir: {len(enviar)} | "
          f"sem nome chinês (ignoradas): {len(ignoradas)}")
    if a.simular:
        print("SIMULAÇÃO: nada foi enviado nem gravado.")
        return
    if not (copiar or enviar):
        print("Nada a fazer.")
        return

    chave = None
    if enviar:
        try:
            from dotenv import load_dotenv
            load_dotenv()
        except ImportError:
            pass
        chave = os.getenv("DEEPL_API_KEY")
        if not chave:
            raise SystemExit("DEEPL_API_KEY não encontrada no .env.")

    if "obs" not in campos:
        campos = list(campos) + ["obs"]
    for i, nome in copiar:
        linhas[i]["nome_pt"], linhas[i]["obs"] = nome, "código do modelo (copiado)"

    revisar = 0
    for ini in range(0, len(enviar), LOTE):
        lote = enviar[ini:ini + LOTE]
        print(f"  traduzindo {ini + 1}-{ini + len(lote)} de {len(enviar)}...")
        saida = traduzir_lote([t for _, t in lote], chave)
        for (i, original), pt in zip(lote, saida):
            motivo = precisa_revisar(original, pt)
            linhas[i]["nome_pt"] = pt.strip()
            linhas[i]["obs"] = f"revisar: {motivo}" if motivo else ""
            revisar += bool(motivo)

    shutil.copyfile(a.csv, a.csv + ".bak")
    with open(a.csv, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=campos, delimiter=";", extrasaction="ignore")
        w.writeheader()
        w.writerows({k: l.get(k, "") for k in campos} for l in linhas)
    print(f"\nPreenchido: {len(enviar)} traduzidos + {len(copiar)} códigos | marcados para revisar: {revisar}")
    print(f"Arquivo: {a.csv} (cópia anterior: {a.csv}.bak)")
    print("Próximo passo: confira a coluna obs, depois rode: python fase4b_nomes_base.py")


if __name__ == "__main__":
    main()