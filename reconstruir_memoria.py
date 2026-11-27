"""Reconstrói traducoes_pt.csv no formato correto (chave;nome_pt;origem), a partir
dos nomes já certos que estão em catalogo_cards.nome_pt - usar UMA VEZ, depois do
traducoes_pt.csv ter sido corrompido por um formato incompatível (sku;nome_cn;...).

Não mexe em nenhuma tabela do banco, só lê. Roda antes de usar de novo o
fase4_atualizacao.py / fase4b_nomes_base.py / traduzir_pendencias.py.

Uso:
  python reconstruir_memoria.py                  (escreve traducoes_pt.csv)
  python reconstruir_memoria.py --saida outro.csv
"""
import argparse
import csv
import os
import re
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


def norm(chave):
    return re.sub(r"\s+", " ", (chave or "").strip()).upper()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--saida", default="traducoes_pt.csv")
    a = ap.parse_args()

    import psycopg2
    conn = psycopg2.connect(**DB_CONFIG)
    try:
        with conn.cursor() as cur:
            cur.execute("""
                SELECT sku, nome_cn, nome_pt FROM catalogo_cards
                WHERE nome_pt IS NOT NULL AND nome_pt <> ''
            """)
            linhas = cur.fetchall()
    finally:
        conn.close()

    memoria = {}   # chave normalizada -> (nome_pt, origem)
    for sku, nome_cn, nome_pt in linhas:
        if sku:
            memoria.setdefault(norm(sku), (nome_pt, "catalogo_cards (sku)"))
        if nome_cn:
            memoria.setdefault(norm(nome_cn), (nome_pt, "catalogo_cards (nome_cn)"))

    if Path(a.saida).exists():
        Path(a.saida).rename(a.saida + ".antes_de_reconstruir.bak")
        print(f"Arquivo anterior guardado como {a.saida}.antes_de_reconstruir.bak")

    with open(a.saida, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["chave", "nome_pt", "origem"])
        for chave, (nome_pt, origem) in sorted(memoria.items()):
            w.writerow([chave, nome_pt, origem])

    print(f"{len(linhas)} cards com nome em catalogo_cards | {len(memoria)} chaves distintas (SKU + nome chinês)")
    print(f"Escrito: {a.saida} (formato correto: chave;nome_pt;origem)")


if __name__ == "__main__":
    main()