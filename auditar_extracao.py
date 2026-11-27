import csv, json, psycopg2
from pathlib import Path
dados = json.loads(Path("saida_geral/produtos.json").read_text(encoding="utf-8"))
sem_nome = [i for i in dados if not (i.get("nome_cn") or i.get("nome") or "").strip()]
sem_sku = [i for i in dados if not (i.get("sku") or "").strip()]
with open("nomes_chines.csv", "r", encoding="utf-8-sig") as f:
    linhas_csv = list(csv.DictReader(f, delimiter=";"))
conn = psycopg2.connect("dbname=lukton_catalog user=admin password=admin host=localhost port=5432")
cur = conn.cursor()
cur.execute("SELECT COUNT(*), COUNT(DISTINCT sku), COUNT(DISTINCT NULLIF(TRIM(nome_cn), chr(39)||chr(39))) FROM catalogo_cards;")
total_db, skus_db, nomes_db = cur.fetchone()
print("=== VARREDURA COMPLETA ===")
print("1. JSON (Fase 1):", len(dados), "cards totais |", len(sem_nome), "sem nome |", len(sem_sku), "sem SKU")
print("2. Banco (catalogo_cards):", total_db, "cards |", skus_db, "SKUs unicos |", nomes_db, "nomes unicos")
print("3. CSV (nomes_chines.csv):", len(linhas_csv), "nomes unicos prontos para traduzir")
if sem_nome:
    print("\nCards sem nome no JSON (ate 10):")
    for x in sem_nome[:10]: print("  - Pag", x.get("pagina"), "| SKU:", x.get("sku"))
