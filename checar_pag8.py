import psycopg2
from pathlib import Path
conn = psycopg2.connect("dbname=lukton_catalog user=admin password=admin host=localhost port=5432")
cur = conn.cursor()
cur.execute("SELECT posicao, sku, preco_brl, pcs_cx, nome_pt, nome_cn, imagem FROM catalogo_cards WHERE pagina = 8 ORDER BY posicao;")
for r in cur.fetchall(): print(r)
print("\nArquivos de imagem da pag 8 na pasta:")
for f in sorted(Path(".").rglob("*8*.*")):
    if f.suffix.lower() in [".jpg", ".jpeg", ".png", ".webp"] and ("pag" in f.name.lower() or "p008" in f.name.lower() or "08_" in f.name.lower()):
        print(" ->", f)
