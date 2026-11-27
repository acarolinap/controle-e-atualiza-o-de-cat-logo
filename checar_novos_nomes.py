import csv, psycopg2
from pathlib import Path
conhecidos = set()
if Path("nomes_traduzidos.csv").exists():
    with open("nomes_traduzidos.csv", "r", encoding="utf-8-sig") as f:
        for r in csv.DictReader(f, delimiter=";"):
            cn = (r.get("nome_cn") or "").strip()
            if cn: conhecidos.add(cn)
conn = psycopg2.connect("dbname=lukton_catalog user=admin password=admin host=localhost port=5432")
cur = conn.cursor()
cur.execute("SELECT DISTINCT TRIM(nome_cn) FROM catalogo_cards WHERE COALESCE(TRIM(nome_cn), chr(39)||chr(39)) <> chr(39)||chr(39) ORDER BY 1;")
novos = [r[0] for r in cur.fetchall() if r[0] not in conhecidos]
if novos:
    with open("novos_nomes_chines.csv", "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["nome_cn", "nome_pt"])
        for n in novos: w.writerow([n, ""])
    print(f"ATENCAO: {len(novos)} novos nomes em chines encontrados -> salvos em novos_nomes_chines.csv")
else:
    print("TUDO CERTO: Nenhum nome novo em chines encontrado. Todas as traduções ja existem!")
