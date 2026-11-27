import csv, json, psycopg2
from pathlib import Path
mapa = {}
with open("nomes_traduzidos.csv", "r", encoding="utf-8-sig") as f:
    for row in csv.DictReader(f, delimiter=";"):
        cn = (row.get("nome_cn") or "").strip()
        pt = (row.get("nome_pt") or "").strip()
        if cn and pt: mapa[cn] = pt
arq = Path("saida_geral/produtos.json")
dados = json.loads(arq.read_text(encoding="utf-8"))
for i in dados:
    cn = (i.get("nome_cn") or i.get("nome") or "").strip()
    if cn in mapa: i["nome_pt"] = mapa[cn]
arq.write_text(json.dumps(dados, ensure_ascii=False, indent=2), encoding="utf-8")
conn = psycopg2.connect("dbname=lukton_catalog user=admin password=admin host=localhost port=5432")
cur = conn.cursor()
for cn, pt in mapa.items():
    cur.execute("UPDATE catalogo_cards SET nome_pt = %s WHERE TRIM(nome_cn) = %s;", (pt, cn))
    cur.execute("UPDATE catalogo_produtos SET nome_pt = %s WHERE TRIM(nome_cn) = %s;", (pt, cn))
conn.commit()
print("Sucesso!", len(mapa), "traducoes aplicadas no JSON e no banco!")
