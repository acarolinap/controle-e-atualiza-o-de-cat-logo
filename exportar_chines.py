import csv, json
from pathlib import Path
dados = json.loads(Path("saida_geral/produtos.json").read_text(encoding="utf-8"))
nomes = sorted({(i.get("nome_cn") or i.get("nome") or "").strip() for i in dados if (i.get("nome_cn") or i.get("nome") or "").strip()})
f = open("nomes_chines.csv", "w", newline="", encoding="utf-8-sig")
w = csv.writer(f, delimiter=";")
w.writerow(["nome_cn", "nome_pt"])
for n in nomes: w.writerow([n, ""])
f.close()
print("Sucesso!", len(nomes), "nomes salvos em nomes_chines.csv")
