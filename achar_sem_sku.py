"""Lista os cards sem SKU de um relatorio.csv da Fase 4, com a posição dentro da
página (grade 3x3: posição 1-9, linha e coluna) pra facilitar achar no PDF.

Uso:
  python achar_sem_sku.py "saida_atualizacoes\\2026-11-21\\relatorio.csv"
"""
import csv
import sys
from pathlib import Path

caminho = sys.argv[1] if len(sys.argv) > 1 else "relatorio.csv"
with open(caminho, encoding="utf-8-sig") as f:
    linhas = [r for r in csv.DictReader(f) if r.get("situacao") == "?"]

if not linhas:
    print("Nenhum card sem SKU encontrado nesse relatório.")
else:
    print(f"{len(linhas)} card(s) sem SKU:")
    for r in linhas:
        pos = int(r["posicao"])
        linha_grade, col_grade = (pos - 1) // 3 + 1, (pos - 1) % 3 + 1
        print(f"  página {r['pagina_pdf']}, posição {pos} (linha {linha_grade}, coluna {col_grade} "
              f"da grade 3x3) | avisos: {r['avisos']}")