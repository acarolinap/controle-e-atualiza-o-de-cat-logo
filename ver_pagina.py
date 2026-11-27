"""Mostra o texto bruto (linha a linha, com posição) de páginas específicas do PDF,
pra diagnosticar por que um card não teve o SKU reconhecido.

Uso:
  python ver_pagina.py "catalogo geral LUKTON 11.21.pdf" 5 102
"""
import sys

import pymupdf

if len(sys.argv) < 3:
    raise SystemExit("Uso: python ver_pagina.py <pdf> <pagina1> [pagina2 ...]")

pdf = sys.argv[1]
paginas = [int(x) for x in sys.argv[2:]]

doc = pymupdf.open(pdf)
for n in paginas:
    pg = doc[n - 1]
    print(f"\n{'=' * 70}\nPÁGINA {n}\n{'=' * 70}")
    for bloco in pg.get_text("dict")["blocks"]:
        for linha in bloco.get("lines", []):
            texto = "".join(s["text"] for s in linha["spans"]).strip()
            if texto:
                x0, y0, x1, y1 = linha["bbox"]
                print(f"  ({x0:6.1f},{y0:6.1f}) {texto!r}")