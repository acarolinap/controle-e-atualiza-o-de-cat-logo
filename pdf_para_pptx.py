"""Converte o catálogo PDF final em PowerPoint (.pptx), mantendo o layout exato de cada página.

Uso:
  python pdf_para_pptx.py
  python pdf_para_pptx.py --dpi 200 --qualidade 92
  python pdf_para_pptx.py --pdf "saida_catalogo/catalogo_final_lukton.pdf" --saida "saida_catalogo/catalogo_final_lukton.pptx"
  python pdf_para_pptx.py --paginas 1-12
"""
import argparse
import io
from pathlib import Path

import pymupdf
from PIL import Image
from pptx import Presentation
from pptx.util import Pt


def intervalo_paginas(texto, total):
    if not texto:
        return 1, total
    if "-" in texto:
        a, b = texto.split("-", 1)
        return max(1, int(a)), min(total, int(b))
    p = int(texto)
    return max(1, p), min(total, p)


def converter_pdf_para_pptx(pdf_path, pptx_path, dpi=180, qualidade=88, paginas=None):
    pdf_path = Path(pdf_path)
    if not pdf_path.is_file():
        raise SystemExit(f"PDF não encontrado: {pdf_path.resolve()}")

    pptx_path = Path(pptx_path)
    pptx_path.parent.mkdir(parents=True, exist_ok=True)

    doc = pymupdf.open(pdf_path)
    try:
        if len(doc) == 0:
            raise SystemExit("O PDF está vazio.")

        inicio, fim = intervalo_paginas(paginas, len(doc))
        ref = doc[inicio - 1].rect

        prs = Presentation()
        prs.slide_width = Pt(ref.width)
        prs.slide_height = Pt(ref.height)
        layout_vazio = prs.slide_layouts[6]

        total_lote = fim - inicio + 1
        print(f"Convertendo páginas {inicio}..{fim} ({total_lote} slides) em {dpi} DPI...")

        for idx, num_pag in enumerate(range(inicio, fim + 1), 1):
            pg = doc[num_pag - 1]
            pix = pg.get_pixmap(dpi=dpi, alpha=False)
            im = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)

            buf = io.BytesIO()
            im.save(buf, format="JPEG", quality=qualidade, optimize=True)
            buf.seek(0)

            slide = prs.slides.add_slide(layout_vazio)
            slide.shapes.add_picture(buf, 0, 0, width=prs.slide_width, height=prs.slide_height)

            if idx % 20 == 0 or idx == total_lote:
                print(f"  {idx}/{total_lote} slides prontos...")

        prs.save(pptx_path)
    finally:
        doc.close()

    tam_mb = pptx_path.stat().st_size / 1e6
    print(f"\n[SUCESSO] PPTX gerado ({tam_mb:.1f} MB) em:\n-> {pptx_path.resolve()}")


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description="Converte o catálogo PDF em PowerPoint (.pptx).")
    ap.add_argument("--pdf", default="saida_catalogo/catalogo_final_lukton.pdf", help="PDF de entrada")
    ap.add_argument("--saida", default="saida_catalogo/catalogo_final_lukton.pptx", help="PPTX de saída")
    ap.add_argument("--dpi", type=int, default=180, help="Resolução de renderização (padrão: 180)")
    ap.add_argument("--qualidade", type=int, default=88, help="Qualidade JPEG 1-95 (padrão: 88)")
    ap.add_argument("--paginas", help="Intervalo para teste, ex.: 1-12")
    a = ap.parse_args()
    converter_pdf_para_pptx(a.pdf, a.saida, a.dpi, a.qualidade, a.paginas)