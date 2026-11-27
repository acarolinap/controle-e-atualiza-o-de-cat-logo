"""Fase 1c - Extrai as FOTOS ORIGINAIS dos cards do catálogo em mandarim, sem recodificar.

Por que: a Fase 1 salva cada card como PNG renderizado a 300 dpi. Mas a foto embutida no PDF
chinês é um JPEG de ~590 px (~35 KB); o PNG de 300 dpi é só uma ampliação dela (~550 KB, 16x
mais pesado, sem nenhum detalhe a mais). Aqui o JPEG original é copiado byte a byte:
qualidade idêntica à do original e arquivo pequeno.

Uso:
  python fase1c_fotos.py "catalogo geral LUKTON 18.11.pdf" --out saida_geral/assets/jpg

Saída:
  * <out>/p{pagina:03d}_{posicao:02d}.jpg  (posicao = ordem de leitura do card na página: linhas
    de cima para baixo, esquerda para a direita; é a mesma posição usada na Fase 2c)
  * <out>/_fotos.csv  (arquivo, tamanho em px, bytes, origem e avisos por página)

Avisos: página cujo número de fotos difere do número de cards (linhas 'PCS/CX') é listada
para conferência. Foto em CMYK, com transparência ou fora do padrão é convertida para RGB.
"""
import argparse
import csv
import io
import re
import sys
from pathlib import Path

import pymupdf

LARGURA = (90, 270)       # pt: tamanho de uma foto de card no PDF
ALTURA = (55, 230)
TOPO_MIN = 118            # pt: abaixo da faixa do título
RODAPE_MARGEM = 60        # pt: acima da barra verde do rodapé
SOBREPOSTA = 0.6          # foto >= 60% dentro de outra maior = detalhe sobreposto (não é card)
LINHA_TOL = 60            # pt: tolerância vertical para considerar a mesma linha de cards


def _area(r):
    return max(0, r.width) * max(0, r.height)


def fotos_da_pagina(pg):
    """Lista [(xref, rect)] das fotos de card, em ordem de leitura."""
    cand = {}
    for im in pg.get_images(full=True):
        for r in pg.get_image_rects(im[0]):
            if (LARGURA[0] <= r.width <= LARGURA[1] and ALTURA[0] <= r.height <= ALTURA[1]
                    and r.y0 >= TOPO_MIN and r.y1 <= pg.rect.height - RODAPE_MARGEM):
                cand[(round(r.x0), round(r.y0), round(r.x1), round(r.y1))] = (im[0], r)
    itens = list(cand.values())
    finais = []
    for xref, r in itens:
        coberta = any(o is not r and _area(o) > _area(r) and _area(r & o) >= SOBREPOSTA * _area(r)
                      for _, o in itens)
        if not coberta:
            finais.append((xref, r))
    finais.sort(key=lambda t: (t[1].y0, t[1].x0))
    ordenadas, linha, y_ref = [], [], None
    for item in finais:                       # agrupa em linhas e ordena cada linha por x
        if y_ref is None or item[1].y0 - y_ref > LINHA_TOL:
            ordenadas += sorted(linha, key=lambda t: t[1].x0)
            linha, y_ref = [], item[1].y0
        linha.append(item)
    ordenadas += sorted(linha, key=lambda t: t[1].x0)
    return ordenadas


def bytes_da_foto(doc, xref):
    """Retorna (bytes, extensão, origem). JPEG RGB/cinza sem máscara sai intacto."""
    info = doc.extract_image(xref)
    if info["ext"] in ("jpeg", "jpg") and info.get("colorspace") in (1, 3) and not info.get("smask"):
        return info["image"], "jpg", "original"
    from PIL import Image
    pix = pymupdf.Pixmap(doc, xref)
    if info.get("smask"):
        pix = pymupdf.Pixmap(pix, pymupdf.Pixmap(doc, info["smask"]))
    if pix.colorspace is None or pix.colorspace.n != 3 or pix.alpha:
        pix = pymupdf.Pixmap(pymupdf.csRGB, pix) if not pix.alpha else pix
    img = Image.open(io.BytesIO(pix.tobytes("png")))
    if img.mode in ("RGBA", "LA"):
        fundo = Image.new("RGB", img.size, (255, 255, 255))
        fundo.paste(img, mask=img.getchannel("A"))
        img = fundo
    buf = io.BytesIO()
    img.convert("RGB").save(buf, "JPEG", quality=92, optimize=True)
    return buf.getvalue(), "jpg", "convertida (CMYK/transparência)"


def main():
    ap = argparse.ArgumentParser(description="Extrai as fotos originais dos cards do PDF em mandarim.")
    ap.add_argument("pdf")
    ap.add_argument("--out", default=str(Path("saida_geral") / "assets" / "jpg"))
    a = ap.parse_args()

    doc = pymupdf.open(a.pdf)
    out = Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    linhas, divergentes, total_bytes, convertidas = [], [], 0, 0
    for n, pg in enumerate(doc, 1):
        cards = len(re.findall(r"PCS/CX", pg.get_text("text"), re.I))
        fotos = fotos_da_pagina(pg)
        if len(fotos) != cards:
            divergentes.append((n, cards, len(fotos)))
        for pos, (xref, r) in enumerate(fotos, 1):
            dados, ext, origem = bytes_da_foto(doc, xref)
            nome = f"p{n:03d}_{pos:02d}.{ext}"
            (out / nome).write_bytes(dados)
            info = doc.extract_image(xref)
            total_bytes += len(dados)
            convertidas += origem != "original"
            linhas.append([nome, n, pos, info["width"], info["height"], len(dados), origem, ""])
    for n, cards, fotos in divergentes:
        linhas.append(["", n, "", "", "", "", "pagina_divergente", f"{cards} cards (PCS/CX) x {fotos} fotos"])
    with open(out / "_fotos.csv", "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["arquivo", "pagina", "posicao", "largura_px", "altura_px", "bytes", "origem", "aviso"])
        w.writerows(linhas)

    n_fotos = sum(1 for l in linhas if l[0])
    print(f"{len(doc)} páginas | {n_fotos} fotos extraídas | {total_bytes / 1e6:.1f} MB no total "
          f"({convertidas} convertidas para RGB)")
    if divergentes:
        print(f"AVISO: {len(divergentes)} páginas com nº de fotos diferente do nº de cards: "
              + ", ".join(f"pág {n} ({c} cards x {f} fotos)" for n, c, f in divergentes))
    else:
        print("Todas as páginas têm tantas fotos quanto cards.")
    print(f"Relatório: {out / '_fotos.csv'}")


if __name__ == "__main__":
    main()