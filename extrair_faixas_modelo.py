"""Extrai cabeçalho e rodapé de um PDF modelo e salva como cabecalho.png / rodape.png.

Por que existe: em vez de redesenhar cabeçalho e rodapé em HTML (e correr o risco de
fontes, ícones e proporções saírem diferentes), o PDF modelo passa a ser a fonte oficial.
Os limites das faixas verdes são DETECTADOS automaticamente no PDF (não há medida fixa
no código), então trocar o modelo por outra versão do layout funciona sem mexer em nada.

As imagens saem com a proporção exata da página (largura total), por isso o HTML
(modelo_novidades.html) as exibe sem esticar. O gerar_novidades.py já usa
cabecalho.png e rodape.png quando eles existem na pasta base.

Uso:
  python extrair_faixas_modelo.py modelo.pdf                    (salva em ./novidades)
  python extrair_faixas_modelo.py modelo.pdf --saida "D:\\pasta" (outra pasta)
  python extrair_faixas_modelo.py modelo.pdf --dpi 300 --pagina 1

Instalar antes: pip install pypdfium2 pillow numpy
"""
import argparse
from pathlib import Path

import numpy as np
import pypdfium2 as pdfium

TOLERANCIA_COR = 40        # distância máxima (soma RGB) para considerar "verde da marca"


def extrair(modelo, pasta, dpi=300, pagina=1):
    pdf = pdfium.PdfDocument(str(modelo))
    pg = pdf[pagina - 1]
    larg_mm = pg.get_width() * 25.4 / 72
    alt_mm = pg.get_height() * 25.4 / 72
    img = pg.render(scale=dpi / 72).to_pil().convert("RGB")
    arr = np.asarray(img).astype(int)
    h, w, _ = arr.shape
    mm = lambda px: px * 25.4 / dpi

    verde = arr[5, w // 2]                          # topo-centro: sempre dentro do cabeçalho
    def coluna_verde(x):
        return np.abs(arr[:, x] - verde).sum(axis=1) < TOLERANCIA_COR

    # Cabeçalho: coluna a ~47% da largura (entre o logo e o título, sem texto)
    col = coluna_verde(int(w * 0.47))
    topo_h = int(np.argmin(col))                    # 1ª linha que deixa de ser verde
    if topo_h < 50:
        raise SystemExit("Não foi possível detectar o cabeçalho verde (topo da página).")

    # Rodapé: coluna a ~4% da largura (à esquerda dos textos), contando de baixo para cima
    col = coluna_verde(int(w * 0.04))
    i = h - 1
    if not col[i]:
        raise SystemExit("Não foi possível detectar o rodapé verde (base da página).")
    while i > 0 and col[i]:
        i -= 1
    rodape_topo = i + 1

    pasta = Path(pasta)
    pasta.mkdir(parents=True, exist_ok=True)
    img.crop((0, 0, w, topo_h)).save(pasta / "cabecalho.png", optimize=True)
    img.crop((0, rodape_topo, w, h)).save(pasta / "rodape.png", optimize=True)

    print(f"Página: {larg_mm:.1f} x {alt_mm:.1f} mm  ({w} x {h} px a {dpi} dpi)")
    print(f"cabecalho.png: {w} x {topo_h} px  = {larg_mm:.1f} x {mm(topo_h):.1f} mm")
    print(f"rodape.png:    {w} x {h - rodape_topo} px  = {larg_mm:.1f} x {mm(h - rodape_topo):.1f} mm")
    print(f"Salvos em: {pasta.resolve()}")


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description="Extrai cabeçalho/rodapé de um PDF modelo.")
    ap.add_argument("modelo", help="PDF modelo (página com cabeçalho e rodapé verdes)")
    ap.add_argument("--saida", default="novidades", help="pasta base onde salvar (padrão: ./novidades)")
    ap.add_argument("--dpi", type=int, default=300)
    ap.add_argument("--pagina", type=int, default=1)
    a = ap.parse_args()
    extrair(a.modelo, a.saida, a.dpi, a.pagina)