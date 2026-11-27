import pymupdf
from pathlib import Path
pdfs = [p for p in Path(".").rglob("*.pdf") if "lukton" in p.name.lower() and "11.2" not in p.name and "09.15" not in p.name and "leve" not in p.name]
if not pdfs:
    print("Nenhum PDF gerado encontrado. Rode primeiro: python fase3_gerador.py")
    exit(1)
origem = max(pdfs, key=lambda p: p.stat().st_mtime)
destino = origem.with_name(origem.stem + "_leve.pdf")
print("Compactando:", origem)
doc = pymupdf.open(origem)
doc.rewrite_images(dpi_threshold=150, dpi_target=110, quality=65, lossy=True, lossless=True)
doc.save(destino, garbage=4, deflate=True, clean=True)
doc.close()
print(f"Sucesso! Original: {origem.stat().st_size / 1e6:.1f} MB -> Compactado: {destino.stat().st_size / 1e6:.1f} MB")
print("Salvo em:", destino.resolve())
