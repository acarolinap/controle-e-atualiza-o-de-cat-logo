import re
from pathlib import Path
p = Path("templates/catalogo.html")
html = p.read_text(encoding="utf-8")
html = re.sub(r"/\* Trava as 3 linhas.*?</style>", "</style>", html, flags=re.S)
html = re.sub(r"/\* Reduz apenas.*?</style>", "</style>", html, flags=re.S)
html = re.sub(r"/\* Ajuste cirurgico.*?</style>", "</style>", html, flags=re.S)
html = re.sub(r"<script>.*?</script>", "", html, flags=re.S)
css_fix = """
/* Correcao definitiva: altura exata da pagina A4, selos visiveis e foto flexivel */
.pagina { height: 297mm !important; max-height: 297mm !important; overflow: hidden !important; }
.corpo { flex: 1 1 0% !important; min-height: 0 !important; padding-bottom: 10px !important; }
.grade { height: 100% !important; grid-template-rows: repeat(3, minmax(0, 1fr)) !important; row-gap: 18px !important; padding-bottom: 12px !important; }
.card { height: 100% !important; min-height: 0 !important; }
.foto { flex: 1 1 0% !important; min-height: 0 !important; overflow: hidden !important; }
.foto img { max-width: 100% !important; max-height: 100% !important; object-fit: contain !important; }
.sku, .nome, .pcs, .preco, .faixa { flex-shrink: 0 !important; }
.nome.longo { font-size: 9px !important; line-height: 1.08 !important; }
.selos { flex: 0 0 46px !important; height: 46px !important; position: relative; z-index: 2; }
.rodape { flex: 0 0 auto !important; position: relative; z-index: 2; }
</style>"""
html = html.replace("</style>", css_fix, 1)
p.write_text(html, encoding="utf-8")
print("Correcao definitiva aplicada com sucesso!")
