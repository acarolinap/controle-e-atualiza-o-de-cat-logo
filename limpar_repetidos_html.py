from pathlib import Path
p = Path("templates/catalogo.html")
html = p.read_text(encoding="utf-8")
html = html.replace("{% if p.nome_pt %}", "{% if p.nome_pt and p.nome_pt != p.sku %}")
html = html.replace("{% if p.nome_cn %}", "{% if p.nome_cn and p.nome_cn != p.sku and p.nome_cn != p.nome_pt %}")
p.write_text(html, encoding="utf-8")
print("Template atualizado: SKUs e nomes identicos nao serao mais duplicados!")
