from pathlib import Path
p = Path("templates/catalogo.html")
html = p.read_text(encoding="utf-8")
Path("templates/catalogo.html.bak").write_text(html, encoding="utf-8")
css_extra = """
/* Auto-ajuste para nomes longos */
.foto { overflow: hidden !important; }
.sku, .nome, .pcs, .preco, .faixa { flex-shrink: 0 !important; }
.nome { overflow-wrap: break-word; word-break: normal; }
</style>"""
js_extra = """<script>
document.querySelectorAll(".card").forEach(card => {
  const nomes = card.querySelectorAll(".nome");
  const foto = card.querySelector(".foto");
  let size = 11.5;
  while (foto && foto.clientHeight < 95 && size > 7.5) {
    size -= 0.5;
    nomes.forEach(n => {
      n.style.fontSize = size + "px";
      n.style.lineHeight = "1.1";
    });
  }
});
</script>
</body>"""
if "/* Auto-ajuste para nomes longos */" not in html:
    html = html.replace("</style>", css_extra, 1).replace("</body>", js_extra, 1)
    p.write_text(html, encoding="utf-8")
    print("Template atualizado com sucesso! (Backup salvo em templates/catalogo.html.bak)")
else:
    print("O auto-ajuste ja estava aplicado no template.")
