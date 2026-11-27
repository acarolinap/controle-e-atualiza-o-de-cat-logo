"""Gera o catálogo de NOVIDADES (PDF) a partir do que estiver na pasta base.

Como funciona: a cada execução o script lê a pasta (padrão: ./novidades), encontra a
planilha e as imagens, traduz os nomes que estiverem sem português (reaproveitando a
memória traducoes_pt.csv e o DeepL do traduzir_catalogo.py) e monta o PDF no layout
de referência (cabeçalho verde, cards 3x3, rodapé verde). Nada fica fixo no código:
trocando o conteúdo da pasta, o catálogo muda.

CONTEÚDO DA PASTA BASE
  - 1 planilha (.xlsx, .xlsm ou .csv). Se houver mais de uma, usa a mais recente.
  - Imagens dos produtos (.jpg, .jpeg, .png, .webp).
  - (opcional) logo.png            -> logo branco do cabeçalho (sem ele, usa texto "LUKTON")
  - (opcional) cabecalho.png       -> imagem pronta do topo (substitui o cabeçalho desenhado)
  - (opcional) rodape.png          -> imagem pronta do rodapé (substitui o rodapé desenhado)
    Arquivos que começam com logo / cabecalho / rodape NÃO entram como foto de produto.

COLUNAS DA PLANILHA (a ordem não importa; acentos e maiúsculas são ignorados)
  codigo      (ou: sku, modelo, ref)             ex.: BMQ-KM-6511
  codigo2     (ou: cod_fornecedor, lfj)          ex.: LFJ-3063   (aparece depois da "/")
  montagem    (ou: montado, status, tipo)        Montado / Desmontado
  pcs_cx      (ou: pcs/cx, pcs, qtd_caixa)       ex.: 120
  preco       (ou: unid/cx, valor)               ex.: 12.50  (vazio -> 00.00)
  nome_cn     (ou: nome_chines, nome_zh)         nome em chinês
  nome_pt     (ou: nome_portugues)               opcional: se vazio, o script traduz
  imagem      (ou: foto, arquivo_imagem)         opcional: nome do arquivo da foto

LIGAÇÃO PLANILHA <-> IMAGEM
  1) coluna "imagem", se existir; 2) arquivo com o mesmo nome do codigo (KM-6511.jpg);
  3) arquivo cujo nome esteja contido no codigo (ou vice-versa). Sem foto, o card sai
  com espaço em branco e o aviso aparece no relatório.

USO
  python gerar_novidades.py                       (usa ./novidades)
  python gerar_novidades.py --pasta "D:\\novidades\\27-11"
  python gerar_novidades.py --sem-traducao        (não chama o DeepL)
  python gerar_novidades.py --html                (salva também o HTML, para depuração)

PRÉ-REQUISITOS
  pip install deepl python-dotenv jinja2 pillow openpyxl playwright
  playwright install chromium
  DEEPL_API_KEY no .env e traduzir_catalogo.py na mesma pasta deste arquivo.

SAÍDA: saida_novidades/<data>/novidades.pdf  +  relatorio.csv
"""
import argparse
import base64
import csv
import io
import os
import re
import sys
import unicodedata
from datetime import datetime
from pathlib import Path

from dotenv import load_dotenv
from jinja2 import Environment, select_autoescape
from PIL import Image, ImageOps

load_dotenv()

# ----------------------------------------------------------------- configuração
PASTA_BASE_PADRAO = "novidades"
PASTA_SAIDA = "saida_novidades"
MEMORIA_CSV = "traducoes_pt.csv"      # mesma memória do traduzir_catalogo.py
CARDS_POR_PAGINA = 9                  # 3 colunas x 3 linhas
IMG_MAX_PX = 700                      # lado maior da foto no PDF (qualidade x peso)
IMG_QUALIDADE = 85

EXT_IMAGEM = {".jpg", ".jpeg", ".png", ".webp", ".bmp"}
EXT_PLANILHA = {".xlsx", ".xlsm", ".csv"}
PREFIXOS_RESERVADOS = ("logo", "cabecalho", "rodape")

WHATSAPP = "(11) 96732-0023"
INSTAGRAM = "@LUKTONIMPORTS"
AVISO_PT, AVISO_ZH = "Pedidos somente no atacado", "仅限批发订单。"
SLOGAN_PT = "MAIS DO QUE PRODUTOS, SOMOS PARCEIROS DO SEU NEGÓCIO"
SLOGAN_ZH = "我们不仅提供产品，更是您业务上的合作伙伴。"
TITULO = "NOVIDADES"

COR_VERDE = "#a3dc00"
COR_CARD = "#e4f4c2"

ALIASES = {
    "codigo":   {"codigo", "sku", "modelo", "ref", "referencia"},
    "codigo2":  {"codigo2", "codigo_2", "cod_fornecedor", "lfj", "codigo_lfj", "sku2"},
    "montagem": {"montagem", "montado", "status", "tipo"},
    "pcs_cx":   {"pcs_cx", "pcs", "qtd_caixa", "pecas_caixa", "qtd_cx"},
    "preco":    {"preco", "unid_cx", "valor", "preco_unid"},
    "nome_cn":  {"nome_cn", "nome_chines", "nome_zh", "chines"},
    "nome_pt":  {"nome_pt", "nome_portugues", "portugues"},
    "imagem":   {"imagem", "foto", "arquivo_imagem", "img"},
}


# ----------------------------------------------------------------- utilidades
def chave(txt):
    """'Unid./CX' -> 'unid_cx'; 'Código' -> 'codigo'."""
    t = unicodedata.normalize("NFKD", str(txt)).encode("ascii", "ignore").decode()
    return re.sub(r"[^a-z0-9]+", "_", t.lower()).strip("_")


def alnum(txt):
    return re.sub(r"[^A-Z0-9]", "", str(txt).upper())


def celula(v, preco=False):
    if v is None:
        return ""
    if isinstance(v, (int, float)):
        if preco:
            return f"{v:.2f}"
        return str(int(v)) if float(v).is_integer() else str(v)
    t = str(v).strip()
    if preco and re.fullmatch(r"\d+,\d+", t):
        t = t.replace(",", ".")
    return t


# ----------------------------------------------------------------- leitura da pasta
def localizar_planilha(pasta, explicita=None):
    if explicita:
        return Path(explicita)
    candidatas = [p for p in pasta.iterdir()
                  if p.suffix.lower() in EXT_PLANILHA and not p.name.startswith("~$")]
    if not candidatas:
        raise SystemExit(f"Nenhuma planilha (.xlsx/.csv) encontrada em {pasta}")
    candidatas.sort(key=lambda p: p.stat().st_mtime, reverse=True)
    if len(candidatas) > 1:
        print(f"AVISO: {len(candidatas)} planilhas na pasta; usando a mais recente: {candidatas[0].name}")
    return candidatas[0]


def ler_planilha(caminho):
    """-> lista de dicts com as chaves de ALIASES (todas como texto)."""
    if caminho.suffix.lower() == ".csv":
        with open(caminho, newline="", encoding="utf-8-sig") as f:
            amostra = f.read(4096)
            f.seek(0)
            delim = ";" if amostra.count(";") > amostra.count(",") else ","
            linhas = [list(r) for r in csv.reader(f, delimiter=delim)]
    else:
        import openpyxl
        wb = openpyxl.load_workbook(caminho, data_only=True, read_only=True)
        linhas = [list(r) for r in wb.active.iter_rows(values_only=True)]
        wb.close()

    linhas = [l for l in linhas if any(c not in (None, "") for c in l)]
    if not linhas:
        raise SystemExit("A planilha está vazia.")

    cabecalho = [chave(c) if c is not None else "" for c in linhas[0]]
    colunas = {}
    for campo, nomes in ALIASES.items():
        for i, h in enumerate(cabecalho):
            if h in nomes:
                colunas[campo] = i
                break
    if "codigo" not in colunas and "nome_cn" not in colunas and "nome_pt" not in colunas:
        raise SystemExit("Cabeçalho não reconhecido. Colunas lidas: " + ", ".join(h for h in cabecalho if h))

    itens = []
    for l in linhas[1:]:
        item = {}
        for campo in ALIASES:
            i = colunas.get(campo)
            bruto = l[i] if i is not None and i < len(l) else None
            item[campo] = celula(bruto, preco=(campo == "preco"))
        if item["codigo"] or item["nome_cn"] or item["nome_pt"]:
            itens.append(item)
    return itens


# ----------------------------------------------------------------- imagens
def indexar_imagens(pasta):
    idx = {}
    for p in sorted(pasta.iterdir()):
        if p.suffix.lower() in EXT_IMAGEM and not p.stem.lower().startswith(PREFIXOS_RESERVADOS):
            idx[alnum(p.stem)] = p
    return idx


def achar_imagem(item, idx):
    for cand in (item["imagem"], item["codigo"], item["codigo2"]):
        if not cand:
            continue
        base = Path(cand).stem if Path(cand).suffix.lower() in EXT_IMAGEM else cand
        k = alnum(base)
        if k and k in idx:
            return idx[k]
    melhor = None
    for cand in (item["codigo"], item["codigo2"]):
        c = alnum(cand)
        if not c:
            continue
        for k, p in idx.items():
            if len(k) >= 4 and (k in c or c in k):
                if melhor is None or len(k) > len(melhor[0]):
                    melhor = (k, p)
    return melhor[1] if melhor else None


def foto_para_data_uri(caminho):
    """Redimensiona e comprime (JPEG) para o PDF ficar leve sem perder nitidez útil."""
    with Image.open(caminho) as im:
        im = ImageOps.exif_transpose(im)
        if im.mode in ("RGBA", "LA", "P"):
            im = im.convert("RGBA")
            fundo = Image.new("RGB", im.size, (255, 255, 255))
            fundo.paste(im, mask=im.split()[3])
            im = fundo
        else:
            im = im.convert("RGB")
        im.thumbnail((IMG_MAX_PX, IMG_MAX_PX), Image.LANCZOS)
        buf = io.BytesIO()
        im.save(buf, "JPEG", quality=IMG_QUALIDADE, optimize=True)
    return "data:image/jpeg;base64," + base64.b64encode(buf.getvalue()).decode()


def arquivo_para_data_uri(caminho):
    mime = {".png": "image/png", ".jpg": "image/jpeg", ".jpeg": "image/jpeg",
            ".webp": "image/webp"}.get(caminho.suffix.lower(), "image/png")
    return f"data:{mime};base64," + base64.b64encode(caminho.read_bytes()).decode()


def achar_opcional(pasta, prefixo):
    for p in sorted(pasta.iterdir()):
        if p.suffix.lower() in EXT_IMAGEM and p.stem.lower().startswith(prefixo):
            return p
    return None


# ----------------------------------------------------------------- tradução
def traduzir_itens(itens, usar_deepl=True):
    """Preenche nome_pt vazio: 1) planilha, 2) memória (SKU, depois nome_cn), 3) DeepL.
    Define item['origem_pt'] e item['revisar']. Atualiza a memória traducoes_pt.csv."""
    try:
        from traduzir_catalogo import (LOTE_DEEPL, gravar_memoria, ler_memoria,
                                       precisa_revisar, traduzir_lote_deepl)
    except ImportError:
        print("AVISO: traduzir_catalogo.py não encontrado ao lado deste script; sem tradução.")
        for it in itens:
            it["origem_pt"], it["revisar"] = ("planilha" if it["nome_pt"] else ""), ""
        return

    por_sku, por_nome_cn = ler_memoria(MEMORIA_CSV)
    a_traduzir = []
    for it in itens:
        it["revisar"] = ""
        if it["nome_pt"]:
            it["origem_pt"] = "planilha"
            continue
        if not it["nome_cn"]:
            it["origem_pt"] = ""
            continue
        achado = por_sku.get(it["codigo"].upper()) or por_nome_cn.get(it["nome_cn"])
        if achado and achado.get("nome_pt"):
            it["nome_pt"], it["origem_pt"] = achado["nome_pt"], "memória"
            it["revisar"] = "sim" if achado.get("revisar") == "sim" else ""
        else:
            a_traduzir.append(it)

    print(f"Nomes: {len(itens) - len(a_traduzir)} resolvidos (planilha/memória) | "
          f"{len(a_traduzir)} para o DeepL")
    if not a_traduzir:
        return

    chave_api = os.getenv("DEEPL_API_KEY")
    if not usar_deepl or not chave_api:
        motivo = "--sem-traducao" if not usar_deepl else "DEEPL_API_KEY não encontrada no .env"
        print(f"AVISO: {len(a_traduzir)} nomes ficam sem português ({motivo}).")
        for it in a_traduzir:
            it["origem_pt"] = ""
        return

    # nomes_cn repetidos na própria planilha são enviados uma única vez
    unicos = list(dict.fromkeys(it["nome_cn"] for it in a_traduzir))
    resultado = {}
    for i in range(0, len(unicos), LOTE_DEEPL):
        lote = unicos[i:i + LOTE_DEEPL]
        print(f"  traduzindo {i + 1}-{i + len(lote)} de {len(unicos)}...")
        for cn, pt in zip(lote, traduzir_lote_deepl(lote, chave_api)):
            resultado[cn] = pt

    for it in a_traduzir:
        pt = resultado[it["nome_cn"]]
        revisar, _ = precisa_revisar(it["nome_cn"], pt)
        it["nome_pt"], it["origem_pt"], it["revisar"] = pt, "deepl", "sim" if revisar else ""
        if it["codigo"]:
            por_sku[it["codigo"].upper()] = {
                "sku": it["codigo"].upper(), "nome_cn": it["nome_cn"], "nome_pt": pt,
                "origem": "deepl-novidades", "revisar": it["revisar"]}
    gravar_memoria(MEMORIA_CSV, por_sku)


# ----------------------------------------------------------------- montagem do HTML
def normalizar_montagem(txt):
    t = chave(txt)
    if not t:
        return "", ""
    if "desmont" in t or "散装" in txt:
        return "散装", "Desmontado"
    if "mont" in t or "包好" in txt:
        return "包好", "Montado"
    return "", txt.strip()


TEMPLATE = """<!doctype html>
<html lang="pt-BR"><head><meta charset="utf-8">
<style>
@page { size: A4; margin: 0; }
* { box-sizing: border-box; margin: 0; padding: 0; }
:root { --verde: {{ cor_verde }}; --card: {{ cor_card }}; }
html, body { font-family: "Montserrat", "Segoe UI", Arial, "Microsoft YaHei", "Noto Sans SC", sans-serif; color: #111; }
.pagina { width: 210mm; height: 296mm; display: flex; flex-direction: column; overflow: hidden;
          page-break-after: always; background: #fff; }
.pagina:last-child { page-break-after: auto; }

.topo { background: var(--verde); height: 33mm; border-radius: 0 0 12mm 12mm; display: flex;
        align-items: center; justify-content: space-between; padding: 0 12mm; }
.topo .logo { height: 17mm; }
.topo .logo-texto { font-size: 30pt; font-weight: 300; letter-spacing: 1.5mm; color: #fff; }
.topo .titulo { font-size: 31pt; font-weight: 900; letter-spacing: .3mm; color: #000; }
.img-faixa { width: 100%; display: block; }

.grade { flex: 1; min-height: 0; display: grid; grid-template-columns: repeat(3, 1fr);
         grid-template-rows: repeat(3, 1fr); gap: 3mm; padding: 5mm 7mm; }
.card { background: var(--card); border-radius: 3mm; padding: 2mm; display: flex; flex-direction: column;
        min-height: 0; overflow: hidden; }
.foto { flex: 1; min-height: 0; background: #fff; border-radius: 1.5mm; display: flex; }
.foto img { width: 100%; height: 100%; object-fit: contain; }
.faixa { background: var(--verde); border-radius: 1.8mm; text-align: center; margin-top: 1.2mm;
         padding: .9mm 1mm; font-weight: 800; font-size: 6.6pt; line-height: 1.15; }
.faixa small { display: block; font-size: 5.4pt; font-weight: 600; }
.faixa2 { display: flex; justify-content: space-between; font-size: 6pt; font-weight: 700; padding: .9mm 2mm; }
.nomes { padding: 1.2mm .5mm 0; font-size: 6.4pt; line-height: 1.25; font-weight: 700; }
.nomes .cn { font-weight: 600; }

.rodape { margin-top: auto; background: var(--verde); border-radius: 10mm 10mm 0 0; height: 31mm;
          padding: 4mm 8mm 0; text-align: center; }
.contatos { display: flex; justify-content: space-between; align-items: center; color: #fff;
            font-weight: 800; font-size: 9.5pt; }
.contatos span { display: inline-flex; align-items: center; gap: 1.5mm; }
.contatos svg { width: 6mm; height: 6mm; fill: none; stroke: #fff; stroke-width: 2; }
.contatos .atacado { font-size: 7.5pt; line-height: 1.2; text-align: left; }
.slogan { margin-top: 3.5mm; font-size: 10.5pt; font-weight: 600; color: #000; }
.slogan-zh { font-size: 9pt; }
</style></head><body>
{% for pagina in paginas %}
<section class="pagina">
  {% if cabecalho_uri %}<img class="img-faixa" src="{{ cabecalho_uri }}">
  {% else %}
  <div class="topo">
    {% if logo_uri %}<img class="logo" src="{{ logo_uri }}">{% else %}<div class="logo-texto">LUKTON</div>{% endif %}
    <div class="titulo">{{ titulo }}</div>
  </div>
  {% endif %}

  <div class="grade">
  {% for c in pagina %}
    <div class="card">
      <div class="foto">{% if c.foto %}<img src="{{ c.foto }}">{% endif %}</div>
      <div class="faixa">{{ c.codigo_exibido }}
        {% if c.mont_pt %}<small>{% if c.mont_zh %}{{ c.mont_zh }} / {% endif %}{{ c.mont_pt }}</small>{% endif %}
      </div>
      <div class="faixa faixa2"><span>PCS/CX: {{ c.pcs_cx }}</span><span>Unid./CX: {{ c.preco }}</span></div>
      <div class="nomes">
        {% if c.nome_cn %}<div class="cn">{{ c.nome_cn }}</div>{% endif %}
        <div>{{ c.nome_pt }}</div>
      </div>
    </div>
  {% endfor %}
  </div>

  {% if rodape_uri %}<img class="img-faixa" style="margin-top:auto" src="{{ rodape_uri }}">
  {% else %}
  <div class="rodape">
    <div class="contatos">
      <span><svg viewBox="0 0 24 24"><path d="M12 3a9 9 0 0 0-7.7 13.6L3 21l4.5-1.2A9 9 0 1 0 12 3z"/></svg>{{ whatsapp }}</span>
      <span><svg viewBox="0 0 24 24"><rect x="3" y="3" width="18" height="18" rx="5"/><circle cx="12" cy="12" r="4"/></svg>{{ instagram }}</span>
      <span class="atacado">{{ aviso_pt }}<br>{{ aviso_zh }}</span>
    </div>
    <div class="slogan">{{ slogan_pt }}<div class="slogan-zh">{{ slogan_zh }}</div></div>
  </div>
  {% endif %}
</section>
{% endfor %}
</body></html>"""


def montar_html(cards, logo_uri, cabecalho_uri, rodape_uri):
    paginas = [cards[i:i + CARDS_POR_PAGINA] for i in range(0, len(cards), CARDS_POR_PAGINA)]
    env = Environment(autoescape=select_autoescape(["html"], default_for_string=True))
    return env.from_string(TEMPLATE).render(
        paginas=paginas, titulo=TITULO, logo_uri=logo_uri, cabecalho_uri=cabecalho_uri,
        rodape_uri=rodape_uri, cor_verde=COR_VERDE, cor_card=COR_CARD, whatsapp=WHATSAPP,
        instagram=INSTAGRAM, aviso_pt=AVISO_PT, aviso_zh=AVISO_ZH,
        slogan_pt=SLOGAN_PT, slogan_zh=SLOGAN_ZH)


def gerar_pdf(html, caminho_pdf):
    from playwright.sync_api import sync_playwright
    with sync_playwright() as p:
        navegador = p.chromium.launch()
        pagina = navegador.new_page()
        pagina.set_content(html, wait_until="load")
        pagina.evaluate("document.fonts.ready.then(() => true)")
        pagina.pdf(path=str(caminho_pdf), format="A4", print_background=True,
                   prefer_css_page_size=True,
                   margin={"top": "0", "right": "0", "bottom": "0", "left": "0"})
        navegador.close()


# ----------------------------------------------------------------- principal
def main():
    ap = argparse.ArgumentParser(description="Gera o catálogo de novidades a partir de uma pasta.")
    ap.add_argument("--pasta", default=PASTA_BASE_PADRAO, help="pasta base com planilha e imagens")
    ap.add_argument("--planilha", help="caminho da planilha (padrão: a mais recente da pasta)")
    ap.add_argument("--saida", default=PASTA_SAIDA)
    ap.add_argument("--sem-traducao", action="store_true", help="não chama o DeepL")
    ap.add_argument("--html", action="store_true", help="salva também o HTML gerado")
    a = ap.parse_args()

    pasta = Path(a.pasta)
    if not pasta.is_dir():
        raise SystemExit(f"Pasta não encontrada: {pasta.resolve()}")

    planilha = localizar_planilha(pasta, a.planilha)
    itens = ler_planilha(planilha)
    idx = indexar_imagens(pasta)
    print(f"Planilha: {planilha.name} | {len(itens)} produtos | {len(idx)} imagens na pasta")

    traduzir_itens(itens, usar_deepl=not a.sem_traducao)

    cards, relatorio = [], []
    for it in itens:
        avisos = []
        foto_path = achar_imagem(it, idx)
        foto = None
        if foto_path:
            try:
                foto = foto_para_data_uri(foto_path)
            except Exception as e:  # imagem corrompida não derruba o catálogo inteiro
                avisos.append(f"erro ao abrir imagem: {e}")
        else:
            avisos.append("sem imagem")
        if not it["nome_pt"]:
            avisos.append("sem nome em português")
        if it["revisar"]:
            avisos.append("tradução a revisar")
        if not it["preco"]:
            it["preco"] = "00.00"
        if not it["pcs_cx"]:
            avisos.append("sem PCS/CX")

        mont_zh, mont_pt = normalizar_montagem(it["montagem"])
        codigo_exibido = " / ".join(c for c in (it["codigo"], it["codigo2"]) if c)
        cards.append({
            "foto": foto, "codigo_exibido": codigo_exibido, "mont_zh": mont_zh, "mont_pt": mont_pt,
            "pcs_cx": it["pcs_cx"] or "-", "preco": it["preco"],
            "nome_cn": it["nome_cn"], "nome_pt": it["nome_pt"],
        })
        relatorio.append([it["codigo"], foto_path.name if foto_path else "", it["nome_cn"],
                          it["nome_pt"], it.get("origem_pt", ""), "; ".join(avisos)])

    logo = achar_opcional(pasta, "logo")
    cab = achar_opcional(pasta, "cabecalho")
    rod = achar_opcional(pasta, "rodape")
    html = montar_html(
        cards,
        arquivo_para_data_uri(logo) if logo else None,
        arquivo_para_data_uri(cab) if cab else None,
        arquivo_para_data_uri(rod) if rod else None,
    )

    destino = Path(a.saida) / datetime.now().strftime("%Y-%m-%d_%H%M%S")
    destino.mkdir(parents=True, exist_ok=True)
    if a.html:
        (destino / "novidades.html").write_text(html, encoding="utf-8")
    pdf = destino / "novidades.pdf"
    gerar_pdf(html, pdf)

    with open(destino / "relatorio.csv", "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["codigo", "imagem_usada", "nome_cn", "nome_pt", "origem_pt", "avisos"])
        w.writerows(relatorio)

    com_aviso = sum(1 for r in relatorio if r[5])
    paginas = -(-len(cards) // CARDS_POR_PAGINA)
    print(f"\nPDF gerado: {pdf} ({len(cards)} produtos em {paginas} página(s))")
    print(f"Produtos com aviso: {com_aviso} -> veja {destino / 'relatorio.csv'}")


if __name__ == "__main__":
    sys.exit(main())