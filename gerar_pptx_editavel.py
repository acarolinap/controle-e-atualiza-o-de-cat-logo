"""Gera o catálogo Lukton (geral ou novidades) em PowerPoint (.pptx) 100% editável.

Modos de uso:
  # 1. Catálogo geral (lê direto do banco, visual templates/catalogo.html):
  python gerar_pptx_editavel.py --paginas 1-5
  python gerar_pptx_editavel.py
  python gerar_pptx_editavel.py --logo "caminho\\logo.png"

  # 2. Catálogo de NOVIDADES (lê pasta de saida_novidades, novidades.html ou novidades.pdf):
  python gerar_pptx_editavel.py "D:\\Sistemas\\controle-e-atualiza-o-de-cat-logo\\saida_novidades\\2026-12-04_140459"
  python gerar_pptx_editavel.py "saida_novidades\\2026-12-04_140459" --layout catalogo
  python gerar_pptx_editavel.py "saida_novidades\\2026-12-04_140459" --saida "novidades.pptx"
"""
import argparse
import base64
import hashlib
import io
import math
import re
from html.parser import HTMLParser
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls
from pptx.util import Mm, Pt

import fase3_gerador as f3

# ----------------------------------------------------------------- escala (96 dpi -> pt)
SLIDE_W_MM = 210.0
SLIDE_H_MM = 297.0
SLIDE_W_PX = SLIDE_W_MM / 25.4 * 96.0      # 793.70 px
SLIDE_H_PX = SLIDE_H_MM / 25.4 * 96.0      # 1122.52 px


def px(valor):
    """Converte pixels CSS (96 dpi) para pontos PowerPoint (72 dpi)."""
    return Pt(valor * 0.75)


def mm_px(valor_mm):
    """Converte milímetros para pixels CSS (96 dpi)."""
    return valor_mm / 25.4 * 96.0


def pt_css(valor_px):
    """Tamanho de fonte CSS em px convertido para Pt."""
    return Pt(valor_px * 0.75)


# ----------------------------------------------------------------- cores do catalogo.html
HEX_VERDE_TOPO = "A4FB2F"
HEX_VERDE_BASE = "8CF01C"
HEX_VERDE_FAIXA_1 = "BCFF58"
HEX_VERDE_FAIXA_2 = "8EF31F"
HEX_VERDE_SOMBRA = "A8FF3C"

COR_VERDE_SOMBRA = RGBColor(0xA8, 0xFF, 0x3C)
COR_VERDE_PRECO = RGBColor(0x8C, 0xF0, 0x1C)
COR_VERMELHO = RGBColor(0xE3, 0x00, 0x1B)
COR_CONTORNO = RGBColor(0x11, 0x11, 0x11)
COR_BRANCO = RGBColor(0xFF, 0xFF, 0xFF)
COR_SKU = RGBColor(0x1F, 0x1F, 0x1F)
COR_CINZA_TEXTO = RGBColor(0x4A, 0x4A, 0x4A)
COR_PCS = RGBColor(0x44, 0x44, 0x44)
COR_MOEDA = RGBColor(0x55, 0x55, 0x55)
COR_ANTIGO = RGBColor(0x6B, 0x6B, 0x6B)
COR_SELO_TITULO = RGBColor(0x55, 0x55, 0x55)
COR_SELO_SUB = RGBColor(0x88, 0x88, 0x88)
COR_SEM_FOTO = RGBColor(0xAA, 0xAA, 0xAA)

# Cores do novidades_template.html
COR_NOV_VERDE = RGBColor(0xA3, 0xDC, 0x00)
COR_NOV_CARD = RGBColor(0xE4, 0xF4, 0xC2)

FONTE_PT = "Montserrat"
FONTE_CN = "Microsoft YaHei"
FONTE_NOV_TITULO = "Rockorn"
FONTE_NOV_CARD = "Montserrat"

CJK_RE = re.compile(r"[\u2e80-\u9fff\uf900-\ufaff\uff00-\uffef]")
ICONES_CACHE_DIR = Path(f3.SAIDA_DIR) / "icones_pptx"

# Exatos SVGs do templates/catalogo.html
SVGS_CATALOGO = {
    "whatsapp": (
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 32 32" width="124" height="124">'
        '<defs><filter id="s" x="-20%" y="-20%" width="140%" height="140%">'
        '<feDropShadow dx="0" dy="0" stdDeviation="0.8" flood-color="#000"/>'
        '<feDropShadow dx="1" dy="1" stdDeviation="0" flood-color="#000"/></filter></defs>'
        '<g fill="none" stroke="#fff" stroke-width="2" stroke-linecap="round" '
        'stroke-linejoin="round" filter="url(#s)">'
        '<path d="M16 4a12 12 0 0 0-10.3 18l-1.7 6 6.2-1.6A12 12 0 1 0 16 4z"/>'
        '<path d="M11.5 10.5c.5-.6 1.3-.5 1.6.2l.8 1.8c.2.5 0 1-.4 1.4l-.5.5c.9 1.7 2.3 3 4 3.9'
        'l.6-.6c.4-.4.9-.5 1.4-.3l1.7.8c.7.3.8 1.1.3 1.7-1 1.3-2.5 1.6-4.3 1-3.3-1.2-6-3.9-7-7.2'
        '-.4-1.4 0-2.7 1.8-4.4z"/></g></svg>'
    ),
    "instagram": (
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 32 32" width="124" height="124">'
        '<defs><filter id="s" x="-20%" y="-20%" width="140%" height="140%">'
        '<feDropShadow dx="0" dy="0" stdDeviation="0.8" flood-color="#000"/>'
        '<feDropShadow dx="1" dy="1" stdDeviation="0" flood-color="#000"/></filter></defs>'
        '<g fill="none" stroke="#fff" stroke-width="2" stroke-linecap="round" '
        'stroke-linejoin="round" filter="url(#s)">'
        '<rect x="5" y="5" width="22" height="22" rx="6"/>'
        '<circle cx="16" cy="16" r="5.2"/>'
        '<circle cx="22.2" cy="9.8" r="1" fill="#fff"/></g></svg>'
    ),
    "atacado": (
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 32 32" width="124" height="124">'
        '<defs><filter id="s" x="-20%" y="-20%" width="140%" height="140%">'
        '<feDropShadow dx="0" dy="0" stdDeviation="0.8" flood-color="#000"/>'
        '<feDropShadow dx="1" dy="1" stdDeviation="0" flood-color="#000"/></filter></defs>'
        '<g fill="none" stroke="#fff" stroke-width="2" stroke-linecap="round" '
        'stroke-linejoin="round" filter="url(#s)">'
        '<path d="M7 10h18l1.5 17h-21z"/>'
        '<path d="M11.5 14V9a4.5 4.5 0 0 1 9 0v5"/></g></svg>'
    ),
    "selo_segura": (
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 32 32" width="104" height="104">'
        '<g fill="none" stroke="#8a8a8a" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">'
        '<path d="M16 4l9 3.5v7c0 6-4 10.5-9 13-5-2.5-9-7-9-13v-7z"/>'
        '<path d="M12 15.5l3 3 5-6"/></g></svg>'
    ),
    "selo_qualidade": (
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 32 32" width="104" height="104">'
        '<g fill="none" stroke="#8a8a8a" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">'
        '<circle cx="16" cy="13" r="7"/>'
        '<path d="M12 19l-2 9 6-3 6 3-2-9"/>'
        '<path d="M13 13l2 2 4-4"/></g></svg>'
    ),
    "selo_envio": (
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 32 32" width="104" height="104">'
        '<g fill="none" stroke="#8a8a8a" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">'
        '<path d="M3 8h16v13H3z"/>'
        '<path d="M19 12h5l4 4v5h-9z"/>'
        '<circle cx="9" cy="23" r="2.5"/>'
        '<circle cx="23" cy="23" r="2.5"/></g></svg>'
    ),
}


# ----------------------------------------------------------------- renderização de ícones SVG (1x cache)
def preparar_icones_e_logo(logo_path):
    """Renderiza os 6 ícones SVG do catalogo.html (e logo .svg se houver) para PNG transparente."""
    ICONES_CACHE_DIR.mkdir(parents=True, exist_ok=True)
    caminhos = {nome: ICONES_CACHE_DIR / f"{nome}.png" for nome in SVGS_CATALOGO}
    faltam = [nome for nome, p in caminhos.items() if not p.is_file()]

    logo_png = None
    precisa_logo_svg = bool(logo_path and logo_path.suffix.lower() == ".svg")
    if precisa_logo_svg:
        logo_png = ICONES_CACHE_DIR / "logo_raster.png"

    if faltam or (precisa_logo_svg and not logo_png.is_file()):
        try:
            from playwright.sync_api import sync_playwright

            with sync_playwright() as p:
                browser = p.chromium.launch(headless=True)
                page = browser.new_page(viewport={"width": 400, "height": 400})
                for nome in faltam:
                    svg = SVGS_CATALOGO[nome]
                    page.set_content(
                        f'<html><body style="margin:0;background:transparent;display:inline-block">{svg}</body></html>'
                    )
                    page.locator("svg").screenshot(path=str(caminhos[nome]), omit_background=True)
                if precisa_logo_svg and not logo_png.is_file():
                    svg_txt = logo_path.read_text(encoding="utf-8", errors="ignore")
                    page.set_content(
                        f'<html><body style="margin:0;background:transparent;display:inline-block">'
                        f'<div id="w" style="width:420px">{svg_txt}</div></body></html>'
                    )
                    page.locator("#w").screenshot(path=str(logo_png), omit_background=True)
                browser.close()
        except Exception as erro:
            print(f"  aviso: não foi possível rasterizar ícones SVG via Playwright ({erro}).")

    icones_ok = {k: v for k, v in caminhos.items() if v.is_file()}
    logo_final = logo_png if (precisa_logo_svg and logo_png and logo_png.is_file()) else logo_path
    return icones_ok, logo_final


# ----------------------------------------------------------------- dados (banco)
def preparar_produtos_pptx(linhas):
    produtos = []
    for r in linhas:
        status_pt, status_cn = f3.status_para_rotulos(r.get("status_montagem"))
        promo = r.get("preco_promocional")
        com_preco_promo = promo is not None and float(promo) > 0
        img_raw = r.get("imagem")
        img_path = Path(img_raw) if img_raw and Path(img_raw).is_file() else None
        produtos.append({
            "pagina": r["pagina"],
            "sku": r.get("sku"),
            "secao": (r.get("secao") or "").strip().lower() or None,
            "nome_pt": f3.limpar_texto(r.get("nome_pt")),
            "nome_cn": f3.limpar_texto(r.get("nome_cn")),
            "pcs_cx": r.get("pcs_cx"),
            "promocional": com_preco_promo,
            "preco_fmt": f3.formatar_preco(promo if com_preco_promo else r.get("preco_brl")),
            "preco_raw": f3.formatar_preco(promo if com_preco_promo else r.get("preco_brl")),
            "preco_antigo_fmt": f3.formatar_preco(r.get("preco_brl")) if com_preco_promo else None,
            "status_pt": status_pt,
            "status_cn": status_cn,
            "imagem_path": img_path,
            "imagem_bytes": None,
        })
    return produtos


# ----------------------------------------------------------------- dados (novidades HTML / PDF)
def _decodificar_data_uri(src):
    if not src or not src.startswith("data:"):
        return None
    if "," not in src:
        return None
    _, b64 = src.split(",", 1)
    try:
        return base64.b64decode(b64)
    except Exception:
        return None


def _quebrar_status_novidades(texto):
    t = re.sub(r"\s+", " ", str(texto or "")).strip()
    if not t:
        return None, None
    status_pt, status_cn = None, None
    partes = [p.strip() for p in t.split("/") if p.strip()]
    for parte in partes:
        if CJK_RE.search(parte):
            status_cn = parte
        else:
            status_pt = parte
    if not status_pt and status_cn:
        if "包好" in status_cn:
            status_pt = "Montado"
        elif "散装" in status_cn:
            status_pt = "Desmontado"
    if status_pt and not status_cn:
        low = status_pt.lower()
        if "desmont" in low:
            status_cn = "散装"
        elif "mont" in low:
            status_cn = "包好"
    return status_pt, status_cn


def _normalizar_preco_novidades(raw):
    t = re.sub(r"\s+", " ", str(raw or "")).strip()
    if not t:
        return "", None
    limpo = t.replace("R$", "").strip()
    num_str = limpo.replace(",", ".")
    try:
        val = float(num_str)
        return limpo, f3.formatar_preco(val)
    except ValueError:
        return limpo, limpo.replace(".", ",")


class _NovidadesHTMLParser(HTMLParser):
    """Lê novidades.html gerado pelo gerar_novidades.py (suporta template antigo e novo)."""
    VOID_TAGS = {"img", "br", "hr", "meta", "link", "input"}

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self._stack = []
        self.paginas = []
        self._pagina = None
        self._card = None
        self._em_faixa2_span = False

    def _tem_ancestral_classe(self, classe):
        return any(classe in cls for _, cls in self._stack)

    def _tem_ancestral_tag(self, tag):
        return any(t == tag for t, _ in self._stack)

    def handle_starttag(self, tag, attrs):
        attr_map = dict(attrs)
        classes = set((attr_map.get("class") or "").split())

        if tag == "section" and "pagina" in classes:
            self._pagina = {"produtos": [], "cabecalho_bytes": None, "rodape_bytes": None}
            self.paginas.append(self._pagina)

        if self._pagina is not None and tag in ("div", "article") and "card" in classes:
            self._card = {
                "codigo_parts": [],
                "status_parts": [],
                "faixa2_spans": [],
                "nome_cn_parts": [],
                "nome_pt_parts": [],
                "imagem_bytes": None,
            }

        if tag == "img" and self._pagina is not None:
            dados = _decodificar_data_uri(attr_map.get("src", ""))
            if dados:
                if self._card is not None and self._tem_ancestral_classe("foto"):
                    self._card["imagem_bytes"] = dados
                elif "img-faixa" in classes or self._card is None:
                    alt = (attr_map.get("alt") or "").lower()
                    if "rodap" in alt or "img-rodape" in classes or len(self._pagina["produtos"]) > 0:
                        self._pagina["rodape_bytes"] = dados
                    else:
                        self._pagina["cabecalho_bytes"] = dados

        if self._card is not None and tag == "span" and self._tem_ancestral_classe("faixa2"):
            self._card["faixa2_spans"].append([])
            self._em_faixa2_span = True

        if tag not in self.VOID_TAGS:
            self._stack.append((tag, classes))

    def handle_data(self, data):
        if self._card is None or not data:
            return
        txt = data
        if self._em_faixa2_span and self._card["faixa2_spans"]:
            self._card["faixa2_spans"][-1].append(txt)
            return

        if self._tem_ancestral_classe("nomes"):
            if self._tem_ancestral_classe("cn"):
                self._card["nome_cn_parts"].append(txt)
            else:
                self._card["nome_pt_parts"].append(txt)
            return

        em_bloco_codigo = self._tem_ancestral_classe("codigo") or (
            self._tem_ancestral_classe("faixa") and not self._tem_ancestral_classe("faixa2")
        )
        if em_bloco_codigo:
            if self._tem_ancestral_tag("small"):
                self._card["status_parts"].append(txt)
            else:
                self._card["codigo_parts"].append(txt)

    def handle_endtag(self, tag):
        if tag == "span" and self._em_faixa2_span:
            self._em_faixa2_span = False

        fechado_cls = set()
        while self._stack:
            t, cls = self._stack.pop()
            if t == tag:
                fechado_cls = cls
                break

        if self._card is not None and "card" in fechado_cls:
            self._finalizar_card()
            self._card = None

        if self._pagina is not None and tag == "section" and "pagina" in fechado_cls:
            self._pagina = None

    def _finalizar_card(self):
        c = self._card
        sku = re.sub(r"\s+", " ", "".join(c["codigo_parts"])).strip()
        status_pt, status_cn = _quebrar_status_novidades("".join(c["status_parts"]))

        pcs_cx = None
        preco_txt = ""
        for sp in c["faixa2_spans"]:
            s = re.sub(r"\s+", " ", "".join(sp)).strip()
            m_pcs = re.search(r"PCS\s*/?\s*CX\s*:\s*(.*)", s, re.I)
            m_pre = re.search(r"Unid\.?\s*/?\s*CX\s*:\s*(.*)", s, re.I)
            if m_pcs:
                pcs_cx = m_pcs.group(1).strip() or None
            elif m_pre:
                preco_txt = m_pre.group(1).strip()

        preco_raw, preco_fmt = _normalizar_preco_novidades(preco_txt)
        nome_cn = re.sub(r"\s+", " ", "".join(c["nome_cn_parts"])).strip()
        nome_pt = re.sub(r"\s+", " ", "".join(c["nome_pt_parts"])).strip()

        self._pagina["produtos"].append({
            "pagina": len(self.paginas),
            "sku": sku or None,
            "secao": "novidades",
            "nome_pt": nome_pt,
            "nome_cn": nome_cn,
            "pcs_cx": pcs_cx,
            "promocional": False,
            "preco_raw": preco_raw,
            "preco_fmt": preco_fmt,
            "preco_antigo_fmt": None,
            "status_pt": status_pt,
            "status_cn": status_cn,
            "imagem_path": None,
            "imagem_bytes": c["imagem_bytes"],
        })


def ler_novidades_html(caminho_html):
    parser = _NovidadesHTMLParser()
    parser.feed(Path(caminho_html).read_text(encoding="utf-8", errors="ignore"))
    paginas = []
    for idx, pg in enumerate(parser.paginas, 1):
        if pg["produtos"]:
            paginas.append({
                "pagina": idx,
                "secao": "novidades",
                "titulo": "NOVIDADES",
                "produtos": pg["produtos"],
                "cabecalho_bytes": pg["cabecalho_bytes"],
                "rodape_bytes": pg["rodape_bytes"],
            })
    return paginas


def ler_novidades_pdf(caminho_pdf):
    """Fallback quando novidades.html não foi salvo: lê grade 3x3, textos e imagens do novidades.pdf."""
    import pymupdf

    doc = pymupdf.open(caminho_pdf)
    paginas = []
    try:
        for num_pg, page in enumerate(doc, 1):
            pw, ph = page.rect.width, page.rect.height
            cab_bytes, rod_bytes = None, None
            cab_y1, rod_y0 = 75.0, ph - 75.0
            imgs_prod = []

            for info in page.get_image_info(xrefs=True):
                xref = info.get("xref")
                bbox = info.get("bbox")
                if not xref or not bbox:
                    continue
                x0, y0, x1, y1 = bbox
                w, h = x1 - x0, y1 - y0
                if w <= 2 or h <= 2:
                    continue
                try:
                    raw = doc.extract_image(xref)["image"]
                except Exception:
                    continue

                if w > pw * 0.65 and y0 < ph * 0.16:
                    cab_bytes = raw
                    cab_y1 = max(cab_y1, y1)
                elif w > pw * 0.65 and y1 > ph * 0.84:
                    rod_bytes = raw
                    rod_y0 = min(rod_y0, y0)
                else:
                    imgs_prod.append((x0, y0, x1, y1, w * h, raw))

            margin_x = 10.0
            cell_w = (pw - 2.0 * margin_x) / 3.0
            cell_h = max(1.0, (rod_y0 - cab_y1) / 3.0)

            celulas_txt = {(r, c): [] for r in range(3) for c in range(3)}
            celulas_img = {(r, c): [] for r in range(3) for c in range(3)}

            for x0, y0, x1, y1, area, raw in imgs_prod:
                cx, cy = (x0 + x1) / 2.0, (y0 + y1) / 2.0
                if cy < cab_y1 - 5 or cy > rod_y0 + 5:
                    continue
                col = max(0, min(2, int((cx - margin_x) / cell_w)))
                lin = max(0, min(2, int((cy - cab_y1) / cell_h)))
                celulas_img[(lin, col)].append((area, raw))

            for bloco in page.get_text("dict").get("blocks", []):
                if bloco.get("type") != 0:
                    continue
                for linha in bloco.get("lines", []):
                    x0, y0, x1, y1 = linha["bbox"]
                    cx, cy = (x0 + x1) / 2.0, (y0 + y1) / 2.0
                    if cy < cab_y1 - 3 or cy > rod_y0 + 3:
                        continue
                    txt = "".join(sp.get("text", "") for sp in linha.get("spans", [])).strip()
                    if not txt:
                        continue
                    col = max(0, min(2, int((cx - margin_x) / cell_w)))
                    lin = max(0, min(2, int((cy - cab_y1) / cell_h)))
                    celulas_txt[(lin, col)].append((y0, x0, txt))

            produtos_pg = []
            for lin in range(3):
                for col in range(3):
                    linhas_c = sorted(celulas_txt[(lin, col)], key=lambda t: (round(t[0], 1), t[1]))
                    imgs_c = sorted(celulas_img[(lin, col)], key=lambda t: t[0], reverse=True)
                    if not linhas_c and not imgs_c:
                        continue

                    # Agrupa spans na mesma linha Y (ex: PCS/CX à esquerda e Unid./CX à direita)
                    agrupadas = []
                    for y0, x0, txt in linhas_c:
                        if agrupadas and abs(y0 - agrupadas[-1][0]) <= 3.5:
                            agrupadas[-1][1] += "  " + txt
                        else:
                            agrupadas.append([y0, txt])

                    idx_barra = None
                    pcs_cx, preco_txt = None, ""
                    for i, (_, txt) in enumerate(agrupadas):
                        if re.search(r"PCS\s*/?\s*CX|Unid\.?\s*/?\s*CX", txt, re.I):
                            idx_barra = i
                            m_pcs = re.search(r"PCS\s*/?\s*CX\s*:\s*([^\s]+)", txt, re.I)
                            m_pre = re.search(r"Unid\.?\s*/?\s*CX\s*:\s*([^\s]+)", txt, re.I)
                            if m_pcs:
                                pcs_cx = m_pcs.group(1).strip()
                            if m_pre:
                                preco_txt = m_pre.group(1).strip()
                            break

                    acima = [t for _, t in (agrupadas[:idx_barra] if idx_barra is not None else agrupadas[:2])]
                    abaixo = [t for _, t in (agrupadas[idx_barra + 1:] if idx_barra is not None else agrupadas[2:])]

                    sku = acima[0] if acima else None
                    status_raw = " ".join(acima[1:]) if len(acima) > 1 else ""
                    status_pt, status_cn = _quebrar_status_novidades(status_raw)

                    nome_cn = " ".join(t for t in abaixo if CJK_RE.search(t)).strip()
                    nome_pt = " ".join(t for t in abaixo if not CJK_RE.search(t)).strip()
                    preco_raw, preco_fmt = _normalizar_preco_novidades(preco_txt)

                    produtos_pg.append({
                        "pagina": num_pg,
                        "sku": sku,
                        "secao": "novidades",
                        "nome_pt": nome_pt,
                        "nome_cn": nome_cn,
                        "pcs_cx": pcs_cx,
                        "promocional": False,
                        "preco_raw": preco_raw,
                        "preco_fmt": preco_fmt,
                        "preco_antigo_fmt": None,
                        "status_pt": status_pt,
                        "status_cn": status_cn,
                        "imagem_path": None,
                        "imagem_bytes": imgs_c[0][1] if imgs_c else None,
                    })

            if produtos_pg:
                paginas.append({
                    "pagina": num_pg,
                    "secao": "novidades",
                    "titulo": "NOVIDADES",
                    "produtos": produtos_pg,
                    "cabecalho_bytes": cab_bytes,
                    "rodape_bytes": rod_bytes,
                })
    finally:
        doc.close()
    return paginas


def carregar_paginas_novidades(origem_path):
    p = Path(origem_path)
    if not p.exists():
        raise SystemExit(f"Caminho não encontrado: {p.resolve()}")

    if p.is_dir():
        html = p / "novidades.html"
        if not html.is_file():
            htmls = sorted(p.glob("*.html"))
            html = htmls[0] if htmls else None
        if html and html.is_file():
            print(f"Lendo novidades do HTML: {html}")
            return ler_novidades_html(html)

        pdf = p / "novidades.pdf"
        if not pdf.is_file():
            pdfs = sorted(p.glob("*.pdf"))
            pdf = pdfs[0] if pdfs else None
        if pdf and pdf.is_file():
            print(f"Lendo novidades do PDF (sem novidades.html na pasta): {pdf}")
            return ler_novidades_pdf(pdf)

        raise SystemExit(f"Nenhum novidades.html ou novidades.pdf encontrado em: {p.resolve()}")

    if p.suffix.lower() in (".html", ".htm"):
        print(f"Lendo novidades do HTML: {p}")
        return ler_novidades_html(p)
    if p.suffix.lower() == ".pdf":
        print(f"Lendo novidades do PDF: {p}")
        return ler_novidades_pdf(p)

    raise SystemExit(f"Formato não suportado para entrada de novidades: {p.name}")


# ----------------------------------------------------------------- helpers OpenXML / PPTX
def _sem_sombra(shape):
    shape.shadow.inherit = False


def _set_gradiente_vertical(shape, stops, rot_with_shape=True):
    """Aplica gradiente vertical (topo -> base) nativo do PowerPoint."""
    spPr = shape._element.spPr
    for tag in ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"):
        el = spPr.find(f"{{http://schemas.openxmlformats.org/drawingml/2006/main}}{tag}")
        if el is not None:
            spPr.remove(el)
    gs_xml = "".join(
        f'<a:gs pos="{int(round(pos * 1000))}"><a:srgbClr val="{cor}"/></a:gs>'
        for pos, cor in stops
    )
    rot_attr = "1" if rot_with_shape else "0"
    grad = parse_xml(
        f'<a:gradFill {nsdecls("a")} rotWithShape="{rot_attr}">'
        f'<a:gsLst>{gs_xml}</a:gsLst>'
        f'<a:lin ang="5400000" scaled="1"/>'
        f'</a:gradFill>'
    )
    ln = spPr.find("{http://schemas.openxmlformats.org/drawingml/2006/main}ln")
    if ln is not None:
        spPr.insert(list(spPr).index(ln), grad)
    else:
        spPr.append(grad)


def _aplicar_contorno_texto(run, hex_cor="111111", largura_pt=0.75, sombra_escura=False):
    """Aplica contorno editável (a:ln) na ordem correta do schema OpenXML."""
    rPr = run._r.get_or_add_rPr()
    ns_a = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    antigo_ln = rPr.find(f"{ns_a}ln")
    if antigo_ln is not None:
        rPr.remove(antigo_ln)
    w_emu = int(round(largura_pt * 12700))
    ln = parse_xml(
        f'<a:ln {nsdecls("a")} w="{w_emu}" cap="rnd">'
        f'<a:solidFill><a:srgbClr val="{hex_cor}"/></a:solidFill>'
        f'<a:round/>'
        f'</a:ln>'
    )
    rPr.insert(0, ln)

    if sombra_escura:
        antigo_ef = rPr.find(f"{ns_a}effectLst")
        if antigo_ef is not None:
            rPr.remove(antigo_ef)
        ef = parse_xml(
            f'<a:effectLst {nsdecls("a")}>'
            f'<a:outerShdw blurRad="12700" dist="19050" dir="2700000" algn="tl" rotWithShape="0">'
            f'<a:srgbClr val="111111"><a:alpha val="90000"/></a:srgbClr>'
            f'</a:outerShdw></a:effectLst>'
        )
        filhos = list(rPr)
        idx = 1
        for i, ch in enumerate(filhos):
            if ch.tag in (f"{ns_a}solidFill", f"{ns_a}noFill", f"{ns_a}gradFill"):
                idx = i + 1
                break
        rPr.insert(idx, ef)


def _add_forma(slide, tipo, x_px, y_px, w_px, h_px, fill_rgb=None,
               gradiente=None, raio=None, rotacao=0, rot_grad=True):
    sh = slide.shapes.add_shape(tipo, px(x_px), px(y_px), px(w_px), px(h_px))
    if raio is not None and sh.adjustments:
        sh.adjustments[0] = raio
    if rotacao:
        sh.rotation = rotacao
    if gradiente:
        _set_gradiente_vertical(sh, gradiente, rot_with_shape=rot_grad)
    elif fill_rgb is not None:
        sh.fill.solid()
        sh.fill.fore_color.rgb = fill_rgb
    else:
        sh.fill.background()
    sh.line.fill.background()
    _sem_sombra(sh)
    return sh


def _config_tf(tf, anchor=MSO_ANCHOR.MIDDLE, mx_px=0.0, my_px=0.0):
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = px(mx_px)
    tf.margin_right = px(mx_px)
    tf.margin_top = px(my_px)
    tf.margin_bottom = px(my_px)


def _add_run(p, texto, tam_px, cor, negrito=False, fonte=FONTE_PT,
             contorno_hex=None, contorno_pt=0.75, sombra=False, tachado=False):
    r = p.add_run()
    r.text = texto
    r.font.name = fonte
    r.font.size = pt_css(tam_px)
    r.font.bold = negrito
    r.font.color.rgb = cor
    if tachado:
        r._r.get_or_add_rPr().set("strike", "sngStrike")
    if contorno_hex:
        _aplicar_contorno_texto(r, contorno_hex, contorno_pt, sombra_escura=sombra)
    return r


def _add_caixa_linhas(slide, x_px, y_px, w_px, h_px, linhas, alinhamento=PP_ALIGN.CENTER,
                      anchor=MSO_ANCHOR.MIDDLE, mx_px=0.0, my_px=0.0):
    tb = slide.shapes.add_textbox(px(x_px), px(y_px), px(w_px), px(h_px))
    tf = tb.text_frame
    _config_tf(tf, anchor=anchor, mx_px=mx_px, my_px=my_px)
    for idx, ln in enumerate(linhas):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = alinhamento
        p.space_before = Pt(0)
        p.space_after = Pt(ln.get("space_after_pt", 0))
        if ln.get("line_spacing"):
            p.line_spacing = ln["line_spacing"]
        _add_run(
            p,
            ln["texto"],
            ln["tam_px"],
            ln["cor"],
            negrito=ln.get("negrito", False),
            fonte=ln.get("fonte", FONTE_PT),
            contorno_hex=ln.get("contorno_hex"),
            contorno_pt=ln.get("contorno_pt", 0.75),
            sombra=ln.get("sombra", False),
        )
    return tb


class CacheImagens:
    """Evita reabrir/redimensionar a mesma foto ou logo; aceita Path ou bytes."""
    def __init__(self, max_px=900, qualidade=88):
        self.max_px = max_px
        self.qualidade = qualidade
        self._cache = {}

    def obter(self, fonte, max_px=None):
        lim = max_px or self.max_px
        if isinstance(fonte, (bytes, bytearray)):
            chave = ("bytes", hashlib.sha1(fonte).hexdigest(), lim)
            if chave in self._cache:
                return self._cache[chave]
            im_ctx = Image.open(io.BytesIO(fonte))
        else:
            caminho = Path(fonte)
            chave = (str(caminho.resolve()), lim)
            if chave in self._cache:
                return self._cache[chave]
            im_ctx = Image.open(caminho)

        with im_ctx as im:
            tem_alpha = im.mode in ("RGBA", "LA") or ("transparency" in im.info)
            im = im.convert("RGBA" if tem_alpha else "RGB")
            if max(im.size) > lim:
                im.thumbnail((lim, lim), Image.LANCZOS)
            iw, ih = im.size
            buf = io.BytesIO()
            if tem_alpha:
                im.save(buf, format="PNG", optimize=True)
            else:
                im.save(buf, format="JPEG", quality=self.qualidade, optimize=True)
            dados = buf.getvalue()
        self._cache[chave] = (dados, iw, ih)
        return dados, iw, ih


def _add_imagem_contain(slide, cache, fonte, x_px, y_px, w_px, h_px, max_px=None, align_x="center"):
    """Insere imagem mantendo a proporção exata dentro da caixa (x_px, y_px, w_px, h_px)."""
    dados, iw, ih = cache.obter(fonte, max_px=max_px)
    escala = min(w_px / iw, h_px / ih)
    nw, nh = iw * escala, ih * escala
    if align_x == "left":
        ix = x_px
    elif align_x == "right":
        ix = x_px + (w_px - nw)
    else:
        ix = x_px + (w_px - nw) / 2.0
    iy = y_px + (h_px - nh) / 2.0
    return slide.shapes.add_picture(io.BytesIO(dados), px(ix), px(iy), width=px(nw), height=px(nh))


def _add_logo(slide, cache, logo_path, x_px, y_px, w_px, h_px, tam_txt_px, align_x="left"):
    if logo_path and logo_path.is_file():
        return _add_imagem_contain(slide, cache, logo_path, x_px, y_px, w_px, h_px, max_px=600, align_x=align_x)
    al = PP_ALIGN.LEFT if align_x == "left" else (PP_ALIGN.RIGHT if align_x == "right" else PP_ALIGN.CENTER)
    return _add_caixa_linhas(
        slide, x_px, y_px, w_px, h_px,
        [{"texto": "LUKTON®", "tam_px": tam_txt_px, "cor": COR_BRANCO, "negrito": True,
          "contorno_hex": "111111", "contorno_pt": 1.2, "sombra": True}],
        alinhamento=al,
    )


# ----------------------------------------------------------------- layout CATALOGO (catalogo.html)
def desenhar_cabecalho(slide, cache, titulo, logo_path, icones):
    _add_forma(
        slide, MSO_SHAPE.RECTANGLE, 0, 0, SLIDE_W_PX, 108.0,
        gradiente=[(0, HEX_VERDE_TOPO), (100, HEX_VERDE_BASE)],
    )

    if titulo:
        _add_logo(slide, cache, logo_path, 80.0, 14.0, 176.0, 46.0, tam_txt_px=40, align_x="left")
        _add_caixa_linhas(
            slide, 80.0, 62.0, 250.0, 34.0,
            [{"texto": titulo.upper(), "tam_px": 27.0, "cor": COR_VERMELHO, "negrito": True,
              "contorno_hex": "FFFFFF", "contorno_pt": 1.5}],
            alinhamento=PP_ALIGN.LEFT,
            anchor=MSO_ANCHOR.TOP,
        )
    else:
        _add_logo(slide, cache, logo_path, 80.0, 24.0, 176.0, 60.0, tam_txt_px=42, align_x="left")

    _add_forma(slide, MSO_SHAPE.RECTANGLE, 337.0, 20.0, 2.0, 68.0, fill_rgb=COR_BRANCO)

    x_cont = 345.0
    col_w = (SLIDE_W_PX - x_cont - 22.0) / 3.0
    y_ico = 14.0
    ico_sz = 31.0

    c1 = x_cont
    if "whatsapp" in icones:
        _add_imagem_contain(slide, cache, icones["whatsapp"], c1, y_ico, col_w, ico_sz, max_px=200)
    _add_caixa_linhas(
        slide, c1, y_ico + 36.0, col_w, 46.0,
        [
            {"texto": "WHATSAPP", "tam_px": 9.5, "cor": COR_BRANCO, "negrito": True,
             "contorno_hex": "111111", "contorno_pt": 0.65, "sombra": True},
            {"texto": f3.WHATSAPP, "tam_px": 9.5, "cor": COR_BRANCO, "negrito": True,
             "contorno_hex": "111111", "contorno_pt": 0.65, "sombra": True},
        ],
        anchor=MSO_ANCHOR.TOP,
    )

    c2 = x_cont + col_w
    if "instagram" in icones:
        _add_imagem_contain(slide, cache, icones["instagram"], c2, y_ico, col_w, ico_sz, max_px=200)
    _add_caixa_linhas(
        slide, c2, y_ico + 36.0, col_w, 54.0,
        [
            {"texto": f3.INSTAGRAM, "tam_px": 9.5, "cor": COR_BRANCO, "negrito": True,
             "contorno_hex": "111111", "contorno_pt": 0.65, "sombra": True},
            {"texto": "SIGA NOSSO INSTAGRAM", "tam_px": 9.5, "cor": COR_BRANCO, "negrito": True,
             "contorno_hex": "111111", "contorno_pt": 0.65, "sombra": True},
            {"texto": "关注我们的Instagram", "tam_px": 8.5, "cor": COR_BRANCO, "negrito": True,
             "fonte": FONTE_CN, "contorno_hex": "111111", "contorno_pt": 0.55, "sombra": True},
        ],
        anchor=MSO_ANCHOR.TOP,
    )

    c3 = x_cont + 2 * col_w
    if "atacado" in icones:
        _add_imagem_contain(slide, cache, icones["atacado"], c3, y_ico, col_w, ico_sz, max_px=200)
    _add_caixa_linhas(
        slide, c3, y_ico + 35.0, col_w, 56.0,
        [
            {"texto": "PEDIDOS", "tam_px": 9.5, "cor": COR_BRANCO, "negrito": True,
             "contorno_hex": "111111", "contorno_pt": 0.65, "sombra": True},
            {"texto": "订单", "tam_px": 8.5, "cor": COR_BRANCO, "negrito": True,
             "fonte": FONTE_CN, "contorno_hex": "111111", "contorno_pt": 0.55, "sombra": True},
            {"texto": "SOMENTE ATACADO", "tam_px": 9.5, "cor": COR_BRANCO, "negrito": True,
             "contorno_hex": "111111", "contorno_pt": 0.65, "sombra": True},
            {"texto": "仅限批发", "tam_px": 8.5, "cor": COR_BRANCO, "negrito": True,
             "fonte": FONTE_CN, "contorno_hex": "111111", "contorno_pt": 0.55, "sombra": True},
        ],
        anchor=MSO_ANCHOR.TOP,
    )


def desenhar_selos_e_rodape(slide, cache, logo_path, icones):
    y_rodape = SLIDE_H_PX - 58.0
    y_selos = y_rodape - 46.0

    _add_forma(slide, MSO_SHAPE.RECTANGLE, 0, y_selos, SLIDE_W_PX, 46.0, fill_rgb=COR_BRANCO)

    selos_info = [
        ("selo_segura", "COMPRA SEGURA 交易安全", "Seus dados protegidos 数据受保护", 190.0),
        ("selo_qualidade", "QUALIDADE GARANTIDA 品质保证", "Produtos selecionados 精选产品", 205.0),
        ("selo_envio", "ENVIO RÁPIDO 快速发货", "Para todo o Brasil 发往巴西全境", 185.0),
    ]
    gap = 28.0
    larg_total = sum(s[3] for s in selos_info) + gap * (len(selos_info) - 1)
    x_cur = (SLIDE_W_PX - larg_total) / 2.0

    for chave_ico, titulo_selo, sub_selo, w_bloco in selos_info:
        if chave_ico in icones:
            _add_imagem_contain(slide, cache, icones[chave_ico], x_cur, y_selos + 10.0, 26.0, 26.0, max_px=200)
        _add_caixa_linhas(
            slide, x_cur + 32.0, y_selos + 8.0, w_bloco - 32.0, 30.0,
            [
                {"texto": titulo_selo, "tam_px": 8.0, "cor": COR_SELO_TITULO,
                 "negrito": True, "fonte": FONTE_CN},
                {"texto": sub_selo, "tam_px": 6.5, "cor": COR_SELO_SUB,
                 "negrito": False, "fonte": FONTE_CN},
            ],
            alinhamento=PP_ALIGN.LEFT,
            anchor=MSO_ANCHOR.MIDDLE,
        )
        x_cur += w_bloco + gap

    _add_forma(
        slide, MSO_SHAPE.RECTANGLE, 0, y_rodape, SLIDE_W_PX, 58.0,
        gradiente=[(0, HEX_VERDE_TOPO), (100, HEX_VERDE_BASE)],
    )
    _add_logo(slide, cache, logo_path, 22.0, y_rodape + 10.0, 108.0, 38.0, tam_txt_px=24, align_x="left")
    _add_logo(slide, cache, logo_path, SLIDE_W_PX - 22.0 - 108.0, y_rodape + 10.0, 108.0, 38.0,
              tam_txt_px=24, align_x="right")

    _add_caixa_linhas(
        slide, 138.0, y_rodape + 8.0, SLIDE_W_PX - 276.0, 42.0,
        [
            {"texto": "MAIS DO QUE PRODUTOS, SOMOS PARCEIROS DO SEU NEGÓCIO",
             "tam_px": 12.2, "cor": COR_BRANCO, "negrito": True,
             "contorno_hex": "111111", "contorno_pt": 0.85, "sombra": True},
            {"texto": "不仅提供产品，更是您生意的合作伙伴",
             "tam_px": 11.0, "cor": COR_BRANCO, "negrito": True, "fonte": FONTE_CN,
             "contorno_hex": "111111", "contorno_pt": 0.75, "sombra": True},
        ],
        alinhamento=PP_ALIGN.CENTER,
        anchor=MSO_ANCHOR.MIDDLE,
    )


def _estimar_linhas(texto, tam_px, largura_px, eh_cn=False):
    if not texto:
        return 0
    fator = 1.05 if eh_cn else 0.58
    chars_linha = max(6, int(largura_px / (tam_px * fator)))
    return max(1, min(3, math.ceil(len(texto) / chars_linha)))


def desenhar_card(slide, cache, prod, cx, cy, cw, ch, logo_path):
    raio_card = 14.0 / min(cw, ch)

    _add_forma(
        slide, MSO_SHAPE.ROUNDED_RECTANGLE, cx + 9.0, cy + 9.0, cw, ch,
        fill_rgb=COR_VERDE_SOMBRA, raio=raio_card,
    )
    _add_forma(
        slide, MSO_SHAPE.ROUNDED_RECTANGLE, cx, cy, cw, ch,
        fill_rgb=COR_BRANCO, raio=raio_card,
    )

    faixa_h = 38.0
    faixa_y = cy + ch - faixa_h
    raio_faixa = min(0.5, 14.0 / faixa_h)
    _add_forma(
        slide, MSO_SHAPE.ROUND_2_SAME_RECTANGLE, cx, faixa_y, cw, faixa_h,
        gradiente=[(0, HEX_VERDE_FAIXA_1), (100, HEX_VERDE_FAIXA_2)],
        raio=raio_faixa, rotacao=180, rot_grad=False,
    )

    _add_logo(slide, cache, logo_path, cx + 8.0, faixa_y + 5.0, 56.0, faixa_h - 10.0,
              tam_txt_px=11, align_x="left")

    if prod["status_pt"]:
        tam_st = 11.5 if len(prod["status_pt"]) > 8 else 13.0
        linhas_st = [
            {"texto": prod["status_pt"].upper(), "tam_px": tam_st, "cor": COR_CONTORNO, "negrito": True}
        ]
        if prod["status_cn"]:
            linhas_st.append(
                {"texto": prod["status_cn"], "tam_px": 11.0, "cor": COR_CONTORNO,
                 "negrito": True, "fonte": FONTE_CN}
            )
        _add_caixa_linhas(
            slide, cx + 30.0, faixa_y + 2.0, cw - 32.0, faixa_h - 4.0,
            linhas_st, alinhamento=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
        )

    cursor_y = faixa_y - 4.0

    preco_h = 27.0
    cursor_y -= preco_h
    tb_preco = slide.shapes.add_textbox(px(cx + 4.0), px(cursor_y), px(cw - 8.0), px(preco_h))
    tf_p = tb_preco.text_frame
    _config_tf(tf_p, anchor=MSO_ANCHOR.MIDDLE)
    p_val = tf_p.paragraphs[0]
    p_val.alignment = PP_ALIGN.CENTER
    _add_run(p_val, "R$ ", 13.0, COR_MOEDA, negrito=True)
    if prod["preco_antigo_fmt"]:
        _add_run(p_val, prod["preco_antigo_fmt"], 19.0, COR_ANTIGO, negrito=True, tachado=True)
        _add_run(p_val, "  ", 13.0, COR_MOEDA)
    cor_novo = COR_VERMELHO if prod["promocional"] else COR_VERDE_PRECO
    _add_run(p_val, prod["preco_fmt"] if prod["preco_fmt"] else "--", 23.0, cor_novo, negrito=True)
    cursor_y -= 3.0

    if prod["pcs_cx"] is not None:
        pcs_h = 15.0
        cursor_y -= pcs_h
        _add_caixa_linhas(
            slide, cx + 4.0, cursor_y, cw - 8.0, pcs_h,
            [{"texto": f"{prod['pcs_cx']} PCS/CX", "tam_px": 11.5, "cor": COR_PCS, "negrito": False}],
        )
        cursor_y -= 1.0

    tem_cn = bool(prod["nome_cn"] and prod["nome_cn"] != prod["sku"] and prod["nome_cn"] != prod["nome_pt"])
    if tem_cn:
        tam_cn = 9.0 if len(prod["nome_cn"]) > 18 else 12.0
        n_lin_cn = _estimar_linhas(prod["nome_cn"], tam_cn, cw - 12.0, eh_cn=True)
        cn_h = max(13.0, n_lin_cn * (tam_cn * 1.18) + 2.0)
        cursor_y -= cn_h
        _add_caixa_linhas(
            slide, cx + 6.0, cursor_y, cw - 12.0, cn_h,
            [{"texto": prod["nome_cn"], "tam_px": tam_cn, "cor": COR_CINZA_TEXTO,
              "negrito": False, "fonte": FONTE_CN, "line_spacing": 1.08}],
        )

    tem_pt = bool(prod["nome_pt"] and prod["nome_pt"] != prod["sku"])
    if tem_pt:
        tam_pt = 9.0 if len(prod["nome_pt"]) > 30 else 12.0
        n_lin_pt = _estimar_linhas(prod["nome_pt"], tam_pt, cw - 12.0, eh_cn=False)
        pt_h = max(13.0, n_lin_pt * (tam_pt * 1.18) + 2.0)
        cursor_y -= pt_h
        _add_caixa_linhas(
            slide, cx + 6.0, cursor_y, cw - 12.0, pt_h,
            [{"texto": prod["nome_pt"].upper(), "tam_px": tam_pt, "cor": COR_CINZA_TEXTO,
              "negrito": False, "line_spacing": 1.08}],
        )

    if prod["sku"]:
        sku_h = 18.0
        cursor_y -= sku_h
        _add_caixa_linhas(
            slide, cx + 4.0, cursor_y, cw - 8.0, sku_h,
            [{"texto": prod["sku"], "tam_px": 14.5, "cor": COR_SKU, "negrito": True}],
        )
        cursor_y -= 6.0

    foto_y = cy + 5.0
    foto_h = max(35.0, cursor_y - foto_y)
    fonte_img = prod.get("imagem_bytes") or prod.get("imagem_path")
    if fonte_img:
        _add_imagem_contain(slide, cache, fonte_img, cx + 5.0, foto_y, cw - 10.0, foto_h)
    else:
        _add_caixa_linhas(
            slide, cx + 5.0, foto_y, cw - 10.0, foto_h,
            [{"texto": "SEM IMAGEM", "tam_px": 10.0, "cor": COR_SEM_FOTO, "negrito": True}],
        )


# ----------------------------------------------------------------- layout NOVIDADES (novidades_template.html)
def _altura_faixa_img(cache, img_bytes, max_h_px):
    _, iw, ih = cache.obter(img_bytes, max_px=2400)
    h_prop = SLIDE_W_PX * (ih / iw)
    return min(max_h_px, h_prop)


def desenhar_card_novidades(slide, cache, prod, cx, cy, cw, ch):
    pad = mm_px(1.6)
    raio_card = mm_px(2.5) / min(cw, ch)
    _add_forma(
        slide, MSO_SHAPE.ROUNDED_RECTANGLE, cx, cy, cw, ch,
        fill_rgb=COR_NOV_CARD, raio=raio_card,
    )

    inner_x = cx + pad
    inner_w = cw - 2.0 * pad

    # Empilha de baixo para cima (nomes -> barra verde -> código/status -> foto no topo)
    cursor_y = cy + ch - pad

    # 1. Nomes (CN + PT)
    nomes_h = mm_px(13.5)
    cursor_y -= nomes_h
    linhas_nome = []
    if prod.get("nome_cn"):
        tam_cn = 10.2 if len(prod["nome_cn"]) <= 18 else 8.8
        linhas_nome.append({
            "texto": prod["nome_cn"], "tam_px": tam_cn, "cor": COR_CONTORNO,
            "negrito": True, "fonte": FONTE_CN, "line_spacing": 1.08,
        })
    if prod.get("nome_pt"):
        tam_pt = 11.2 if len(prod["nome_pt"]) <= 28 else (9.6 if len(prod["nome_pt"]) <= 48 else 8.4)
        linhas_nome.append({
            "texto": prod["nome_pt"], "tam_px": tam_pt, "cor": COR_CONTORNO,
            "negrito": True, "fonte": FONTE_NOV_CARD, "line_spacing": 1.08,
        })
    if linhas_nome:
        _add_caixa_linhas(
            slide, inner_x + 2.0, cursor_y, inner_w - 4.0, nomes_h,
            linhas_nome, alinhamento=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE,
        )
    cursor_y -= mm_px(1.0)

    # 2. Barra verde PCS/CX | Unid./CX
    barra_h = mm_px(6.4)
    cursor_y -= barra_h
    raio_barra = min(0.5, mm_px(1.8) / barra_h)
    _add_forma(
        slide, MSO_SHAPE.ROUNDED_RECTANGLE, inner_x, cursor_y, inner_w, barra_h,
        fill_rgb=COR_NOV_VERDE, raio=raio_barra,
    )
    pcs_str = prod["pcs_cx"] if prod.get("pcs_cx") is not None else ""
    preco_str = prod.get("preco_raw") or prod.get("preco_fmt") or ""
    meio_w = inner_w * 0.5
    _add_caixa_linhas(
        slide, inner_x + 5.0, cursor_y, meio_w - 3.0, barra_h,
        [{"texto": f"PCS/CX: {pcs_str}".strip(), "tam_px": 10.8, "cor": COR_CONTORNO,
          "negrito": True, "fonte": FONTE_NOV_CARD}],
        alinhamento=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE,
    )
    _add_caixa_linhas(
        slide, inner_x + meio_w - 2.0, cursor_y, meio_w - 3.0, barra_h,
        [{"texto": f"Unid./CX: {preco_str}".strip(), "tam_px": 10.8, "cor": COR_CONTORNO,
          "negrito": True, "fonte": FONTE_NOV_CARD}],
        alinhamento=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE,
    )
    cursor_y -= mm_px(1.2)

    # 3. Código + montagem
    tem_status = bool(prod.get("status_pt") or prod.get("status_cn"))
    cod_h = mm_px(9.2 if tem_status else 5.8)
    cursor_y -= cod_h
    linhas_cod = []
    if prod.get("sku"):
        tam_cod = 13.5 if len(prod["sku"]) <= 16 else 11.2
        linhas_cod.append({
            "texto": prod["sku"], "tam_px": tam_cod, "cor": COR_CONTORNO,
            "negrito": True, "fonte": FONTE_NOV_CARD,
        })
    if tem_status:
        st_txt = "/".join(p for p in (prod.get("status_cn"), prod.get("status_pt")) if p)
        linhas_cod.append({
            "texto": st_txt, "tam_px": 9.8, "cor": COR_CONTORNO,
            "negrito": True, "fonte": FONTE_CN,
        })
    if linhas_cod:
        _add_caixa_linhas(
            slide, inner_x, cursor_y, inner_w, cod_h,
            linhas_cod, alinhamento=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
        )
    cursor_y -= mm_px(1.2)

    # 4. Caixa branca + foto do produto
    foto_y = cy + pad
    foto_h = max(40.0, cursor_y - foto_y)
    raio_foto = mm_px(2.0) / min(inner_w, foto_h)
    _add_forma(
        slide, MSO_SHAPE.ROUNDED_RECTANGLE, inner_x, foto_y, inner_w, foto_h,
        fill_rgb=COR_BRANCO, raio=raio_foto,
    )
    fonte_img = prod.get("imagem_bytes") or prod.get("imagem_path")
    if fonte_img:
        m_img = mm_px(1.2)
        _add_imagem_contain(
            slide, cache, fonte_img,
            inner_x + m_img, foto_y + m_img,
            inner_w - 2.0 * m_img, foto_h - 2.0 * m_img,
        )
    else:
        _add_caixa_linhas(
            slide, inner_x, foto_y, inner_w, foto_h,
            [{"texto": "SEM IMAGEM", "tam_px": 10.0, "cor": COR_SEM_FOTO, "negrito": True}],
        )


def desenhar_pagina_novidades(slide, cache, pg, logo_path):
    # Fundo branco
    _add_forma(slide, MSO_SHAPE.RECTANGLE, 0, 0, SLIDE_W_PX, SLIDE_H_PX, fill_rgb=COR_BRANCO)

    # Cabeçalho (imagem da pasta/HTML ou desenhado)
    if pg.get("cabecalho_bytes"):
        h_cab = _altura_faixa_img(cache, pg["cabecalho_bytes"], max_h_px=mm_px(32.0))
        _add_imagem_contain(slide, cache, pg["cabecalho_bytes"], 0, 0, SLIDE_W_PX, h_cab, max_px=2400)
    else:
        h_cab = mm_px(25.0)
        _add_forma(slide, MSO_SHAPE.RECTANGLE, 0, 0, SLIDE_W_PX, h_cab, fill_rgb=COR_NOV_VERDE)
        _add_logo(slide, cache, logo_path, mm_px(10.0), mm_px(4.5), mm_px(55.0), mm_px(16.0),
                  tam_txt_px=34, align_x="left")
        _add_caixa_linhas(
            slide, SLIDE_W_PX - mm_px(95.0), mm_px(3.0), mm_px(85.0), h_cab - mm_px(6.0),
            [{"texto": "NOVIDADES", "tam_px": 36.0, "cor": COR_CONTORNO,
              "negrito": True, "fonte": FONTE_NOV_TITULO}],
            alinhamento=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE,
        )

    # Rodapé (imagem da pasta/HTML ou desenhado)
    if pg.get("rodape_bytes"):
        h_rod = _altura_faixa_img(cache, pg["rodape_bytes"], max_h_px=mm_px(32.0))
        y_rod = SLIDE_H_PX - h_rod
        _add_imagem_contain(slide, cache, pg["rodape_bytes"], 0, y_rod, SLIDE_W_PX, h_rod, max_px=2400)
    else:
        h_rod = mm_px(24.0)
        y_rod = SLIDE_H_PX - h_rod
        _add_forma(slide, MSO_SHAPE.RECTANGLE, 0, y_rod, SLIDE_W_PX, h_rod, fill_rgb=COR_NOV_VERDE)
        _add_caixa_linhas(
            slide, mm_px(8.0), y_rod + mm_px(2.5), SLIDE_W_PX - mm_px(16.0), mm_px(8.0),
            [{"texto": f"{f3.WHATSAPP}    |    {f3.INSTAGRAM}    |    Pedidos somente no atacado 仅限批发订单",
              "tam_px": 11.5, "cor": COR_BRANCO, "negrito": True, "fonte": FONTE_CN}],
            alinhamento=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
        )
        _add_caixa_linhas(
            slide, mm_px(8.0), y_rod + mm_px(11.0), SLIDE_W_PX - mm_px(16.0), mm_px(11.5),
            [
                {"texto": "MAIS DO QUE PRODUTOS, SOMOS PARCEIROS DO SEU NEGÓCIO",
                 "tam_px": 12.5, "cor": COR_CONTORNO, "negrito": True, "fonte": FONTE_NOV_CARD},
                {"texto": "我们不仅提供产品，更是您业务上的合作伙伴。",
                 "tam_px": 10.5, "cor": COR_CONTORNO, "negrito": True, "fonte": FONTE_CN},
            ],
            alinhamento=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
        )

    # Grade 3 x 3 entre cabeçalho e rodapé
    pad_x = mm_px(4.5)
    pad_y = mm_px(2.5)
    gap = mm_px(2.4)
    grade_x = pad_x
    grade_y = h_cab + pad_y
    grade_w = SLIDE_W_PX - 2.0 * pad_x
    grade_h = (y_rod - h_cab) - 2.0 * pad_y
    cw = (grade_w - 2.0 * gap) / 3.0
    ch = (grade_h - 2.0 * gap) / 3.0

    for idx_card, prod in enumerate(pg["produtos"][:9]):
        col = idx_card % 3
        lin = idx_card // 3
        cx = grade_x + col * (cw + gap)
        cy = grade_y + lin * (ch + gap)
        desenhar_card_novidades(slide, cache, prod, cx, cy, cw, ch)


# ----------------------------------------------------------------- geração principal
def gerar_pptx(
    paginas_origem=None,
    logo=None,
    saida=None,
    max_px=900,
    origem_novidades=None,
    layout=None,
):
    modo_novidades = bool(origem_novidades)
    layout_final = layout or ("novidades" if modo_novidades else "catalogo")

    if modo_novidades:
        paginas = carregar_paginas_novidades(origem_novidades)
        if paginas_origem:
            inicio, fim = f3.intervalo_paginas(paginas_origem)
            paginas = [
                pg for i, pg in enumerate(paginas, 1)
                if (inicio is None or i >= inicio) and (fim is None or i <= fim)
            ]
        total_cards = sum(len(pg["produtos"]) for pg in paginas)
        print(f"{total_cards} cards de novidades -> {len(paginas)} slides editáveis (layout: {layout_final})")
        if not saida:
            base_out = Path(origem_novidades)
            pasta_out = base_out if base_out.is_dir() else base_out.parent
            saida = pasta_out / "novidades_editavel.pptx"
    else:
        inicio, fim = f3.intervalo_paginas(paginas_origem)
        print("Buscando os cards no banco de dados...")
        produtos = preparar_produtos_pptx(f3.buscar_cards_banco(inicio, fim))
        paginas = f3.em_paginas(produtos)
        print(f"{len(produtos)} cards -> {len(paginas)} slides editáveis (layout: {layout_final})")
        if not saida:
            saida = Path("saida_catalogo/catalogo_editavel_lukton.pptx")

    if not paginas:
        print("Nada a gerar.")
        return

    _, logo_path = f3.localizar_logo(logo)
    if logo_path:
        print(f"Logo: {logo_path}")
        logo_path = f3.recortar_margem_logo(logo_path)

    icones, logo_final = ({}, logo_path) if layout_final == "novidades" else preparar_icones_e_logo(logo_path)
    cache = CacheImagens(max_px=max_px, qualidade=88)

    prs = Presentation()
    prs.slide_width = Mm(SLIDE_W_MM)
    prs.slide_height = Mm(SLIDE_H_MM)
    layout_vazio = prs.slide_layouts[6]

    # Medidas do layout catalogo.html
    y_corpo = 108.0
    h_corpo = SLIDE_H_PX - 108.0 - 46.0 - 58.0
    grade_x = 74.0
    grade_y = y_corpo + 14.0
    grade_w = SLIDE_W_PX - 74.0 - 78.0 - 10.0
    grade_h = h_corpo - 14.0 - 10.0 - 12.0
    col_gap = 19.0
    row_gap = 18.0
    cw = (grade_w - 2.0 * col_gap) / 3.0
    ch = (grade_h - 2.0 * row_gap) / 3.0

    total = len(paginas)
    for idx_pg, pg in enumerate(paginas, 1):
        slide = prs.slides.add_slide(layout_vazio)

        if layout_final == "novidades":
            desenhar_pagina_novidades(slide, cache, pg, logo_final)
        else:
            _add_forma(
                slide, MSO_SHAPE.RECTANGLE, 0, y_corpo, SLIDE_W_PX, h_corpo,
                gradiente=[(0, "E4E4E4"), (28, "F3F3F3"), (62, "FFFFFF"), (100, "FFFFFF")],
            )
            desenhar_cabecalho(slide, cache, pg.get("titulo"), logo_final, icones)
            desenhar_selos_e_rodape(slide, cache, logo_final, icones)

            for idx_card, prod in enumerate(pg["produtos"]):
                col = idx_card % 3
                lin = idx_card // 3
                cx = grade_x + col * (cw + col_gap)
                cy = grade_y + lin * (ch + row_gap)
                desenhar_card(slide, cache, prod, cx, cy, cw, ch, logo_final)

        if idx_pg % 20 == 0 or idx_pg == total:
            print(f"  {idx_pg}/{total} slides montados...")

    out = Path(saida)
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(out)
    print(f"\n[SUCESSO] PPTX editável gerado ({out.stat().st_size / 1e6:.1f} MB) em:\n-> {out.resolve()}")


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description="Gera catálogo Lukton (geral ou novidades) em PPTX editável.")
    ap.add_argument(
        "origem",
        nargs="?",
        help="pasta de saida_novidades, novidades.html ou novidades.pdf (opcional; vazio = lê do banco)",
    )
    ap.add_argument("--paginas", help="intervalo de teste, ex.: 1-5")
    ap.add_argument("--logo", help="caminho da logo (png/svg/webp/jpg)")
    ap.add_argument("--saida", help="caminho do .pptx de saída")
    ap.add_argument("--max-px", type=int, default=900, help="resolução máxima das fotos (padrão: 900)")
    ap.add_argument(
        "--layout",
        choices=["catalogo", "novidades"],
        help="força o layout visual (padrão: 'novidades' quando passa origem, 'catalogo' no modo banco)",
    )
    a = ap.parse_args()
    gerar_pptx(a.paginas, a.logo, a.saida, a.max_px, a.origem, a.layout)