"""Converte um .pptx existente do catálogo Lukton para o novo layout enxuto (cards largos e achatados).

Lê cada slide do PPTX de entrada (grade 3x3), extrai foto original, SKU, preço (normal ou
promocional), status (MONTADO/DESMONTADO) e título do cabeçalho, descartando descrições e
PCS/CX, e gera um novo .pptx 100% editável mantendo cabeçalho, selos e rodapé.

Uso:
  python converter_pptx_novo_layout.py "caminho\\catalogo_atual.pptx" --paginas 1-5
  python converter_pptx_novo_layout.py "caminho\\catalogo_atual.pptx"
  python converter_pptx_novo_layout.py "caminho\\catalogo_atual.pptx" --saida "saida_catalogo\\catalogo_novo_layout.pptx"
"""
import argparse
import hashlib
import io
import re
from collections import Counter
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.util import Mm

import fase3_gerador as f3
import gerar_pptx_editavel as gpe

SKU_SOLTO_RE = re.compile(
    r"(?<![A-Za-z0-9])"
    r"(?:[A-Za-z]{1,6}\d{0,5}(?:-[A-Za-z0-9]{1,8})+|\d{2,5}-\d{2,5}[A-Za-z]?)"
    r"(?![A-Za-z0-9])"
)
SKU_EXATO_RE = re.compile(
    r"^(?:[A-Za-z]{1,6}\d{0,5}(?:-[A-Za-z0-9]{1,8})+|\d{2,5}-\d{2,5}[A-Za-z]?)$"
)
FALSO_SKU_RE = re.compile(
    r"^(?:V-\d+V?|WIFI-\d+|BT-\d+|USB-\d+|PS\d+-\w+|E\d+#?|R\$-?\d+|\d+-\d+(?:V|W|A|CM|MM|ML|M|KG|HZ))$",
    re.I,
)
PRECO_NUM_RE = re.compile(r"\d{1,4}[.,]\d{2}")
PCS_RE = re.compile(r"PCS\s*/?\s*CX", re.I)
STATUS_RE = re.compile(r"(?<![A-Za-z])(?:DESMONTADO|MONTADO)(?![A-Za-z])|散装|包好", re.I)


class CacheImagensSemPerda:
    """Aceita Path ou bytes e evita recomprimir fotos já dentro do limite de resolução."""
    def __init__(self, max_px=1600, qualidade=92):
        self.max_px = max_px
        self.qualidade = qualidade
        self._cache = {}

    def obter(self, fonte, max_px=None):
        lim = max_px or self.max_px
        if isinstance(fonte, (bytes, bytearray)):
            raw = bytes(fonte)
            chave = ("bytes", hashlib.sha1(raw).hexdigest(), lim)
            if chave in self._cache:
                return self._cache[chave]
        else:
            caminho = Path(fonte)
            chave = (str(caminho.resolve()), lim)
            if chave in self._cache:
                return self._cache[chave]
            raw = caminho.read_bytes()

        with Image.open(io.BytesIO(raw)) as im:
            iw, ih = im.size
            fmt = (im.format or "").upper()
            if fmt in ("JPEG", "PNG") and max(iw, ih) <= lim:
                dados = raw
            else:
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


def _iterar_shapes(shapes, ox=0.0, oy=0.0, sx=1.0, sy=1.0):
    """Itera sobre shapes do slide (incluindo grupos), devolvendo (shape, x, y, w, h) em EMU."""
    for sh in shapes:
        x = ox + (sh.left or 0) * sx
        y = oy + (sh.top or 0) * sy
        w = (sh.width or 0) * sx
        h = (sh.height or 0) * sy
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            grp_pr = sh._element.grpSpPr
            xfrm = grp_pr.xfrm if grp_pr is not None else None
            ch_off = xfrm.chOff if xfrm is not None else None
            ch_ext = xfrm.chExt if xfrm is not None else None
            if ch_off is not None and ch_ext is not None and ch_ext.cx and ch_ext.cy:
                nsx = w / ch_ext.cx
                nsy = h / ch_ext.cy
                nox = x - ch_off.x * nsx
                noy = y - ch_off.y * nsy
                yield from _iterar_shapes(sh.shapes, nox, noy, nsx, nsy)
            else:
                yield from _iterar_shapes(sh.shapes, x, y, sx, sy)
        else:
            yield sh, x, y, w, h


def _eh_sku_valido(texto):
    cand = str(texto or "").strip().upper()
    if not cand or not SKU_EXATO_RE.match(cand):
        return False
    return any(c.isdigit() for c in cand) and not FALSO_SKU_RE.match(cand)


def _extrair_skus(texto):
    achados = []
    for m in SKU_SOLTO_RE.finditer(texto or ""):
        cand = m.group(0).upper()
        if any(c.isdigit() for c in cand) and not FALSO_SKU_RE.match(cand):
            achados.append(cand)
    return achados


def _run_eh_vermelho(run):
    try:
        rgb = run.font.color.rgb
        if rgb is not None:
            return rgb[0] >= 180 and rgb[1] <= 90 and rgb[2] <= 90
    except Exception:
        pass
    return False


def _run_eh_tachado(run):
    try:
        rpr = run._r.rPr
        if rpr is not None and rpr.get("strike") in ("sngStrike", "dblStrike"):
            return True
    except Exception:
        pass
    return False


def _normalizar_preco(txt):
    return str(txt).strip().replace(".", ",")


def _extrair_precos_celula(shapes_preco, titulo_slide):
    """Combina uma ou mais caixas de preço do mesmo cartão em (preco_fmt, preco_antigo_fmt, promocional)."""
    tachados, vermelhos, normais = [], [], []

    for shape in shapes_preco:
        for p in shape.text_frame.paragraphs:
            # Agrupa runs consecutivos com o mesmo estilo (evita perder preços partidos como "25" + ",00")
            segmentos = []
            for r in p.runs:
                txt = r.text or ""
                if not txt:
                    continue
                estilo = (_run_eh_tachado(r), _run_eh_vermelho(r))
                if segmentos and segmentos[-1][0] == estilo:
                    segmentos[-1][1] += txt
                else:
                    segmentos.append([estilo, txt])

            p_tach, p_verm, p_norm = [], [], []
            for (eh_tach, eh_verm), txt in segmentos:
                nums = PRECO_NUM_RE.findall(txt)
                if not nums:
                    continue
                if eh_tach:
                    p_tach.extend(nums)
                else:
                    p_norm.extend(nums)
                    if eh_verm:
                        p_verm.extend(nums)

            # Fallback: se o preço foi partido com estilos misturados no mesmo número, lê o parágrafo inteiro
            if not (p_tach or p_verm or p_norm):
                nums_p = PRECO_NUM_RE.findall(p.text or "")
                if nums_p:
                    runs_dig = [r for r in p.runs if any(ch.isdigit() for ch in (r.text or ""))]
                    if runs_dig and all(_run_eh_tachado(r) for r in runs_dig):
                        p_tach.extend(nums_p)
                    else:
                        p_norm.extend(nums_p)
                        if any(_run_eh_vermelho(r) for r in runs_dig):
                            p_verm.extend(nums_p)

            tachados.extend(p_tach)
            vermelhos.extend(p_verm)
            normais.extend(p_norm)

    if tachados:
        antigo = _normalizar_preco(tachados[0])
        novo_raw = vermelhos[-1] if vermelhos else (normais[-1] if normais else tachados[-1])
        return _normalizar_preco(novo_raw), antigo, True

    if len(normais) >= 2:
        novo_raw = vermelhos[-1] if vermelhos else normais[-1]
        antigo_cand = next((n for n in normais if n != novo_raw), normais[0])
        return _normalizar_preco(novo_raw), _normalizar_preco(antigo_cand), True

    if normais:
        eh_promo = bool(vermelhos) or (titulo_slide or "").upper().startswith("PROMO")
        return _normalizar_preco(normais[0]), None, eh_promo

    return None, None, False

def _detectar_status(texto):
    t_up = texto.upper()
    if "DESMONT" in t_up or "散装" in texto:
        return "Desmontado", "散装"
    if "MONTAD" in t_up or "包好" in texto:
        return "Montado", "包好"
    return None, None


def _detectar_titulo_cabecalho(textos_topo):
    ignorar = ("LUKTON", "WHATSAPP", "INSTAGRAM", "PEDIDOS", "ATACADO", "SIGA NOSSO", "订单", "仅限批发")
    for _, _, txt in textos_topo:
        t = re.sub(r"\s+", " ", txt).strip()
        up = t.upper()
        if not t or any(k in up for k in ignorar):
            continue
        if re.search(r"\(\d{2}\)\s*\d{4,5}", t):
            continue
        if "NOVIDAD" in up:
            return "NOVIDADES"
        if "PROMO" in up:
            return "PROMOÇÃO"
        if len(t) <= 24:
            return t
    return None


def ler_slides_pptx(pptx_path):
    """Lê um PPTX editável existente e retorna lista de páginas no formato esperado pelo gerador."""
    prs = Presentation(pptx_path)
    sw = float(prs.slide_width)
    sh = float(prs.slide_height)
    total_slides = len(prs.slides)

    # 1ª passada: identifica imagens repetidas de layout (logo, mini-logo, ícones, selos)
    slides_por_hash = {}
    ocorrencias_hash = Counter()
    slides_elementos = []
    slides_achatados = 0

    for num_sl, slide in enumerate(prs.slides, 1):
        pics = []
        txts = []
        for shape, x, y, w, h in _iterar_shapes(slide.shapes):
            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                try:
                    blob = shape.image.blob
                except Exception:
                    continue
                hsh = hashlib.sha1(blob).hexdigest()
                ocorrencias_hash[hsh] += 1
                slides_por_hash.setdefault(hsh, set()).add(num_sl)
                pics.append((x, y, w, h, blob, hsh))
            elif shape.has_text_frame:
                linhas = [p.text.strip() for p in shape.text_frame.paragraphs if p.text.strip()]
                if linhas:
                    txts.append((x, y, w, h, shape, "\n".join(linhas)))

        if len(pics) == 1 and not txts and pics[0][2] > sw * 0.85 and pics[0][3] > sh * 0.85:
            slides_achatados += 1
        slides_elementos.append((num_sl, pics, txts))

    if total_slides > 0 and slides_achatados == total_slides:
        raise SystemExit(
            "Este PPTX contém apenas 1 imagem achatada por slide (sem textos/fotos separados).\n"
            "Não é possível separar os elementos dele. Use o PPTX editável original ou rode "
            "'python gerar_pptx_editavel.py' para gerar direto do banco."
        )

    assets_layout = set()
    if total_slides >= 3:
        lim_slides = max(3, int(total_slides * 0.25))
        for hsh, sls in slides_por_hash.items():
            if len(sls) >= lim_slides and ocorrencias_hash[hsh] >= 6:
                assets_layout.add(hsh)

    # Limites do corpo (entre cabeçalho e selos/rodapé)
    y_top = sh * (108.0 / 1122.52)
    y_bot = sh * ((1122.52 - 104.0) / 1122.52)
    col_w = sw / 3.0
    row_h = (y_bot - y_top) / 3.0

    paginas = []
    for num_sl, pics, txts in slides_elementos:
        textos_topo = [
            (y, x, txt) for x, y, w, h, _, txt in txts
            if (y + h / 2.0) < y_top * 1.05 and (x + w / 2.0) < sw * 0.45
        ]
        titulo = _detectar_titulo_cabecalho(textos_topo)

        cel_pics = {(r, c): [] for r in range(3) for c in range(3)}
        cel_txts = {(r, c): [] for r in range(3) for c in range(3)}

        for x, y, w, h, shape, txt in txts:
            cx, cy = x + w / 2.0, y + h / 2.0
            if cy < y_top or cy > y_bot:
                continue
            col = max(0, min(2, int(cx / col_w)))
            lin = max(0, min(2, int((cy - y_top) / row_h)))
            cel_txts[(lin, col)].append((y, x, w, h, shape, txt))

        for x, y, w, h, blob, hsh in pics:
            if hsh in assets_layout:
                continue
            if w > sw * 0.65 and h < sh * 0.18:
                continue
            cx, cy = x + w / 2.0, y + h / 2.0
            if cy < y_top - sh * 0.01 or cy > y_bot + sh * 0.01:
                continue
            col = max(0, min(2, int(cx / col_w)))
            lin = max(0, min(2, int((cy - y_top) / row_h)))
            # Descarta mini-logo na faixa inferior mesmo em PPTX de 1-2 slides
            cell_y0 = y_top + lin * row_h
            if cy > cell_y0 + row_h * 0.80 and w < col_w * 0.42:
                continue
            cel_pics[(lin, col)].append((w * h, blob))

        produtos_pg = []
        for lin in range(3):
            for col in range(3):
                imgs_c = cel_pics[(lin, col)]
                txts_c = sorted(cel_txts[(lin, col)], key=lambda t: (t[0], t[1]))
                if not imgs_c and not txts_c:
                    continue

                img_bytes = sorted(imgs_c, key=lambda t: t[0], reverse=True)[0][1] if imgs_c else None

                status_pt, status_cn = None, None
                shapes_preco = []
                candidatos_sku = []

                for y, x, w, h, shape, txt in txts_c:
                    t_clean = re.sub(r"\s+", " ", txt).strip()
                    if not t_clean or t_clean.upper() in ("LUKTON", "LUKTON®", "SEM IMAGEM"):
                        continue

                    st_pt, st_cn = _detectar_status(t_clean)
                    if st_pt:
                        status_pt, status_cn = st_pt, st_cn
                        continue

                    if "R$" in t_clean.upper() or re.search(r"Unid\.?\s*/?\s*CX", t_clean, re.I):
                        shapes_preco.append(shape)
                        continue

                    if PCS_RE.search(t_clean):
                        continue

                    candidatos_sku.append(t_clean)

                preco_fmt, preco_antigo_fmt, promocional = _extrair_precos_celula(shapes_preco, titulo)

                sku = None
                for cand in candidatos_sku:
                    if _eh_sku_valido(cand):
                        sku = cand.upper()
                        break
                if not sku:
                    for cand in candidatos_sku:
                        achados = _extrair_skus(cand)
                        if achados:
                            sku = achados[0]
                            break
                if not sku:
                    for cand in candidatos_sku:
                        if re.fullmatch(r"\d{3,8}", cand):
                            sku = cand
                            break

                produtos_pg.append({
                    "pagina": num_sl,
                    "sku": sku,
                    "secao": titulo.lower() if titulo else None,
                    "nome_pt": "",
                    "nome_cn": "",
                    "pcs_cx": None,
                    "promocional": promocional,
                    "preco_fmt": preco_fmt,
                    "preco_antigo_fmt": preco_antigo_fmt,
                    "status_pt": status_pt,
                    "status_cn": status_cn,
                    "imagem_bytes": img_bytes,
                    "imagem_path": img_bytes,
                })

        paginas.append({
            "pagina": num_sl,
            "titulo": titulo,
            "produtos": produtos_pg,
        })

    return paginas


def converter_pptx(entrada, saida=None, paginas_filtro=None, logo=None, max_px=1600):
    entrada_path = Path(entrada)
    if not entrada_path.is_file():
        raise SystemExit(f"PPTX não encontrado: {entrada_path.resolve()}")

    print(f"Lendo PPTX atual: {entrada_path.name}")
    paginas = ler_slides_pptx(entrada_path)

    if paginas_filtro:
        inicio, fim = f3.intervalo_paginas(paginas_filtro)
        paginas = [
            pg for pg in paginas
            if (inicio is None or pg["pagina"] >= inicio) and (fim is None or pg["pagina"] <= fim)
        ]

    total_cards = sum(len(pg["produtos"]) for pg in paginas)
    sem_sku = sum(1 for pg in paginas for p in pg["produtos"] if not p["sku"])
    sem_foto = sum(1 for pg in paginas for p in pg["produtos"] if not p["imagem_bytes"])
    sem_preco = sum(1 for pg in paginas for p in pg["produtos"] if not p["preco_fmt"])
    print(f"Encontrados: {total_cards} cards em {len(paginas)} slides (sem SKU={sem_sku}, sem foto={sem_foto}, sem preço={sem_preco})")

    if not paginas:
        print("Nada a converter.")
        return

    _, logo_path = f3.localizar_logo(logo)
    if logo_path:
        print(f"Logo: {logo_path}")
        logo_path = f3.recortar_margem_logo(logo_path)

    icones, logo_final = gpe.preparar_icones_e_logo(logo_path)
    cache = CacheImagensSemPerda(max_px=max_px, qualidade=92)

    prs = Presentation()
    prs.slide_width = Mm(gpe.SLIDE_W_MM)
    prs.slide_height = Mm(gpe.SLIDE_H_MM)
    layout_vazio = prs.slide_layouts[6]

    # Novo layout enxuto: cards largos e achatados (~237 x 242 px)
    y_corpo = 108.0
    h_corpo = gpe.SLIDE_H_PX - 108.0 - 46.0 - 58.0
    grade_x = 22.0
    grade_y = y_corpo + 44.0
    grade_w = gpe.SLIDE_W_PX - 22.0 - 18.0 - 9.0
    grade_h = h_corpo - 44.0 - 36.0 - 12.0
    col_gap = 17.0
    row_gap = 46.0
    cw = (grade_w - 2.0 * col_gap) / 3.0
    ch = (grade_h - 2.0 * row_gap) / 3.0

    total = len(paginas)
    for idx_pg, pg in enumerate(paginas, 1):
        slide = prs.slides.add_slide(layout_vazio)

        gpe._add_forma(
            slide, MSO_SHAPE.RECTANGLE, 0, y_corpo, gpe.SLIDE_W_PX, h_corpo,
            gradiente=[(0, "E4E4E4"), (28, "F3F3F3"), (62, "FFFFFF"), (100, "FFFFFF")],
        )
        gpe.desenhar_cabecalho(slide, cache, pg.get("titulo"), logo_final, icones)
        gpe.desenhar_selos_e_rodape(slide, cache, logo_final, icones)

        for idx_card, prod in enumerate(pg["produtos"][:9]):
            col = idx_card % 3
            lin = idx_card // 3
            cx = grade_x + col * (cw + col_gap)
            cy = grade_y + lin * (ch + row_gap)
            gpe.desenhar_card(slide, cache, prod, cx, cy, cw, ch, logo_final)

        if idx_pg % 20 == 0 or idx_pg == total:
            print(f"  {idx_pg}/{total} slides convertidos...")

    out = Path(saida) if saida else entrada_path.with_name(f"{entrada_path.stem}_novo_layout.pptx")
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(out)
    print(f"\n[SUCESSO] PPTX convertido ({out.stat().st_size / 1e6:.1f} MB) em:\n-> {out.resolve()}")


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description="Converte um PPTX existente do catálogo para o novo layout enxuto.")
    ap.add_argument("entrada", help="caminho do arquivo .pptx atual")
    ap.add_argument("--saida", help="caminho do .pptx convertido (padrão: <nome>_novo_layout.pptx)")
    ap.add_argument("--paginas", help="intervalo de teste, ex.: 1-5")
    ap.add_argument("--logo", help="caminho da logo (png/svg/webp/jpg)")
    ap.add_argument("--max-px", type=int, default=1600, help="resolução máxima sem reduzir (padrão: 1600)")
    a = ap.parse_args()
    converter_pptx(a.entrada, a.saida, a.paginas, a.logo, a.max_px)