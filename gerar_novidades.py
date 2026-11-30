"""Gera o catálogo de NOVIDADES (PDF) a partir do que estiver na pasta base."""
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
from jinja2 import Environment, FileSystemLoader, select_autoescape
from PIL import Image, ImageOps

BASE_DIR = Path(__file__).resolve().parent
if str(BASE_DIR) not in sys.path:
    sys.path.insert(0, str(BASE_DIR))

load_dotenv(BASE_DIR / ".env")

# ----------------------------------------------------------------- configuração
PASTA_BASE_PADRAO = str(BASE_DIR / "novidades")
PASTA_SAIDA = str(BASE_DIR / "saida_novidades")
MEMORIA_CSV = str(BASE_DIR / "traducoes_pt.csv")
ARQUIVO_TEMPLATE = "templates/novidades_template.html"
CARDS_POR_PAGINA = 9
IMG_MAX_PX = 700
IMG_QUALIDADE = 85

EXT_IMAGEM = {".jpg", ".jpeg", ".png", ".webp", ".bmp"}
EXT_PLANILHA = {".xlsx", ".xlsm", ".csv"}
EXT_FONTE = {".otf", ".ttf", ".woff", ".woff2"}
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
    "montagem": {"montagem", "montado", "status", "tipo", "montado_desmondado"},
    "pcs_cx":   {"pcs_cx", "pcs", "qtd_caixa", "pecas_caixa", "qtd_cx", "装箱数qty", "qty", "caixa"},
    "preco":    {"preco", "unid_cx", "valor", "preco_unid"},
   "nome_cn":  {"nome_cn", "nome_chines", "nome_zh", "chines", "nome", "品名", "中文品名", "descricao"},
    "nome_pt":  {"nome_pt", "nome_portugues", "portugues"},
    "imagem":   {"imagem", "foto", "arquivo_imagem", "img"},
}

STATUS_RE = re.compile(r"(?<![A-Za-z])(Desmontado|montado)(?![A-Za-z])|散装|包好", re.I)
SKU_FIM_RE = re.compile(r"/?\s*[A-Za-z]{1,6}\d{0,5}(?:-[A-Za-z0-9]{1,8})+\s*$")


# ----------------------------------------------------------------- utilidades
def chave(txt):
    t = unicodedata.normalize("NFKD", str(txt)).encode("ascii", "ignore").decode()
    return re.sub(r"[^a-z0-9]+", "_", t.lower()).strip("_")


def alnum(txt):
    return re.sub(r"[^A-Z0-9]", "", str(txt).upper())


def limpar_nome_cn(txt):
    t = STATUS_RE.sub(" ", str(txt or ""))
    t = SKU_FIM_RE.sub("", t.strip())
    t = re.sub(r"\s*/\s*$", "", re.sub(r"^\s*/\s*", "", t))
    return re.sub(r"\s+", " ", t).strip()


def extrair_tokens_modelo(txt):
    upper = str(txt).upper()
    tokens = set()
    for m in re.findall(r"[A-Z]{1,6}[- ]?\d{1,5}[A-Z0-9-]*", upper):
        limpo = alnum(m)
        if len(limpo) >= 3:
            tokens.add(limpo)
    for m in re.findall(r"\d{1,5}[-./]\d{1,4}", upper):
        limpo = alnum(m)
        if len(limpo) >= 2:
            tokens.add(limpo)
    for m in re.findall(r"(?<![A-Z0-9])\d{2,6}(?![A-Z0-9])", upper):
        tokens.add(m)
    return tokens


def celula(v, preco=False):
    if v is None:
        return ""
    if isinstance(v, (int, float)):
        if preco:
            return f"{v:.2f}"
        return str(int(v)) if float(v).is_integer() else str(v)
    t = str(v).strip()
    if preco:
        t_num = t.replace("R$", "").strip()
        if re.fullmatch(r"\d+,\d+", t_num):
            t_num = t_num.replace(",", ".")
        try:
            return f"{float(t_num):.2f}"
        except ValueError:
            return t
    return t


# ----------------------------------------------------------------- leitura da planilha
def localizar_planilha(pasta, explicita=None):
    if explicita:
        caminho = Path(explicita)
        if not caminho.is_file():
            raise SystemExit(f"Planilha não encontrada: {caminho}")
        return caminho

    candidatas = []
    for d in (pasta, BASE_DIR):
        if not d.is_dir():
            continue
        for p in d.iterdir():
            if p.is_file() and p.suffix.lower() in EXT_PLANILHA and not p.name.startswith("~$"):
                candidatas.append(p)
    if not candidatas:
        raise SystemExit(f"Nenhuma planilha (.xlsx/.xlsm/.csv) encontrada em {pasta} ou {BASE_DIR}")
    candidatas.sort(key=lambda p: p.stat().st_mtime, reverse=True)
    return candidatas[0]


def ler_planilha(caminho):
    imagens_embutidas = {}
    if caminho.suffix.lower() == ".csv":
        with open(caminho, newline="", encoding="utf-8-sig") as f:
            amostra = f.read(4096)
            f.seek(0)
            delim = ";" if amostra.count(";") > amostra.count(",") else ","
            linhas_com_idx = [(idx, list(r)) for idx, r in enumerate(csv.reader(f, delimiter=delim))]
    else:
        import openpyxl
        wb = openpyxl.load_workbook(caminho, data_only=True)
        ws = wb.active
        linhas_com_idx = [(idx, list(r)) for idx, r in enumerate(ws.iter_rows(values_only=True))]
        for img in getattr(ws, "_images", []):
            try:
                row_idx = img.anchor._from.row
                imagens_embutidas[row_idx] = img._data()
            except Exception:
                pass
        wb.close()

    linhas_com_idx = [
        (idx, l) for idx, l in linhas_com_idx
        if any(c is not None and str(c).strip() != "" for c in l)
    ]
    if not linhas_com_idx:
        raise SystemExit("A planilha está vazia.")

    _, cab_raw = linhas_com_idx[0]
    cabecalho = [chave(c) if c is not None else "" for c in cab_raw]
    colunas = {}
    for campo, nomes in ALIASES.items():
        for i, h in enumerate(cabecalho):
            if h in nomes:
                colunas[campo] = i
                break
        if campo not in colunas:
            for i, h in enumerate(cabecalho):
                if h and any(n in h for n in nomes):
                    colunas[campo] = i
                    break
    if "codigo" not in colunas and "nome_cn" not in colunas and "nome_pt" not in colunas:
        raise SystemExit("Cabeçalho não reconhecido. Colunas lidas: " + ", ".join(h for h in cabecalho if h))

    itens = []
    ordem_seq = 0
    for row_idx, l in linhas_com_idx[1:]:
        primeiro = str(l[0]).strip() if l and l[0] is not None else ""
        if primeiro in ("合计", "总计") or primeiro.lower() == "total":
            continue
        item = {}
        for campo in ALIASES:
            i = colunas.get(campo)
            bruto = l[i] if i is not None and i < len(l) else None
            item[campo] = celula(bruto, preco=(campo == "preco"))
        item["_img_bytes"] = imagens_embutidas.get(row_idx)
        if item["codigo"] or item["nome_cn"] or item["nome_pt"]:
            ordem_seq += 1
            item["_ordem"] = ordem_seq
            itens.append(item)
    return itens


# ----------------------------------------------------------------- imagens e fontes
def indexar_imagens(pasta):
    idx_exato = {}
    arquivos = []
    vistos = set()
    for d in (pasta, BASE_DIR):
        if not d.is_dir():
            continue
        for p in sorted(d.iterdir()):
            if not p.is_file() or p.suffix.lower() not in EXT_IMAGEM:
                continue
            res = p.resolve()
            if res in vistos:
                continue
            vistos.add(res)
            if p.stem.lower().startswith(PREFIXOS_RESERVADOS):
                continue
            k = alnum(p.stem)
            if k and k not in idx_exato:
                idx_exato[k] = p
            tokens = extrair_tokens_modelo(p.stem)
            if k:
                tokens.add(k)
            arquivos.append((p, k, tokens))
    return idx_exato, arquivos


def achar_imagem(item, idx_exato, arquivos):
    if item["imagem"]:
        nome_img = item["imagem"].strip()
        direto = idx_exato.get(alnum(Path(nome_img).stem))
        if direto:
            return direto, "exato"
        for p, _, _ in arquivos:
            if p.name.lower() == nome_img.lower() or p.stem.lower() == Path(nome_img).stem.lower():
                return p, "exato"

    for cand in (item["codigo"], item["codigo2"], item["nome_cn"]):
        c = alnum(cand)
        if c and c in idx_exato:
            return idx_exato[c], "exato"

    tokens_item = set()
    for cand in (item["codigo"], item["codigo2"], item["nome_cn"]):
        if cand:
            tokens_item.update(extrair_tokens_modelo(cand))
            c = alnum(cand)
            if len(c) >= 3:
                tokens_item.add(c)

    melhor = None
    for p, k_arq, tokens_arq in arquivos:
        inter = tokens_item.intersection(tokens_arq)
        for tk in inter:
            if tk.isdigit() and len(tk) < 2:
                continue
            pontuacao = 2 if not tk.isdigit() else 1
            candidato = (pontuacao, len(tk), p)
            if melhor is None or candidato[:2] > melhor[:2]:
                melhor = candidato

    if melhor:
        return melhor[2], "parcial"

    for cand in (item["codigo"], item["codigo2"], item["nome_cn"]):
        c = alnum(cand)
        if len(c) < 5:
            continue
        for p, k_arq, _ in arquivos:
            if len(k_arq) >= 5 and (c in k_arq or k_arq in c):
                return p, "parcial"

    return None, ""


def _detectar_mime_e_ext(raw_bytes, caminho=None):
    if raw_bytes.startswith(b"\x89PNG\r\n\x1a\n"):
        return "image/png", ".png"
    if raw_bytes.startswith(b"\xff\xd8\xff"):
        return "image/jpeg", ".jpg"
    if raw_bytes.startswith(b"RIFF") and raw_bytes[8:12] == b"WEBP":
        return "image/webp", ".webp"
    if raw_bytes.startswith(b"BM"):
        return "image/bmp", ".bmp"
    if caminho and caminho.suffix.lower() in EXT_IMAGEM:
        ext = caminho.suffix.lower()
        mime = {
            ".jpg": "image/jpeg",
            ".jpeg": "image/jpeg",
            ".png": "image/png",
            ".webp": "image/webp",
            ".bmp": "image/bmp",
        }[ext]
        return mime, ext
    return "image/jpeg", ".jpg"


def bytes_para_data_uri(fonte):
    """Preserva qualidade/resolução original; só corrige rotação EXIF se necessário."""
    if isinstance(fonte, Path):
        raw = fonte.read_bytes()
        caminho = fonte
    else:
        raw = fonte
        caminho = None

    try:
        with Image.open(io.BytesIO(raw)) as im:
            exif = im.getexif()
            orientacao = exif.get(274, 1) if exif else 1
            if orientacao and orientacao != 1:
                corrigida = ImageOps.exif_transpose(im)
                buf = io.BytesIO()
                formato = im.format or "PNG"
                if formato.upper() in ("JPG", "JPEG"):
                    corrigida.convert("RGB").save(buf, "JPEG", quality=98, subsampling=0)
                else:
                    corrigida.save(buf, formato)
                raw = buf.getvalue()
    except Exception:
        pass

    mime, _ = _detectar_mime_e_ext(raw, caminho)
    return f"data:{mime};base64," + base64.b64encode(raw).decode()


def arquivo_para_data_uri(caminho):
    mime = {
        ".png": "image/png",
        ".jpg": "image/jpeg",
        ".jpeg": "image/jpeg",
        ".webp": "image/webp",
        ".bmp": "image/bmp",
    }.get(caminho.suffix.lower(), "image/png")
    return f"data:{mime};base64," + base64.b64encode(caminho.read_bytes()).decode()


def achar_asset(pasta, prefixo):
    """Procura logo/cabecalho/rodape na pasta base, na raiz, em templates_assets e derivados."""
    pref_limpo = chave(prefixo)
    candidatos = [
        pasta,
        BASE_DIR,
        BASE_DIR / "templates_assets",
        BASE_DIR / "templates" / "assets",
        BASE_DIR / "assets",
    ]
    for d in candidatos:
        if not d.is_dir():
            continue
        for p in sorted(d.iterdir()):
            if p.is_file() and p.suffix.lower() in EXT_IMAGEM:
                if chave(p.stem).startswith(pref_limpo):
                    print(f"Asset '{prefixo}' encontrado: {p}")
                    return p
    print(f"AVISO: asset '{prefixo}.png' não encontrado; usando topo/rodapé desenhados no HTML.")
    return None


def localizar_fonte(pasta, termo_busca, rotulo):
    locais = [BASE_DIR / "fonts", BASE_DIR, pasta]
    for d in locais:
        if not d.is_dir():
            continue
        for p in sorted(d.iterdir()):
            if p.is_file() and p.suffix.lower() in EXT_FONTE and termo_busca.lower() in p.stem.lower():
                ext = p.suffix.lower()
                mime = {
                    ".otf": "font/otf",
                    ".ttf": "font/ttf",
                    ".woff": "font/woff",
                    ".woff2": "font/woff2",
                }[ext]
                fmt = {
                    ".otf": "opentype",
                    ".ttf": "truetype",
                    ".woff": "woff",
                    ".woff2": "woff2",
                }[ext]
                uri = f"data:{mime};base64," + base64.b64encode(p.read_bytes()).decode()
                print(f"Fonte {rotulo} carregada: {p.name}")
                return uri, fmt
    return None, None


# ----------------------------------------------------------------- tradução
def traduzir_itens(itens, usar_deepl=True):
    try:
        from traduzir_catalogo import (
            LOTE_DEEPL,
            gravar_memoria,
            ler_memoria,
            precisa_revisar,
            traduzir_lote_deepl,
        )
    except ImportError:
        print("AVISO: traduzir_catalogo.py não encontrado ao lado deste script; sem tradução.")
        for it in itens:
            it["origem_pt"] = "planilha" if it["nome_pt"] else ""
            it["revisar"] = ""
        return

    por_sku, por_nome_cn = ler_memoria(MEMORIA_CSV)
    a_traduzir = []
    for it in itens:
        it["revisar"] = ""
        if it["nome_pt"]:
            it["origem_pt"] = "planilha"
            continue

        cn_bruto = it["nome_cn"].strip()
        cn_limpo = limpar_nome_cn(cn_bruto) or cn_bruto

        achado = None
        for sk in (it["codigo"], it["codigo2"]):
            if sk and sk.strip().upper() in por_sku:
                achado = por_sku[sk.strip().upper()]
                break
        if not achado and cn_bruto:
            achado = por_nome_cn.get(cn_bruto) or por_nome_cn.get(cn_limpo)

        if achado and achado.get("nome_pt"):
            it["nome_pt"] = achado["nome_pt"]
            if not it["nome_cn"] and achado.get("nome_cn"):
                it["nome_cn"] = achado["nome_cn"]
            it["origem_pt"] = "memória"
            it["revisar"] = "sim" if achado.get("revisar") == "sim" else ""
        elif cn_bruto:
            a_traduzir.append(it)
        else:
            it["origem_pt"] = ""

    print(
        f"Nomes: {len(itens) - len(a_traduzir)} resolvidos (planilha/memória) | "
        f"{len(a_traduzir)} para o DeepL"
    )
    if not a_traduzir:
        return

    chave_api = os.getenv("DEEPL_API_KEY")
    if not usar_deepl or not chave_api:
        motivo = "--sem-traducao" if not usar_deepl else "DEEPL_API_KEY não encontrada no .env"
        print(f"AVISO: {len(a_traduzir)} nomes ficam sem português ({motivo}).")
        for it in a_traduzir:
            it["origem_pt"] = ""
        return

    unicos = list(dict.fromkeys(limpar_nome_cn(it["nome_cn"]) or it["nome_cn"] for it in a_traduzir))
    resultado = {}
    for i in range(0, len(unicos), LOTE_DEEPL):
        lote = unicos[i:i + LOTE_DEEPL]
        print(f"  traduzindo {i + 1}-{i + len(lote)} de {len(unicos)}...")
        for cn, pt in zip(lote, traduzir_lote_deepl(lote, chave_api)):
            resultado[cn] = pt.strip()

    for it in a_traduzir:
        cn_limpo = limpar_nome_cn(it["nome_cn"]) or it["nome_cn"]
        pt = resultado.get(cn_limpo, "")
        revisar, _ = precisa_revisar(cn_limpo, pt)
        it["nome_pt"] = pt
        it["origem_pt"] = "deepl"
        it["revisar"] = "sim" if revisar else ""
        sku = (it["codigo"] or it["codigo2"]).strip().upper()
        chave_mem = sku or f"CN_{abs(hash(cn_limpo))}"
        por_sku[chave_mem] = {
            "sku": sku,
            "nome_cn": cn_limpo,
            "nome_pt": pt,
            "origem": "deepl-novidades",
            "revisar": it["revisar"],
        }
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


def montar_html(
    cards,
    logo_uri,
    cabecalho_uri,
    rodape_uri,
    fonte_rockorn_uri,
    fonte_rockorn_formato,
    fonte_herokid_uri,
    fonte_herokid_formato,
):
    paginas = [cards[i:i + CARDS_POR_PAGINA] for i in range(0, len(cards), CARDS_POR_PAGINA)]
    caminho_tpl = BASE_DIR / ARQUIVO_TEMPLATE
    if not caminho_tpl.is_file():
        raise SystemExit(f"Template HTML não encontrado: {caminho_tpl}")

    env = Environment(
        loader=FileSystemLoader(str(BASE_DIR)),
        autoescape=select_autoescape(["html"], default_for_string=True),
    )
    template = env.get_template(ARQUIVO_TEMPLATE)
    return template.render(
        paginas=paginas,
        titulo=TITULO,
        logo_uri=logo_uri,
        cabecalho_uri=cabecalho_uri,
        rodape_uri=rodape_uri,
        fonte_rockorn_uri=fonte_rockorn_uri,
        fonte_rockorn_formato=fonte_rockorn_formato,
        fonte_herokid_uri=fonte_herokid_uri,
        fonte_herokid_formato=fonte_herokid_formato,
        cor_verde=COR_VERDE,
        cor_card=COR_CARD,
        whatsapp=WHATSAPP,
        instagram=INSTAGRAM,
        aviso_pt=AVISO_PT,
        aviso_zh=AVISO_ZH,
        slogan_pt=SLOGAN_PT,
        slogan_zh=SLOGAN_ZH,
    )


def gerar_pdf(html, caminho_pdf):
    from playwright.sync_api import sync_playwright
    with sync_playwright() as p:
        navegador = p.chromium.launch()
        pagina = navegador.new_page()
        pagina.set_content(html, wait_until="load")
        pagina.evaluate("document.fonts.ready.then(() => true)")
        pagina.pdf(
            path=str(caminho_pdf),
            format="A4",
            print_background=True,
            prefer_css_page_size=True,
            margin={"top": "0", "right": "0", "bottom": "0", "left": "0"},
        )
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
    idx_exato, arquivos = indexar_imagens(pasta)
    print(f"Planilha: {planilha.name} | {len(itens)} produtos | {len(arquivos)} imagens encontradas")

    traduzir_itens(itens, usar_deepl=not a.sem_traducao)

    cards, relatorio = [], []
    for it in itens:
        ordem = it["_ordem"]
        avisos = []
        foto = None
        origem_img = ""

        if it.get("_img_bytes"):
            origem_img = "(embutida na planilha)"
            try:
                foto = bytes_para_data_uri(it["_img_bytes"])
            except Exception as e:
                avisos.append(f"erro ao extrair imagem da planilha: {e}")

        if not foto:
            foto_path, tipo_match = achar_imagem(it, idx_exato, arquivos)
            if foto_path:
                origem_img = foto_path.name
                if tipo_match == "parcial":
                    avisos.append("imagem por correspondência parcial (conferir)")
                try:
                    foto = bytes_para_data_uri(foto_path)
                except Exception as e:
                    avisos.append(f"erro ao abrir imagem: {e}")
            elif not origem_img:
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
            "ordem": ordem,
            "foto": foto,
            "codigo_exibido": codigo_exibido,
            "mont_zh": mont_zh,
            "mont_pt": mont_pt,
            "pcs_cx": it["pcs_cx"] or "-",
            "preco": it["preco"],
            "nome_cn": it["nome_cn"],
            "nome_pt": it["nome_pt"],
        })
        relatorio.append([
            ordem,
            it["codigo"],
            origem_img,
            it["nome_cn"],
            it["nome_pt"],
            it.get("origem_pt", ""),
            "; ".join(avisos),
        ])

    logo = achar_asset(pasta, "logo")
    cab = achar_asset(pasta, "cabecalho")
    rod = achar_asset(pasta, "rodape")
    fonte_rockorn_uri, fonte_rockorn_fmt = localizar_fonte(pasta, "rockorn", "Rockorn")
    fonte_herokid_uri, fonte_herokid_fmt = localizar_fonte(pasta, "herokid", "Herokid")

    html = montar_html(
        cards,
        arquivo_para_data_uri(logo) if logo else None,
        arquivo_para_data_uri(cab) if cab else None,
        arquivo_para_data_uri(rod) if rod else None,
        fonte_rockorn_uri,
        fonte_rockorn_fmt,
        fonte_herokid_uri,
        fonte_herokid_fmt,
    )

    destino = Path(a.saida) / datetime.now().strftime("%Y-%m-%d_%H%M%S")
    destino.mkdir(parents=True, exist_ok=True)
    if a.html:
        (destino / "novidades.html").write_text(html, encoding="utf-8")
    pdf = destino / "novidades.pdf"
    gerar_pdf(html, pdf)

    with open(destino / "relatorio.csv", "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["ordem", "codigo", "imagem_usada", "nome_cn", "nome_pt", "origem_pt", "avisos"])
        w.writerows(relatorio)

    com_aviso = sum(1 for r in relatorio if r[6])
    paginas = -(-len(cards) // CARDS_POR_PAGINA) if cards else 0
    print(f"\nPDF gerado: {pdf} ({len(cards)} produtos em {paginas} página(s))")
    print(f"Produtos com aviso: {com_aviso} -> veja {destino / 'relatorio.csv'}")


if __name__ == "__main__":
    sys.exit(main())