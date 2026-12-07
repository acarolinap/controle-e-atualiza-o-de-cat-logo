"""Fase 4 - Aplica uma ATUALIZAÇÃO (PDF em mandarim, vindo do pptx) sobre o banco.

O banco (catalogo_cards + catalogo_paginas) é o catálogo único. Esta fase lê o PDF de
atualização com o MESMO extrator da base (Fases 1, 1b e 1c), detecta também cards em
imagem pura (sem texto PCS/CX) na posição exata da grade 3x3, compara cada card com o
banco e monta o novo catálogo preservando a ordem exata do PDF de origem.

Uso:
  python fase4_atualizacao.py "Catalogo ZN Lukton 02.12.pdf" --rotulo 2026-02-12              # simulação
  python fase4_atualizacao.py "Catalogo ZN Lukton 02.12.pdf" --rotulo 2026-02-12 --aplicar    # backup + grava
  python fase4_atualizacao.py "Catalogo ZN Lukton 02.12.pdf" --rotulo 2026-02-12 --so-leitura # sem banco

  --precos precos.csv         (sku;preco_brl;preco_promocional) troca o 00.00 do PDF
  --traducoes arq.csv         memória de nomes (padrão: traducoes_pt.csv)
  --cards-imagem arq.csv      memória por hash de cards em imagem pura (padrão: cards_imagem.csv)
  --traduzir-api              usa API da Anthropic para nomes pendentes e cards em imagem pura
"""
import argparse
import base64
import csv
import hashlib
import io
import json
import os
import re
import sys
import urllib.request
from collections import Counter
from datetime import datetime
from pathlib import Path

DB_CONFIG = {
    "dbname": os.getenv("DB_NAME", "lukton_catalog"),
    "user": os.getenv("DB_USER", "admin"),
    "password": os.getenv("DB_PASSWORD", "admin"),
    "host": os.getenv("DB_HOST", "localhost"),
    "port": os.getenv("DB_PORT", "5432"),
}

CARDS_POR_PAGINA = 9
CAMPOS = ("preco_brl", "preco_promocional", "pcs_cx", "nome_pt", "nome_cn", "status_montagem")
CAMPOS_NOME = ("nome_pt", "nome_cn")
SECAO_BANCO = {"NOVIDADES": "novidades", "PROMOÇÃO": "promocao", "PROMOCAO": "promocao"}
ROTULO_SECAO = {"novidades": "NOVIDADES", "promocao": "PROMOÇÃO", None: "catálogo comum"}
FOTO_MIN_PX = 400        # abaixo disso a foto é avisada como baixa resolução (base: ~590 px)

# Parâmetros geométricos (em pontos PDF) para diferenciar foto de produto vs card inteiro em imagem pura
IMG_CARD_LARG_MIN = 140.0
IMG_CARD_LARG_MAX_NORMAL = 260.0
IMG_CARD_ALT_MIN_ACHATADO = 165.0
IMG_CARD_ALT_MAX_ACHATADO = 280.0
IMG_CARD_SLOT_LARG = 215.0
IMG_CARD_RECORTE_FOTO = 0.66


# ================================================================= leitura do PDF
def _ordenar_grade(itens, tolerancia_y=60.0):
    """Ordena itens de uma página em ordem de leitura (linha por linha, esquerda -> direita)."""
    if not itens:
        return []
    ordenados_y = sorted(itens, key=lambda it: (it["y0"], it["x0"]))
    linhas = []
    for it in ordenados_y:
        if not linhas or (it["y0"] - linhas[-1]["y_ref"]) > tolerancia_y:
            linhas.append({"y_ref": it["y0"], "itens": [it]})
        else:
            linhas[-1]["itens"].append(it)
    saida = []
    for ln in linhas:
        saida.extend(sorted(ln["itens"], key=lambda it: it["x0"]))
    return saida


def _caixas_pcs_pagina(pg):
    """Retorna os retângulos dos rótulos PCS/CX e Unid.CX na camada de texto da página."""
    return pg.search_for("PCS/CX") + pg.search_for("PC/CX") + pg.search_for("Unid.CX")


def _tem_texto_card_abaixo(r, caixas_pcs):
    """True se há texto de rodapé de card (PCS/CX ou Unid.CX) logo abaixo do retângulo r."""
    if r is None:
        return True
    for tr in caixas_pcs:
        cx = (tr.x0 + tr.x1) / 2.0
        if (r.x0 - 25.0) <= cx <= (r.x1 + 25.0) and (r.y1 - 25.0) <= tr.y0 <= (r.y1 + 95.0):
            return True
    return False


def _extrair_cards_imagem_pura(doc, pg, pasta, caixas_pcs):
    """Detecta blocos de cards achatados em imagem pura na página (1, 2 ou 3 cards colados).
    Retorna lista de dicts com coordenadas (x0, y0), hash determinístico, card completo e foto recortada."""
    from PIL import Image

    blocos = []
    vistos_rect = set()
    larg_pag = pg.rect.width

    for img_info in pg.get_images(full=True):
        xref = img_info[0]
        for r in pg.get_image_rects(xref):
            if not (IMG_CARD_LARG_MIN <= r.width <= larg_pag * 0.98
                    and IMG_CARD_ALT_MIN_ACHATADO < r.height < IMG_CARD_ALT_MAX_ACHATADO):
                continue
            if _tem_texto_card_abaixo(r, caixas_pcs):
                continue  # foto alta de card normal (tem PCS/CX em texto abaixo, ex.: págs. 5-11)
            chave_rect = (round(r.x0), round(r.y0), round(r.width), round(r.height))
            if chave_rect in vistos_rect:
                continue
            vistos_rect.add(chave_rect)

            info = doc.extract_image(xref)
            raw_bytes = info["image"]
            n_slots = max(1, min(3, round(r.width / IMG_CARD_SLOT_LARG)))

            with Image.open(io.BytesIO(raw_bytes)) as im:
                im = im.convert("RGB")
                w_px, h_px = im.size
                for s in range(n_slots):
                    h_card = hashlib.sha1(raw_bytes + f"|{s}/{n_slots}".encode()).hexdigest()[:16]
                    x_px0 = int(round(s * w_px / n_slots))
                    x_px1 = int(round((s + 1) * w_px / n_slots))
                    card_im = im.crop((x_px0, 0, x_px1, h_px))

                    arq_card = pasta / f"card_img_{h_card}.jpg"
                    if not arq_card.exists():
                        card_im.save(arq_card, "JPEG", quality=92)

                    h_foto = max(1, int(round(card_im.height * IMG_CARD_RECORTE_FOTO)))
                    foto_im = card_im.crop((0, 0, card_im.width, h_foto))
                    arq_foto = pasta / f"foto_img_{h_card}.jpg"
                    if not arq_foto.exists():
                        foto_im.save(arq_foto, "JPEG", quality=92)

                    blocos.append({
                        "eh_imagem_pura": True,
                        "x0": r.x0 + s * (r.width / n_slots),
                        "y0": r.y0,
                        "hash_imagem": h_card,
                        "card_completo": arq_card.as_posix(),
                        "foto": (arq_foto.as_posix(), card_im.width),
                    })
    return blocos

def ler_atualizacao(pdf, pasta_fotos):
    """Roda o extrator da base no PDF e mescla com cards em imagem pura na ordem exata da grade.
    Retorna (brutos, titulos, promos, fotos, avisos_pdf).
    fotos: {(pagina, posicao): (caminho, largura_px)}"""
    import pymupdf
    import fase1_extrator as f1
    import fase1b_secoes as f1b
    import fase1c_fotos as f1c

    class _Args:
        debug = None

    paginas, _ = f1.carregar(pdf)
    brutos_por_pag, vistos = {}, {}
    for n, chars, imgs, dims, _render, _salvar in paginas():
        palavras = f1.montar_palavras(f1.dedup_chars(chars))
        cards_pg = f1.processar_geral(n, palavras, imgs, dims, _Args, lambda *a, **k: None, vistos)
        if cards_pg:
            brutos_por_pag[n] = cards_pg

    titulos, promos = f1b.analisar(pdf)

    brutos_finais, fotos, avisos_pdf = [], {}, []
    pasta = Path(pasta_fotos)
    pasta.mkdir(parents=True, exist_ok=True)

    doc = pymupdf.open(pdf)
    try:
        for n, pg in enumerate(doc, 1):
            cards_txt = brutos_por_pag.get(n, [])
            n_txt = len(cards_txt)
            caixas_pcs = _caixas_pcs_pagina(pg)

            # 1. Fotos normais (inclui fotos altas que têm PCS/CX em texto abaixo)
            lista_f1c = list(f1c.fotos_da_pagina(pg))
            fotos_normais_raw = [
                {"xref": xref, "r": r,
                 "x0": r.x0 if r is not None else 0.0,
                 "y0": r.y0 if r is not None else 0.0}
                for xref, r in lista_f1c
                if r is None or (
                    r.width <= IMG_CARD_LARG_MAX_NORMAL
                    and (r.height <= IMG_CARD_ALT_MIN_ACHATADO or _tem_texto_card_abaixo(r, caixas_pcs))
                )
            ]
            fotos_normais = _ordenar_grade(fotos_normais_raw)

            # 2. Blocos de cards inteiros achatados em imagem pura (sem texto PCS/CX abaixo)
            itens_img_pura = _extrair_cards_imagem_pura(doc, pg, pasta, caixas_pcs)

            if n_txt == 0 and not itens_img_pura:
                continue

            if n_txt > 0 and len(fotos_normais) != n_txt:
                avisos_pdf.append(
                    f"pág {n}: {n_txt} cards de texto x {len(fotos_normais)} fotos normais"
                )

            # 3. Associa cada card de texto à sua foto normal (e coordenadas na grade)
            itens_txt = []
            for idx, b in enumerate(cards_txt):
                b = dict(b)
                if idx < len(fotos_normais):
                    fn = fotos_normais[idx]
                    itens_txt.append({
                        "eh_imagem_pura": False,
                        "x0": fn["x0"],
                        "y0": fn["y0"],
                        "xref": fn["xref"],
                        "bruto": b,
                    })
                else:
                    itens_txt.append({
                        "eh_imagem_pura": False,
                        "x0": (idx % 3) * 230.0,
                        "y0": 170.0 + (idx // 3) * 230.0,
                        "xref": None,
                        "bruto": b,
                    })

            # 4. Ordena TODOS os cards da página na ordem exata de leitura da grade 3x3
            itens_ordenados = _ordenar_grade(itens_txt + itens_img_pura)
            for pos, it in enumerate(itens_ordenados, 1):
                if it["eh_imagem_pura"]:
                    fotos[(n, pos)] = it["foto"]
                    brutos_finais.append({
                        "pagina": n,
                        "_posicao_grade": pos,
                        "_eh_imagem_pura": True,
                        "_hash_imagem": it["hash_imagem"],
                        "_card_completo": it["card_completo"],
                        "sku": None,
                        "preco_cn": None,
                        "preco_promocional": None,
                        "pcs_cx": None,
                        "nome_pt": None,
                        "nome_cn": None,
                        "status_montagem": None,
                        "secao": None,
                        "avisos": ["card em imagem pura"],
                    })
                else:
                    b = it["bruto"]
                    b["_posicao_grade"] = pos
                    if it["xref"] is not None:
                        dados, ext, _origem = f1c.bytes_da_foto(doc, it["xref"])
                        arq = pasta / f"p{n:03d}_{pos:02d}.{ext}"
                        arq.write_bytes(dados)
                        fotos[(n, pos)] = (arq.as_posix(), doc.extract_image(it["xref"])["width"])
                        if not _txt(b.get("sku")):
                            b["_hash_imagem"] = hashlib.sha1(dados).hexdigest()[:16]
                            b["_card_completo"] = arq.as_posix()
                    brutos_finais.append(b)
    finally:
        doc.close()

    return brutos_finais, titulos, promos, fotos, avisos_pdf


# ================================================================= normalização (pura)
def _txt(v):
    v = str(v).strip() if v is not None else ""
    return v if v not in ("", "/") else None


def _num_csv(v):
    v = (v or "").strip().replace(",", ".")
    return round(float(v), 2) if v else None


def _int_csv(v):
    v = (v or "").strip().replace(",", ".")
    return int(float(v)) if v else None


def montar_cards_update(brutos, titulos, promos, fotos, precos=None):
    """Transforma a saída do extrator em cards normalizados da atualização.
    O preço do PDF é replicado como está (00.00 vira 0.0); só fica None se não foi lido."""
    cards, pos = [], {}
    for p in brutos:
        pg = int(p["pagina"])
        pos_pg = int(p.get("_posicao_grade") or (pos.get(pg, 0) + 1))
        pos[pg] = pos_pg
        eh_img_pura = bool(p.get("_eh_imagem_pura"))
        preco = p.get("preco_cn")
        preco = round(float(preco), 2) if preco is not None else None
        secao = titulos.get(pg) or SECAO_BANCO.get((p.get("secao") or "").upper())
        foto = fotos.get((pg, pos_pg))
        avisos = [a for a in p.get("avisos", []) if not a.startswith("Unid.CX zerado")]
        if not eh_img_pura:
            if preco == 0:
                avisos.append("preço 00.00 no PDF (replicado)")
            elif preco is None:
                avisos.append("preço não lido")
        if foto and foto[1] < FOTO_MIN_PX and not eh_img_pura:
            avisos.append(f"foto baixa resolução ({foto[1]} px)")
        if not foto:
            avisos.append("sem foto")
        sku = (_txt(p.get("sku")) or "").upper() or None
        cards.append({
            "pagina_pdf": pg, "posicao_pdf": pos_pg, "sku": sku, "secao": secao,
            "preco_brl": preco, "preco_promocional": p.get("preco_promocional"),
            "pcs_cx": p.get("pcs_cx"), "nome_pt": _txt(p.get("nome_pt")),
            "nome_cn": _txt(p.get("nome_cn")),
            "status_montagem": (_txt(p.get("status_montagem")) or "").lower() or None,
            "imagem": foto[0] if foto else None,
            "hash_imagem": p.get("_hash_imagem"),
            "card_completo": p.get("_card_completo"),
            "avisos": avisos,
        })
    for pr in promos:                       # promoções detectadas pela 1b (inclui 'promocao:' em latim)
        alvo = next((c for c in cards if c["pagina_pdf"] == pr["pagina"] and c["sku"] == pr["sku"]
                     and c["preco_promocional"] is None), None)
        if alvo:
            alvo["preco_promocional"] = pr["preco_promocional"]
    for c in cards:
        extra = (precos or {}).get(c["sku"])
        if extra:
            for k in ("preco_brl", "preco_promocional"):
                if extra.get(k) is not None:
                    c[k] = extra[k]
            c["avisos"] = [a for a in c["avisos"] if not a.startswith("preço 00.00")]
    return cards


def _ler_csv(caminho):
    p = Path(caminho)
    if not p.exists():
        return []
    linhas = p.read_text(encoding="utf-8-sig").splitlines()
    if not linhas:
        return []
    delim = ";" if linhas[0].count(";") >= linhas[0].count(",") else ","
    return list(csv.DictReader(linhas, delimiter=delim))


def ler_precos(caminho):
    """CSV sku;preco_brl;preco_promocional (aceita , ou ; e vírgula decimal)."""
    return {(r["sku"] or "").strip().upper(): {"preco_brl": _num_csv(r.get("preco_brl")),
                                              "preco_promocional": _num_csv(r.get("preco_promocional"))}
            for r in _ler_csv(caminho)}


# ================================================================= memória de cards em imagem pura
def ler_cards_imagem(caminho):
    """{hash: {sku, nome_pt, nome_cn, preco_brl, preco_promocional, pcs_cx, status_montagem, card_completo}}.
    Só considera linhas que já tenham hash e sku preenchidos."""
    saida = {}
    for r in _ler_csv(caminho):
        h = (r.get("hash") or "").strip()
        sku = (_txt(r.get("sku")) or "").upper() or None
        if not h or not sku:
            continue
        saida[h] = {
            "sku": sku,
            "nome_pt": _txt(r.get("nome_pt")),
            "nome_cn": _txt(r.get("nome_cn")),
            "preco_brl": _num_csv(r.get("preco_brl")),
            "preco_promocional": _num_csv(r.get("preco_promocional")),
            "pcs_cx": _int_csv(r.get("pcs_cx")),
            "status_montagem": (_txt(r.get("status_montagem")) or "").lower() or None,
            "card_completo": _txt(r.get("card_completo")),
        }
    return saida


def salvar_cards_imagem(caminho, novos):
    """Acrescenta à memória global (cards_imagem.csv) os hashes que ainda não estão lá."""
    existentes = ler_cards_imagem(caminho)
    faltam = [(h, d) for h, d in novos.items() if h not in existentes and d.get("sku")]
    if not faltam:
        return 0
    p = Path(caminho)
    novo_arquivo = not p.exists() or not p.read_text(encoding="utf-8-sig").strip()
    with open(p, "a", newline="", encoding="utf-8-sig" if novo_arquivo else "utf-8") as f:
        w = csv.writer(f, delimiter=";")
        if novo_arquivo:
            w.writerow(["hash", "sku", "nome_pt", "nome_cn", "preco_brl",
                        "preco_promocional", "pcs_cx", "status_montagem", "card_completo"])
        for h, d in faltam:
            w.writerow([
                h, d.get("sku") or "", d.get("nome_pt") or "", d.get("nome_cn") or "",
                "" if d.get("preco_brl") is None else d["preco_brl"],
                "" if d.get("preco_promocional") is None else d["preco_promocional"],
                "" if d.get("pcs_cx") is None else d["pcs_cx"],
                d.get("status_montagem") or "",
                d.get("card_completo") or "",
            ])
    return len(faltam)


def salvar_pendencias_cards_imagem(caminho, pendentes):
    """Gera pendencias_cards_imagem.csv deduplicado por hash para preenchimento manual."""
    vistos = set()
    Path(caminho).parent.mkdir(parents=True, exist_ok=True)
    with open(caminho, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["hash", "sku", "nome_pt", "nome_cn", "preco_brl", "preco_promocional",
                    "pcs_cx", "status_montagem", "pagina_pdf", "posicao", "card_completo"])
        for u in pendentes:
            h = u["hash_imagem"]
            if h in vistos:
                continue
            vistos.add(h)
            w.writerow([
                h, u.get("sku") or "", u.get("nome_pt") or "", u.get("nome_cn") or "",
                "" if u.get("preco_brl") is None else u["preco_brl"],
                "" if u.get("preco_promocional") is None else u["preco_promocional"],
                "" if u.get("pcs_cx") is None else u["pcs_cx"],
                u.get("status_montagem") or "",
                u["pagina_pdf"], u["posicao_pdf"], u.get("card_completo") or "",
            ])
    return len(vistos)

def ler_cards_imagem_api(itens):
    """Lê dados (SKU, nome, preço, PCS/CX, montagem) de cards em imagem pura via API da Anthropic."""
    chave_api = os.getenv("ANTHROPIC_API_KEY")
    if not chave_api:
        print("AVISO: --traduzir-api sem ANTHROPIC_API_KEY definida; pulando leitura de cards em imagem.")
        return {}
    modelo = os.getenv("ANTHROPIC_MODEL", "claude-haiku-5-5")
    prompt = (
        "Extraia os dados de cada card de produto de catálogo atacadista. "
        "Para cada imagem, identifique: hash (exatamente o informado), sku (código do modelo, ex.: HJ-720), "
        "nome_cn (nome em chinês impresso), nome_pt (nome comercial curto em português do Brasil, máx. 60 chars), "
        "preco_brl (número decimal de Unid.CX), preco_promocional (número decimal se houver preço promocional/特价, "
        "senão null), pcs_cx (inteiro de PCS/CX), status_montagem ('montado' para 包好/Montado, "
        "'desmontado' para 散装/Desmontado, ou null). "
        "Responda SOMENTE um JSON: [{\"hash\": \"...\", \"sku\": \"...\", \"nome_pt\": \"...\", "
        "\"nome_cn\": \"...\", \"preco_brl\": 0.0, \"preco_promocional\": null, \"pcs_cx\": 0, "
        "\"status_montagem\": \"montado\"}]."
    )
    saida = {}
    for i in range(0, len(itens), 6):
        lote = itens[i:i + 6]
        conteudo = [{"type": "text", "text": prompt}]
        for it in lote:
            arq = Path(it["card_completo"])
            if not arq.exists():
                continue
            conteudo.append({"type": "text", "text": f"hash: {it['hash']}"})
            conteudo.append({"type": "image", "source": {
                "type": "base64", "media_type": "image/jpeg",
                "data": base64.b64encode(arq.read_bytes()).decode()}})
        req = urllib.request.Request(
            "https://api.anthropic.com/v1/messages", method="POST",
            data=json.dumps({"model": modelo, "max_tokens": 2500,
                             "messages": [{"role": "user", "content": conteudo}]}).encode(),
            headers={"content-type": "application/json", "x-api-key": chave_api,
                     "anthropic-version": "2023-06-01"})
        try:
            with urllib.request.urlopen(req, timeout=90) as r:
                texto = "".join(b.get("text", "") for b in json.load(r)["content"])
            for o in json.loads(re.search(r"\[.*\]", texto, re.S).group(0)):
                h = (o.get("hash") or "").strip()
                sku = (_txt(o.get("sku")) or "").upper() or None
                if not h or not sku:
                    continue
                saida[h] = {
                    "sku": sku,
                    "nome_pt": _txt(o.get("nome_pt")),
                    "nome_cn": _txt(o.get("nome_cn")),
                    "preco_brl": round(float(o["preco_brl"]), 2) if o.get("preco_brl") is not None else None,
                    "preco_promocional": (round(float(o["preco_promocional"]), 2)
                                          if o.get("preco_promocional") is not None else None),
                    "pcs_cx": int(o["pcs_cx"]) if o.get("pcs_cx") is not None else None,
                    "status_montagem": (_txt(o.get("status_montagem")) or "").lower() or None,
                    "card_completo": next((x["card_completo"] for x in lote if x["hash"] == h), None),
                }
        except Exception as erro:
            print(f"AVISO: falha na API ao ler lote de cards em imagem ({erro}); ficam como pendência.")
    return saida


def resolver_cards_imagem(update, memoria_img, ler_api=None):
    """Preenche os cards detectados em imagem pura usando memória por hash (e API opcional)."""
    abertos = []
    for u in update:
        h = u.get("hash_imagem")
        if not h:
            continue
        dados = memoria_img.get(h)
        if dados:
            _aplicar_dados_imagem(u, dados, "memória")
        else:
            abertos.append(u)

    novos_api = {}
    if abertos and ler_api:
        pedidos, vistos = [], set()
        for u in abertos:
            h = u["hash_imagem"]
            if h not in vistos and u.get("card_completo"):
                vistos.add(h)
                pedidos.append({"hash": h, "card_completo": u["card_completo"]})
        novos_api = ler_api(pedidos)
        for u in abertos:
            dados = novos_api.get(u["hash_imagem"])
            if dados:
                _aplicar_dados_imagem(u, dados, "API")

    pendentes = [u for u in update if u.get("hash_imagem") and not u.get("sku")]
    return pendentes, novos_api


def _aplicar_dados_imagem(u, dados, origem):
    u["sku"] = dados["sku"]
    for k in ("nome_pt", "nome_cn", "preco_brl", "preco_promocional", "pcs_cx", "status_montagem"):
        if dados.get(k) is not None:
            u[k] = dados[k]
    u["avisos"] = [a for a in u["avisos"] if a not in ("card em imagem pura", "SKU não encontrado")]
    u["avisos"].append(f"card em imagem ({origem})")
    if u["preco_brl"] == 0 and "preço 00.00 no PDF (replicado)" not in u["avisos"]:
        u["avisos"].append("preço 00.00 no PDF (replicado)")
    elif u["preco_brl"] is None and "preço não lido" not in u["avisos"]:
        u["avisos"].append("preço não lido")


# ================================================================= nomes em português
def norm(chave):
    return re.sub(r"\s+", " ", (chave or "").strip()).upper()


def ler_traducoes(caminho):
    """{chave normalizada: nome_pt}; só linhas com nome_pt preenchido."""
    return {norm(r.get("chave")): (r.get("nome_pt") or "").strip()
            for r in _ler_csv(caminho) if norm(r.get("chave")) and (r.get("nome_pt") or "").strip()}


def salvar_traducoes(caminho, novos):
    """Acrescenta à memória as traduções que ainda não estão lá. novos: {chave: (nome, origem)}."""
    existentes = ler_traducoes(caminho)
    faltam = [(k, v) for k, v in novos.items() if norm(k) not in existentes]
    if not faltam:
        return 0
    p = Path(caminho)
    novo_arquivo = not p.exists() or not p.read_text(encoding="utf-8-sig").strip()
    with open(p, "a", newline="", encoding="utf-8-sig" if novo_arquivo else "utf-8") as f:
        w = csv.writer(f, delimiter=";")
        if novo_arquivo:
            w.writerow(["chave", "nome_pt", "origem"])
        for k, (nome, origem) in faltam:
            w.writerow([k, nome, origem])
    return len(faltam)


def traduzir_api(itens):
    """Traduz com a API da Anthropic. itens: [{chave, nome_cn, foto}]."""
    chave_api = os.getenv("ANTHROPIC_API_KEY")
    if not chave_api:
        print("AVISO: --traduzir-api sem ANTHROPIC_API_KEY definida; pulando a API.")
        return {}
    modelo = os.getenv("ANTHROPIC_MODEL", "claude-haiku-5-5")
    prompt = ("Você nomeia produtos de um catálogo atacadista brasileiro. Para cada item, devolva um "
              "nome comercial curto em português do Brasil (máx. 60 caracteres), com o produto "
              "primeiro e depois o modificador (ex.: 'Controle PS4 sem fio'). Mantenha modelos, "
              "tamanhos e volumes (V, ml, GB). Itens com 'nome_cn' devem ser traduzidos desse texto; "
              "itens com imagem têm o nome em chinês impresso na legenda da foto. Responda SOMENTE "
              "um JSON: [{\"chave\": \"...\", \"nome_pt\": \"...\"}].")
    saida = {}
    for i in range(0, len(itens), 15):
        lote = itens[i:i + 15]
        conteudo = [{"type": "text", "text": prompt}]
        for it in lote:
            conteudo.append({"type": "text", "text": json.dumps(
                {"chave": it["chave"], "nome_cn": it.get("nome_cn")}, ensure_ascii=False)})
            if not it.get("nome_cn") and it.get("foto") and Path(it["foto"]).exists():
                conteudo.append({"type": "image", "source": {
                    "type": "base64", "media_type": "image/jpeg",
                    "data": base64.b64encode(Path(it["foto"]).read_bytes()).decode()}})
        req = urllib.request.Request(
            "https://api.anthropic.com/v1/messages", method="POST",
            data=json.dumps({"model": modelo, "max_tokens": 2000,
                             "messages": [{"role": "user", "content": conteudo}]}).encode(),
            headers={"content-type": "application/json", "x-api-key": chave_api,
                     "anthropic-version": "2023-06-01"})
        try:
            with urllib.request.urlopen(req, timeout=90) as r:
                texto = "".join(b.get("text", "") for b in json.load(r)["content"])
            for o in json.loads(re.search(r"\[.*\]", texto, re.S).group(0)):
                nome = str(o.get("nome_pt", "")).strip()
                if o.get("chave") and 3 <= len(nome) <= 80:
                    saida[o["chave"]] = nome
        except Exception as erro:
            print(f"AVISO: falha na API para um lote ({erro}); esses itens ficam como pendência.")
    return saida


def resolver_nomes(update, base_cards, memoria, traduzir=None):
    """Preenche nome_pt dos cards da atualização. Retorna (pendentes, novos_da_api)."""
    base_sku = {c["sku"]: c["nome_pt"] for c in base_cards if c.get("sku") and c.get("nome_pt")}
    base_cn = {norm(c["nome_cn"]): c["nome_pt"] for c in base_cards
               if c.get("nome_cn") and c.get("nome_pt")}
    abertos = []
    for u in update:
        u["nome_origem"] = ("card imagem" if u.get("hash_imagem") else "pdf") if u["nome_pt"] else None
        if u["nome_pt"] or not u["sku"]:
            continue
        for origem, nome in (("memória (SKU)", memoria.get(norm(u["sku"]))),
                             ("memória (nome chinês)", memoria.get(norm(u["nome_cn"])) if u["nome_cn"] else None),
                             ("banco (SKU)", base_sku.get(u["sku"])),
                             ("banco (nome chinês)", base_cn.get(norm(u["nome_cn"])) if u["nome_cn"] else None)):
            if nome:
                u["nome_pt"], u["nome_origem"] = nome, origem
                break
        else:
            abertos.append(u)
    novos = {}
    if abertos and traduzir:
        pedidos, vistos = [], set()
        for u in abertos:
            chave = u["nome_cn"] or u["sku"]
            if chave not in vistos:
                vistos.add(chave)
                pedidos.append({"chave": chave, "nome_cn": u["nome_cn"], "foto": u["imagem"]})
        for chave, nome in traduzir(pedidos).items():
            novos[chave] = (nome, "api-revisar")
        for u in abertos:
            nome = novos.get(u["nome_cn"] or u["sku"])
            if nome:
                u["nome_pt"], u["nome_origem"] = nome[0], "API (revisar)"
    pendentes = [u for u in update if u["sku"] and not u["nome_pt"]]
    return pendentes, novos


def salvar_pendencias(caminho, pendentes):
    vistos = set()
    with open(caminho, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["chave", "nome_pt", "sku", "nome_cn", "foto"])
        for u in pendentes:
            chave = u["nome_cn"] or u["sku"]
            if chave in vistos:
                continue
            vistos.add(chave)
            w.writerow([chave, "", u["sku"], u["nome_cn"] or "(só na foto)", u["imagem"] or ""])
    return len(vistos)


# ================================================================= planejamento (puro)
def tipo_do_card(u):
    if u["preco_promocional"] is not None or u["secao"] == "promocao":
        return "promocao"
    if u["secao"] == "novidades":
        return "novidade"
    return "insercao"


def planejar(update, base_cards, base_paginas, rotulo, fotos="manter"):
    """Copia a ordem exata (pagina_pdf, posicao_pdf) do PDF de origem e aplica as atualizações no banco."""
    por_sku = {}
    for c in base_cards:
        c = dict(c)
        c.setdefault("origem", "base")
        if c.get("sku"):
            por_sku.setdefault(c["sku"], []).append(c)

    presentes = set()
    paginas_ordem = []
    blocos_map = {}  # pagina_pdf -> {"secao": ..., "cards": []}
    linhas = []

    update_ordenado = sorted(
        update,
        key=lambda c: (int(c["pagina_pdf"]), int(c["posicao_pdf"])),
    )

    for u in update_ordenado:
        pg_pdf = int(u["pagina_pdf"])
        pos_pdf = int(u["posicao_pdf"])
        tipo = tipo_do_card(u)
        ocorr = por_sku.get(u["sku"], []) if u["sku"] else []
        existe = bool(ocorr)
        destino = u["secao"] if u["secao"] in ("novidades", "promocao") else None

        if pg_pdf not in blocos_map:
            blocos_map[pg_pdf] = {"secao": destino, "cards": []}
            paginas_ordem.append(pg_pdf)
        elif blocos_map[pg_pdf]["secao"] is None and destino is not None:
            blocos_map[pg_pdf]["secao"] = destino

        linha = {
            "pagina_pdf": pg_pdf,
            "posicao": pos_pdf,
            "sku": u["sku"] or "",
            "tipo": tipo,
            "situacao": "existente" if existe else "novo",
            "acao": "",
            "destino": ROTULO_SECAO[destino],
            "mudancas": "",
            "nome_pt": u.get("nome_pt") or "",
            "nome_origem": u.get("nome_origem") or "",
            "avisos": "; ".join(u["avisos"]),
        }
        linhas.append(linha)

        if not u["sku"]:
            linha["situacao"] = "?"
            if u.get("hash_imagem"):
                linha["acao"] = "PULADO: card em imagem pura (preencher pendencias_cards_imagem.csv)"
            else:
                linha["acao"] = "PULADO: SKU não lido (preencher à mão)"
            continue

        repetido_secao = (u["sku"], destino) in presentes

        if existe:
            ref = ocorr[0]
            card_final = dict(ref)
            mud = []
            for k in CAMPOS:
                if u[k] is None:
                    continue
                if k in CAMPOS_NOME and card_final.get(k):
                    continue  # tradução existente não é sobrescrita
                if k == "preco_brl" and u[k] == 0 and card_final.get(k):
                    continue  # 00.00 não apaga preço real
                if card_final.get(k) != u[k]:
                    mud.append(f"{k}: {card_final.get(k)} -> {u[k]}")
                    card_final[k] = u[k]
            if (fotos == "atualizar" or repetido_secao) and u["imagem"]:
                card_final["imagem"] = u["imagem"]
            elif not card_final.get("imagem"):
                card_final["imagem"] = u["imagem"] or ref.get("imagem")
            linha["mudancas"] = " | ".join(mud)
            linha["acao"] = "ATUALIZAR (repetido na seção)" if repetido_secao else "ATUALIZAR (reordenado)"
        else:
            card_final = {k: u[k] for k in CAMPOS + ("imagem",)}
            card_final.update(sku=u["sku"], origem=rotulo)
            linha["acao"] = "INSERIR (repetido na seção)" if repetido_secao else "INSERIR"

        presentes.add((u["sku"], destino))
        blocos_map[pg_pdf]["cards"].append(card_final)
    finais, paginas = [], []
    for novo_num_pag, pg_pdf in enumerate(paginas_ordem, 1):
        bloco = blocos_map[pg_pdf]
        paginas.append((novo_num_pag, bloco["secao"]))
        for novo_pos, c in enumerate(bloco["cards"], 1):
            c = dict(c)
            c["pagina"], c["posicao"] = novo_num_pag, novo_pos
            finais.append(c)

    return finais, paginas, linhas


# ================================================================= banco
def _num(v):
    return float(v) if v is not None else None


def ler_base(conn):
    with conn.cursor() as cur:
        cur.execute("SELECT column_name FROM information_schema.columns WHERE table_name='catalogo_cards'")
        colunas = {r[0] for r in cur.fetchall()}
        extra = ", origem" if "origem" in colunas else ""
        cur.execute("SELECT pagina, posicao, sku, preco_brl, preco_promocional, pcs_cx, nome_pt, "
                    f"nome_cn, status_montagem, imagem{extra} FROM catalogo_cards ORDER BY pagina, posicao")
        nomes = ["pagina", "posicao", "sku", "preco_brl", "preco_promocional", "pcs_cx", "nome_pt",
                 "nome_cn", "status_montagem", "imagem"] + (["origem"] if extra else [])
        cards = [dict(zip(nomes, r)) for r in cur.fetchall()]
        for c in cards:
            c["preco_brl"], c["preco_promocional"] = _num(c["preco_brl"]), _num(c["preco_promocional"])
        cur.execute("SELECT pagina, secao FROM catalogo_paginas ORDER BY pagina")
        paginas = cur.fetchall()
    return cards, paginas


def gravar(conn, cards, paginas, rotulo):
    from psycopg2 import sql
    from psycopg2.extras import execute_values
    sufixo = re.sub(r"[^a-z0-9]+", "_", rotulo.lower()).strip("_")
    backups = []
    with conn.cursor() as cur:
        cur.execute("ALTER TABLE catalogo_cards ADD COLUMN IF NOT EXISTS origem VARCHAR(40)")
        for tabela in ("catalogo_cards", "catalogo_paginas"):
            nome = f"{tabela}_bkp_{sufixo}"
            cur.execute("SELECT to_regclass(%s)", (nome,))
            if cur.fetchone()[0]:
                nome += datetime.now().strftime("_%H%M%S")
            cur.execute(sql.SQL("CREATE TABLE {} AS SELECT * FROM {}").format(
                sql.Identifier(nome), sql.Identifier(tabela)))
            backups.append(nome)
        cur.execute("TRUNCATE catalogo_cards, catalogo_paginas")
        execute_values(cur, "INSERT INTO catalogo_paginas (pagina, secao) VALUES %s", paginas)
        execute_values(cur, """INSERT INTO catalogo_cards (pagina, posicao, sku, preco_brl,
                preco_promocional, pcs_cx, nome_pt, nome_cn, status_montagem, imagem, origem) VALUES %s""",
                       [(c["pagina"], c["posicao"], c["sku"], c["preco_brl"], c["preco_promocional"],
                         c["pcs_cx"], c["nome_pt"], c["nome_cn"], c["status_montagem"], c["imagem"],
                         c.get("origem")) for c in cards])
    conn.commit()
    return backups


# ================================================================= relatório
def salvar_csv(caminho, linhas):
    Path(caminho).parent.mkdir(parents=True, exist_ok=True)
    try:
        with open(caminho, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.DictWriter(f, fieldnames=["pagina_pdf", "posicao", "sku", "tipo", "situacao", "acao",
                                              "destino", "nome_pt", "nome_origem", "mudancas", "avisos"])
            w.writeheader()
            w.writerows(linhas)
    except PermissionError:
        raise PermissionError(f"Feche o arquivo '{caminho}' no Excel (ou outro programa) e rode novamente.")


def resumo_leitura(update, avisos_pdf):
    imgs_puras = [c for c in update if c.get("hash_imagem")]
    print(f"Atualização: {len(update)} cards em {len({c['pagina_pdf'] for c in update})} páginas")
    if imgs_puras:
        unicos = len({c["hash_imagem"] for c in imgs_puras})
        pags = sorted({c["pagina_pdf"] for c in imgs_puras})
        print(f"  cards em imagem pura: {len(imgs_puras)} ({unicos} únicos) nas págs {pags}")
    print("  títulos das páginas: " + ", ".join(
        f"{k or '(sem título)'}: {v}" for k, v in Counter(c["secao"] for c in update).items()))
    print(f"  em promoção: {sum(c['preco_promocional'] is not None for c in update)}")
    tipos = Counter(a.split(" (")[0] for c in update for a in c["avisos"])
    for t, q in tipos.most_common():
        print(f"  {q:4d} cards: {t}")
    for a in avisos_pdf:
        print(f"  AVISO: {a}")


def resumo_plano(linhas, base_n, finais, paginas):
    cont = Counter((l["tipo"], l["situacao"]) for l in linhas)
    print("\nPlano (tipo x situação):")
    for (t, s), q in sorted(cont.items()):
        print(f"  {t:9s} {s:10s} {q:4d}")
    acoes = Counter(l["acao"].split(" ")[0].rstrip(":") for l in linhas)
    print("Ações: " + ", ".join(f"{k}: {v}" for k, v in acoes.items()))
    ign = [l for l in linhas if l["acao"].startswith("IGNORADO") or "já está na seção" in l["acao"]]
    if ign:
        print(f"Não repetidos (mesmo SKU na mesma seção): {len(ign)} cards -> "
              + ", ".join(sorted({l['sku'] for l in ign})))
    mudou = [l for l in linhas if l["mudancas"]]
    print(f"Cards existentes com dados alterados: {len(mudou)}")
    for l in mudou[:8]:
        print(f"    {l['sku']}: {l['mudancas'][:110]}")
    print(f"Banco: {base_n} cards -> {len(finais)} cards em {len(paginas)} páginas")


# ================================================================= main
def main():
    ap = argparse.ArgumentParser(description="Aplica uma atualização (PDF) sobre o banco.")
    ap.add_argument("pdf")
    ap.add_argument("--rotulo", default=datetime.now().strftime("%Y-%m-%d"),
                    help="identifica a atualização (nome do backup e coluna origem)")
    ap.add_argument("--aplicar", action="store_true", help="grava no banco (padrão: só simula)")
    ap.add_argument("--so-leitura", action="store_true", help="só lê o PDF, sem acessar o banco")
    ap.add_argument("--precos", help="CSV sku;preco_brl;preco_promocional (opcional)")
    ap.add_argument("--traducoes", default="traducoes_pt.csv", help="memória de nomes em português")
    ap.add_argument("--cards-imagem", default="cards_imagem.csv",
                    help="memória por hash de cards em imagem pura")
    ap.add_argument("--traduzir-api", action="store_true",
                    help="usa a API da Anthropic para nomes e cards em imagem pura (ANTHROPIC_API_KEY)")
    ap.add_argument("--fotos", choices=["manter", "atualizar"], default="manter",
                    help="foto de card existente: manter a do banco ou trocar pela da atualização")
    ap.add_argument("--saida", default="saida_atualizacoes")
    ap.add_argument("--forcar", action="store_true", help="aplica mesmo com bloqueios")
    a = ap.parse_args()

    pasta = Path(a.saida) / re.sub(r"[^\w.-]+", "_", a.rotulo)
    brutos, titulos, promos, fotos, avisos_pdf = ler_atualizacao(a.pdf, pasta / "fotos")
    update = montar_cards_update(brutos, titulos, promos, fotos,
                                 ler_precos(a.precos) if a.precos else None)

    # cards em imagem pura: incorpora pendências já preenchidas na memória global por hash
    arq_pend_img = pasta / "pendencias_cards_imagem.csv"
    preenchidos_img = ler_cards_imagem(arq_pend_img)
    if preenchidos_img:
        salvar_cards_imagem(a.cards_imagem, preenchidos_img)
    memoria_img = ler_cards_imagem(a.cards_imagem)
    pend_imgs, da_api_img = resolver_cards_imagem(
        update, memoria_img, ler_cards_imagem_api if a.traduzir_api else None
    )
    if da_api_img:
        salvar_cards_imagem(a.cards_imagem, da_api_img)

    resumo_leitura(update, avisos_pdf)

    if pend_imgs:
        n_img = salvar_pendencias_cards_imagem(arq_pend_img, pend_imgs)
        print(f"  {n_img} cards únicos em imagem pura pendentes -> preencha {arq_pend_img} e rode de novo")

    conn, base_cards, base_pag = None, [], []
    if not a.so_leitura:
        import psycopg2
        conn = psycopg2.connect(**DB_CONFIG)
    try:
        if conn:
            base_cards, base_pag = ler_base(conn)

        # nomes em português: memória + pendências já preenchidas pelo usuário (viram memória)
        arq_pend = pasta / "pendencias_nomes.csv"
        preenchidas = ler_traducoes(arq_pend)
        if preenchidas:
            salvar_traducoes(a.traducoes, {k: (v, "manual") for k, v in preenchidas.items()})
        memoria = ler_traducoes(a.traducoes)
        pendentes, da_api = resolver_nomes(update, base_cards, memoria,
                                           traduzir_api if a.traduzir_api else None)
        if da_api:
            salvar_traducoes(a.traducoes, da_api)
        origens = Counter(u["nome_origem"] for u in update if u["nome_origem"])
        print("Nomes em português: " + ", ".join(f"{k}: {v}" for k, v in origens.items())
              + f" | pendentes: {len(pendentes)}")
        if pendentes:
            n = salvar_pendencias(arq_pend, pendentes)
            print(f"  {n} nomes pendentes -> preencha a coluna nome_pt em {arq_pend} e rode de novo")
        pasta.mkdir(parents=True, exist_ok=True)
        (pasta / "atualizacao.json").write_text(json.dumps(update, ensure_ascii=False, indent=1),
                                                encoding="utf-8")
        if a.so_leitura:
            print(f"\nLeitura salva em {pasta / 'atualizacao.json'} (banco não acessado).")
            return

        finais, paginas, linhas = planejar(update, base_cards, base_pag, a.rotulo, a.fotos)
        salvar_csv(pasta / "relatorio.csv", linhas)
        resumo_plano(linhas, len(base_cards), finais, paginas)
        print(f"Relatório: {pasta / 'relatorio.csv'}")

        bloqueios = []
        if any(not c["sku"] and not c.get("hash_imagem") for c in update):
            bloqueios.append("há cards sem SKU lido")
        if pend_imgs:
            bloqueios.append(f"{len(pend_imgs)} cards em imagem pura sem dados (veja pendencias_cards_imagem.csv)")
        if avisos_pdf:
            bloqueios.append("há páginas com nº de fotos diferente do nº de cards")
        if pendentes:
            bloqueios.append(f"{len(pendentes)} cards sem nome em português (veja pendencias_nomes.csv)")
        if not update:
            bloqueios.append("nenhum card lido no PDF")
        if not a.aplicar:
            print("\nSIMULAÇÃO: nada foi gravado. Confira o relatório e rode de novo com --aplicar.")
            if bloqueios:
                print("  Bloqueios para aplicar: " + "; ".join(bloqueios))
            return
        if bloqueios and not a.forcar:
            print("\nNada foi gravado. Bloqueios: " + "; ".join(bloqueios) + " (--forcar ignora)")
            sys.exit(1)
        backups = gravar(conn, finais, paginas, a.rotulo)
    except Exception as erro:
        if conn:
            conn.rollback()
        print(f"Erro (nada foi gravado): {erro}")
        sys.exit(1)
    finally:
        if conn:
            conn.close()
    print(f"\nGRAVADO: {len(finais)} cards em {len(paginas)} páginas.")
    print("Backups: " + ", ".join(backups))
    print(f"Para desfazer: TRUNCATE catalogo_cards, catalogo_paginas; "
          f"INSERT INTO catalogo_cards SELECT * FROM {backups[0]}; "
          f"INSERT INTO catalogo_paginas SELECT * FROM {backups[1]};")


if __name__ == "__main__":
    main()