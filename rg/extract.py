"""Leitura das faturas, 100% local (sem API e sem IA externa).

- COMERC e ALUPAR: PDF com texto -> regex sobre o texto.
- CEMIG e NETZ: PDF de imagem -> OCR (Tesseract) + regex, com duas camadas de conferência: (1) cada valor
  precisa aparecer em 2+ lugares da fatura; (2) duas leituras independentes do OCR precisam coincidir.
  Se divergir, a fatura é bloqueada (nunca grava chute).

Todas devolvem o mesmo formato:
{"emissor", "mes", "ano", "valor_total_fatura", "itens": [{"identificador", "modalidade",
 "consumo_total_kwh", "consumo_hp_kwh", "consumo_hfp_kwh", "energia_kwh", "valor"}]}
"""
import io
import re
import shutil
from collections import Counter

import pdfplumber

from .config import MESES

ABREV = ["JAN", "FEV", "MAR", "ABR", "MAI", "JUN", "JUL", "AGO", "SET", "OUT", "NOV", "DEZ"]
_DIN = r"(\d{1,3}(?:\.\d{3})*,\d{2})(?!\d)"  # dinheiro BR; o (?!\d) evita ler '1,08193' como '1,08'


def _num(s: str) -> float:
    """'17.782,75' -> 17782.75"""
    return float(s.replace(".", "").replace(",", "."))


def _inteiro_br(s: str) -> float:
    """'4.803' (kWh) -> 4803"""
    return float(s.replace(".", ""))


def _item(ident, **kw):
    base = {"identificador": ident, "modalidade": None, "consumo_total_kwh": None, "consumo_hp_kwh": None,
            "consumo_hfp_kwh": None, "energia_kwh": None, "valor": None}
    base.update(kw)
    return base


# ---------------------------------------------------------------- texto e OCR
def texto_pdf(dados: bytes) -> str:
    with pdfplumber.open(io.BytesIO(dados)) as pdf:
        return "\n".join((p.extract_text() or "") for p in pdf.pages)


def tesseract_ok() -> bool:
    return shutil.which("tesseract") is not None


_idioma_cache = None


def _idioma() -> str:
    global _idioma_cache
    if _idioma_cache is None:
        import pytesseract
        _idioma_cache = "por+eng" if "por" in pytesseract.get_languages(config="") else "eng"
    return _idioma_cache


def _render_pagina(dados: bytes, i: int = 0):
    import pypdfium2 as pdfium
    return pdfium.PdfDocument(dados)[i].render(scale=300 / 72).to_pil().convert("L")


def _variantes(img):
    """Pré-processamentos distintos da mesma página, para obter leituras independentes."""
    from PIL import ImageOps
    yield img
    g = ImageOps.autocontrast(img.resize((int(img.width * 1.25), int(img.height * 1.25))))
    yield g
    yield g.point(lambda p: 255 if p > 150 else 0)


def _assinatura(j):
    it = j["itens"][0]
    return (j["emissor"], j["mes"], j["ano"], j["valor_total_fatura"], it["identificador"], it["consumo_hp_kwh"],
            it["consumo_hfp_kwh"], it["consumo_total_kwh"], it["energia_kwh"])


def ler_imagem(img):
    """OCR com CONSENSO: só aceita quando 2 leituras independentes (pré-processamentos diferentes)
    produzem exatamente os mesmos dados (UC, mês, valor, consumos). Uma UC lida com 1 dígito errado
    poderia cair em OUTRA unidade válida, então a UC também precisa passar por esse consenso."""
    import pytesseract
    lidas, erros = [], []
    for var in _variantes(img):
        t = pytesseract.image_to_string(var, lang=_idioma(), config="--psm 6")
        try:
            j = next((x for x in (ler_cemig(t), ler_netz(t)) if x), None)
        except ValueError as e:
            erros.append(str(e))
            continue
        if j is None:
            erros.append("Emissor não identificado.")
            continue
        if any(_assinatura(o) == _assinatura(j) for o in lidas):
            return j
        lidas.append(j)
    if lidas:
        raise ValueError("Leituras do OCR divergem entre si (UC/valores). Confira a fatura manualmente.")
    raise ValueError(erros[0] if erros else "Emissor não identificado.")


# ---------------------------------------------------------------- conferência cruzada
def _votar(cands, rotulo):
    c = Counter(x for x in cands if x is not None)
    if not c:
        raise ValueError(f"{rotulo}: não localizado no OCR.")
    (v, n), *resto = c.most_common()
    if n < 2 or (resto and resto[0][1] == n):
        raise ValueError(f"{rotulo}: leitura sem confirmação ({dict(c)}). Confira a fatura manualmente.")
    return v


def _apos_rotulo(t, rotulo, regex_valor):
    """Valor (último casamento) na linha seguinte a cada linha que contém o rótulo."""
    linhas = t.splitlines()
    achados = []
    for i, ln in enumerate(linhas):
        if re.search(rotulo, ln, re.I):
            prox = next((x for x in linhas[i + 1:] if x.strip()), "")
            m = re.findall(regex_valor, prox)
            if m:
                achados.append(m[-1])
    return achados


_UC = re.compile(r"(?<!\d)(\d{1,2})[.,]\s?(\d{3})[.,]\s?(\d{3})[.,]\s?(\d{3})\s?[-–—.]\s?(\d{2})(?!\d)")


def _uc(t):
    """UC só com dígitos (12.199.068.018-75 -> 1219906801875). Aceita variações de pontuação do OCR."""
    c = Counter("".join(g) for g in _UC.findall(t))
    return c.most_common(1)[0][0] if c else None


# ---------------------------------------------------------------- CEMIG / NETZ
def ler_cemig(t: str):
    if not (re.search(r"CEMIG", t, re.I) and re.search(r"Unidade\s+Consumidora|DOCUMENTO\s+AUXILIAR", t, re.I)):
        return None
    uc = _uc(t)
    if not uc:
        raise ValueError("CEMIG: N.º da unidade consumidora não localizado.")
    meses = [(ABREV.index(m.group(1).upper()) + 1, int(m.group(2))) for m in re.finditer(
        r"\b(Jan|Fev|Mar|Abr|Mai|Jun|Jul|Ago|Set|Out|Nov|Dez)[a-zç]*/(20\d\d)\b", t, re.I)]
    mes, ano = _votar(meses, "CEMIG: mês de referência")
    valor = _votar([_num(x) for x in (
        _apos_rotulo(t, r"Valor a pagar", _DIN)
        + re.findall(r"^\s*TOTAL\s+" + _DIN, t, re.M)
        + _apos_rotulo(t, r"Total a pagar", _DIN))], "CEMIG: valor a pagar")

    if re.search(r"A4\s*Verde|Tarifa\s+Verde", t, re.I):
        modal = "A4_VERDE"
    elif re.search(r"A4\s*Azul|Tarifa\s+Azul", t, re.I):
        modal = "A4_AZUL"
    elif re.search(r"\bA4\b", t):
        raise ValueError("CEMIG: A4 sem identificar Verde/Azul.")
    else:
        modal = "B3"

    if modal == "B3":
        # NÃO VALIDADO (sem fatura B3 de exemplo): 1ª linha de consumo/energia ativa em kWh.
        m = re.search(r"^\W*(?:Consumo|Energia\s+El[eé]trica|Energia\s+Ativa)[^\n]*?\bkWh\s+([\d.]+)(?![\d,])",
                      t, re.I | re.M)
        if not m:
            raise ValueError("CEMIG B3: consumo em kWh não localizado (leitura B3 ainda não validada).")
        it = _item(uc, modalidade=modal, consumo_total_kwh=_inteiro_br(m.group(1)), valor=valor)
    else:
        pre = r"(?:Encargo|Energia(?:\s+Ativa)?)"
        hp = re.search(pre + r"\s+HP\s+kWh\s+([\d.]+)(?![\d,])", t)
        hfp = re.search(pre + r"\s+HFP\s+kWh\s+([\d.]+)(?![\d,])", t)
        if not (hp and hfp):
            raise ValueError("CEMIG A4: consumo HP/HFP não localizado.")
        hp_v, hfp_v = _inteiro_br(hp.group(1)), _inteiro_br(hfp.group(1))
        h = re.search(rf"\b{ABREV[mes - 1]}/{ano % 100}\s+\d+\s+\d+\s+([\d.]+)\s+([\d.]+)\s+\d", t, re.I)
        if not h:
            raise ValueError("CEMIG A4: Histórico de Consumo não localizado para confirmar HP/HFP.")
        if (_inteiro_br(h.group(1)), _inteiro_br(h.group(2))) != (hp_v, hfp_v):
            raise ValueError(f"CEMIG A4: HP/HFP divergem entre Valores Faturados ({hp_v:g}/{hfp_v:g}) "
                             f"e Histórico ({h.group(1)}/{h.group(2)}).")
        it = _item(uc, modalidade=modal, consumo_hp_kwh=hp_v, consumo_hfp_kwh=hfp_v, valor=valor)
    return {"emissor": "CEMIG", "mes": mes, "ano": ano, "valor_total_fatura": valor, "itens": [it]}


def ler_netz(t: str):
    if not (re.search(r"NETZ", t) and re.search(r"INJETADA", t, re.I)):
        return None
    uc = _uc(t)
    if not uc:
        raise ValueError("NETZ: nº da instalação CEMIG não localizado.")
    meses = [(ABREV.index(m.group(1)) + 1, 2000 + int(m.group(2)))
             for m in re.finditer(r"\b(JAN|FEV|MAR|ABR|MAI|JUN|JUL|AGO|SET|OUT|NOV|DEZ)/(\d{2})\b", t)]
    mes, ano = _votar(meses, "NETZ: mês de referência")
    valor = _votar([_num(x) for x in (
        re.findall(r"TOTAL\s+CLIENTE\s+NETZ\s+R?\$?\s*" + _DIN, t, re.I)
        + _apos_rotulo(t, r"VALOR A PAGAR", _DIN))], "NETZ: valor a pagar")
    e = re.search(r"ENERGIA\s+INJETADA\s+NETZ\s+kWh\s+" + _DIN, t, re.I)
    if not e:
        raise ValueError("NETZ: energia injetada (kWh) não localizada.")
    return {"emissor": "NETZ", "mes": mes, "ano": ano, "valor_total_fatura": valor,
            "itens": [_item(uc, energia_kwh=_num(e.group(1)), valor=valor)]}


# ---------------------------------------------------------------- COMERC / ALUPAR (texto)
_LINHA_COMERC = re.compile(
    r"^(\d{10})\s+.*?\s\S+%\s+([\d.]+)\s+\d+,\d+\s+"
    r"([\d.]+,\d{2})\s+([\d.]+,\d{2})\s+([\d.]+,\d{2})\s+([\d.]+,\d{2})\s*$", re.M)


def ler_comerc(t: str):
    if not (re.search(r"COMERC ENERGIA|vagalume", t, re.I) and "Instala" in t):
        return None
    m = re.search(r"(?<![\d/])(0[1-9]|1[0-2])/(20\d\d)(?!\d)", t)  # ignora a data de emissão
    itens = [_item(g[0], energia_kwh=_inteiro_br(g[1]), valor=_num(g[4]))  # g[4] = Custo Total
             for g in _LINHA_COMERC.findall(t)]
    tot = re.search(r"Valor Total:?[\s\S]{0,60}?R\$\s*([\d.]+,\d{2})", t)
    if not (m and itens):
        return None
    return {"emissor": "COMERC", "mes": int(m.group(1)), "ano": int(m.group(2)),
            "valor_total_fatura": _num(tot.group(1)) if tot else None, "itens": itens}


def ler_alupar(t: str):
    if not (re.search(r"alup", t, re.I) and "Código da UC" in t):
        return None
    uc = re.search(r"Código da UC:\s*(\d{10})", t)
    mes = re.search(r"\b(" + "|".join(MESES) + r")\b", t, re.I)
    venc = re.search(r"(\d{2})/(\d{2})/(\d{2,4})\s+R\$", t)
    val = re.search(r"Total a Pagar:?\s*R\$\s*([\d.]+,\d{2})", t, re.I)
    if not (uc and mes and venc and val):
        return None
    n_mes = [x.lower() for x in MESES].index(mes.group(1).lower()) + 1
    ano_v = int(venc.group(3)) + (2000 if len(venc.group(3)) == 2 else 0)
    ano = ano_v - 1 if n_mes > int(venc.group(2)) else ano_v
    valor = _num(val.group(1))
    return {"emissor": "ALUPAR", "mes": n_mes, "ano": ano, "valor_total_fatura": valor,
            "itens": [_item(uc.group(1), valor=valor)]}


# ---------------------------------------------------------------- entrada principal
def ler_fatura(dados: bytes):
    """Devolve (json, origem). origem = 'texto' ou 'ocr'. Levanta ValueError/RuntimeError se não ler."""
    try:
        t = texto_pdf(dados)
    except Exception:
        t = ""
    if len(t.strip()) > 200:
        for leitor in (ler_comerc, ler_alupar):
            j = leitor(t)
            if j:
                return j, "texto"
        for leitor in (ler_cemig, ler_netz):  # PDFs CEMIG/NETZ que tenham camada de texto
            try:
                j = leitor(t)
            except ValueError:
                j = None
            if j:
                return j, "texto"
    if not tesseract_ok():
        raise RuntimeError("Fatura de imagem (CEMIG/NETZ) exige o Tesseract OCR instalado (veja o README).")
    return ler_imagem(_render_pagina(dados)), "ocr"


def validar(j: dict, tolerancia: float = 0.011):
    """Devolve mensagem de erro ou None."""
    if j.get("emissor") not in ("CEMIG", "NETZ", "COMERC", "ALUPAR"):
        return "Emissor não identificado."
    if not (j.get("mes") and j.get("ano") and j.get("itens")):
        return "Mês, ano ou itens não identificados."
    if not 1 <= int(j["mes"]) <= 12:
        return "Mês inválido."
    if j["emissor"] == "COMERC" and j.get("valor_total_fatura") is not None:
        s = sum(float(i.get("valor") or 0) for i in j["itens"])
        if abs(s - float(j["valor_total_fatura"])) > tolerancia:
            return (f"Soma dos itens ({s:.2f}) diferente do Valor Total "
                    f"({float(j['valor_total_fatura']):.2f}). Nenhum item gravado.")
    if any((i.get("valor") or 0) <= 0 for i in j["itens"]):
        return "Item com valor zerado ou ilegível."
    return None
