"""Leitura das faturas.

- COMERC e ALUPAR (PDF com texto): regex, sem custo e sem IA.
- CEMIG e NETZ (PDF de imagem): o Claude lê o PDF.

Todas devolvem o mesmo formato:
{"emissor", "mes", "ano", "valor_total_fatura", "itens": [{"identificador", "modalidade",
 "consumo_total_kwh", "consumo_hp_kwh", "consumo_hfp_kwh", "energia_kwh", "valor"}]}
"""
import base64
import io
import json
import re

import pdfplumber

from .config import MESES

MODELO_PADRAO = "claude-sonnet-5-5"

PROMPT = """Você extrai dados de faturas de energia da SANEOURO (Ouro Preto/MG). Analise o PDF e responda SOMENTE com JSON, sem comentários:
{"emissor":"CEMIG|NETZ|COMERC|ALUPAR","mes":1-12,"ano":2026,"valor_total_fatura":numero|null,"itens":[{"identificador":"texto","modalidade":"B3|A4_VERDE|A4_AZUL"|null,"consumo_total_kwh":numero|null,"consumo_hp_kwh":numero|null,"consumo_hfp_kwh":numero|null,"energia_kwh":numero|null,"valor":numero}]}
Números no padrão BR (ponto = milhar, vírgula = decimal) devem virar número JSON (46.709 -> 46709; 9.500,00 -> 9500; 17.782,75 -> 17782.75). Se um campo não estiver legível use null; nunca invente.
CEMIG: identificador = "N.º DA UNIDADE CONSUMIDORA"; mes/ano = "Referente a"; valor = "Valor a pagar"; modalidade pela "Modalidade Tarifária" (TUSD Livre A4 Verde -> A4_VERDE; A4 Azul -> A4_AZUL; senão B3). Se B3: consumo_total_kwh = consumo ativo do mês em kWh. Se A4: consumo_hp_kwh e consumo_hfp_kwh = linhas "Componente Encargo HP" e "Componente Encargo HFP" (kWh). "Desconto Comp." e "Ajuste de Desconto" NÃO são energia injetada.
NETZ: um item; identificador = "Nº INSTALAÇÃO CEMIG" (NÃO o nº do cliente nem o nº da fatura); mes/ano = "MÊS DE REFERÊNCIA"; energia_kwh = quantidade de "ENERGIA INJETADA NETZ"; valor = "TOTAL CLIENTE NETZ" (já líquido do desconto; não use o valor bruto).
COMERC (Sou Vagalume, Consórcio Comerc Energia MG): UM item por linha da tabela; identificador = coluna Instalação; energia_kwh = Energia Compensada (kWh); valor = Custo Total (R$) (não Economia); mes/ano = "Mês de Referência" (MM/AAAA, não use a data de emissão); valor_total_fatura = "Valor Total" do rodapé (veja todas as páginas).
ALUPAR: um item; identificador = "Código da UC"; mes = "Mês de consumo"; ano = ano do vencimento (ano - 1 se o mês de consumo for posterior ao mês do vencimento); valor = "Total a Pagar" COM ICMS (ignore o valor sem ICMS); não extrair consumo."""


def _num(s: str) -> float:
    """'17.782,75' -> 17782.75"""
    return float(s.replace(".", "").replace(",", "."))


def _inteiro_br(s: str) -> float:
    """'4.803' (kWh) -> 4803"""
    return float(s.replace(".", ""))


def texto_pdf(dados: bytes) -> str:
    with pdfplumber.open(io.BytesIO(dados)) as pdf:
        return "\n".join((p.extract_text() or "") for p in pdf.pages)


_LINHA_COMERC = re.compile(
    r"^(\d{10})\s+.*?\s\S+%\s+([\d.]+)\s+\d+,\d+\s+"
    r"([\d.]+,\d{2})\s+([\d.]+,\d{2})\s+([\d.]+,\d{2})\s+([\d.]+,\d{2})\s*$", re.M)


def ler_comerc(t: str):
    if not (re.search(r"COMERC ENERGIA|vagalume", t, re.I) and "Instala" in t):
        return None
    m = re.search(r"(?<![\d/])(0[1-9]|1[0-2])/(20\d\d)(?!\d)", t)  # ignora a data de emissão
    itens = [{"identificador": g[0], "modalidade": None, "consumo_total_kwh": None,
              "consumo_hp_kwh": None, "consumo_hfp_kwh": None,
              "energia_kwh": _inteiro_br(g[1]), "valor": _num(g[4])}  # g[4] = Custo Total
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
            "itens": [{"identificador": uc.group(1), "modalidade": None, "consumo_total_kwh": None,
                       "consumo_hp_kwh": None, "consumo_hfp_kwh": None, "energia_kwh": None,
                       "valor": valor}]}


def ler_com_claude(dados: bytes, api_key: str, modelo: str = MODELO_PADRAO) -> dict:
    import anthropic  # import tardio: só é necessário para CEMIG/NETZ
    cli = anthropic.Anthropic(api_key=api_key)
    r = cli.messages.create(
        model=modelo, max_tokens=3000,
        messages=[{"role": "user", "content": [
            {"type": "document", "source": {"type": "base64", "media_type": "application/pdf",
                                            "data": base64.standard_b64encode(dados).decode()}},
            {"type": "text", "text": PROMPT}]}])
    txt = "".join(b.text for b in r.content if b.type == "text")
    ini, fim = txt.find("{"), txt.rfind("}")
    if ini < 0 or fim < 0:
        raise ValueError("Resposta da IA sem JSON.")
    return json.loads(txt[ini:fim + 1])


def ler_fatura(dados: bytes, api_key=None, modelo: str = MODELO_PADRAO):
    """Devolve (json, origem). origem = 'texto' ou 'claude'."""
    try:
        t = texto_pdf(dados)
    except Exception:
        t = ""
    if len(t.strip()) > 200:
        for leitor in (ler_comerc, ler_alupar):
            j = leitor(t)
            if j:
                return j, "texto"
    if not api_key:
        raise RuntimeError("Fatura sem texto (CEMIG/NETZ) exige ANTHROPIC_API_KEY configurada.")
    return ler_com_claude(dados, api_key, modelo), "claude"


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
