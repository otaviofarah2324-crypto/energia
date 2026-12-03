"""Leitura e preenchimento da aba Controle_Energia.

A planilha é editada direto no XML do .xlsx: só as células alteradas mudam, então
formatação, fórmulas, filtros, outras abas e vínculos externos ficam intactos
(bibliotecas que reescrevem o arquivo inteiro costumam perder parte disso).
"""
import io
import re
import zipfile

from lxml import etree

from .config import (ABA, FORN_ALUPAR, FORN_CEMIG, FORN_COMERC, FORN_NETZ, MESES,
                     PRIMEIRA_LINHA, Q_CATIVO, Q_INJECAO, Q_LIVRE, TOLERANCIA)

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def q(tag):
    return f"{{{NS}}}{tag}"


def _col(ref):
    return re.sub(r"\d+", "", ref)


def _ci(col):
    n = 0
    for ch in col:
        n = n * 26 + ord(ch) - 64
    return n


def norm(s):
    """Só dígitos, para cruzar identificadores (12.199.068.018-75 -> 1219906801875)."""
    if isinstance(s, float) and s.is_integer():
        s = int(s)  # 3015193409.0 -> 3015193409 (evita o dígito extra do ".0")
    return re.sub(r"\D", "", str(s if s is not None else ""))


def _fmt(v):
    v = float(v)
    return str(int(v)) if v.is_integer() else repr(round(v, 4))


class Livro:
    def __init__(self, dados: bytes):
        self.original = dados
        z = zipfile.ZipFile(io.BytesIO(dados))
        self.ordem = [i.filename for i in z.infolist()]
        self.arq = {n: z.read(n) for n in self.ordem}
        self.alterado = False

        wb = etree.fromstring(self.arq["xl/workbook.xml"])
        aba = next((s for s in wb.iter(q("sheet")) if s.get("name") == ABA), None)
        if aba is None:
            raise ValueError(f"Aba “{ABA}” não encontrada na planilha.")
        rid = aba.get(f"{{{RNS}}}id")
        rels = etree.fromstring(self.arq["xl/_rels/workbook.xml.rels"])
        alvo = next(r.get("Target") for r in rels if r.get("Id") == rid).lstrip("/")
        self.caminho = alvo if alvo.startswith("xl/") else "xl/" + alvo

        self.sst = []
        if "xl/sharedStrings.xml" in self.arq:
            raiz = etree.fromstring(self.arq["xl/sharedStrings.xml"])
            for si in raiz.iter(q("si")):
                self.sst.append("".join(t.text or "" for t in si.iter(q("t"))))

        self.raiz = etree.fromstring(self.arq[self.caminho])
        self.cel, self.estilo, self.linhas = {}, {}, []
        for row in self.raiz.iter(q("row")):
            n = int(row.get("r"))
            if n < PRIMEIRA_LINHA:
                continue
            m = {}
            for c in row:
                if c.tag != q("c"):
                    continue
                col = _col(c.get("r"))
                m[col] = c
                if col not in self.estilo and c.get("s"):
                    self.estilo[col] = c.get("s")
            self.cel[n] = m
            self.linhas.append({"n": n, "el": row, "C": self.val(m.get("C")), "L": self.val(m.get("L")),
                                "O": self.val(m.get("O")), "Q": self.val(m.get("Q")),
                                "F": self.val(m.get("R")), "J": self.val(m.get("J"))})

    # ---------- leitura ----------
    def val(self, c):
        if c is None:
            return None
        t = c.get("t")
        if t == "inlineStr":
            return "".join(x.text or "" for x in c.iter(q("t")))
        v = c.find(q("v"))
        if v is None or v.text is None:
            return None
        if t == "s":
            return self.sst[int(v.text)]
        if t in ("str", "e", "b"):
            return v.text
        return float(v.text)

    def tem_formula(self, c):
        return c is not None and c.find(q("f")) is not None

    def mapa_ids(self, extra=None):
        """identificador (só dígitos) -> nome da unidade. Coluna J da planilha + De-Para extra."""
        m = {}
        for r in self.linhas:
            if r["C"] and r["J"] and len(norm(r["J"])) >= 8:
                m[norm(r["J"])] = r["C"]
        for k, v in (extra or {}).items():
            if norm(k) and v:
                m[norm(k)] = str(v).strip()
        return m

    # ---------- escrita ----------
    def set_cel(self, linha, col, valor=None, formula=None):
        c = self.cel[linha["n"]].get(col)
        if c is None:
            c = etree.Element(q("c"), r=f"{col}{linha['n']}")
            if col in self.estilo:
                c.set("s", self.estilo[col])
            depois = next((x for x in linha["el"] if _ci(_col(x.get("r"))) > _ci(col)), None)
            if depois is None:
                linha["el"].append(c)
            else:
                depois.addprevious(c)
            self.cel[linha["n"]][col] = c
        if "t" in c.attrib:
            del c.attrib["t"]
        for filho in list(c):
            c.remove(filho)
        e = etree.SubElement(c, q("f" if formula else "v"))
        e.text = formula if formula else _fmt(valor)
        self.alterado = True

    def salvar(self) -> bytes:
        if not self.alterado:
            return self.original
        arq = dict(self.arq)
        arq[self.caminho] = etree.tostring(self.raiz, xml_declaration=True, encoding="UTF-8", standalone=True)
        # remove calcChain (evita aviso de reparo no Excel) e força recálculo ao abrir
        if "xl/calcChain.xml" in arq:
            del arq["xl/calcChain.xml"]
            ct = etree.fromstring(arq["[Content_Types].xml"])
            for o in list(ct):
                if o.get("PartName") == "/xl/calcChain.xml":
                    ct.remove(o)
            arq["[Content_Types].xml"] = etree.tostring(ct, xml_declaration=True, encoding="UTF-8", standalone=True)
            rl = etree.fromstring(arq["xl/_rels/workbook.xml.rels"])
            for r in list(rl):
                if (r.get("Target") or "").endswith("calcChain.xml"):
                    rl.remove(r)
            arq["xl/_rels/workbook.xml.rels"] = etree.tostring(rl, xml_declaration=True, encoding="UTF-8", standalone=True)
        wb = etree.fromstring(arq["xl/workbook.xml"])
        cp = wb.find(q("calcPr"))
        if cp is None:
            ant = [e for t in ("definedNames", "externalReferences", "sheets") for e in wb.findall(q(t))]
            cp = etree.Element(q("calcPr"))
            ant[0].addnext(cp) if ant else wb.append(cp)
        cp.set("fullCalcOnLoad", "1")
        arq["xl/workbook.xml"] = etree.tostring(wb, xml_declaration=True, encoding="UTF-8", standalone=True)
        return self._zip(arq)

    def _zip(self, arq):
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
            for n in self.ordem:
                if n in arq:
                    z.writestr(n, arq[n])
        return buf.getvalue()


def _campos(em, it):
    """(Q, R, {coluna: valor}) conforme o emissor."""
    if em == "CEMIG":
        if it.get("modalidade") in (None, "B3"):
            return Q_CATIVO, FORN_CEMIG, {"AB": it.get("consumo_total_kwh"), "AX": it["valor"]}
        return Q_LIVRE, FORN_CEMIG, {"AC": it.get("consumo_hp_kwh"), "AD": it.get("consumo_hfp_kwh"),
                                     "AX": it["valor"]}
    if em in ("NETZ", "COMERC"):
        return Q_INJECAO, (FORN_NETZ if em == "NETZ" else FORN_COMERC), {
            "AE": it.get("energia_kwh"), "AX": it["valor"]}
    return Q_LIVRE, FORN_ALUPAR, {"AX": it["valor"]}  # ALUPAR: só o valor


def lancar(lv: Livro, resultados, depara_extra=None):
    """resultados: lista de (nome_arquivo, json_da_fatura). Preenche o livro e devolve o log."""
    ids = lv.mapa_ids(depara_extra)
    log = []

    def add(arq, em, un, mes, sit, det):
        log.append({"Arquivo": arq, "Fatura": em, "Unidade": un, "Mês": mes, "Situação": sit, "Detalhe": det})

    plano = []
    for arq, j in resultados:
        em, mes, ano = j["emissor"], MESES[int(j["mes"]) - 1], int(j["ano"])
        for it in j["itens"]:
            un = ids.get(norm(it.get("identificador")))
            if not un:
                add(arq, em, "-", f"{mes}/{ano}", "bloqueada",
                    f"UC não cadastrada: {norm(it.get('identificador'))}. Inclua no De-Para e processe de novo.")
                continue
            Q, F, campos = _campos(em, it)
            plano.append({"arq": arq, "em": em, "un": un, "mes": mes, "ano": ano, "Q": Q, "F": F, "campos": campos})

    inj = {}
    for p in plano:
        if p["Q"] == Q_INJECAO:
            k = (p["un"], p["mes"], p["ano"])
            inj[k] = inj.get(k, 0) + float(p["campos"].get("AE") or 0)

    for p in plano:
        rot = f"{p['mes']}/{p['ano']}"
        lin = next((r for r in lv.linhas if r["C"] == p["un"] and r["L"] == p["mes"] and r["O"] == p["ano"]
                    and r["F"] == p["F"] and r["Q"] == p["Q"]), None)
        campos = dict(p["campos"])
        if lin is None:
            det = ", ".join(f"{k}={_fmt(v)}" for k, v in campos.items() if v is not None)
            add(p["arq"], p["em"], p["un"], rot, "sem linha",
                f"Linha ({p['F']}) não existe na planilha. Lançar manualmente: {det}")
            continue

        formula_ab, extra = None, ""
        if campos.get("AB") is not None:  # CEMIG B3: consumo total menos a energia injetada
            total = float(campos["AB"])
            ir = next((r for r in lv.linhas if lin["n"] < r["n"] <= lin["n"] + 3 and r["C"] == p["un"]
                       and r["L"] == p["mes"] and r["O"] == p["ano"] and r["Q"] == Q_INJECAO), None)
            kwh = inj.get((p["un"], p["mes"], p["ano"])) or (
                float(lv.val(lv.cel[ir["n"]].get("AE")) or 0) if ir else 0)
            if ir:
                formula_ab = f"{_fmt(total)}-AE{ir['n']}"
            campos["AB"] = max(0.0, total - kwh)
            extra = " B3: conferir consumo (leitura B3 ainda sem fatura-modelo validada)."

        conflitos, gravar = [], []
        for col, v in campos.items():
            if v is None:
                continue
            c = lv.cel[lin["n"]].get(col)
            if col == "AB" and formula_ab and lv.tem_formula(c):
                continue
            ex = lv.val(c) or 0
            ex = float(ex) if not isinstance(ex, str) else 0
            if ex and abs(ex - float(v)) > TOLERANCIA:
                conflitos.append(f"{col}: planilha {_fmt(ex)} × fatura {_fmt(v)}")
            elif not ex and v:
                gravar.append((col, v))
        if conflitos:
            add(p["arq"], p["em"], p["un"], rot, "divergência", "Não sobrescrito → " + "; ".join(conflitos) + extra)
            continue
        if not gravar:
            add(p["arq"], p["em"], p["un"], rot, "já lançado", "Valores iguais aos da planilha.")
            continue
        for col, v in gravar:
            lv.set_cel(lin, col, v, formula_ab if col == "AB" else None)
        add(p["arq"], p["em"], p["un"], rot, "preenchido",
            f"Linha {lin['n']}: " + ", ".join(f"{c}={_fmt(v)}" for c, v in gravar) + extra)
    return log
