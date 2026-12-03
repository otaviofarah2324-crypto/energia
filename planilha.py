"""Leitura e preenchimento da aba Controle_Energia.

A planilha é editada direto no XML do .xlsx: só as células alteradas mudam, então
formatação, fórmulas, filtros, outras abas e vínculos externos ficam intactos
(bibliotecas que reescrevem o arquivo inteiro costumam perder parte disso).

Quando uma fatura pertence a uma unidade/mês/fornecedor ainda sem linha na aba
Controle_Energia, uma nova linha é inserida automaticamente em ordem alfabética
por Unidade (coluna C), mantendo o par CEMIG + Injeção, reaproveitando estrutura
e fórmulas da linha vizinha e atualizando referências deslocadas na planilha.
"""
from copy import deepcopy
import io
import re
import unicodedata
import zipfile

from lxml import etree

from .config import (ABA, FORN_ALUPAR, FORN_CEMIG, FORN_COMERC, FORN_NETZ, MESES,
                     PRIMEIRA_LINHA, Q_CATIVO, Q_INJECAO, Q_LIVRE, TOLERANCIA)

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
XML_NS = "http://www.w3.org/XML/1998/namespace"

_REF_RE = re.compile(
    r"(?P<sheet>(?:'[^']+'|[A-Za-z0-9_.\u00C0-\u017F]+)!)?(?P<c1>\$?[A-Z]{1,3})(?P<r1>\$?\d+)"
    r"(?::(?P<c2>\$?[A-Z]{1,3})(?P<r2>\$?\d+))?(?![\w(])"
)
_STR_SPLIT_RE = re.compile(r'("[^"]*")')


def q(tag):
    return f"{{{NS}}}{tag}"


def _col(ref):
    return re.sub(r"\d+", "", ref)


def _row_num(ref):
    m = re.search(r"(\d+)", ref or "")
    return int(m.group(1)) if m else 0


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


def _chave_texto(s):
    """Chave normalizada sem acentos e minúscula para ordenação alfabética da coluna C."""
    txt = unicodedata.normalize("NFKD", str(s or "").strip())
    txt = "".join(ch for ch in txt if not unicodedata.combining(ch))
    return re.sub(r"\s+", " ", txt).casefold()


def _num_mes(mes_nome):
    try:
        return MESES.index(str(mes_nome).strip()) + 1
    except ValueError:
        return 0


def _prioridade_forn(forn, q_fonte):
    """Garante o par CEMIG primeiro e Injeção / Mercado Livre logo abaixo."""
    if forn == FORN_CEMIG:
        return 0
    if forn == FORN_NETZ:
        return 1
    if forn == FORN_COMERC:
        return 2
    if forn == FORN_ALUPAR:
        return 3
    return 4 if q_fonte == Q_INJECAO else 5


def _fmt(v):
    v = float(v)
    return str(int(v)) if v.is_integer() else repr(round(v, 4))


def _sheet_matches(sheet_prefix):
    if not sheet_prefix:
        return False
    nome = sheet_prefix[:-1]
    if nome.startswith("'") and nome.endswith("'"):
        nome = nome[1:-1].replace("''", "'")
    return nome.casefold() == ABA.casefold()


def _deslocar_formula(formula: str, k: int, is_target_sheet: bool) -> str:
    """Atualiza referências de células/intervalos em fórmulas quando uma linha é inserida em k."""
    if not formula:
        return formula

    def _sub_ref(m):
        sheet = m.group("sheet")
        aplica = (sheet is None or _sheet_matches(sheet)) if is_target_sheet else _sheet_matches(sheet)
        if not aplica:
            return m.group(0)
        c1, r1_raw = m.group("c1"), m.group("r1")
        r1_abs = r1_raw.startswith("$")
        r1 = int(r1_raw.lstrip("$"))
        c2, r2_raw = m.group("c2"), m.group("r2")
        if c2 and r2_raw:
            r2_abs = r2_raw.startswith("$")
            r2 = int(r2_raw.lstrip("$"))
            nr1 = r1 + 1 if r1 >= k else r1
            nr2 = r2 + 1 if r2 >= k else r2
            # Expande intervalos verticais (ex.: SUM(AX4:AX50)) quando nova linha entra logo após o fim
            if k == r2 + 1 and r1 < r2:
                nr2 = r2 + 1
            return (f"{sheet or ''}{c1}{'$' if r1_abs else ''}{nr1}:"
                    f"{c2}{'$' if r2_abs else ''}{nr2}")
        nr1 = r1 + 1 if r1 >= k else r1
        return f"{sheet or ''}{c1}{'$' if r1_abs else ''}{nr1}"

    partes = _STR_SPLIT_RE.split(formula)
    for i in range(0, len(partes), 2):
        partes[i] = _REF_RE.sub(_sub_ref, partes[i])
    return "".join(partes)


def _adaptar_formula_modelo(formula: str, old_row: int, new_row: int) -> str:
    """Adapta referências da própria linha do modelo (old_row) para a nova linha (new_row)."""
    if not formula or old_row == new_row:
        return formula

    def _sub_ref(m):
        sheet = m.group("sheet")
        if sheet is not None and not _sheet_matches(sheet):
            return m.group(0)
        c1, r1_raw = m.group("c1"), m.group("r1")
        r1_abs = r1_raw.startswith("$")
        r1 = int(r1_raw.lstrip("$"))
        c2, r2_raw = m.group("c2"), m.group("r2")
        if c2 and r2_raw:
            r2_abs = r2_raw.startswith("$")
            r2 = int(r2_raw.lstrip("$"))
            nr1 = new_row if (r1 == old_row and not r1_abs) else r1
            nr2 = new_row if (r2 == old_row and not r2_abs) else r2
            return (f"{sheet or ''}{c1}{'$' if r1_abs else ''}{nr1}:"
                    f"{c2}{'$' if r2_abs else ''}{nr2}")
        nr1 = new_row if (r1 == old_row and not r1_abs) else r1
        return f"{sheet or ''}{c1}{'$' if r1_abs else ''}{nr1}"

    partes = _STR_SPLIT_RE.split(formula)
    for i in range(0, len(partes), 2):
        partes[i] = _REF_RE.sub(_sub_ref, partes[i])
    return "".join(partes)


def _deslocar_sqref(sqref: str, k: int) -> str:
    """Atualiza coordenadas em atributos ref/sqref (dimension, mergeCell, autoFilter, etc.)."""
    if not sqref:
        return sqref

    def _sub_token(tok):
        if ":" in tok:
            a, b = tok.split(":", 1)
            ca, ra = _col(a), _row_num(a)
            cb, rb = _col(b), _row_num(b)
            nra = ra + 1 if ra >= k else ra
            nrb = rb + 1 if (rb >= k or (k == rb + 1 and ra < rb)) else rb
            return f"{ca}{nra}:{cb}{nrb}"
        c, r = _col(tok), _row_num(tok)
        return f"{c}{r + 1 if r >= k else r}"

    return " ".join(_sub_token(t) for t in sqref.split())


class Livro:
    def __init__(self, dados: bytes):
        self.original = dados
        z = zipfile.ZipFile(io.BytesIO(dados))
        self.ordem = [i.filename for i in z.infolist()]
        self.arq = {n: z.read(n) for n in self.ordem}
        self.alterado = False

        self.wb = etree.fromstring(self.arq["xl/workbook.xml"])
        aba = next((s for s in self.wb.iter(q("sheet")) if s.get("name") == ABA), None)
        if aba is None:
            raise ValueError(f"Aba “{ABA}” não encontrada na planilha.")
        rid = aba.get(f"{{{RNS}}}id")
        rels = etree.fromstring(self.arq["xl/_rels/workbook.xml.rels"])
        alvo = next(r.get("Target") for r in rels if r.get("Id") == rid).lstrip("/")
        self.caminho = alvo if alvo.startswith("xl/") else "xl/" + alvo

        self.sst = []
        self.sst_idx = {}
        self.sst_raiz = None
        if "xl/sharedStrings.xml" in self.arq:
            self.sst_raiz = etree.fromstring(self.arq["xl/sharedStrings.xml"])
            for idx, si in enumerate(self.sst_raiz.iter(q("si"))):
                txt = "".join(t.text or "" for t in si.iter(q("t")))
                self.sst.append(txt)
                if txt not in self.sst_idx:
                    self.sst_idx[txt] = idx

        self.outras_abas = {}
        for nome_arq in self.ordem:
            if nome_arq.startswith("xl/worksheets/sheet") and nome_arq.endswith(".xml") and nome_arq != self.caminho:
                self.outras_abas[nome_arq] = etree.fromstring(self.arq[nome_arq])

        self.raiz = etree.fromstring(self.arq[self.caminho])
        self._reconstruir_indice()

    def _reconstruir_indice(self):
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

    # ---------- sharedStrings ----------
    def add_sst(self, texto: str) -> int:
        if texto in self.sst_idx:
            return self.sst_idx[texto]
        if self.sst_raiz is None:
            self.sst_raiz = etree.Element(q("sst"), count="0", uniqueCount="0")
            if "xl/sharedStrings.xml" not in self.ordem:
                self.ordem.append("xl/sharedStrings.xml")
            ct = etree.fromstring(self.arq["[Content_Types].xml"])
            if not any(o.get("PartName") == "/xl/sharedStrings.xml" for o in ct):
                etree.SubElement(
                    ct, "Override", PartName="/xl/sharedStrings.xml",
                    ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"
                )
                self.arq["[Content_Types].xml"] = etree.tostring(
                    ct, xml_declaration=True, encoding="UTF-8", standalone=True
                )
            rl = etree.fromstring(self.arq["xl/_rels/workbook.xml.rels"])
            if not any((r.get("Target") or "").endswith("sharedStrings.xml") for r in rl):
                ids_exist = {r.get("Id") for r in rl}
                i = 1
                while f"rId{i}" in ids_exist:
                    i += 1
                etree.SubElement(
                    rl, "Relationship", Id=f"rId{i}",
                    Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings",
                    Target="sharedStrings.xml"
                )
                self.arq["xl/_rels/workbook.xml.rels"] = etree.tostring(
                    rl, xml_declaration=True, encoding="UTF-8", standalone=True
                )
        si = etree.SubElement(self.sst_raiz, q("si"))
        t = etree.SubElement(si, q("t"))
        if texto != texto.strip():
            t.set(f"{{{XML_NS}}}space", "preserve")
        t.text = texto
        idx = len(self.sst)
        self.sst.append(texto)
        self.sst_idx[texto] = idx
        self.sst_raiz.set("uniqueCount", str(len(self.sst)))
        cnt = int(self.sst_raiz.get("count") or idx)
        self.sst_raiz.set("count", str(max(cnt + 1, len(self.sst))))
        return idx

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

    # ---------- inserção de linhas (ordem alfabética + deslocamento de fórmulas) ----------
    def _posicao_insercao(self, un: str, mes: str, ano: int, forn: str, q_fonte: str) -> int:
        """Calcula o índice da linha onde o novo registro deve entrar:
        1) Ordem alfabética rigorosa pela Unidade (coluna C).
        2) Ordem cronológica (Ano, Mês) dentro da mesma unidade.
        3) Par CEMIG antes de Injeção / Mercado Livre no mesmo mês/ano."""
        chave_un = _chave_texto(un)
        alvo_ord = (int(ano), _num_mes(mes), _prioridade_forn(forn, q_fonte))

        linhas_un = [r for r in self.linhas if r["C"] and _chave_texto(r["C"]) == chave_un]
        if linhas_un:
            for r in linhas_un:
                r_ord = (int(r["O"] or 0), _num_mes(r["L"]), _prioridade_forn(r["F"], r["Q"]))
                if alvo_ord < r_ord:
                    return r["n"]
            return linhas_un[-1]["n"] + 1

        ultima_pop = PRIMEIRA_LINHA - 1
        for r in self.linhas:
            if r["C"]:
                ultima_pop = r["n"]
                if _chave_texto(r["C"]) > chave_un:
                    return r["n"]
        return ultima_pop + 1

    def _escolher_modelo(self, un: str, forn: str, q_fonte: str, target_n: int):
        """Seleciona a melhor linha vizinha para reaproveitar estilos e fórmulas."""
        chave_un = _chave_texto(un)
        cands = [
            next((r for r in self.linhas if r["C"] and _chave_texto(r["C"]) == chave_un
                  and r["F"] == forn and r["Q"] == q_fonte), None),
            next((r for r in self.linhas if r["C"] and _chave_texto(r["C"]) == chave_un), None),
            next((r for r in self.linhas if r["C"] and r["F"] == forn and r["Q"] == q_fonte), None),
            next((r for r in reversed(self.linhas) if r["n"] < target_n and r["C"]), None),
            next((r for r in self.linhas if r["C"]), None),
        ]
        return next((c for c in cands if c is not None), None)

    def _deslocar_planilha(self, k: int):
        """Desloca todas as linhas >= k para r + 1 e atualiza fórmulas/referências."""
        sheet_data = self.raiz.find(q("sheetData"))
        for row in sheet_data.iter(q("row")):
            r = int(row.get("r"))
            if r >= k:
                nr = r + 1
                row.set("r", str(nr))
                for c in row:
                    if c.tag == q("c"):
                        c.set("r", f"{_col(c.get('r'))}{nr}")

        # Atualiza fórmulas na aba Controle_Energia
        for f_el in self.raiz.iter(q("f")):
            if f_el.text:
                f_el.text = _deslocar_formula(f_el.text, k, is_target_sheet=True)

        # Atualiza dimension, autoFilter, mergeCells, conditionalFormatting, dataValidations e hyperlinks
        dim = self.raiz.find(q("dimension"))
        if dim is not None and dim.get("ref"):
            dim.set("ref", _deslocar_sqref(dim.get("ref"), k))
        af = self.raiz.find(q("autoFilter"))
        if af is not None and af.get("ref"):
            af.set("ref", _deslocar_sqref(af.get("ref"), k))
        for mc in self.raiz.iter(q("mergeCell")):
            if mc.get("ref"):
                mc.set("ref", _deslocar_sqref(mc.get("ref"), k))
        for cf in self.raiz.iter(q("conditionalFormatting")):
            if cf.get("sqref"):
                cf.set("sqref", _deslocar_sqref(cf.get("sqref"), k))
        for dv in self.raiz.iter(q("dataValidation")):
            if dv.get("sqref"):
                dv.set("sqref", _deslocar_sqref(dv.get("sqref"), k))
            for tag_f in ("formula1", "formula2"):
                fe = dv.find(q(tag_f))
                if fe is not None and fe.text:
                    fe.text = _deslocar_formula(fe.text, k, is_target_sheet=True)
        for hl in self.raiz.iter(q("hyperlink")):
            if hl.get("ref"):
                hl.set("ref", _deslocar_sqref(hl.get("ref"), k))

        # Atualiza referências cruzadas em outras abas e em definedNames do workbook
        for outra_raiz in self.outras_abas.values():
            for f_el in outra_raiz.iter(q("f")):
                if f_el.text:
                    f_el.text = _deslocar_formula(f_el.text, k, is_target_sheet=False)
        for dn in self.wb.iter(q("definedName")):
            if dn.text:
                dn.text = _deslocar_formula(dn.text, k, is_target_sheet=False)

    def inserir_linha(self, un: str, mes: str, ano: int, forn: str, q_fonte: str, ident: str = None):
        """Insere nova linha na posição alfabética correta e preenche metadados base."""
        target_n = self._posicao_insercao(un, mes, ano, forn, q_fonte)
        modelo = self._escolher_modelo(un, forn, q_fonte, target_n)
        modelo_n_orig = modelo["n"] if modelo is not None else None
        mesma_un = bool(modelo and modelo["C"] and _chave_texto(modelo["C"]) == _chave_texto(un))

        self._deslocar_planilha(target_n)

        sheet_data = self.raiz.find(q("sheetData"))
        if modelo is not None:
            modelo_n_atual = modelo_n_orig + 1 if modelo_n_orig >= target_n else modelo_n_orig
            nova_row = deepcopy(modelo["el"])
            nova_row.set("r", str(target_n))
            for c in list(nova_row):
                if c.tag != q("c"):
                    continue
                col = _col(c.get("r"))
                c.set("r", f"{col}{target_n}")
                f_el = c.find(q("f"))
                if f_el is not None:
                    # Preserva fórmulas da linha vizinha adaptadas para target_n e limpa cache <v>
                    if f_el.text:
                        f_el.text = _adaptar_formula_modelo(f_el.text, modelo_n_atual, target_n)
                    for attr in ("t", "ref", "si"):
                        if attr in f_el.attrib:
                            del f_el.attrib[attr]
                    v_el = c.find(q("v"))
                    if v_el is not None:
                        c.remove(v_el)
                    if "t" in c.attrib:
                        del c.attrib["t"]
                else:
                    # Limpa valores literais do modelo (mantém J apenas se for da mesma unidade)
                    if not (mesma_un and col == "J"):
                        if "t" in c.attrib:
                            del c.attrib["t"]
                        for filho in list(c):
                            c.remove(filho)
        else:
            nova_row = etree.Element(q("row"), r=str(target_n))

        # Insere o <row> na posição XML ordenada por número de linha
        depois_row = next((r for r in sheet_data.iter(q("row")) if int(r.get("r")) > target_n), None)
        if depois_row is not None:
            depois_row.addprevious(nova_row)
        else:
            sheet_data.append(nova_row)

        self._reconstruir_indice()
        lin = next(r for r in self.linhas if r["n"] == target_n)

        # Preenche colunas de identificação da nova linha
        self.set_cel(lin, "C", un)
        if ident and norm(ident):
            c_j = self.cel[lin["n"]].get("J")
            if not self.tem_formula(c_j) and not self.val(c_j):
                ident_dig = norm(ident)
                self.set_cel(lin, "J", int(ident_dig) if len(ident_dig) <= 15 else ident_dig)
        self.set_cel(lin, "L", mes)
        self.set_cel(lin, "O", int(ano))
        self.set_cel(lin, "Q", q_fonte)
        self.set_cel(lin, "R", forn)

        self._reconstruir_indice()
        self.alterado = True
        return next(r for r in self.linhas if r["n"] == target_n)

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
        if formula:
            e = etree.SubElement(c, q("f"))
            e.text = formula
        elif isinstance(valor, str):
            c.set("t", "s")
            e = etree.SubElement(c, q("v"))
            e.text = str(self.add_sst(valor))
        else:
            e = etree.SubElement(c, q("v"))
            e.text = _fmt(valor)
        self.alterado = True

    def salvar(self) -> bytes:
        if not self.alterado:
            return self.original
        arq = dict(self.arq)
        arq[self.caminho] = etree.tostring(self.raiz, xml_declaration=True, encoding="UTF-8", standalone=True)
        for nome_aba, raiz_aba in self.outras_abas.items():
            arq[nome_aba] = etree.tostring(raiz_aba, xml_declaration=True, encoding="UTF-8", standalone=True)
        if self.sst_raiz is not None:
            arq["xl/sharedStrings.xml"] = etree.tostring(
                self.sst_raiz, xml_declaration=True, encoding="UTF-8", standalone=True
            )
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
        cp = self.wb.find(q("calcPr"))
        if cp is None:
            ant = [e for t in ("definedNames", "externalReferences", "sheets") for e in self.wb.findall(q(t))]
            cp = etree.Element(q("calcPr"))
            ant[0].addnext(cp) if ant else self.wb.append(cp)
        cp.set("fullCalcOnLoad", "1")
        arq["xl/workbook.xml"] = etree.tostring(self.wb, xml_declaration=True, encoding="UTF-8", standalone=True)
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
            ident = norm(it.get("identificador"))
            un = ids.get(ident)
            if not un:
                add(arq, em, "-", f"{mes}/{ano}", "bloqueada",
                    f"UC não cadastrada: {ident}. Inclua no De-Para e processe de novo.")
                continue
            Q, F, campos = _campos(em, it)
            plano.append({"arq": arq, "em": em, "un": un, "mes": mes, "ano": ano,
                          "Q": Q, "F": F, "campos": campos, "ident": ident})

    # Fase 1: cria linhas faltantes em ordem alfabética (CEMIG antes de Injeção no mesmo mês/ano)
    criadas = set()
    pendentes = sorted(
        plano,
        key=lambda p: (_chave_texto(p["un"]), int(p["ano"]), _num_mes(p["mes"]), _prioridade_forn(p["F"], p["Q"]))
    )
    for p in pendentes:
        chave_lin = (p["un"], p["mes"], p["ano"], p["F"], p["Q"])
        lin = next((r for r in lv.linhas if r["C"] == p["un"] and r["L"] == p["mes"] and r["O"] == p["ano"]
                    and r["F"] == p["F"] and r["Q"] == p["Q"]), None)
        if lin is None:
            lv.inserir_linha(p["un"], p["mes"], p["ano"], p["F"], p["Q"], ident=p["ident"])
            criadas.add(chave_lin)

    # Fase 2: calcula totais de injeção e preenche os valores nas linhas (existentes e recém-criadas)
    inj = {}
    for p in plano:
        if p["Q"] == Q_INJECAO:
            k = (p["un"], p["mes"], p["ano"])
            inj[k] = inj.get(k, 0) + float(p["campos"].get("AE") or 0)

    for p in plano:
        rot = f"{p['mes']}/{p['ano']}"
        chave_lin = (p["un"], p["mes"], p["ano"], p["F"], p["Q"])
        lin = next((r for r in lv.linhas if r["C"] == p["un"] and r["L"] == p["mes"] and r["O"] == p["ano"]
                    and r["F"] == p["F"] and r["Q"] == p["Q"]), None)
        campos = dict(p["campos"])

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
        if chave_lin in criadas:
            add(p["arq"], p["em"], p["un"], rot, "linha criada",
                f"Nova linha {lin['n']} (ordem alfabética): "
                + ", ".join(f"{c}={_fmt(v)}" for c, v in gravar) + extra)
        else:
            add(p["arq"], p["em"], p["un"], rot, "preenchido",
                f"Linha {lin['n']}: " + ", ".join(f"{c}={_fmt(v)}" for c, v in gravar) + extra)
    return log
