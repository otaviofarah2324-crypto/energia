"""Teste de fumaça com arquivos reais (não versionados). Uso:
python tests/smoke_test.py planilha.xlsx fatura1.pdf fatura2.pdf ..."""
import csv, os, sys
RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, RAIZ)
from rg.extract import ler_fatura, validar
from rg.planilha import Livro, lancar

xlsx, *pdfs = sys.argv[1:]
depara = {r["identificador"]: r["unidade"] for r in csv.DictReader(open(os.path.join(RAIZ, "data", "depara_extra.csv"), encoding="utf-8"))}
lv, res = Livro(open(xlsx, "rb").read()), []
for p in pdfs:
    try:
        j, origem = ler_fatura(open(p, "rb").read())
        print(os.path.basename(p), "|", origem, j["emissor"], f'{j["mes"]}/{j["ano"]}', len(j["itens"]), "itens | erro:", validar(j))
        res.append((os.path.basename(p), j))
    except Exception as e:
        print(os.path.basename(p), "| ERRO:", e)
for l in lancar(lv, res, depara):
    print(l["Situação"].ljust(12), l["Fatura"].ljust(7), l["Unidade"].ljust(34), l["Mês"], "|", l["Detalhe"][:75])
