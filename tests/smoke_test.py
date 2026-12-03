"""Teste de fumaça com arquivos reais (não versionados). Uso:
python tests/smoke_test.py caminho/planilha.xlsx caminho/Vagalume.pdf caminho/Alupar.pdf"""
import sys, os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from rg.extract import ler_fatura, validar
from rg.planilha import Livro, lancar

xlsx, *pdfs = sys.argv[1:]
lv = Livro(open(xlsx, "rb").read())
res = []
for p in pdfs:
    j, origem = ler_fatura(open(p, "rb").read())
    print(os.path.basename(p), origem, j["emissor"], j["mes"], j["ano"], len(j["itens"]), "itens | erro:", validar(j))
    res.append((os.path.basename(p), j))
for l in lancar(lv, res):
    print(l["Situação"].ljust(12), l["Fatura"].ljust(7), l["Unidade"].ljust(34), l["Mês"], "|", l["Detalhe"][:70])
