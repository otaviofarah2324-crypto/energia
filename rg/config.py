"""Constantes do projeto. Para mudar um rótulo da planilha, altere só aqui."""
ABA = "Controle_Energia"
PRIMEIRA_LINHA = 4  # cabeçalho na linha 3; dados a partir da 4

MESES = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho",
         "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"]

# Valores da coluna Q (fonte/mercado)
Q_CATIVO = "Mercado Cativo (GRID)"
Q_LIVRE = "Mercado Livre Incentivado"
Q_INJECAO = "Injeção de energia renovável (compra)"

# Valores da coluna R (fornecedor) como aparecem na planilha
FORN_CEMIG = "CEMIG"
FORN_NETZ = "NETZ"
FORN_COMERC = "COMERC"      # fatura "Sou Vagalume" / Consórcio Comerc Energia MG
FORN_ALUPAR = "ACE"         # Alupar e ACE são o mesmo fornecedor; a planilha usa "ACE"

TOLERANCIA = 0.005          # diferença aceita ao comparar valores
