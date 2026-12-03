# Leitor de Faturas — RG Energia (Streamlit)

Lê faturas **CEMIG, NETZ, COMERC (Sou Vagalume) e ALUPAR** e preenche a aba `Controle_Energia`
da planilha RG ENERGIA, sem alterar formatação, fórmulas ou outras abas.

## Como funciona
| Fatura | Leitura | Grava em |
|---|---|---|
| COMERC / ALUPAR (PDF com texto) | regex local, sem IA | COMERC: `AE` (kWh compensado) + `AX` · ALUPAR (fornecedor `ACE`): só `AX` |
| CEMIG / NETZ (PDF de imagem) | Claude lê o PDF (API Anthropic) | CEMIG B3: `AB`+`AX` · CEMIG A4: `AC`,`AD`,`AX` · NETZ: `AE`+`AX` |

Regras: localiza a linha por unidade + mês + ano + fornecedor + fonte; só preenche células vazias/zeradas;
valor diferente já lançado **não é sobrescrito** (vira "divergência"); linha inexistente vira "sem linha"
(lançar manualmente); COMERC só grava se a soma dos itens bater com o "Valor Total"; UC desconhecida é bloqueada.
CEMIG B3 com injeção grava `AB` como fórmula `=consumo-AE<linha da injeção>`.

## Estrutura
```
app.py              interface Streamlit
rg/config.py        rótulos da planilha (ex.: FORN_ALUPAR = "ACE")
rg/extract.py       leitura das faturas (regex + Claude)
rg/planilha.py      leitura/gravação do .xlsx direto no XML
data/depara_extra.csv   instalação CEMIG -> unidade (CEMIG/NETZ)
tests/smoke_test.py     teste com arquivos reais (não versionados)
```

## Rodar localmente
```bash
python -m venv .venv && source .venv/bin/activate     # Windows: .venv\Scripts\activate
pip install -r requirements.txt
cp .streamlit/secrets.toml.example .streamlit/secrets.toml   # preencha a chave e a senha
streamlit run app.py
```

## Publicar: GitHub + Streamlit Community Cloud
```bash
git init && git add . && git commit -m "Leitor de faturas RG Energia"
git branch -M main
git remote add origin https://github.com/<usuario>/<repo>.git   # crie o repositório como PRIVADO
git push -u origin main
```
1. Em https://share.streamlit.io clique em **New app**, escolha o repositório, branch `main`, arquivo `app.py`.
2. Em **Advanced settings > Secrets**, cole o conteúdo de `secrets.toml.example` com a chave e a senha reais.
3. Deploy. A cada `git push` o app atualiza sozinho.

## Manutenção do De-Para
UCs `30xxxxxxxx` (COMERC/ALUPAR) são lidas da coluna J da planilha. Para CEMIG/NETZ, acrescente uma linha em
`data/depara_extra.csv` (`identificador,unidade`, nome idêntico ao da coluna C) e faça commit.

## Segurança
- Repositório **privado**; `.gitignore` já bloqueia `.xlsx`, `.pdf`, `.zip` e `secrets.toml`.
- Defina `APP_PASSWORD`: sem ela, qualquer pessoa com o link usa o app e consome sua chave da API.
- Os PDFs de CEMIG/NETZ são enviados à API da Anthropic para leitura; COMERC e ALUPAR não saem do servidor do app.

## Limitações conhecidas
- Leitura de CEMIG **B3** não foi validada (ainda sem fatura B3 de exemplo): sai com aviso "conferir consumo".
- Não insere linhas novas na planilha (só preenche as pré-criadas); o log lista o que lançar à mão.
