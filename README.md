# Leitor de Faturas — RG Energia (Streamlit)

Lê faturas **CEMIG, NETZ, COMERC (Sou Vagalume) e ALUPAR** e preenche a aba `Controle_Energia`
da planilha RG ENERGIA, sem alterar formatação, fórmulas ou outras abas.
**Leitura 100% local: não usa API nem envia nenhum PDF para fora do servidor do app.**

## Como funciona
| Fatura | Leitura | Grava em |
|---|---|---|
| COMERC / ALUPAR (PDF com texto) | regex sobre o texto | COMERC: `AE` (kWh compensado) + `AX` · ALUPAR (fornecedor `ACE`): só `AX` |
| CEMIG / NETZ (PDF de imagem) | OCR (Tesseract) + regex, com conferência cruzada | CEMIG B3: `AB`+`AX` · CEMIG A4: `AC`,`AD`,`AX` · NETZ: `AE`+`AX` |

**Conferência do OCR (2 camadas):** (1) valor a pagar e mês só são aceitos se aparecerem em 2+ lugares da
fatura, e o HP/HFP da CEMIG A4 precisa bater com o Histórico de Consumo; (2) a fatura é lida por **duas
leituras independentes** (pré-processamentos diferentes) e só é aceita se UC, mês, valor e consumos forem
idênticos nas duas. A camada 2 existe porque uma UC com 1 dígito errado poderia cair em *outra unidade
válida* (há UCs que diferem em um único dígito). Se divergir, a fatura é **bloqueada** com o motivo.
Custo: cerca de 10–20 s por fatura de imagem.

**Regras de lançamento:** localiza a linha por unidade + mês + ano + fornecedor + fonte; só preenche células
vazias/zeradas; valor diferente já lançado **não é sobrescrito** (vira "divergência"); quando a linha ainda não
existe, **insere automaticamente uma nova linha em ordem alfabética pela Unidade (coluna C)**, mantendo o par
CEMIG + Injeção, reaproveitando estilos e fórmulas da linha vizinha e reescrevendo todas as referências/fórmulas
deslocadas na planilha; COMERC só grava se a soma dos itens bater com o "Valor Total"; UC desconhecida é
bloqueada. CEMIG B3 com injeção grava `AB` como fórmula `=consumo-AE<linha da injeção>`.

## Estrutura
```
app.py                  interface Streamlit
packages.txt            pacotes do sistema (Tesseract) — usado pelo Streamlit Cloud
requirements.txt        dependências Python
rg/config.py            rótulos da planilha (ex.: FORN_ALUPAR = "ACE")
rg/extract.py           leitura das faturas (texto, OCR, regex, conferência)
rg/planilha.py          leitura/gravação do .xlsx direto no XML
data/depara_extra.csv   instalação CEMIG -> unidade (CEMIG/NETZ)
tests/smoke_test.py     teste com arquivos reais (não versionados)
```

## Rodar localmente
1. Instale o **Tesseract OCR** com o idioma português:
   - Windows: instalador em https://github.com/UB-Mannheim/tesseract/wiki (marque "Portuguese") e
     adicione a pasta do Tesseract ao PATH.
   - macOS: `brew install tesseract tesseract-lang`
   - Linux: `sudo apt install tesseract-ocr tesseract-ocr-por`
2. ```bash
   python -m venv .venv && source .venv/bin/activate     # Windows: .venv\Scripts\activate
   pip install -r requirements.txt
   streamlit run app.py
   ```
   (Opcional: copie `.streamlit/secrets.toml.example` para `.streamlit/secrets.toml` e defina `APP_PASSWORD`.)

## Publicar: GitHub + Streamlit Community Cloud
```bash
git init && git add . && git commit -m "Leitor de faturas RG Energia"
git branch -M main
git remote add origin https://github.com/<usuario>/<repo>.git   # crie o repositório como PRIVADO
git push -u origin main
```
1. Em https://share.streamlit.io clique em **New app**, escolha o repositório, branch `main`, arquivo `app.py`.
2. Em **Advanced settings > Secrets**, cole `APP_PASSWORD = "sua-senha"`.
3. Deploy. O `packages.txt` instala o Tesseract automaticamente. A cada `git push` o app atualiza.

## Manutenção do De-Para
UCs `30xxxxxxxx` (COMERC/ALUPAR) são lidas da coluna J da planilha. Para CEMIG/NETZ, acrescente uma linha em
`data/depara_extra.csv` (`identificador,unidade`, nome idêntico ao da coluna C) e faça commit. As UCs são lidas e guardadas **só com dígitos** (`12.199.068.018-75` → `1219906801875`); pontos e traço digitados são ignorados.

## Segurança
- Repositório **privado**; o `.gitignore` bloqueia `.xlsx`, `.pdf`, `.zip` e `secrets.toml`.
- Defina `APP_PASSWORD`: sem ela, qualquer pessoa com o link usa o app.

## O que foi validado
- COMERC (11 UCs, soma conferida), ALUPAR, CEMIG A4 Verde e NETZ: reproduzem exatamente a planilha.
- OCR com versões degradadas das faturas reais (300/150 dpi, JPEG q25, ruído, rotação ±2–4°, baixo contraste):
  0 leituras erradas; os casos ilegíveis (≤100 dpi, scan muito ruim) são bloqueados, não gravados.
- `app.py` executado com Streamlit simulado: ZIP, senha, preenchimento, log/CSV, download e ausência de Tesseract.

## Limitações conhecidas
- **CEMIG B3** e **A4 Azul**: a lógica foi testada só com textos simulados (layout suposto). Sem fatura real,
  ficam não validadas: saem com aviso "conferir consumo" ou são bloqueadas. Envie uma de cada para validar.
- Faturas de imagem com resolução muito baixa (≤100 dpi) ou muito ruins são bloqueadas; lance manualmente.
- O OCR lê só a 1ª página da fatura CEMIG/NETZ.
- Não foi possível executar o Streamlit real nem o deploy no Cloud neste ambiente (sem rede).
