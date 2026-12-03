"""Leitor de Faturas — RG Energia (Streamlit).

Fluxo: envia a planilha .xlsx + faturas (PDF/ZIP) -> lê cada fatura -> preenche a aba
Controle_Energia -> baixa a planilha preenchida e o log.
"""
import hmac
import os
import zipfile
from pathlib import Path

import pandas as pd
import streamlit as st

from rg.extract import MODELO_PADRAO, ler_fatura, validar
from rg.planilha import Livro, lancar

st.set_page_config(page_title="Leitor de Faturas — RG Energia", page_icon="⚡", layout="wide")
DEPARA_CSV = Path(__file__).parent / "data" / "depara_extra.csv"


def segredo(nome, padrao=None):
    """Lê de st.secrets (Streamlit Cloud) ou de variável de ambiente (local)."""
    try:
        return st.secrets[nome]
    except Exception:
        return os.environ.get(nome, padrao)


def acesso_liberado() -> bool:
    senha = segredo("APP_PASSWORD")
    if not senha or st.session_state.get("ok"):
        return True
    tentativa = st.text_input("Senha de acesso", type="password")
    if tentativa and hmac.compare_digest(tentativa, str(senha)):
        st.session_state["ok"] = True
        st.rerun()
    elif tentativa:
        st.error("Senha incorreta.")
    return False


def coletar_pdfs(arquivos):
    """Expande ZIPs e devolve [(nome, bytes)]."""
    pdfs = []
    for f in arquivos:
        if f.name.lower().endswith(".zip"):
            with zipfile.ZipFile(f) as z:
                for n in z.namelist():
                    if n.lower().endswith(".pdf") and "__MACOSX" not in n:
                        pdfs.append((os.path.basename(n), z.read(n)))
        else:
            pdfs.append((f.name, f.getvalue()))
    return pdfs


st.title("⚡ Leitor de Faturas — RG Energia")
if not acesso_liberado():
    st.stop()
st.caption("Envie a planilha e as faturas (CEMIG, NETZ, COMERC, ALUPAR). O app preenche a aba "
           "Controle_Energia sem mexer na formatação e devolve o log do que foi gravado.")

api_key = segredo("ANTHROPIC_API_KEY")
modelo = segredo("ANTHROPIC_MODEL", MODELO_PADRAO)
if not api_key:
    st.warning("ANTHROPIC_API_KEY não configurada: só faturas com texto (COMERC e ALUPAR) serão lidas. "
               "CEMIG e NETZ precisam da chave.")

c1, c2 = st.columns(2)
with c1:
    xlsx = st.file_uploader("1. Planilha RG ENERGIA (.xlsx)", type=["xlsx"])
with c2:
    anexos = st.file_uploader("2. Faturas (PDF ou ZIP)", type=["pdf", "zip"], accept_multiple_files=True)

with st.expander("De-Para extra: instalação CEMIG → unidade (CEMIG e NETZ)"):
    st.caption("UCs 30xxxxxxxx (COMERC/ALUPAR) já são lidas da coluna J da planilha. Para CEMIG e NETZ, "
               "informe a instalação (12.xxx.xxx.018-xx). Para guardar de forma permanente, edite "
               "data/depara_extra.csv no GitHub.")
    base = pd.read_csv(DEPARA_CSV, dtype=str).fillna("") if DEPARA_CSV.exists() else pd.DataFrame(
        {"identificador": [], "unidade": []})
    editado = st.data_editor(base, num_rows="dynamic", use_container_width=True)
depara = {r["identificador"]: r["unidade"] for _, r in editado.iterrows() if r["identificador"] and r["unidade"]}

pdfs = coletar_pdfs(anexos) if anexos else []
if anexos:
    st.caption(f"{len(pdfs)} fatura(s) PDF encontrada(s).")

if st.button("Ler faturas e preencher", type="primary", disabled=not (xlsx and pdfs)):
    try:
        livro = Livro(xlsx.getvalue())
    except Exception as e:
        st.error(f"Não foi possível abrir a planilha: {e}")
        st.stop()
    log, resultados = [], []
    barra = st.progress(0.0)
    for i, (nome, dados) in enumerate(pdfs):
        barra.progress(i / len(pdfs), text=f"Lendo {nome} ({i + 1}/{len(pdfs)})…")
        try:
            j, _origem = ler_fatura(dados, api_key, modelo)
            erro = validar(j)
            if erro:
                log.append({"Arquivo": nome, "Fatura": j.get("emissor", "?"), "Unidade": "-", "Mês": "-",
                            "Situação": "bloqueada", "Detalhe": erro})
            else:
                resultados.append((nome, j))
        except Exception as e:
            log.append({"Arquivo": nome, "Fatura": "?", "Unidade": "-", "Mês": "-",
                        "Situação": "bloqueada", "Detalhe": f"Erro de leitura: {e}"})
    barra.progress(1.0, text="Gravando na planilha…")
    log += lancar(livro, resultados, depara)
    st.session_state["res"] = {"xlsx": livro.salvar(), "alterado": livro.alterado,
                               "log": pd.DataFrame(log), "nome": Path(xlsx.name).stem}
    barra.empty()

res = st.session_state.get("res")
if res:
    df = res["log"]
    cont = df["Situação"].value_counts()
    cols = st.columns(5)
    for col, (rot, chave) in zip(cols, [("Preenchidas", "preenchido"), ("Já lançadas", "já lançado"),
                                        ("Divergências", "divergência"), ("Sem linha", "sem linha"),
                                        ("Bloqueadas", "bloqueada")]):
        col.metric(rot, int(cont.get(chave, 0)))
    st.dataframe(df, use_container_width=True, hide_index=True)
    b1, b2 = st.columns(2)
    with b1:
        if res["alterado"]:
            st.download_button("⬇️ Baixar planilha preenchida", res["xlsx"],
                               file_name=f"{res['nome']}_preenchida.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                               type="primary")
        else:
            st.info("Nenhuma célula nova para gravar.")
    with b2:
        st.download_button("⬇️ Baixar log (CSV)", df.to_csv(index=False).encode("utf-8-sig"),
                           file_name=f"{res['nome']}_log.csv", mime="text/csv")
