import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go
from pathlib import Path
import json

st.set_page_config(page_title="Obra Alto Padrão", layout="wide", initial_sidebar_state="expanded")

st.title("📋 Dashboard - Obra Alto Padrão (Streamlit)")
st.markdown("Versão: Python + Streamlit — leia o README para deploy no Streamlit Cloud. Use a **planilha local** ou **Google Sheets** (service account).")

# --- Sidebar: Data source selection ---
st.sidebar.header("Fonte de dados")
data_source = st.sidebar.selectbox("Escolha a fonte de dados", ["Excel local (recomendado para começar)","Google Sheets (service account)"])

sample_path = Path("obra_template.xlsx")

if data_source == "Excel local (recomendado para começar)":
    uploaded = st.sidebar.file_uploader("Ou faça upload do arquivo Excel (.xlsx). Se nenhum arquivo, será usado o sample.", type=["xlsx","xls"], accept_multiple_files=False)
    if uploaded is not None:
        with st.spinner("Carregando planilha enviada..."):
            xls = pd.ExcelFile(uploaded)
    else:
        if not sample_path.exists():
            st.error("Arquivo sample 'obra_template.xlsx' não encontrado no diretório do app. Faça upload do seu arquivo.")
            st.stop()
        xls = pd.ExcelFile(sample_path)
elif data_source == "Google Sheets (service account)":
    st.sidebar.markdown("Para usar Google Sheets via service account, faça upload do JSON de credenciais e cole o ID da planilha (a parte após `/d/` no URL).")
    sa_file = st.sidebar.file_uploader("Upload do JSON da Service Account", type=["json"])
    sheet_id = st.sidebar.text_input("Google Sheet ID (ex: 1Abc...xyz)", value="")
    if not sa_file or not sheet_id:
        st.warning("Faça upload do JSON e informe o Sheet ID para usar Google Sheets. Ou use o modo Excel local para testar já.")
        st.stop()
    import gspread
    from oauth2client.service_account import ServiceAccountCredentials
    creds = ServiceAccountCredentials.from_json_keyfile_dict(json.load(sa_file), scopes=["https://spreadsheets.google.com/feeds","https://www.googleapis.com/auth/drive"])
    client = gspread.authorize(creds)
    ss = client.open_by_key(sheet_id)
    sheets = {ws.title: pd.DataFrame(ws.get_all_records()) for ws in ss.worksheets()}
    class DummyExcel:
        def __init__(self,d): self.sheets=d
        def sheet_names(self): return list(self.sheets.keys())
        def parse(self,name): return self.sheets[name]
    xls = DummyExcel(sheets)

# Helper to load sheets safely
def try_load(xls_obj, sheet_name):
    try:
        if hasattr(xls_obj, 'parse'):
            return xls_obj.parse(sheet_name)
        else:
            return pd.read_excel(xls_obj, sheet_name=sheet_name)
    except Exception:
        try:
            # fallback: case-insensitive match
            names = xls_obj.sheet_names if hasattr(xls_obj,'sheet_names') else pd.ExcelFile(xls_obj).sheet_names
            for n in names:
                if n.strip().lower() == sheet_name.strip().lower():
                    return pd.read_excel(xls_obj, sheet_name=n)
        except Exception:
            return pd.DataFrame()
    return pd.DataFrame()

# Load expected sheets
cronograma = try_load(xls, "Cronograma")
financeiro = try_load(xls, "Controle Financeiro")
pendencias = try_load(xls, "Pendências Diárias")
estoque = try_load(xls, "Estoque Acabamentos")
checklist = try_load(xls, "Checklist Entrega")

# Basic cleaning and coercion
def coerce_date(df, col):
    if col in df.columns:
        df[col] = pd.to_datetime(df[col], errors='coerce')
    return df

cronograma = coerce_date(cronograma, "Início Previsto")
cronograma = coerce_date(cronograma, "Fim Previsto")
if "% Executado" in cronograma.columns:
    cronograma["% Executado"] = pd.to_numeric(cronograma["% Executado"], errors='coerce')/ (100 if cronograma["% Executado"].max() > 1 else 1)
if "Peso %" in cronograma.columns:
    cronograma["Peso %"] = pd.to_numeric(cronograma["Peso %"], errors='coerce')

financeiro = coerce_date(financeiro, "Data")
financeiro["Valor"] = pd.to_numeric(financeiro.get("Valor", pd.Series()), errors='coerce').fillna(0)

pendencias = coerce_date(pendencias, "Data")

estoque["Quantidade comprada"] = pd.to_numeric(estoque.get("Quantidade comprada", pd.Series()), errors='coerce').fillna(0)
estoque["Quantidade instalada"] = pd.to_numeric(estoque.get("Quantidade instalada", pd.Series()), errors='coerce').fillna(0)
if "Saldo" not in estoque.columns:
    estoque["Saldo"] = estoque["Quantidade comprada"] - estoque["Quantidade instalada"]
else:
    estoque["Saldo"] = pd.to_numeric(estoque.get("Saldo", estoque["Quantidade comprada"] - estoque["Quantidade instalada"]), errors='coerce').fillna(0)

# --- Calculations ---
st.sidebar.header("Parâmetros de cálculo")
meta_total = st.sidebar.number_input("Meta total (Peso % somado esperado)", value=100.0, step=1.0)
meta_total = meta_total / 100.0

# Percentual físico ponderado
def percentual_fisico(df):
    if df.empty or "Peso %" not in df.columns or "% Executado" not in df.columns:
        return np.nan
    df_clean = df.copy()
    df_clean["Peso %"] = pd.to_numeric(df_clean["Peso %"], errors='coerce').fillna(0)
    df_clean["% Executado"] = pd.to_numeric(df_clean["% Executado"], errors='coerce').fillna(0)
    denom = df_clean["Peso %"].sum()
    if denom == 0:
        return np.nan
    return (df_clean["% Executado"] * df_clean["Peso %"]).sum() / denom

perc_fisico = percentual_fisico(cronograma)
st.metric("Percentual físico ponderado", f"{(perc_fisico*100):.1f}%" if not np.isnan(perc_fisico) else "N/A")

# Percentual financeiro (Pago / Total)
paid_mask = (financeiro.get("Status no UAU", financeiro.get("Status", "") ) == "Pago") if not financeiro.empty else False
if isinstance(paid_mask, (pd.Series, np.ndarray)):
    paid_total = financeiro.loc[paid_mask, "Valor"].sum()
else:
    paid_total = financeiro["Valor"].sum() if not financeiro.empty else 0
total_val = financeiro["Valor"].sum() if not financeiro.empty else 0
perc_fin = (paid_total/total_val) if total_val>0 else np.nan
st.metric("Percentual financeiro (Pago / Total)", f"{(perc_fin*100):.1f}%" if not np.isnan(perc_fin) else "N/A")

# Pendências abertas
if not pendencias.empty:
    abertas = pendencias[~pendencias.get("Status","").str.lower().eq("resolvida")]
    num_abertas = len(abertas)
    num_crit = len(pendencias[pendencias.get("Prioridade","").str.lower()=="alta"])
else:
    num_abertas = 0
    num_crit = 0
st.metric("Pendências abertas", int(num_abertas))
st.metric("Pendências prioridade ALTA", int(num_crit))

# Estoque crítico (<10%)
if not estoque.empty and "Quantidade comprada" in estoque.columns:
    estoque["PctSaldo"] = estoque["Saldo"] / estoque["Quantidade comprada"].replace({0:np.nan})
    low_stock = estoque[estoque["PctSaldo"] <= 0.1]
    st.metric("Itens com estoque crítico (<10%)", len(low_stock))
else:
    st.metric("Itens com estoque crítico (<10%)", "N/A")

# --- Layout: KPIs top row ---
st.markdown("---")
k1, k2, k3, k4 = st.columns(4)
k1.metric("Físico", f"{(perc_fisico*100):.1f}%" if not np.isnan(perc_fisico) else 'N/A')
k2.metric("Financeiro", f"{(perc_fin*100):.1f}%" if not np.isnan(perc_fin) else 'N/A')
k3.metric("Pendências abertas", int(num_abertas))
k4.metric("Estoque crítico", len(low_stock) if not estoque.empty else "N/A")

# --- Curva S Física ---
st.header("📈 Curva S - Física (Planejado x Executado)")
# Prepare cumulative planned based on Fim Previsto and Peso %
if not cronograma.empty and "Fim Previsto" in cronograma.columns and "Peso %" in cronograma.columns:
    df = cronograma.dropna(subset=["Fim Previsto"])
    df = df.sort_values("Fim Previsto")
    df["Peso %"] = pd.to_numeric(df["Peso %"], errors='coerce').fillna(0)
    df["% Executado"] = pd.to_numeric(df.get("% Executado",0), errors='coerce').fillna(0)
    df["PlanejadoAcum"] = df["Peso %"].cumsum()
    df["ExecutadoPeso"] = df["Peso %"] * df["% Executado"]
    df["ExecutadoAcum"] = df["ExecutadoPeso"].cumsum()
    total_peso = df["Peso %"].sum() if df["Peso %"].sum()>0 else 1
    df["PlanejadoAcumPct"] = df["PlanejadoAcum"] / total_peso * 100
    df["ExecutadoAcumPct"] = df["ExecutadoAcum"] / total_peso * 100
    fig = go.Figure()
    fig.add_trace(go.Scatter(x=df["Fim Previsto"], y=df["PlanejadoAcumPct"], mode="lines+markers", name="Planejado (%)"))
    fig.add_trace(go.Scatter(x=df["Fim Previsto"], y=df["ExecutadoAcumPct"], mode="lines+markers", name="Executado (%)"))
    fig.update_layout(yaxis_title="Percentual acumulado (%)", xaxis_title="Data (Fim Previsto)", height=450)
    st.plotly_chart(fig, use_container_width=True)
else:
    st.info("Dados insuficientes para Curva S (verifique colunas 'Fim Previsto' e 'Peso %').")

# --- Curva S Financeira ---
st.header("💰 Curva S - Financeira (Pago x Total acumulado)")
if not financeiro.empty and "Data" in financeiro.columns and "Valor" in financeiro.columns:
    df_fin = financeiro.copy().sort_values("Data")
    df_fin["Valor"] = pd.to_numeric(df_fin["Valor"], errors='coerce').fillna(0)
    df_fin["AcumTotal"] = df_fin["Valor"].cumsum()
    df_fin["Pago"] = df_fin.get("Status no UAU", df_fin.get("Status", "") ).apply(lambda s: 1 if str(s).strip().lower()=="pago" else 0)
    df_fin["AcumPago"] = (df_fin["Valor"] * df_fin["Pago"]).cumsum()
    figf = go.Figure()
    figf.add_trace(go.Scatter(x=df_fin["Data"], y=df_fin["AcumTotal"], mode="lines+markers", name="Total acumulado (R$)"))
    figf.add_trace(go.Scatter(x=df_fin["Data"], y=df_fin["AcumPago"], mode="lines+markers", name="Pago acumulado (R$)"))
    figf.update_layout(yaxis_title="R$ acumulado", xaxis_title="Data", height=450)
    st.plotly_chart(figf, use_container_width=True)
else:
    st.info("Dados insuficientes para Curva S Financeira (verifique colunas 'Data' e 'Valor').")

# --- Pendências ---
st.header("🧾 Pendências (Lista e gráficos)")
if not pendencias.empty:
    prio = pendencias.get("Prioridade", pendencias.get("prioridade", pd.Series()))
    prio = prio.fillna("Sem prioridade")
    figp = px.pie(names=prio, title="Pendências por Prioridade")
    st.plotly_chart(figp, use_container_width=True)
    st.subheader("Pendências abertas - detalhes")
    open_mask = ~pendencias.get("Status","").str.lower().eq("resolvida")
    st.dataframe(pendencias.loc[open_mask, :].reset_index(drop=True), height=300)
else:
    st.info("Nenhuma pendência encontrada.")

# --- Estoque ---
st.header("📦 Estoque de Acabamentos")
if not estoque.empty:
    st.dataframe(estoque.sort_values("PctSaldo").reset_index(drop=True), height=300)
    if not low_stock.empty:
        st.subheader("Itens em alerta (<=10%)")
        st.table(low_stock[["Item","Quantidade comprada","Quantidade instalada","Saldo","PctSaldo"]].reset_index(drop=True))
else:
    st.info("Nenhum dado de estoque.")

# --- Checklist ---
st.header("✅ Checklist de Entrega")
if not checklist.empty:
    st.dataframe(checklist, height=300)
else:
    st.info("Nenhum dado de checklist.")

st.markdown("---")
st.caption("Dica: para publicar no Streamlit Cloud, coloque o arquivo 'obra_template.xlsx' na raiz do repositório ou utilize Google Sheets com service account.")
