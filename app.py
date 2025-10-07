
import streamlit as st
import pandas as pd
from io import BytesIO
from datetime import datetime, date
from pathlib import Path

# File path to store the spreadsheet on the server
DATA_PATH = Path("/mnt/data/controle_paricao_app.xlsx")

DEFAULT_COLUMNS = [
    "Data de Parição/Nascimento",
    "Identificação da Vaca",
    "Pelagem da Vaca",
    "Identificação do Bezerro",
    "Sexo do Bezerro",
    "Pelagem do Bezerro",
    "Peso (kg)",
    "Observação"
]

st.set_page_config(page_title="Controle de Parição", layout="wide")

st.title("📋 Controle de Parição — App (Python / Streamlit)")
st.markdown(
    "App simples para cadastrar nascimentos, filtrar por período, contar machos/fêmeas/óbitos e exportar a planilha."
)

# -------------------------------------------------------------------
# Helper functions
# -------------------------------------------------------------------
def load_data(path: Path) -> pd.DataFrame:
    if path.exists():
        try:
            df = pd.read_excel(path, engine="openpyxl", dtype=str)
            for c in DEFAULT_COLUMNS:
                if c not in df.columns:
                    df[c] = ""
            df["Data de Parição/Nascimento"] = pd.to_datetime(df["Data de Parição/Nascimento"], dayfirst=True, errors="coerce")
            df["Sexo do Bezerro"] = df["Sexo do Bezerro"].astype(str).str.strip()
            return df[DEFAULT_COLUMNS]
        except Exception as e:
            st.error(f"Erro ao ler o arquivo existente: {e}")
            return pd.DataFrame(columns=DEFAULT_COLUMNS)
    else:
        return pd.DataFrame(columns=DEFAULT_COLUMNS)

def save_data(df: pd.DataFrame, path: Path):
    df_to_save = df.copy()
    if pd.api.types.is_datetime64_any_dtype(df_to_save["Data de Parição/Nascimento"]):
        df_to_save["Data de Parição/Nascimento"] = df_to_save["Data de Parição/Nascimento"].dt.strftime("%d/%m/%Y")
    df_to_save.to_excel(path, index=False, engine="openpyxl")

def to_excel_bytes(df: pd.DataFrame) -> bytes:
    buffer = BytesIO()
    tmp = df.copy()
    if pd.api.types.is_datetime64_any_dtype(tmp["Data de Parição/Nascimento"]):
        tmp["Data de Parição/Nascimento"] = tmp["Data de Parição/Nascimento"].dt.strftime("%d/%m/%Y")
    tmp.to_excel(buffer, index=False, engine="openpyxl")
    buffer.seek(0)
    return buffer.read()

# -------------------------------------------------------------------
# Load or upload initial data
# -------------------------------------------------------------------
st.sidebar.header("Base de Dados")
uploaded_file = st.sidebar.file_uploader("Envie uma planilha (.xlsx) para carregar", type=["xlsx"])

if uploaded_file is not None:
    with open(DATA_PATH, "wb") as f:
        f.write(uploaded_file.getbuffer())
    st.sidebar.success("Arquivo carregado e salvo no servidor.")
elif not DATA_PATH.exists():
    blank_df = pd.DataFrame(columns=DEFAULT_COLUMNS)
    save_data(blank_df, DATA_PATH)
    st.sidebar.info("Criado novo arquivo em branco no servidor.")
else:
    st.sidebar.info(f"Arquivo salvo: {DATA_PATH}")

df = load_data(DATA_PATH)

# -------------------------------------------------------------------
# Left column: form to add a new record
# -------------------------------------------------------------------
st.subheader("📥 Registrar nova parição")
with st.form("registro_form", clear_on_submit=True):
    col1, col2, col3 = st.columns([2,2,1])
    with col1:
        data = st.date_input("Data de Parição/Nascimento", value=date.today())
        id_vaca = st.text_input("Identificação da Vaca")
        pelagem_vaca = st.text_input("Pelagem da Vaca")
    with col2:
        id_bezerro = st.text_input("Identificação do Bezerro")
        sexo = st.selectbox("Sexo do Bezerro", options=["Macho", "Fêmea"])
        pelagem_bezerro = st.text_input("Pelagem do Bezerro")
    with col3:
        peso = st.number_input("Peso (kg)", min_value=0.0, step=0.1, format="%.1f")
        observacao = st.text_input("Observação (ex: Óbito)")
        st.write("")  # spacing
    submitted = st.form_submit_button("Salvar registro")
    if submitted:
        new_row = {
            "Data de Parição/Nascimento": pd.to_datetime(data),
            "Identificação da Vaca": id_vaca.strip(),
            "Pelagem da Vaca": pelagem_vaca.strip(),
            "Identificação do Bezerro": id_bezerro.strip(),
            "Sexo do Bezerro": sexo,
            "Pelagem do Bezerro": pelagem_bezerro.strip(),
            "Peso (kg)": peso if peso != 0 else "",
            "Observação": observacao.strip()
        }
        df = pd.concat([pd.DataFrame([new_row], columns=DEFAULT_COLUMNS), df], ignore_index=True)
        save_data(df, DATA_PATH)
        st.success("Registro salvo com sucesso e planilha atualizada.")

# -------------------------------------------------------------------
# Right column: filters, summary and table
# -------------------------------------------------------------------
st.subheader("🔎 Filtros e Resumo")
colA, colB = st.columns([3,2])
with colA:
    min_date = st.date_input("Data Inicial (filtro)", value=df["Data de Parição/Nascimento"].min().date() if not df.empty and pd.notna(df["Data de Parição/Nascimento"].min()) else date(2023,1,1))
    max_date = st.date_input("Data Final (filtro)", value=df["Data de Parição/Nascimento"].max().date() if not df.empty and pd.notna(df["Data de Parição/Nascimento"].max()) else date.today())
    if min_date > max_date:
        st.warning("Data inicial maior que a final — ajustando automaticamente.")
        min_date, max_date = max_date, min_date

    mask = pd.Series([True] * len(df))
    if not df.empty:
        df["Data de Parição/Nascimento"] = pd.to_datetime(df["Data de Parição/Nascimento"], dayfirst=True, errors="coerce")
        mask = df["Data de Parição/Nascimento"].between(pd.to_datetime(min_date), pd.to_datetime(max_date))
    filtered = df[mask].copy()

    st.markdown(f"Registros no período: **{len(filtered)}**")

    male_count = filtered["Sexo do Bezerro"].astype(str).str.strip().str.lower().eq("macho").sum()
    female_count = filtered["Sexo do Bezerro"].astype(str).str.strip().str.lower().eq("fêmea").sum() + filtered["Sexo do Bezerro"].astype(str).str.strip().str.lower().eq("femea").sum()
    obito_mask = filtered["Observação"].astype(str).str.lower().str.contains("óbito") | filtered["Observação"].astype(str).str.lower().str.contains("obito")
    obito_count = obito_mask.sum()

    st.metric("Machos", int(male_count))
    st.metric("Fêmeas", int(female_count))
    st.metric("Óbitos", int(obito_count))

    st.bar_chart(pd.DataFrame({
        "Quantidade": [int(male_count), int(female_count), int(obito_count)]
    }, index=["Machos","Fêmeas","Óbitos"]))

with colB:
    st.markdown("🔽 Opções")
    tosend = to_excel_bytes(df)
    st.download_button("Baixar planilha atual (.xlsx)", data=tosend, file_name="Controle_de_Paricao_Export.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    st.write("---")
    st.write("Você também pode:")
    st.write("- Enviar uma planilha .xlsx para inicializar a base (barra lateral).")
    st.write("- Preencher manualmente registros pelo formulário.")

# -------------------------------------------------------------------
# Data table
# -------------------------------------------------------------------
st.subheader("📋 Registros")
st.dataframe(filtered.reset_index(drop=True), use_container_width=True)

st.markdown("---")
st.info(f"Arquivo salvo no servidor em: `{DATA_PATH}`. Faça download regularmente para backup.")

st.markdown("### Instruções de execução")
st.code(
    """# Instale dependências (recomendado em um virtualenv)
pip install streamlit pandas openpyxl

# Rode o app
streamlit run /mnt/data/app.py

# Observações:
# - O app salva a planilha em /mnt/data/controle_paricao_app.xlsx
# - Você pode subir uma planilha .xlsx válida pela barra lateral para iniciar com dados existentes.""",
    language="bash"
)
