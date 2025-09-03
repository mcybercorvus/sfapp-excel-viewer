import io
import os
import streamlit as st
import pandas as pd

st.set_page_config(page_title="Visualizzatore Excel", layout="wide")
st.title("📄 Visualizza il tuo Excel")

# --------- Funzioni utility ---------
def load_excel(from_path: str | None, uploaded_file):
    """
    Ritorna (excel_file, filename_visualizzato).
    - Se from_path è valido, legge quel percorso.
    - Altrimenti usa uploaded_file (uploader Streamlit).
    """
    if from_path and os.path.isfile(from_path):
        try:
            xls = pd.ExcelFile(from_path, engine="openpyxl")
            return xls, os.path.basename(from_path)
        except Exception as e:
            st.error(f"Errore nel leggere il file da percorso:\n{e}")
            st.stop()
    if uploaded_file is not None:
        try:
            xls = pd.ExcelFile(uploaded_file, engine="openpyxl")
            return xls, uploaded_file.name
        except Exception as e:
            st.error(f"Errore nel leggere il file caricato:\n{e}")
            st.stop()

    # Fallback: prova dati.xlsx nella cartella
    default_path = "dati.xlsx"
    if os.path.isfile(default_path):
        try:
            xls = pd.ExcelFile(default_path, engine="openpyxl")
            return xls, default_path
        except Exception as e:
            st.error(f"Errore nel leggere 'dati.xlsx':\n{e}")
            st.stop()

    st.warning("Non ho trovato un file Excel. Caricane uno oppure indica un percorso.")
    st.stop()

def df_to_xlsx_bytes(df: pd.DataFrame) -> bytes:
    bio = io.BytesIO()
    with pd.ExcelWriter(bio, engine="openpyxl") as writer:
        df.to_excel(writer, index=False)
    bio.seek(0)
    return bio.read()

# --------- Sidebar: sorgente file ---------
st.sidebar.header("Sorgente file")
excel_path = st.sidebar.text_input(
    "Percorso locale (opzionale) es. C:\\Users\\tuo_utente\\Desktop\\dati.xlsx",
    value="dati.xlsx" if os.path.isfile("dati.xlsx") else ""
)
uploaded = st.sidebar.file_uploader("Oppure carica un file .xlsx", type=["xlsx"])

# Carica Excel (precedenza al percorso se esiste)
xls, filename = load_excel(excel_path if excel_path else None, uploaded)
st.success(f"✅ File caricato: **{filename}**")
st.caption("Suggerimento: metti il file nella stessa cartella di app.py e chiamalo `dati.xlsx` per caricarlo automaticamente.")

# --------- Elenco fogli ---------
sheets = xls.sheet_names
st.subheader("📑 Fogli trovati")
st.write(", ".join(sheets))

# Tabs: un tab per foglio
tabs = st.tabs([f"📄 {s}" for s in sheets])

for i, sheet in enumerate(sheets):
    with tabs[i]:
        st.markdown(f"### Foglio: **{sheet}**")
        # Leggi senza alterare tipi/ordini (openpyxl mantiene le intestazioni come sono)
        df = pd.read_excel(xls, sheet_name=sheet, engine="openpyxl")

        # Anteprima dimensioni e info
        c1, c2, c3 = st.columns(3)
        with c1: st.metric("Righe", len(df))
        with c2: st.metric("Colonne", len(df.columns))
        with c3: st.metric("Celle non vuote", int(df.count().sum()))

        # Mostra dataframe "as-is"
        st.dataframe(df, use_container_width=True)

        # Download opzioni
        st.markdown("#### Download di questo foglio")
        csv_bytes = df.to_csv(index=False).encode("utf-8")
        st.download_button(
            "⬇️ Scarica CSV",
            data=csv_bytes,
            file_name=f"{os.path.splitext(os.path.basename(filename))[0]}_{sheet}.csv",
            mime="text/csv",
            key=f"csv_{i}"
        )

        xlsx_bytes = df_to_xlsx_bytes(df)
        st.download_button(
            "⬇️ Scarica XLSX (solo questo foglio)",
            data=xlsx_bytes,
            file_name=f"{os.path.splitext(os.path.basename(filename))[0]}_{sheet}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key=f"xlsx_{i}"
        )

# Download del file originale (se presente come file locale)
if os.path.isfile(filename):
    with open(filename, "rb") as f:
        st.download_button(
            "⬇️ Scarica file originale",
            data=f,
            file_name=os.path.basename(filename),
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="orig_dl"
        )
