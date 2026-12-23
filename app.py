import io
import re
import pandas as pd
import pdfplumber
import streamlit as st

st.set_page_config(page_title="Auditoría Excel vs PDF", layout="wide")

st.title("Auditoría de Documentos: Excel vs PDF")
st.write("Sube tu archivo Excel y el PDF a contrastar para identificar qué líneas no aparecen en el documento.")

def normalizar_texto(texto: str, quitar_simbolos: bool = True) -> str:
    if texto is None or pd.isna(texto):
        return ""
    s = str(texto).strip().lower()
    # Si un número entero viene como float desde Excel (ej: 12345.0 -> 12345)
    if re.fullmatch(r"\d+\.0+", s):
        s = s.split(".")[0]
    if quitar_simbolos:
        # Elimina espacios, puntos, comas, guiones y signos monetarios para evitar falsos negativos
        s = re.sub(r"[\s\.,\-\$€]+", "", s)
    else:
        s = re.sub(r"\s+", " ", s)
    return s

def extraer_texto_pdf(archivo_pdf) -> tuple[str, list[str]]:
    paginas = []
    with pdfplumber.open(archivo_pdf) as pdf:
        for pagina in pdf.pages:
            texto = pagina.extract_text() or ""
            paginas.append(texto)
    texto_completo = "\n".join(paginas)
    return texto_completo, paginas

# 1. Carga de archivos
col1, col2 = st.columns(2)
with col1:
    archivo_excel = st.file_uploader("1. Sube el archivo Excel o CSV", type=["xlsx", "xls", "csv"])
with col2:
    archivo_pdf = st.file_uploader("2. Sube el archivo PDF", type=["pdf"])

if archivo_excel and archivo_pdf:
    # Leer Excel o CSV
    try:
        if archivo_excel.name.endswith(".csv"):
            df = pd.read_csv(archivo_excel)
        else:
            xls = pd.ExcelFile(archivo_excel)
            hoja = st.selectbox("Selecciona la hoja del Excel:", xls.sheet_names)
            df = pd.read_excel(xls, sheet_name=hoja)
    except Exception as e:
        st.error(f"Error al leer el archivo Excel: {e}")
        st.stop()

    st.subheader("Configuración de la auditoría")
    col_cfg1, col_cfg2 = st.columns([2, 1])

    with col_cfg1:
        columnas_clave = st.multiselect(
            "Selecciona la(s) columna(s) del Excel que deben existir en el PDF:",
            options=df.columns.tolist(),
            help="Ejemplo: Número de documento, Folio, RUT o Monto. Si eliges varias, todas deben aparecer en la misma página del PDF."
        )
    with col_cfg2:
        quitar_simbolos
