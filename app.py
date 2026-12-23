import io
import re
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Auditoría Excel vs Excel", layout="wide")

st.title("Auditoría de Documentos: Excel vs Excel")
st.write("Sube las dos planillas para identificar qué líneas del Archivo 1 no se encuentran en el Archivo 2.")

def normalizar_valor(valor, quitar_simbolos: bool = True, quitar_ceros_izq: bool = True) -> str:
    if valor is None or pd.isna(valor):
        return ""
    s = str(valor).strip().lower()
    # Si Excel leyó un número entero como decimal (ej: 12345.0 -> 12345)
    if re.fullmatch(r"\d+\.0+", s):
        s = s.split(".")[0]
    if quitar_simbolos:
        s = re.sub(r"[\s\.,\-\$€]+", "", s)
    else:
        s = re.sub(r"\s+", " ", s)
    if quitar_ceros_izq and s.isdigit():
        s = s.lstrip("0") or "0"
    return s

def cargar_planilla(archivo, prefijo: str):
    if archivo.name.lower().endswith(".csv"):
        fila_encabezado = st.number_input(
            f"Fila de encabezados ({prefijo}):",
            min_value=1,
            value=1,
            key=f"hdr_{prefijo}",
            help="Si el archivo tiene títulos o logos arriba de la tabla, indica en qué fila comienzan los nombres de columna."
        )
        df = pd.read_csv(archivo, header=fila_encabezado - 1)
    else:
        xls = pd.ExcelFile(archivo)
        col_a, col_b = st.columns([2, 1])
        with col_a:
            hoja = st.selectbox(f"Hoja ({prefijo}):", xls.sheet_names, key=f"sheet_{prefijo}")
        with col_b:
            fila_encabezado = st.number_input(
                f"Fila de encabezados:",
                min_value=1,
                value=1,
                key=f"hdr_{prefijo}",
                help="Si hay filas de título arriba de la tabla, indica en qué fila están los encabezados."
            )
        df = pd.read_excel(xls, sheet_name=hoja, header=fila_encabezado - 1)

    # Limpiar nombres de columnas y eliminar filas completamente vacías
    df.columns = [str(c).strip() for c in df.columns]
    df = df.dropna(how="all").reset_index(drop=True)
    return df

def construir_clave(df: pd.DataFrame, columnas: list[str], quitar_simbolos: bool, quitar_ceros_izq: bool) -> pd.Series:
    partes = [
        df[col].apply(lambda x: normalizar_valor(x, quitar_simbolos, quitar_ceros_izq))
        for col in columnas
    ]
    clave = partes[0]
    for p in partes[1:]:
        clave = clave + " | " + p
    return clave

# 1. Carga de archivos
col1, col2 = st.columns(2)
with col1:
    archivo_1 = st.file_uploader("1. Sube el Excel Base (el que quieres auditar)", type=["xlsx", "xls", "csv"])
with col2:
    archivo_2 = st.file_uploader("2. Sube el Excel de Referencia (donde buscar las líneas)", type=["xlsx", "xls", "csv"])

if archivo_1 and archivo_2:
    try:
        with col1:
            df1 = cargar_planilla(archivo_1, "Archivo 1")
        with col2:
            df2 = cargar_planilla(archivo_2, "Archivo 2")
    except Exception as e:
        st.error(f"Error al leer los archivos: {e}")
        st.stop()

    st.divider()
    st.subheader("Configuración del cruce")
    st.caption("Selecciona las columnas a comparar en el mismo orden en ambos archivos (por ejemplo: primero Folio y luego Monto).")

    c_col1, c_col2 = st.columns(2)
    with c_col1:
        cols_1 = st.multiselect(
            "Columna(s) clave del Archivo 1:",
            options=df1.columns.tolist()
        )
    with c_col2:
        cols_2 = st.multiselect(
            "Columna(s) equivalente(s) en el Archivo 2:",
            options=df2.columns.tolist()
        )

    opt1, opt2 = st.columns(2)
    with opt1:
        quitar_simbolos = st.checkbox(
            "Ignorar puntos, comas, espacios y signos ($)",
            value=True,
            help="Permite que '$15.000' coincida con '15000'."
        )
    with opt2:
        quitar_ceros_izq = st.checkbox(
            "Ignorar ceros a la izquierda en números",
            value=True,
            help="Permite que '000458' coincida con '458'."
        )

    misma_cantidad = len(cols_1) > 0 and len(cols_1) == len(cols_2)
    if (len(cols_1) > 0 or len(cols_2) > 0) and not misma_cantidad:
        st.warning("Debes seleccionar la misma cantidad de columnas en ambos archivos y en el mismo orden.")

    if st.button("Ejecutar Auditoría", type="primary", disabled=not misma_cantidad):
        with st.spinner("Comparando registros..."):
            claves_1 = construir_clave(df1, cols_1, quitar_simbolos, quitar_ceros_izq)
            claves_2 = construir_clave(df2, cols_2, quitar_simbolos, quitar_ceros_izq)

            set_claves_2 = {k for k in claves_2 if k.replace("|", "").strip() != ""}
            set_claves_1 = {k for k in claves_1 if k.replace("|", "").strip() != ""}

            encontrado_en_2 = claves_1.apply(lambda k: k.replace("|", "").strip() != "" and k in set_claves_2)
            encontrado_en_1 = claves_2.apply(lambda k: k.replace("|", "").strip() != "" and k in set_claves_1)

            df_faltantes = df1[~encontrado_en_2].copy()
            df_encontradas = df1[encontrado_en_2].copy()
            df_solo_en_2 = df2[~encontrado_en_1].copy()

        total = len(df1)
        n_encontradas = len(df_encontradas)
        n_faltantes = len(df_faltantes)
        porcentaje = (n_encontradas / total * 100) if total > 0 else 0

        st.divider()
        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Total líneas Archivo 1", total)
        m2.metric("Encontradas en Archivo 2", n_encontradas)
        m3.metric("NO encontradas", n_faltantes)
        m4.metric("% Coincidencia", f"{porcentaje:.1f}%")

        tab1, tab2 = st.tabs([
            f"Faltantes en Archivo 2 ({n_faltantes})",
            f"Solo en Archivo 2 ({len(df_solo_en_2)})"
        ])

        with tab1:
            if n_faltantes == 0:
                st.success("Todas las líneas del Archivo 1 fueron encontradas en el Archivo 2.")
            else:
                st.dataframe(df_faltantes, use_container_width=True)

        with tab2:
            if len(df_solo_en_2) == 0:
                st.info("No hay líneas adicionales exclusivas en el Archivo 2.")
            else:
                st.dataframe(df_solo_en_2, use_container_width=True)

        # Generar reporte descargable en Excel
        buffer = io.BytesIO()
        with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
            resumen_df = pd.DataFrame({
                "Métrica": [
                    "Total líneas Archivo 1",
                    "Encontradas en Archivo 2",
                    "No encontradas en Archivo 2",
                    "% Coincidencia",
                    "Líneas presentes solo en Archivo 2"
                ],
                "Valor": [total, n_encontradas, n_faltantes, f"{porcentaje:.1f}%", len(df_solo_en_2)]
            })
            resumen_df.to_excel(writer, sheet_name="Resumen", index=False)
            df_faltantes.to_excel(writer, sheet_name="No Encontradas", index=False)
            df_encontradas.to_excel(writer, sheet_name="Encontradas", index=False)
            df_solo_en_2.to_excel(writer, sheet_name="Solo en Archivo 2", index=False)

        st.download_button(
            label="Descargar Reporte de Auditoría (.xlsx)",
            data=buffer.getvalue(),
            file_name="reporte_auditoria_excel.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
