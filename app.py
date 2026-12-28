import io
import re
import openpyxl
from openpyxl.utils import get_column_letter
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Conciliación PZD3 vs Rendición", layout="wide")

st.title("Auditoría: Conciliación (PROGRAMA PZD3) vs Rendición (DETALLE)")
st.write(
    "Toma como base madre los movimientos agrupados de **PROGRAMA PZD3** y busca su respaldo "
    "en la hoja **DETALLE**, considerando cruces directos, agrupaciones y posibles sumas."
)


def celda_tiene_color(cell) -> bool:
    fill = cell.fill
    if not fill or not fill.fill_type or fill.fill_type == "none":
        return False
    sc = fill.start_color
    if not sc:
        return False
    if sc.type == "rgb":
        return sc.rgb not in (None, "00000000", "FFFFFFFF", "00FFFFFF")
    if sc.type in ("theme", "indexed"):
        return sc.indexed != 64
    return True


def leer_hoja_con_formato(raw_bytes: bytes, nombre_hoja: str, fila_encabezado: int) -> pd.DataFrame:
    wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), data_only=True)
    ws = wb[nombre_hoja]
    filas = list(ws.iter_rows(values_only=False))
    if fila_encabezado > len(filas):
        return pd.DataFrame()

    encabezados_raw = filas[fila_encabezado - 1]
    columnas = []
    usados = {}
    for idx, cell in enumerate(encabezados_raw, start=1):
        letra = get_column_letter(idx)
        texto = str(cell.value).strip() if cell.value is not None else "Sin título"
        nombre = f"{letra}: {texto}"
        if nombre in usados:
            usados[nombre] += 1
            nombre = f"{nombre} ({usados[nombre]})"
        else:
            usados[nombre] = 1
        columnas.append(nombre)

    registros = []
    for num_fila in range(fila_encabezado + 1, len(filas) + 1):
        celdas = filas[num_fila - 1]
        valores = [c.value for c in celdas]
        if all(v is None or str(v).strip() == "" for v in valores):
            continue
        celdas_con_datos = [c for c in celdas if c.value is not None and str(c.value).strip() != ""]
        muestra = celdas_con_datos if celdas_con_datos else list(celdas[:10])
        con_color = sum(1 for c in muestra if celda_tiene_color(c)) >= 1

        fila_dict = {"Fila_Excel": num_fila, "_Tiene_Color": con_color}
        for col_name, val in zip(columnas, valores):
            fila_dict[col_name] = val
        registros.append(fila_dict)

    return pd.DataFrame(registros)


def limpiar_monto(val, usar_absoluto: bool = True):
    if val is None or pd.isna(val):
        return None
    if isinstance(val, (int, float)):
        num = float(val)
    else:
        s = str(val).strip()
        if not s:
            return None
        s = re.sub(r"[\$\s]", "", s)
        if "," in s and "." in s:
            if s.rfind(",") > s.rfind("."):
                s = s.replace(".", "").replace(",", ".")
            else:
                s = s.replace(",", "")
        elif "." in s and re.search(r"\.\d{3}($|\.)", s):
            s = s.replace(".", "")
        elif "," in s:
            s = s.replace(",", ".")
        try:
            num = float(s)
        except ValueError:
            return None
    if round(num, 2) == 0:
        return None
    return round(abs(num) if usar_absoluto else num, 2)


def normalizar_clave(val) -> str:
    if val is None or pd.isna(val):
        return ""
    s = str(val).strip().lower()
    if re.fullmatch(r"\d+\.0+", s):
        s = s.split(".")[0]
    return re.sub(r"\s+", " ", s)


def buscar_hoja_defecto(nombres_hojas: list[str], buscada: str) -> int:
    buscada_low = buscada.lower()
    for i, h in enumerate(nombres_hojas):
        if buscada_low in h.lower():
            return i
    return 0


def buscar_combinacion(candidatos: list[tuple[int, float]], objetivo: float, tolerancia: float, max_lineas: int):
    obj_c = int(round(objetivo * 100))
    tol_c = int(round(tolerancia * 100))
    if obj_c <= 0:
        return None

    filtrados = [
        (idx, int(round(m * 100)))
        for idx, m in candidatos
        if 0 < int(round(m * 100)) <= obj_c + tol_c
    ]
    filtrados.sort(key=lambda x: x[1], reverse=True)
    if len(filtrados) < 2:
        return None

    n = len(filtrados)
    sufijos = [0] * (n + 1)
    for k in range(n - 1, -1, -1):
        sufijos[k] = sufijos[k + 1] + filtrados[k][1]

    pasos = [0]
    elegidos_final = []

    def dfs(pos: int, suma_actual: int, elegidos: list[int]) -> bool:
        if len(elegidos) >= 2 and abs(suma_actual - obj_c) <= tol_c:
            elegidos_final.extend(elegidos)
            return True
        if pos >= n or len(elegidos) >= max_lineas:
            return False
        if suma_actual + sufijos[pos] < obj_c - tol_c:
            return False
        pasos[0] += 1
        if pasos[0] > 25000:
            return False

        idx_fila, val = filtrados[pos]
        if suma_actual + val <= obj_c + tol_c:
            elegidos.append(idx_fila)
            if dfs(pos + 1, suma_actual + val, elegidos):
                return True
            elegidos.pop()

        sig = pos + 1
        while sig < n and filtrados[sig][1] == val:
            sig += 1
        return dfs(sig, suma_actual, elegidos)

    if dfs(0, 0, []):
        return elegidos_final
    return None


# 1. Carga de archivos
col1, col2 = st.columns(2)
with col1:
    archivo_madre = st.file_uploader(
        "1. Planilla MADRE: Conciliación (hoja PROGRAMA PZD3)",
        type=["xlsx", "xlsm"]
    )
with col2:
    archivo_detalle = st.file_uploader(
        "2. Planilla RENDICIÓN (hoja DETALLE)",
        type=["xlsx", "xlsm"]
    )

if archivo_madre and archivo_detalle:
    bytes_madre = archivo_madre.getvalue()
    bytes_det = archivo_detalle.getvalue()

    try:
        wb_m = openpyxl.load_workbook(io.BytesIO(bytes_madre), read_only=True)
        hojas_m = wb_m.sheetnames
        wb_m.close()

        wb_d = openpyxl.load_workbook(io.BytesIO(bytes_det), read_only=True)
        hojas_d = wb_d.sheetnames
        wb_d.close()
    except Exception as e:
        st.error(f"No se pudieron abrir los libros Excel (.xlsx): {e}")
        st.stop()

    with col1:
        c1a, c1b = st.columns([2, 1])
        hoja_m = c1a.selectbox(
            "Hoja Madre:",
            hojas_m,
            index=buscar_hoja_defecto(hojas_m, "PROGRAMA PZD3")
        )
        hdr_m = c1b.number_input("Fila encabezados (Madre):", min_value=1, value=1)
        df_m = leer_hoja_con_formato(bytes_madre, hoja_m, hdr_m)

    with col2:
        c2a, c2b = st.columns([2, 1])
        hoja_d = c2a.selectbox(
            "Hoja Rendición:",
            hojas_d,
            index=buscar_hoja_defecto(hojas_d, "DETALLE")
        )
        hdr_d = c2b.number_input("Fila encabezados (Detalle):", min_value=1, value=1)
        df_d_raw = leer_hoja_con_formato(bytes_det, hoja_d, hdr_d)

    if df_m.empty or df_d_raw.empty:
        st.warning("Una de las hojas no contiene datos debajo de la fila de encabezados indicada.")
        st.stop()

    cols_m = [c for c in df_m.columns if c not in ("Fila_Excel", "_Tiene_Color")]
    cols_d = [c for c in df_d_raw.columns if c not in ("Fila_Excel", "_Tiene_Color")]

    st.divider()
    st.subheader("1. Filtros sobre la hoja DETALLE (Colores y Columna G)")

    n_color = int(df_d_raw["_Tiene_Color"].sum())
    n_sin_color = len(df_d_raw) - n_color
    st.caption(f"Filas detectadas en {hoja_d}: **{n_color}** con color de fondo y **{n_sin_color}** sin color.")

    f1, f2, f3 = st.columns(3)
    with f1:
        modo_color = st.selectbox(
            "Tratamiento de líneas con color en DETALLE:",
            options=[
                "Excluir líneas con color (usar solo detalle individual)",
                "Usar SOLO líneas con color (resumen por persona)",
                "Incluir todas las líneas"
            ],
            help="Si las filas pintadas son subtotales por persona, excluirlas evita duplicar montos al sumar el detalle."
        )

    idx_col_g = next((i for i, c in enumerate(cols_d) if c.startswith("G:")), 0)
    with f2:
        col_tipo = st.selectbox(
            "Columna de Tipo en DETALLE (ej. Columna G):",
            options=["(Sin filtrar por tipo)"] + cols_d,
            index=idx_col_g + 1 if cols_d else 0
        )

    df_d = df_d_raw.copy()
    if modo_color.startswith("Excluir"):
        df_d = df_d[~df_d["_Tiene_Color"]].copy()
    elif modo_color.startswith("Usar SOLO"):
        df_d = df_d[df_d["_Tiene_Color"]].copy()

    with f3:
        if col_tipo != "(Sin filtrar por tipo)":
            tipos_disponibles = sorted(
                {str(v).strip() for v in df_d[col_tipo].dropna() if str(v).strip() != ""}
            )
            tipos_elegidos = st.multiselect(
                "Tipos a considerar en la auditoría:",
                options=tipos_disponibles,
                default=tipos_disponibles
            )
            df_d = df_d[df_d[col_tipo].astype(str).str.strip().isin(tipos_elegidos)].copy()

    st.subheader("2. Configuración de Montos y Agrupación")
    m_col1, m_col2 = st.columns(2)
    with m_col1:
        col_monto_m = st.selectbox("Columna de MONTO en PROGRAMA PZD3 (Madre):", cols_m)
        col_grupo_m = st.selectbox(
            "Columna de Persona / Llave común en PZD3 (opcional):",
            options=["(Sin llave - buscar por monto en todo el detalle)"] + cols_m
        )
    with m_col2:
        col_monto_d = st.selectbox("Columna de MONTO en DETALLE (Rendición):", cols_d)
        col_grupo_d = st.selectbox(
            "Columna de Persona / Agrupación en DETALLE (opcional):",
            options=["(Sin agrupación)"] + cols_d
        )

    p1, p2, p3 = st.columns(3)
    usar_abs = p1.checkbox("Comparar montos en valor absoluto (ignorar signo +/-)", value=True)
    tolerancia = p2.number_input("Tolerancia de diferencia en pesos ($):", min_value=0.0, value=0.0, step=1.0)
    max_comb = p3.slider("Máximo de líneas a combinar en 'Posibles sumas':", min_value=2, max_value=10, value=6)

    if st.button("Ejecutar Conciliación y Buscar Posibles Sumas", type="primary"):
        with st.spinner("Cruzando movimientos de PROGRAMA PZD3 contra DETALLE..."):
            madre = df_m.copy()
            detalle = df_d.copy()

            madre["_monto"] = madre[col_monto_m].apply(lambda x: limpiar_monto(x, usar_abs))
            detalle["_monto"] = detalle[col_monto_d].apply(lambda x: limpiar_monto(x, usar_abs))

            madre_valida = madre[madre["_monto"].notna()].copy().reset_index(drop=True)
            detalle_valido = detalle[detalle["_monto"].notna()].copy().reset_index(drop=True)

            usar_llave_comun = (
                not col_grupo_m.startswith("(Sin") and not col_grupo_d.startswith("(Sin")
            )
            madre_valida["_clave"] = (
                madre_valida[col_grupo_m].apply(normalizar_clave) if usar_llave_comun else ""
            )
            detalle_valido["_grupo"] = (
                detalle_valido[col_grupo_d].apply(normalizar_clave)
                if not col_grupo_d.startswith("(Sin")
                else ""
            )

            det_usado = set()
            estado_madre = {}
            respaldo_filas = {}

            # Etapa 1: Cruce exacto 1 a 1
            for idx_m, row_m in madre_valida.iterrows():
                m_obj = row_m["_monto"]
                clave_m = row_m["_clave"]
                for idx_d, row_d in detalle_valido.iterrows():
                    if idx_d in det_usado:
                        continue
                    if usar_llave_comun and clave_m and row_d["_grupo"] != clave_m:
                        continue
                    if abs(row_d["_monto"] - m_obj) <= tolerancia:
                        det_usado.add(idx_d)
                        estado_madre[idx_m] = "Conciliado (1 a 1)"
                        respaldo_filas[idx_m] = f"Fila {row_d['Fila_Excel']}"
                        break

            # Etapa 2: Suma total por grupo en DETALLE (ej. suma completa de una persona)
            if not col_grupo_d.startswith("(Sin"):
                pendientes_det = detalle_valido[~detalle_valido.index.isin(det_usado)]
                grupos = pendientes_det[pendientes_det["_grupo"] != ""].groupby("_grupo")
                sumas_grupo = {
                    g: ( round(sub["_monto"].sum(), 2), sub.index.tolist() )
                    for g, sub in grupos if len(sub) >= 2
                }

                for idx_m, row_m in madre_valida.iterrows():
                    if idx_m in estado_madre:
                        continue
                    m_obj = row_m["_monto"]
                    clave_m = row_m["_clave"]
                    for g, (suma_g, idxs_d) in list(sumas_grupo.items()):
                        if any(i in det_usado for i in idxs_d):
                            continue
                        if usar_llave_comun and clave_m and g != clave_m:
                            continue
                        if abs(suma_g - m_obj) <= tolerancia:
                            det_usado.update(idxs_d)
                            filas_txt = ", ".join(
                                str(detalle_valido.loc[i, "Fila_Excel"]) for i in idxs_d
                            )
                            estado_madre[idx_m] = f"Conciliado (Suma grupo: {g})"
                            respaldo_filas[idx_m] = f"Filas {filas_txt}"
                            break

            # Etapa 3: Búsqueda de posibles sumas (combinaciones de líneas pendientes)
            for idx_m, row_m in madre_valida.iterrows():
                if idx_m in estado_madre:
                    continue
                m_obj = row_m["_monto"]
                clave_m = row_m["_clave"]

                disp = detalle_valido[~detalle_valido.index.isin(det_usado)]
                comb = None

                # Si hay agrupación en DETALLE, intenta primero dentro de cada grupo/persona
                if not col_grupo_d.startswith("(Sin"):
                    grupos_buscar = [clave_m] if (usar_llave_comun and clave_m) else disp["_grupo"].unique()
                    for g in grupos_buscar:
                        if not g:
                            continue
                        sub = disp[disp["_grupo"] == g]
                        cands = [(i, sub.loc[i, "_monto"]) for i in sub.index]
                        comb = buscar_combinacion(cands, m_obj, tolerancia, max_comb)
                        if comb:
                            break

                # Si no encontró dentro de un grupo y no se exigió llave estricta, busca global
                if not comb and not usar_llave_comun:
                    cands = [(i, disp.loc[i, "_monto"]) for i in disp.index]
                    comb = buscar_combinacion(cands, m_obj, tolerancia, max_comb)

                if comb:
                    det_usado.update(comb)
                    filas_txt = ", ".join(str(detalle_valido.loc[i, "Fila_Excel"]) for i in comb)
                    montos_txt = " + ".join(f"{detalle_valido.loc[i, '_monto']:,.0f}" for i in comb)
                    estado_madre[idx_m] = "Posible suma sugerida (validar)"
                    respaldo_filas[idx_m] = f"Filas DETALLE [{filas_txt}] ({montos_txt})"

            # Armar resultados finales sobre la tabla Madre (PROGRAMA PZD3)
            madre_valida["Estado_Auditoria"] = [
                estado_madre.get(i, "NO ENCONTRADO en Rendición") for i in madre_valida.index
            ]
            madre_valida["Detalle_Respaldo"] = [
                respaldo_filas.get(i, "Sin coincidencia ni suma posible") for i in madre_valida.index
            ]

            cols_limpias_m = ["Estado_Auditoria", "Detalle_Respaldo", "Fila_Excel"] + cols_m
            df_res_madre = madre_valida[cols_limpias_m]

            df_faltantes = df_res_madre[df_res_madre["Estado_Auditoria"].str.startswith("NO ENCONTRADO")]
            df_posibles = df_res_madre[df_res_madre["Estado_Auditoria"].str.startswith("Posible suma")]
            df_conciliados = df_res_madre[df_res_madre["Estado_Auditoria"].str.startswith("Conciliado")]

            df_sobrantes_det = detalle_valido[~detalle_valido.index.isin(det_usado)][
                ["Fila_Excel"] + cols_d
            ]

        st.divider()
        k1, k2, k3, k4 = st.columns(4)
        k1.metric("Movimientos PROGRAMA PZD3", len(df_res_madre))
        k2.metric("Conciliados", len(df_conciliados))
        k3.metric("Posibles sumas sugeridas", len(df_posibles))
        k4.metric("NO encontrados (Faltantes)", len(df_faltantes))

        t1, t2, t3, t4 = st.tabs([
            f"NO Encontrados en DETALLE ({len(df_faltantes)})",
            f"Posibles Sumas a Validar ({len(df_posibles)})",
            f"Conciliados ({len(df_conciliados)})",
            f"Sobrantes en Rendición ({len(df_sobrantes_det)})"
        ])

        with t1:
            if df_faltantes.empty:
                st.success("Todos los movimientos de PROGRAMA PZD3 encontraron respaldo o una posible suma.")
            else:
                st.dataframe(df_faltantes, use_container_width=True)
        with t2:
            st.caption("Estas líneas agrupan 2 o más movimientos de DETALLE cuya suma cuadra con el monto del banco.")
            st.dataframe(df_posibles, use_container_width=True)
        with t3:
            st.dataframe(df_conciliados, use_container_width=True)
        with t4:
            st.caption("Movimientos de la hoja DETALLE que no fueron utilizados para respaldar ningún registro de PZD3.")
            st.dataframe(df_sobrantes_det, use_container_width=True)

        buffer = io.BytesIO()
        with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
            df_faltantes.to_excel(writer, sheet_name="No_Encontrados_PZD3", index=False)
            df_posibles.to_excel(writer, sheet_name="Posibles_Sumas", index=False)
            df_conciliados.to_excel(writer, sheet_name="Conciliados_PZD3", index=False)
            df_sobrantes_det.to_excel(writer, sheet_name="Sobrantes_DETALLE", index=False)

        st.download_button(
            label="Descargar Auditoría PZD3 vs Rendición (.xlsx)",
            data=buffer.getvalue(),
            file_name="auditoria_pzd3_vs_rendicion.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
