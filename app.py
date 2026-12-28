import io
import re
import openpyxl
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Auditoría PZD3 vs Rendición", layout="wide")

st.title("Auditoría Automática: Conciliación (PROGRAMA PZD3) vs Rendición (DETALLE)")
st.write(
    "Sube el archivo de **Conciliación** (madre) y la **Planilla de Rendición**. "
    "La herramienta cruza folios individuales y agrupados (Remuneraciones, Previred, SII, HDI, Descuentos), "
    "identifica anulaciones/reintegros y resume qué líneas del banco no están en la rendición."
)


def buscar_indice_hoja(hojas: list[str], nombre_buscado: str) -> int:
    objetivo = nombre_buscado.upper()
    for i, h in enumerate(hojas):
        if objetivo == h.strip().upper():
            return i
    for i, h in enumerate(hojas):
        if objetivo in h.strip().upper():
            return i
    return 0


def a_numero(val) -> float:
    if val is None or pd.isna(val):
        return 0.0
    if isinstance(val, (int, float)):
        return round(float(val), 2)
    s = str(val).strip()
    if not s:
        return 0.0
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
        return round(float(s), 2)
    except ValueError:
        return 0.0


def extraer_madre_pzd3(raw_bytes: bytes, nombre_hoja: str) -> pd.DataFrame:
    wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), data_only=True)
    ws = wb[nombre_hoja]

    fila_hdr = None
    col_map = {}
    for r in range(1, min(40, ws.max_row + 1)):
         textos = [str(ws.cell(r, c).value or "").strip().upper() for c in range(1, min(16, ws.max_column + 1))]
        if "FOLIO" in textos and any("HABER" in t for t in textos):
            fila_hdr = r
            col_map["fecha"] = next((i + 1 for i, t in enumerate(textos) if "FECHA" in t), 2)
            col_map["folio"] = next((i + 1 for i, t in enumerate(textos) if t == "FOLIO" or "FOLIO" in t), 3)
            col_map["concepto"] = next((i + 1 for i, t in enumerate(textos) if "CONCEPTO" in t or "GLOSA" in t), 4)
            col_map["debe"] = next((i + 1 for i, t in enumerate(textos) if "DEBE" in t), 5)
            col_map["haber"] = next((i + 1 for i, t in enumerate(textos) if "HABER" in t), 6)
            break

    if fila_hdr is None:
        wb.close()
        return pd.DataFrame()

    # Verificar si existe segunda tabla espejo (Mayor CGU+) más abajo para contrastar errores de digitación
    espejo_haber = {}
    for r in range(fila_hdr + 10, ws.max_row + 1):
        textos = [str(ws.cell(r, c).value or "").strip().upper() for c in range(1, 10)]
        if "FOLIO" in textos and any("HABER" in t for t in textos):
            c_fol = textos.index("FOLIO") + 1
            c_hab = next((i + 1 for i, t in enumerate(textos) if "HABER" in t), 6)
            for r2 in range(r + 1, ws.max_row + 1):
                fv = ws.cell(r2, c_fol).value
                if fv is None or not str(fv).strip().replace(".0", "").isdigit():
                    if espejo_haber:
                        break
                    continue
                espejo_haber[int(float(fv))] = a_numero(ws.cell(r2, c_hab).value)
            break

    registros = []
    ult_fecha = ""
    for r in range(fila_hdr + 1, ws.max_row + 1):
        fol_val = ws.cell(r, col_map["folio"]).value
        conc_val = ws.cell(r, col_map["concepto"]).value
        if fol_val is None or not str(fol_val).strip().replace(".0", "").isdigit():
            if registros:
                break
            continue

        f_celda = ws.cell(r, col_map["fecha"]).value
        if f_celda is not None and str(f_celda).strip() != "":
            ult_fecha = f_celda.strftime("%d-%m-%Y") if hasattr(f_celda, "strftime") else str(f_celda).strip()

        folio_int = int(float(fol_val))
        debe_num = a_numero(ws.cell(r, col_map["debe"]).value)
        haber_num = a_numero(ws.cell(r, col_map["haber"]).value)
        haber_mayor = espejo_haber.get(folio_int, haber_num)

        registros.append({
            "Fila_PZD3": r,
            "Fecha": ult_fecha,
            "Folio": folio_int,
            "Concepto": str(conc_val or "").strip(),
            "DEBE": debe_num,
            "HABER_Tabla": haber_num,
            "HABER_Mayor": haber_mayor,
            "Dif_Interna_PZD3": round(haber_num - haber_mayor, 2)
        })

    wb.close()
    return pd.DataFrame(registros)


def extraer_detalle_rendicion(raw_bytes: bytes, nombre_hoja: str) -> pd.DataFrame:
    wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), data_only=True)
    ws = wb[nombre_hoja]

    # Ubicar inicio de datos debajo del encabezado 'MONTO EN $' / 'TIPO (FACTURA...)'
    fila_inicio = 4
    for r in range(1, min(15, ws.max_row + 1)):
        fila_txt = " ".join(str(ws.cell(r, c).value or "").upper() for c in range(1, 13))
        if "FACTURA" in fila_txt and "PROVEEDOR" in fila_txt:
            fila_inicio = r + 1
            break

    items = []
    bloque_actual = "GENERAL"
    egreso_propagado = None

    for r in range(fila_inicio, ws.max_row + 1):
        col_a = ws.cell(r, 1).value
        txt_a = str(col_a).strip() if col_a is not None else ""

        # Detener lectura al llegar al TOTAL final o a la tabla referencial PLAN DE CUENTAS
        if txt_a.upper().startswith("PLAN DE CUENTAS") or txt_a.upper() == "TOTAL":
            break

        # Las filas con texto en Columna A son las franjas de color por persona o sección
        if txt_a != "" and not txt_a.replace(".0", "").isdigit():
            bloque_actual = txt_a
            egreso_propagado = None
            continue

        col_d_egreso = ws.cell(r, 4).value
        col_f_doc = ws.cell(r, 6).value
        col_g_tipo = ws.cell(r, 7).value
        col_h_persona = ws.cell(r, 8).value
        col_i_desc = ws.cell(r, 9).value
        col_j_pago = ws.cell(r, 10).value
        col_k_monto = ws.cell(r, 11).value

        if all(v is None or str(v).strip() == "" for v in (col_g_tipo, col_h_persona, col_i_desc, col_k_monto)):
            continue

        egreso_explicito = None
        if col_d_egreso is not None and str(col_d_egreso).strip().replace(".0", "").isdigit():
            egreso_explicito = int(float(col_d_egreso))
            egreso_propagado = egreso_explicito

        monto_num = a_numero(col_k_monto)
        if monto_num == 0 and col_k_monto is None:
            continue

        items.append({
            "Fila_DETALLE": r,
            "Bloque_Color": bloque_actual,
            "Egreso_Explicito": egreso_explicito,
            "Folio_Egreso": egreso_propagado,
            "Doc_Respaldo": str(col_f_doc or "").strip(),
            "Col_G_Tipo": str(col_g_tipo or "").strip(),
            "Persona_Proveedor": str(col_h_persona or "").strip(),
            "Descripcion": str(col_i_desc or "").strip(),
            "Forma_Pago": str(col_j_pago or "").strip(),
            "Monto": monto_num
        })

    wb.close()
    return pd.DataFrame(items)


def buscar_suma_combinada(candidatos: list[tuple[int, float]], objetivo: float, tolerancia: float, max_elem: int = 6):
    obj_c = int(round(objetivo * 100))
    tol_c = int(round(tolerancia * 100))
    if obj_c <= 0:
        return None
    lista = [(idx, int(round(m * 100))) for idx, m in candidatos if 0 < int(round(m * 100)) <= obj_c + tol_c]
    lista.sort(key=lambda x: x[1], reverse=True)
    if len(lista) < 2:
        return None

    n = len(lista)
    suf = [0] * (n + 1)
    for k in range(n - 1, -1, -1):
        suf[k] = suf[k + 1] + lista[k][1]

    pasos = [0]
    resultado = []

    def dfs(pos: int, suma: int, elegidos: list[int]) -> bool:
        if len(elegidos) >= 2 and abs(suma - obj_c) <= tol_c:
            resultado.extend(elegidos)
            return True
        if pos >= n or len(elegidos) >= max_elem or suma + suf[pos] < obj_c - tol_c:
            return False
        pasos[0] += 1
        if pasos[0] > 25000:
            return False
        idx_f, val = lista[pos]
        if suma + val <= obj_c + tol_c:
            elegidos.append(idx_f)
            if dfs(pos + 1, suma + val, elegidos):
                return True
            elegidos.pop()
        sig = pos + 1
        while sig < n and lista[sig][1] == val:
            sig += 1
        return dfs(sig, suma, elegidos)

    return resultado if dfs(0, 0, []) else None


col1, col2 = st.columns(2)
with col1:
    arch_conc = st.file_uploader("1. Sube Planilla MADRE: Conciliación (.xlsx)", type=["xlsx", "xlsm"])
with col2:
    arch_rend = st.file_uploader("2. Sube Planilla RENDICIÓN (.xlsx)", type=["xlsx", "xlsm"])

if arch_conc and arch_rend:
    b_conc = arch_conc.getvalue()
    b_rend = arch_rend.getvalue()

    wb1 = openpyxl.load_workbook(io.BytesIO(b_conc), read_only=True)
    hojas_conc = wb1.sheetnames
    wb1.close()

    wb2 = openpyxl.load_workbook(io.BytesIO(b_rend), read_only=True)
    hojas_rend = wb2.sheetnames
    wb2.close()

    with col1:
        hoja_m = st.selectbox(
            "Hoja Madre en Conciliación:",
            hojas_conc,
            index=buscar_indice_hoja(hojas_conc, "PROGRAMA PZD3")
        )
    with col2:
        hoja_d = st.selectbox(
            "Hoja Detalle en Rendición:",
            hojas_rend,
            index=buscar_indice_hoja(hojas_rend, "DETALLE")
        )

    df_madre = extraer_madre_pzd3(b_conc, hoja_m)
    df_det = extraer_detalle_rendicion(b_rend, hoja_d)

    if df_madre.empty or df_det.empty:
        st.error("No se encontró la estructura esperada de columnas en una de las hojas seleccionadas.")
        st.stop()

    # Filtro opcional por Columna G (Tipo)
    tipos_g = sorted(t for t in df_det["Col_G_Tipo"].unique() if t != "")
    with st.expander("Filtros opcionales (Columna G: Tipo y Tolerancia)", expanded=False):
        f_col1, f_col2 = st.columns([3, 1])
        tipos_sel = f_col1.multiselect(
            "Tipos de documento en Columna G a incluir:",
            options=tipos_g,
            default=tipos_g
        )
        tolerancia = f_col2.number_input("Tolerancia en pesos ($):", min_value=0.0, value=0.0, step=1.0)

    df_det_uso = df_det[df_det["Col_G_Tipo"].isin(tipos_sel)].copy()

    if st.button("Ejecutar Auditoría PZD3 vs DETALLE", type="primary"):
        # 1. Detectar pares anulados en PROGRAMA PZD3 ("ANULA EGRESO XXXX")
        anulados_por = {}
        anula_a = {}
        folios_presentes = set(df_madre["Folio"].tolist())
        for _, r_m in df_madre.iterrows():
            if r_m["DEBE"] > 0:
                m = re.search(r"ANULA\s+EGRESO\s+(\d+)", r_m["Concepto"].upper())
                if m:
                    f_obj = int(m.group(1))
                    if f_obj in folios_presentes:
                        anulados_por[f_obj] = int(r_m["Folio"])
                        anula_a[int(r_m["Folio"])] = f_obj

        # 2. Agrupar DETALLE por Folio_Egreso propagado
        det_usadas = set()
        agrup_folio = df_det_uso[df_det_uso["Folio_Egreso"].notna()].groupby("Folio_Egreso")

        estados = []
        lineas_resp = []
        monto_rend = []
        dif_monto = []
        detalle_filas = []

        for _, r_m in df_madre.iterrows():
            fol = int(r_m["Folio"])
            hab = r_m["HABER_Mayor"]
            deb = r_m["DEBE"]

            if fol in anulados_por:
                estados.append(f"Anulado en el mes (por Folio {anulados_por[fol]})")
                lineas_resp.append(0)
                monto_rend.append(0.0)
                dif_monto.append(0.0)
                detalle_filas.append("-")
                continue

            if fol in anula_a:
                estados.append(f"Ingreso por Anulación (anula Folio {anula_a[fol]})")
                lineas_resp.append(0)
                monto_rend.append(0.0)
                dif_monto.append(0.0)
                detalle_filas.append("-")
                continue

            if deb > 0 and hab == 0:
                estados.append("Reintegro / Anulación período anterior (DEBE)")
                lineas_resp.append(0)
                monto_rend.append(0.0)
                dif_monto.append(0.0)
                detalle_filas.append("-")
                continue

            if fol in agrup_folio.groups:
                sub = agrup_folio.get_group(fol)
                suma_f = round(sub["Monto"].sum(), 2)
                n_lin = len(sub)
                det_usadas.update(sub.index.tolist())
                filas_s = (
                    f"Filas {sub['Fila_DETALLE'].min()} a {sub['Fila_DETALLE'].max()}"
                    if n_lin > 3
                    else "Fila(s) " + ", ".join(sub["Fila_DETALLE"].astype(str))
                )
                if abs(hab - suma_f) <= tolerancia:
                    tipo_cruce = "Conciliado 1 a 1" if n_lin == 1 else f"Conciliado por Suma ({n_lin} líneas)"
                    estados.append(tipo_cruce)
                else:
                    estados.append("Encontrado con Diferencia de Monto")
                lineas_resp.append(n_lin)
                monto_rend.append(suma_f)
                dif_monto.append(round(hab - suma_f, 2))
                detalle_filas.append(filas_s)
            else:
                estados.append("NO ENCONTRADO en DETALLE")
                lineas_resp.append(0)
                monto_rend.append(0.0)
                dif_monto.append(hab)
                detalle_filas.append("Sin respaldo en Rendición")

        df_res = df_madre.copy()
        df_res["Estado_Auditoria"] = estados
        df_res["Lineas_DETALLE"] = lineas_resp
        df_res["Monto_DETALLE"] = monto_rend
        df_res["Diferencia"] = dif_monto
        df_res["Ubicacion_DETALLE"] = detalle_filas

        # 3. Buscar posibles sumas entre líneas de DETALLE sin folio usado
        for idx_m, r_m in df_res[df_res["Estado_Auditoria"] == "NO ENCONTRADO en DETALLE"].iterrows():
            disp = df_det_uso[~df_det_uso.index.isin(det_usadas)]
            if disp.empty:
                break
            cands = [(i, disp.loc[i, "Monto"]) for i in disp.index]
            comb = buscar_suma_combinada(cands, r_m["HABER_Mayor"], tolerancia)
            if comb:
                det_usadas.update(comb)
                suma_c = round(df_det_uso.loc[comb, "Monto"].sum(), 2)
                filas_c = ", ".join(df_det_uso.loc[comb, "Fila_DETALLE"].astype(str))
                df_res.at[idx_m, "Estado_Auditoria"] = "Posible suma sugerida (validar)"
                df_res.at[idx_m, "Lineas_DETALLE"] = len(comb)
                df_res.at[idx_m, "Monto_DETALLE"] = suma_c
                df_res.at[idx_m, "Diferencia"] = round(r_m["HABER_Mayor"] - suma_c, 2)
                df_res.at[idx_m, "Ubicacion_DETALLE"] = f"Filas [{filas_c}]"

        df_faltantes = df_res[df_res["Estado_Auditoria"] == "NO ENCONTRADO en DETALLE"]
        df_conciliados = df_res[df_res["Estado_Auditoria"].str.startswith("Conciliado")]
        df_anulados_reint = df_res[
            df_res["Estado_Auditoria"].str.startswith(("Anulado", "Ingreso por Anulación", "Reintegro"))
        ]
        df_otros = df_res[
            ~df_res.index.isin(df_faltantes.index)
            & ~df_res.index.isin(df_conciliados.index)
            & ~df_res.index.isin(df_anulados_reint.index)
        ]
        df_sobrantes_det = df_det_uso[~df_det_uso.index.isin(det_usadas)]

        st.divider()
        k1, k2, k3, k4 = st.columns(4)
        k1.metric(
            "Folios Conciliados",
            f"{len(df_conciliados)} folios",
            f"${df_conciliados['Monto_DETALLE'].sum():,.0f} CLP"
        )
        k2.metric(
            "Egresos NO Encontrados",
            f"{len(df_faltantes)} folios",
            f"${df_faltantes['HABER_Mayor'].sum():,.0f} CLP"
        )
        k3.metric(
            "Anulaciones / Reintegros",
            f"{len(df_anulados_reint)} filas",
            f"DEBE ${df_res['DEBE'].sum():,.0f}"
        )
        k4.metric(
            "Líneas Sobrantes en DETALLE",
            f"{len(df_sobrantes_det)} líneas",
            f"${df_sobrantes_det['Monto'].sum():,.0f} CLP"
        )

        if (df_res["Dif_Interna_PZD3"] != 0).any():
            df_err_dig = df_res[df_res["Dif_Interna_PZD3"] != 0]
            for _, er in df_err_dig.iterrows():
                st.warning(
                    f"Alerta de digitación interna en {hoja_m} (Fila {er['Fila_PZD3']}, Folio {er['Folio']}): "
                    f"la tabla superior dice ${er['HABER_Tabla']:,.0f} pero el Mayor registra ${er['HABER_Mayor']:,.0f} "
                    f"(diferencia de ${er['Dif_Interna_PZD3']:,.0f})."
                )

        t1, t2, t3, t4 = st.tabs([
            f"NO Encontrados en Rendición ({len(df_faltantes)})",
            f"Conciliados 1 a 1 y por Suma ({len(df_conciliados)})",
            f"Anulaciones, Reintegros y Otros ({len(df_anulados_reint) + len(df_otros)})",
            f"Sobrantes en DETALLE ({len(df_sobrantes_det)})"
        ])

        with t1:
            if df_faltantes.empty:
                st.success("Todos los egresos activos de PROGRAMA PZD3 fueron encontrados en DETALLE.")
            else:
                st.dataframe(df_faltantes, use_container_width=True)
        with t2:
            st.dataframe(df_conciliados, use_container_width=True)
        with t3:
            st.dataframe(pd.concat([df_otros, df_anulados_reint], ignore_index=True), use_container_width=True)
        with t4:
            st.dataframe(df_sobrantes_det, use_container_width=True)

        buffer = io.BytesIO()
        with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
            df_faltantes.to_excel(writer, sheet_name="No_Encontrados_PZD3", index=False)
            df_conciliados.to_excel(writer, sheet_name="Conciliados", index=False)
            pd.concat([df_otros, df_anulados_reint], ignore_index=True).to_excel(
                writer, sheet_name="Anulaciones_Reintegros", index=False
            )
            df_sobrantes_det.to_excel(writer, sheet_name="Sobrantes_DETALLE", index=False)
            df_res.to_excel(writer, sheet_name="Auditoria_Completa", index=False)

        st.download_button(
            label="Descargar Reporte de Auditoría (.xlsx)",
            data=buffer.getvalue(),
            file_name="reporte_auditoria_pzd3_detalle.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
