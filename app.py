from io import BytesIO
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Generador REPORTE SIA OBSERVA", layout="centered")

st.title("Generador REPORTE SIA OBSERVA")
st.write(
    "Sube **Base 1 (Contratación)** y **Base 2 (Ejecución)** para generar y descargar el Excel final."
)


def leer_excel(uploaded_file):
    nombre = uploaded_file.name.lower()
    if nombre.endswith(".xls"):
        xls = pd.ExcelFile(uploaded_file, engine="xlrd")
    else:
        xls = pd.ExcelFile(uploaded_file, engine="openpyxl")
    return pd.read_excel(xls, sheet_name=xls.sheet_names[0])


def limpiar_numero_o_texto(val):
    if pd.isna(val):
        return ""
    s = str(val).strip()
    try:
        f = float(s)
        if f.is_integer() and "." not in s:
            return int(f)
        return f
    except ValueError:
        return s


def construir_reporte(df_b1: pd.DataFrame, df_b2: pd.DataFrame):
    # 1. Filtrar filas válidas de Base 1 (excluir totales/vacías sin NUMERO)
    b1_valid = df_b1[
        df_b1["NUMERO"].notna() & (df_b1["NUMERO"].astype(str).str.strip() != "")
    ].copy()

    # 2. Mapas de primera coincidencia en Base 2 (equivalente a VLOOKUP exacto)
    dsp_to_doc = {}
    for _, row in df_b2.iterrows():
        dsp = str(row["DSP"]).strip() if pd.notna(row["DSP"]) else ""
        doc = str(row["DOC"]).strip() if pd.notna(row["DOC"]) else ""
        if dsp and dsp not in dsp_to_doc:
            dsp_to_doc[dsp] = doc

    doc_to_tf = {}
    for _, row in df_b2.iterrows():
        doc = str(row["DOC"]).strip() if pd.notna(row["DOC"]) else ""
        if doc and doc not in doc_to_tf and pd.notna(row["TF_F"]):
            doc_to_tf[doc] = limpiar_numero_o_texto(row["TF_F"])

    # 3. Construir las 15 columnas de REPORTE SIAOBSERVA
    reporte = pd.DataFrame()
    reporte["NUMERO"] = b1_valid["NUMERO"].astype(str).str.strip()
    reporte["PF"] = b1_valid["PF"].map(limpiar_numero_o_texto)
    reporte["MES"] = b1_valid["MES"].map(limpiar_numero_o_texto)
    reporte["CODIGO"] = b1_valid["CODOGO"].map(limpiar_numero_o_texto)
    reporte["OBJETO_CONTRADO"] = b1_valid["OBJETO_CONTRADO"]
    reporte["FECHA_SUSCRIPCION"] = b1_valid["FECHA_SUSCRIPCION"]
    reporte["FECHA_DESPACHO"] = b1_valid["FECHA_DESPACHO"]
    reporte["VALOR_DSP"] = b1_valid["VALOR_DSP"].map(limpiar_numero_o_texto)
    reporte["CODIGO.1"] = b1_valid["CODOGO"].map(limpiar_numero_o_texto)
    reporte["EVENTO"] = b1_valid["EVENTO"]
    reporte["REGP"] = reporte["NUMERO"].map(lambda x: dsp_to_doc.get(x, ""))
    reporte["IDENTIFICACION"] = b1_valid["IDENTIFICACION"].map(limpiar_numero_o_texto)
    reporte["TERCERO"] = b1_valid["TERCERO"]
    reporte["VALOR_TOTAL"] = b1_valid["VALOR_TOTAL"].map(limpiar_numero_o_texto)
    reporte["FUENTE FINANCIACION"] = reporte["REGP"].map(
        lambda x: doc_to_tf.get(x, "")
    )

    # Resumen de control
    sin_regp = (reporte["REGP"] == "").sum()
    sin_tf = ((reporte["REGP"] != "") & (reporte["FUENTE FINANCIACION"] == "")).sum()

    resumen = {
        "total_filas": len(reporte),
        "con_regp": len(reporte) - sin_regp,
        "sin_regp": int(sin_regp),
        "sin_fuente": int(sin_tf),
    }

    # Exportar a Excel (.xlsx) en memoria
    buffer = BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        reporte.to_excel(writer, sheet_name="REPORTE SIAOBSERVA", index=False)
    buffer.seek(0)

    return reporte, resumen, buffer


col1, col2 = st.columns(2)
with col1:
    file_b1 = st.file_uploader("1. Base 1 - Contratación (.xls / .xlsx)", type=["xls", "xlsx"])
with col2:
    file_b2 = st.file_uploader("2. Base 2 - Ejecución (.xls / .xlsx)", type=["xls", "xlsx"])

if file_b1 and file_b2:
    if st.button("Generar Reporte SIA OBSERVA", type="primary"):
        try:
            df_b1 = leer_excel(file_b1)
            df_b2 = leer_excel(file_b2)
            reporte, resumen, excel_bytes = construir_reporte(df_b1, df_b2)

            st.success("Reporte generado correctamente.")
            m1, m2, m3, m4 = st.columns(4)
            m1.metric("Registros", resumen["total_filas"])
            m2.metric("Con REGP", resumen["con_regp"])
            m3.metric("Sin REGP", resumen["sin_regp"])
            m4.metric("Sin Fuente", resumen["sin_fuente"])

            st.dataframe(reporte.head(20), use_container_width=True)

            st.download_button(
                label="Descargar REPORTE_SIAOBSERVA.xlsx",
                data=excel_bytes,
                file_name="REPORTE_SIAOBSERVA.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
        except Exception as e:
            st.error(f"Ocurrió un error al procesar los archivos: {e}")