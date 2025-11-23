import streamlit as st
import pandas as pd
import re
from datetime import timedelta
from io import BytesIO

st.set_page_config(page_title="AKIConverter", page_icon="🧾")
st.markdown("""
    <style>
        body { background-color: #000000; }
        .stApp { background-color: #000000; }
        h1, h2, h3, label { color: #eb4f0e !important; }
        p { color: rgb(250, 250, 250) !important; }
        .stButton > button, .stDownloadButton > button {
            background-color: #eb4f0e !important;
            color: white !important;
            border-radius: 8px;
            border: none;
        }
    </style>
""", unsafe_allow_html=True)

st.title("AKIConverter")
st.write("Sube un archivo **.xlsm** o **.xlsx** para procesarlo, luego podrás descargar el archivo modificado.")
archivo = st.file_uploader("Subir archivo Excel", type=["xlsm", "xlsx"])

def encontrar_col(df, posibles_nombres):
    cols_norm = {c.lower().replace(" ", ""): c for c in df.columns}

    for n in posibles_nombres:
        key = n.lower().replace(" ", "")
        if key in cols_norm:
            return cols_norm[key]

    raise Exception(f"No existe ninguna columna parecida a: {posibles_nombres}")

def extraer_fechas_desde_texto(texto):
    if not isinstance(texto, str):
        return None, None

    patron = r"(\d{2}[/-]\d{2}[/-]\d{4})"
    fechas = re.findall(patron, texto)

    if len(fechas) >= 2:
        return fechas[0].replace("-", "/"), fechas[1].replace("-", "/")

    return None, None

def parse_fecha(valor):
    if not isinstance(valor, str):
        return None
    valor = valor.strip().replace("-", "/")
    try:
        return pd.to_datetime(valor, format="%d/%m/%Y", errors="raise")
    except:
        return None

def formatear(df, col):
    if col not in df.columns:
        return df

    def f(x):
        if pd.isna(x) or x == "" or x is None:
            return ""
        fecha = parse_fecha(str(x))
        return fecha.strftime("%d/%m/%Y") if fecha is not None and not pd.isna(fecha) else ""

    df[col] = df[col].apply(f)
    return df

def calcular_fecha_toku(fecha_ini):
    if pd.isna(fecha_ini) or fecha_ini == "":
        return ""
    
    fecha_parsed = parse_fecha(str(fecha_ini))
    if fecha_parsed is None or pd.isna(fecha_parsed):
        return ""
    
    try:
        fecha_anterior = fecha_parsed - timedelta(days=1)
        return fecha_anterior.strftime("%d/%m/%Y")
    except:
        return ""

if archivo is not None:
    try:
        df = pd.read_excel(archivo, sheet_name="INGRESO-FV", header=4, dtype=str)
        df = df.fillna("")
        col_ini = encontrar_col(df, ["PERIODO ARRIENDO INICIAL", "PERIODO ARIENDO INICIAL"])
        col_fin = encontrar_col(df, ["PERIODO ARRIENDO FINAL"])
        col_desc = encontrar_col(df, ["Descripcion USO", "Descripción USO"])
        col_folio = encontrar_col(df, ["Folio Tributario"])
        col_toku = encontrar_col(df, ["FECHA TOKU", "Fecha TOKU"])
        df = formatear(df, col_ini)
        df = formatear(df, col_fin)
        fechas_por_folio = {}
        
        for folio, grupo in df.groupby(col_folio):
            fecha_ini_ref = ""
            fecha_fin_ref = ""
            registros_con_fechas = grupo[(grupo[col_ini] != "") & (grupo[col_fin] != "")]
            if not registros_con_fechas.empty:
                fecha_ini_ref = registros_con_fechas[col_ini].iloc[0]
                fecha_fin_ref = registros_con_fechas[col_fin].iloc[0]
            
            if fecha_ini_ref == "" or fecha_fin_ref == "":
                for idx in grupo.index:
                    desc = df.loc[idx, col_desc]
                    t_ini, t_fin = extraer_fechas_desde_texto(str(desc))
                    if t_ini and t_fin:
                        fecha_ini_ref = t_ini
                        fecha_fin_ref = t_fin
                        break
            fechas_por_folio[folio] = (fecha_ini_ref, fecha_fin_ref)

        for folio, (fecha_ini, fecha_fin) in fechas_por_folio.items():
            if fecha_ini != "" and fecha_fin != "":
                mascara = df[col_folio] == folio
                df.loc[mascara, col_ini] = fecha_ini
                df.loc[mascara, col_fin] = fecha_fin

        df = formatear(df, col_ini)
        df = formatear(df, col_fin)
        df[col_toku] = df[col_ini].apply(calcular_fecha_toku)
        buffer = BytesIO()
        with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
            df.to_excel(writer, index=False, sheet_name="INGRESO-FV")

        buffer.seek(0)
        st.download_button(
            "Descargar archivo procesado",
            buffer,
            "TOKU_2025_PROCESADO.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    except Exception as e:
        st.error(f"Error procesando archivo: {e}")
        st.info("Verifica que el archivo tenga la estructura correcta y la hoja 'INGRESO-FV'")