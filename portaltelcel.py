import streamlit as st
import pandas as pd
import datetime
import requests
import zipfile
import io
import os
import re

def convertir_df_a_excel(df):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='Resultados')
    processed_data = output.getvalue()
    return processed_data

st.set_page_config(
    page_title="Dashboard de Resultados",
    page_icon="reportetcel/telcel2.ico",  # Puede ser una ruta local o una URL
    layout="wide",
    initial_sidebar_state="expanded"
)

# ---------------------------------------------------------
# 🎨 ESTILOS CORPORATIVOS
# ---------------------------------------------------------
st.markdown("""
<style>
footer {
    display: none !important;
}
</style>
""", unsafe_allow_html=True)

# ---------------------------------------------------------
# FUNCIONES AUXILIARES (FECHAS Y FORMATO)
# ---------------------------------------------------------
def convertir_fecha_mexico(serie):
    """Convierte una serie de fechas garantizando el formato mexicano (DD/MM/AAAA)."""
    def _parsear_valor(val):
        if pd.isna(val):
            return pd.NaT
        if isinstance(val, (datetime.datetime, pd.Timestamp)):
            return pd.Timestamp(val)
        if isinstance(val, datetime.date):
            return pd.Timestamp(val.year, val.month, val.day)
        if isinstance(val, (int, float)):
            return pd.to_datetime(val, unit='D', origin='1899-12-30', errors='coerce')

        texto = str(val).strip()
        if not texto or texto.lower() in ('nan', 'nat', 'none', 'null'):
            return pd.NaT

        # Normalizar indicadores horarios en español (a. m. / p. m.)
        texto = re.sub(r'\ba\.?\s*m\.?\b', 'AM', texto, flags=re.IGNORECASE)
        texto = re.sub(r'\bp\.?\s*m\.?\b', 'PM', texto, flags=re.IGNORECASE)

        # Si viene en formato ISO (AAAA-MM-DD o AAAA/MM/DD)
        if re.match(r'^\d{4}[-/]\d{1,2}[-/]\d{1,2}', texto):
            return pd.to_datetime(texto, yearfirst=True, dayfirst=False, errors='coerce')

        # Formato estándar en México (DD/MM/AAAA o DD-MM-AAAA)
        return pd.to_datetime(texto, dayfirst=True, errors='coerce')

    return pd.to_datetime(serie.apply(_parsear_valor), errors='coerce')

def colorear_semaforo(val):
    if isinstance(val, str):
        return ''
    if val >= 80.0:
        color = '#28a745'  # Verde
    elif val >= 50.0:
        color = '#ffc107'  # Amarillo/Naranja
    else:
        color = '#dc3545'  # Rojo
    return f'color: {color}; font-weight: bold;'

def generar_boton_descarga(df, nombre_archivo, btn_key):
    try:
        df_export = df.copy()
        
        columnas_porcentaje = ['Avance', 'Efectividad']
        for col in columnas_porcentaje:
            if col in df_export.columns:
                df_export[col] = pd.to_numeric(df_export[col], errors='coerce').fillna(0)
                df_export[col] = df_export[col].apply(lambda x: f"{x:.0f}%")
            
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            df_export.to_excel(writer, index=False, sheet_name='Resultados')
        excel_data = output.getvalue()
        
        st.download_button(
            label=f"📥 Descargar {nombre_archivo}.xlsx",
            data=excel_data,
            file_name=f"{nombre_archivo}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key=btn_key
        )
        
    except Exception:
        csv_data = df_export.to_csv(index=False).encode('utf-8')
        st.download_button(
            label=f"📥 Descargar {nombre_archivo} (CSV)",
            data=csv_data,
            file_name=f"{nombre_archivo}.csv",
            mime="text/csv",
            key=f"{btn_key}_csv"
        )

# ---------------------------------------------------------
# 📅 LECTURA DE HISTÓRICO DE ASESORES Y METAS (DESDE GIT)
# ---------------------------------------------------------
def _parsear_periodo(valor):
    """Convierte 'ene-25' o un objeto datetime de Excel en tupla (año, mes)."""
    if pd.isna(valor):
        return None
    if isinstance(valor, (datetime.datetime, pd.Timestamp)):
        return (int(valor.year), int(valor.month))
    
    texto = str(valor).strip().lower()
    meses_es = {
        'ene': 1, 'feb': 2, 'mar': 3, 'abr': 4, 'may': 5, 'jun': 6,
        'jul': 7, 'ago': 8, 'sep': 9, 'oct': 10, 'nov': 11, 'dic': 12,
        'jan': 1, 'apr': 4, 'aug': 8, 'dec': 12
    }
    
    for sep in ['-', '/', ' ']:
        if sep in texto:
            partes = [p.strip() for p in texto.split(sep) if p.strip()]
            if len(partes) >= 2:
                mes_str = partes[0][:3]
                anio_str = partes[1]
                if mes_str in meses_es and anio_str.isdigit():
                    anio = int(anio_str)
                    if anio < 100:
                        anio += 2000
                    return (anio, meses_es[mes_str])
    return None

@st.cache_data(ttl=600)
def cargar_historico_asesores():
    """Lee la hoja 'Asesores' de 'Nuevo Directorio Telcel.xlsx' en el repo."""
    rutas_posibles = [
        "Nuevo Directorio Telcel.xlsx",
        "reportetcel/Nuevo Directorio Telcel.xlsx"
    ]
    ruta_encontrada = next((r for r in rutas_posibles if os.path.exists(r)), None)
    
    if not ruta_encontrada:
        return None

    try:
        raw = pd.read_excel(ruta_encontrada, sheet_name="Asesores", header=None)
        
        fila_periodos = raw.iloc[0].ffill()
        fila_subheaders = raw.iloc[1].astype(str).str.strip().str.upper()
        
        col_estrategia = None
        for idx, val in enumerate(fila_subheaders):
            if val == "NOM_ESTRATEGIA":
                col_estrategia = idx
                break
        if col_estrategia is None:
            col_estrategia = 1

        mapa_columnas = {}
        for col_idx in range(col_estrategia + 1, raw.shape[1]):
            periodo = _parsear_periodo(fila_periodos.iloc[col_idx])
            tipo_col = fila_subheaders.iloc[col_idx]
            if periodo and tipo_col in ("ASESORES", "META"):
                mapa_columnas.setdefault(periodo, {})[tipo_col] = col_idx

        historico = {}
        for row_idx in range(2, raw.shape[0]):
            nom_est = raw.iloc[row_idx, col_estrategia]
            if pd.isna(nom_est) or str(nom_est).strip() == "":
                continue
            nom_est = str(nom_est).strip()
            historico[nom_est] = {}

            for periodo in sorted(mapa_columnas.keys()):
                cols = mapa_columnas[periodo]
                val_asesores = raw.iloc[row_idx, cols['ASESORES']] if 'ASESORES' in cols else None
                val_meta = raw.iloc[row_idx, cols['META']] if 'META' in cols else None

                asesores_num = pd.to_numeric(val_asesores, errors='coerce')
                meta_num = pd.to_numeric(val_meta, errors='coerce')

                if pd.notna(asesores_num) or pd.notna(meta_num):
                    historico[nom_est][periodo] = {
                        "asesores": int(asesores_num) if pd.notna(asesores_num) else 0,
                        "meta": int(meta_num) if pd.notna(meta_num) else 0
                    }

        return historico
    except Exception as e:
        st.warning(f"⚠️ Error al leer la hoja 'Asesores' de {ruta_encontrada}: {e}")
        return None

def obtener_asesores_y_meta(cac, anio, mes, historico_excel, catalogo_respaldo):
    """
    Obtiene (asesores, meta) para un CAC en el (anio, mes) consultado.
    Si el mes aún no está capturado en el Excel, hereda el periodo inmediato anterior.
    """
    if historico_excel and cac in historico_excel and historico_excel[cac]:
        periodos_cac = historico_excel[cac]
        objetivo = (anio, mes)
        
        if objetivo in periodos_cac:
            dato = periodos_cac[objetivo]
            return dato["asesores"], dato["meta"]
        
        anteriores = [p for p in periodos_cac.keys() if p <= objetivo]
        if anteriores:
            ultimo_valido = max(anteriores)
            dato = periodos_cac[ultimo_valido]
            return dato["asesores"], dato["meta"]
        
        primer_valido = min(periodos_cac.keys())
        dato = periodos_cac[primer_valido]
        return dato["asesores"], dato["meta"]

    asesores = catalogo_respaldo.get(cac, 0)
    return asesores, asesores * 2

# ---------------------------------------------------------
# DICCIONARIOS DE CONFIGURACIÓN
# ---------------------------------------------------------
estructura_cac = {
    "CIUDAD VICTORIA": ["CVIC_CIU100_MASTER CONECT_A_CIUDAD VICTORIA3", "CVIC_CIU100_MASTER CONECT_A_CIUDAD VICTORIA2", "CVIC_CIU100_MASTER CONECT_A_CIUDAD VICTORIA1"],
    "MATAMOROS-REYNOSA": ["MAT_MAT101_MASTER CONECT_A_MATAMOROSREYNOSA2", "MAT_MAT101_MASTER CONECT_A_MATAMOROSREYNOSA1", "MAT_REY115_MASTER CONECT_A_MATAMOROSREYNOSA4", "MAT_REY115_MASTER CONECT_A_MATAMOROSREYNOSA5", "MAT_REY115_MASTER CONECT_A_MATAMOROSREYNOSA3", "MAT_REY115_MASTER CONECT_A_MATAMOROSREYNOSA6"],
    "MONTERREY 1": ["MTY1_MON106_MASTER CONECT_A_MONTERREY 13", "MTY1_MON106_MASTER CONECT_A_MONTERREY 15", "MTY1_MON106_MASTER CONECT_A_MONTERREY 16", "MTY1_MON106_MASTER CONECT_A_MONTERREY 19", "MTY1_MON106_MASTER CONECT_A_MONTERREY 112", "MTY1_MON104_MASTER CONECT_A_MONTERREY 14", "MTY1_MON104_MASTER CONECT_A_MONTERREY 110", "MTY1_MON104_MASTER CONECT_A_MONTERREY 111", "MTY1_MON105_MASTER CONECT_A_MONTERREY 11", "MTY1_MON105_MASTER CONECT_A_MONTERREY 17", "MTY1_MON105_MASTER CONECT_A_MONTERREY 12", "MTY3_MON106_MASTER CONECT_A_MONTERREY 33", "MTY1_MON106_MASTER CONECT_A_MONTERREY 113", "2008604 TCC MON106 EXPRESS PASEO TEC", "MTY1_MON106_MASTER CONECT_A_MONTERREY 114", "MTY1_MON106_MASTER CONECT_A_MONTERREY 115", "MTY1_MON106_MASTER CONECT_A_MONTERREY 18"],
    "MONTERREY 2": ["MTY2_MON109_MASTER CONECT_A_MONTERREY 24", "MTY2_MON109_MASTER CONECT_A_MONTERREY 25", "MTY2_MON108_MASTER CONECT_A_MONTERREY 21", "MTY2_MON108_MASTER CONECT_A_MONTERREY 29", "MTY2_MON108_MASTER CONECT_A_MONTERREY 27", "MTY2_MON108_MASTER CONECT_A_MONTERREY 28", "MTY2_MON109_MASTER CONECT_A_MONTERREY 22", "MTY2_MON109_MASTER CONECT_A_MONTERREY 26", "MTY2_MON110_MASTER CONECT_A_MONTERREY 23"],
    "MONTERREY 3": ["MTY3_MON111_MASTER CONECT_A_MONTERREY 31", "MTY3_MON111_MASTER CONECT_A_MONTERREY 32", "2008604 TCC MON112 EXPRESS MONTEMORELOS"],
    "NUEVO LAREDO": ["NLAR_NUE114_MASTER CONECT_A_NUEVO LAREDO1", "NLAR_NUE114_MASTER CONECT_A_NUEVO LAREDO2"],
    "TAMPICO": ["TAM_TAM121_MASTER CONECT_A_TAMPICO1", "TAM_TAM122_MASTER CONECT_A_TAMPICO2", "TAM_TAM121_MASTER CONECT_A_TAMPICO3", "TAM_TAM122_MASTER CONECT_A_TAMPICO4"]
}

# Equivalencias entre claves anteriores (2008604 TCC...) y actuales (MASTER CONECT_A_...)
equivalencias_estrategia = {
    "2008604 TCC CIU100 MANTE4": "CVIC_CIU100_MASTER CONECT_A_CIUDAD VICTORIA3",
    "2008604 TCC CIU100 VICTORIA II4": "CVIC_CIU100_MASTER CONECT_A_CIUDAD VICTORIA2",
    "2008604 TCC CIU100 VICTORIA4": "CVIC_CIU100_MASTER CONECT_A_CIUDAD VICTORIA1",
    "2008604 TCC MAT101 MATAMOROS II4": "MAT_MAT101_MASTER CONECT_A_MATAMOROSREYNOSA2",
    "2008604 TCC MAT101 MATAMOROS4": "MAT_MAT101_MASTER CONECT_A_MATAMOROSREYNOSA1",
    "2008604 TCC REY115 REYNOSA II4": "MAT_REY115_MASTER CONECT_A_MATAMOROSREYNOSA4",
    "2008604 TCC REY115 REYNOSA III4": "MAT_REY115_MASTER CONECT_A_MATAMOROSREYNOSA5",
    "2008604 TCC REY116 REYNOSA I4": "MAT_REY115_MASTER CONECT_A_MATAMOROSREYNOSA3",
    "2008604 TCC REY116 REYNOSA IV4": "MAT_REY115_MASTER CONECT_A_MATAMOROSREYNOSA6",
    "2008604 TCC MON103 COUNTRY4": "MTY1_MON106_MASTER CONECT_A_MONTERREY 13",
    "2008604 TCC MON103 EXPRESS ESFERA4": "MTY1_MON106_MASTER CONECT_A_MONTERREY 15",
    "2008604 TCC MON103 EXPRESS NUEVO SUR4": "MTY1_MON106_MASTER CONECT_A_MONTERREY 16",
    "2008604 TCC MON103 SATELITE4": "MTY1_MON106_MASTER CONECT_A_MONTERREY 19",
    "2008604 TCC MON103 VALLE ORIENTE4": "MTY1_MON106_MASTER CONECT_A_MONTERREY 112",
    "2008604 TCC MON104 CUMBRES4": "MTY1_MON104_MASTER CONECT_A_MONTERREY 14",
    "2008604 TCC MON104 SENDERO LINCOLN4": "MTY1_MON104_MASTER CONECT_A_MONTERREY 110",
    "2008604 TCC MON104 SERVICIO TECNICO TLC Y CENTRO": "MTY1_MON104_MASTER CONECT_A_MONTERREY 111",
    "2008604 TCC MON105 CENTRIKA4": "MTY1_MON105_MASTER CONECT_A_MONTERREY 11",
    "2008604 TCC MON105 GALERIAS4": "MTY1_MON105_MASTER CONECT_A_MONTERREY 17",
    "2008604 TCC MON106 CENTRO4": "MTY1_MON105_MASTER CONECT_A_MONTERREY 12",
    "2008604 TCC MON106 EXPRESS FASHION DRIVE4": "MTY3_MON106_MASTER CONECT_A_MONTERREY 33",
    "2008604 TCC MON106 EXPRESS HUMBERTO LOBO4": "MTY1_MON106_MASTER CONECT_A_MONTERREY 113",
    "2008604 TCC MON106 EXPRESS VILLAS VALLE4": "MTY1_MON106_MASTER CONECT_A_MONTERREY 114",
    "2008604 TCC MON106 PUNTO VALLE4": "MTY1_MON106_MASTER CONECT_A_MONTERREY 115",
    "2008604 TCC MON106 SAN AGUSTIN4": "MTY1_MON106_MASTER CONECT_A_MONTERREY 18",
    "2008604 TCC MON107 EXPOSICION4": "MTY2_MON109_MASTER CONECT_A_MONTERREY 24",
    "2008604 TCC MON107 GUADALUPE4": "MTY2_MON109_MASTER CONECT_A_MONTERREY 25",
    "2008604 TCC MON108 ANAHUAC4": "MTY2_MON108_MASTER CONECT_A_MONTERREY 21",
    "2008604 TCC MON108 EXPRESS PLAZA FIESTA ANAHUAC4": "MTY2_MON108_MASTER CONECT_A_MONTERREY 29",
    "2008604 TCC MON108 PLAZA BELLA4": "MTY2_MON108_MASTER CONECT_A_MONTERREY 27",
    "2008604 TCC MON108 SANTA CATARINA4": "MTY2_MON108_MASTER CONECT_A_MONTERREY 28",
    "2008604 TCC MON109 CITADEL4": "MTY2_MON109_MASTER CONECT_A_MONTERREY 22",
    "2008604 TCC MON109 LAS AMERICAS4": "MTY2_MON109_MASTER CONECT_A_MONTERREY 26",
    "2008604 TCC MON110 ESCOBEDO4": "MTY2_MON110_MASTER CONECT_A_MONTERREY 23",
    "2008604 TCC MON111 APODACA4": "MTY3_MON111_MASTER CONECT_A_MONTERREY 31",
    "2008604 TCC MON111 MTY SUN MALL VIP4": "MTY3_MON111_MASTER CONECT_A_MONTERREY 32",
    "2008604 TCC NUE114 LAREDO I4": "NLAR_NUE114_MASTER CONECT_A_NUEVO LAREDO1",
    "2008604 TCC NUE114 LAREDO II4": "NLAR_NUE114_MASTER CONECT_A_NUEVO LAREDO2",
    "2008604 TCC TAM121 TAMPICO I4": "TAM_TAM121_MASTER CONECT_A_TAMPICO1",
    "2008604 TCC TAM122 TAMPICO II4": "TAM_TAM122_MASTER CONECT_A_TAMPICO2",
    "2008604 TCC TAM122 TAMPICO III4": "TAM_TAM121_MASTER CONECT_A_TAMPICO3",
    "2008604 TCC TAM122 TAMPICO IV4": "TAM_TAM122_MASTER CONECT_A_TAMPICO4",
}

def _limpiar_clave(texto):
    return re.sub(r'\s+', ' ', str(texto).strip()).upper()

mapa_estrategia_canonica = {}
for lista_cacs in estructura_cac.values():
    for cac_oficial in lista_cacs:
        mapa_estrategia_canonica[_limpiar_clave(cac_oficial)] = cac_oficial
for clave_antigua, cac_oficial in equivalencias_estrategia.items():
    mapa_estrategia_canonica[_limpiar_clave(clave_antigua)] = cac_oficial

estructura_cope = {
    "CIUDAD VICTORIA": ["CT CIUDAD MANTE", "CT CIUDAD VICTORIA"],
    "MATAMOROS-REYNOSA": ["CT CIUDAD MIGUEL ALEMAN", "CT MATAMOROS", "CT REYNOSA", "CT RIO BRAVO", "CT SAN FERNANDO", "CT VALLE HERMOSO"],
    "MONTERREY 1": ["CT COLON (MTY)", "CT GONZALITOS", "CT LINCOLN", "CT REVOLUCION", "CT SAN PEDRO [NL]"],
    "MONTERREY 2": ["CT LA SILLA", "CT PUENTES", "CT SANTA CATARINA", "CT SANTA FE [MTY]", "CT UNIVERSIDAD (NL)"],
    "MONTERREY 3": ["CT APODACA", "CT CADEREYTA", "CT GENERAL ESCOBEDO (BRISAS)", "CT LINARES", "CT MONTEMORELOS"],
    "NUEVO LAREDO": ["CT CIUDAD ANAHUAC", "CT NUEVO LAREDO", "CT SABINAS HIDALGO"],
    "TAMPICO": ["CT TAMPICO HIDALGO", "CT TAMPICO MADERO"]
}

catalogo_asesores_respaldo = {
    "CVIC_CIU100_MASTER CONECT_A_CIUDAD VICTORIA3": 17, "CVIC_CIU100_MASTER CONECT_A_CIUDAD VICTORIA2": 19, "CVIC_CIU100_MASTER CONECT_A_CIUDAD VICTORIA1": 28,
    "MAT_MAT101_MASTER CONECT_A_MATAMOROSREYNOSA2": 21, "MAT_MAT101_MASTER CONECT_A_MATAMOROSREYNOSA1": 19, "MAT_REY115_MASTER CONECT_A_MATAMOROSREYNOSA4": 15, "MAT_REY115_MASTER CONECT_A_MATAMOROSREYNOSA5": 20, "MAT_REY115_MASTER CONECT_A_MATAMOROSREYNOSA3": 14, "MAT_REY115_MASTER CONECT_A_MATAMOROSREYNOSA6": 16,
    "MTY1_MON106_MASTER CONECT_A_MONTERREY 13": 22, "MTY1_MON106_MASTER CONECT_A_MONTERREY 15": 10, "MTY1_MON106_MASTER CONECT_A_MONTERREY 16": 7, "MTY1_MON106_MASTER CONECT_A_MONTERREY 19": 14, "MTY1_MON106_MASTER CONECT_A_MONTERREY 112": 14, "MTY1_MON104_MASTER CONECT_A_MONTERREY 14": 29, "MTY1_MON104_MASTER CONECT_A_MONTERREY 110": 30, "MTY1_MON104_MASTER CONECT_A_MONTERREY 111": 19, "MTY1_MON105_MASTER CONECT_A_MONTERREY 11": 15, "MTY1_MON105_MASTER CONECT_A_MONTERREY 17": 25, "MTY1_MON105_MASTER CONECT_A_MONTERREY 12": 24, "MTY3_MON106_MASTER CONECT_A_MONTERREY 33": 6, "MTY1_MON106_MASTER CONECT_A_MONTERREY 113": 13, "2008604 TCC MON106 EXPRESS PASEO TEC": 7, "MTY1_MON106_MASTER CONECT_A_MONTERREY 114": 4, "MTY1_MON106_MASTER CONECT_A_MONTERREY 115": 11, "MTY1_MON106_MASTER CONECT_A_MONTERREY 18": 18,
    "MTY2_MON109_MASTER CONECT_A_MONTERREY 24": 20, "MTY2_MON109_MASTER CONECT_A_MONTERREY 25": 28, "MTY2_MON108_MASTER CONECT_A_MONTERREY 21": 20, "MTY2_MON108_MASTER CONECT_A_MONTERREY 29": 8, "MTY2_MON108_MASTER CONECT_A_MONTERREY 27": 25, "MTY2_MON108_MASTER CONECT_A_MONTERREY 28": 22, "MTY2_MON109_MASTER CONECT_A_MONTERREY 22": 25, "MTY2_MON109_MASTER CONECT_A_MONTERREY 26": 20, "MTY2_MON110_MASTER CONECT_A_MONTERREY 23": 20,
    "MTY3_MON111_MASTER CONECT_A_MONTERREY 31": 26, "MTY3_MON111_MASTER CONECT_A_MONTERREY 32": 20, "2008604 TCC MON112 EXPRESS MONTEMORELOS": 8,
    "NLAR_NUE114_MASTER CONECT_A_NUEVO LAREDO1": 9, "NLAR_NUE114_MASTER CONECT_A_NUEVO LAREDO2": 15,
    "TAM_TAM121_MASTER CONECT_A_TAMPICO1": 31, "TAM_TAM122_MASTER CONECT_A_TAMPICO2": 20, "TAM_TAM121_MASTER CONECT_A_TAMPICO3": 22, "TAM_TAM122_MASTER CONECT_A_TAMPICO4": 23
}

nombres_simples = {
    "CVIC_CIU100_MASTER CONECT_A_CIUDAD VICTORIA3": "MANTE",
    "CVIC_CIU100_MASTER CONECT_A_CIUDAD VICTORIA2": "VICTORIA II",
    "CVIC_CIU100_MASTER CONECT_A_CIUDAD VICTORIA1": "VICTORIA",
    "MAT_MAT101_MASTER CONECT_A_MATAMOROSREYNOSA2": "MATAMOROS II",
    "MAT_MAT101_MASTER CONECT_A_MATAMOROSREYNOSA1": "MATAMOROS",
    "MAT_REY115_MASTER CONECT_A_MATAMOROSREYNOSA4": "REYNOSA II",
    "MAT_REY115_MASTER CONECT_A_MATAMOROSREYNOSA5": "REYNOSA III",
    "MAT_REY115_MASTER CONECT_A_MATAMOROSREYNOSA3": "REYNOSA I",
    "MAT_REY115_MASTER CONECT_A_MATAMOROSREYNOSA6": "REYNOSA IV",
    "MTY1_MON106_MASTER CONECT_A_MONTERREY 13": "COUNTRY",
    "MTY1_MON106_MASTER CONECT_A_MONTERREY 15": "EXPRESS ESFERA",
    "MTY1_MON106_MASTER CONECT_A_MONTERREY 16": "EXPRESS NUEVO SUR",
    "MTY1_MON106_MASTER CONECT_A_MONTERREY 19": "SATELITE",
    "MTY1_MON106_MASTER CONECT_A_MONTERREY 112": "VALLE ORIENTE",
    "MTY1_MON104_MASTER CONECT_A_MONTERREY 14": "CUMBRES",
    "MTY1_MON104_MASTER CONECT_A_MONTERREY 110": "SENDERO LINCOLN",
    "MTY1_MON104_MASTER CONECT_A_MONTERREY 111": "AZTLAN SERVICIO TECNICO TLC Y CENTRO",
    "MTY1_MON105_MASTER CONECT_A_MONTERREY 11": "CENTRIKA",
    "MTY1_MON105_MASTER CONECT_A_MONTERREY 17": "GALERIAS",
    "MTY1_MON105_MASTER CONECT_A_MONTERREY 12": "CENTRO",
    "MTY3_MON106_MASTER CONECT_A_MONTERREY 33": "EXPRESS FASHION DRIVE",
    "MTY1_MON106_MASTER CONECT_A_MONTERREY 113": "EXPRESS HUMBERTO LOBO",
    "2008604 TCC MON106 EXPRESS PASEO TEC": "EXPRESS PASEO TEC",
    "MTY1_MON106_MASTER CONECT_A_MONTERREY 114": "EXPRESS VILLAS VALLE",
    "MTY1_MON106_MASTER CONECT_A_MONTERREY 115": "PUNTO VALLE",
    "MTY1_MON106_MASTER CONECT_A_MONTERREY 18": "SAN AGUSTIN",
    "MTY2_MON109_MASTER CONECT_A_MONTERREY 24": "EXPOSICION",
    "MTY2_MON109_MASTER CONECT_A_MONTERREY 25": "GUADALUPE",
    "MTY2_MON108_MASTER CONECT_A_MONTERREY 21": "ANAHUAC",
    "MTY2_MON108_MASTER CONECT_A_MONTERREY 29": "EXPRESS PLAZA FIESTA ANAHUAC",
    "MTY2_MON108_MASTER CONECT_A_MONTERREY 27": "PLAZA BELLA",
    "MTY2_MON108_MASTER CONECT_A_MONTERREY 28": "SANTA CATARINA",
    "MTY2_MON109_MASTER CONECT_A_MONTERREY 22": "CITADEL",
    "MTY2_MON109_MASTER CONECT_A_MONTERREY 26": "LAS AMERICAS",
    "MTY2_MON110_MASTER CONECT_A_MONTERREY 23": "ESCOBEDO",
    "MTY3_MON111_MASTER CONECT_A_MONTERREY 31": "APODACA",
    "MTY3_MON111_MASTER CONECT_A_MONTERREY 32": "SUN MALL VIP",
    "2008604 TCC MON112 EXPRESS MONTEMORELOS": "MONTEMORELOS",
    "NLAR_NUE114_MASTER CONECT_A_NUEVO LAREDO1": "LAREDO I",
    "NLAR_NUE114_MASTER CONECT_A_NUEVO LAREDO2": "LAREDO II",
    "TAM_TAM121_MASTER CONECT_A_TAMPICO1": "TAMPICO I",
    "TAM_TAM122_MASTER CONECT_A_TAMPICO2": "TAMPICO II",
    "TAM_TAM121_MASTER CONECT_A_TAMPICO3": "TAMPICO III",
    "TAM_TAM122_MASTER CONECT_A_TAMPICO4": "TAMPICO IV"
}

mapa_estados = {
    "Nuevo León": [
        "MONTERREY 1",
        "MONTERREY 2",
        "MONTERREY 3"
    ],
    "Tamaulipas": [
        "CIUDAD VICTORIA",
        "MATAMOROS-REYNOSA",
        "NUEVO LAREDO",
        "TAMPICO"
    ]
}

st.markdown("<h1 style='text-align: center;'>Telmex-Telcel</h1>", unsafe_allow_html=True)
st.markdown("---")

def cargar_datos(archivo):
    df_temp = pd.read_excel(archivo, sheet_name="Detalle1", header=2)
    if 'NOM_ESTRATEGIA' in df_temp.columns:
        return df_temp
    else:
        return pd.read_excel(archivo, sheet_name="Detalle1")

# ---------------------------------------------------------
# LÓGICA DE DETECCIÓN AUTOMÁTICA (CLARO DRIVE)
# ---------------------------------------------------------
@st.cache_data(ttl=600)
def obtener_archivo_clarodrive():
    url_carpeta = "https://i0000.clarodrive.com/s/FSXKpraaEE8owPZ"
    url_descarga = url_carpeta.rstrip('/') + '/download'
    try:
        respuesta = requests.get(url_descarga, timeout=15)
        if respuesta.status_code == 200:
            with zipfile.ZipFile(io.BytesIO(respuesta.content)) as archivo_zip:
                excel_infos = [info for info in archivo_zip.infolist() if info.filename.endswith('.xlsx') and not info.filename.startswith('~')]
                if excel_infos:
                    excel_reciente = max(excel_infos, key=lambda x: x.date_time)
                    archivo_bytes = io.BytesIO(archivo_zip.read(excel_reciente.filename))
                    
                    fecha_tupla = excel_reciente.date_time 
                    fecha_utc = datetime.datetime(
                        year=fecha_tupla[0], month=fecha_tupla[1], day=fecha_tupla[2],
                        hour=fecha_tupla[3], minute=fecha_tupla[4], second=fecha_tupla[5]
                    )
                    fecha_mexico = fecha_utc - datetime.timedelta(hours=6)
                    fecha_str = fecha_mexico.strftime('%d/%m/%Y %H:%M:%S')
                    
                    return archivo_bytes.getvalue(), excel_reciente.filename, fecha_str
    except Exception:
        pass
    return None, None, None

bytes_automatico, nombre_corto, fecha_actualizacion = obtener_archivo_clarodrive()
archivo_a_procesar = None

col1, col2 = st.columns([2, 1])
with col1:
    if bytes_automatico:
        archivo_automatico = io.BytesIO(bytes_automatico)
        st.success(f"☁️ **Base de datos:** {nombre_corto}  \n⏱️ **Actualizado:** {fecha_actualizacion}")
        archivo_a_procesar = archivo_automatico
    else:
        st.warning("⚠️ No se pudo conectar con Claro Drive o la carpeta está vacía.")

with col2:
    usar_manual = st.checkbox("Subir archivo manualmente", value=False if bytes_automatico else True)

if usar_manual:
    archivo_a_procesar = st.file_uploader("Arrastra aquí tu archivo de Excel", type=['xlsx', 'xls'])

st.divider()

# ---------------------------------------------------------
# PROCESAMIENTO DEL ARCHIVO
# ---------------------------------------------------------
if archivo_a_procesar:
    try:
        df = cargar_datos(archivo_a_procesar)
        historico_asesores = cargar_historico_asesores()

        st.sidebar.header("Filtros Principales")

        if historico_asesores is None:
            st.sidebar.warning("⚠️ No se encontró 'Nuevo Directorio Telcel.xlsx' en el repositorio. Usando plantilla de respaldo.")

        # ---------------------------------------------------------
        # TIPO DE VISTA EN DROPDOWN (SELECTBOX)
        # ---------------------------------------------------------
        tipo_vista = st.sidebar.selectbox(
            "Selecciona la Vista:",
            options=["CACs", "COPEs"],
            index=0,
            help="Elige si deseas ver el reporte por CACs o agrupado por COPEs (CT)."
        )

        st.sidebar.markdown("---")

        # 1. FILTRO DE ESTADO
        estados_disponibles = list(mapa_estados.keys())
        estados_seleccionados = st.sidebar.multiselect(
            "Selecciona Estado:",
            options=estados_disponibles,
            default=estados_disponibles
        )
        
        if not estados_seleccionados:
            st.sidebar.warning("Selecciona al menos un Estado.")
            st.stop()
        
        # 2. ÁREAS
        areas_disponibles = []
        for estado in estados_seleccionados:
            areas_disponibles.extend(mapa_estados.get(estado, []))
        areas_disponibles = list(dict.fromkeys(areas_disponibles))
        
        # 3. FILTRO DE ÁREA
        area_seleccionada = st.sidebar.multiselect(
            "Selecciona Área:",
            options=areas_disponibles,
            default=areas_disponibles
        )
        
        if not area_seleccionada:
            st.sidebar.warning("Selecciona al menos un Área.")
            st.stop()
        
        estructura_cac_filtrada = {k: v for k, v in estructura_cac.items() if k in area_seleccionada}
        estructura_cope_filtrada = {k: v for k, v in estructura_cope.items() if k in area_seleccionada}

        # ---------------------------------------------------------
        # FECHAS (FORMATO ÚNICO MÉXICO: DD/MM/AAAA)
        # ---------------------------------------------------------
        fecha_hoy = datetime.datetime.now()
        anio_seleccionado = fecha_hoy.year
        mes_seleccionado = fecha_hoy.month

        if 'FECHA_POSTEO' in df.columns:
            df['FECHA_POSTEO'] = convertir_fecha_mexico(df['FECHA_POSTEO'])

        if 'FECHA_CAPTURA' in df.columns:
            df['FECHA_CAPTURA'] = convertir_fecha_mexico(df['FECHA_CAPTURA'])
            anio_actual = fecha_hoy.year
            mes_actual = fecha_hoy.month

            anios_disponibles = sorted(df['FECHA_CAPTURA'].dt.year.dropna().unique().astype(int).tolist(), reverse=True)

            if anios_disponibles:
                anio_predeterminado = anio_actual if anio_actual in anios_disponibles else anios_disponibles[0]
                indice_anio = anios_disponibles.index(anio_predeterminado)
                anio_seleccionado = st.sidebar.selectbox("Año de Captura", options=anios_disponibles, index=indice_anio)

                df_temp_anio = df[df['FECHA_CAPTURA'].dt.year == anio_seleccionado]
                meses_disponibles = sorted(df_temp_anio['FECHA_CAPTURA'].dt.month.dropna().unique().astype(int).tolist(), reverse=True)

                if meses_disponibles:
                    mes_predeterminado = mes_actual if (anio_seleccionado == anio_actual and mes_actual in meses_disponibles) else meses_disponibles[0]
                    indice_mes = meses_disponibles.index(mes_predeterminado)
                    mes_seleccionado = st.sidebar.selectbox("Mes de Captura", options=meses_disponibles, index=indice_mes)

                    df_filtrado = df[
                        (df['FECHA_CAPTURA'].dt.year == anio_seleccionado) &
                        (df['FECHA_CAPTURA'].dt.month == mes_seleccionado)
                    ].copy()
                else:
                    st.warning(f"No hay meses disponibles para el año {anio_seleccionado}.")
                    df_filtrado = df.copy()
            else:
                st.warning("No se encontraron fechas válidas en FECHA_CAPTURA.")
                df_filtrado = df.copy()

        elif 'MES_CAPTURA' in df.columns:
            df['MES_CAPTURA'] = convertir_fecha_mexico(df['MES_CAPTURA'])
            meses_disponibles = sorted(df['MES_CAPTURA'].dt.month.dropna().unique().astype(int).tolist(), reverse=True)

            if meses_disponibles:
                mes_actual = fecha_hoy.month
                mes_predeterminado = mes_actual if mes_actual in meses_disponibles else meses_disponibles[0]
                indice_mes = meses_disponibles.index(mes_predeterminado)
                mes_seleccionado = st.sidebar.selectbox("Mes de Captura (Número)", options=meses_disponibles, index=indice_mes)

                df_filtrado = df[df['MES_CAPTURA'].dt.month == mes_seleccionado].copy()
            else:
                st.warning("No se encontraron meses válidos en MES_CAPTURA.")
                df_filtrado = df.copy()

        else:
            st.error("No se encontró 'FECHA_CAPTURA' ni 'MES_CAPTURA'. Verifica el archivo.")
            df_filtrado = df.copy()

        # =========================================================
        # 6. VISTA CACs
        # =========================================================
        if tipo_vista == "CACs":
            if 'NOM_ESTRATEGIA' in df_filtrado.columns:
                df_filtrado['NOM_ESTRATEGIA_NORM'] = (
                    df_filtrado['NOM_ESTRATEGIA']
                    .astype(str)
                    .apply(lambda x: mapa_estrategia_canonica.get(_limpiar_clave(x), re.sub(r'\s+', ' ', x.strip())))
                )

                resumen_cacs = df_filtrado.groupby('NOM_ESTRATEGIA_NORM').size().reset_index(name='Avance Mes')

                st.header("Resultados por CAC")
                ranking_areas = []

                for area, cacs in estructura_cac_filtrada.items():
                    st.subheader(area)

                    datos_area = []
                    total_avance_mes = total_asesores = total_meta = total_instaladas = 0

                    for cac in cacs:
                        avance_fila = resumen_cacs[resumen_cacs['NOM_ESTRATEGIA_NORM'] == cac]
                        avance = avance_fila['Avance Mes'].values[0] if not avance_fila.empty else 0
                        
                        asesores, meta = obtener_asesores_y_meta(
                            cac,
                            anio_seleccionado,
                            mes_seleccionado,
                            historico_asesores,
                            catalogo_asesores_respaldo
                        )
                        porcentaje = (avance / meta * 100 if meta > 0 else 0)
                        
                        df_cac = df_filtrado[df_filtrado['NOM_ESTRATEGIA_NORM'] == cac]
                        instaladas = 0
                        if 'FECHA_POSTEO' in df_cac.columns:
                            try:
                                instaladas = len(df_cac[(df_cac['FECHA_POSTEO'].dt.year == anio_seleccionado) & (df_cac['FECHA_POSTEO'].dt.month == mes_seleccionado)])
                            except NameError:
                                instaladas = len(df_cac[df_cac['FECHA_POSTEO'].dt.month == mes_seleccionado])

                        efectividad = (instaladas / avance * 100) if avance > 0 else 0
                        datos_area.append({
                            "Area/CAC": nombres_simples.get(cac, cac),
                            "Avance Mes": avance, "Asesores": asesores, "Meta": meta,
                            "Avance": porcentaje, "Instaladas": instaladas, "Efectividad": efectividad
                        })

                        total_avance_mes += avance
                        total_asesores += asesores
                        total_meta += meta
                        total_instaladas += instaladas

                    total_porcentaje = (total_avance_mes / total_meta * 100) if total_meta > 0 else 0
                    total_efectividad = (total_instaladas / total_avance_mes * 100) if total_avance_mes > 0 else 0 

                    ranking_areas.append({"Área": area, "Cumplimiento %": total_porcentaje})

                    datos_area.insert(0, {
                        "Area/CAC": f"[-]{area} (TOTAL)",
                        "Avance Mes": total_avance_mes, "Asesores": total_asesores, "Meta": total_meta,
                        "Avance": total_porcentaje, "Instaladas": total_instaladas, "Efectividad": total_efectividad
                    })

                    df_area = pd.DataFrame(datos_area)
                    st.dataframe(
                        df_area.style.map(colorear_semaforo, subset=['Avance']),
                        width="content", hide_index=True, height=((len(df_area) + 1) * 35 + 3),
                        column_config={
                            "Avance": st.column_config.ProgressColumn("Avance", format="%.0f%%", min_value=0, max_value=100),
                            "Efectividad": st.column_config.ProgressColumn("Efectividad", format="%.0f%%", min_value=0, max_value=100)
                        }
                    )

                    # Botón de Descarga DETALLE por Área (CACs)
                    df_detalle_area = df_filtrado[df_filtrado['NOM_ESTRATEGIA_NORM'].isin(cacs)].drop(columns=['NOM_ESTRATEGIA_NORM'])
                    generar_boton_descarga(df_detalle_area, f"Detalle_{area.replace(' ', '_')}", f"btn_{area}")
                    st.markdown("---")

                st.divider()
                if ranking_areas:
                    st.subheader("📊 Ranking Global de Cumplimiento")
                    st.bar_chart(pd.DataFrame(ranking_areas).sort_values(by="Cumplimiento %", ascending=False).set_index("Área")["Cumplimiento %"])

            else:
                st.error("La columna 'NOM_ESTRATEGIA' no se encontró.")

        # =========================================================
        # 7. VISTA COPEs (FILTRADA POR SUBCANAL CAC)
        # =========================================================
        elif tipo_vista == "COPEs":
            if 'CT' in df_filtrado.columns:
                
                if 'TELCEL_SUBCANAL' in df_filtrado.columns:
                    df_copes_filtrado = df_filtrado[df_filtrado['TELCEL_SUBCANAL'].astype(str).str.strip().str.upper() == 'CAC'].copy()
                else:
                    st.warning("⚠️ No se encontró la columna 'TELCEL_SUBCANAL' para filtrar. Se mostrarán todos los subcanales.")
                    df_copes_filtrado = df_filtrado.copy()
                
                df_copes_filtrado['CT_NORM'] = df_copes_filtrado['CT'].astype(str).str.strip()
                resumen_copes = df_copes_filtrado.groupby('CT_NORM').size().reset_index(name='Venta Mes')

                st.header("Resultados por COPEs (CT) - Subcanal CAC")

                for area, copes in estructura_cope_filtrada.items():
                    st.subheader(area)

                    datos_cope_area = []
                    total_venta_area = 0
                    total_instaladas_area = 0

                    for ct in copes:
                        venta_fila = resumen_copes[resumen_copes['CT_NORM'] == ct]
                        venta = venta_fila['Venta Mes'].values[0] if not venta_fila.empty else 0

                        df_ct = df_copes_filtrado[df_copes_filtrado['CT_NORM'] == ct]
                        instaladas = 0
                        if 'FECHA_POSTEO' in df_ct.columns:
                            try:
                                instaladas = len(df_ct[(df_ct['FECHA_POSTEO'].dt.year == anio_seleccionado) & (df_ct['FECHA_POSTEO'].dt.month == mes_seleccionado)])
                            except NameError:
                                instaladas = len(df_ct[df_ct['FECHA_POSTEO'].dt.month == mes_seleccionado])

                        efectividad = (instaladas / venta * 100) if venta > 0 else 0

                        datos_cope_area.append({
                            "Etiquetas de fila": ct,
                            "Venta Mes": venta,
                            "Instaladas": instaladas,
                            "Efectividad": efectividad
                        })

                        total_venta_area += venta
                        total_instaladas_area += instaladas

                    if datos_cope_area:
                        total_efectividad_area = (total_instaladas_area / total_venta_area * 100) if total_venta_area > 0 else 0
                        
                        df_copes_area = pd.DataFrame(datos_cope_area)
                        
                        fila_total = pd.DataFrame([{
                            "Etiquetas de fila": "Total general",
                            "Venta Mes": total_venta_area,
                            "Instaladas": total_instaladas_area,
                            "Efectividad": total_efectividad_area
                        }])
                        df_copes_area = pd.concat([df_copes_area, fila_total], ignore_index=True)

                        st.dataframe(
                            df_copes_area.style.map(colorear_semaforo, subset=['Efectividad']),
                            width="content", hide_index=True, height=((len(df_copes_area) + 1) * 35 + 3),
                            column_config={
                                "Efectividad": st.column_config.ProgressColumn("Efectividad", format="%.0f%%", min_value=0, max_value=100)
                            }
                        )

                        df_detalle_cope_area = df_copes_filtrado[df_copes_filtrado['CT_NORM'].isin(copes)].drop(columns=['CT_NORM'])
                        generar_boton_descarga(
                            df_detalle_cope_area, 
                            nombre_archivo=f"Detalle_COPE_{area.replace(' ', '_')}", 
                            btn_key=f"btn_cope_{area}"
                        )
                    else:
                        st.info(f"No hay registros de COPEs (CAC) para {area}.")
                        
                    st.markdown("---")
            else:
                st.error("La columna 'CT' no se encontró en la base de datos.")

    except Exception as e:
        st.error(f"Hubo un problema al procesar el archivo. Error técnico: {e}")

else:
    st.info("Obteniendo datos de Claro Drive o en espera de subida manual...")
