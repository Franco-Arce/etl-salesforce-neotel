import streamlit as st
import pandas as pd
import io
import re
from datetime import datetime, timedelta, date

# ==========================================
# CONFIGURACIÓN Y DICCIONARIOS
# ==========================================

# DICCIONARIO DE PROGRAMAS (Excepciones específicas)
# Si el nombre está aquí, se usa este valor DIRECTAMENTE.
# Si no, se aplica la regla general (Pos -> RUTA DE APRENDIZAJE).
PROGRAM_MAPPING = {
    "POS ANALITICA DE DATOS": "RUTA DE APRENDIZAJE ANALÍTICA, TRANSFORMACIÓN DIGITAL E IA",
    "POS ANALÍTICA DE DATOS": "RUTA DE APRENDIZAJE ANALÍTICA, TRANSFORMACIÓN DIGITAL E IA",
    "POS ANALITICA": "RUTA DE APRENDIZAJE ANALÍTICA, TRANSFORMACIÓN DIGITAL E IA",
    "POS ANALÍTICA": "RUTA DE APRENDIZAJE ANALÍTICA, TRANSFORMACIÓN DIGITAL E IA",
    # Agrega más excepciones aquí si es necesario
}

# Columnas de Salida Requeridas
OUTPUT_COLUMNS = [
    "Nombre y Apellido",
    "Medio",
    "Correo electrónico (Prospecto) (Prospecto)",
    "Número de Teléfono (Prospecto) (Prospecto)",
    "UTM Campaing",
    "UTM Source",
    "Programa de Interés",
    "Fecha Insert Lead",
    "TelWhatsapp",
    "txtEstadoPrincipal",
    "LSTDETALLE"
]

# ==========================================
# FUNCIONES DE UTILIDAD
# ==========================================

def clean_phone(phone):
    """
    Limpia el número de teléfono:
    - Elimina prefijos +57, +54, o cualquier +5x (ej: 57, 54, 52...).
    - Elimina el '+' inicial si queda.
    """
    if pd.isna(phone):
        return ""
    
    phone_str = str(phone).strip()
    
    # 1. Eliminar '+' inicial si existe para facilitar chequeo
    if phone_str.startswith("+"):
        phone_str = phone_str[1:]
        
    # 2. Si empieza con 5 y un dígito (50-59) y es largo (asumimos > 8 dígitos para ser seguros), quitamos el prefijo (2 dígitos)
    # Regex: ^5\d
    # Ej: 57300... -> 300...
    # Ej: 54911... -> 911...
    if len(phone_str) > 10 and re.match(r'^5\d', phone_str):
        phone_str = phone_str[2:]
        
    return phone_str

def normalize_program(program_name):
    """
    Normaliza el nombre del programa:
    1. Convierte a mayúsculas.
    2. Reemplaza 'POS' al inicio por 'RUTA DE APRENDIZAJE'.
    3. Mantiene el resto igual.
    """
    if pd.isna(program_name):
        return "DESCONOCIDO"
    
    name = str(program_name).strip().upper()
    
    # 1. Chequear diccionario de excepciones
    if name in PROGRAM_MAPPING:
        return PROGRAM_MAPPING[name]
    
    # 2. Regla General: Reemplazar 'POS' (o 'POS ') al inicio por 'RUTA DE APRENDIZAJE '
    # Usamos regex para asegurar que sea al inicio y manejar espacios
    name = re.sub(r'^POS\s*', 'RUTA DE APRENDIZAJE ', name)
    
    return name

def load_neotel_blacklist(file):
    """Carga el archivo de Neotel y devuelve un set de emails."""
    try:
        if file.name.endswith('.csv'):
            df = pd.read_csv(file)
        else:
            # xlrd is required for .xls, openpyxl for .xlsx
            df = pd.read_excel(file)
        
        # Buscar columna de email
        email_col = None
        for col in df.columns:
            c_lower = str(col).lower()
            if "email" in c_lower or "correo" in c_lower or "emlmail" in c_lower:
                email_col = col
                break
        
        # Fallback: Si no se encuentra por nombre, usar la columna B (índice 1)
        if not email_col:
            if len(df.columns) >= 2:
                email_col = df.columns[1]
                # Se asume que es la correcta por defecto, sin warning
            else:
                st.warning("No se encontró una columna de 'email' o 'correo' y el archivo tiene menos de 2 columnas.")
                return set()
        
        if email_col:
            return set(df[email_col].astype(str).str.lower().str.strip())
        
        return set()
    except Exception as e:
        st.error(f"Error leyendo archivo Neotel: {e}")
        return set()

def smart_date_parse(series):
    """Intenta parsear fechas con dayfirst=True y False, eligiendo la mejor opción."""
    # Intento 1: DD/MM/YYYY (Común en Latam)
    dates_v1 = pd.to_datetime(series, dayfirst=True, errors='coerce').dt.date
    nat_v1 = dates_v1.isna().sum()
    
    # Intento 2: MM/DD/YYYY (Formato US)
    dates_v2 = pd.to_datetime(series, dayfirst=False, errors='coerce').dt.date
    nat_v2 = dates_v2.isna().sum()
    
    if nat_v2 < nat_v1:
        return dates_v2, "MM/DD/YYYY (US)", nat_v2
    return dates_v1, "DD/MM/YYYY (Latam)", nat_v1

def process_salesforce_data(file, target_date, blacklist_emails, header_row=17):
    """Procesa el archivo de Salesforce y genera los DataFrames de salida."""
    
    # 1. Carga
    try:
        df = pd.read_excel(file, header=header_row)
    except Exception as e:
        st.error(f"Error leyendo archivo Salesforce: {e}")
        return None, None

    # Identificar columnas duplicadas (Pandas añade .1, .2, etc.)
    # Mapeo de columnas esperadas
    # Solicitante
    col_sol_nombre = "Solicitante: Nombre"
    col_sol_apellido = "Solicitante: Apellidos"
    col_sol_email = "Solicitante: Correo electrónico"
    col_sol_tel = "Solicitante: Teléfono"
    col_sol_origen = "Solicitante: Origen del candidato"
    
    # Candidato
    col_can_nombre = "Candidato: Nombre"
    col_can_apellido = "Candidato: Apellidos"
    col_can_email = "Candidato: Correo electrónico"
    col_can_tel = "Candidato: Teléfono"
    col_can_origen = "Candidato: Origen del candidato"
    
    # Compartido
    # Según instrucción del usuario y evidencia visual: Tomar de la columna C (índice 2)
    if len(df.columns) > 2:
        col_programa = df.columns[2]
        # st.info(f"ℹ️ Usando columna C para Programa de Interés: '{col_programa}'")
    else:
        st.error("El archivo tiene menos de 3 columnas, no se puede acceder a la columna C para el Programa.")
        return None, None
    
    # Columnas duplicadas (Fuente y Fecha)
    # Buscamos las columnas que empiezan con el nombre base
    cols_fuente = [c for c in df.columns if str(c).startswith("Fuente_Solicitud")]
    cols_fecha = [c for c in df.columns if str(c).startswith("Solicitud: Fecha de creación")]

    if not cols_fuente or not cols_fecha:
        st.error("No se encontraron las columnas de 'Fuente_Solicitud' o 'Fecha de creación'. Verifique el formato del archivo.")
        return None, None

    # Asignación asumiendo orden: 1ra -> Solicitante, 2da -> Candidato
    col_sol_fuente = cols_fuente[0]
    col_can_fuente = cols_fuente[1] if len(cols_fuente) > 1 else cols_fuente[0] # Fallback
    
    col_sol_fecha = cols_fecha[0]
    col_can_fecha = cols_fecha[1] if len(cols_fecha) > 1 else cols_fecha[0] # Fallback

    # --- PROCESAMIENTO SOLICITANTES ---
    df_sol = df.copy()
    
    # Filtro de Fecha
    # Smart Parse
    df_sol[col_sol_fecha], fmt_used, nat_count = smart_date_parse(df_sol[col_sol_fecha])
    
    # Filtro de Fecha
    # Smart Parse (Silencioso)
    df_sol[col_sol_fecha], _, _ = smart_date_parse(df_sol[col_sol_fecha])
    df_sol = df_sol[df_sol[col_sol_fecha] == target_date]
    
    # Construcción DataFrame Salida
    out_sol = pd.DataFrame()
    try:
        out_sol["Nombre y Apellido"] = df_sol[col_sol_nombre].fillna('') + " " + df_sol[col_sol_apellido].fillna('')
        out_sol["Medio"] = ""
        out_sol["Correo electrónico (Prospecto) (Prospecto)"] = df_sol[col_sol_email]
        out_sol["Número de Teléfono (Prospecto) (Prospecto)"] = df_sol[col_sol_tel].apply(clean_phone)
        out_sol["UTM Campaing"] = df_sol[col_sol_origen]
        out_sol["UTM Source"] = df_sol[col_sol_fuente]
        out_sol["Programa de Interés"] = df_sol[col_programa].apply(normalize_program)
        out_sol["Fecha Insert Lead"] = datetime.now().strftime("%d-%b-%Y")
        out_sol["TelWhatsapp"] = ""
        out_sol["txtEstadoPrincipal"] = "prospecto"
        out_sol["LSTDETALLE"] = ""
    except KeyError as e:
        st.error(f"Falta una columna requerida en el archivo de Salesforce: {e}")
        return None, None

    # Mostrar registros antes de Blacklist
    if not out_sol.empty:
        with st.expander(f"📋 Solicitantes encontrados del {target_date} ({len(out_sol)}) - Antes de Blacklist", expanded=False):
            st.caption("Nota: 'Fecha Insert Lead' es la fecha de procesamiento (hoy), no la del archivo.")
            st.dataframe(out_sol)

    # Filtro Blacklist
    if blacklist_emails:
        before_count = len(out_sol)
        out_sol = out_sol[~out_sol["Correo electrónico (Prospecto) (Prospecto)"].astype(str).str.lower().isin(blacklist_emails)]
        after_count = len(out_sol)
        
        if before_count > 0 and after_count == 0:
            st.warning(f"⚠️ **Atención:** Se encontraron {before_count} registros válidos por fecha, pero TODOS fueron eliminados por estar en la Blacklist (Neotel).")
        elif before_count > after_count:
            st.info(f"ℹ️ Blacklist: Se eliminaron {before_count - after_count} registros duplicados.")

    # --- PROCESAMIENTO CANDIDATOS ---
    df_can = df.copy()
    
    # Filtro de Fecha
    df_can[col_can_fecha], _, _ = smart_date_parse(df_can[col_can_fecha])
    df_can = df_can[df_can[col_can_fecha] == target_date]
    
    # Construcción DataFrame Salida
    out_can = pd.DataFrame()
    try:
        out_can["Nombre y Apellido"] = df_can[col_can_nombre].fillna('') + " " + df_can[col_can_apellido].fillna('')
        out_can["Medio"] = ""
        out_can["Correo electrónico (Prospecto) (Prospecto)"] = df_can[col_can_email]
        out_can["Número de Teléfono (Prospecto) (Prospecto)"] = df_can[col_can_tel].apply(clean_phone)
        out_can["UTM Campaing"] = df_can[col_can_origen]
        out_can["UTM Source"] = df_can[col_can_fuente]
        out_can["Programa de Interés"] = df_can[col_programa].apply(normalize_program)
        out_can["Fecha Insert Lead"] = datetime.now().strftime("%d-%b-%Y")
        out_can["TelWhatsapp"] = ""
        out_can["txtEstadoPrincipal"] = "prospecto"
        out_can["LSTDETALLE"] = ""
    except KeyError as e:
        return None, None

    # Mostrar registros antes de Blacklist
    if not out_can.empty:
        with st.expander(f"📋 Candidatos encontrados del {target_date} ({len(out_can)}) - Antes de Blacklist", expanded=False):
            st.caption("Nota: 'Fecha Insert Lead' es la fecha de procesamiento (hoy), no la del archivo.")
            st.dataframe(out_can)

    # Filtro Blacklist
    if blacklist_emails:
        before_count = len(out_can)
        out_can = out_can[~out_can["Correo electrónico (Prospecto) (Prospecto)"].astype(str).str.lower().isin(blacklist_emails)]
        after_count = len(out_can)
        
        if before_count > 0 and after_count == 0:
            st.warning(f"⚠️ **Atención:** Se encontraron {before_count} registros de Candidatos válidos por fecha, pero TODOS fueron eliminados por estar en la Blacklist.")
        elif before_count > after_count:
            st.info(f"ℹ️ Blacklist (Candidatos): Se eliminaron {before_count - after_count} registros duplicados.")

    # --- VERIFICACIÓN DE NORMALIZACIÓN ---
    # Crear un DataFrame para verificar la normalización
    # Intentar buscar columna de ID
    col_id = next((c for c in df.columns if "id" in str(c).lower() and "solicitud" not in str(c).lower()), col_sol_email)
    
    df_verification = df[[col_id, col_programa]].copy()
    df_verification.columns = ["ID de Contacto", "Programa Original"]
    df_verification["Programa Normalizado"] = df_verification["Programa Original"].apply(normalize_program)
    
    return out_sol, out_can, df_verification

def to_excel(df):
    """Convierte DataFrame a bytes de Excel."""
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
        df.to_excel(writer, index=False, sheet_name='Sheet1')
    return output.getvalue()

# ==========================================
# INTERFAZ DE USUARIO (STREAMLIT)
# ==========================================

st.set_page_config(page_title="ETL Salesforce-Neotel", layout="wide")

st.title("🤖 ETL Conciliación Salesforce -> Neotel")
st.markdown("""
Esta herramienta procesa el reporte de Salesforce, separa Solicitantes y Candidatos, 
filtra por fecha y excluye correos ya existentes en Neotel.
""")

col1, col2 = st.columns(2)

with col1:
    st.subheader("1. Archivos de Entrada")
    sf_file = st.file_uploader("Cargar Salesforce (.xlsx)", type=["xlsx"])
    neotel_file = st.file_uploader("Cargar Neotel (Blacklist) (.xls, .csv, .xlsx)", type=["xls", "csv", "xlsx"])

with col2:
    st.subheader("2. Configuración")
    # Fecha por defecto: Ayer
    default_date = date.today() - timedelta(days=1)
    target_date = st.date_input("Seleccionar Fecha de Filtro", value=default_date)
    
    # Opción avanzada para fila de encabezado
    with st.expander("Opciones Avanzadas"):
        header_row = st.number_input("Fila de Encabezado Salesforce (0-indexed)", min_value=0, value=17, help="Fila donde comienzan los nombres de columna en el archivo de Salesforce.")
    
    st.info(f"Se filtrarán los registros con fecha: **{target_date.strftime('%d/%m/%Y')}**")

if st.button("🚀 Procesar Archivos", type="primary"):
    if sf_file is None:
        st.error("Por favor carga el archivo de Salesforce.")
    else:
        with st.spinner("Procesando datos..."):
            # 1. Cargar Blacklist
            blacklist = set()
            if neotel_file:
                blacklist = load_neotel_blacklist(neotel_file)
                st.success(f"Blacklist cargada: {len(blacklist)} correos encontrados.")
            else:
                st.warning("No se cargó archivo de Neotel. No se filtrarán duplicados.")

            # 2. Procesar Salesforce
            df_solicitantes, df_candidatos, df_verification = process_salesforce_data(sf_file, target_date, blacklist, header_row)

            if df_solicitantes is not None:
                st.divider()
                st.subheader("3. Resultados y Descarga")
                
                # --- SECCIÓN DE VERIFICACIÓN ---
                with st.expander("✅ Verificación de Normalización de Programas", expanded=True):
                    st.write("Para chequear que todo esté bien, revisa esta tabla de cambios:")
                    # Mostrar conteo de cambios
                    changes = df_verification.groupby(["Programa Original", "Programa Normalizado"]).size().reset_index(name='Cantidad')
                    st.dataframe(changes)
                    
                    # CSV para descargar
                    csv_verif = df_verification.to_csv(index=False).encode('utf-8')
                    st.download_button(
                        label="⬇️ Descargar CSV de Verificación (ID + Programa)",
                        data=csv_verif,
                        file_name="Verificacion_Programas.csv",
                        mime="text/csv"
                    )
                # -------------------------------
                
                c1, c2 = st.columns(2)
                
                # Solicitantes
                with c1:
                    st.write(f"**Solicitantes:** {len(df_solicitantes)} registros")
                    st.dataframe(df_solicitantes)
                    if not df_solicitantes.empty:
                        excel_sol = to_excel(df_solicitantes)
                        st.download_button(
                            label="⬇️ Descargar Solicitantes (.xlsx)",
                            data=excel_sol,
                            file_name="Cargar_Lote_Solicitantes.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        )
                
                # Candidatos
                with c2:
                    st.write(f"**Candidatos:** {len(df_candidatos)} registros")
                    st.dataframe(df_candidatos)
                    if not df_candidatos.empty:
                        excel_can = to_excel(df_candidatos)
                        st.download_button(
                            label="⬇️ Descargar Candidatos (.xlsx)",
                            data=excel_can,
                            file_name="Cargar_Lote_Candidatos.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        )
                
                if df_solicitantes.empty and df_candidatos.empty:
                    st.warning("No se encontraron registros finales (después de filtros).")
