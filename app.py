import os
import pandas as pd
import streamlit as st
from google import genai

st.set_page_config(page_title="Generador de Reporte Semanal", layout="wide")

DIAS_ES = {
    0: "Lunes", 1: "Martes", 2: "Miércoles", 3: "Jueves",
    4: "Viernes", 5: "Sábado", 6: "Domingo"
}
MESES_ES = {
    1: "ENE", 2: "FEB", 3: "MAR", 4: "ABR", 5: "MAY", 6: "JUN",
    7: "JUL", 8: "AGO", 9: "SEP", 10: "OCT", 11: "NOV", 12: "DIC"
}

def formatear_fecha_es(fecha):
    if pd.isna(fecha):
        return "Fecha sin definir"
    return f"{DIAS_ES[fecha.weekday()]} {fecha.day:02d} {MESES_ES[fecha.month]}"

def limpiar_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = [str(c).replace("\n", " ").strip() for c in df.columns]

    # Eliminar duplicados por ITEM si existen
    if "ITEM" in df.columns:
        df = df.dropna(subset=["ITEM"])
        df = df.drop_duplicates(subset=["ITEM"], keep="first")

    # Normalizar textos clave
    for col in ["AREA", "EVENTO", "Reporte Eventos", "Reporte SEN", "Desalojo", "Disparo", "TURNO"]:
        if col in df.columns:
            df[col] = df[col].fillna("").astype(str).str.strip().str.upper()

    for col in ["DESCRIPCIÓN", "DIAGNÓSTICO", "TRABAJOS REALIZADOS / ACCIÓN TOMADA", "Pedido de Trabajo", "CV IN"]:
        if col in df.columns:
            df[col] = df[col].fillna("").astype(str).str.strip()

    # Limpiar columnas numéricas y #TREN
    for col in ["MINUTOS", "CARRERAS"]:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0).astype(int)

    if "#TREN" in df.columns:
        df["#TREN"] = (
            df["#TREN"]
            .astype(str)
            .str.replace("#¡VALOR!", "", regex=False)
            .str.replace(".0", "", regex=False)
            .str.strip()
        )

    if "FECHA" in df.columns:
        df["FECHA_DT"] = pd.to_datetime(df["FECHA"], errors="coerce", dayfirst=True)
        df["FECHA_STR"] = df["FECHA_DT"].apply(formatear_fecha_es)

    return df

def clasificar_evento_sen(row) -> str:
    ev = row.get("EVENTO", "")
    diag = row.get("DIAGNÓSTICO", "").upper()
    desc = row.get("DESCRIPCIÓN", "").upper()
    rep_ev = row.get("Reporte Eventos", "")
    texto_total = f"{ev} {diag} {desc}"

    if "AGUJA" in texto_total or "CAMBIAVIA" in texto_total or "CAMBIAVÍA" in texto_total:
        return "Agujas sin comprobación"
    if "ATP" in ev or "FAIL DE ATP" in diag or "ATP FAIL" in texto_total:
        return "ATP Fail"
    if "F008" in texto_total:
        return "F008"
    if "BOMBARDIER" in ev or "SIN ASIGNACIÓN DE SERVICIO" in diag or "SIN NUMERO DE TREN" in texto_total:
        return "Falla de Bombardier"
    if "SEÑAL" in ev and "FUERA DE CONTROL" in texto_total:
        return "Señales fuera de control"
    if "OCUPACION" in texto_total or "OCUPACIÓN" in texto_total:
        if "PERMANENTE" in desc or rep_ev == "SI":
            return "Ocupación Permanente"
        return "Ocupación Intempestiva"
    return "Ocupación Intempestiva"

def calcular_bloque_sen(df: pd.DataFrame) -> str:
    sen_df = df[df["AREA"] == "SEÑ"].copy()
    categorias = [
        "ATP Fail",
        "F008",
        "Ocupación Intempestiva",
        "Ocupación Permanente",
        "Falla de Bombardier",
        "Agujas sin comprobación",
        "Señales fuera de control",
    ]

    if not sen_df.empty:
        sen_df["CAT_SEN"] = sen_df.apply(clasificar_evento_sen, axis=1)
    else:
        sen_df["CAT_SEN"] = []

    total_ev = len(sen_df)
    total_min = int(sen_df["MINUTOS"].sum()) if total_ev else 0
    total_car = int(sen_df["CARRERAS"].sum()) if total_ev else 0

    lineas = [
        f"EVENTOS EN SEÑALIZACION: {total_ev} eventos con una afectación de {total_min} minutos y {total_car} carreras afectadas.\n"
    ]

    for cat in categorias:
        sub = sen_df[sen_df["CAT_SEN"] == cat] if total_ev else sen_df
        c_ev = len(sub)
        c_min = int(sub["MINUTOS"].sum()) if c_ev else 0
        c_car = int(sub["CARRERAS"].sum()) if c_ev else 0
        lineas.append(f"• {cat}: {c_ev:02d} eventos; Demora: {c_min:02d} min.; Carreras afectadas: {c_car:02d}.")

    return "\n".join(lineas)

def generar_redaccion_gemini(api_key: str, semana: str, total_min: int, total_car: int, eventos_df: pd.DataFrame, disponibilidad: str) -> str:
    client = genai.Client(api_key=api_key)

    registros_texto = []
    for _, r in eventos_df.iterrows():
        registros_texto.append(
            f"- Fecha: {r['FECHA_STR']} | Área: {r['AREA']} | Tren: {r['#TREN']} | "
            f"Minutos: {r['MINUTOS']} | Carreras: {r['CARRERAS']} | OT: {r['Pedido de Trabajo']}\n"
            f"  Descripción: {r['DESCRIPCIÓN']}\n"
            f"  Diagnóstico: {r['DIAGNÓSTICO']}\n"
            f"  Trabajos realizados: {r['TRABAJOS REALIZADOS / ACCIÓN TOMADA']}"
        )

    prompt = f"""
Eres un analista del Centro de Control de Mantenimiento (CCM) de Línea 1 del Metro de Lima.
Redacta el correo semanal de eventos operacionales relevantes usando EXACTAMENTE los datos entregados.

REGLAS ESTRICTAS:
1. Encabezado exacto:
Envío la información de los eventos operacionales más relevantes de la SEM{semana}, lo que significó un impacto de {total_min} minutos de retraso y {total_car} carreras afectadas:

SEMANA_{semana}

2. Agrupa cronológicamente por día (ejemplo: "Lunes 30 NOV:", "Martes 01 DIC:").
3. Solo incluye los días que tengan al menos un evento técnico o una indisponibilidad relevante de flota (no incluyas días donde la disponibilidad estuvo completa y no hubo eventos).
4. Usa siglas oficiales de 3 letras para estaciones y patio:
   Villa El Salvador=VES, Parque Industrial=PIN, Pumacahua=PUM, Villa María=VMA, María Auxiliadora=MAU, San Juan=SJU, Atocongo=ATO, Jorge Chávez=JCH, Ayacucho=AYA, Los Cabitos=CAB, Angamos=ANG, San Borja Sur=SBS, La Cultura=CUL, Nicolás Arriola=NAR, Gamarra=GAM, Miguel Grau=MIG, El Ángel=EAN, Presbítero Maestro=PMA, Caja de Agua=CAJ, Pirámide del Sol=PSO, Los Jardines=JAR, Los Postes=POS, San Carlos=SCA, San Martín=SMA, Santa Rosa=SRO, Bayóvar=BAY, Patio Taller Villa el Salvador=PT VES.
5. Usa "T03" en lugar de "Tren N° 03", "CdV" en lugar de "circuito de vía", y "hrs." para las horas.
6. Limpia el texto: elimina "Pérdida de:", "por demoras en el trayecto", y las listas largas de números de carreras afectadas. Integra Descripción + Diagnóstico + Trabajos realizados + OT entre paréntesis al final si existe.
7. Formato de viñetas:
   - Tren: • T03: 15:50 hrs., [resumen]. Demora: 08 min.; Carreras: 01. MR: [diagnóstico y acción]. (OT)
   - Señalización / Vía: • Circuito de Vía SJ9 (Entre SJU y ATO): 11:37 hrs. [resumen]. Demora: 202 min.; Carreras: 58. SEÑ: [diagnóstico y acción]. (OT)
   - Energía / CCM: • SER_SMA / Corte de Energía 1500 Vcc: 04:23 hrs. [resumen]. Demora: 2410 min.; Carreras: 301. CCM: [diagnóstico y acción].
   - Disponibilidad (solo cuando haya indisponibilidad o restricción, omite "completo" o "NO HAY INFO"):
     • Disponibilidad AM: [detalle].
     • Disponibilidad PM: [detalle].
8. NO incluyas el bloque "EVENTOS EN SEÑALIZACION" al final (el sistema lo agregará automáticamente).

EVENTOS FILTRADOS DE LA SEMANA:
{chr(10).join(registros_texto) if registros_texto else "Ningún evento marcado para reporte."}

DISPONIBILIDAD DE FLOTA REPORTADA:
{disponibilidad if disponibilidad.strip() else "Sin observaciones de disponibilidad."}
"""

    response = client.models.generate_content(
        model="gemini-2.5-flash",
        contents=prompt,
    )
    return response.text.strip()

# --- INTERFAZ STREAMLIT ---
st.title("Generador Automático de Reporte Semanal - L1ML")

with st.sidebar:
    st.header("Configuración")
    api_key = st.text_input("Gemini API Key", type="password", value=os.getenv("GEMINI_API_KEY", ""))
    archivo = st.file_uploader("Sube el Excel de eventos (.xlsx)", type=["xlsx"])

disponibilidad_txt = st.text_area(
    "Pega aquí el resumen de Disponibilidad AM / PM de la semana:",
    height=180,
    placeholder="Ejemplo:\n04 de diciembre\nDIA: completo\nNOCHE: T42 no sale, personal MR encontró fallo grave..."
)

if archivo is not None:
    hojas = pd.ExcelFile(archivo).sheet_names
    hoja_sel = st.selectbox("Selecciona la hoja del Excel:", hojas)
    df_raw = pd.read_excel(archivo, sheet_name=hoja_sel)
    df = limpiar_dataframe(df_raw)

    # Filtrar eventos relevantes
    df_rel = df[df["Reporte Eventos"] == "SI"].sort_values(by=["FECHA_DT", "ITEM"])
    semana_num = str(int(df["#SEMANA"].dropna().mode()[0])) if "#SEMANA" in df.columns and not df["#SEMANA"].dropna().empty else "XX"
    total_min = int(df_rel["MINUTOS"].sum())
    total_car = int(df_rel["CARRERAS"].sum())

    col1, col2, col3 = st.columns(3)
    col1.metric("Semana detectada", f"SEM {semana_num}")
    col2.metric("Minutos relevantes", f"{total_min} min")
    col3.metric("Carreras afectadas", f"{total_car}")

    # Auditoría preventiva: detectar eventos técnicos con demora/desalojo marcados como NO
    posibles_omitidos = df[
        (df["Reporte Eventos"] != "SI")
        & (df["AREA"].isin(["MR", "SEÑ", "CCM", "TEL", "VYO"]))
        & ((df["MINUTOS"] >= 20) | (df["Desalojo"] == "SI") | (df["Disparo"] == "SI"))
    ]

    if not posibles_omitidos.empty:
        st.warning(
            f"Atención: Se detectaron {len(posibles_omitidos)} evento(s) técnico(s) con ≥20 min, desalojo o disparo marcados como 'NO' en 'Reporte Eventos'. Revísalos antes de generar:"
        )
        st.dataframe(
            posibles_omitidos[["ITEM", "FECHA", "AREA", "#TREN", "MINUTOS", "CARRERAS", "Desalojo", "Disparo", "DIAGNÓSTICO"]],
            use_container_width=True
        )

    with st.expander("Ver eventos incluidos (Reporte Eventos = SI)"):
        st.dataframe(df_rel[["ITEM", "FECHA", "AREA", "#TREN", "MINUTOS", "CARRERAS", "DIAGNÓSTICO"]], use_container_width=True)

    if st.button("Generar Reporte Semanal", type="primary"):
        if not api_key:
            st.error("Ingresa tu Gemini API Key en el panel izquierdo.")
        else:
            with st.spinner("Calculando indicadores y redactando correo..."):
                cuerpo = generar_redaccion_gemini(api_key, semana_num, total_min, total_car, df_rel, disponibilidad_txt)
                bloque_sen = calcular_bloque_sen(df)
                reporte_final = f"{cuerpo}\n\n{bloque_sen}"

                st.subheader("Reporte listo para copiar")
                st.text_area("Resultado:", value=reporte_final, height=550)
                st.download_button(
                    "Descargar en .txt",
                    data=reporte_final,
                    file_name=f"Reporte_SEM{semana_num}.txt",
                    mime="text/plain"
                )