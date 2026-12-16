import io
import os
import pandas as pd
import streamlit as st
from groq import Groq

st.set_page_config(page_title="Generador de Reporte Semanal - L1ML", layout="wide")

DIAS_ES = {
    0: "Lunes", 1: "Martes", 2: "Miércoles", 3: "Jueves",
    4: "Viernes", 5: "Sábado", 6: "Domingo"
}
MESES_ES = {
    1: "ENE", 2: "FEB", 3: "MAR", 4: "ABR", 5: "MAY", 6: "JUN",
    7: "JUL", 8: "AGO", 9: "SEP", 10: "OCT", 11: "NOV", 12: "DIC"
}


def obtener_secreto(clave: str, default: str = "") -> str:
    try:
        return st.secrets.get(clave, os.getenv(clave, default))
    except Exception:
        return os.getenv(clave, default)


def formatear_fecha_es(fecha):
    if pd.isna(fecha):
        return "Fecha sin definir"
    return f"{DIAS_ES[fecha.weekday()]} {fecha.day:02d} {MESES_ES[fecha.month]}"


@st.cache_data(show_spinner=False)
def obtener_hojas_excel(file_bytes: bytes) -> list:
    return pd.ExcelFile(io.BytesIO(file_bytes)).sheet_names


@st.cache_data(show_spinner=False)
def cargar_y_limpiar_hoja(file_bytes: bytes, sheet_name: str) -> pd.DataFrame:
    df = pd.read_excel(io.BytesIO(file_bytes), sheet_name=sheet_name)
    df.columns = [str(c).replace("\n", " ").strip() for c in df.columns]
    df = df.loc[:, ~df.columns.str.startswith("Unnamed:")]
    df = df.dropna(how="all")

    # Respaldo: reconstruir filas partidas si se sube un recorte con saltos de línea
    tiene_partidas = (
        "FECHA" in df.columns
        and df["FECHA"].isna().any()
        and ("ITEM" not in df.columns or df["ITEM"].isna().any())
    )
    if tiene_partidas:
        cond_principal = pd.Series(False, index=df.index)
        for c in ["FECHA", "AREA", "ITEM"]:
            if c in df.columns:
                cond_principal = cond_principal | df[c].notna()
        df["_grupo_evento"] = cond_principal.cumsum()
        df = df[df["_grupo_evento"] > 0].copy()
        cols_multilinea = [
            "DESCRIPCIÓN", "DIAGNÓSTICO", "TRABAJOS REALIZADOS / ACCIÓN TOMADA",
            "CV IN", "Pedido de Trabajo"
        ]
        agg_funcs = {
            col: (lambda s: "\n".join([str(v).strip() for v in s.dropna() if str(v).strip() != ""]))
            if col in cols_multilinea else "first"
            for col in df.columns if col != "_grupo_evento"
        }
        df = df.groupby("_grupo_evento", as_index=False).agg(agg_funcs).drop(columns=["_grupo_evento"])

    if "ITEM" not in df.columns:
        df.insert(0, "ITEM", range(1, len(df) + 1))
    else:
        df = df.dropna(subset=["ITEM"])
        df = df.drop_duplicates(subset=["ITEM"], keep="first")

    for col in ["AREA", "EVENTO", "Reporte Eventos", "Reporte SEN", "Desalojo", "Disparo", "TURNO"]:
        if col in df.columns:
            df[col] = df[col].fillna("").astype(str).str.strip().str.upper()
        else:
            df[col] = ""

    for col in ["DESCRIPCIÓN", "DIAGNÓSTICO", "TRABAJOS REALIZADOS / ACCIÓN TOMADA", "CV IN"]:
        if col in df.columns:
            df[col] = df[col].fillna("").astype(str).str.strip()
        else:
            df[col] = ""

    if "Pedido de Trabajo" in df.columns:
        df["Pedido de Trabajo"] = (
            df["Pedido de Trabajo"]
            .fillna("")
            .astype(str)
            .apply(lambda x: " / ".join([line.strip() for line in x.splitlines() if line.strip()]))
        )
    else:
        df["Pedido de Trabajo"] = ""

    for col in ["MINUTOS", "CARRERAS"]:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0).astype(int)
        else:
            df[col] = 0

    for col in ["#SEMANA", "AÑO", "Semana de Reporte"]:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce").astype("Int64")

    if "#TREN" in df.columns:
        df["#TREN"] = (
            df["#TREN"]
            .fillna("")
            .astype(str)
            .str.replace("#¡VALOR!", "", regex=False)
            .str.replace(".0", "", regex=False)
            .str.strip()
        )
    else:
        df["#TREN"] = ""

    if "FECHA" in df.columns:
        df["FECHA_DT"] = pd.to_datetime(df["FECHA"], errors="coerce", dayfirst=True)
        df["FECHA_STR"] = df["FECHA_DT"].apply(formatear_fecha_es)
    else:
        df["FECHA_DT"] = pd.NaT
        df["FECHA_STR"] = "Fecha sin definir"

    return df


def clasificar_evento_sen(row, dividir_ocupacion: bool = False) -> str:
    ev = row.get("EVENTO", "")
    diag = row.get("DIAGNÓSTICO", "").upper()
    desc = row.get("DESCRIPCIÓN", "").upper()
    rep_ev = row.get("Reporte Eventos", "")

    if ev == "AGUJAS SIN COMPROBACION":
        return "Agujas sin comprobación"
    if ev == "SEÑALES FUERA DE CONTROL":
        return "Señales fuera de control"
    if ev == "FALLA BOMBARDIER":
        return "Falla de Bombardier"
    if ev == "F008":
        return "F008"
    if ev == "ATP FAIL":
        return "ATP Fail"
    if ev == "OCUPACION CV":
        if dividir_ocupacion:
            if "PERMANENTE" in desc or rep_ev == "SI":
                return "Ocupación Permanente"
            return "Ocupación Intempestiva"
        return "Ocupación CV"

    texto_total = f"{ev} {diag} {desc}"
    if "AGUJA" in texto_total or "CAMBIAVIA" in texto_total or "CAMBIAVÍA" in texto_total:
        return "Agujas sin comprobación"
    if "FUERA DE CONTROL" in texto_total:
        return "Señales fuera de control"
    if "BOMBARDIER" in texto_total and "OCUPACI" not in texto_total:
        return "Falla de Bombardier"
    if "F008" in texto_total:
        return "F008"
    if "ATP" in texto_total and "FAIL" in texto_total:
        return "ATP Fail"
    if dividir_ocupacion and ("PERMANENTE" in desc or rep_ev == "SI"):
        return "Ocupación Permanente"
    return "Ocupación Intempestiva" if dividir_ocupacion else "Ocupación CV"


def calcular_bloque_sen(df_sem: pd.DataFrame, dividir_ocupacion: bool = False) -> str:
    sen_df = df_sem[df_sem["Reporte SEN"] == "SI"].copy()

    if dividir_ocupacion:
        categorias = [
            "ATP Fail",
            "F008",
            "Ocupación Intempestiva",
            "Ocupación Permanente",
            "Falla de Bombardier",
            "Agujas sin comprobación",
            "Señales fuera de control",
        ]
    else:
        categorias = [
            "ATP Fail",
            "F008",
            "Ocupación CV",
            "Falla de Bombardier",
            "Agujas sin comprobación",
            "Señales fuera de control",
        ]

    if not sen_df.empty:
        sen_df["CAT_SEN"] = sen_df.apply(lambda r: clasificar_evento_sen(r, dividir_ocupacion), axis=1)

    total_ev = len(sen_df)
    total_min = int(sen_df["MINUTOS"].sum()) if total_ev else 0
    total_car = int(sen_df["CARRERAS"].sum()) if total_ev else 0

    lineas = [
        f"Eventos en Señalización: {total_ev} eventos con una afectación de {total_min} minutos y {total_car} carreras afectadas.\n"
    ]

    for cat in categorias:
        sub = sen_df[sen_df["CAT_SEN"] == cat] if total_ev else sen_df
        c_ev = len(sub)
        c_min = int(sub["MINUTOS"].sum()) if c_ev else 0
        c_car = int(sub["CARRERAS"].sum()) if c_ev else 0
        lineas.append(f"• {cat}: {c_ev:02d} eventos; Demora: {c_min:02d} min.; Carreras afectadas: {c_car:02d}.")

    return "\n".join(lineas)


def generar_redaccion_groq(
    api_key: str,
    saludo: str,
    semana: str,
    total_min: int,
    total_car: int,
    eventos_df: pd.DataFrame,
    disponibilidad: str
) -> str:
    clave_limpia = api_key.strip().strip('"').strip("'")
    client = Groq(api_key=clave_limpia)

    registros_texto = []
    for _, r in eventos_df.iterrows():
        registros_texto.append(
            f"- Fecha: {r['FECHA_STR']} | Área: {r['AREA']} | Tren: {r['#TREN']} | "
            f"Evento: {r['EVENTO']} | CV: {r['CV IN']} | "
            f"Minutos: {r['MINUTOS']} | Carreras: {r['CARRERAS']} | OT: {r['Pedido de Trabajo']}\n"
            f"  Descripción: {r['DESCRIPCIÓN']}\n"
            f"  Diagnóstico: {r['DIAGNÓSTICO']}\n"
            f"  Trabajos realizados: {r['TRABAJOS REALIZADOS / ACCIÓN TOMADA']}"
        )

    prompt = f"""
Eres un analista del Centro de Control de Mantenimiento (CCM) de Línea 1 del Metro de Lima.
Redacta el cuerpo del correo semanal de eventos operacionales relevantes usando EXACTAMENTE los datos y cifras entregados.

EJEMPLOS REALES DE REFERENCIA (APRENDE ESTE ESTILO EXACTO):

--- EJEMPLO 1 (Material Rodante - Tren) ---
Entrada:
Fecha: Sábado 17 OCT | Área: MR | Tren: 5 | Minutos: 13 | Carreras: 1 | OT: GYMF1969142
Descripción: Tren N° 05, Carrera 1242, llegó con 13 minutos de atraso a la estación Bayóvar. Pérdida de: 05 Minutos, siendo las 15:01 h, detenido en la estación Parque Industrial por indicación de JR abierto y avería de circuito de alta tensión no reseteable en el panel de señales de la motriz 017. En coordinación con el Técnico de Material Rodante se realizó reset de los interruptores 1ST11 y 1ST22, logrando superar la falla. 09 Minutos, por demoras en el trayecto.
Diagnóstico: Tren 05, detenido en la estacion Parque Indusrial por indicación de Jr abierto y ACAT en al motriz afectada 021, debido a un error temporal en la configuracion de Traccion y Freno.
Trabajos realizados: El tecnico realizo reset de termicos 1ST11 y 1ST22 superando el evento, tren continuo con su recorrido.

Salida esperada:
• T05: 15:01 hrs., detenido en la estación PIN por indicación de JR abierto y avería de circuito de alta tensión no reseteable en el panel de señales de la motriz 017. En coordinación con el Técnico de MR se realizó reset de los interruptores 1ST11 y 1ST22, logrando superar la falla. Demora: 13 min.; Carreras: 01. MR: Debido a un error temporal en la configuración de Tracción y Freno. El técnico realizó reset de térmicos 1ST11 y 1ST22 superando el evento, tren continuó con su recorrido. (GYMF1969142)

--- EJEMPLO 2 (Señalización - Circuito de Vía / Agujas / Señales) ---
Entrada:
Fecha: Sábado 17 OCT | Área: SEÑ | Evento: OCUPACION CV | CV: PS4 | Minutos: 14 | Carreras: 13 | OT:
Descripción: Siendo las 13:27 h, se produce la ocupación del circuito de vía PS4 de la estación Pirámide del Sol. El Operador del PCO realizó reset mediante comando del Sistema Bombardier, sin éxito. Seguido, activó el Call On dando la opción de M+25 ubicado sobre el circuito de vía PS2. Se procedió a tomar el M+25 normalizando sobre el circuito de vía PS6. Ocasionando demora a las siguientes carreras: 1182, 1184... Para el paso del Tren N° 33, Carrera 1194, cuando se activó el Call On, presentó Fail de ATP en el MMI de la motriz 209 cuando se encontraba ubicado en el circuito de vía PS4. El Operador del PCO autorizó al Conductor a realizar reset de ATP, logrando superar la falla. Siendo las 14:10 Hrs. El circuito PS4 normaliza por sí solo.
Diagnóstico: SEÑALIZACION: Ocupación de Circuito de Vía PS4
Trabajos realizados: SEÑALIZACION: Se realizó inspección de equipamiento encontrando su funcionamiento con normalidad.

Salida esperada:
• Circuito de Vía PS4 (Entre CAA y PIR): 13:27 hrs. Ocupación CdV PS4. Se produce la ocupación del circuito de vía PS4 de la estación PIR. El Operador del PCO realizó reset mediante comando del Sistema Bombardier, sin éxito. Seguido, activó el Call On dando la opción de M+25 ubicado sobre el circuito de vía PS2. Se procedió a tomar el M+25 normalizando sobre el circuito de vía PS6. Para el paso del Tren N° 33, Carrera 1194, cuando se activó el Call On, presentó Fail de ATP en el MMI de la motriz 209 cuando se encontraba ubicado en el circuito de vía PS4. El Operador del PCO autorizó al Conductor a realizar reset de ATP, logrando superar la falla. Siendo las 14:10 hrs. El circuito PS4 normaliza por sí solo. Demora: 14 min.; Carreras: 13. SEÑ: Ocupación CdV PS4. Intervención durante operación: Se realizó inspección de equipamiento encontrando su funcionamiento con normalidad.

--- EJEMPLO 3 (Energía / CCM) ---
Entrada:
Fecha: Martes 27 OCT | Área: CCM | Minutos: 27 | Carreras: 3 | OT: AL3 SER05 VMA GYMF1972089 / AL1 SER08 ATO GYMF1972088
Descripción: Siendo las 19:33 h, El Supervisor del CCM reportó que se produjo un disparo con bloqueo en los alimentadores AL1 de Atocongo y AL3 de Villa María...
Diagnóstico: A las 19:32:45 de acuerdo con el registro en el sistema VICOS RSC, se visualiza la apertura sin recierre...
Trabajos realizados: Inmediatamente detectado que no cerraron los Interruptores...

Salida esperada:
• AL1 SER08 ATO & AL3 SER05 VMA: Siendo las 19:33 hrs., El Supervisor del CCM reportó que se produjo un disparo con bloqueo en los alimentadores AL1 de ATO y AL3 de VMA... Demora: 27 min.; Carreras: 03. CCM: De acuerdo con el registro en el sistema VICOS RSC... (AL3 SER05 VMA GYMF1972089 / AL1 SER08 ATO GYMF1972088)

--- EJEMPLO 4 (Disponibilidad AM / PM) ---
• Disponibilidad AM: Debido a falla de torno fosa que ocasiona el atrapamiento del tren en torno fosa, T31 no ingresa a servicio. A consecuencia, la hora punta inicia con 39 TRENES. TREN31 queda indisponible durante toda la hora punta AM.
• Disponibilidad PM: Debido a que continúa el atrapamiento del tren en torno fosa, T31 no ingresa a servicio. A consecuencia, la hora punta inicia con 39 TRENES. TREN31 retorna al servicio a las 18:24 hrs completando los 40 TRENES.

REGLAS ESTRICTAS PARA ESTA GENERACIÓN:
1. Inicia EXACTAMENTE con:
{saludo}

Envío la información de los eventos operacionales más relevantes de la SEM{semana}, lo que significó un impacto de {total_min} minutos de retraso y {total_car} carreras afectadas:

SEMANA_{semana}

2. Agrupa cronológicamente por día (ejemplo: "Lunes 30 NOV:", "Martes 01 DIC:").
3. Solo incluye días que tengan al menos un evento técnico o una indisponibilidad de flota (omite días donde la disponibilidad estuvo completa o sin info y no hubo eventos).
4. Usa SIEMPRE estas siglas oficiales de 3 letras para estaciones y patio:
   Villa El Salvador=VES, Parque Industrial=PIN, Pumacahua=PUM, Villa María=VMA, María Auxiliadora=MAU, San Juan=SJN, Atocongo=ATO, Jorge Chávez=JCH, Ayacucho=AYA, Los Cabitos=CAB, Angamos=ANG, San Borja Sur=SBS, La Cultura=CUL, Nicolás Arriola=NAR, Gamarra=GAM, Miguel Grau=MIG, El Ángel=ELA, Presbítero Maestro=PRE, Caja de Agua=CAA, Pirámide del Sol=PIR, Los Jardines=JAR, Los Postes=POS, San Carlos=SCA, San Martín=SMA, Santa Rosa=SRO, Bayóvar=BAY, Patio Taller Villa el Salvador=PT VES.
5. Usa "T03" en lugar de "Tren N° 03", "MR" en lugar de "Material Rodante", "CdV" en lugar de "circuito de vía", y "hrs." para horas.
6. Limpia el texto: quita "Pérdida de:", "por demoras en el trayecto", y las listas extensas de números de carreras afectadas. Une Descripción + Diagnóstico + Trabajos realizados + (OT) al final si existe.
7. NO incluyas "Eventos en Señalización" ni "Notas:" al final (el programa los agregará automáticamente).
8. Entrega ÚNICAMENTE el texto final del correo, sin comentarios introductorios ni bloques de código markdown.

EVENTOS DE LA SEMANA ({semana}):
{chr(10).join(registros_texto) if registros_texto else "Ningún evento marcado para reporte."}

DISPONIBILIDAD DE FLOTA REPORTADA:
{disponibilidad if disponibilidad.strip() else "Sin observaciones de disponibilidad."}
"""

    try:
        # Detectar automáticamente los modelos de texto activos en tu cuenta de Groq
        modelos_api = [m.id for m in client.models.list().data]
        excluir = ("whisper", "tts", "guard", "playai", "embed", "moderation", "audio")
        modelos_texto = [m for m in modelos_api if not any(x in m.lower() for x in excluir)]

        if not modelos_texto:
            raise RuntimeError(f"No se encontraron modelos de texto activos. Disponibles: {modelos_api}")

        # Priorizar modelos grandes de Llama / Qwen / GPT-OSS si existen; si no, usar el primero disponible
        preferencias = ("llama-4", "llama-3.3", "llama-3.1-70b", "qwen", "gpt-oss", "llama-3.1-8b")
        modelo_elegido = next(
            (m for pref in preferencias for m in modelos_texto if pref in m.lower()),
            modelos_texto[0]
        )

        chat_completion = client.chat.completions.create(
            messages=[
                {
                    "role": "system",
                    "content": "Eres un especialista en reportes operacionales ferroviarios de Línea 1 del Metro de Lima. Respondes únicamente con el texto del correo solicitado."
                },
                {
                    "role": "user",
                    "content": prompt
                }
            ],
            model=modelo_elegido,
            temperature=0.1,
        )
        return chat_completion.choices[0].message.content.strip()
    except Exception as e:
        raise RuntimeError(f"Error de API Groq: {e}")

# --- INTERFAZ STREAMLIT ---
st.title("Generador Automático de Reporte Semanal - L1ML")

api_key = obtener_secreto("GROQ_API_KEY") or obtener_secreto("GEMINI_API_KEY")
password_app = obtener_secreto("APP_PASSWORD", "L1ML")

with st.sidebar:
    st.header("Acceso y Configuración")
    clave_ingresada = st.text_input("Contraseña del equipo:", type="password")
    if clave_ingresada != password_app:
        st.info("Ingresa la contraseña compartida para habilitar la herramienta.")
        st.stop()
    st.success("Acceso autorizado")

    saludo_sel = st.selectbox(
        "Saludo inicial:",
        ["Buenas tardes estimados, un gusto saludarlos,", "Buenos días estimados, un gusto saludarlos,"]
    )
    formato_sen = st.radio(
        "Desglose de Ocupación CV en Señalización:",
        ["Unificado (Ocupación CV - formato SEM42/43/44 y Tabla)", "Separado (Intempestiva / Permanente - formato SEM48)"]
    )
    dividir_oc = formato_sen.startswith("Separado")

    archivo = st.file_uploader("Sube el Excel maestro de eventos (.xlsx)", type=["xlsx"])

disponibilidad_txt = st.text_area(
    "Pega aquí el resumen de Disponibilidad AM / PM de la semana:",
    height=170,
    placeholder="Ejemplo:\n04 de diciembre\nDIA: completo\nNOCHE: T42 no sale, personal MR encontró fallo grave en el tren, conector eléctrico roto"
)

if archivo is not None:
    file_bytes = archivo.getvalue()
    hojas = obtener_hojas_excel(file_bytes)

    idx_default = hojas.index("EVENTOS P.15 SEÑ") if "EVENTOS P.15 SEÑ" in hojas else 0

    col_h, col_a, col_s = st.columns([2, 1, 2])
    with col_h:
        hoja_sel = st.selectbox("Hoja del Excel:", hojas, index=idx_default)

    with st.spinner(f"Cargando hoja '{hoja_sel}'..."):
        df_full = cargar_y_limpiar_hoja(file_bytes, hoja_sel)

    anios_disp = sorted(df_full["AÑO"].dropna().unique().tolist(), reverse=True) if "AÑO" in df_full.columns else []
    with col_a:
        anio_sel = st.selectbox("Año:", anios_disp) if anios_disp else None

    df_anio = df_full[df_full["AÑO"] == anio_sel] if anio_sel is not None else df_full

    semanas_disp = sorted(df_anio["#SEMANA"].dropna().unique().tolist(), reverse=True) if "#SEMANA" in df_anio.columns else []
    if not semanas_disp:
        st.error("No se encontró la columna '#SEMANA' (Columna M) con datos válidos en esta hoja.")
        st.stop()

    etiquetas_sem = {}
    for sem in semanas_disp:
        fechas_s = df_anio.loc[df_anio["#SEMANA"] == sem, "FECHA_DT"].dropna()
        if not fechas_s.empty:
            rango = f"{fechas_s.min().strftime('%d/%m/%Y')} - {fechas_s.max().strftime('%d/%m/%Y')}"
            etiquetas_sem[sem] = f"Semana {int(sem)} ({rango})"
        else:
            etiquetas_sem[sem] = f"Semana {int(sem)}"

    with col_s:
        semana_sel = st.selectbox(
            "Semana a reportar (Columna M - #SEMANA):",
            options=semanas_disp,
            format_func=lambda x: etiquetas_sem[x]
        )

    df_sem = df_anio[df_anio["#SEMANA"] == semana_sel].copy()
    semana_num = str(int(semana_sel))

    df_rel = df_sem[df_sem["Reporte Eventos"] == "SI"].sort_values(by=["FECHA_DT", "ITEM"])
    df_sen = df_sem[df_sem["Reporte SEN"] == "SI"]

    total_min = int(df_rel["MINUTOS"].sum())
    total_car = int(df_rel["CARRERAS"].sum())

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Semana seleccionada", f"SEM {semana_num}")
    c2.metric("Eventos relevantes (SI)", f"{len(df_rel)}")
    c3.metric("Minutos relevantes", f"{total_min} min")
    c4.metric("Carreras afectadas", f"{total_car}")

    posibles_omitidos = df_sem[
        (df_sem["Reporte Eventos"] != "SI")
        & (df_sem["AREA"].isin(["MR", "SEÑ", "CCM", "TEL", "VYO"]))
        & ((df_sem["MINUTOS"] >= 20) | (df_sem["Desalojo"] == "SI") | (df_sem["Disparo"] == "SI"))
    ]

    if not posibles_omitidos.empty:
        st.warning(
            f"Atención: En la SEM {semana_num} hay {len(posibles_omitidos)} evento(s) técnico(s) con ≥20 min, desalojo o disparo marcados como 'NO' en 'Reporte Eventos'. Revísalos antes de generar:"
        )
        st.dataframe(
            posibles_omitidos[["ITEM", "FECHA", "AREA", "#TREN", "EVENTO", "MINUTOS", "CARRERAS", "Desalojo", "Disparo", "DIAGNÓSTICO"]],
            use_container_width=True
        )

    with st.expander(f"Ver eventos incluidos en el correo ({len(df_rel)} registros con Reporte Eventos = SI)"):
        st.dataframe(
            df_rel[["ITEM", "FECHA", "AREA", "#TREN", "EVENTO", "MINUTOS", "CARRERAS", "Pedido de Trabajo", "DIAGNÓSTICO"]],
            use_container_width=True
        )

    bloque_sen_preview = calcular_bloque_sen(df_sem, dividir_ocupacion=dividir_oc)
    with st.expander(f"Vista previa de Señalización ({len(df_sen)} registros con Reporte SEN = SI)"):
        st.code(bloque_sen_preview, language="text")

    if st.button("Generar Reporte Semanal", type="primary"):
        if not api_key:
            st.error("Falta configurar GROQ_API_KEY en los Secrets de Streamlit.")
        else:
            with st.spinner("Redactando correo semanal..."):
                try:
                    cuerpo = generar_redaccion_groq(
                        api_key, saludo_sel, semana_num, total_min, total_car, df_rel, disponibilidad_txt
                    )
                    nota_cierre = (
                        "Notas:\n"
                        "Se consideran los eventos comprendidos de lunes a domingo con la finalidad de estar alineados a la información que presenta el PCO.\n\n"
                        "Saludos,"
                    )
                    reporte_final = f"{cuerpo}\n\n{bloque_sen_preview}\n\n{nota_cierre}"

                    st.subheader(f"Reporte SEM {semana_num} listo para copiar")
                    st.text_area("Resultado:", value=reporte_final, height=580)
                    st.download_button(
                        "Descargar en .txt",
                        data=reporte_final,
                        file_name=f"Reporte_SEM{semana_num}_{anio_sel or '2026'}.txt",
                        mime="text/plain"
                    )
                except Exception as e:
                    st.error(str(e))
