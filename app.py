import io
import os
import re
import time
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


def normalizar_binario(serie: pd.Series) -> pd.Series:
    """Convierte 1/0 (o SI/NO) a enteros 1 y 0."""
    s = (
        serie.fillna(0)
        .astype(str)
        .str.strip()
        .str.upper()
        .replace({"SI": "1", "SÍ": "1", "TRUE": "1", "NO": "0", "FALSE": "0", "NAN": "0", "NONE": "0", "": "0"})
    )
    return pd.to_numeric(s, errors="coerce").fillna(0).astype(int)


@st.cache_data(show_spinner=False)
def obtener_hojas_excel(file_bytes: bytes) -> list:
    return pd.ExcelFile(io.BytesIO(file_bytes)).sheet_names


@st.cache_data(show_spinner=False)
def cargar_p15(file_bytes: bytes, sheet_name: str) -> pd.DataFrame:
    # Detectar automáticamente en qué fila están los encabezados (fila 2 en Nuevo Reporte P15)
    preview = pd.read_excel(io.BytesIO(file_bytes), sheet_name=sheet_name, header=None, nrows=6)
    header_row = 0
    for idx in range(len(preview)):
        vals = [str(v).strip() for v in preview.iloc[idx].tolist()]
        if "Reporte P15" in vals or "N° Reporte" in vals:
            header_row = idx
            break

    df = pd.read_excel(io.BytesIO(file_bytes), sheet_name=sheet_name, header=header_row)
    df.columns = [str(c).replace("\n", " ").strip() for c in df.columns]
    df = df.loc[:, ~df.columns.str.startswith("Unnamed:")]
    df = df.dropna(how="all")

    # Filtrar filas reales (evita las filas vacías que Excel evalúa como Año = 1900)
    df["Fecha_DT"] = pd.to_datetime(df["Fecha"], errors="coerce") if "Fecha" in df.columns else pd.NaT
    df["Año"] = pd.to_numeric(df.get("Año"), errors="coerce").astype("Int64")
    df["Semana"] = pd.to_numeric(df.get("Semana"), errors="coerce").astype("Int64")
    df = df[df["Fecha_DT"].notna() & (df["Año"] > 1900)].copy()

    # Identificador correlativo para ordenamiento estable
    if "N° Reporte" in df.columns:
        df["N° Reporte"] = pd.to_numeric(df["N° Reporte"], errors="coerce").fillna(0).astype(int)
    else:
        df["N° Reporte"] = range(1, len(df) + 1)

    # Normalizar banderas 1 / 0
    for col in ["Desalojo", "Disparo", "JR Abierto", ">= 10 Carreras", "Correo", "Eventos", "Señalización"]:
        if col in df.columns:
            df[col] = normalizar_binario(df[col])
        else:
            df[col] = 0

    # Normalizar numéricos
    for col in ["Minutos", "Total Carreras"]:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0).astype(int)
        else:
            df[col] = 0

    # Normalizar textos
    for col in ["Reporte P15", "Diagnóstico", "Acción", "Area", "Tren", "CdV", "AG", "Evento", "Resumen"]:
        if col in df.columns:
            df[col] = df[col].fillna("").astype(str).str.strip()
        else:
            df[col] = ""

    df["Area"] = df["Area"].str.upper()

    if "Pedido de Trabajo" in df.columns:
        df["Pedido de Trabajo"] = (
            df["Pedido de Trabajo"]
            .fillna("")
            .astype(str)
            .apply(lambda x: " / ".join([line.strip() for line in x.splitlines() if line.strip()]))
        )
    else:
        df["Pedido de Trabajo"] = ""

    df["Fecha_STR"] = df["Fecha_DT"].apply(formatear_fecha_es)
    return df


@st.cache_data(show_spinner=False)
def cargar_disponibilidad(file_bytes: bytes) -> pd.DataFrame:
    hojas = obtener_hojas_excel(file_bytes)
    if "Disponibilidad" not in hojas:
        return pd.DataFrame()

    preview = pd.read_excel(io.BytesIO(file_bytes), sheet_name="Disponibilidad", header=None, nrows=6)
    header_row = 0
    for idx in range(len(preview)):
        vals = [str(v).strip() for v in preview.iloc[idx].tolist()]
        if "Periodo" in vals or "Resumen" in vals:
            header_row = idx
            break

    df = pd.read_excel(io.BytesIO(file_bytes), sheet_name="Disponibilidad", header=header_row)
    df.columns = [str(c).replace("\n", " ").strip() for c in df.columns]
    df = df.loc[:, ~df.columns.str.startswith("Unnamed:")]
    df = df.dropna(how="all")

    if "Fecha" not in df.columns:
        return pd.DataFrame()

    df["Fecha_DT"] = pd.to_datetime(df["Fecha"], errors="coerce")
    df["Año"] = pd.to_numeric(df.get("Año"), errors="coerce").astype("Int64")
    df["Semana"] = pd.to_numeric(df.get("Semana"), errors="coerce").astype("Int64")
    df = df[df["Fecha_DT"].notna() & (df["Año"] > 1900)].copy()

    for col in ["Periodo", "Area", "Tren", "Resumen"]:
        if col in df.columns:
            df[col] = df[col].fillna("").astype(str).str.strip()
        else:
            df[col] = ""

    df["Periodo"] = df["Periodo"].str.upper()
    df["Fecha_STR"] = df["Fecha_DT"].apply(formatear_fecha_es)
    return df


def clasificar_evento_sen(row, dividir_ocupacion: bool = True) -> str:
    ev = str(row.get("Evento", "")).strip().upper()
    diag = str(row.get("Diagnóstico", "")).upper()
    desc = str(row.get("Reporte P15", "")).upper()
    es_ev = int(row.get("Eventos", 0))

    if "AGUJA" in ev or "CAMBIAV" in ev:
        return "Agujas sin comprobación"
    if "FUERA DE CONTROL" in ev or "ENCLAVAMIENTO" in ev:
        return "Señales fuera de control"
    if "BOMBARDIER" in ev or "ATS" in ev or "SAI" in ev:
        return "Falla de Bombardier"
    if "F008" in ev:
        return "F008"
    if "ATP" in ev:
        return "ATP Fail"
    if "PERMANENTE" in ev:
        return "Ocupación Permanente" if dividir_ocupacion else "Ocupación CV"
    if "INTEMPESTIVA" in ev or "OCUPACI" in ev:
        return "Ocupación Intempestiva" if dividir_ocupacion else "Ocupación CV"

    # Respaldo si Evento viniera vacío
    texto = f"{diag} {desc}"
    if "AGUJA" in texto or "CAMBIAV" in texto:
        return "Agujas sin comprobación"
    if "FUERA DE CONTROL" in texto:
        return "Señales fuera de control"
    if "F008" in texto:
        return "F008"
    if "ATP" in texto and "FAIL" in texto:
        return "ATP Fail"
    if dividir_ocupacion and ("PERMANENTE" in desc or es_ev == 1):
        return "Ocupación Permanente"
    return "Ocupación Intempestiva" if dividir_ocupacion else "Ocupación CV"


def calcular_bloque_sen(df_sem: pd.DataFrame, dividir_ocupacion: bool = True) -> str:
    sen_df = df_sem[df_sem["Señalización"] == 1].copy()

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
    total_min = int(sen_df["Minutos"].sum()) if total_ev else 0
    total_car = int(sen_df["Total Carreras"].sum()) if total_ev else 0

    lineas = [
        f"Eventos en Señalización: {total_ev} eventos con una afectación de {total_min} minutos y {total_car} carreras afectadas.\n"
    ]

    for cat in categorias:
        sub = sen_df[sen_df["CAT_SEN"] == cat] if total_ev else sen_df
        c_ev = len(sub)
        c_min = int(sub["Minutos"].sum()) if c_ev else 0
        c_car = int(sub["Total Carreras"].sum()) if c_ev else 0
        lineas.append(f"• {cat}: {c_ev:02d} eventos; Demora: {c_min:02d} min.; Carreras afectadas: {c_car:02d}.")

    return "\n".join(lineas)


def limpiar_solo_lista_carreras(texto: str) -> str:
    if not texto:
        return ""
    texto = re.sub(
        r"(?is)(Ocasionando\s+(?:demoras?\s+a\s+las?\s+siguientes?\s+carreras?|las?\s+siguientes?\s+carreras?\s+canceladas?)|Consecuencias?)\s*[:\-]\s*[\dA-Za-z,\sy\.]+",
        "",
        texto,
    )
    return texto.strip()


def seleccionar_modelo_groq(client: Groq) -> str:
    modelos_api = [m.id for m in client.models.list().data]
    excluir = ("whisper", "tts", "guard", "playai", "embed", "moderation", "audio")
    modelos_texto = [m for m in modelos_api if not any(x in m.lower() for x in excluir)]
    if not modelos_texto:
        raise RuntimeError(f"No se encontraron modelos de texto activos. Disponibles: {modelos_api}")

    preferencias = ("llama-4", "llama-3.3", "llama-3.1-70b", "qwen", "gpt-oss", "llama-3.1-8b")
    return next(
        (m for pref in preferencias for m in modelos_texto if pref in m.lower()),
        modelos_texto[0]
    )


def llamar_groq_con_reintento(client: Groq, modelo: str, prompt: str, max_reintentos: int = 3) -> str:
    for intento in range(max_reintentos):
        try:
            chat_completion = client.chat.completions.create(
                messages=[
                    {
                        "role": "system",
                        "content": "Eres un analista del CCM de Línea 1 del Metro de Lima. Respondes ÚNICAMENTE con el bloque redactado del día solicitado, sin saludos ni comentarios extra."
                    },
                    {"role": "user", "content": prompt}
                ],
                model=modelo,
                temperature=0.1,
            )
            return chat_completion.choices[0].message.content.strip()
        except Exception as e:
            msg = str(e)
            if ("429" in msg or "rate_limit" in msg) and intento < max_reintentos - 1:
                time.sleep(20)
                continue
            raise RuntimeError(f"Error de API Groq: {e}")


def generar_reporte_por_dias(
    api_key: str,
    saludo: str,
    semana: str,
    total_min: int,
    total_car: int,
    eventos_df: pd.DataFrame,
    disp_df: pd.DataFrame,
    disp_extra: str,
    usar_resumen_existente: bool = False
) -> str:
    encabezado = (
        f"{saludo}\n\n"
        f"Envío la información de los eventos operacionales más relevantes de la SEM{semana}, "
        f"lo que significó un impacto de {total_min} minutos de retraso y {total_car} carreras afectadas:\n\n"
        f"SEMANA_{semana}"
    )

    # Reunir todos los días que tengan eventos (Eventos==1) o registros en Disponibilidad
    fechas_ev = eventos_df[["Fecha_DT", "Fecha_STR"]] if not eventos_df.empty else pd.DataFrame(columns=["Fecha_DT", "Fecha_STR"])
    fechas_dp = disp_df[["Fecha_DT", "Fecha_STR"]] if not disp_df.empty else pd.DataFrame(columns=["Fecha_DT", "Fecha_STR"])

    dias_unicos = (
        pd.concat([fechas_ev, fechas_dp], ignore_index=True)
        .drop_duplicates(subset=["Fecha_STR"])
        .sort_values(by="Fecha_DT")
        .to_dict("records")
    )

    if not dias_unicos:
        return encabezado

    client = None
    modelo = None
    bloques_dias = []
    barra = st.progress(0, text="Generando reporte día por día...")
    total_pasos = len(dias_unicos)

    for idx, dia_info in enumerate(dias_unicos):
        fecha_str = dia_info["Fecha_STR"]
        barra.progress(idx / total_pasos, text=f"Procesando {fecha_str} ({idx + 1}/{total_pasos})...")

        sub_ev = eventos_df[eventos_df["Fecha_STR"] == fecha_str]
        sub_dp = disp_df[disp_df["Fecha_STR"] == fecha_str] if not disp_df.empty else pd.DataFrame()

        # Caso 1: Día que solo tiene Disponibilidad (sin eventos en P15) -> no gasta tokens
        if sub_ev.empty and not sub_dp.empty:
            vinetas = [f"• {r['Resumen']}" for _, r in sub_dp.iterrows() if r["Resumen"]]
            if vinetas:
                bloques_dias.append(f"{fecha_str}:\n" + "\n".join(vinetas))
            continue

        # Caso 2: Si el usuario activó reutilizar la columna Resumen y todos los eventos del día ya la tienen
        if usar_resumen_existente and not sub_ev.empty and (sub_ev["Resumen"] != "").all():
            vinetas = []
            for _, r in sub_dp[sub_dp["Periodo"] == "AM"].iterrows() if not sub_dp.empty else []:
                if r["Resumen"]:
                    vinetas.append(f"• {r['Resumen']}")
            for _, r in sub_ev.iterrows():
                vinetas.append(f"• {r['Resumen']}")
            for _, r in sub_dp[sub_dp["Periodo"] != "AM"].iterrows() if not sub_dp.empty else []:
                if r["Resumen"]:
                    vinetas.append(f"• {r['Resumen']}")
            bloques_dias.append(f"{fecha_str}:\n" + "\n".join(vinetas))
            continue

        # Caso 3: Redacción con Groq para el día completo (sin recortar texto)
        if client is None:
            clave_limpia = api_key.strip().strip('"').strip("'")
            client = Groq(api_key=clave_limpia)
            modelo = seleccionar_modelo_groq(client)

        registros_dia = []
        for _, r in sub_ev.iterrows():
            registros_dia.append(
                f"- Área: {r['Area']} | Tren: {r['Tren']} | Evento: {r['Evento']} | CdV: {r['CdV']} | AG: {r['AG']} | "
                f"Minutos: {r['Minutos']} | Carreras: {r['Total Carreras']} | OT: {r['Pedido de Trabajo']}\n"
                f"  Descripción completa: {limpiar_solo_lista_carreras(r['Reporte P15'])}\n"
                f"  Diagnóstico completo: {r['Diagnóstico']}\n"
                f"  Acción / Trabajos: {r['Acción']}"
            )

        disp_hoja_txt = "\n".join(
            [f"- [{r['Periodo']}] {r['Resumen']}" for _, r in sub_dp.iterrows() if r["Resumen"]]
        ) if not sub_dp.empty else ""

        prompt_dia = f"""
Redacta ÚNICAMENTE el bloque correspondiente al día "{fecha_str}:" usando EXACTAMENTE los datos completos entregados.

EJEMPLOS REALES DE FORMATO:
• T05: 15:01 hrs., detenido en la estación PIN por indicación de JR abierto y avería de circuito de alta tensión no reseteable en el panel de señales de la motriz 017. En coordinación con el Técnico de MR se realizó reset de los interruptores 1ST11 y 1ST22, logrando superar la falla. Demora: 13 min.; Carreras: 01. MR: Debido a un error temporal en la configuración de Tracción y Freno. El técnico realizó reset de térmicos 1ST11 y 1ST22 superando el evento, tren continuó con su recorrido. (GYMF1969142)
• Circuito de Vía PS4 (Entre CAA y PIR): 13:27 hrs. Ocupación CdV PS4. Se produce la ocupación del circuito de vía PS4 de la estación PIR. El Operador del PCO realizó reset mediante comando del Sistema Bombardier, sin éxito. Seguido, activó el Call On dando la opción de M+25 ubicado sobre el circuito de vía PS2. Se procedió a tomar el M+25 normalizando sobre el circuito de vía PS6. Siendo las 14:10 hrs. el circuito PS4 normaliza por sí solo. Demora: 14 min.; Carreras: 13. SEÑ: Ocupación CdV PS4. Intervención durante operación: Se realizó inspección de equipamiento encontrando su funcionamiento con normalidad.
• AL1 SER08 ATO & AL3 SER05 VMA: Siendo las 19:33 hrs., el Supervisor del CCM reportó un disparo con bloqueo en los alimentadores AL1 de ATO y AL3 de VMA. A las 19:36 hrs. se restableció la energía. Demora: 27 min.; Carreras: 03. CCM: De acuerdo con el registro en VICOS RSC, se visualiza apertura sin recierre... (AL3 SER05 VMA GYMF1972089 / AL1 SER08 ATO GYMF1972088)
• Disponibilidad AM: Debido a falla técnica T27 no ingresa a servicio. A consecuencia, la hora punta inicia con 39 TRENES. TREN27 queda indisponible durante toda la hora punta AM.

REGLAS ESTRICTAS:
1. Empieza EXACTAMENTE con la línea: {fecha_str}:
2. Usa SIEMPRE estas siglas de 3 letras: VES, PIN, PUM, VMA, MAU, SJN, ATO, JCH, AYA, CAB, ANG, SBS, CUL, NAR, GAM, MIG, ELA, PRE, CAA, PIR, JAR, POS, SCA, SMA, SRO, BAY, PT VES.
3. Usa "T03" (no "Tren N° 03"), "MR", "CdV", "hrs." y "(OT)" al final si existe.
4. Si hay registros de Disponibilidad para este día ({fecha_str}), inclúyelos como viñetas ("• Disponibilidad AM/PM: ...") en orden cronológico.
5. NO pongas saludo, ni totales semanales, ni "Eventos en Señalización", ni "Notas:".

EVENTOS DEL DÍA {fecha_str}:
{chr(10).join(registros_dia)}

DISPONIBILIDAD REGISTRADA EN EL EXCEL PARA {fecha_str}:
{disp_hoja_txt if disp_hoja_txt else "Ninguna en hoja Disponibilidad."}

DISPONIBILIDAD ADICIONAL (usar solo si corresponde a {fecha_str}):
{disp_extra if disp_extra.strip() else "Ninguna."}
"""
        bloque = llamar_groq_con_reintento(client, modelo, prompt_dia)
        bloques_dias.append(bloque)

    barra.progress(1.0, text="¡Reporte completado!")
    barra.empty()

    return f"{encabezado}\n\n" + "\n\n".join(bloques_dias)


# --- INTERFAZ STREAMLIT ---
st.title("Generador Automático de Reporte Semanal - L1ML")

api_key = obtener_secreto("GROQ_API_KEY") or obtener_secreto("GEMINI_API_KEY")
password_app = obtener_secreto("APP_PASSWORD", "L1ML2026")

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
        ["Separado (Intempestiva / Permanente - formato nuevo)", "Unificado (Ocupación CV)"]
    )
    dividir_oc = formato_sen.startswith("Separado")

    usar_resumen = st.checkbox(
        "Usar columna 'Resumen' si ya está redactada en el Excel",
        value=False,
        help="Si activas esto, los días cuyos eventos ya tengan texto en la columna Resumen no se envían a la IA."
    )

    archivo = st.file_uploader("Sube el Nuevo Reporte P15 (.xlsx)", type=["xlsx"])

if archivo is not None:
    file_bytes = archivo.getvalue()
    hojas = obtener_hojas_excel(file_bytes)
    idx_default = hojas.index("P15") if "P15" in hojas else 0

    col_h, col_a, col_s = st.columns([2, 1, 2])
    with col_h:
        hoja_sel = st.selectbox("Hoja de eventos:", hojas, index=idx_default)

    with st.spinner(f"Cargando '{hoja_sel}' y 'Disponibilidad'..."):
        df_full = cargar_p15(file_bytes, hoja_sel)
        df_disp_full = cargar_disponibilidad(file_bytes)

    # PRIMER FILTRO: Año y Semana
    anios_disp = sorted(df_full["Año"].dropna().unique().tolist(), reverse=True)
    with col_a:
        anio_sel = st.selectbox("Año:", anios_disp) if anios_disp else None

    df_anio = df_full[df_full["Año"] == anio_sel] if anio_sel is not None else df_full
    semanas_disp = sorted(df_anio["Semana"].dropna().unique().tolist(), reverse=True)

    if not semanas_disp:
        st.error("No se encontraron semanas válidas en esta hoja.")
        st.stop()

    etiquetas_sem = {}
    for sem in semanas_disp:
        fechas_s = df_anio.loc[df_anio["Semana"] == sem, "Fecha_DT"].dropna()
        if not fechas_s.empty:
            rango = f"{fechas_s.min().strftime('%d/%m/%Y')} - {fechas_s.max().strftime('%d/%m/%Y')}"
            etiquetas_sem[sem] = f"Semana {int(sem)} ({rango})"
        else:
            etiquetas_sem[sem] = f"Semana {int(sem)}"

    with col_s:
        semana_sel = st.selectbox(
            "Semana a reportar:",
            options=semanas_disp,
            format_func=lambda x: etiquetas_sem[x]
        )

    # Filtrar por Año y Semana
    df_sem = df_anio[df_anio["Semana"] == semana_sel].copy()
    df_disp_sem = (
        df_disp_full[(df_disp_full["Año"] == anio_sel) & (df_disp_full["Semana"] == semana_sel)].copy()
        if not df_disp_full.empty else pd.DataFrame()
    )
    semana_num = str(int(semana_sel))

    # SEGUNDO FILTRO (1 = SI, 0 = NO): Eventos, Señalización y Correo
    df_rel = df_sem[df_sem["Eventos"] == 1].sort_values(by=["Fecha_DT", "N° Reporte"])
    df_sen = df_sem[df_sem["Señalización"] == 1]
    df_cor = df_sem[df_sem["Correo"] == 1]

    total_min = int(df_rel["Minutos"].sum())
    total_car = int(df_rel["Total Carreras"].sum())

    c1, c2, c3, c4, c5 = st.columns(5)
    c1.metric("Semana", f"SEM {semana_num}")
    c2.metric("Eventos = 1", f"{len(df_rel)}")
    c3.metric("Minutos relevantes", f"{total_min} min")
    c4.metric("Carreras afectadas", f"{total_car}")
    c5.metric("Correo = 1", f"{len(df_cor)}")

    # Auditoría preventiva usando las nuevas banderas 1/0
    posibles_omitidos = df_sem[
        (df_sem["Eventos"] == 0)
        & (df_sem["Area"].isin(["MR", "SEN", "CCM", "TEL", "VYO"]))
        & (
            (df_sem["Desalojo"] == 1)
            | (df_sem["Disparo"] == 1)
            | (df_sem["JR Abierto"] == 1)
            | (df_sem[">= 10 Carreras"] == 1)
            | (df_sem["Minutos"] >= 20)
        )
    ]

    if not posibles_omitidos.empty:
        st.warning(
            f"Atención: Hay {len(posibles_omitidos)} evento(s) técnico(s) con Eventos = 0 que tienen Desalojo, Disparo, JR Abierto, ≥10 Carreras o ≥20 min:"
        )
        st.dataframe(
            posibles_omitidos[
                ["Fecha", "Area", "Tren", "Evento", "Minutos", "Total Carreras", "Desalojo", "Disparo", "JR Abierto", ">= 10 Carreras", "Correo", "Diagnóstico"]
            ],
            use_container_width=True
        )

    with st.expander(f"Ver eventos incluidos en el correo (Eventos = 1 | {len(df_rel)} registros)"):
        st.dataframe(
            df_rel[["Fecha", "Area", "Tren", "Evento", "Minutos", "Total Carreras", "Pedido de Trabajo", "Correo", "Diagnóstico"]],
            use_container_width=True
        )

    with st.expander(f"Ver disponibilidad leída del Excel ({len(df_disp_sem)} registros en SEM {semana_num})"):
        if not df_disp_sem.empty:
            st.dataframe(df_disp_sem[["Fecha", "Periodo", "Area", "Tren", "Resumen"]], use_container_width=True)
        else:
            st.info("No hay filas registradas en la hoja 'Disponibilidad' para esta semana.")

    bloque_sen_preview = calcular_bloque_sen(df_sem, dividir_ocupacion=dividir_oc)
    with st.expander(f"Vista previa de Señalización (Señalización = 1 | {len(df_sen)} registros)"):
        st.code(bloque_sen_preview, language="text")

    with st.expander(f"Ver registros marcados en Correo = 1 (antes Reporte Piero | {len(df_cor)} registros)"):
        st.dataframe(
            df_cor[["Fecha", "Area", "Tren", "Evento", "Minutos", "Total Carreras", "Eventos", "Señalización", "Diagnóstico"]],
            use_container_width=True
        )

    disp_extra = st.text_area(
        "Disponibilidad adicional (opcional, solo si falta algo que no esté en la hoja 'Disponibilidad'):",
        height=100,
        placeholder="Déjalo vacío si toda la disponibilidad ya está cargada en la hoja 'Disponibilidad' del Excel."
    )

    if st.button("Generar Reporte Semanal", type="primary"):
        if not api_key and not usar_resumen:
            st.error("Falta configurar GROQ_API_KEY en los Secrets de Streamlit.")
        else:
            with st.spinner("Generando correo semanal..."):
                try:
                    cuerpo = generar_reporte_por_dias(
                        api_key, saludo_sel, semana_num, total_min, total_car,
                        df_rel, df_disp_sem, disp_extra, usar_resumen_existente=usar_resumen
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
                        file_name=f"Reporte_SEM{semana_num}_{anio_sel}.txt",
                        mime="text/plain"
                    )
                except Exception as e:
                    st.error(str(e))
