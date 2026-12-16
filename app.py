import io
import os
import re
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

st.set_page_config(page_title="Generador de Reporte Semanal - L1ML", layout="wide")

DIAS_ES = {
    0: "Lunes", 1: "Martes", 2: "Miércoles", 3: "Jueves",
    4: "Viernes", 5: "Sábado", 6: "Domingo"
}
MESES_ES = {
    1: "ENE", 2: "FEB", 3: "MAR", 4: "ABR", 5: "MAY", 6: "JUN",
    7: "JUL", 8: "AGO", 9: "SEP", 10: "OCT", 11: "NOV", 12: "DIC"
}

# Siglas oficiales de estaciones y patio (ordenadas de mayor a menor longitud para evitar reemplazos parciales)
SIGLAS_ESTACIONES = [
    ("Patio Taller Villa el Salvador", "PT VES"),
    ("Patio Taller Villa El Salvador", "PT VES"),
    ("Parque Industrial", "PIN"),
    ("Villa El Salvador", "VES"),
    ("Villa el Salvador", "VES"),
    ("María Auxiliadora", "MAU"),
    ("Presbítero Maestro", "PRE"),
    ("Pirámide del Sol", "PIR"),
    ("Pirámides del Sol", "PIR"),
    ("San Borja Sur", "SBS"),
    ("Nicolás Arriola", "NAR"),
    ("Caja de Agua", "CAA"),
    ("Los Jardines", "JAR"),
    ("Los Postes", "POS"),
    ("San Carlos", "SCA"),
    ("San Martín", "SMA"),
    ("Santa Rosa", "SRO"),
    ("Villa María", "VMA"),
    ("Los Cabitos", "CAB"),
    ("La Cultura", "CUL"),
    ("Miguel Grau", "MIG"),
    ("San Juan", "SJN"),
    ("Atocongo", "ATO"),
    ("Jorge Chávez", "JCH"),
    ("Ayacucho", "AYA"),
    ("Angamos", "ANG"),
    ("Gamarra", "GAM"),
    ("El Ángel", "ELA"),
    ("Bayóvar", "BAY"),
]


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
    s = (
        serie.fillna(0)
        .astype(str)
        .str.strip()
        .str.upper()
        .replace({
            "SI": "1", "SÍ": "1", "TRUE": "1",
            "NO": "0", "FALSE": "0", "NAN": "0", "NONE": "0", "": "0"
        })
    )
    return pd.to_numeric(s, errors="coerce").fillna(0).astype(int)


@st.cache_data(show_spinner=False)
def obtener_hojas_excel(file_bytes: bytes) -> list:
    return pd.ExcelFile(io.BytesIO(file_bytes)).sheet_names


@st.cache_data(show_spinner=False)
def cargar_p15(file_bytes: bytes, sheet_name: str) -> pd.DataFrame:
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

    df["Fecha_DT"] = pd.to_datetime(df["Fecha"], errors="coerce") if "Fecha" in df.columns else pd.NaT
    df["Año"] = pd.to_numeric(df.get("Año"), errors="coerce").astype("Int64")
    df["Semana"] = pd.to_numeric(df.get("Semana"), errors="coerce").astype("Int64")
    df = df[df["Fecha_DT"].notna() & (df["Año"] > 1900)].copy()

    if "N° Reporte" in df.columns:
        df["N° Reporte"] = pd.to_numeric(df["N° Reporte"], errors="coerce").fillna(0).astype(int)
    else:
        df["N° Reporte"] = range(1, len(df) + 1)

    for col in ["Desalojo", "Disparo", "JR Abierto", ">= 10 Carreras", "Correo", "Eventos", "Señalización"]:
        df[col] = normalizar_binario(df[col]) if col in df.columns else 0

    for col in ["Minutos", "Total Carreras"]:
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0).astype(int) if col in df.columns else 0

    for col in ["Reporte P15", "Diagnóstico", "Acción", "Area", "Tren", "CdV", "AG", "Evento", "Resumen"]:
        df[col] = df[col].fillna("").astype(str).str.strip() if col in df.columns else ""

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
        df[col] = df[col].fillna("").astype(str).str.strip() if col in df.columns else ""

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


def limpiar_y_estandarizar_texto(texto: str) -> str:
    """Limpia relleno, estandariza T0x, CdV, hrs. y aplica siglas de estaciones."""
    if not texto:
        return ""
    t = str(texto)

    # Quitar líneas de "Pérdida de:" o "...por demoras en el trayecto."
    t = re.sub(r"(?im)^\s*pérdida de:?\s*$", "", t)
    t = re.sub(r"(?im)^\s*\d+\s*minutos?,?\s*por demoras en el trayecto\.?\s*$", "", t)
    t = re.sub(r"(?i),?\s*\d+\s*minutos?,?\s*por demoras en el trayecto\.?", ".", t)

    # Quitar listas largas de carreras
    t = re.sub(
        r"(?is)(Ocasionando\s+(?:demoras?\s+a\s+las?\s+siguientes?\s+carreras?|las?\s+siguientes?\s+carreras?\s+canceladas?)|Consecuencias?)\s*[:\-]\s*[\dA-Za-z,\sy\.]+",
        "",
        t,
    )

    # Estandarizar Tren N° X -> T0X (si tiene 1 dígito) o TX (si tiene 2)
    def _fmt_tren(match):
        num = int(match.group(1))
        return f"T{num:02d}" if num < 10 else f"T{num}"

    t = re.sub(r"(?i)\btren(?:es)?\s*(?:n[°ºo.]*)?\s*0?(\d{1,2})\b", _fmt_tren, t)

    # Estandarizar horas y circuito de vía
    t = re.sub(r"\b(\d{1,2}:\d{2})\s*h(?:rs?)?\b", r"\1 hrs.", t, flags=re.IGNORECASE)
    t = re.sub(r"\bcircuito de v[ií]a\b", "CdV", t, flags=re.IGNORECASE)
    t = re.sub(r"\bMaterial Rodante\b", "MR", t, flags=re.IGNORECASE)

    # Reemplazar nombres de estaciones por siglas oficiales
    for nombre, sigla in SIGLAS_ESTACIONES:
        t = re.sub(r"\b" + re.escape(nombre) + r"\b", sigla, t, flags=re.IGNORECASE)

    # Colapsar espacios y saltos excesivos
    t = re.sub(r"[ \t]+", " ", t)
    t = re.sub(r"\n{3,}", "\n\n", t)
    return t.strip()


def formatear_vinieta_evento(row) -> str:
    """Construye una viñeta limpia a partir de Reporte P15, Diagnóstico, Acción y Pedido de Trabajo."""
    resumen_previo = str(row.get("Resumen", "")).strip()
    if resumen_previo:
        base = limpiar_y_estandarizar_texto(resumen_previo)
        if not base.startswith("•"):
            base = f"• {base}"
        return base

    area = str(row.get("Area", "")).strip().upper()
    tren_raw = str(row.get("Tren", "")).strip()
    cdv = str(row.get("CdV", "")).strip()
    ag = str(row.get("AG", "")).strip()
    mins = int(row.get("Minutos", 0))
    carr = int(row.get("Total Carreras", 0))
    ot = str(row.get("Pedido de Trabajo", "")).strip()

    desc = limpiar_y_estandarizar_texto(row.get("Reporte P15", ""))
    diag = limpiar_y_estandarizar_texto(row.get("Diagnóstico", ""))
    acc = limpiar_y_estandarizar_texto(row.get("Acción", ""))

    # Cabecera de viñeta según área/equipo
    encabezado_item = ""
    if tren_raw:
        m = re.search(r"(\d+)", tren_raw)
        if m:
            n = int(m.group(1))
            encabezado_item = f"T{n:02d}" if n < 10 else f"T{n}"
        else:
            encabezado_item = tren_raw
    elif cdv:
        encabezado_item = f"CdV {cdv}"
    elif ag:
        encabezado_item = f"Cambiavías {ag}"
    elif area:
        encabezado_item = area

    # Quitar prefijo repetido si la descripción ya empieza con el mismo tren/código
    if encabezado_item and desc.upper().startswith(encabezado_item.upper() + ":"):
        desc = desc[len(encabezado_item) + 1:].strip()

    cuerpo = desc
    cierre_metricas = f"Demora: {mins:02d} min.; Carreras: {carr:02d}."
    if cierre_metricas.lower() not in cuerpo.lower():
        cuerpo = f"{cuerpo} {cierre_metricas}".strip()

    detalle_tec = " ".join([p for p in [diag, acc] if p]).strip()
    if detalle_tec:
        tag_area = area if area else "CCM"
        if not re.match(r"^(MR|SEÑ|SEN|CCM|TEL|VYO|OPER)\s*:", detalle_tec, flags=re.IGNORECASE):
            detalle_tec = f"{tag_area}: {detalle_tec}"
        cuerpo = f"{cuerpo} {detalle_tec}".strip()

    if ot and f"({ot})" not in cuerpo:
        cuerpo = f"{cuerpo} ({ot})".strip()

    if encabezado_item:
        return f"• {encabezado_item}: {cuerpo}"
    return f"• {cuerpo}"


def construir_reporte_completo(
    saludo: str,
    semana: str,
    total_min: int,
    total_car: int,
    eventos_df: pd.DataFrame,
    disp_df: pd.DataFrame,
    disp_extra: str,
    bloque_sen: str
) -> str:
    encabezado = (
        f"{saludo}\n\n"
        f"Envío la información de los eventos operacionales más relevantes de la SEM{semana}, "
        f"lo que significó un impacto de {total_min} minutos de retraso y {total_car} carreras afectadas:\n\n"
        f"SEMANA_{semana}"
    )

    fechas_ev = eventos_df[["Fecha_DT", "Fecha_STR"]] if not eventos_df.empty else pd.DataFrame(columns=["Fecha_DT", "Fecha_STR"])
    fechas_dp = disp_df[["Fecha_DT", "Fecha_STR"]] if not disp_df.empty else pd.DataFrame(columns=["Fecha_DT", "Fecha_STR"])

    dias_unicos = (
        pd.concat([fechas_ev, fechas_dp], ignore_index=True)
        .drop_duplicates(subset=["Fecha_STR"])
        .sort_values(by="Fecha_DT")
        .to_dict("records")
    )

    bloques_dias = []
    for dia in dias_unicos:
        f_str = dia["Fecha_STR"]
        sub_ev = eventos_df[eventos_df["Fecha_STR"] == f_str] if not eventos_df.empty else pd.DataFrame()
        sub_dp = disp_df[disp_df["Fecha_STR"] == f_str] if not disp_df.empty else pd.DataFrame()

        vinetas = []
        # Disponibilidad AM primero
        if not sub_dp.empty:
            for _, r in sub_dp[sub_dp["Periodo"] == "AM"].iterrows():
                if r["Resumen"]:
                    vinetas.append(f"• {limpiar_y_estandarizar_texto(r['Resumen'])}")

        # Eventos del día
        if not sub_ev.empty:
            for _, r in sub_ev.iterrows():
                vinetas.append(formatear_vinieta_evento(r))

        # Disponibilidad PM o sin periodo después
        if not sub_dp.empty:
            for _, r in sub_dp[sub_dp["Periodo"] != "AM"].iterrows():
                if r["Resumen"]:
                    vinetas.append(f"• {limpiar_y_estandarizar_texto(r['Resumen'])}")

        if vinetas:
            bloques_dias.append(f"{f_str}:\n" + "\n".join(vinetas))

    cuerpo_dias = "\n\n".join(bloques_dias)
    extra_seccion = f"\n\nDisponibilidad adicional:\n{disp_extra.strip()}" if disp_extra and disp_extra.strip() else ""
    nota_cierre = (
        "Notas:\n"
        "Se consideran los eventos comprendidos de lunes a domingo con la finalidad de estar alineados a la información que presenta el PCO.\n\n"
        "Saludos,"
    )

    partes = [encabezado]
    if cuerpo_dias:
        partes.append(cuerpo_dias)
    if extra_seccion:
        partes.append(extra_seccion.strip())
    partes.append(bloque_sen)
    partes.append(nota_cierre)
    return "\n\n".join(partes)


def boton_copiar_texto(texto: str, key_id: str = "copy_btn"):
    """Botón HTML/JS para copiar el texto completo al portapapeles sin cambiar de pestaña."""
    import json
    payload = json.dumps(texto)
    html = f"""
    <button id="{key_id}" onclick="copiar_{key_id}()" style="
        background-color: #0f766e;
        color: white;
        border: none;
        padding: 8px 16px;
        border-radius: 6px;
        cursor: pointer;
        font-weight: 600;
        font-size: 14px;
    ">Copiar reporte al portapapeles</button>
    <span id="msg_{key_id}" style="margin-left: 10px; font-size: 13px; color: #0f766e;"></span>
    <script>
    function copiar_{key_id}() {{
        const txt = {payload};
        navigator.clipboard.writeText(txt).then(() => {{
            document.getElementById("msg_{key_id}").innerText = "Copiado";
            setTimeout(() => {{ document.getElementById("msg_{key_id}").innerText = ""; }}, 2500);
        }});
    }}
    </script>
    """
    components.html(html, height=45)


st.title("Generador de Reporte Semanal - L1ML")

password_app = obtener_secreto("APP_PASSWORD", "L1ML2026")
gem_url = obtener_secreto("GEM_URL", "https://gemini.google.com/gems")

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

    df_sem = df_anio[df_anio["Semana"] == semana_sel].copy()
    df_disp_sem = (
        df_disp_full[(df_disp_full["Año"] == anio_sel) & (df_disp_full["Semana"] == semana_sel)].copy()
        if not df_disp_full.empty else pd.DataFrame()
    )
    semana_num = str(int(semana_sel))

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

    disp_extra = st.text_area(
        "Disponibilidad adicional (opcional):",
        height=85,
        placeholder="Solo si falta alguna indisponibilidad que no esté en la hoja 'Disponibilidad'."
    )

    if st.button("Generar Reporte Semanal", type="primary"):
        reporte_final = construir_reporte_completo(
            saludo_sel, semana_num, total_min, total_car,
            df_rel, df_disp_sem, disp_extra, bloque_sen_preview
        )
        st.session_state["reporte_generado"] = reporte_final
        st.session_state["semana_generada"] = semana_num

    if "reporte_generado" in st.session_state:
        sem_g = st.session_state.get("semana_generada", semana_num)
        st.subheader(f"Reporte SEM {sem_g} (editable antes de copiar)")
        texto_editado = st.text_area(
            "Puedes ajustar cualquier detalle aquí mismo:",
            value=st.session_state["reporte_generado"],
            height=560
        )

        col_b1, col_b2, col_b3 = st.columns([2, 2, 2])
        with col_b1:
            boton_copiar_texto(texto_editado, key_id=f"copiar_sem_{sem_g}")
        with col_b2:
            st.download_button(
                "Descargar en .txt",
                data=texto_editado,
                file_name=f"Reporte_SEM{sem_g}_{anio_sel}.txt",
                mime="text/plain"
            )
        with col_b3:
            st.link_button("Abrir Gems en Gemini", gem_url)
