import base64
import calendar
import io
from datetime import date, datetime, time, timedelta, timezone
from pathlib import Path
from zoneinfo import ZoneInfo
import pandas as pd
import requests
import streamlit as st
from openpyxl.chart import BarChart, Reference
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ==============================================================================
# 1. CONFIGURACIÓN GLOBAL, HORA COLOMBIA (UTC-5) Y RUTAS DE BRANDING
# ==============================================================================

SCHEMA_VERSION = "v3.36_cierre_quincenas_congeladas"
APPS_SCRIPT_URL = st.secrets.get("APPS_SCRIPT_URL", "").strip()

# Quincenas ya liquidadas y validadas con Cañaveral: quedan blindadas contra recálculos,
# ediciones de auditoría y nuevas marcaciones diarias.
QUINCENAS_CERRADAS_BASE = {
    "16-30 Nov 2026",
    "01-15 Dic 2026",
}
SELLO_CIERRE_QUINCENA = "[CIERRE CONGELADO]"

try:
    TZ_COLOMBIA = ZoneInfo("America/Bogota")
except Exception:
    TZ_COLOMBIA = timezone(timedelta(hours=-5))


def ahora_colombia() -> datetime:
    """Devuelve la fecha y hora exacta en Colombia (America/Bogota, UTC-5)."""
    return datetime.now(TZ_COLOMBIA)


def hoy_colombia() -> date:
    """Devuelve la fecha actual en Colombia."""
    return ahora_colombia().date()


BASE_DIR = Path(__file__).resolve().parent


def _resolver_archivo_branding(nombre_archivo: str) -> Path | None:
    candidatos = [
        BASE_DIR / nombre_archivo,
        BASE_DIR / "assets" / nombre_archivo,
    ]
    for ruta in candidatos:
        if ruta.exists() and ruta.is_file():
            return ruta
    return None


def _imagen_a_data_uri(ruta: Path | None) -> str:
    if ruta is None or not ruta.exists():
        return ""
    ext = ruta.suffix.lower().lstrip(".")
    mime = "image/jpeg" if ext in ("jpg", "jpeg") else f"image/{ext}"
    datos_b64 = base64.b64encode(ruta.read_bytes()).decode("utf-8")
    return f"data:{mime};base64,{datos_b64}"


RUTA_ICO = _resolver_archivo_branding("sergem.ico")
RUTA_LOGO_SERGEM = _resolver_archivo_branding("sergemLogo.png")
RUTA_LOGO_CANAVERAL = _resolver_archivo_branding("cañaveralLogo.jpg")

FESTIVOS_COLOMBIA = {
    "2026-01-01", "2026-01-12", "2026-03-23", "2026-04-02", "2026-04-03",
    "2026-05-01", "2026-05-18", "2026-06-08", "2026-06-15", "2026-06-29",
    "2026-07-20", "2026-08-07", "2026-08-17", "2026-10-12", "2026-11-02",
    "2026-11-16", "2026-12-08", "2026-12-25",
}

MESES_NOMBRES = {
    "01": "Enero", "02": "Febrero", "03": "Marzo", "04": "Abril",
    "05": "Mayo", "06": "Junio", "07": "Julio", "08": "Agosto",
    "09": "Septiembre", "10": "Octubre", "11": "Noviembre", "12": "Diciembre",
}

MESES_ABR_A_NOMBRE = {
    "Ene": "Enero", "Feb": "Febrero", "Mar": "Marzo", "Abr": "Abril",
    "May": "Mayo", "Jun": "Junio", "Jul": "Julio", "Ago": "Agosto",
    "Sep": "Septiembre", "Oct": "Octubre", "Nov": "Noviembre", "Dic": "Diciembre",
}

COLS_PERSONAL = [
    "ID", "Cédula", "PIN", "Nombre Completo", "Sede",
    "Vehículo", "Vinculación", "Estado", "Fecha Ingreso", "Fecha Corte",
]
COLS_TARIFAS = [
    "Sede", "Vehículo", "Tarifa Día ($)", "Valor Hora Extra ($)",
    "Tarifa Fija Dom/Fest ($)", "Valor Hora Recargo Dom/Fest ($)",
    "Valor Hora Base ($)", "Observación_Prefactura",
]
COLS_REGISTROS = [
    "ID_Reg", "Fecha", "Día", "Día Semana", "Tipo Día", "Sede",
    "Cédula", "Mensajero", "Vehículo", "Ingreso", "Salida Almuerzo",
    "Regreso Almuerzo", "Salida Turno", "Horas Netas", "Horas Extras",
    "Horas Dom/Fest", "Horas Nocturnas (7pm-6am)", "Validación",
    "Observación / Soporte", "Registrado_En",
]
COLS_PREFACTURA = [
    "Quincena", "Sede", "Cédula", "Mensajero", "Vehículo",
    "Vinculación", "Días Trabajados", "Cant. Días", "Horas Extras",
    "Días Dom/Fest", "Horas Dom/Fest", "Valor Liquidado ($)",
    "Observación Cañaveral (Fabián)", "Respuesta / Ajuste SERGEM", "Estado Auditoría",
]
COLS_USUARIOS_ADMIN = [
    "ID_Admin", "Rol", "Usuario", "Clave", "Nombre_Mostrar", "Sede_Asignada", "Estado",
]

DATOS_RESPALDO_TARIFAS = [
    {"Sede": "Buenos Aires", "Vehículo": "Moto", "Tarifa Día ($)": 173000.0, "Valor Hora Extra ($)": 25800.0, "Tarifa Fija Dom/Fest ($)": 0.0, "Valor Hora Recargo Dom/Fest ($)": 28900.0, "Valor Hora Base ($)": 0.0, "Observación_Prefactura": "Acuerdo vigente Cali"},
    {"Sede": "Buenos Aires", "Vehículo": "Van", "Tarifa Día ($)": 250000.0, "Valor Hora Extra ($)": 35750.0, "Tarifa Fija Dom/Fest ($)": 0.0, "Valor Hora Recargo Dom/Fest ($)": 0.0, "Valor Hora Base ($)": 0.0, "Observación_Prefactura": "Vans Cali (Dom a Dom)"},
]

DIAS_SEMANA_ES = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo"]

# ==============================================================================
# 2. CONFIGURACIÓN DE PÁGINA (ÍCONO EN PESTAÑA) Y ESTILOS CORPORATIVOS
# ==============================================================================
st.set_page_config(
    page_title="SERGEM | Control Operativo y Prefacturación Cañaveral",
    page_icon=str(RUTA_ICO) if RUTA_ICO else "🚚",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown(
    """
    <style>
    #MainMenu {visibility: hidden !important; display: none !important;}
    footer {visibility: hidden !important; display: none !important;}
    [data-testid="stToolbar"],
    [data-testid="stDecoration"],
    [data-testid="stStatusWidget"],
    .stDeployButton,
    button[title="View fullscreen"],
    div[data-testid="stAppDeployButton"],
    div[class*="viewerBadge"] {
        display: none !important;
        visibility: hidden !important;
    }

    header[data-testid="stHeader"] {
        background: transparent !important;
        background-color: transparent !important;
        border-bottom: none !important;
        pointer-events: none !important;
    }
    header[data-testid="stHeader"] * {
        pointer-events: auto !important;
    }

    [data-testid="stSidebarCollapsedControl"],
    [data-testid="stSidebarCollapsedControl"] button,
    [data-testid="stExpandSidebarButton"],
    button[data-testid="stSidebarCollapseButton"] {
        visibility: visible !important;
        display: flex !important;
        opacity: 1 !important;
        z-index: 1000001 !important;
        pointer-events: auto !important;
    }
    [data-testid="stSidebarCollapsedControl"] button,
    [data-testid="stExpandSidebarButton"] {
        background-color: #0F2942 !important;
        color: #FFFFFF !important;
        border: 1px solid #FFFFFF !important;
        border-radius: 8px !important;
        box-shadow: 0 2px 8px rgba(15, 41, 66, 0.25) !important;
    }
    [data-testid="stSidebarCollapsedControl"] button *,
    [data-testid="stExpandSidebarButton"] * {
        color: #FFFFFF !important;
        fill: #FFFFFF !important;
    }

    :root { color-scheme: light only; }
    .stApp {
        background-color: #F4F7FA !important;
        color: #1A202C !important;
    }

    /* Mantener la pantalla siempre nítida (sin desteñirse ni ponerse clara) en actualizaciones en segundo plano */
    [data-stale="true"] {
        opacity: 1 !important;
        transition: none !important;
    }
    [data-stale="true"] button {
        pointer-events: none !important;
        opacity: 0.45 !important;
        cursor: wait !important;
    }

    /* Aviso flotante limpio y elegante solo cuando se guarda un cambio manual */
    div[data-testid="stSpinner"] {
        position: fixed !important;
        top: 18px !important;
        left: 50% !important;
        transform: translateX(-50%) !important;
        z-index: 999999 !important;
        background-color: #FFFFFF !important;
        color: #0F2942 !important;
        padding: 10px 22px !important;
        border-radius: 10px !important;
        border: 1px solid #CBD5E1 !important;
        border-left: 5px solid #D32F2F !important;
        box-shadow: 0 6px 20px rgba(15, 41, 66, 0.16) !important;
        font-weight: 600 !important;
    }
    div[data-testid="stSpinner"] * {
        color: #0F2942 !important;
        background-color: transparent !important;
    }
    .block-container {
        padding-top: 2.2rem !important;
    }
    section[data-testid="stSidebar"] {
        background-color: #FFFFFF !important;
        border-right: 1px solid #E2E8F0 !important;
        z-index: 1000000 !important;
    }
    section[data-testid="stSidebar"] * {
        color: #1A202C !important;
    }
    h1, h2, h3, h4, p, label, .stMarkdown, .stCaption {
        color: #1A202C !important;
    }

    .corp-header-wrapper {
        background-color: #FFFFFF;
        border: 1px solid #DCE4EC;
        border-radius: 14px;
        overflow: hidden;
        margin-bottom: 1.1rem;
        box-shadow: 0 4px 14px rgba(15, 41, 66, 0.10);
    }
    .corp-logos-bar {
        display: flex;
        align-items: center;
        justify-content: space-between;
        gap: 1.25rem;
        padding: 0.9rem 1.75rem;
        background-color: #FFFFFF;
        border-bottom: 3px solid #D32F2F;
        flex-wrap: wrap;
    }
    .corp-logo-box {
        display: flex;
        align-items: center;
        justify-content: center;
        min-width: 165px;
    }
    .corp-logo-box img.logo-sergem {
        max-height: 64px;
        width: auto;
        object-fit: contain;
    }
    .corp-logo-box img.logo-canaveral {
        max-height: 92px;
        width: auto;
        object-fit: contain;
        transform: scale(1.15);
    }
    .corp-center-title {
        flex: 1;
        text-align: center;
        min-width: 260px;
    }
    .corp-center-title .alianza-tag {
        display: inline-block;
        background-color: #F1F5F9;
        color: #0F2942 !important;
        font-size: 0.74rem;
        font-weight: 700;
        letter-spacing: 0.06em;
        text-transform: uppercase;
        padding: 3px 12px;
        border-radius: 999px;
        border: 1px solid #CBD5E1;
        margin-bottom: 4px;
    }
    .corp-center-title h2 {
        margin: 0 !important;
        font-size: 1.28rem !important;
        font-weight: 800 !important;
        color: #0F2942 !important;
        line-height: 1.25 !important;
    }
    .corp-sub-banner {
        background: linear-gradient(135deg, #0F2942 0%, #1E4E79 100%);
        padding: 0.8rem 1.75rem;
        display: flex;
        align-items: center;
        justify-content: space-between;
        flex-wrap: wrap;
        gap: 0.65rem;
    }
    .corp-sub-banner p {
        margin: 0 !important;
        font-size: 0.88rem !important;
        color: #E2E8F0 !important;
    }
    .badge-pill {
        display: inline-block;
        background-color: rgba(255, 255, 255, 0.16);
        border: 1px solid rgba(255, 255, 255, 0.35);
        color: #FFFFFF !important;
        padding: 3px 10px;
        border-radius: 20px;
        font-size: 0.76rem;
        font-weight: 600;
        margin-left: 6px;
    }

    .role-strip {
        background-color: #EBF8FF;
        border-left: 4px solid #2B6CB0;
        padding: 0.62rem 1rem;
        border-radius: 8px;
        margin-bottom: 0.75rem;
        color: #1A365D !important;
        font-size: 0.9rem;
    }
    .login-loading-box {
        background-color: #EBF8FF;
        border: 1px solid #90CDF4;
        border-left: 5px solid #0F2942;
        color: #0F2942 !important;
        padding: 0.85rem 1rem;
        border-radius: 8px;
        font-weight: 600;
        font-size: 0.95rem;
        text-align: center;
        margin-top: 0.75rem;
        box-shadow: 0 2px 6px rgba(15, 41, 66, 0.08);
    }
    div[data-testid="stMetric"] {
        background-color: #FFFFFF !important;
        border: 1px solid #E2E8F0 !important;
        border-left: 4px solid #1E4E79 !important;
        padding: 0.9rem 1.1rem !important;
        border-radius: 10px !important;
        box-shadow: 0 2px 6px rgba(0, 0, 0, 0.04) !important;
    }
    div[data-testid="stMetric"] label,
    div[data-testid="stMetric"] label * {
        color: #4A5568 !important;
        font-weight: 600 !important;
        font-size: 0.85rem !important;
    }
    div[data-testid="stMetric"] div[data-testid="stMetricValue"],
    div[data-testid="stMetric"] div[data-testid="stMetricValue"] * {
        color: #0F2942 !important;
        font-size: 1.4rem !important;
        font-weight: 700 !important;
    }
    .stTabs [data-baseweb="tab-list"] {
        gap: 8px;
        background-color: #E2E8F0 !important;
        padding: 6px;
        border-radius: 10px;
        flex-wrap: wrap;
    }
    .stTabs [data-baseweb="tab"] {
        border-radius: 8px;
        padding: 8px 16px;
        font-weight: 600;
        background-color: transparent !important;
    }
    .stTabs [data-baseweb="tab"] p {
        color: #2D3748 !important;
    }
    .stTabs [aria-selected="true"] {
        background-color: #0F2942 !important;
    }
    .stTabs [aria-selected="true"] p {
        color: #FFFFFF !important;
    }
    div[data-testid="stFormSubmitButton"] button,
    div[data-testid="stDownloadButton"] button,
    button[kind="primary"],
    button[data-testid="baseButton-primary"],
    button[data-testid="baseButton-primaryFormSubmit"] {
        background-color: #0F2942 !important;
        border: 1px solid #0F2942 !important;
        color: #FFFFFF !important;
    }
    div[data-testid="stFormSubmitButton"] button *,
    div[data-testid="stDownloadButton"] button *,
    button[kind="primary"] *,
    button[data-testid="baseButton-primary"] *,
    button[data-testid="baseButton-primaryFormSubmit"] * {
        color: #FFFFFF !important;
        font-weight: 600 !important;
    }
    div[data-testid="stFormSubmitButton"] button:hover,
    div[data-testid="stDownloadButton"] button:hover,
    button[kind="primary"]:hover {
        background-color: #1E4E79 !important;
        border-color: #1E4E79 !important;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


def render_encabezado_corporativo(mostrar_badges: bool = True):
    uri_sergem = _imagen_a_data_uri(RUTA_LOGO_SERGEM)
    uri_canaveral = _imagen_a_data_uri(RUTA_LOGO_CANAVERAL)

    html_logo_izq = (
        f'<img src="{uri_sergem}" alt="SERGEM Mensajería S.A.S." class="logo-sergem">'
        if uri_sergem
        else '<span style="font-weight:800;color:#D32F2F;font-size:1.2rem;">SERGEM S.A.S.</span>'
    )
    html_logo_der = (
        f'<img src="{uri_canaveral}" alt="Supermercados Cañaveral" class="logo-canaveral">'
        if uri_canaveral
        else '<span style="font-weight:800;color:#15803D;font-size:1.2rem;">CAÑAVERAL</span>'
    )

    badges_html = ""
    if mostrar_badges:
        badges_html = (
            '<div>'
            '<span class="badge-pill">⏱️ Jornada 7h Productivas</span>'
            '<span class="badge-pill">📊 Resumen Ejecutivo + Grupos</span>'
            '<span class="badge-pill">🛡️ Históricos Protegidos</span>'
            '<span class="badge-pill">💼 Nómina Total + Detalle</span>'
            '</div>'
        )

    html_banner = (
        '<div class="corp-header-wrapper">'
        '<div class="corp-logos-bar">'
        f'<div class="corp-logo-box">{html_logo_izq}</div>'
        '<div class="corp-center-title">'
        '<div class="alianza-tag">Operación Logística &bull; SERGEM &amp; Cañaveral</div>'
        '<h2>Sistema de Control Horario, Nómina y Prefacturación</h2>'
        '</div>'
        f'<div class="corp-logo-box">{html_logo_der}</div>'
        '</div>'
        '<div class="corp-sub-banner">'
        '<p>Marcación diaria (jornada completa, turno derecho o media jornada AM/PM), prefacturación por grupos con fechas exactas de novedades y nómina.</p>'
        f'{badges_html}'
        '</div>'
        '</div>'
    )
    st.markdown(html_banner, unsafe_allow_html=True)


def guardar_sesion_url(auth_dict: dict):
    try:
        if auth_dict.get("autenticado"):
            rol = auth_dict.get("rol", "")
            ident = auth_dict.get("cedula") or auth_dict.get("usuario") or ""
            st.query_params["sid"] = f"{rol}:{ident}"
        else:
            if "sid" in st.query_params:
                del st.query_params["sid"]
    except Exception:
        pass


def cerrar_sesion_completa():
    st.session_state.auth = {
        "autenticado": False,
        "rol": None,
        "nombre": None,
        "cedula": None,
        "usuario": None,
        "sede_asignada": "Todas",
    }
    guardar_sesion_url(st.session_state.auth)
    st.rerun()


def render_barra_usuario_y_acciones(texto_html_strip: str, key_prefix: str):
    c_strip, c_salir = st.columns([5.65, 0.95])
    with c_strip:
        st.markdown(f'<div class="role-strip">{texto_html_strip}</div>', unsafe_allow_html=True)
    with c_salir:
        if st.button("🚪 Salir", use_container_width=True, key=f"btn_salir_{key_prefix}"):
            cerrar_sesion_completa()


def _huella_registros(df: pd.DataFrame) -> tuple:
    if df is None or df.empty:
        return (0, 0, 0, 0.0, "")
    aprob = int((df["Validación"] == "Aprobado").sum()) if "Validación" in df.columns else 0
    rech = int((df["Validación"] == "Rechazado").sum()) if "Validación" in df.columns else 0
    sum_hn = round(float(pd.to_numeric(df["Horas Netas"], errors="coerce").fillna(0.0).sum()), 2) if "Horas Netas" in df.columns else 0.0
    ult_id = str(df["ID_Reg"].iloc[-1]) if "ID_Reg" in df.columns and len(df) > 0 else ""
    return (len(df), aprob, rech, sum_hn, ult_id)


def _huella_prefactura(df: pd.DataFrame) -> tuple:
    if df is None or df.empty:
        return (0, 0, 0, 0)
    tot = int(pd.to_numeric(df["Valor Liquidado ($)"], errors="coerce").fillna(0).sum()) if "Valor Liquidado ($)" in df.columns else 0
    aut = int((df["Estado Auditoría"] == "Autorizado").sum()) if "Estado Auditoría" in df.columns else 0
    obs_c = int((df["Estado Auditoría"] == "Con Observación").sum()) if "Estado Auditoría" in df.columns else 0
    return (len(df), tot, aut, obs_c)


def _huella_personal(df: pd.DataFrame) -> tuple:
    if df is None or df.empty:
        return (0, 0)
    act = int((df["Estado"] == "Activo").sum()) if "Estado" in df.columns else 0
    return (len(df), act)


def _hay_ediciones_activas_en_tablas() -> bool:
    """Detecta si el usuario está editando celdas en alguna tabla (data_editor) para no interrumpirlo."""
    prefijos_editor = (
        "editor_validacion_punto_",
        "ed_pref_",
        "editor_cruces_nomina_",
        "editor_usuarios_admin_",
        "editor_tarifas_admin_",
    )
    for k, val in st.session_state.items():
        if any(str(k).startswith(p) for p in prefijos_editor) and isinstance(val, dict):
            if val.get("edited_rows") or val.get("added_rows") or val.get("deleted_rows"):
                return True
    return False


def _vigilar_actualizaciones_silenciosas_cuerpo(rol_actual: str, sede_asignada: str):
    """Sincroniza en segundo plano sin blanquear la pantalla ni interrumpir lo que el usuario esté diligenciando."""
    if not APPS_SCRIPT_URL:
        return
    if _hay_ediciones_activas_en_tablas():
        return

    try:
        cambios = []
        hubo_cambio = False

        ok_r, df_r_raw, _ = _leer_hoja_nube_cacheada("Registros_Diarios")
        if ok_r:
            df_r_nube = normalizar_df_registros(df_r_raw)
            df_r_local = normalizar_df_registros(st.session_state.get("registros_diarios", pd.DataFrame()))
            if _huella_registros(df_r_nube) != _huella_registros(df_r_local):
                diff_n = len(df_r_nube) - len(df_r_local)
                st.session_state.registros_diarios = df_r_nube
                st.session_state.registros_sincronizados = True
                hubo_cambio = True
                if diff_n > 0:
                    cambios.append(f"+{diff_n} marcación(es) nueva(s)")
                else:
                    cambios.append("marcaciones diarias actualizadas")

        if rol_actual in ("admin_sergem", "auditor_canaveral", "encargado_punto"):
            ok_f, df_f_raw, _ = _leer_hoja_nube_cacheada("Prefactura")
            if ok_f:
                df_f_nube = normalizar_df_prefactura(df_f_raw)
                df_f_local = normalizar_df_prefactura(st.session_state.get("prefactura_q1", pd.DataFrame()))
                if _huella_prefactura(df_f_nube) != _huella_prefactura(df_f_local):
                    st.session_state.prefactura_q1 = df_f_nube
                    hubo_cambio = True
                    cambios.append("prefactura/auditoría actualizada")

            ok_p, df_p_raw, _ = _leer_hoja_nube_cacheada("Personal")
            if ok_p:
                df_p_nube = normalizar_df_personal(df_p_raw)
                df_p_local = normalizar_df_personal(st.session_state.get("personal", pd.DataFrame()))
                if _huella_personal(df_p_nube) != _huella_personal(df_p_local):
                    st.session_state.personal = df_p_nube
                    hubo_cambio = True
                    cambios.append("personal actualizado")

        if hubo_cambio:
            hora_check = ahora_colombia().strftime("%I:%M:%S %p")
            st.session_state.ed_ver = st.session_state.get("ed_ver", 0) + 1
            st.session_state.ultima_sincro = hora_check
            detalle = " y ".join(cambios) if cambios else "datos en línea"
            st.session_state["toast_bg_pendiente"] = f"☁️ Actualizado en segundo plano ({detalle}) • {hora_check} CO"
            try:
                st.rerun(scope="app")
            except TypeError:
                st.rerun()
    except Exception:
        pass


if hasattr(st, "fragment"):
    @st.fragment(run_every="35s")
    def vigilar_actualizaciones_silenciosas(rol_actual: str, sede_asignada: str):
        _vigilar_actualizaciones_silenciosas_cuerpo(rol_actual, sede_asignada)
else:
    def vigilar_actualizaciones_silenciosas(rol_actual: str, sede_asignada: str):
        pass


# ==============================================================================
# 3. CAPA DE PERSISTENCIA SEGURA CON GOOGLE SHEETS (SIN BORRADO DE HISTÓRICOS)
# ==============================================================================
def _limpiar_texto_id(val) -> str:
    if pd.isna(val) or val is None:
        return ""
    s = str(val).strip()
    if s.endswith(".0"):
        s = s[:-2]
    return s


def _normalizar_fecha_str(val) -> str:
    if pd.isna(val) or val is None or str(val).strip() == "":
        return ""
    s = str(val).strip()
    if "T" in s:
        try:
            dt = datetime.fromisoformat(s.replace("Z", "+00:00"))
            return dt.astimezone(TZ_COLOMBIA).strftime("%Y-%m-%d")
        except Exception:
            return s.split("T")[0]
    return s[:10]


def _normalizar_hora_str(val) -> str:
    if pd.isna(val) or val is None or str(val).strip() == "":
        return "00:00"
    s = str(val).strip()
    if "T" in s:
        try:
            dt = datetime.fromisoformat(s.replace("Z", "+00:00"))
            return dt.astimezone(TZ_COLOMBIA).strftime("%H:%M")
        except Exception:
            pass
    return s[:5]


def _etiqueta_mes_desde_fecha(fecha_str: str) -> str:
    f = _normalizar_fecha_str(fecha_str)
    if len(f) < 7 or "-" not in f:
        return "Sin fecha"
    partes = f.split("-")
    anio, mes = partes[0], partes[1]
    nombre_mes = MESES_NOMBRES.get(mes, mes)
    return f"{anio}-{mes} ({nombre_mes} {anio})"


def _etiqueta_mes_desde_quincena(quincena_str: str) -> str:
    mapa_abr = {
        "Ene": ("01", "Enero"), "Feb": ("02", "Febrero"), "Mar": ("03", "Marzo"),
        "Abr": ("04", "Abril"), "May": ("05", "Mayo"), "Jun": ("06", "Junio"),
        "Jul": ("07", "Julio"), "Ago": ("08", "Agosto"), "Sep": ("09", "Septiembre"),
        "Oct": ("10", "Octubre"), "Nov": ("11", "Noviembre"), "Dic": ("12", "Diciembre"),
    }
    partes = str(quincena_str).strip().split()
    if len(partes) == 3 and partes[1] in mapa_abr:
        num_m, nom_m = mapa_abr[partes[1]]
        anio = partes[2]
        return f"{anio}-{num_m} ({nom_m} {anio})"
    return str(quincena_str)


def _formatear_quincena_larga(quincena_str: str) -> tuple[str, str, str]:
    """Convierte '16-31 Nov 2026' -> ('16-31 Noviembre', 'Noviembre', '2026')."""
    partes = str(quincena_str).strip().split()
    if len(partes) == 3:
        rango, abr, anio = partes
        mes_largo = MESES_ABR_A_NOMBRE.get(abr, abr)
        return f"{rango} {mes_largo}", mes_largo, anio
    return str(quincena_str), "", str(hoy_colombia().year)


def _clave_orden_quincena(quincena_str: str) -> tuple[int, int, int]:
    """Ordena etiquetas de quincena cronológicamente (ej. 16-31 Dic 2026 < 01-15 Ene 2027)."""
    mapa_mes = {
        "Ene": 1, "Feb": 2, "Mar": 3, "Abr": 4, "May": 5, "Jun": 6,
        "Jul": 7, "Ago": 8, "Sep": 9, "Oct": 10, "Nov": 11, "Dic": 12,
    }
    partes = str(quincena_str).strip().split()
    if len(partes) == 3:
        rango, abr, anio_s = partes
        try:
            anio = int(anio_s)
        except ValueError:
            anio = 0
        mes = mapa_mes.get(abr, 0)
        dia_ini = 1 if rango.startswith("01") else 16
        return (anio, mes, dia_ini)
    return (0, 0, 0)


def normalizar_df_personal(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return pd.DataFrame(columns=COLS_PERSONAL)
    for col in COLS_PERSONAL:
        if col not in df.columns:
            df[col] = ""
    df = df[COLS_PERSONAL].copy()
    df["Cédula"] = df["Cédula"].apply(_limpiar_texto_id)
    df["PIN"] = df["PIN"].apply(lambda x: _limpiar_texto_id(x).zfill(4) if _limpiar_texto_id(x) else "")
    df["Fecha Ingreso"] = df["Fecha Ingreso"].apply(_normalizar_fecha_str)
    df["Fecha Corte"] = df["Fecha Corte"].apply(_normalizar_fecha_str)
    return df


def normalizar_df_tarifas(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return pd.DataFrame(DATOS_RESPALDO_TARIFAS, columns=COLS_TARIFAS)
    for col in COLS_TARIFAS:
        if col not in df.columns:
            df[col] = "" if col in ("Sede", "Vehículo", "Observación_Prefactura") else 0.0
    df = df[COLS_TARIFAS].copy()
    cols_num = [
        "Tarifa Día ($)", "Valor Hora Extra ($)",
        "Tarifa Fija Dom/Fest ($)", "Valor Hora Recargo Dom/Fest ($)",
        "Valor Hora Base ($)",
    ]
    for col_num in cols_num:
        df[col_num] = pd.to_numeric(df[col_num], errors="coerce").fillna(0.0).round(2)
    df["Observación_Prefactura"] = df["Observación_Prefactura"].fillna("").astype(str).str.strip()
    return df


def normalizar_df_registros(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return pd.DataFrame(columns=COLS_REGISTROS)
    for col in COLS_REGISTROS:
        if col not in df.columns:
            df[col] = 0.0 if col == "Horas Nocturnas (7pm-6am)" else ""
    df = df[COLS_REGISTROS].copy()
    df["Fecha"] = df["Fecha"].apply(_normalizar_fecha_str)
    df["Cédula"] = df["Cédula"].apply(_limpiar_texto_id)
    df = df[df["ID_Reg"].astype(str).str.strip() != ""].copy()
    for col_h in ["Ingreso", "Salida Almuerzo", "Regreso Almuerzo", "Salida Turno"]:
        df[col_h] = df[col_h].apply(_normalizar_hora_str)
    df["Día"] = pd.to_numeric(df["Día"], errors="coerce").fillna(1).astype(int)
    for col_f in ["Horas Netas", "Horas Extras", "Horas Dom/Fest", "Horas Nocturnas (7pm-6am)"]:
        df[col_f] = pd.to_numeric(df[col_f], errors="coerce").fillna(0.0).round(2)
    return df


def normalizar_df_prefactura(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return pd.DataFrame(columns=COLS_PREFACTURA)
    for col in COLS_PREFACTURA:
        if col not in df.columns:
            df[col] = ""
    df = df[COLS_PREFACTURA].copy()
    df["Cédula"] = df["Cédula"].apply(_limpiar_texto_id)
    df["Días Trabajados"] = df["Días Trabajados"].apply(_limpiar_texto_id)
    df = df[df["Quincena"].astype(str).str.strip() != ""].copy()
    for col_i in ["Días Dom/Fest", "Valor Liquidado ($)"]:
        df[col_i] = pd.to_numeric(df[col_i], errors="coerce").fillna(0).astype(int)
    for col_f in ["Cant. Días", "Horas Extras", "Horas Dom/Fest"]:
        df[col_f] = pd.to_numeric(df[col_f], errors="coerce").fillna(0.0).round(2)
    return df


def normalizar_df_usuarios_admin(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return pd.DataFrame(columns=COLS_USUARIOS_ADMIN)
    for col in COLS_USUARIOS_ADMIN:
        if col not in df.columns:
            df[col] = ""
    df = df[COLS_USUARIOS_ADMIN].copy()
    for col in COLS_USUARIOS_ADMIN:
        df[col] = df[col].apply(_limpiar_texto_id)
    return df


def leer_hoja_nube(nombre_hoja: str) -> tuple[bool, pd.DataFrame, str]:
    if not APPS_SCRIPT_URL:
        return False, pd.DataFrame(), "APPS_SCRIPT_URL no configurada en Secrets."
    try:
        resp = requests.get(APPS_SCRIPT_URL, params={"sheet": nombre_hoja}, timeout=20)
        resp.raise_for_status()
        payload = resp.json()
        if not payload.get("ok"):
            return False, pd.DataFrame(), payload.get("error", "Error desconocido en Apps Script.")
        datos = payload.get("data", [])
        return True, pd.DataFrame(datos), "OK"
    except Exception as exc:
        return False, pd.DataFrame(), str(exc)


@st.cache_data(ttl=25, show_spinner=False)
def _leer_hoja_nube_cacheada(nombre_hoja: str) -> tuple[bool, pd.DataFrame, str]:
    return leer_hoja_nube(nombre_hoja)


def guardar_fila_nube(nombre_hoja: str, row_dict: dict, usuario: str, allow_multi_sede: bool = False) -> dict:
    if not APPS_SCRIPT_URL:
        return {"ok": False, "error": "APPS_SCRIPT_URL no configurada en Secrets."}
    try:
        resp = requests.post(
            APPS_SCRIPT_URL,
            json={
                "action": "append_registro",
                "sheet": nombre_hoja,
                "row": row_dict,
                "usuario": usuario,
                "allow_multi_sede": allow_multi_sede,
            },
            timeout=20,
        )
        resp.raise_for_status()
        return resp.json()
    except Exception as exc:
        return {"ok": False, "error": str(exc)}


def actualizar_registros_en_sitio_nube(updates_list: list[dict], usuario: str) -> dict:
    if not APPS_SCRIPT_URL:
        return {"ok": False, "error": "APPS_SCRIPT_URL no configurada en Secrets."}
    try:
        resp = requests.post(
            APPS_SCRIPT_URL,
            json={
                "action": "update_registros",
                "sheet": "Registros_Diarios",
                "updates": updates_list,
                "usuario": usuario,
            },
            timeout=22,
        )
        resp.raise_for_status()
        return resp.json()
    except Exception as exc:
        return {"ok": False, "error": str(exc)}


def upsert_prefactura_nube(df: pd.DataFrame, mode: str, usuario: str) -> dict:
    if not APPS_SCRIPT_URL:
        return {"ok": False, "error": "APPS_SCRIPT_URL no configurada en Secrets."}
    try:
        registros = df.fillna("").to_dict(orient="records")
        resp = requests.post(
            APPS_SCRIPT_URL,
            json={
                "action": "upsert_prefactura",
                "sheet": "Prefactura",
                "mode": mode,
                "rows": registros,
                "usuario": usuario,
            },
            timeout=22,
        )
        resp.raise_for_status()
        return resp.json()
    except Exception as exc:
        return {"ok": False, "error": str(exc)}


def reemplazar_hoja_maestra_nube(nombre_hoja: str, df: pd.DataFrame, usuario: str) -> dict:
    if not APPS_SCRIPT_URL:
        return {"ok": False, "error": "APPS_SCRIPT_URL no configurada en Secrets."}
    try:
        registros = df.fillna("").to_dict(orient="records")
        resp = requests.post(
            APPS_SCRIPT_URL,
            json={
                "action": "replace_sheet",
                "sheet": nombre_hoja,
                "rows": registros,
                "usuario": usuario,
            },
            timeout=22,
        )
        resp.raise_for_status()
        return resp.json()
    except Exception as exc:
        return {"ok": False, "error": str(exc)}


def sincronizar_todo_desde_nube(mostrar_toast: bool = False):
    st.cache_data.clear()
    ok_p, df_p, err_p = leer_hoja_nube("Personal")
    ok_t, df_t, _ = leer_hoja_nube("Tarifas")
    ok_r, df_r, _ = leer_hoja_nube("Registros_Diarios")
    ok_f, df_f, _ = leer_hoja_nube("Prefactura")
    ok_u, df_u, _ = leer_hoja_nube("Usuarios_Admin")

    if ok_p:
        st.session_state.personal = normalizar_df_personal(df_p)
        st.session_state.nube_conectada = True
        st.session_state.nube_error = ""
    else:
        st.session_state.nube_conectada = False
        st.session_state.nube_error = err_p
        if "personal" not in st.session_state:
            st.session_state.personal = pd.DataFrame(columns=COLS_PERSONAL)

    if ok_t and not df_t.empty:
        st.session_state.tarifas = normalizar_df_tarifas(df_t)
    elif "tarifas" not in st.session_state:
        st.session_state.tarifas = pd.DataFrame(DATOS_RESPALDO_TARIFAS, columns=COLS_TARIFAS)

    if ok_r:
        st.session_state.registros_diarios = normalizar_df_registros(df_r)
        st.session_state.registros_sincronizados = True
    else:
        st.session_state.registros_sincronizados = False
        if "registros_diarios" not in st.session_state:
            st.session_state.registros_diarios = pd.DataFrame(columns=COLS_REGISTROS)

    if ok_f:
        st.session_state.prefactura_q1 = normalizar_df_prefactura(df_f)
    elif "prefactura_q1" not in st.session_state:
        st.session_state.prefactura_q1 = pd.DataFrame(columns=COLS_PREFACTURA)

    if ok_u:
        st.session_state.usuarios_admin = normalizar_df_usuarios_admin(df_u)
    elif "usuarios_admin" not in st.session_state:
        st.session_state.usuarios_admin = pd.DataFrame(columns=COLS_USUARIOS_ADMIN)

    st.session_state.ed_ver = st.session_state.get("ed_ver", 0) + 1
    st.session_state.ultima_sincro = ahora_colombia().strftime("%I:%M:%S %p")
    if mostrar_toast and ok_p:
        st.toast("Datos sincronizados con Google Sheets (Hora Colombia).", icon="☁️")


def restaurar_sesion_desde_url():
    if st.session_state.auth.get("autenticado"):
        return
    try:
        sid = st.query_params.get("sid", "")
    except Exception:
        sid = ""
    if not sid or ":" not in sid:
        return

    rol, ident = sid.split(":", 1)
    if rol == "trabajador":
        df_p = st.session_state.get("personal", pd.DataFrame())
        if not df_p.empty:
            m = df_p[(df_p["Cédula"].apply(_limpiar_texto_id) == ident) & (df_p["Estado"] == "Activo")]
            if not m.empty:
                st.session_state.auth = {
                    "autenticado": True,
                    "rol": "trabajador",
                    "nombre": m.iloc[0]["Nombre Completo"],
                    "cedula": m.iloc[0]["Cédula"],
                    "usuario": None,
                    "sede_asignada": m.iloc[0]["Sede"],
                }
    elif rol in ("admin_sergem", "encargado_punto", "auditor_canaveral"):
        df_u = st.session_state.get("usuarios_admin", pd.DataFrame())
        if not df_u.empty:
            m = df_u[
                (df_u["Rol"] == rol)
                & (df_u["Usuario"].str.lower() == ident.lower())
                & (df_u["Estado"] == "Activo")
            ]
            if not m.empty:
                st.session_state.auth = {
                    "autenticado": True,
                    "rol": rol,
                    "nombre": m.iloc[0]["Nombre_Mostrar"],
                    "cedula": None,
                    "usuario": m.iloc[0]["Usuario"],
                    "sede_asignada": m.iloc[0]["Sede_Asignada"] or "Todas",
                }


def mostrar_aviso_pendiente():
    aviso = st.session_state.pop("flash_msg", None)
    if aviso:
        nivel, texto = aviso
        if nivel == "success":
            st.success(texto)
        elif nivel == "warning":
            st.warning(texto)
        elif nivel == "error":
            st.error(texto)


# ==============================================================================
# 4. MOTOR DE CÁLCULO HORARIO, PREFACTURA, NÓMINA Y AUDITORÍA DE NOVEDADES
# ==============================================================================
def obtener_set_esquemas_por_hora() -> set[tuple[str, str]]:
    df_t = st.session_state.get("tarifas", pd.DataFrame())
    if df_t.empty or "Valor Hora Base ($)" not in df_t.columns:
        return set()
    por_hora = df_t[(df_t["Tarifa Día ($)"] == 0) & (df_t["Valor Hora Base ($)"] > 0)]
    return set(zip(por_hora["Sede"].astype(str).str.strip(), por_hora["Vehículo"].astype(str).str.strip()))


def es_esquema_por_hora(sede: str, vehiculo: str) -> bool:
    return (str(sede).strip(), str(vehiculo).strip()) in obtener_set_esquemas_por_hora()


def _es_tarifa_basico_mensual(obs_tarifa: str, vehiculo: str) -> bool:
    txt = str(obs_tarifa or "").upper()
    v = str(vehiculo or "").upper()
    if "SHOPPER" in v:
        return False
    return ("BÁSICO" in txt or "BASICO" in txt) and ("4.226.361" in txt or "MENSUAL" in txt or "CARGUERO" in txt)


def _es_media_jornada(obs_texto: str) -> bool:
    """Detecta si una marcación corresponde a Media Jornada (AM o PM)."""
    return "MEDIA JORNADA" in str(obs_texto or "").upper()


def _etiqueta_media_jornada(obs_texto: str) -> str:
    """Devuelve 'AM', 'PM' o 'AM/PM' según la observación registrada."""
    txt = str(obs_texto or "").upper()
    if "MEDIA JORNADA AM" in txt:
        return "AM"
    if "MEDIA JORNADA PM" in txt:
        return "PM"
    if "MEDIA JORNADA" in txt:
        return "AM/PM"
    return ""


def _solapamiento_minutos(ini1: datetime, fin1: datetime, ini2: datetime, fin2: datetime) -> float:
    inicio_max = max(ini1, ini2)
    fin_min = min(fin1, fin2)
    if fin_min <= inicio_max:
        return 0.0
    return (fin_min - inicio_max).total_seconds() / 60.0


def _calcular_horas_nocturnas(
    fecha_op: date,
    dt_ing: datetime,
    dt_sal_alm: datetime | None,
    dt_reg_alm: datetime | None,
    dt_sal: datetime,
    sin_almuerzo: bool = False,
) -> float:
    """Calcula horas nocturnas (7pm–6am) evitando falsos positivos cuando el turno es derecho (sin almuerzo)."""
    if sin_almuerzo or dt_sal_alm is None or dt_reg_alm is None or dt_sal_alm == dt_reg_alm:
        tramos_trabajo = [(dt_ing, dt_sal)]
    else:
        tramos_trabajo = [(dt_ing, dt_sal_alm), (dt_reg_alm, dt_sal)]

    ventanas_nocturnas = [
        (datetime.combine(fecha_op - timedelta(days=1), time(19, 0)), datetime.combine(fecha_op, time(6, 0))),
        (datetime.combine(fecha_op, time(19, 0)), datetime.combine(fecha_op + timedelta(days=1), time(6, 0))),
    ]
    min_nocturnos = 0.0
    for t_ini, t_fin in tramos_trabajo:
        if t_fin > t_ini:
            for n_ini, n_fin in ventanas_nocturnas:
                min_nocturnos += _solapamiento_minutos(t_ini, t_fin, n_ini, n_fin)
    return round(min_nocturnos / 60.0, 2)


def calcular_jornada_automatica(
    fecha_op: date,
    h_ingreso: time,
    h_sal_almuerzo: time,
    h_reg_almuerzo: time,
    h_salida: time,
    jornada_base: float = 7.0,
    por_hora: bool = False,
    sin_almuerzo: bool = False,
    media_jornada: bool = False,
) -> dict:
    dt_ing = datetime.combine(fecha_op, h_ingreso)
    dt_sal = datetime.combine(fecha_op, h_salida)
    if dt_sal < dt_ing:
        dt_sal += timedelta(days=1)

    es_turno_derecho = sin_almuerzo or media_jornada or (h_sal_almuerzo == h_reg_almuerzo)
    base_efectiva = round(float(jornada_base) / 2.0, 2) if media_jornada else float(jornada_base)

    if es_turno_derecho:
        dt_sal_alm = None
        dt_reg_alm = None
        min_almuerzo = 0.0
    else:
        dt_sal_alm = datetime.combine(fecha_op, h_sal_almuerzo)
        dt_reg_alm = datetime.combine(fecha_op, h_reg_almuerzo)
        if dt_reg_alm < dt_sal_alm:
            dt_reg_alm += timedelta(days=1)
        if dt_sal_alm < dt_ing:
            dt_sal_alm += timedelta(days=1)
            dt_reg_alm += timedelta(days=1)
        min_almuerzo = max(0.0, (dt_reg_alm - dt_sal_alm).total_seconds() / 60.0)

    min_brutos = max(0.0, (dt_sal - dt_ing).total_seconds() / 60.0)
    horas_netas = round(max(0.0, (min_brutos - min_almuerzo) / 60.0), 2)

    dia_semana = DIAS_SEMANA_ES[fecha_op.weekday()]
    es_dom_fest = (fecha_op.weekday() == 6) or (fecha_op.strftime("%Y-%m-%d") in FESTIVOS_COLOMBIA)
    tipo_dia = "Domingo / Festivo" if es_dom_fest else "Ordinario"

    if por_hora:
        horas_extras = 0.0
        horas_recargo_df = horas_netas if es_dom_fest else 0.0
    elif es_dom_fest:
        horas_extras = round(max(0.0, horas_netas - base_efectiva), 2)
        horas_recargo_df = horas_netas
    else:
        horas_extras = round(horas_netas - base_efectiva, 2)
        horas_recargo_df = 0.0

    horas_nocturnas = _calcular_horas_nocturnas(
        fecha_op, dt_ing, dt_sal_alm, dt_reg_alm, dt_sal, sin_almuerzo=es_turno_derecho
    )

    return {
        "dia_semana": dia_semana,
        "tipo_dia": tipo_dia,
        "es_dom_fest": es_dom_fest,
        "por_hora": por_hora,
        "sin_almuerzo": es_turno_derecho,
        "media_jornada": media_jornada,
        "base_efectiva": base_efectiva,
        "min_almuerzo": int(round(min_almuerzo)),
        "horas_netas": horas_netas,
        "horas_extras": horas_extras,
        "horas_recargo_df": horas_recargo_df,
        "horas_nocturnas": horas_nocturnas,
    }


def obtener_quincena_label(fecha_str: str) -> str:
    dt = datetime.strptime(fecha_str, "%Y-%m-%d")
    meses = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"]
    ultimo_dia = calendar.monthrange(dt.year, dt.month)[1]
    rango = "01-15" if dt.day <= 15 else f"16-{ultimo_dia}"
    return f"{rango} {meses[dt.month - 1]} {dt.year}"


def obtener_quincenas_cerradas(df_pref: pd.DataFrame | None = None) -> set[str]:
    """Retorna el conjunto de quincenas congeladas (base en código + cerradas desde el panel)."""
    cerradas = {q.strip() for q in QUINCENAS_CERRADAS_BASE if str(q).strip()}
    df_ref = st.session_state.get("prefactura_q1", pd.DataFrame()) if df_pref is None else df_pref
    if df_ref is not None and not df_ref.empty and "Quincena" in df_ref.columns and "Respuesta / Ajuste SERGEM" in df_ref.columns:
        mask_sello = df_ref["Respuesta / Ajuste SERGEM"].fillna("").astype(str).str.contains(
            SELLO_CIERRE_QUINCENA, case=False, regex=False
        )
        for q_val in df_ref.loc[mask_sello, "Quincena"].dropna().astype(str):
            q_clean = q_val.strip()
            if q_clean:
                cerradas.add(q_clean)
    return cerradas


def es_quincena_cerrada(quincena_str: str, df_pref: pd.DataFrame | None = None) -> bool:
    return str(quincena_str).strip() in obtener_quincenas_cerradas(df_pref)


def init_state():
    if st.session_state.get("schema_version") != SCHEMA_VERSION:
        for k in [
            "auth", "jornada_base", "tarifas", "personal",
            "registros_diarios", "prefactura_q1", "usuarios_admin",
            "nube_cargada", "ed_ver", "flash_msg", "registros_sincronizados",
        ]:
            if k in st.session_state:
                del st.session_state[k]
        st.session_state.schema_version = SCHEMA_VERSION

    if "ed_ver" not in st.session_state:
        st.session_state.ed_ver = 0

    if "auth" not in st.session_state:
        st.session_state.auth = {
            "autenticado": False,
            "rol": None,
            "nombre": None,
            "cedula": None,
            "usuario": None,
            "sede_asignada": "Todas",
        }

    if "jornada_base" not in st.session_state:
        st.session_state.jornada_base = 7.0

    if not st.session_state.get("nube_cargada"):
        sincronizar_todo_desde_nube(mostrar_toast=False)
        st.session_state.nube_cargada = True

    restaurar_sesion_desde_url()


init_state()


OPCION_OTRA_SEDE = "➕ Otro cliente / Otra sede (Especificar)"


def obtener_catalogo_sedes_canaveral(incluir_opcion_otra: bool = True) -> list[str]:
    """Devuelve exclusivamente las sedes de la operación Cañaveral (desde Tarifas) + opción de otro cliente/sede."""
    sedes_set = set()
    df_t = st.session_state.get("tarifas", pd.DataFrame())
    if not df_t.empty and "Sede" in df_t.columns:
        for s in df_t["Sede"].dropna().astype(str):
            s_clean = s.strip()
            if s_clean:
                sedes_set.add(s_clean)

    if not sedes_set:
        sedes_set.update([
            "Buenos Aires", "Buga Domicilios", "Buga Mayorista", "Calle 34",
            "Cra. 1", "Jamundí", "Palmira Mayorista", "Palmitex",
            "Pollos Villa Colombia", "Roldanillo", "Tuluá Domicilios",
            "Tuluá Mayorista", "Zarzal",
        ])

    lista = sorted(sedes_set, key=lambda x: x.lower())
    if incluir_opcion_otra:
        lista.append(OPCION_OTRA_SEDE)
    return lista


def obtener_turnos_activos_fecha(cedula: str, fecha_str: str, consultar_nube_si_vacio: bool = True) -> pd.DataFrame:
    """Devuelve los turnos activos (no rechazados) registrados por un colaborador en una fecha."""
    if consultar_nube_si_vacio and not st.session_state.get("registros_sincronizados", False):
        ok_r, df_r, _ = leer_hoja_nube("Registros_Diarios")
        if ok_r:
            st.session_state.registros_diarios = normalizar_df_registros(df_r)
            st.session_state.registros_sincronizados = True

    df_reg = st.session_state.registros_diarios
    if df_reg.empty:
        return pd.DataFrame(columns=COLS_REGISTROS)
    ced_limpia = _limpiar_texto_id(cedula)
    return df_reg[
        (df_reg["Cédula"].apply(_limpiar_texto_id) == ced_limpia)
        & (df_reg["Fecha"].apply(_normalizar_fecha_str) == fecha_str)
        & (df_reg["Validación"].astype(str).str.strip() != "Rechazado")
    ].copy()


def existe_turno_duplicado(
    cedula: str,
    fecha_str: str,
    sede: str | None = None,
    consultar_nube_si_vacio: bool = True,
) -> bool:
    coincidencias = obtener_turnos_activos_fecha(cedula, fecha_str, consultar_nube_si_vacio=consultar_nube_si_vacio)
    if coincidencias.empty:
        return False
    if sede is not None and str(sede).strip() != "":
        sede_norm = str(sede).strip().lower()
        coincidencias = coincidencias[coincidencias["Sede"].astype(str).str.strip().str.lower() == sede_norm]
    return not coincidencias.empty


def generar_siguiente_id_registro() -> str:
    df_reg = st.session_state.registros_diarios
    max_num = 0
    if not df_reg.empty and "ID_Reg" in df_reg.columns:
        for val in df_reg["ID_Reg"].astype(str):
            if val.startswith("REG-"):
                try:
                    num = int(val.replace("REG-", ""))
                    if num > max_num:
                        max_num = num
                except ValueError:
                    pass
    return f"REG-{max_num + 1:04d}"


def detectar_cruces_horario(df_registros: pd.DataFrame) -> pd.DataFrame:
    if df_registros.empty:
        return pd.DataFrame()
    activos = df_registros[df_registros["Validación"].astype(str).str.strip() != "Rechazado"].copy()
    if activos.empty:
        return pd.DataFrame()

    ya_verificados = activos["Observación / Soporte"].astype(str).str.contains(
        r"OK\s*-|VERIFICADO", case=False, regex=True, na=False
    )
    sin_resolver = activos[~ya_verificados].copy()
    dups = sin_resolver[sin_resolver.duplicated(subset=["Fecha", "Cédula"], keep=False)].sort_values(
        by=["Cédula", "Fecha", "Ingreso"]
    )
    if dups.empty:
        return pd.DataFrame()
    return dups[
        ["ID_Reg", "Fecha", "Cédula", "Mensajero", "Sede", "Vehículo", "Ingreso", "Salida Turno", "Horas Netas", "Validación", "Observación / Soporte"]
    ]


def detectar_novedades_jornada_incompleta(df_registros: pd.DataFrame) -> pd.DataFrame:
    if df_registros.empty:
        return pd.DataFrame()
    jornada_base = float(st.session_state.get("jornada_base", 7.0))
    set_por_hora = obtener_set_esquemas_por_hora()

    activos = df_registros[
        (df_registros["Validación"].astype(str).str.strip() != "Rechazado")
        & (df_registros["Tipo Día"].astype(str).str.strip() != "Domingo / Festivo")
    ].copy()
    if activos.empty:
        return pd.DataFrame()

    es_ph = activos.apply(lambda r: (str(r["Sede"]).strip(), str(r["Vehículo"]).strip()) in set_por_hora, axis=1)
    base_esperada = activos["Observación / Soporte"].apply(
        lambda obs: round(jornada_base / 2.0, 2) if _es_media_jornada(obs) else jornada_base
    )
    incompletos = activos[(~es_ph) & (activos["Horas Netas"] < base_esperada)].copy()
    if incompletos.empty:
        return pd.DataFrame()

    base_inc = incompletos["Observación / Soporte"].apply(
        lambda obs: round(jornada_base / 2.0, 2) if _es_media_jornada(obs) else jornada_base
    )
    incompletos["Faltante (h)"] = (base_inc - incompletos["Horas Netas"]).round(2)
    return incompletos[
        ["ID_Reg", "Fecha", "Día Semana", "Sede", "Cédula", "Mensajero", "Vehículo", "Ingreso", "Salida Turno", "Horas Netas", "Faltante (h)", "Observación / Soporte"]
    ].sort_values(by=["Fecha", "Mensajero"], ascending=[False, True])


def construir_tablas_nomina(df_registros: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    jornada_base = float(st.session_state.get("jornada_base", 7.0))
    set_por_hora = obtener_set_esquemas_por_hora()
    df_aprob = df_registros[df_registros["Validación"] == "Aprobado"].copy()
    if df_aprob.empty:
        return pd.DataFrame(), pd.DataFrame()

    df_pers = st.session_state.personal
    mapa_vinc = {}
    if not df_pers.empty:
        mapa_vinc = dict(zip(df_pers["Cédula"].apply(_limpiar_texto_id), df_pers["Vinculación"]))

    det_rows = []
    for _, r in df_aprob.iterrows():
        fecha_s = str(r["Fecha"]).strip()
        sede_s = str(r["Sede"]).strip()
        veh_s = str(r["Vehículo"]).strip()
        h_net = round(float(r["Horas Netas"]), 2)
        h_noc = round(float(r["Horas Nocturnas (7pm-6am)"]), 2)
        es_festivo = fecha_s in FESTIVOS_COLOMBIA
        es_domingo = (str(r["Día Semana"]).strip().lower() == "domingo") and (not es_festivo)
        por_hora = (sede_s, veh_s) in set_por_hora

        j_ord = 0.0
        bal_he_ord = 0.0
        dom_ord = 0.0
        he_dom = 0.0
        fest_ord = 0.0
        he_fest = 0.0

        es_mj = _es_media_jornada(r.get("Observación / Soporte", ""))
        base_fila = round(jornada_base / 2.0, 2) if es_mj else jornada_base

        if por_hora:
            j_ord = h_net
            bal_he_ord = 0.0
            tipo_nom = "Por Hora"
        elif es_festivo:
            fest_ord = round(min(h_net, base_fila), 2)
            he_fest = round(max(0.0, h_net - base_fila), 2)
            tipo_nom = "Festivo (½)" if es_mj else "Festivo"
        elif es_domingo:
            dom_ord = round(min(h_net, base_fila), 2)
            he_dom = round(max(0.0, h_net - base_fila), 2)
            tipo_nom = "Domingo (½)" if es_mj else "Domingo"
        else:
            j_ord = round(min(h_net, base_fila), 2)
            bal_he_ord = round(h_net - base_fila, 2)
            tipo_nom = "Ordinario (½)" if es_mj else "Ordinario"

        ced = _limpiar_texto_id(r["Cédula"])
        det_rows.append({
            "ID_Reg": r["ID_Reg"],
            "Fecha": fecha_s,
            "Día Semana": r["Día Semana"],
            "Tipo Nómina": tipo_nom,
            "Cédula": ced,
            "Mensajero": r["Mensajero"],
            "Vinculación": mapa_vinc.get(ced, "Prestación de Servicios"),
            "Sede": sede_s,
            "Vehículo": veh_s,
            "Ingreso": r["Ingreso"],
            "Salida Almuerzo": r["Salida Almuerzo"],
            "Regreso Almuerzo": r["Regreso Almuerzo"],
            "Salida Turno": r["Salida Turno"],
            "Jornada Ordinaria (h)": j_ord,
            "Balance HE Ord (h)": bal_he_ord,
            "Dominicales (h)": dom_ord,
            "HE Dominicales (h)": he_dom,
            "Festivos (h)": fest_ord,
            "HE Festivas (h)": he_fest,
            "Recargo Nocturno 7pm-6am (h)": h_noc,
            "Total Horas Netas (h)": h_net,
            "Observación / Soporte": r["Observación / Soporte"],
        })

    df_detalle = pd.DataFrame(det_rows).sort_values(by=["Mensajero", "Fecha", "Ingreso"]).reset_index(drop=True)

    tot_rows = []
    for (ced, mens, vinc), g in df_detalle.groupby(["Cédula", "Mensajero", "Vinculación"]):
        bal_he = round(g["Balance HE Ord (h)"].sum(), 2)
        he_ord_pagar = round(max(0.0, bal_he), 2)
        faltante_ord = round(abs(bal_he), 2) if bal_he < 0 else 0.0
        tot_rows.append({
            "Cédula": ced,
            "Mensajero": mens,
            "Vinculación": vinc,
            "Sedes Atendidas": ", ".join(sorted(g["Sede"].unique().tolist())),
            "Vehículos": ", ".join(sorted(g["Vehículo"].unique().tolist())),
            "Días Laborados": int(g["Fecha"].nunique()),
            "Turnos Reg.": int(len(g)),
            "Jornada Ordinaria (h)": round(g["Jornada Ordinaria (h)"].sum(), 2),
            "HE Ordinarias Netas (h)": he_ord_pagar,
            "Faltante Ord. (<7h)": faltante_ord,
            "Dominicales (h)": round(g["Dominicales (h)"].sum(), 2),
            "HE Dominicales (h)": round(g["HE Dominicales (h)"].sum(), 2),
            "Festivos (h)": round(g["Festivos (h)"].sum(), 2),
            "HE Festivas (h)": round(g["HE Festivas (h)"].sum(), 2),
            "Recargo Nocturno 7pm-6am (h)": round(g["Recargo Nocturno 7pm-6am (h)"].sum(), 2),
            "Total Horas (h)": round(g["Total Horas Netas (h)"].sum(), 2),
        })

    df_totalizado = pd.DataFrame(tot_rows).sort_values(by="Mensajero").reset_index(drop=True)
    return df_totalizado, df_detalle


def consolidar_desde_registros_aprobados() -> pd.DataFrame:
    df_reg = st.session_state.registros_diarios
    if df_reg.empty:
        return pd.DataFrame(columns=COLS_PREFACTURA)

    aprobados = df_reg[df_reg["Validación"] == "Aprobado"].copy()
    if aprobados.empty:
        return pd.DataFrame(columns=COLS_PREFACTURA)

    jornada_base = float(st.session_state.get("jornada_base", 7.0))
    aprobados["Quincena"] = aprobados["Fecha"].apply(obtener_quincena_label)

    df_tarifas = st.session_state.tarifas
    df_pers = st.session_state.personal
    df_prev_pref = st.session_state.prefactura_q1

    # Excluir quincenas cerradas/congeladas: nunca se recalculan ni se sobrescriben en Prefactura
    quincenas_cerradas = obtener_quincenas_cerradas(df_prev_pref)
    aprobados = aprobados[~aprobados["Quincena"].isin(quincenas_cerradas)].copy()
    if aprobados.empty:
        return pd.DataFrame(columns=COLS_PREFACTURA)

    filas = []
    for (quincena, cedula, mensajero, sede, vehiculo), grupo in aprobados.groupby(
        ["Quincena", "Cédula", "Mensajero", "Sede", "Vehículo"]
    ):
        dias_unicos = sorted(grupo["Día"].unique().tolist())
        dias_str = ",".join(str(d) for d in dias_unicos)

        # Cada fecha aporta 0.5 día si solo tiene Media Jornada, o 1.0 día si es jornada completa
        cant_dias = 0.0
        for _, g_fecha in grupo.groupby("Fecha"):
            pesos_f = g_fecha["Observación / Soporte"].apply(lambda o: 0.5 if _es_media_jornada(o) else 1.0)
            cant_dias += min(1.0, float(pesos_f.sum()))
        cant_dias = round(cant_dias, 2)

        dias_df = len(grupo[grupo["Tipo Día"] == "Domingo / Festivo"])
        horas_df = round(grupo[grupo["Tipo Día"] == "Domingo / Festivo"]["Horas Netas"].sum(), 2)

        match_p = df_pers[df_pers["Cédula"] == cedula]
        vinculacion = match_p.iloc[0]["Vinculación"] if not match_p.empty else "Prestación de Servicios"

        match_t = df_tarifas[(df_tarifas["Sede"] == sede) & (df_tarifas["Vehículo"] == vehiculo)]
        if match_t.empty and not df_tarifas.empty:
            match_t = df_tarifas[df_tarifas["Vehículo"] == vehiculo]
        if not match_t.empty:
            t_dia = float(match_t.iloc[0]["Tarifa Día ($)"])
            t_he = float(match_t.iloc[0]["Valor Hora Extra ($)"])
            t_df_dia = float(match_t.iloc[0]["Tarifa Fija Dom/Fest ($)"])
            t_df_hora = float(match_t.iloc[0]["Valor Hora Recargo Dom/Fest ($)"])
            t_hora_base = float(match_t.iloc[0].get("Valor Hora Base ($)", 0.0))
            obs_tarifa = str(match_t.iloc[0].get("Observación_Prefactura", ""))
        else:
            t_dia, t_he, t_df_dia, t_df_hora, t_hora_base, obs_tarifa = 173000.0, 25800.0, 0.0, 28900.0, 0.0, ""

        g_ord = grupo[grupo["Tipo Día"] != "Domingo / Festivo"]
        g_df = grupo[grupo["Tipo Día"] == "Domingo / Festivo"]

        cant_dias_ord = 0.0
        for _, g_fecha in g_ord.groupby("Fecha"):
            pesos_f = g_fecha["Observación / Soporte"].apply(lambda o: 0.5 if _es_media_jornada(o) else 1.0)
            cant_dias_ord += min(1.0, float(pesos_f.sum()))
        cant_dias_ord = round(cant_dias_ord, 2)

        es_basico = _es_tarifa_basico_mensual(obs_tarifa, vehiculo)
        es_por_hora = (t_dia == 0 and t_hora_base > 0)
        es_van_dom_a_dom = (t_df_dia == 0 and t_df_hora == 0)

        # Regla de apoyo esporádico en Moto/Shopper: si labora <= 2 días ordinarios y hace domingos/festivos,
        # los domingos/festivos se cobran solo por hora dominical sin sumar día base ordinario adicional.
        es_apoyo_esporadico_df = (
            (not es_basico)
            and (not es_por_hora)
            and (not es_van_dom_a_dom)
            and (dias_df > 0)
            and (cant_dias_ord <= 2.0)
        )

        if es_apoyo_esporadico_df:
            dias_a_cobrar = cant_dias_ord
            if not g_ord.empty:
                dias_str = ",".join(str(d) for d in sorted(g_ord["Día"].unique().tolist()))
        else:
            dias_a_cobrar = 15.0 if (es_basico and cant_dias >= 10) else cant_dias

        def _base_fila_obs(obs_val):
            return round(jornada_base / 2.0, 2) if _es_media_jornada(obs_val) else jornada_base

        if not g_ord.empty:
            bases_ord = g_ord["Observación / Soporte"].apply(_base_fila_obs)
            bal_he_ord = round((g_ord["Horas Netas"] - bases_ord).sum(), 2)
        else:
            bal_he_ord = 0.0

        if not g_df.empty:
            bases_df = g_df["Observación / Soporte"].apply(_base_fila_obs)
            he_df_exceso = round((g_df["Horas Netas"] - bases_df).clip(lower=0.0).sum(), 2)
        else:
            he_df_exceso = 0.0

        if t_dia == 0 and t_hora_base > 0:
            he_total = 0.0
            balance_he = 0.0
            horas_netas_total = round(grupo["Horas Netas"].sum(), 2)
            valor_total = int(round(horas_netas_total * t_hora_base))
        elif t_df_dia == 0 and t_df_hora == 0:
            balance_he = round(bal_he_ord + he_df_exceso, 2)
            he_total = max(0.0, balance_he)
            valor_total = int(round((dias_a_cobrar * t_dia) + (he_total * t_he)))
        else:
            balance_he = bal_he_ord
            he_total = max(0.0, balance_he)
            valor_total = int(
                round((dias_a_cobrar * t_dia) + (dias_df * t_df_dia) + (he_total * t_he) + (horas_df * t_df_hora))
            )

        obs_fabian = ""
        if es_basico and cant_dias >= 10:
            resp_sergem = "Liquidado por Básico Quincenal (15 días) + recargos/extras."
        elif es_apoyo_esporadico_df:
            resp_sergem = "Liquidado apoyo esporádico (días ordinarios + horas dom/fest sin día base adicional)."
        elif balance_he < 0:
            resp_sergem = f"Liquidado (faltante ordinario de {abs(balance_he):.2f}h compensado contra extras)."
        else:
            resp_sergem = f"Liquidado automáticamente desde marcaciones aprobadas (base {jornada_base:.1f}h)."
        est_aud = "Pendiente"

        if not df_prev_pref.empty:
            prev_match = df_prev_pref[
                (df_prev_pref["Quincena"] == quincena)
                & (df_prev_pref["Sede"] == sede)
                & (df_prev_pref["Cédula"] == cedula)
                & (df_prev_pref["Vehículo"] == vehiculo)
            ]
            if not prev_match.empty:
                obs_fabian = prev_match.iloc[0]["Observación Cañaveral (Fabián)"]
                if prev_match.iloc[0]["Respuesta / Ajuste SERGEM"]:
                    resp_sergem = prev_match.iloc[0]["Respuesta / Ajuste SERGEM"]
                est_aud = prev_match.iloc[0]["Estado Auditoría"]

        filas.append(
            {
                "Quincena": quincena,
                "Sede": sede,
                "Cédula": cedula,
                "Mensajero": mensajero,
                "Vehículo": vehiculo,
                "Vinculación": vinculacion,
                "Días Trabajados": dias_str,
                "Cant. Días": dias_a_cobrar,
                "Horas Extras": he_total,
                "Días Dom/Fest": dias_df,
                "Horas Dom/Fest": horas_df,
                "Valor Liquidado ($)": valor_total,
                "Observación Cañaveral (Fabián)": obs_fabian,
                "Respuesta / Ajuste SERGEM": resp_sergem,
                "Estado Auditoría": est_aud,
            }
        )

    df_calc = pd.DataFrame(filas, columns=COLS_PREFACTURA)

    # Preservar filas cargadas manualmente en Prefactura (sin marcaciones diarias aprobadas que las reemplacen)
    if not df_prev_pref.empty:
        claves_calc = set(
            zip(
                df_calc["Quincena"].astype(str).str.strip(),
                df_calc["Sede"].astype(str).str.strip(),
                df_calc["Cédula"].apply(_limpiar_texto_id),
                df_calc["Vehículo"].astype(str).str.strip(),
            )
        )
        for _, r_prev in df_prev_pref.iterrows():
            resp_p = str(r_prev.get("Respuesta / Ajuste SERGEM", "") or "")
            k_prev = (
                str(r_prev.get("Quincena", "")).strip(),
                str(r_prev.get("Sede", "")).strip(),
                _limpiar_texto_id(r_prev.get("Cédula", "")),
                str(r_prev.get("Vehículo", "")).strip(),
            )
            if (
                k_prev[0]
                and k_prev[0] not in quincenas_cerradas
                and k_prev not in claves_calc
                and "Liquidado directo en Prefactura" in resp_p
            ):
                df_calc = pd.concat([df_calc, pd.DataFrame([r_prev[COLS_PREFACTURA].to_dict()])], ignore_index=True)

    return df_calc


# ==============================================================================
# 5. GENERADORES DE EXCEL OFICIALES (RESUMEN EJECUTIVO + PREFACTURA POR GRUPOS)
# ==============================================================================
def _clasificar_grupo_prefactura(sede: str) -> str:
    s = str(sede).strip().upper()
    if "BUGA MAYORISTA" in s:
        return "PRE-FACTURA MAYORISTA BUGA"
    if "PALMIRA MAYORISTA" in s:
        return "PRE-FACTURA MAYORISTA PALMIRA"
    if "TULUÁ MAYORISTA" in s or "TULUA MAYORISTA" in s:
        return "PRE-FACTURA MAYORISTA TULUA"
    if "ZARZAL" in s:
        return "PRE-FACTURA ZARZAL"
    if "ROLDANILLO" in s:
        return "PRE-FACTURA ROLDANILLO"
    if "POLLO" in s or "VILLANUEVA" in s or "COOTRAEMCALI" in s:
        return "PRE-FACTURA POLLOS"
    return "PRE-FACTURA OTROS"


def _etiquetas_servicio_v1(vehiculo: str, es_basico: bool = False) -> tuple[str, str]:
    v = str(vehiculo).strip().lower()
    if "van" in v:
        return "Van con Conductor", ("Básico Quincenal" if es_basico else "Valor día Vehículo")
    if "shopper" in v:
        return "Shopper Tiempo Completo", "Básico Shopper (Días)"
    if "carguero" in v:
        return "Conductores Moto Carguero", ("Básico Quincenal" if es_basico else "Valor día Moto Carguero")
    return "Mensajero con Moto", "Valor día Moto"


def _desglosar_filas_formato_v1(df_pref_grupo: pd.DataFrame, df_diario: pd.DataFrame, df_tarifas: pd.DataFrame) -> list[dict]:
    filas_v1 = []
    if df_pref_grupo.empty:
        return filas_v1

    df_d_norm = normalizar_df_registros(df_diario) if (df_diario is not None and not df_diario.empty) else pd.DataFrame(columns=COLS_REGISTROS)
    df_d = df_d_norm[df_d_norm["Validación"] == "Aprobado"].copy() if not df_d_norm.empty else pd.DataFrame(columns=COLS_REGISTROS)
    if not df_d.empty:
        df_d["_Q"] = df_d["Fecha"].apply(obtener_quincena_label)

    for _, row in df_pref_grupo.sort_values(by=["Sede", "Mensajero", "Quincena"]).iterrows():
        quincena = str(row["Quincena"])
        q_larga, mes_largo, anio = _formatear_quincena_larga(quincena)
        sede = str(row["Sede"])
        ced = _limpiar_texto_id(row["Cédula"])
        mensajero = str(row["Mensajero"])
        vehiculo = str(row["Vehículo"])
        obs_can = str(row.get("Observación Cañaveral (Fabián)", "") or "")
        resp_sg = str(row.get("Respuesta / Ajuste SERGEM", "") or "")
        est_aud = str(row.get("Estado Auditoría", "Pendiente") or "Pendiente")

        match_t = df_tarifas[(df_tarifas["Sede"] == sede) & (df_tarifas["Vehículo"] == vehiculo)]
        if not match_t.empty:
            t_dia = float(match_t.iloc[0]["Tarifa Día ($)"])
            t_he = float(match_t.iloc[0]["Valor Hora Extra ($)"])
            t_df_dia = float(match_t.iloc[0]["Tarifa Fija Dom/Fest ($)"])
            t_df_hora = float(match_t.iloc[0]["Valor Hora Recargo Dom/Fest ($)"])
            t_hora_base = float(match_t.iloc[0].get("Valor Hora Base ($)", 0.0))
            obs_tarifa = str(match_t.iloc[0].get("Observación_Prefactura", ""))
        else:
            t_dia, t_he, t_df_dia, t_df_hora, t_hora_base, obs_tarifa = 173000.0, 25800.0, 0.0, 28900.0, 0.0, ""

        es_basico = _es_tarifa_basico_mensual(obs_tarifa, vehiculo)
        tipo_serv, det_dia = _etiquetas_servicio_v1(vehiculo, es_basico=es_basico)

        sub_d = pd.DataFrame()
        if not df_d.empty:
            sub_d = df_d[
                (df_d["_Q"] == quincena)
                & (df_d["Sede"] == sede)
                & (df_d["Cédula"] == ced)
                & (df_d["Vehículo"] == vehiculo)
            ]

        dias_str = str(row["Días Trabajados"])
        fecha_servicio_gral = f"{dias_str} de {mes_largo} de {anio}" if mes_largo else dias_str

        es_ajuste_directo = "LIQUIDADO DIRECTO EN PREFACTURA" in resp_sg.upper()

        if t_dia == 0 and t_hora_base > 0:
            if es_ajuste_directo or sub_d.empty:
                horas_tot = round(float(row["Valor Liquidado ($)"]) / t_hora_base, 2)
            else:
                horas_tot = round(sub_d["Horas Netas"].sum(), 2)
            filas_v1.append({
                "FECHA DEL SERVICIO": fecha_servicio_gral,
                "QUINCENA": q_larga,
                "SEDE": sede,
                "COLABORADOR": mensajero,
                "TIPO DE SERVICIO": tipo_serv,
                "DETALLE": "Servicio Entrega de Pollos",
                "CANTIDAD": horas_tot,
                "VR UNIDAD": t_hora_base,
                "OBSERVACIÓN CAÑAVERAL": obs_can,
                "RESPUESTA SERGEM": resp_sg,
                "ESTADO AUDITORÍA": est_aud,
            })
            continue

        cant_dias = round(float(row["Cant. Días"]), 2)
        he_tot = round(float(row["Horas Extras"]), 2)
        h_df_tot = round(float(row["Horas Dom/Fest"]), 2)
        es_van_dom_a_dom = (t_df_dia == 0 and t_df_hora == 0)

        # 1) Días base: separar automáticamente días completos vs. medias jornadas (AM/PM) con sus fechas exactas
        if cant_dias > 0:
            if not es_basico and not sub_d.empty and "Fecha" in sub_d.columns:
                sub_d_dias = (
                    sub_d[sub_d["Tipo Día"] != "Domingo / Festivo"]
                    if (not es_van_dom_a_dom and h_df_tot > 0 and cant_dias <= 2.0)
                    else sub_d
                )
                if not sub_d_dias.empty:
                    mask_mj = sub_d_dias["Observación / Soporte"].apply(_es_media_jornada)
                    sub_mj = sub_d_dias[mask_mj].sort_values(by="Fecha")
                    sub_full = sub_d_dias[~mask_mj]
                else:
                    sub_mj = pd.DataFrame()
                    sub_full = pd.DataFrame()
            else:
                sub_mj = pd.DataFrame()
                sub_full = pd.DataFrame()

            usar_desglose_mj = False
            if not sub_mj.empty:
                fechas_full_set_chk = set(sub_full["Fecha"].unique().tolist()) if not sub_full.empty else set()
                n_mj_solo = sum(1 for f_mj in sub_mj["Fecha"].astype(str) if f_mj not in fechas_full_set_chk)
                dias_desglosados_chk = round(len(fechas_full_set_chk) + 0.5 * n_mj_solo, 2)
                if not es_ajuste_directo and abs(dias_desglosados_chk - cant_dias) <= 0.01:
                    usar_desglose_mj = True

            if usar_desglose_mj:
                # Días completos (excluyendo fechas que solo tuvieron media jornada)
                fechas_full = sorted(sub_full["Día"].unique().tolist()) if not sub_full.empty else []
                if fechas_full:
                    f_full_txt = f"{','.join(str(x) for x in fechas_full)} de {mes_largo} de {anio}" if mes_largo else ",".join(str(x) for x in fechas_full)
                    filas_v1.append({
                        "FECHA DEL SERVICIO": f_full_txt,
                        "QUINCENA": q_larga,
                        "SEDE": sede,
                        "COLABORADOR": mensajero,
                        "TIPO DE SERVICIO": tipo_serv,
                        "DETALLE": det_dia,
                        "CANTIDAD": len(fechas_full),
                        "VR UNIDAD": t_dia,
                        "OBSERVACIÓN CAÑAVERAL": obs_can,
                        "RESPUESTA SERGEM": resp_sg,
                        "ESTADO AUDITORÍA": est_aud,
                    })

                # Una línea por cada Media Jornada con su fecha exacta y turno (AM / PM)
                fechas_full_set = set(sub_full["Fecha"].unique().tolist()) if not sub_full.empty else set()
                for _, rmj in sub_mj.iterrows():
                    if str(rmj["Fecha"]) in fechas_full_set:
                        continue
                    f_dt = datetime.strptime(str(rmj["Fecha"]), "%Y-%m-%d")
                    dia_sem_min = str(rmj["Día Semana"]).lower()
                    mes_f = MESES_NOMBRES.get(f"{f_dt.month:02d}", mes_largo)
                    f_mj_txt = f"{dia_sem_min}, {f_dt.day} de {mes_f} de {f_dt.year}"
                    etq_mj = _etiqueta_media_jornada(rmj.get("Observación / Soporte", ""))
                    det_mj = f"Media Jornada {etq_mj} ({vehiculo})".strip()
                    filas_v1.append({
                        "FECHA DEL SERVICIO": f_mj_txt,
                        "QUINCENA": q_larga,
                        "SEDE": sede,
                        "COLABORADOR": mensajero,
                        "TIPO DE SERVICIO": tipo_serv,
                        "DETALLE": det_mj,
                        "CANTIDAD": 0.5,
                        "VR UNIDAD": t_dia,
                        "OBSERVACIÓN CAÑAVERAL": obs_can if not fechas_full else "",
                        "RESPUESTA SERGEM": resp_sg if not fechas_full else f"Media jornada {etq_mj} ({rmj['Ingreso']}-{rmj['Salida Turno']})",
                        "ESTADO AUDITORÍA": est_aud,
                    })
            else:
                filas_v1.append({
                    "FECHA DEL SERVICIO": fecha_servicio_gral,
                    "QUINCENA": q_larga,
                    "SEDE": sede,
                    "COLABORADOR": mensajero,
                    "TIPO DE SERVICIO": tipo_serv,
                    "DETALLE": det_dia,
                    "CANTIDAD": cant_dias,
                    "VR UNIDAD": t_dia,
                    "OBSERVACIÓN CAÑAVERAL": obs_can,
                    "RESPUESTA SERGEM": resp_sg,
                    "ESTADO AUDITORÍA": est_aud,
                })

        # 2) Horas Extras: mostrar SOLO los días exactos donde el colaborador generó horas extras (>0)
        if he_tot > 0:
            if not sub_d.empty:
                if es_van_dom_a_dom:
                    sub_he = sub_d[sub_d["Horas Extras"] > 0]
                else:
                    sub_he = sub_d[(sub_d["Tipo Día"] != "Domingo / Festivo") & (sub_d["Horas Extras"] > 0)]
                d_he_list = sorted(sub_he["Día"].unique().tolist())
                if d_he_list:
                    fecha_he_txt = f"{','.join(str(x) for x in d_he_list)} de {mes_largo} de {anio}" if mes_largo else ",".join(str(x) for x in d_he_list)
                else:
                    fecha_he_txt = fecha_servicio_gral
            else:
                fecha_he_txt = fecha_servicio_gral

            filas_v1.append({
                "FECHA DEL SERVICIO": fecha_he_txt,
                "QUINCENA": q_larga,
                "SEDE": sede,
                "COLABORADOR": mensajero,
                "TIPO DE SERVICIO": tipo_serv,
                "DETALLE": "Horas Extras",
                "CANTIDAD": he_tot,
                "VR UNIDAD": t_he,
                "OBSERVACIÓN CAÑAVERAL": "",
                "RESPUESTA SERGEM": "",
                "ESTADO AUDITORÍA": est_aud,
            })

        # 3) Recargo Dominical / Festivo (con fecha exacta si coincide con Registros_Diarios; si fue ajustado en Prefactura, respeta el valor consolidado exacto)
        if not es_van_dom_a_dom and h_df_tot > 0 and t_df_hora > 0:
            sub_df = (
                sub_d[sub_d["Tipo Día"] == "Domingo / Festivo"].sort_values(by="Fecha")
                if (not sub_d.empty and "Fecha" in sub_d.columns)
                else pd.DataFrame()
            )
            coincide_df_diario = (
                (not es_ajuste_directo)
                and (not sub_df.empty)
                and (abs(round(float(sub_df["Horas Netas"].sum()), 2) - h_df_tot) <= 0.01)
            )
            if coincide_df_diario:
                for _, rdf in sub_df.iterrows():
                    f_dt = datetime.strptime(str(rdf["Fecha"]), "%Y-%m-%d")
                    dia_sem_min = str(rdf["Día Semana"]).lower()
                    mes_f = MESES_NOMBRES.get(f"{f_dt.month:02d}", mes_largo)
                    f_df_txt = f"{dia_sem_min}, {f_dt.day} de {mes_f} de {f_dt.year}"
                    filas_v1.append({
                        "FECHA DEL SERVICIO": f_df_txt,
                        "QUINCENA": q_larga,
                        "SEDE": sede,
                        "COLABORADOR": mensajero,
                        "TIPO DE SERVICIO": tipo_serv,
                        "DETALLE": f"Valor Hora Dominical {vehiculo}",
                        "CANTIDAD": round(float(rdf["Horas Netas"]), 2),
                        "VR UNIDAD": t_df_hora,
                        "OBSERVACIÓN CAÑAVERAL": "",
                        "RESPUESTA SERGEM": "",
                        "ESTADO AUDITORÍA": est_aud,
                    })
            else:
                filas_v1.append({
                    "FECHA DEL SERVICIO": fecha_servicio_gral,
                    "QUINCENA": q_larga,
                    "SEDE": sede,
                    "COLABORADOR": mensajero,
                    "TIPO DE SERVICIO": tipo_serv,
                    "DETALLE": f"Valor Hora Dominical {vehiculo}",
                    "CANTIDAD": h_df_tot,
                    "VR UNIDAD": t_df_hora,
                    "OBSERVACIÓN CAÑAVERAL": "",
                    "RESPUESTA SERGEM": "",
                    "ESTADO AUDITORÍA": est_aud,
                })

    return filas_v1


def _escribir_hoja_v1(wb, nombre_hoja: str, filas_v1: list[dict], periodo_txt: str) -> int:
    ws = wb.create_sheet(title=nombre_hoja)
    ws.views.sheetView[0].showGridLines = True

    thin_gray = Side(style="thin", color="CBD5E0")
    med_navy = Side(style="medium", color="0F2942")
    border_cell = Border(left=thin_gray, right=thin_gray, top=thin_gray, bottom=thin_gray)
    border_total = Border(left=thin_gray, right=thin_gray, top=med_navy, bottom=med_navy)

    fill_navy = PatternFill(start_color="0F2942", end_color="0F2942", fill_type="solid")
    fill_audit_hdr = PatternFill(start_color="1E4E79", end_color="1E4E79", fill_type="solid")
    fill_banner_sub = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
    fill_zebra = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    fill_sub = PatternFill(start_color="EBF8FF", end_color="EBF8FF", fill_type="solid")

    ws.row_dimensions[1].height = 38
    ws.merge_cells("B1:I1")
    ws["B1"] = "SUPERTIENDAS CAÑAVERAL S.A.S. — PREFACTURA DE OPERACIÓN LOGÍSTICA"
    ws["B1"].font = Font(name="Calibri", size=13, bold=True, color="0F2942")
    ws["B1"].alignment = Alignment(horizontal="center", vertical="center")

    ws.merge_cells("J1:L1")
    ws["J1"] = nombre_hoja.replace("PRE-FACTURA ", "")
    ws["J1"].font = Font(name="Calibri", size=11, bold=True, color="1E4E79")
    ws["J1"].alignment = Alignment(horizontal="center", vertical="center")

    if RUTA_LOGO_SERGEM and RUTA_LOGO_SERGEM.exists():
        try:
            img_top = XLImage(str(RUTA_LOGO_SERGEM))
            img_top.height = 40
            img_top.width = 112
            ws.add_image(img_top, "A1")
        except Exception:
            ws["A1"] = "SERGEM S.A.S."
            ws["A1"].font = Font(name="Calibri", size=11, bold=True, color="D32F2F")
    else:
        ws["A1"] = "SERGEM S.A.S."
        ws["A1"].font = Font(name="Calibri", size=11, bold=True, color="D32F2F")

    ws.row_dimensions[2].height = 22
    ws.merge_cells("A2:L2")
    ws["A2"] = (
        f"PROVEEDOR: SERGEM MENSAJERÍA S.A.S. (NIT 900.561.833-1)   |   "
        f"CORTE: {periodo_txt}   |   "
        f"Generado: {ahora_colombia().strftime('%d/%m/%Y %I:%M %p')} (CO)"
    )
    ws["A2"].font = Font(name="Calibri", size=9.5, italic=True, color="334155")
    ws["A2"].fill = fill_banner_sub
    ws["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

    es_pollos = "POLLOS" in nombre_hoja
    headers = [
        "FECHA DEL SERVICIO",
        "QUINCENA",
        "SEDE",
        "COLABORADOR",
        "TIPO DE SERVICIO",
        "DETALLE",
        "CANTIDAD HORAS" if es_pollos else "CANTIDAD",
        "VR UNIDAD HORA" if es_pollos else "VR UNIDAD",
        "VR TOTAL",
        "OBSERVACIÓN CAÑAVERAL",
        "RESPUESTA SERGEM",
        "ESTADO AUDITORÍA",
    ]
    ws.row_dimensions[3].height = 26
    for c_idx, h_txt in enumerate(headers, start=1):
        cell = ws.cell(row=3, column=c_idx, value=h_txt)
        cell.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        cell.fill = fill_audit_hdr if c_idx >= 10 else fill_navy
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border_cell

    row_curr = 4
    for idx_item, item in enumerate(filas_v1):
        ws.row_dimensions[row_curr].height = 21
        es_par = (idx_item % 2 == 1)

        ws.cell(row=row_curr, column=1, value=item["FECHA DEL SERVICIO"]).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws.cell(row=row_curr, column=2, value=item["QUINCENA"]).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(row=row_curr, column=3, value=item["SEDE"]).alignment = Alignment(horizontal="left", vertical="center")
        ws.cell(row=row_curr, column=4, value=item["COLABORADOR"]).alignment = Alignment(horizontal="left", vertical="center")
        ws.cell(row=row_curr, column=5, value=item["TIPO DE SERVICIO"]).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(row=row_curr, column=6, value=item["DETALLE"]).alignment = Alignment(horizontal="center", vertical="center")

        cant_val = float(item["CANTIDAD"])
        c_cant = ws.cell(row=row_curr, column=7, value=int(cant_val) if cant_val.is_integer() else round(cant_val, 2))
        c_cant.alignment = Alignment(horizontal="center", vertical="center")
        c_cant.number_format = "#,##0" if cant_val.is_integer() else "#,##0.00"

        c_unit = ws.cell(row=row_curr, column=8, value=item["VR UNIDAD"])
        c_unit.alignment = Alignment(horizontal="right", vertical="center")
        c_unit.number_format = '"$"#,##0'

        c_tot = ws.cell(row=row_curr, column=9, value=f"=ROUND(G{row_curr}*H{row_curr},0)")
        c_tot.alignment = Alignment(horizontal="right", vertical="center")
        c_tot.number_format = '"$"#,##0'

        ws.cell(row=row_curr, column=10, value=item["OBSERVACIÓN CAÑAVERAL"]).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws.cell(row=row_curr, column=11, value=item["RESPUESTA SERGEM"]).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

        est_val = str(item.get("ESTADO AUDITORÍA", "Pendiente"))
        c_est = ws.cell(row=row_curr, column=12, value=est_val)
        c_est.alignment = Alignment(horizontal="center", vertical="center")

        for c_i in range(1, 13):
            cell_i = ws.cell(row=row_curr, column=c_i)
            cell_i.font = Font(name="Calibri", size=10, bold=(c_i == 9), color="0F2942" if c_i == 9 else "1A202C")
            cell_i.border = border_cell
            if es_par and c_i < 12:
                cell_i.fill = fill_zebra

        if est_val == "Autorizado":
            c_est.fill = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")
            c_est.font = Font(name="Calibri", size=10, bold=True, color="166534")
        elif est_val == "Con Observación":
            c_est.fill = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
            c_est.font = Font(name="Calibri", size=10, bold=True, color="991B1B")
        elif est_val == "Ajustado":
            c_est.fill = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
            c_est.font = Font(name="Calibri", size=10, bold=True, color="92400E")
        else:
            c_est.fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
            c_est.font = Font(name="Calibri", size=10, bold=True, color="475569")

        row_curr += 1

    sub_row = row_curr
    ws.row_dimensions[sub_row].height = 24
    ws.merge_cells(f"A{sub_row}:H{sub_row}")
    ws[f"A{sub_row}"] = f"SUB-TOTAL {nombre_hoja.replace('PRE-FACTURA ', '')}"
    ws[f"A{sub_row}"].font = Font(name="Calibri", size=11, bold=True, color="0F2942")
    ws[f"A{sub_row}"].alignment = Alignment(horizontal="right", vertical="center", indent=1)

    c_sub_val = ws.cell(row=sub_row, column=9, value=f"=SUM(I4:I{sub_row - 1})" if sub_row > 4 else 0)
    c_sub_val.font = Font(name="Calibri", size=11, bold=True, color="0F2942")
    c_sub_val.number_format = '"$"#,##0'
    c_sub_val.alignment = Alignment(horizontal="right", vertical="center")

    ws.merge_cells(f"J{sub_row}:L{sub_row}")
    for c_i in range(1, 13):
        ws.cell(row=sub_row, column=c_i).fill = fill_sub
        ws.cell(row=sub_row, column=c_i).border = border_total

    anchos = [36, 18, 20, 30, 22, 24, 13, 15, 16, 28, 30, 18]
    for idx, w in enumerate(anchos, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w
    if sub_row > 4:
        ws.auto_filter.ref = f"A3:L{sub_row - 1}"
    ws.freeze_panes = "A4"
    return sub_row


def _escribir_hoja_resumen_ejecutivo(
    wb,
    resumen_grupos: list[dict],
    df_prefactura: pd.DataFrame,
    periodo_txt: str,
):
    ws = wb.create_sheet(title="RESUMEN_EJECUTIVO", index=0)
    ws.views.sheetView[0].showGridLines = True

    thin_gray = Side(style="thin", color="CBD5E0")
    med_navy = Side(style="medium", color="0F2942")
    border_cell = Border(left=thin_gray, right=thin_gray, top=thin_gray, bottom=thin_gray)
    border_total = Border(left=thin_gray, right=thin_gray, top=med_navy, bottom=med_navy)

    fill_navy = PatternFill(start_color="0F2942", end_color="0F2942", fill_type="solid")
    fill_blue = PatternFill(start_color="1E4E79", end_color="1E4E79", fill_type="solid")
    fill_banner_sub = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
    fill_zebra = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    fill_sub = PatternFill(start_color="EBF8FF", end_color="EBF8FF", fill_type="solid")

    ws.row_dimensions[1].height = 40
    ws.merge_cells("B1:E1")
    ws["B1"] = "RESUMEN EJECUTIVO DE PREFACTURACIÓN — SUPERTIENDAS CAÑAVERAL S.A.S."
    ws["B1"].font = Font(name="Calibri", size=13, bold=True, color="0F2942")
    ws["B1"].alignment = Alignment(horizontal="center", vertical="center")

    if RUTA_LOGO_SERGEM and RUTA_LOGO_SERGEM.exists():
        try:
            img_top = XLImage(str(RUTA_LOGO_SERGEM))
            img_top.height = 40
            img_top.width = 112
            ws.add_image(img_top, "A1")
        except Exception:
            ws["A1"] = "SERGEM S.A.S."
            ws["A1"].font = Font(name="Calibri", size=11, bold=True, color="D32F2F")
    else:
        ws["A1"] = "SERGEM S.A.S."
        ws["A1"].font = Font(name="Calibri", size=11, bold=True, color="D32F2F")

    ws.row_dimensions[2].height = 22
    ws.merge_cells("A2:E2")
    ws["A2"] = (
        f"PROVEEDOR: SERGEM MENSAJERÍA S.A.S. (NIT 900.561.833-1)  |  "
        f"CORTE: {periodo_txt}  |  Generado: {ahora_colombia().strftime('%d/%m/%Y %I:%M %p')} (CO)"
    )
    ws["A2"].font = Font(name="Calibri", size=9.5, italic=True, color="334155")
    ws["A2"].fill = fill_banner_sub
    ws["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

    ws.row_dimensions[4].height = 24
    ws.merge_cells("A4:E4")
    ws["A4"] = "1. CONSOLIDADO GENERAL POR GRUPO DE FACTURACIÓN"
    ws["A4"].font = Font(name="Calibri", size=11, bold=True, color="0F2942")
    ws["A4"].alignment = Alignment(horizontal="left", vertical="center")

    headers_g = ["GRUPO / PESTAÑA", "CONCEPTOS", "COLABORADORES", "SUB-TOTAL ($)", "% PARTICIPACIÓN"]
    ws.row_dimensions[5].height = 25
    for c_idx, h_txt in enumerate(headers_g, start=1):
        c = ws.cell(row=5, column=c_idx, value=h_txt)
        c.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        c.fill = fill_navy
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border_cell

    start_r = 6
    tot_r = start_r + len(resumen_grupos)

    for idx_g, g in enumerate(resumen_grupos):
        r = start_r + idx_g
        ws.row_dimensions[r].height = 22
        nombre_hoja = g["hoja"]
        sub_row_hoja = g["sub_row"]

        ws.cell(row=r, column=1, value=nombre_hoja.replace("PRE-FACTURA ", "")).alignment = Alignment(horizontal="left", vertical="center")
        c_lin = ws.cell(row=r, column=2, value=g["lineas"])
        c_lin.alignment = Alignment(horizontal="center", vertical="center")
        c_lin.number_format = "#,##0"

        c_col = ws.cell(row=r, column=3, value=g["colaboradores"])
        c_col.alignment = Alignment(horizontal="center", vertical="center")
        c_col.number_format = "#,##0"

        c_val = ws.cell(row=r, column=4, value=f"='{nombre_hoja}'!I{sub_row_hoja}")
        c_val.alignment = Alignment(horizontal="right", vertical="center")
        c_val.number_format = '"$"#,##0'

        c_pct = ws.cell(row=r, column=5, value=f"=IF($D${tot_r}>0, D{r}/$D${tot_r}, 0)")
        c_pct.alignment = Alignment(horizontal="center", vertical="center")
        c_pct.number_format = "0.0%"

        for c_i in range(1, 6):
            cell_i = ws.cell(row=r, column=c_i)
            cell_i.font = Font(name="Calibri", size=10, bold=(c_i == 4), color="0F2942" if c_i == 4 else "1A202C")
            cell_i.border = border_cell
            if idx_g % 2 == 1:
                cell_i.fill = fill_zebra

    ws.row_dimensions[tot_r].height = 26
    ws.cell(row=tot_r, column=1, value="TOTAL GENERAL PREFACTURA").alignment = Alignment(horizontal="left", vertical="center")
    c_t_lin = ws.cell(row=tot_r, column=2, value=f"=SUM(B{start_r}:B{tot_r - 1})")
    c_t_lin.alignment = Alignment(horizontal="center", vertical="center")
    c_t_lin.number_format = "#,##0"

    c_t_col = ws.cell(row=tot_r, column=3, value=int(df_prefactura["Cédula"].nunique()) if not df_prefactura.empty else 0)
    c_t_col.alignment = Alignment(horizontal="center", vertical="center")
    c_t_col.number_format = "#,##0"

    c_t_val = ws.cell(row=tot_r, column=4, value=f"=SUM(D{start_r}:D{tot_r - 1})")
    c_t_val.alignment = Alignment(horizontal="right", vertical="center")
    c_t_val.number_format = '"$"#,##0'

    c_t_pct = ws.cell(row=tot_r, column=5, value=f"=SUM(E{start_r}:E{tot_r - 1})")
    c_t_pct.alignment = Alignment(horizontal="center", vertical="center")
    c_t_pct.number_format = "0.0%"

    for c_i in range(1, 6):
        c = ws.cell(row=tot_r, column=c_i)
        c.font = Font(name="Calibri", size=11, bold=True, color="0F2942")
        c.fill = fill_sub
        c.border = border_total

    aud_title_r = tot_r + 2
    ws.row_dimensions[aud_title_r].height = 24
    ws.merge_cells(f"A{aud_title_r}:E{aud_title_r}")
    ws[f"A{aud_title_r}"] = "2. ESTADO DE AUDITORÍA Y AUTORIZACIÓN"
    ws[f"A{aud_title_r}"].font = Font(name="Calibri", size=11, bold=True, color="0F2942")
    ws[f"A{aud_title_r}"].alignment = Alignment(horizontal="left", vertical="center")

    aud_hdr_r = aud_title_r + 1
    ws.row_dimensions[aud_hdr_r].height = 24
    headers_a = ["ESTADO AUDITORÍA", "ÍTEMS", "", "VALOR LIQUIDADO ($)", "% DEL TOTAL"]
    ws.merge_cells(f"B{aud_hdr_r}:C{aud_hdr_r}")
    for c_idx, h_txt in enumerate(headers_a, start=1):
        if c_idx == 3:
            continue
        c = ws.cell(row=aud_hdr_r, column=c_idx, value=h_txt)
        c.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        c.fill = fill_blue
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border_cell
    ws.cell(row=aud_hdr_r, column=3).border = border_cell
    ws.cell(row=aud_hdr_r, column=3).fill = fill_blue

    estados_orden = ["Autorizado", "Ajustado", "Con Observación", "Pendiente"]
    colores_est = {
        "Autorizado": ("DCFCE7", "166534"),
        "Ajustado": ("FEF3C7", "92400E"),
        "Con Observación": ("FEE2E2", "991B1B"),
        "Pendiente": ("F1F5F9", "475569"),
    }

    aud_start_r = aud_hdr_r + 1
    aud_tot_r = aud_start_r + len(estados_orden)

    for idx_e, est in enumerate(estados_orden):
        r = aud_start_r + idx_e
        ws.row_dimensions[r].height = 21
        if not df_prefactura.empty:
            sub_e = df_prefactura[df_prefactura["Estado Auditoría"] == est]
            cant_e = len(sub_e)
            val_e = int(sub_e["Valor Liquidado ($)"].sum())
        else:
            cant_e, val_e = 0, 0

        ws.merge_cells(f"B{r}:C{r}")
        c_est = ws.cell(row=r, column=1, value=est)
        bg_c, fg_c = colores_est[est]
        c_est.fill = PatternFill(start_color=bg_c, end_color=bg_c, fill_type="solid")
        c_est.font = Font(name="Calibri", size=10, bold=True, color=fg_c)
        c_est.alignment = Alignment(horizontal="center", vertical="center")
        c_est.border = border_cell

        c_cnt = ws.cell(row=r, column=2, value=cant_e)
        c_cnt.alignment = Alignment(horizontal="center", vertical="center")
        c_cnt.number_format = "#,##0"
        c_cnt.font = Font(name="Calibri", size=10)
        c_cnt.border = border_cell
        ws.cell(row=r, column=3).border = border_cell

        c_v = ws.cell(row=r, column=4, value=val_e)
        c_v.alignment = Alignment(horizontal="right", vertical="center")
        c_v.number_format = '"$"#,##0'
        c_v.font = Font(name="Calibri", size=10, bold=True, color="0F2942")
        c_v.border = border_cell

        c_p = ws.cell(row=r, column=5, value=f"=IF($D${aud_tot_r}>0, D{r}/$D${aud_tot_r}, 0)")
        c_p.alignment = Alignment(horizontal="center", vertical="center")
        c_p.number_format = "0.0%"
        c_p.font = Font(name="Calibri", size=10)
        c_p.border = border_cell

    ws.row_dimensions[aud_tot_r].height = 24
    ws.merge_cells(f"B{aud_tot_r}:C{aud_tot_r}")
    ws.cell(row=aud_tot_r, column=1, value="TOTAL AUDITORÍA").alignment = Alignment(horizontal="left", vertical="center")
    ws.cell(row=aud_tot_r, column=2, value=f"=SUM(B{aud_start_r}:B{aud_tot_r - 1})").alignment = Alignment(horizontal="center", vertical="center")
    c_av = ws.cell(row=aud_tot_r, column=4, value=f"=SUM(D{aud_start_r}:D{aud_tot_r - 1})")
    c_av.alignment = Alignment(horizontal="right", vertical="center")
    c_av.number_format = '"$"#,##0'
    c_ap = ws.cell(row=aud_tot_r, column=5, value=f"=SUM(E{aud_start_r}:E{aud_tot_r - 1})")
    c_ap.alignment = Alignment(horizontal="center", vertical="center")
    c_ap.number_format = "0.0%"

    for c_i in range(1, 6):
        c = ws.cell(row=aud_tot_r, column=c_i)
        c.font = Font(name="Calibri", size=10.5, bold=True, color="0F2942")
        c.fill = fill_sub
        c.border = border_total

    if len(resumen_grupos) > 0:
        chart = BarChart()
        chart.type = "col"
        chart.style = 10
        chart.title = "Prefacturación por Grupo ($ COP)"
        chart.y_axis.title = "Valor ($)"
        chart.x_axis.title = "Grupo"
        data_ref = Reference(ws, min_col=4, min_row=5, max_row=tot_r - 1)
        cats_ref = Reference(ws, min_col=1, min_row=6, max_row=tot_r - 1)
        chart.add_data(data_ref, titles_from_data=True)
        chart.set_categories(cats_ref)
        chart.legend = None
        chart.width = 17
        chart.height = 11.5
        if chart.series:
            chart.series[0].graphicalProperties.solidFill = "1E4E79"
        ws.add_chart(chart, "G4")

    for idx, w in enumerate([30, 14, 16, 20, 18], start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w
    ws.freeze_panes = "A4"


def _escribir_hoja_desglose_otros(
    wb,
    df_pref_otros: pd.DataFrame,
    sub_row_otros: int,
    periodo_txt: str,
):
    ws = wb.create_sheet(title="DESGLOSE_OTROS", index=1)
    ws.views.sheetView[0].showGridLines = True

    thin_gray = Side(style="thin", color="CBD5E0")
    med_navy = Side(style="medium", color="0F2942")
    border_cell = Border(left=thin_gray, right=thin_gray, top=thin_gray, bottom=thin_gray)
    border_total = Border(left=thin_gray, right=thin_gray, top=med_navy, bottom=med_navy)

    fill_navy = PatternFill(start_color="0F2942", end_color="0F2942", fill_type="solid")
    fill_banner_sub = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
    fill_zebra = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    fill_sub = PatternFill(start_color="EBF8FF", end_color="EBF8FF", fill_type="solid")

    ws.row_dimensions[1].height = 40
    ws.merge_cells("B1:E1")
    ws["B1"] = "DESGLOSE POR SEDE — PRE-FACTURA OTROS"
    ws["B1"].font = Font(name="Calibri", size=13, bold=True, color="0F2942")
    ws["B1"].alignment = Alignment(horizontal="center", vertical="center")

    if RUTA_LOGO_SERGEM and RUTA_LOGO_SERGEM.exists():
        try:
            img_top = XLImage(str(RUTA_LOGO_SERGEM))
            img_top.height = 40
            img_top.width = 112
            ws.add_image(img_top, "A1")
        except Exception:
            ws["A1"] = "SERGEM S.A.S."
            ws["A1"].font = Font(name="Calibri", size=11, bold=True, color="D32F2F")
    else:
        ws["A1"] = "SERGEM S.A.S."
        ws["A1"].font = Font(name="Calibri", size=11, bold=True, color="D32F2F")

    ws.row_dimensions[2].height = 22
    ws.merge_cells("A2:E2")
    ws["A2"] = (
        f"PROVEEDOR: SERGEM MENSAJERÍA S.A.S. (NIT 900.561.833-1)  |  "
        f"CORTE: {periodo_txt}  |  Fuente: PRE-FACTURA OTROS"
    )
    ws["A2"].font = Font(name="Calibri", size=9.5, italic=True, color="334155")
    ws["A2"].fill = fill_banner_sub
    ws["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

    ws.row_dimensions[4].height = 24
    ws.merge_cells("A4:E4")
    ws["A4"] = "CONSOLIDADO DE TODAS LAS SEDES INCLUIDAS EN OTROS"
    ws["A4"].font = Font(name="Calibri", size=11, bold=True, color="0F2942")
    ws["A4"].alignment = Alignment(horizontal="left", vertical="center")

    headers = ["SEDE", "CONCEPTOS", "COLABORADORES", "SUB-TOTAL ($)", "% PARTICIPACIÓN"]
    ws.row_dimensions[5].height = 25
    for c_idx, h_txt in enumerate(headers, start=1):
        c = ws.cell(row=5, column=c_idx, value=h_txt)
        c.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        c.fill = fill_navy
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border_cell

    sedes_otros = (
        sorted(df_pref_otros["Sede"].dropna().astype(str).str.strip().unique().tolist())
        if not df_pref_otros.empty
        else []
    )
    last_data_row = max(4, sub_row_otros - 1)
    start_r = 6
    tot_r = start_r + len(sedes_otros)

    for idx_s, sede in enumerate(sedes_otros):
        r = start_r + idx_s
        ws.row_dimensions[r].height = 22
        sub_s = df_pref_otros[df_pref_otros["Sede"].astype(str).str.strip() == sede]
        colab_s = int(sub_s["Cédula"].nunique())

        ws.cell(row=r, column=1, value=sede).alignment = Alignment(horizontal="left", vertical="center")

        c_lin = ws.cell(
            row=r,
            column=2,
            value=f"=COUNTIF('PRE-FACTURA OTROS'!$C$4:$C${last_data_row}, A{r})" if sub_row_otros > 4 else 0,
        )
        c_lin.alignment = Alignment(horizontal="center", vertical="center")
        c_lin.number_format = "#,##0"

        c_col = ws.cell(row=r, column=3, value=colab_s)
        c_col.alignment = Alignment(horizontal="center", vertical="center")
        c_col.number_format = "#,##0"

        c_val = ws.cell(
            row=r,
            column=4,
            value=(
                f"=SUMIF('PRE-FACTURA OTROS'!$C$4:$C${last_data_row}, A{r}, 'PRE-FACTURA OTROS'!$I$4:$I${last_data_row})"
                if sub_row_otros > 4
                else 0
            ),
        )
        c_val.alignment = Alignment(horizontal="right", vertical="center")
        c_val.number_format = '"$"#,##0'

        c_pct = ws.cell(row=r, column=5, value=f"=IF($D${tot_r}>0, D{r}/$D${tot_r}, 0)")
        c_pct.alignment = Alignment(horizontal="center", vertical="center")
        c_pct.number_format = "0.0%"

        for c_i in range(1, 6):
            cell_i = ws.cell(row=r, column=c_i)
            cell_i.font = Font(name="Calibri", size=10, bold=(c_i == 4), color="0F2942" if c_i == 4 else "1A202C")
            cell_i.border = border_cell
            if idx_s % 2 == 1:
                cell_i.fill = fill_zebra

    ws.row_dimensions[tot_r].height = 26
    ws.cell(row=tot_r, column=1, value="TOTAL PRE-FACTURA OTROS").alignment = Alignment(horizontal="left", vertical="center")
    c_t_lin = ws.cell(row=tot_r, column=2, value=f"=SUM(B{start_r}:B{tot_r - 1})" if sedes_otros else 0)
    c_t_lin.alignment = Alignment(horizontal="center", vertical="center")
    c_t_lin.number_format = "#,##0"

    c_t_col = ws.cell(row=tot_r, column=3, value=int(df_pref_otros["Cédula"].nunique()) if not df_pref_otros.empty else 0)
    c_t_col.alignment = Alignment(horizontal="center", vertical="center")
    c_t_col.number_format = "#,##0"

    c_t_val = ws.cell(row=tot_r, column=4, value=f"=SUM(D{start_r}:D{tot_r - 1})" if sedes_otros else 0)
    c_t_val.alignment = Alignment(horizontal="right", vertical="center")
    c_t_val.number_format = '"$"#,##0'

    c_t_pct = ws.cell(row=tot_r, column=5, value=f"=SUM(E{start_r}:E{tot_r - 1})" if sedes_otros else 0)
    c_t_pct.alignment = Alignment(horizontal="center", vertical="center")
    c_t_pct.number_format = "0.0%"

    for c_i in range(1, 6):
        c = ws.cell(row=tot_r, column=c_i)
        c.font = Font(name="Calibri", size=11, bold=True, color="0F2942")
        c.fill = fill_sub
        c.border = border_total

    if len(sedes_otros) > 0:
        chart = BarChart()
        chart.type = "col"
        chart.style = 10
        chart.title = "Desglose por Sede — OTROS ($ COP)"
        chart.y_axis.title = "Valor ($)"
        chart.x_axis.title = "Sede"
        data_ref = Reference(ws, min_col=4, min_row=5, max_row=tot_r - 1)
        cats_ref = Reference(ws, min_col=1, min_row=6, max_row=tot_r - 1)
        chart.add_data(data_ref, titles_from_data=True)
        chart.set_categories(cats_ref)
        chart.legend = None
        chart.width = 18
        chart.height = 11.5
        if chart.series:
            chart.series[0].graphicalProperties.solidFill = "1E4E79"
        ws.add_chart(chart, "G4")

    for idx, w in enumerate([30, 14, 16, 20, 18], start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w
    ws.freeze_panes = "A4"


def _escribir_hoja_resumen_mayoristas(
    wb,
    resumen_grupos: list[dict],
    df_pref_demas: pd.DataFrame,
    periodo_txt: str,
):
    ws = wb.create_sheet(title="RESUMEN_MAYORISTAS", index=2)
    ws.views.sheetView[0].showGridLines = True

    thin_gray = Side(style="thin", color="CBD5E0")
    med_navy = Side(style="medium", color="0F2942")
    border_cell = Border(left=thin_gray, right=thin_gray, top=thin_gray, bottom=thin_gray)
    border_total = Border(left=thin_gray, right=thin_gray, top=med_navy, bottom=med_navy)

    fill_navy = PatternFill(start_color="0F2942", end_color="0F2942", fill_type="solid")
    fill_banner_sub = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
    fill_zebra = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    fill_sub = PatternFill(start_color="EBF8FF", end_color="EBF8FF", fill_type="solid")

    ws.row_dimensions[1].height = 40
    ws.merge_cells("B1:E1")
    ws["B1"] = "RESUMEN MAYORISTAS, MUNICIPIOS Y POLLOS"
    ws["B1"].font = Font(name="Calibri", size=13, bold=True, color="0F2942")
    ws["B1"].alignment = Alignment(horizontal="center", vertical="center")

    if RUTA_LOGO_SERGEM and RUTA_LOGO_SERGEM.exists():
        try:
            img_top = XLImage(str(RUTA_LOGO_SERGEM))
            img_top.height = 40
            img_top.width = 112
            ws.add_image(img_top, "A1")
        except Exception:
            ws["A1"] = "SERGEM S.A.S."
            ws["A1"].font = Font(name="Calibri", size=11, bold=True, color="D32F2F")
    else:
        ws["A1"] = "SERGEM S.A.S."
        ws["A1"].font = Font(name="Calibri", size=11, bold=True, color="D32F2F")

    ws.row_dimensions[2].height = 22
    ws.merge_cells("A2:E2")
    ws["A2"] = (
        f"PROVEEDOR: SERGEM MENSAJERÍA S.A.S. (NIT 900.561.833-1)  |  "
        f"CORTE: {periodo_txt}  |  Mayorista Buga, Palmira, Tuluá, Zarzal, Roldanillo y Pollos"
    )
    ws["A2"].font = Font(name="Calibri", size=9.5, italic=True, color="334155")
    ws["A2"].fill = fill_banner_sub
    ws["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

    ws.row_dimensions[4].height = 24
    ws.merge_cells("A4:E4")
    ws["A4"] = "CONSOLIDADO DE SEDES ESPECÍFICAS (EXCLUYE OTROS)"
    ws["A4"].font = Font(name="Calibri", size=11, bold=True, color="0F2942")
    ws["A4"].alignment = Alignment(horizontal="left", vertical="center")

    headers = ["GRUPO / PESTAÑA", "CONCEPTOS", "COLABORADORES", "SUB-TOTAL ($)", "% PARTICIPACIÓN"]
    ws.row_dimensions[5].height = 25
    for c_idx, h_txt in enumerate(headers, start=1):
        c = ws.cell(row=5, column=c_idx, value=h_txt)
        c.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        c.fill = fill_navy
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border_cell

    grupos_demas = [g for g in resumen_grupos if g["hoja"] != "PRE-FACTURA OTROS"]
    start_r = 6
    tot_r = start_r + len(grupos_demas)

    for idx_g, g in enumerate(grupos_demas):
        r = start_r + idx_g
        ws.row_dimensions[r].height = 22
        nombre_hoja = g["hoja"]
        sub_row_hoja = g["sub_row"]

        ws.cell(row=r, column=1, value=nombre_hoja.replace("PRE-FACTURA ", "")).alignment = Alignment(horizontal="left", vertical="center")
        c_lin = ws.cell(row=r, column=2, value=g["lineas"])
        c_lin.alignment = Alignment(horizontal="center", vertical="center")
        c_lin.number_format = "#,##0"

        c_col = ws.cell(row=r, column=3, value=g["colaboradores"])
        c_col.alignment = Alignment(horizontal="center", vertical="center")
        c_col.number_format = "#,##0"

        c_val = ws.cell(row=r, column=4, value=f"='{nombre_hoja}'!I{sub_row_hoja}")
        c_val.alignment = Alignment(horizontal="right", vertical="center")
        c_val.number_format = '"$"#,##0'

        c_pct = ws.cell(row=r, column=5, value=f"=IF($D${tot_r}>0, D{r}/$D${tot_r}, 0)")
        c_pct.alignment = Alignment(horizontal="center", vertical="center")
        c_pct.number_format = "0.0%"

        for c_i in range(1, 6):
            cell_i = ws.cell(row=r, column=c_i)
            cell_i.font = Font(name="Calibri", size=10, bold=(c_i == 4), color="0F2942" if c_i == 4 else "1A202C")
            cell_i.border = border_cell
            if idx_g % 2 == 1:
                cell_i.fill = fill_zebra

    ws.row_dimensions[tot_r].height = 26
    ws.cell(row=tot_r, column=1, value="TOTAL DEMÁS SEDES").alignment = Alignment(horizontal="left", vertical="center")
    c_t_lin = ws.cell(row=tot_r, column=2, value=f"=SUM(B{start_r}:B{tot_r - 1})" if grupos_demas else 0)
    c_t_lin.alignment = Alignment(horizontal="center", vertical="center")
    c_t_lin.number_format = "#,##0"

    c_t_col = ws.cell(row=tot_r, column=3, value=int(df_pref_demas["Cédula"].nunique()) if not df_pref_demas.empty else 0)
    c_t_col.alignment = Alignment(horizontal="center", vertical="center")
    c_t_col.number_format = "#,##0"

    c_t_val = ws.cell(row=tot_r, column=4, value=f"=SUM(D{start_r}:D{tot_r - 1})" if grupos_demas else 0)
    c_t_val.alignment = Alignment(horizontal="right", vertical="center")
    c_t_val.number_format = '"$"#,##0'

    c_t_pct = ws.cell(row=tot_r, column=5, value=f"=SUM(E{start_r}:E{tot_r - 1})" if grupos_demas else 0)
    c_t_pct.alignment = Alignment(horizontal="center", vertical="center")
    c_t_pct.number_format = "0.0%"

    for c_i in range(1, 6):
        c = ws.cell(row=tot_r, column=c_i)
        c.font = Font(name="Calibri", size=11, bold=True, color="0F2942")
        c.fill = fill_sub
        c.border = border_total

    if len(grupos_demas) > 0:
        chart = BarChart()
        chart.type = "col"
        chart.style = 10
        chart.title = "Prefacturación — Mayoristas, Municipios y Pollos ($ COP)"
        chart.y_axis.title = "Valor ($)"
        chart.x_axis.title = "Grupo"
        data_ref = Reference(ws, min_col=4, min_row=5, max_row=tot_r - 1)
        cats_ref = Reference(ws, min_col=1, min_row=6, max_row=tot_r - 1)
        chart.add_data(data_ref, titles_from_data=True)
        chart.set_categories(cats_ref)
        chart.legend = None
        chart.width = 17
        chart.height = 11.5
        if chart.series:
            chart.series[0].graphicalProperties.solidFill = "1E4E79"
        ws.add_chart(chart, "G4")

    for idx, w in enumerate([30, 14, 16, 20, 18], start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w
    ws.freeze_panes = "A4"


def _escribir_hoja_tarifas_liquidacion(
    wb,
    df_tarifas: pd.DataFrame,
    periodo_txt: str,
):
    ws = wb.create_sheet(title="TARIFAS_LIQUIDACION", index=3)
    ws.views.sheetView[0].showGridLines = True

    thin_gray = Side(style="thin", color="CBD5E0")
    border_cell = Border(left=thin_gray, right=thin_gray, top=thin_gray, bottom=thin_gray)

    fill_navy = PatternFill(start_color="0F2942", end_color="0F2942", fill_type="solid")
    fill_banner_sub = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
    fill_zebra = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")

    ws.row_dimensions[1].height = 38
    ws.merge_cells("B1:H1")
    ws["B1"] = "MATRIZ DE TARIFAS APLICADAS EN LA LIQUIDACIÓN"
    ws["B1"].font = Font(name="Calibri", size=13, bold=True, color="0F2942")
    ws["B1"].alignment = Alignment(horizontal="center", vertical="center")

    if RUTA_LOGO_SERGEM and RUTA_LOGO_SERGEM.exists():
        try:
            img_top = XLImage(str(RUTA_LOGO_SERGEM))
            img_top.height = 40
            img_top.width = 112
            ws.add_image(img_top, "A1")
        except Exception:
            ws["A1"] = "SERGEM S.A.S."
            ws["A1"].font = Font(name="Calibri", size=11, bold=True, color="D32F2F")
    else:
        ws["A1"] = "SERGEM S.A.S."
        ws["A1"].font = Font(name="Calibri", size=11, bold=True, color="D32F2F")

    ws.row_dimensions[2].height = 22
    ws.merge_cells("A2:H2")
    ws["A2"] = (
        f"PROVEEDOR: SERGEM MENSAJERÍA S.A.S. (NIT 900.561.833-1)  |  "
        f"CORTE: {periodo_txt}  |  Tarifas vigentes utilizadas para el cálculo"
    )
    ws["A2"].font = Font(name="Calibri", size=9.5, italic=True, color="334155")
    ws["A2"].fill = fill_banner_sub
    ws["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

    headers = COLS_TARIFAS
    ws.row_dimensions[3].height = 26
    for c_idx, h_txt in enumerate(headers, start=1):
        c = ws.cell(row=3, column=c_idx, value=h_txt)
        c.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        c.fill = fill_navy
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border_cell

    df_t_norm = normalizar_df_tarifas(df_tarifas.copy())
    row_curr = 4
    for _, r_t in df_t_norm.iterrows():
        ws.row_dimensions[row_curr].height = 21
        es_par = ((row_curr - 4) % 2 == 1)

        ws.cell(row=row_curr, column=1, value=str(r_t["Sede"])).alignment = Alignment(horizontal="left", vertical="center")
        ws.cell(row=row_curr, column=2, value=str(r_t["Vehículo"])).alignment = Alignment(horizontal="center", vertical="center")

        for c_i, col_name in enumerate(COLS_TARIFAS[2:7], start=3):
            c_num = ws.cell(row=row_curr, column=c_i, value=float(r_t[col_name]))
            c_num.alignment = Alignment(horizontal="right", vertical="center")
            c_num.number_format = '"$"#,##0.00'

        ws.cell(row=row_curr, column=8, value=str(r_t["Observación_Prefactura"])).alignment = Alignment(
            horizontal="left", vertical="center", wrap_text=True
        )

        for c_i in range(1, 9):
            cell_i = ws.cell(row=row_curr, column=c_i)
            cell_i.font = Font(name="Calibri", size=10, color="1A202C")
            cell_i.border = border_cell
            if es_par:
                cell_i.fill = fill_zebra

        row_curr += 1

    anchos = [24, 16, 17, 19, 22, 26, 19, 52]
    for idx, w in enumerate(anchos, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w
    if row_curr > 4:
        ws.auto_filter.ref = f"A3:H{row_curr - 1}"
    ws.freeze_panes = "A4"


def generar_excel_prefactura(df_prefactura: pd.DataFrame, df_diario: pd.DataFrame, ocultar_nocturnas: bool = False) -> bytes:
    output = io.BytesIO()
    df_diario_exp = df_diario.copy()
    if ocultar_nocturnas and "Horas Nocturnas (7pm-6am)" in df_diario_exp.columns:
        df_diario_exp = df_diario_exp.drop(columns=["Horas Nocturnas (7pm-6am)"])

    df_tarifas = st.session_state.get("tarifas", pd.DataFrame(DATOS_RESPALDO_TARIFAS, columns=COLS_TARIFAS))

    orden_pestanas = [
        "PRE-FACTURA OTROS",
        "PRE-FACTURA MAYORISTA BUGA",
        "PRE-FACTURA MAYORISTA PALMIRA",
        "PRE-FACTURA MAYORISTA TULUA",
        "PRE-FACTURA ZARZAL",
        "PRE-FACTURA ROLDANILLO",
        "PRE-FACTURA POLLOS",
    ]

    df_work = df_prefactura.copy()
    if not df_work.empty:
        df_work["_Grupo_Hoja"] = df_work["Sede"].apply(_clasificar_grupo_prefactura)
        quincenas_unicas = sorted(df_work["Quincena"].astype(str).unique().tolist(), key=_clave_orden_quincena)
        periodo_txt = " / ".join(quincenas_unicas).upper()
    else:
        periodo_txt = hoy_colombia().strftime("%B %Y").upper()

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        wb = writer.book
        resumen_grupos = []
        sub_row_otros = 4

        for nombre_hoja in orden_pestanas:
            if not df_work.empty:
                df_sub = df_work[df_work["_Grupo_Hoja"] == nombre_hoja].drop(columns=["_Grupo_Hoja"])
            else:
                df_sub = pd.DataFrame(columns=df_prefactura.columns)
            filas_v1 = _desglosar_filas_formato_v1(df_sub, df_diario, df_tarifas)
            sub_row = _escribir_hoja_v1(wb, nombre_hoja, filas_v1, periodo_txt)
            if nombre_hoja == "PRE-FACTURA OTROS":
                sub_row_otros = sub_row
            resumen_grupos.append({
                "hoja": nombre_hoja,
                "lineas": len(filas_v1),
                "colaboradores": int(df_sub["Cédula"].nunique()) if not df_sub.empty else 0,
                "sub_row": sub_row,
            })

        _escribir_hoja_resumen_ejecutivo(wb, resumen_grupos, df_prefactura, periodo_txt)

        df_pref_otros = (
            df_work[df_work["_Grupo_Hoja"] == "PRE-FACTURA OTROS"].drop(columns=["_Grupo_Hoja"])
            if not df_work.empty
            else pd.DataFrame(columns=df_prefactura.columns)
        )
        df_pref_demas = (
            df_work[df_work["_Grupo_Hoja"] != "PRE-FACTURA OTROS"].drop(columns=["_Grupo_Hoja"])
            if not df_work.empty
            else pd.DataFrame(columns=df_prefactura.columns)
        )

        _escribir_hoja_desglose_otros(wb, df_pref_otros, sub_row_otros, periodo_txt)
        _escribir_hoja_resumen_mayoristas(wb, resumen_grupos, df_pref_demas, periodo_txt)
        _escribir_hoja_tarifas_liquidacion(wb, df_tarifas, periodo_txt)

        df_diario_exp.to_excel(writer, index=False, sheet_name="Respaldo_Auditoria_Diaria", startrow=2)

    return output.getvalue()

def generar_excel_nomina_interna(
    df_totalizado: pd.DataFrame,
    df_detalle: pd.DataFrame,
    df_cruces: pd.DataFrame,
    df_incompletas: pd.DataFrame,
    periodo_label: str,
) -> bytes:
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_totalizado.to_excel(writer, index=False, sheet_name="Nomina_Totalizada", startrow=3)
        df_detalle.to_excel(writer, index=False, sheet_name="Nomina_Detalle_Diario", startrow=2)
        if not df_cruces.empty:
            df_cruces.to_excel(writer, index=False, sheet_name="Alertas_Cruces_Horario", startrow=2)
        if not df_incompletas.empty:
            df_incompletas.to_excel(writer, index=False, sheet_name="Novedades_Jornada_Incompleta", startrow=2)

        wb = writer.book
        navy_fill = PatternFill(start_color="0F2942", end_color="0F2942", fill_type="solid")
        blue_fill = PatternFill(start_color="1E4E79", end_color="1E4E79", fill_type="solid")
        tot_fill = PatternFill(start_color="EBF8FF", end_color="EBF8FF", fill_type="solid")
        thin_border = Border(
            left=Side(style="thin", color="CBD5E0"),
            right=Side(style="thin", color="CBD5E0"),
            top=Side(style="thin", color="CBD5E0"),
            bottom=Side(style="thin", color="CBD5E0"),
        )

        ws = wb["Nomina_Totalizada"]
        last_col_letter = get_column_letter(len(df_totalizado.columns))
        ws.merge_cells(f"A1:{last_col_letter}1")
        ws["A1"] = f"SERGEM S.A.S. — NÓMINA INTERNA TOTALIZADA ({periodo_label})"
        ws["A1"].font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
        ws["A1"].fill = navy_fill
        ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[1].height = 28

        ws.merge_cells(f"A2:{last_col_letter}2")
        ws["A2"] = f"Generado el {ahora_colombia().strftime('%d/%m/%Y %I:%M %p')} (Hora Colombia) | Jornada Ordinaria, HE, Dominicales, Festivos y Recargos Nocturnos (7pm-6am)"
        ws["A2"].font = Font(name="Calibri", size=10, italic=True, color="1E4E79")
        ws.row_dimensions[2].height = 20

        for c_idx in range(1, len(df_totalizado.columns) + 1):
            cell = ws.cell(row=4, column=c_idx)
            cell.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
            cell.fill = blue_fill
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = thin_border
            ws.column_dimensions[get_column_letter(c_idx)].width = 16
        ws.column_dimensions["B"].width = 30
        ws.column_dimensions["C"].width = 22
        ws.column_dimensions["D"].width = 24
        ws.row_dimensions[4].height = 28
        ws.freeze_panes = "A5"

        for r_idx in range(5, 5 + len(df_totalizado)):
            for c_idx in range(1, len(df_totalizado.columns) + 1):
                cell = ws.cell(row=r_idx, column=c_idx)
                cell.font = Font(name="Calibri", size=10)
                cell.border = thin_border
                if c_idx == 1:
                    cell.number_format = "@"
                elif c_idx >= 8:
                    cell.number_format = "0.00"

        tot_r = 5 + len(df_totalizado)
        ws.cell(row=tot_r, column=2, value="TOTAL GENERAL NÓMINA:").font = Font(bold=True)
        for c_idx in range(6, len(df_totalizado.columns) + 1):
            col_l = get_column_letter(c_idx)
            c_tot = ws.cell(row=tot_r, column=c_idx, value=f"=SUM({col_l}5:{col_l}{tot_r - 1})")
            c_tot.font = Font(bold=True, color="0F2942")
            if c_idx >= 8:
                c_tot.number_format = "0.00"
        for c_idx in range(1, len(df_totalizado.columns) + 1):
            ws.cell(row=tot_r, column=c_idx).fill = tot_fill
            ws.cell(row=tot_r, column=c_idx).border = thin_border

        ws_det = wb["Nomina_Detalle_Diario"]
        last_det_l = get_column_letter(len(df_detalle.columns))
        ws_det.merge_cells(f"A1:{last_det_l}1")
        ws_det["A1"] = f"DETALLE DIARIO DE TURNOS Y RECARGOS PARA NÓMINA ({periodo_label})"
        ws_det["A1"].font = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
        ws_det["A1"].fill = navy_fill
        ws_det.row_dimensions[1].height = 24
        for c_idx in range(1, len(df_detalle.columns) + 1):
            cell = ws_det.cell(row=3, column=c_idx)
            cell.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
            cell.fill = blue_fill
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = thin_border
            ws_det.column_dimensions[get_column_letter(c_idx)].width = 15
        ws_det.column_dimensions["F"].width = 28
        ws_det.column_dimensions["V"].width = 36
        ws_det.freeze_panes = "A4"

    return output.getvalue()


# ==============================================================================
# 6. PANTALLA DE INICIO DE SESIÓN
# ==============================================================================
def render_login():
    render_encabezado_corporativo(mostrar_badges=False)

    if not st.session_state.get("nube_conectada", False):
        st.error(
            f"⚠️ Sin conexión con Google Sheets ({st.session_state.get('nube_error', 'Verifica APPS_SCRIPT_URL en Secrets')}). "
            "Revisa la configuración antes de operar."
        )

    col_esp1, col_centro, col_esp2 = st.columns([1, 1.45, 1])
    with col_centro:
        st.markdown("### 🔐 Iniciar Sesión")
        perfil_login = st.selectbox(
            "Selecciona tu perfil de acceso:",
            [
                "👷 Trabajador / Mensajero (Marcación de Turno)",
                "📋 Encargado de Punto (Validación Diaria)",
                "🔐 Administración SERGEM (Contraseña Maestra)",
                "👨‍💼 Auditoría Cañaveral (Sr. Fabián)",
            ],
        )

        if perfil_login.startswith("👷"):
            with st.form("login_trabajador"):
                cedula_in = st.text_input("Número de Cédula (sin puntos):", placeholder="Digita tu cédula")
                pin_in = st.text_input("PIN / Contraseña personal:", type="password", placeholder="4 dígitos")
                submit_trab = st.form_submit_button("Ingresar a mi Turno", use_container_width=True, type="primary")
                estado_login_placeholder = st.empty()

                if submit_trab:
                    ced_limpia = _limpiar_texto_id(cedula_in.replace(".", ""))
                    pin_limpio = _limpiar_texto_id(pin_in)

                    if not ced_limpia or not pin_limpio:
                        st.warning("⚠️ Por favor digita tu número de cédula y tu PIN antes de ingresar.")
                    else:
                        df_p = st.session_state.personal
                        match = df_p[
                            (df_p["Cédula"].apply(_limpiar_texto_id) == ced_limpia)
                            & (df_p["PIN"].apply(_limpiar_texto_id) == pin_limpio)
                        ]
                        if match.empty:
                            estado_login_placeholder.markdown(
                                '<div class="login-loading-box">⏳ Verificando credenciales en línea, por favor espere...</div>',
                                unsafe_allow_html=True,
                            )
                            sincronizar_todo_desde_nube(mostrar_toast=False)
                            df_p = st.session_state.personal
                            match = df_p[
                                (df_p["Cédula"].apply(_limpiar_texto_id) == ced_limpia)
                                & (df_p["PIN"].apply(_limpiar_texto_id) == pin_limpio)
                            ]
                            estado_login_placeholder.empty()

                        if match.empty:
                            st.error("Cédula o PIN incorrectos. Verifica con Administración SERGEM.")
                        elif match.iloc[0]["Estado"] != "Activo":
                            st.warning("Este usuario figura como Liquidado / Retirado y no puede registrar turnos.")
                        else:
                            st.session_state.auth = {
                                "autenticado": True,
                                "rol": "trabajador",
                                "nombre": match.iloc[0]["Nombre Completo"],
                                "cedula": match.iloc[0]["Cédula"],
                                "usuario": None,
                                "sede_asignada": match.iloc[0]["Sede"],
                            }
                            guardar_sesion_url(st.session_state.auth)
                            st.rerun()

        else:
            mapa_roles = {
                "📋 Encargado de Punto (Validación Diaria)": "encargado_punto",
                "🔐 Administración SERGEM (Contraseña Maestra)": "admin_sergem",
                "👨‍💼 Auditoría Cañaveral (Sr. Fabián)": "auditor_canaveral",
            }
            rol_key = mapa_roles[perfil_login]

            with st.form("login_admin"):
                user_in = st.text_input("Usuario:", placeholder="Digita tu usuario")
                pass_in = st.text_input("Contraseña:", type="password", placeholder="Digita tu contraseña")
                submit_adm = st.form_submit_button("Ingresar al Panel", use_container_width=True, type="primary")
                estado_login_placeholder = st.empty()

                if submit_adm:
                    usr_clean = user_in.strip().lower()
                    pwd_clean = pass_in.strip()

                    if not usr_clean or not pwd_clean:
                        st.warning("⚠️ Por favor digita tu usuario y contraseña antes de ingresar.")
                    else:
                        df_u = st.session_state.usuarios_admin
                        match_u = df_u[
                            (df_u["Rol"] == rol_key)
                            & (df_u["Usuario"].str.lower() == usr_clean)
                            & (df_u["Clave"] == pwd_clean)
                        ]
                        if match_u.empty:
                            estado_login_placeholder.markdown(
                                '<div class="login-loading-box">⏳ Verificando credenciales en línea, por favor espere...</div>',
                                unsafe_allow_html=True,
                            )
                            sincronizar_todo_desde_nube(mostrar_toast=False)
                            df_u = st.session_state.usuarios_admin
                            match_u = df_u[
                                (df_u["Rol"] == rol_key)
                                & (df_u["Usuario"].str.lower() == usr_clean)
                                & (df_u["Clave"] == pwd_clean)
                            ]
                            estado_login_placeholder.empty()

                        if match_u.empty:
                            st.error("Usuario o contraseña incorrectos para el perfil seleccionado.")
                        elif match_u.iloc[0]["Estado"] != "Activo":
                            st.warning("Este usuario administrativo se encuentra Inactivo.")
                        else:
                            st.session_state.auth = {
                                "autenticado": True,
                                "rol": rol_key,
                                "nombre": match_u.iloc[0]["Nombre_Mostrar"],
                                "cedula": None,
                                "usuario": match_u.iloc[0]["Usuario"],
                                "sede_asignada": match_u.iloc[0]["Sede_Asignada"] or "Todas",
                            }
                            guardar_sesion_url(st.session_state.auth)
                            st.rerun()


# ==============================================================================
# 7. MÓDULO TRABAJADOR: MARCACIÓN CON TURNO DERECHO Y ANTI-DUPLICADOS
# ==============================================================================
@st.dialog("Confirmar Envío de Turno")
def dialogo_confirmar_turno(registro_pendiente: dict):
    he_val = registro_pendiente["Horas Extras"]
    etiqueta_he = (
        f"+{he_val:.2f} h (Extra)"
        if he_val > 0
        else (f"{he_val:.2f} h (Faltante a compensar)" if he_val < 0 else "0.00 h")
    )
    obs_reg = str(registro_pendiente.get("Observación / Soporte", ""))
    es_mj = _es_media_jornada(obs_reg)
    etq_mj = _etiqueta_media_jornada(obs_reg)
    es_derecho = registro_pendiente["Salida Almuerzo"] == registro_pendiente["Regreso Almuerzo"]
    if es_mj:
        texto_almuerzo = f"**Media Jornada {etq_mj} (0.5 día — sin almuerzo)**"
    elif es_derecho:
        texto_almuerzo = "**Turno derecho (sin almuerzo)**"
    else:
        texto_almuerzo = f"`{registro_pendiente['Salida Almuerzo']}` a `{registro_pendiente['Regreso Almuerzo']}`"

    es_turno_adicional = "[TURNO ADICIONAL OTRA SEDE/CLIENTE]" in obs_reg
    st.markdown(
        f"""
        Verifica los datos antes de guardar en el sistema oficial:
        - **Colaborador:** {registro_pendiente['Mensajero']}
        - **Sede / Cliente atendido:** **{registro_pendiente['Sede']}** | **Vehículo:** **{registro_pendiente['Vehículo']}**
        - **Fecha:** {registro_pendiente['Fecha']} ({registro_pendiente['Día Semana']} — {registro_pendiente['Tipo Día']})
        - **Ingreso / Salida Turno:** `{registro_pendiente['Ingreso']}` a `{registro_pendiente['Salida Turno']}`
        - **Almuerzo:** {texto_almuerzo}
        - **Horas Netas Productivas:** **{registro_pendiente['Horas Netas']:.2f} h** | **Balance Extra/Faltante:** **{etiqueta_he}**
        - **Horas Nocturnas (control nómina SERGEM):** **{registro_pendiente['Horas Nocturnas (7pm-6am)']:.2f} h**
        - **Observación:** {registro_pendiente['Observación / Soporte']}
        """
    )
    c1, c2 = st.columns(2)
    if c1.button("✅ Sí, Guardar Turno", type="primary", use_container_width=True, key="btn_confirm_modal"):
        msg_guardando = st.empty()
        msg_guardando.markdown(
            '<div class="login-loading-box">⏳ Verificando y guardando marcación en la nube, por favor espere...</div>',
            unsafe_allow_html=True,
        )
        res = guardar_fila_nube(
            "Registros_Diarios",
            registro_pendiente,
            usuario=f"Trabajador:{registro_pendiente['Cédula']}",
            allow_multi_sede=es_turno_adicional,
        )
        if res.get("ok"):
            sincronizar_todo_desde_nube(mostrar_toast=False)
            st.session_state["flash_msg"] = (
                "success",
                "✅ Marcación guardada correctamente (Hora Colombia). Queda pendiente de aprobación del encargado de punto.",
            )
            st.session_state["obs_trabajador_input"] = ""
            st.rerun()
        else:
            msg_guardando.empty()
            sincronizar_todo_desde_nube(mostrar_toast=False)
            st.error(f"⚠️ {res.get('error', 'No se pudo guardar el turno.')}")

    if c2.button("✏️ Corregir Datos", use_container_width=True, key="btn_cancel_modal"):
        st.rerun()


def render_vista_trabajador():
    cedula_usr = st.session_state.auth["cedula"]
    df_p = st.session_state.personal
    match_usr = df_p[df_p["Cédula"] == cedula_usr]
    if match_usr.empty:
        st.error("No se encontró el perfil del trabajador. Cierra sesión e intenta nuevamente.")
        return
    info_usr = match_usr.iloc[0]

    mostrar_aviso_pendiente()

    render_barra_usuario_y_acciones(
        f'👷 <b>Bienvenido, {info_usr["Nombre Completo"]}</b> | '
        f'📍 Base: <b>{info_usr["Sede"]}</b> | 📋 {info_usr["Vinculación"]}',
        key_prefix="trab",
    )

    col_form, col_hist = st.columns([1.15, 1.85])

    with col_form:
        st.subheader("⏱️ Registrar Horario del Día")
        st.caption(
            "Selecciona la sede de Cañaveral y el vehículo con el que trabajaste hoy. "
            "Si trabajaste corrido sin almuerzo (ej. domingo o festivo), marca la casilla **Turno derecho**."
        )

        fecha_hoy_co = hoy_colombia()
        fecha_op = st.date_input("Fecha del turno:", value=fecha_hoy_co, max_value=fecha_hoy_co)
        fecha_str = fecha_op.strftime("%Y-%m-%d")
        quincena_fecha_trab = obtener_quincena_label(fecha_str)
        quincena_trab_cerrada = es_quincena_cerrada(quincena_fecha_trab)
        if quincena_trab_cerrada:
            st.error(
                f"🔒 La quincena **{quincena_fecha_trab}** ya fue cerrada y liquidada. "
                "No se pueden registrar turnos en fechas de cortes cerrados."
            )
        turnos_hoy = obtener_turnos_activos_fecha(cedula_usr, fecha_str, consultar_nube_si_vacio=True)
        ya_registrado = not turnos_hoy.empty
        es_df_sel = (fecha_op.weekday() == 6) or (fecha_str in FESTIVOS_COLOMBIA)

        registrar_otro_cliente = False
        sedes_ya_registradas = []
        if ya_registrado:
            sedes_ya_registradas = sorted(turnos_hoy["Sede"].astype(str).str.strip().unique().tolist())
            resumen_hoy_txt = " · ".join(
                f"**{r['Sede']}** (`{r['Ingreso']}-{r['Salida Turno']}`, {r['Validación']})"
                for _, r in turnos_hoy.iterrows()
            )
            st.warning(
                f"🔒 Ya registraste turno para el **{fecha_str}** en: {resumen_hoy_txt}."
            )
            registrar_otro_cliente = st.checkbox(
                "➕ Trabajé en otro cliente / otra sede hoy (Registrar turno adicional)",
                value=False,
                key=f"chk_otro_cliente_{fecha_str}",
            )

        catalogo_sedes = obtener_catalogo_sedes_canaveral(incluir_opcion_otra=True)
        if registrar_otro_cliente and sedes_ya_registradas:
            sedes_ya_lower = {s.lower() for s in sedes_ya_registradas}
            sedes_disponibles = [
                s for s in catalogo_sedes
                if s == OPCION_OTRA_SEDE or s.lower() not in sedes_ya_lower
            ]
        else:
            sedes_disponibles = catalogo_sedes

        vehiculos_disp = sorted(st.session_state.tarifas["Vehículo"].unique().tolist()) or ["Moto", "Van", "Shopper", "Moto Carguero"]

        idx_sede_def = sedes_disponibles.index(info_usr["Sede"]) if info_usr["Sede"] in sedes_disponibles else 0
        idx_veh_def = vehiculos_disp.index(info_usr["Vehículo"]) if info_usr["Vehículo"] in vehiculos_disp else 0

        cs1, cs2 = st.columns(2)
        sede_sel = cs1.selectbox(
            "📍 Sede Cañaveral atendida hoy:",
            sedes_disponibles,
            index=idx_sede_def,
            key=f"sel_sede_trab_{fecha_str}_{registrar_otro_cliente}",
        )
        vehiculo_turno = cs2.selectbox("🚚 Vehículo utilizado hoy:", vehiculos_disp, index=idx_veh_def)

        es_otra_sede_manual = (sede_sel == OPCION_OTRA_SEDE)
        otra_sede_txt = ""
        if es_otra_sede_manual:
            otra_sede_txt = st.text_input(
                "✍️ Especifica el cliente o sede donde trabajaste hoy:",
                placeholder="Ej. Grupo Éxito, Carulla, Constructora Bolívar, Apoyo Externo...",
                key="input_otra_sede_trab",
            ).strip()
            sede_turno = otra_sede_txt if otra_sede_txt else ""
        else:
            sede_turno = sede_sel

        modalidad_turno = st.selectbox(
            "⏱️ Modalidad de jornada:",
            [
                "Jornada Completa (con almuerzo)",
                "Jornada Completa — Turno derecho (sin almuerzo)",
                "Media Jornada AM (0.5 día — sin almuerzo)",
                "Media Jornada PM (0.5 día — sin almuerzo)",
            ],
            key="sel_modalidad_trab",
        )
        es_mj_am = modalidad_turno.startswith("Media Jornada AM")
        es_mj_pm = modalidad_turno.startswith("Media Jornada PM")
        es_media_j = es_mj_am or es_mj_pm
        turno_derecho = es_media_j or ("Turno derecho" in modalidad_turno)

        if es_df_sel and not turno_derecho:
            st.caption("💡 Hoy es Domingo/Festivo: si trabajaste corrido sin salir a almuerzo, selecciona **Turno derecho** o **Media Jornada**.")

        if es_mj_am:
            def_ing, def_sal = time(8, 0), time(11, 30)
        elif es_mj_pm:
            def_ing, def_sal = time(14, 0), time(17, 30)
        else:
            def_ing, def_sal = time(7, 0), time(16, 30)

        if turno_derecho:
            c1, c2 = st.columns(2)
            h_ing = c1.time_input("1. Hora de Ingreso:", value=def_ing, key=f"t_ing_{modalidad_turno}")
            h_sal = c2.time_input("2. Salida de Turno:", value=def_sal, key=f"t_sal_{modalidad_turno}")
            h_sal_alm = time(0, 0)
            h_reg_alm = time(0, 0)
        else:
            c1, c2 = st.columns(2)
            h_ing = c1.time_input("1. Hora de Ingreso:", value=def_ing, key=f"t_ing_{modalidad_turno}")
            h_sal_alm = c2.time_input("2. Salida a Almuerzo:", value=time(12, 0), key=f"t_sa_{modalidad_turno}")
            c3, c4 = st.columns(2)
            h_reg_alm = c3.time_input("3. Regreso de Almuerzo:", value=time(13, 0), key=f"t_ra_{modalidad_turno}")
            h_sal = c4.time_input("4. Salida de Turno:", value=def_sal, key=f"t_sal_{modalidad_turno}")

        es_ph = es_esquema_por_hora(sede_turno, vehiculo_turno)
        calc = calcular_jornada_automatica(
            fecha_op, h_ing, h_sal_alm, h_reg_alm, h_sal,
            st.session_state.jornada_base, por_hora=es_ph,
            sin_almuerzo=turno_derecho, media_jornada=es_media_j,
        )

        base_lbl = f"{calc['base_efectiva']:.1f}h"
        if es_ph:
            detalle_extra = "⏱️ Esquema 100% por hora (sin faltante ni extras sobre base)"
        elif calc["es_dom_fest"]:
            detalle_extra = f"🌟 Recargo Dom/Fest: **{calc['horas_recargo_df']:.2f} h** (sin descuento de tiempo)"
        elif calc["horas_extras"] > 0:
            detalle_extra = f"⚡ Horas extras (sobre {base_lbl}): **+{calc['horas_extras']:.2f} h**"
        elif calc["horas_extras"] < 0:
            detalle_extra = f"⚖️ Faltante para {base_lbl}: **{calc['horas_extras']:.2f} h** (se compensa con extras)"
        else:
            detalle_extra = f"✅ Jornada completa ({base_lbl} | 0.00 h extras)"

        if es_mj_am:
            lbl_alm = "Media Jornada AM (0.5 día | 0 min almuerzo)"
        elif es_mj_pm:
            lbl_alm = "Media Jornada PM (0.5 día | 0 min almuerzo)"
        elif calc["sin_almuerzo"]:
            lbl_alm = "Turno derecho (0 min almuerzo)"
        else:
            lbl_alm = f"{calc['min_almuerzo']} min"

        st.info(
            f"📅 **{calc['dia_semana']} ({calc['tipo_dia']})** — {lbl_alm}  \n"
            f"⏱️ Horas netas productivas: **{calc['horas_netas']:.2f} h** | {detalle_extra}  \n"
            f"🌙 Franja nocturna (control interno nómina): **{calc['horas_nocturnas']:.2f} h**"
        )

        obs_txt = st.text_input(
            "Observación / Soporte (opcional):",
            placeholder="Ej. Ruta norte completa, apoyo despacho o número de planilla",
            key="obs_trabajador_input",
        )

        if quincena_trab_cerrada:
            st.button(f"🔒 Quincena {quincena_fecha_trab} Cerrada", use_container_width=True, disabled=True)
        elif ya_registrado and not registrar_otro_cliente:
            st.caption("💡 Si hoy rotaste o cubriste otro cliente o sede distinta, marca la casilla **➕ Trabajé en otro cliente / otra sede hoy** arriba.")
            st.button("✅ Turno Ya Registrado para esta Fecha", use_container_width=True, disabled=True)
        else:
            lbl_btn_enviar = (
                "✅ Enviar Turno Adicional (Otro Cliente / Sede)"
                if registrar_otro_cliente
                else "✅ Enviar Reporte de Horario"
            )
            if st.button(lbl_btn_enviar, use_container_width=True, type="primary"):
                if es_otra_sede_manual and not sede_turno:
                    st.error("Por favor escribe el nombre del cliente o sede donde trabajaste hoy.")
                elif existe_turno_duplicado(cedula_usr, fecha_str, sede=sede_turno, consultar_nube_si_vacio=True):
                    st.error(
                        f"🔒 Ya registraste un turno en **{sede_turno}** para el **{fecha_str}**. "
                        "Selecciona una sede o cliente diferente, o solicita al Encargado que rechace el anterior."
                    )
                elif calc["horas_netas"] <= 0:
                    st.error("Verifica las horas digitadas: el total de horas netas debe ser mayor a 0.")
                else:
                    obs_limpia = obs_txt.strip()
                    prefijos = []
                    if registrar_otro_cliente:
                        prefijos.append("[TURNO ADICIONAL OTRA SEDE/CLIENTE]")
                    if es_otra_sede_manual:
                        prefijos.append("[OTRA SEDE / OTRO CLIENTE]")
                    if es_mj_am:
                        prefijos.append("[MEDIA JORNADA AM]")
                    elif es_mj_pm:
                        prefijos.append("[MEDIA JORNADA PM]")

                    cuerpo_obs = obs_limpia if obs_limpia else ("Turno derecho sin almuerzo" if turno_derecho else "Sin novedad")
                    obs_final = f"{' '.join(prefijos)} {cuerpo_obs}".strip()

                    registro_pendiente = {
                        "ID_Reg": generar_siguiente_id_registro(),
                        "Fecha": fecha_str,
                        "Día": fecha_op.day,
                        "Día Semana": calc["dia_semana"],
                        "Tipo Día": calc["tipo_dia"],
                        "Sede": sede_turno,
                        "Cédula": info_usr["Cédula"],
                        "Mensajero": info_usr["Nombre Completo"],
                        "Vehículo": vehiculo_turno,
                        "Ingreso": h_ing.strftime("%H:%M"),
                        "Salida Almuerzo": "00:00" if turno_derecho else h_sal_alm.strftime("%H:%M"),
                        "Regreso Almuerzo": "00:00" if turno_derecho else h_reg_alm.strftime("%H:%M"),
                        "Salida Turno": h_sal.strftime("%H:%M"),
                        "Horas Netas": calc["horas_netas"],
                        "Horas Extras": calc["horas_extras"],
                        "Horas Dom/Fest": calc["horas_recargo_df"],
                        "Horas Nocturnas (7pm-6am)": calc["horas_nocturnas"],
                        "Validación": "Pendiente Aprobación",
                        "Observación / Soporte": obs_final,
                        "Registrado_En": ahora_colombia().strftime("%Y-%m-%d %H:%M:%S"),
                    }
                    dialogo_confirmar_turno(registro_pendiente)

    with col_hist:
        st.subheader("📋 Mis Turnos Registrados")
        df_reg = st.session_state.registros_diarios
        if df_reg.empty:
            st.info("Aún no tienes turnos registrados.")
        else:
            mis_regs = df_reg[df_reg["Cédula"] == cedula_usr].copy()
            mis_regs["_Mes"] = mis_regs["Fecha"].apply(_etiqueta_mes_desde_fecha)
            meses_disp = sorted(mis_regs["_Mes"].unique().tolist(), reverse=True)
            mes_sel = st.selectbox("Filtrar por Mes:", ["Todos los meses"] + meses_disp, key="f_mes_trab")
            if mes_sel != "Todos los meses":
                mis_regs = mis_regs[mis_regs["_Mes"] == mes_sel]

            cols_vista = [
                "Fecha", "Sede", "Vehículo", "Día Semana", "Tipo Día", "Ingreso",
                "Salida Almuerzo", "Regreso Almuerzo", "Salida Turno",
                "Horas Netas", "Horas Extras", "Horas Nocturnas (7pm-6am)",
                "Validación", "Observación / Soporte",
            ]
            st.dataframe(
                mis_regs[cols_vista].sort_values(by="Fecha", ascending=False),
                use_container_width=True,
                hide_index=True,
            )


# ==============================================================================
# 8. MÓDULO ENCARGADO DE PUNTO / MARCACIONES DIARIAS (EDICIÓN EN SITIO SEGURA)
# ==============================================================================
def render_vista_encargado_punto(mostrar_cintillo_superior: bool = True):
    sede_asignada = st.session_state.auth.get("sede_asignada", "Todas")
    etiqueta_sede = f" (Sede: {sede_asignada})" if sede_asignada and sede_asignada != "Todas" else " (Todas las sedes)"

    mostrar_aviso_pendiente()

    if mostrar_cintillo_superior:
        render_barra_usuario_y_acciones(
            f'📋 <b>Panel Encargado de Punto{etiqueta_sede}</b> — Revisa las marcaciones enviadas por los trabajadores y aprueba los turnos para liquidación.',
            key_prefix="enc_punto",
        )
    else:
        st.markdown(
            f'<div class="role-strip">📋 <b>Validación de Marcaciones Diarias{etiqueta_sede}</b> — Las validaciones se guardan <b>en sitio</b> sin borrar históricos y actualizan automáticamente la Prefactura.</div>',
            unsafe_allow_html=True,
        )

    df_reg_completo = normalizar_df_registros(st.session_state.registros_diarios)
    if df_reg_completo.empty:
        st.info("No hay marcaciones registradas todavía.")
        return

    if sede_asignada and sede_asignada != "Todas":
        lista_sedes_usr = [s.strip() for s in str(sede_asignada).split(",") if s.strip()]
        df_base = df_reg_completo[df_reg_completo["Sede"].isin(lista_sedes_usr)].copy()
    else:
        df_base = df_reg_completo.copy()

    df_base["_Mes"] = df_base["Fecha"].apply(_etiqueta_mes_desde_fecha)

    cf1, cf2, cf3, cf4 = st.columns([1.2, 1.1, 1.1, 1.4])
    with cf1:
        meses_disp = sorted(df_base["_Mes"].unique().tolist(), reverse=True)
        filtro_mes = st.selectbox("📅 Mes:", ["Todos los meses"] + meses_disp, key="f_mes_marc")
    with cf2:
        if not sede_asignada or sede_asignada == "Todas":
            sedes_disp = sorted(df_base["Sede"].unique().tolist())
            filtro_sede = st.selectbox("📍 Sede:", ["Todas las sedes"] + sedes_disp, key="f_sede_marc")
        else:
            filtro_sede = "Todas las sedes"
            st.text_input("📍 Sede asignada:", value=sede_asignada, disabled=True)
    with cf3:
        filtro_val = st.selectbox(
            "✅ Estado Validación:",
            ["Todos", "Pendiente / Por Aprobar", "Aprobado", "Rechazado"],
            key="f_val_marc",
        )
    with cf4:
        filtro_buscar = st.text_input(
            "🔎 Buscar Mensajero / Cédula:",
            placeholder="Ej. Carlos o 1144...",
            key="f_busq_marc",
        ).strip().lower()

    df_reg = df_base.copy()
    if filtro_mes != "Todos los meses":
        df_reg = df_reg[df_reg["_Mes"] == filtro_mes]
    if filtro_sede != "Todas las sedes":
        df_reg = df_reg[df_reg["Sede"] == filtro_sede]
    if filtro_val == "Pendiente / Por Aprobar":
        df_reg = df_reg[df_reg["Validación"].isin(["Pendiente", "Pendiente Aprobación"])]
    elif filtro_val != "Todos":
        df_reg = df_reg[df_reg["Validación"] == filtro_val]
    if filtro_buscar:
        df_reg = df_reg[
            df_reg["Mensajero"].str.lower().str.contains(filtro_buscar, na=False)
            | df_reg["Cédula"].str.lower().str.contains(filtro_buscar, na=False)
        ]

    pendientes = df_reg[df_reg["Validación"].isin(["Pendiente", "Pendiente Aprobación"])]
    aprobados = df_reg[df_reg["Validación"] == "Aprobado"]

    he_reales = df_reg[df_reg["Horas Extras"] > 0]["Horas Extras"].sum() if not df_reg.empty else 0.0
    df_incomp_vista = detectar_novedades_jornada_incompleta(df_reg)
    faltantes_reales = df_incomp_vista["Faltante (h)"].sum() if not df_incomp_vista.empty else 0.0

    m1, m2, m3, m4, m5 = st.columns(5)
    m1.metric("⏳ Pendientes", f"{len(pendientes)}")
    m2.metric("✅ Aprobados", f"{len(aprobados)}")
    m3.metric("⚡ Extras Reales", f"{he_reales:.2f} h")
    m4.metric("⚖️ Faltantes (<7h)", f"{faltantes_reales:.2f} h", f"{len(df_incomp_vista)} novedades")
    m5.metric("🌙 Nocturnas (Nómina)", f"{aprobados['Horas Nocturnas (7pm-6am)'].sum() if not aprobados.empty else 0.0:.2f} h")

    st.subheader("✅ Bandeja de Validación Diaria")
    st.caption(
        "Puedes corregir el **Vehículo** y cambiar **Validación** a *Aprobado* o *Rechazado*. "
        "Al guardar, se actualizan únicamente las filas modificadas (históricos 100% protegidos)."
    )

    vehiculos_opts = sorted(st.session_state.tarifas["Vehículo"].unique().tolist()) or ["Moto", "Van", "Shopper", "Moto Carguero"]
    df_editor_vista = df_reg.drop(columns=["_Mes"]).sort_values(by=["Fecha", "ID_Reg"], ascending=[False, False])

    ed_ver = st.session_state.get("ed_ver", 0)
    edit_reg = st.data_editor(
        df_editor_vista,
        use_container_width=True,
        hide_index=True,
        column_config={
            "Vehículo": st.column_config.SelectboxColumn(
                "Vehículo",
                options=vehiculos_opts + ["Sin definir (No en Prefactura)"],
                required=True,
            ),
            "Validación": st.column_config.SelectboxColumn(
                "Validación",
                options=["Pendiente Aprobación", "Pendiente", "Aprobado", "Rechazado"],
                required=True,
            ),
            "Horas Netas": st.column_config.NumberColumn(format="%.2f"),
            "Horas Extras": st.column_config.NumberColumn(format="%.2f"),
            "Horas Dom/Fest": st.column_config.NumberColumn(format="%.2f"),
            "Horas Nocturnas (7pm-6am)": st.column_config.NumberColumn(format="%.2f"),
        },
        disabled=[
            "ID_Reg", "Fecha", "Día", "Día Semana", "Tipo Día", "Sede", "Cédula",
            "Mensajero", "Ingreso", "Salida Almuerzo", "Regreso Almuerzo",
            "Salida Turno", "Horas Netas", "Horas Extras", "Horas Dom/Fest",
            "Horas Nocturnas (7pm-6am)", "Registrado_En",
        ],
        key=f"editor_validacion_punto_{ed_ver}",
    )

    if st.button("💾 Confirmar Validaciones y Actualizar Prefactura", type="primary"):
        df_maestro_upd = normalizar_df_registros(st.session_state.registros_diarios.copy())
        quincenas_cerradas_enc = obtener_quincenas_cerradas()
        updates_payload = []
        bloqueados_cierre = 0

        for _, fila_ed in edit_reg.iterrows():
            mask = (
                (df_maestro_upd["ID_Reg"] == fila_ed["ID_Reg"])
                & (df_maestro_upd["Cédula"] == fila_ed["Cédula"])
                & (df_maestro_upd["Fecha"] == fila_ed["Fecha"])
                & (df_maestro_upd["Ingreso"] == fila_ed["Ingreso"])
            )
            if mask.any():
                orig = df_maestro_upd.loc[mask].iloc[0]
                if (
                    str(orig["Vehículo"]) != str(fila_ed["Vehículo"])
                    or str(orig["Validación"]) != str(fila_ed["Validación"])
                    or str(orig["Observación / Soporte"]) != str(fila_ed["Observación / Soporte"])
                ):
                    q_fila = obtener_quincena_label(str(fila_ed["Fecha"]))
                    if q_fila in quincenas_cerradas_enc:
                        bloqueados_cierre += 1
                        continue
                    df_maestro_upd.loc[mask, "Vehículo"] = fila_ed["Vehículo"]
                    df_maestro_upd.loc[mask, "Validación"] = fila_ed["Validación"]
                    df_maestro_upd.loc[mask, "Observación / Soporte"] = fila_ed["Observación / Soporte"]
                    updates_payload.append({
                        "ID_Reg": fila_ed["ID_Reg"],
                        "Cédula": fila_ed["Cédula"],
                        "Fecha": fila_ed["Fecha"],
                        "Ingreso": fila_ed["Ingreso"],
                        "Vehículo": fila_ed["Vehículo"],
                        "Validación": fila_ed["Validación"],
                        "Observación / Soporte": fila_ed["Observación / Soporte"],
                    })

        if bloqueados_cierre > 0 and not updates_payload:
            st.warning(
                f"🔒 Se bloquearon **{bloqueados_cierre} cambio(s)** porque pertenecen a quincenas ya cerradas/congeladas."
            )
            return
        if not updates_payload:
            st.info("No se detectaron cambios nuevos en la tabla.")
            return

        aviso = st.empty()
        aviso.markdown(
            '<div class="login-loading-box">⏳ Guardando cambios en sitio y actualizando Prefactura, por favor espere...</div>',
            unsafe_allow_html=True,
        )
        res = actualizar_registros_en_sitio_nube(updates_payload, usuario=st.session_state.auth["nombre"])
        if res.get("ok"):
            st.session_state.registros_diarios = df_maestro_upd
            df_pref_auto = consolidar_desde_registros_aprobados()
            if not df_pref_auto.empty:
                res_pf = upsert_prefactura_nube(df_pref_auto, mode="recalc", usuario=st.session_state.auth["nombre"])
                aviso.empty()
                if res_pf.get("ok"):
                    sincronizar_todo_desde_nube(mostrar_toast=False)
                    st.session_state["flash_msg"] = (
                        "success",
                        f"✅ {len(updates_payload)} turno(s) actualizado(s) en sitio y Prefactura sincronizada.",
                    )
                    st.rerun()
                else:
                    st.warning(f"Validaciones guardadas, pero hubo un error al actualizar Prefactura: {res_pf.get('error')}")
            else:
                aviso.empty()
                st.session_state["flash_msg"] = ("success", f"✅ {len(updates_payload)} turno(s) actualizado(s) en sitio.")
                st.rerun()
        else:
            aviso.empty()
            st.error(f"Error al guardar validaciones: {res.get('error')}")


# ==============================================================================
# 9. MÓDULOS ADMINISTRACIÓN SERGEM Y AUDITORÍA CAÑAVERAL
# ==============================================================================
@st.dialog("Confirmar Autorización Masiva")
def dialogo_autorizar_masivo(df_pend_auth: pd.DataFrame, usuario: str):
    total_lineas = len(df_pend_auth)
    monto_total = int(df_pend_auth["Valor Liquidado ($)"].sum())
    sedes_afect = ", ".join(sorted(df_pend_auth["Sede"].astype(str).unique().tolist()))

    st.markdown(
        f"""
        ¿Estás seguro de marcar como **Autorizado** todas las líneas pendientes de tu vista filtrada?

        - **Líneas a autorizar:** **{total_lineas}**
        - **Valor total a autorizar:** **${monto_total:,.0f}**
        - **Sede(s) incluida(s):** {sedes_afect}

        *(Si alguna línea específica tiene glosa, podrás cambiarla individualmente a "Con Observación" después).*
        """
    )
    c1, c2 = st.columns(2)
    if c1.button("✅ Sí, Autorizar Todo", type="primary", use_container_width=True, key="btn_conf_auth_masivo"):
        aviso = st.empty()
        aviso.markdown(
            '<div class="login-loading-box">⏳ Autorizando movimientos en sitio, por favor espere...</div>',
            unsafe_allow_html=True,
        )
        df_upd = df_pend_auth.copy()
        df_upd["Estado Auditoría"] = "Autorizado"
        res = upsert_prefactura_nube(df_upd, mode="audit_edit", usuario=usuario)
        aviso.empty()
        if res.get("ok"):
            sincronizar_todo_desde_nube(mostrar_toast=False)
            st.session_state["flash_msg"] = (
                "success",
                f"✅ Se autorizaron **{total_lineas} líneas** por un total de **${monto_total:,.0f}**.",
            )
            st.rerun()
        else:
            st.error(f"Error al autorizar masivamente: {res.get('error')}")

    if c2.button("Cancelar", use_container_width=True, key="btn_cancel_auth_masivo"):
        st.rerun()


def render_kpis_gerenciales(
    df_vista: pd.DataFrame | None = None,
    container=None,
    es_vista_filtrada: bool = False,
):
    df_tot = st.session_state.prefactura_q1 if df_vista is None else df_vista
    total_pres = df_tot["Valor Liquidado ($)"].sum() if not df_tot.empty else 0
    total_aut = df_tot[df_tot["Estado Auditoría"] == "Autorizado"]["Valor Liquidado ($)"].sum() if not df_tot.empty else 0
    total_rev = df_tot[df_tot["Estado Auditoría"] != "Autorizado"]["Valor Liquidado ($)"].sum() if not df_tot.empty else 0
    items_rev = len(df_tot[df_tot["Estado Auditoría"] != "Autorizado"]) if not df_tot.empty else 0
    df_p = st.session_state.personal
    activos = len(df_p[df_p["Estado"] == "Activo"]) if not df_p.empty else 0
    colabs_vista = int(df_tot["Cédula"].nunique()) if not df_tot.empty else 0
    pct = (total_aut / total_pres * 100) if total_pres > 0 else 0

    def _dibujar():
        k1, k2, k3, k4 = st.columns(4)
        k1.metric(
            "💰 Total Prefactura",
            f"${total_pres:,.0f}",
            "Según filtros activos" if es_vista_filtrada else "Total acumulado",
        )
        k2.metric("✅ Autorizado Facturar", f"${total_aut:,.0f}", f"{pct:.1f}% aprobado")
        k3.metric("🔍 En Revisión / Glosas", f"${total_rev:,.0f}", f"{items_rev} ítems")
        if es_vista_filtrada:
            k4.metric("👥 Personal en Corte", f"{colabs_vista} colaboradores", f"De {activos} activos")
        else:
            k4.metric("👥 Personal Activo", f"{activos} colaboradores", "Base en línea")

    if container is not None:
        with container.container():
            _dibujar()
    else:
        _dibujar()


def render_tab_prefactura(modo_auditor=False, kpi_placeholder=None):
    mostrar_aviso_pendiente()

    if not modo_auditor:
        df_r = st.session_state.registros_diarios
        if not df_r.empty:
            pend_df = df_r[df_r["Validación"].isin(["Pendiente", "Pendiente Aprobación"])]
            sin_veh = df_r[df_r["Vehículo"].astype(str).str.contains("Sin definir", case=False, na=False)]
            cruces = detectar_cruces_horario(df_r)
            if not pend_df.empty or not sin_veh.empty:
                st.warning(
                    f"⚠️ **Turnos pendientes:** Hay **{len(pend_df)} turnos sin aprobar** "
                    f"(y **{len(sin_veh)} sin vehículo definido**) en la pestaña **2. Marcaciones Diarias**."
                )
            if not cruces.empty:
                st.error(
                    f"🚨 **Alerta de cruces de horario sin resolver:** Se detectaron **{len(cruces) // 2} caso(s)** de colaboradores "
                    f"con 2 turnos el mismo día. Puedes resolverlos o confirmarlos en **4. Nómina y Estadística**."
                )

    df_pref = st.session_state.prefactura_q1.copy()

    if not df_pref.empty:
        df_pref["_Mes"] = df_pref["Quincena"].apply(_etiqueta_mes_desde_quincena)

    col_f1, col_f2, col_f3, col_f4, col_f5 = st.columns([1.2, 1.35, 1.05, 1.0, 1.3])
    with col_f1:
        meses_pf = sorted(df_pref["_Mes"].unique().tolist(), reverse=True) if not df_pref.empty else []
        m_key = f"f_meses_pf_{modo_auditor}"
        if m_key in st.session_state:
            st.session_state[m_key] = [m for m in st.session_state[m_key] if m in meses_pf]
        filtro_meses = st.multiselect(
            "📅 Mes(es):",
            options=meses_pf,
            placeholder="Todos los meses",
            key=m_key,
        )
    with col_f2:
        df_temp_q = df_pref[df_pref["_Mes"].isin(filtro_meses)] if (not df_pref.empty and filtro_meses) else df_pref
        quincenas_disp = (
            sorted(df_temp_q["Quincena"].unique().tolist(), key=_clave_orden_quincena, reverse=True)
            if not df_temp_q.empty
            else []
        )
        q_key = f"f_quincenas_pf_{modo_auditor}"
        if q_key in st.session_state:
            st.session_state[q_key] = [q for q in st.session_state[q_key] if q in quincenas_disp]
        filtro_quincenas = st.multiselect(
            "📆 Quincena(s) / Corte:",
            options=quincenas_disp,
            placeholder="Todas (ej: 16-31 Dic + 01-15 Ene)",
            key=q_key,
        )
    with col_f3:
        sedes_disp = sorted(df_pref["Sede"].unique().tolist()) if not df_pref.empty else []
        s_key = f"f_sedes_pf_{modo_auditor}"
        if s_key in st.session_state:
            st.session_state[s_key] = [s for s in st.session_state[s_key] if s in sedes_disp]
        filtro_sedes = st.multiselect(
            "📍 Sede(s):",
            options=sedes_disp,
            placeholder="Todas las sedes",
            key=s_key,
        )
    with col_f4:
        estados_opts = ["Autorizado", "Ajustado", "Con Observación", "Pendiente"]
        e_key = f"f_estados_pf_{modo_auditor}"
        if e_key in st.session_state:
            st.session_state[e_key] = [e for e in st.session_state[e_key] if e in estados_opts]
        filtro_estados = st.multiselect(
            "🔍 Estado(s):",
            options=estados_opts,
            placeholder="Todos los estados",
            key=e_key,
        )
    with col_f5:
        if not modo_auditor:
            st.markdown("<div style='height: 28px;'></div>", unsafe_allow_html=True)
            if st.button("🔄 Recalcular desde Aprobados", use_container_width=True):
                aviso = st.empty()
                aviso.markdown(
                    '<div class="login-loading-box">⏳ Sincronizando base de datos y recalculando solo quincenas abiertas...</div>',
                    unsafe_allow_html=True,
                )
                sincronizar_todo_desde_nube(mostrar_toast=False)
                quincenas_cerr_recalc = obtener_quincenas_cerradas()
                df_nuevos = consolidar_desde_registros_aprobados()
                if not df_nuevos.empty:
                    q_abiertas_txt = ", ".join(
                        sorted(df_nuevos["Quincena"].astype(str).unique().tolist(), key=_clave_orden_quincena)
                    )
                    res = upsert_prefactura_nube(df_nuevos, mode="recalc", usuario=st.session_state.auth["nombre"])
                    aviso.empty()
                    if res.get("ok"):
                        sincronizar_todo_desde_nube(mostrar_toast=False)
                        st.session_state["flash_msg"] = (
                            "success",
                            f"✅ Recalculado(s) corte(s) abierto(s): **{q_abiertas_txt}**. Las quincenas cerradas permanecieron congeladas.",
                        )
                        st.rerun()
                    else:
                        st.error(f"Error al guardar Prefactura: {res.get('error')}")
                else:
                    aviso.empty()
                    lista_c = ", ".join(sorted(quincenas_cerr_recalc, key=_clave_orden_quincena))
                    st.info(
                        f"🔒 No hay quincenas abiertas con registros aprobados para recalcular. "
                        f"Cortes congelados y protegidos: **{lista_c}**."
                    )

    if df_pref.empty:
        render_kpis_gerenciales(df_pref, container=kpi_placeholder, es_vista_filtrada=False)
        st.info("No hay líneas consolidadas en Prefactura todavía. Aprueba marcaciones diarias en la pestaña 2.")
        return

    df_view = df_pref.copy()
    if filtro_meses:
        df_view = df_view[df_view["_Mes"].isin(filtro_meses)]
    if filtro_quincenas:
        df_view = df_view[df_view["Quincena"].isin(filtro_quincenas)]
    if filtro_sedes:
        df_view = df_view[df_view["Sede"].isin(filtro_sedes)]
    if filtro_estados:
        df_view = df_view[df_view["Estado Auditoría"].isin(filtro_estados)]

    hay_filtros_activos = bool(filtro_meses or filtro_quincenas or filtro_sedes or filtro_estados)
    render_kpis_gerenciales(df_view, container=kpi_placeholder, es_vista_filtrada=hay_filtros_activos)

    df_view_clean = df_view.drop(columns=["_Mes"])

    disabled_cols = [
        "Quincena", "Sede", "Cédula", "Mensajero", "Vehículo", "Vinculación",
        "Días Trabajados", "Cant. Días", "Horas Extras", "Días Dom/Fest",
        "Horas Dom/Fest", "Valor Liquidado ($)",
    ]
    if modo_auditor:
        disabled_cols.append("Respuesta / Ajuste SERGEM")
    else:
        disabled_cols.append("Observación Cañaveral (Fabián)")

    ed_ver = st.session_state.get("ed_ver", 0)
    edited_df = st.data_editor(
        df_view_clean,
        use_container_width=True,
        hide_index=True,
        num_rows="fixed",
        column_config={
            "Cant. Días": st.column_config.NumberColumn(format="%.1f"),
            "Valor Liquidado ($)": st.column_config.NumberColumn(format="$ %d"),
            "Horas Extras": st.column_config.NumberColumn(format="%.2f"),
            "Horas Dom/Fest": st.column_config.NumberColumn(format="%.2f"),
            "Estado Auditoría": st.column_config.SelectboxColumn(
                "Estado Auditoría",
                options=["Pendiente", "Con Observación", "Ajustado", "Autorizado"],
                required=True,
            ),
            "Observación Cañaveral (Fabián)": st.column_config.TextColumn(width="large"),
            "Respuesta / Ajuste SERGEM": st.column_config.TextColumn(width="large"),
        },
        disabled=disabled_cols,
        key=f"ed_pref_{modo_auditor}_{ed_ver}",
    )

    quincenas_cerradas_act = obtener_quincenas_cerradas(df_pref)
    if quincenas_cerradas_act:
        cerr_ordenadas = sorted(quincenas_cerradas_act, key=_clave_orden_quincena)
        st.caption(f"🔒 **Quincenas congeladas (solo lectura):** {' · '.join(cerr_ordenadas)}")

    edited_abiertas = edited_df[~edited_df["Quincena"].astype(str).str.strip().isin(quincenas_cerradas_act)].copy()
    df_pend_auth = edited_abiertas[edited_abiertas["Estado Auditoría"] != "Autorizado"]

    c_save, c_auth_all, c_dl = st.columns([1.15, 1.35, 1.3])
    with c_save:
        if st.button("💾 Guardar Glosas / Auditoría", type="primary", use_container_width=True, key=f"sv_pf_{modo_auditor}"):
            if edited_abiertas.empty:
                st.warning("🔒 Todas las filas visibles pertenecen a quincenas congeladas y no pueden modificarse.")
            else:
                aviso = st.empty()
                aviso.markdown(
                    '<div class="login-loading-box">⏳ Guardando observaciones de auditoría en sitio (solo quincenas abiertas)...</div>',
                    unsafe_allow_html=True,
                )
                res = upsert_prefactura_nube(edited_abiertas, mode="audit_edit", usuario=st.session_state.auth["nombre"])
                aviso.empty()
                if res.get("ok"):
                    sincronizar_todo_desde_nube(mostrar_toast=False)
                    st.session_state["flash_msg"] = ("success", "✅ Observaciones, estados y tarjetas actualizados en sitio.")
                    st.rerun()
                else:
                    st.error(f"Error al guardar: {res.get('error')}")

    with c_auth_all:
        if df_pend_auth.empty:
            st.button("✅ Vista Ya Autorizada", use_container_width=True, disabled=True, key=f"btn_auth_all_dis_{modo_auditor}")
        else:
            if st.button(
                f"✅ Autorizar Vista Actual ({len(df_pend_auth)})",
                use_container_width=True,
                key=f"btn_auth_all_{modo_auditor}",
            ):
                dialogo_autorizar_masivo(df_pend_auth, st.session_state.auth["nombre"])

    with c_dl:
        df_diario_vista = normalizar_df_registros(st.session_state.registros_diarios.copy())
        if hay_filtros_activos:
            if df_view_clean.empty:
                df_diario_vista = pd.DataFrame(columns=COLS_REGISTROS)
            elif not df_diario_vista.empty:
                quincenas_sel_excel = set(df_view_clean["Quincena"].astype(str).str.strip().tolist())
                sedes_sel_excel = set(df_view_clean["Sede"].astype(str).str.strip().tolist())
                df_diario_vista = df_diario_vista[
                    df_diario_vista["Fecha"].apply(obtener_quincena_label).isin(quincenas_sel_excel)
                    & df_diario_vista["Sede"].astype(str).str.strip().isin(sedes_sel_excel)
                ]

        excel_bytes = generar_excel_prefactura(
            df_view_clean, df_diario_vista, ocultar_nocturnas=modo_auditor
        )
        st.download_button(
            label="📥 Descargar Excel Ejecutivo (.xlsx)",
            data=excel_bytes,
            file_name=f"PREFACTURA_SERGEM_CANAVERAL_{hoy_colombia().strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            key=f"dl_{modo_auditor}",
        )

    st.caption(
        "El Excel incluye **RESUMEN_EJECUTIVO**, **DESGLOSE_OTROS**, **RESUMEN_MAYORISTAS**, **TARIFAS_LIQUIDACION** "
        "+ las 7 pestañas corporativas por grupo + **Respaldo_Auditoria_Diaria**."
    )

    if not modo_auditor and not df_pref.empty:
        todas_quinc_pref = sorted(df_pref["Quincena"].astype(str).str.strip().unique().tolist(), key=_clave_orden_quincena, reverse=True)
        quinc_abiertas_panel = [q for q in todas_quinc_pref if q not in quincenas_cerradas_act]
        quinc_cerradas_dinamicas = [q for q in todas_quinc_pref if (q in quincenas_cerradas_act) and (q not in QUINCENAS_CERRADAS_BASE)]

        with st.expander("🔒 Gestión de Cierre y Congelamiento de Quincenas", expanded=False):
            st.caption(
                "Congela cualquier quincena ya validada con Cañaveral para blindarla contra recálculos accidentales, "
                "nuevas marcaciones y ediciones. El cierre se guarda en Google Sheets para todos los usuarios."
            )
            st.markdown(
                f"**Bloqueadas permanentemente en código:** `{'`, `'.join(sorted(QUINCENAS_CERRADAS_BASE, key=_clave_orden_quincena))}`"
            )
            cc1, cc2 = st.columns(2)
            with cc1:
                if quinc_abiertas_panel:
                    q_a_cerrar = st.selectbox("Seleccionar quincena abierta para congelar:", quinc_abiertas_panel, key="sel_q_congelar")
                    if st.button("🔒 Congelar Quincena Seleccionada", type="primary", use_container_width=True, key="btn_congelar_q"):
                        df_q_c = df_pref[df_pref["Quincena"].astype(str).str.strip() == q_a_cerrar].drop(columns=["_Mes"]).copy()
                        def _agregar_sello(txt):
                            t = str(txt or "").strip()
                            if SELLO_CIERRE_QUINCENA in t:
                                return t
                            return f"{SELLO_CIERRE_QUINCENA} {t}".strip()
                        df_q_c["Respuesta / Ajuste SERGEM"] = df_q_c["Respuesta / Ajuste SERGEM"].apply(_agregar_sello)
                        aviso_c = st.empty()
                        aviso_c.markdown(
                            '<div class="login-loading-box">⏳ Congelando quincena en Google Sheets...</div>',
                            unsafe_allow_html=True,
                        )
                        res_c = upsert_prefactura_nube(df_q_c, mode="audit_edit", usuario=st.session_state.auth["nombre"])
                        aviso_c.empty()
                        if res_c.get("ok"):
                            sincronizar_todo_desde_nube(mostrar_toast=False)
                            st.session_state["flash_msg"] = ("success", f"🔒 Quincena **{q_a_cerrar}** congelada y protegida.")
                            st.rerun()
                        else:
                            st.error(f"No se pudo congelar la quincena: {res_c.get('error')}")
                else:
                    st.info("Todas las quincenas cargadas en Prefactura ya se encuentran congeladas.")

            with cc2:
                if quinc_cerradas_dinamicas:
                    q_a_reabrir = st.selectbox("Reabrir quincena congelada desde el panel:", quinc_cerradas_dinamicas, key="sel_q_reabrir")
                    if st.button("🔓 Reabrir Quincena Seleccionada", use_container_width=True, key="btn_reabrir_q"):
                        df_q_r = df_pref[df_pref["Quincena"].astype(str).str.strip() == q_a_reabrir].drop(columns=["_Mes"]).copy()
                        df_q_r["Respuesta / Ajuste SERGEM"] = (
                            df_q_r["Respuesta / Ajuste SERGEM"]
                            .fillna("")
                            .astype(str)
                            .str.replace(SELLO_CIERRE_QUINCENA, "", regex=False)
                            .str.strip()
                        )
                        aviso_r = st.empty()
                        aviso_r.markdown(
                            '<div class="login-loading-box">⏳ Reabriendo quincena en Google Sheets...</div>',
                            unsafe_allow_html=True,
                        )
                        res_r = upsert_prefactura_nube(df_q_r, mode="audit_edit", usuario=st.session_state.auth["nombre"])
                        aviso_r.empty()
                        if res_r.get("ok"):
                            sincronizar_todo_desde_nube(mostrar_toast=False)
                            st.session_state["flash_msg"] = ("warning", f"🔓 Quincena **{q_a_reabrir}** reabierta para recálculo/edición.")
                            st.rerun()
                        else:
                            st.error(f"No se pudo reabrir la quincena: {res_r.get('error')}")
                else:
                    st.caption("No hay quincenas cerradas dinámicamente pendientes de reapertura.")


def render_tab_estadisticas_dias():
    mostrar_aviso_pendiente()
    st.subheader("💼 Módulo de Nómina Interna SERGEM (Totalizado + Al Detalle) y Estadística")
    st.caption(
        "Consulta y descarga la nómina **totalizada por colaborador** y **al detalle día por día**, "
        "y resuelve directamente alertas de cruces de horario antes de cerrar nómina o facturación."
    )

    df_reg = normalizar_df_registros(st.session_state.registros_diarios.copy())
    if df_reg.empty:
        st.info("Aún no hay registros diarios suficientes para calcular nómina y estadísticas.")
        return

    df_reg["_Mes"] = df_reg["Fecha"].apply(_etiqueta_mes_desde_fecha)
    df_reg["_Quincena"] = df_reg["Fecha"].apply(obtener_quincena_label)

    ce1, ce2, ce3, ce4 = st.columns([1.2, 1.1, 1.1, 1.1])
    with ce1:
        meses_est = sorted(df_reg["_Mes"].unique().tolist(), reverse=True)
        filtro_mes_est = st.selectbox("📅 Mes:", ["Todos los meses"] + meses_est, key="f_mes_est")
    with ce2:
        df_tmp_q = df_reg[df_reg["_Mes"] == filtro_mes_est] if filtro_mes_est != "Todos los meses" else df_reg
        quinc_est = sorted(df_tmp_q["_Quincena"].unique().tolist(), reverse=True)
        filtro_quinc_est = st.selectbox("📆 Quincena:", ["Todas"] + quinc_est, key="f_quinc_est")
    with ce3:
        sedes_est = sorted(df_reg["Sede"].unique().tolist())
        filtro_sede_est = st.selectbox("📍 Sede:", ["Todas las sedes"] + sedes_est, key="f_sede_est")
    with ce4:
        filtro_vinc_est = st.selectbox("📋 Vinculación:", ["Todas", "Fijo / Planta", "Prestación de Servicios"], key="f_vinc_est")

    if filtro_mes_est != "Todos los meses":
        df_reg = df_reg[df_reg["_Mes"] == filtro_mes_est]
    if filtro_quinc_est != "Todas":
        df_reg = df_reg[df_reg["_Quincena"] == filtro_quinc_est]
    if filtro_sede_est != "Todas las sedes":
        df_reg = df_reg[df_reg["Sede"] == filtro_sede_est]

    if df_reg.empty:
        st.warning("No hay registros para los filtros seleccionados.")
        return

    df_tot_nom, df_det_nom = construir_tablas_nomina(df_reg)
    if filtro_vinc_est != "Todas" and not df_tot_nom.empty:
        df_tot_nom = df_tot_nom[df_tot_nom["Vinculación"] == filtro_vinc_est].copy()
        df_det_nom = df_det_nom[df_det_nom["Vinculación"] == filtro_vinc_est].copy()

    df_cruces = detectar_cruces_horario(df_reg)
    df_incompletas = detectar_novedades_jornada_incompleta(df_reg)

    if not df_tot_nom.empty:
        kn1, kn2, kn3, kn4, kn5 = st.columns(5)
        kn1.metric("👥 Colaboradores (Operación)", f"{len(df_tot_nom)}")
        kn2.metric("⏱️ Jornada Ordinaria", f"{df_tot_nom['Jornada Ordinaria (h)'].sum():,.2f} h")
        kn3.metric("⚡ HE Ord. Netas", f"{df_tot_nom['HE Ordinarias Netas (h)'].sum():,.2f} h")
        kn4.metric("🌟 Dom + Fest (h)", f"{(df_tot_nom['Dominicales (h)'].sum() + df_tot_nom['Festivos (h)'].sum()):,.2f} h")
        kn5.metric("🌙 Nocturnas 7pm-6am", f"{df_tot_nom['Recargo Nocturno 7pm-6am (h)'].sum():,.2f} h")

        st.write("")
        periodo_lbl = filtro_quinc_est if filtro_quinc_est != "Todas" else (filtro_mes_est if filtro_mes_est != "Todos los meses" else "Historico_Completo")
        excel_nom = generar_excel_nomina_interna(df_tot_nom, df_det_nom, df_cruces, df_incompletas, periodo_lbl)

        c_dl_n1, c_dl_n2 = st.columns([1.4, 2.6])
        with c_dl_n1:
            st.download_button(
                label="📥 Descargar Excel de Nómina (Totalizado + Detalle)",
                data=excel_nom,
                file_name=f"NOMINA_SERGEM_CANAVERAL_{hoy_colombia().strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                type="primary",
                key="btn_dl_nomina_excel",
            )
        with c_dl_n2:
            st.caption(
                "Descarga **Nomina_Totalizada**, **Nomina_Detalle_Diario**, **Alertas_Cruces_Horario** "
                "y **Novedades_Jornada_Incompleta**."
            )

    if not df_cruces.empty:
        with st.expander(f"🚨 Alertas de Cruces de Horario sin resolver ({len(df_cruces) // 2} casos — gestionable aquí)", expanded=True):
            st.caption(
                "Si fue un **error/duplicado**, cambia `Validación` a **Rechazado**. "
                "Si fue un **apoyo real en 2 sedes**, marca la casilla **Confirmar OK (Apoyo real)** y guarda para limpiar la alerta."
            )
            df_cruces_ed = df_cruces.copy()
            df_cruces_ed.insert(0, "Confirmar OK (Apoyo real)", False)

            ed_ver = st.session_state.get("ed_ver", 0)
            edit_cruces = st.data_editor(
                df_cruces_ed,
                use_container_width=True,
                hide_index=True,
                column_config={
                    "Confirmar OK (Apoyo real)": st.column_config.CheckboxColumn("Confirmar OK (Apoyo real)"),
                    "Validación": st.column_config.SelectboxColumn(
                        "Validación",
                        options=["Aprobado", "Pendiente Aprobación", "Pendiente", "Rechazado"],
                        required=True,
                    ),
                    "Horas Netas": st.column_config.NumberColumn(format="%.2f"),
                    "Observación / Soporte": st.column_config.TextColumn(width="large"),
                },
                disabled=["ID_Reg", "Fecha", "Cédula", "Mensajero", "Sede", "Vehículo", "Ingreso", "Salida Turno", "Horas Netas"],
                key=f"editor_cruces_nomina_{ed_ver}",
            )

            if st.button("💾 Guardar Resolución de Cruces", type="primary", key="btn_save_cruces"):
                updates_cruces = []
                hubo_cambio_validacion = False
                for idx_row, fila_ed in edit_cruces.iterrows():
                    orig = df_cruces.loc[idx_row]
                    obs_nueva = str(fila_ed["Observación / Soporte"]).strip()
                    if bool(fila_ed["Confirmar OK (Apoyo real)"]) and "OK -" not in obs_nueva.upper():
                        obs_nueva = f"{obs_nueva} | OK - Doble turno verificado".strip(" |")
                    val_nueva = str(fila_ed["Validación"]).strip()

                    if val_nueva != str(orig["Validación"]).strip() or obs_nueva != str(orig["Observación / Soporte"]).strip():
                        if val_nueva != str(orig["Validación"]).strip():
                            hubo_cambio_validacion = True
                        updates_cruces.append({
                            "ID_Reg": orig["ID_Reg"],
                            "Cédula": orig["Cédula"],
                            "Fecha": orig["Fecha"],
                            "Ingreso": orig["Ingreso"],
                            "Vehículo": orig["Vehículo"],
                            "Validación": val_nueva,
                            "Observación / Soporte": obs_nueva,
                        })

                if not updates_cruces:
                    st.info("No marcaste ningún cambio en los cruces de horario.")
                else:
                    aviso = st.empty()
                    aviso.markdown(
                        '<div class="login-loading-box">⏳ Guardando resolución de cruces y sincronizando, por favor espere...</div>',
                        unsafe_allow_html=True,
                    )
                    res = actualizar_registros_en_sitio_nube(updates_cruces, usuario=st.session_state.auth["nombre"])
                    if res.get("ok"):
                        sincronizar_todo_desde_nube(mostrar_toast=False)
                        if hubo_cambio_validacion:
                            df_pref_auto = consolidar_desde_registros_aprobados()
                            if not df_pref_auto.empty:
                                upsert_prefactura_nube(df_pref_auto, mode="recalc", usuario=st.session_state.auth["nombre"])
                                sincronizar_todo_desde_nube(mostrar_toast=False)
                        aviso.empty()
                        st.session_state["flash_msg"] = (
                            "success",
                            f"✅ Se actualizaron {len(updates_cruces)} registro(s) de cruces de horario.",
                        )
                        st.rerun()
                    else:
                        aviso.empty()
                        st.error(f"Error al guardar resolución de cruces: {res.get('error')}")

    if not df_incompletas.empty:
        with st.expander(f"⚖️ Novedades de Jornada Incompleta (<7h en días ordinarios: {len(df_incompletas)} turnos | {df_incompletas['Faltante (h)'].sum():.2f} h)", expanded=False):
            st.caption(
                "Turnos ordinarios por debajo de 7.0 h productivas (excluye esquemas 100% por hora como Pollos Villa Colombia). "
                "Estos faltantes se compensan automáticamente contra las horas extras del mismo colaborador."
            )
            st.dataframe(df_incompletas, use_container_width=True, hide_index=True)

    st.markdown("### 📋 1. Nómina Totalizada por Colaborador")
    if not df_tot_nom.empty:
        st.dataframe(df_tot_nom, use_container_width=True, hide_index=True)
    else:
        st.info("No hay turnos aprobados en este periodo para mostrar nómina.")

    st.markdown("### 🔎 2. Nómina Al Detalle (Día por Día)")
    if not df_det_nom.empty:
        lista_mens = sorted(df_det_nom["Mensajero"].unique().tolist())
        sel_mens = st.selectbox(
            "Selecciona un colaborador para inspeccionar sus turnos día por día:",
            ["Todos los colaboradores"] + lista_mens,
            key="sel_detalle_nomina_mens",
        )
        df_det_view = df_det_nom if sel_mens == "Todos los colaboradores" else df_det_nom[df_det_nom["Mensajero"] == sel_mens]
        st.dataframe(df_det_view, use_container_width=True, hide_index=True)

    st.divider()
    st.markdown("### 📊 3. Estadística Operativa por Día de la Semana")
    st.caption("Separa **Horas Extras Reales (>0)** y **Faltantes Ordinarios (<7h, excl. por hora)** para evitar distorsiones en la gráfica.")

    set_ph = obtener_set_esquemas_por_hora()
    jornada_base = float(st.session_state.get("jornada_base", 7.0))

    def _calc_faltante_real(row):
        if str(row["Tipo Día"]).strip() == "Domingo / Festivo":
            return 0.0
        if (str(row["Sede"]).strip(), str(row["Vehículo"]).strip()) in set_ph:
            return 0.0
        base_f = round(jornada_base / 2.0, 2) if _es_media_jornada(row.get("Observación / Soporte", "")) else jornada_base
        return round(max(0.0, base_f - float(row["Horas Netas"])), 2)

    df_reg["HE_Reales"] = df_reg["Horas Extras"].clip(lower=0.0)
    df_reg["Faltantes_Ord"] = df_reg.apply(_calc_faltante_real, axis=1)

    resumen_dias = (
        df_reg.groupby("Día Semana", as_index=False)
        .agg(
            Turnos_Registrados=("ID_Reg", "count"),
            Total_Horas_Netas=("Horas Netas", "sum"),
            Horas_Extras_Reales=("HE_Reales", "sum"),
            Faltantes_Ordinarios=("Faltantes_Ord", "sum"),
            Horas_Nocturnas_7pm=("Horas Nocturnas (7pm-6am)", "sum"),
        )
    )
    resumen_dias["Orden"] = resumen_dias["Día Semana"].apply(
        lambda d: DIAS_SEMANA_ES.index(d) if d in DIAS_SEMANA_ES else 99
    )
    resumen_dias = resumen_dias.sort_values("Orden").drop(columns=["Orden"])

    c1, c2 = st.columns([1.45, 1.55])
    with c1:
        st.dataframe(resumen_dias, use_container_width=True, hide_index=True)
    with c2:
        st.bar_chart(resumen_dias.set_index("Día Semana")[["Turnos_Registrados", "Horas_Extras_Reales", "Faltantes_Ordinarios", "Horas_Nocturnas_7pm"]])


def render_tab_personal():
    mostrar_aviso_pendiente()
    st.subheader("👥 Gestión Dinámica de Personal Operativo (PIN)")
    st.caption(
        "Cada cambio se guarda automáticamente en la base maestra. "
        "Los retiros con fecha de corte conservan intactos los registros históricos."
    )

    col_alta, col_retiro = st.columns(2)
    sedes_opciones = obtener_catalogo_sedes_canaveral(incluir_opcion_otra=False)
    vehiculos_opciones = sorted(st.session_state.tarifas["Vehículo"].unique().tolist()) or ["Moto", "Van", "Shopper", "Moto Carguero"]
    fecha_hoy_co = hoy_colombia()

    with col_alta:
        with st.expander("➕ Registrar Nuevo Ingreso (Fijo o Servicios)", expanded=True):
            with st.form("form_nuevo_ingreso", clear_on_submit=True):
                c1, c2 = st.columns(2)
                cedula_in = c1.text_input("Cédula (sin puntos):", placeholder="Ej. 1144555222")
                nombre_in = c2.text_input("Nombre Completo:", placeholder="Ej. Juan Camilo Torres")
                c3, c4 = st.columns(2)
                sede_in = c3.selectbox("Sede:", sedes_opciones)
                veh_in = c4.selectbox("Vehículo:", vehiculos_opciones)
                c5, c6, c7 = st.columns(3)
                vinc_in = c5.selectbox("Modalidad:", ["Fijo / Planta", "Prestación de Servicios"])
                pin_in = c6.text_input("PIN Celular (4 dígitos):", placeholder="Ej. 5222")
                fecha_in = c7.date_input("Fecha Ingreso:", value=fecha_hoy_co)

                if st.form_submit_button("💾 Activar Colaborador", use_container_width=True, type="primary"):
                    if cedula_in.strip() and nombre_in.strip():
                        ced_limpia = _limpiar_texto_id(cedula_in.replace(".", ""))
                        df_actual = st.session_state.personal
                        if not df_actual.empty and ced_limpia in df_actual["Cédula"].values:
                            st.error("Ya existe un colaborador con esa cédula en la base maestra.")
                        else:
                            pin_final = pin_in.strip().zfill(4) if pin_in.strip() else ced_limpia[-4:]
                            nuevo_id = f"SG-{len(df_actual) + 1:03d}"
                            nueva_fila = {
                                "ID": nuevo_id,
                                "Cédula": ced_limpia,
                                "PIN": pin_final,
                                "Nombre Completo": nombre_in.strip(),
                                "Sede": sede_in,
                                "Vehículo": veh_in,
                                "Vinculación": vinc_in,
                                "Estado": "Activo",
                                "Fecha Ingreso": fecha_in.strftime("%Y-%m-%d"),
                                "Fecha Corte": "",
                            }
                            aviso = st.empty()
                            aviso.markdown(
                                '<div class="login-loading-box">⏳ Guardando colaborador y actualizando tablero, por favor espere...</div>',
                                unsafe_allow_html=True,
                            )
                            res = guardar_fila_nube(
                                "Personal",
                                nueva_fila,
                                usuario=st.session_state.auth["nombre"],
                            )
                            aviso.empty()
                            if res.get("ok"):
                                sincronizar_todo_desde_nube(mostrar_toast=False)
                                st.session_state["flash_msg"] = (
                                    "success",
                                    f"✅ {nombre_in} activado con PIN `{pin_final}` y tarjetas actualizadas.",
                                )
                                st.rerun()
                            else:
                                st.error(f"Error al guardar colaborador: {res.get('error')}")
                    else:
                        st.error("Ingresa cédula y nombre completo.")

    with col_retiro:
        with st.expander("🚪 Liquidar / Retirar Personal con Fecha de Corte", expanded=True):
            df_p = st.session_state.personal
            activos_lista = df_p[df_p["Estado"] == "Activo"]["Nombre Completo"].tolist() if not df_p.empty else []
            with st.form("form_retiro"):
                persona_ret = st.selectbox("Colaborador activo:", activos_lista if activos_lista else ["Sin activos"])
                fecha_corte_ret = st.date_input("Fecha de corte / liquidación:", value=fecha_hoy_co)
                st.text_input("Motivo de retiro (opcional):", placeholder="Ej. Fin de reemplazo")

                if st.form_submit_button("🔒 Marcar como Liquidado / Retirado", use_container_width=True, type="primary"):
                    if activos_lista:
                        df_upd = st.session_state.personal.copy()
                        idx = df_upd[df_upd["Nombre Completo"] == persona_ret].index
                        df_upd.loc[idx, "Estado"] = "Liquidado / Retirado"
                        df_upd.loc[idx, "Fecha Corte"] = fecha_corte_ret.strftime("%Y-%m-%d")

                        aviso = st.empty()
                        aviso.markdown(
                            '<div class="login-loading-box">⏳ Actualizando retiro y tablero, por favor espere...</div>',
                            unsafe_allow_html=True,
                        )
                        res = reemplazar_hoja_maestra_nube(
                            "Personal",
                            df_upd,
                            usuario=st.session_state.auth["nombre"],
                        )
                        aviso.empty()
                        if res.get("ok"):
                            st.session_state.personal = normalizar_df_personal(df_upd)
                            st.session_state.ed_ver = st.session_state.get("ed_ver", 0) + 1
                            st.session_state.ultima_sincro = ahora_colombia().strftime("%I:%M:%S %p")
                            st.session_state["flash_msg"] = (
                                "warning",
                                f"🔒 {persona_ret} retirado con corte al {fecha_corte_ret}. Tablero actualizado.",
                            )
                            st.rerun()
                        else:
                            st.error(f"Error al actualizar retiro: {res.get('error')}")

    st.markdown("**Base Maestra de Mensajeros:**")
    fp1, fp2, fp3 = st.columns([1.2, 1.2, 1.6])
    df_pers_view = st.session_state.personal.copy()
    with fp1:
        sedes_p = sorted(df_pers_view["Sede"].unique().tolist()) if not df_pers_view.empty else []
        f_sede_p = st.selectbox("📍 Filtrar Sede:", ["Todas"] + sedes_p, key="f_sede_pers")
    with fp2:
        f_est_p = st.selectbox("📋 Filtrar Estado:", ["Todos", "Activo", "Liquidado / Retirado"], key="f_est_pers")
    with fp3:
        f_busq_p = st.text_input("🔎 Buscar por Nombre o Cédula:", placeholder="Ej. Mauricio o 1061...", key="f_busq_pers").strip().lower()

    if not df_pers_view.empty:
        if f_sede_p != "Todas":
            df_pers_view = df_pers_view[df_pers_view["Sede"] == f_sede_p]
        if f_est_p != "Todos":
            df_pers_view = df_pers_view[df_pers_view["Estado"] == f_est_p]
        if f_busq_p:
            df_pers_view = df_pers_view[
                df_pers_view["Nombre Completo"].str.lower().str.contains(f_busq_p, na=False)
                | df_pers_view["Cédula"].str.lower().str.contains(f_busq_p, na=False)
            ]

    st.dataframe(df_pers_view, use_container_width=True, hide_index=True)

    st.divider()
    st.subheader("🔑 Usuarios Administrativos, Encargados de Punto y Auditoría")
    st.caption(
        "Gestiona desde aquí los accesos y contraseñas de Administración SERGEM, Encargados de Punto "
        "(puedes asignarlos a una sede específica o a 'Todas') y Auditoría Cañaveral."
    )

    ed_ver = st.session_state.get("ed_ver", 0)
    edit_admins = st.data_editor(
        st.session_state.usuarios_admin,
        use_container_width=True,
        hide_index=True,
        num_rows="dynamic",
        column_config={
            "Rol": st.column_config.SelectboxColumn(
                "Rol",
                options=["admin_sergem", "encargado_punto", "auditor_canaveral"],
                required=True,
            ),
            "Sede_Asignada": st.column_config.SelectboxColumn(
                "Sede_Asignada",
                options=["Todas"] + sedes_opciones,
                required=True,
            ),
            "Estado": st.column_config.SelectboxColumn(
                "Estado",
                options=["Activo", "Inactivo"],
                required=True,
            ),
        },
        key=f"editor_usuarios_admin_{ed_ver}",
    )

    if st.button("💾 Guardar Usuarios Administrativos", type="primary"):
        df_adm_clean = normalizar_df_usuarios_admin(edit_admins)
        aviso = st.empty()
        aviso.markdown(
            '<div class="login-loading-box">⏳ Guardando usuarios administrativos, por favor espere...</div>',
            unsafe_allow_html=True,
        )
        res = reemplazar_hoja_maestra_nube(
            "Usuarios_Admin",
            df_adm_clean,
            usuario=st.session_state.auth["nombre"],
        )
        aviso.empty()
        if res.get("ok"):
            st.session_state.usuarios_admin = df_adm_clean
            st.session_state.ed_ver = st.session_state.get("ed_ver", 0) + 1
            st.session_state.ultima_sincro = ahora_colombia().strftime("%I:%M:%S %p")
            st.session_state["flash_msg"] = ("success", "✅ Usuarios administrativos actualizados.")
            st.rerun()
        else:
            st.error(f"Error al guardar usuarios administrativos: {res.get('error')}")


def render_tab_tarifas():
    mostrar_aviso_pendiente()
    st.subheader("💲 Matriz Autónoma de Tarifas y Jornada Base")
    c_j1, c_j2 = st.columns([1, 2.5])
    with c_j1:
        st.session_state.jornada_base = st.number_input(
            "Jornada Productiva Base (horas/día):",
            min_value=4.0,
            max_value=12.0,
            value=float(st.session_state.jornada_base),
            step=0.5,
        )
    with c_j2:
        st.caption(
            "Soporta 4 esquemas automáticos: **(1)** Tarifa diaria + recargo Dom/Fest por hora (Moto, Shopper), "
            "**(2)** Básico Quincenal/Mensual (Palmira Mayorista, Moto Carguero), "
            "**(3)** Tarifa Domingo a Domingo sin recargo aparte (Vans), y **(4)** Esquema 100% por hora (Pollos Villa Colombia)."
        )

    ed_ver = st.session_state.get("ed_ver", 0)
    tarifas_editadas = st.data_editor(
        st.session_state.tarifas,
        use_container_width=True,
        hide_index=True,
        num_rows="dynamic",
        column_config={
            "Tarifa Día ($)": st.column_config.NumberColumn(format="$ %.2f"),
            "Valor Hora Extra ($)": st.column_config.NumberColumn(format="$ %.2f"),
            "Tarifa Fija Dom/Fest ($)": st.column_config.NumberColumn(format="$ %.2f"),
            "Valor Hora Recargo Dom/Fest ($)": st.column_config.NumberColumn(format="$ %.2f"),
            "Valor Hora Base ($)": st.column_config.NumberColumn(format="$ %.2f"),
            "Observación_Prefactura": st.column_config.TextColumn(width="large"),
        },
        key=f"editor_tarifas_admin_{ed_ver}",
    )

    if st.button("💾 Guardar Tarifas", type="primary"):
        tarifas_limpias = normalizar_df_tarifas(tarifas_editadas)
        aviso = st.empty()
        aviso.markdown(
            '<div class="login-loading-box">⏳ Guardando matriz de tarifas, por favor espere...</div>',
            unsafe_allow_html=True,
        )
        res = reemplazar_hoja_maestra_nube(
            "Tarifas",
            tarifas_limpias,
            usuario=st.session_state.auth["nombre"],
        )
        aviso.empty()
        if res.get("ok"):
            st.session_state.tarifas = tarifas_limpias
            st.session_state.ed_ver = st.session_state.get("ed_ver", 0) + 1
            st.session_state.ultima_sincro = ahora_colombia().strftime("%I:%M:%S %p")
            st.session_state["flash_msg"] = ("success", "✅ Tarifas actualizadas correctamente.")
            st.rerun()
        else:
            st.error(f"Error al guardar tarifas: {res.get('error')}")


def render_tab_digitacion_rapida():
    mostrar_aviso_pendiente()
    st.subheader("⚡ Digitación Rápida Administrativa (Contingencia / Planillas Físicas)")
    st.caption(
        "Permite registrar turnos de cualquier mensajero directamente desde Administración "
        "(ideal para cargar planillas físicas o ajustes puntuales)."
    )

    df_p = st.session_state.personal
    if df_p.empty:
        st.warning("Primero registra trabajadores en la pestaña Personal y Usuarios.")
        return

    opciones_pers = {
        f"{row['Nombre Completo']} ({row['Cédula']} - {row['Sede']})": row
        for _, row in df_p.iterrows()
    }
    sedes_canaveral = obtener_catalogo_sedes_canaveral(incluir_opcion_otra=True)
    vehiculos_disp = sorted(st.session_state.tarifas["Vehículo"].unique().tolist()) or ["Moto", "Van", "Shopper", "Moto Carguero"]

    modalidad_adm = st.selectbox(
        "⏱️ Modalidad de jornada:",
        [
            "Jornada Completa (con almuerzo)",
            "Jornada Completa — Turno derecho (sin almuerzo)",
            "Media Jornada AM (0.5 día — sin almuerzo)",
            "Media Jornada PM (0.5 día — sin almuerzo)",
        ],
        key="adm_modalidad_jornada",
    )
    es_mj_am_adm = modalidad_adm.startswith("Media Jornada AM")
    es_mj_pm_adm = modalidad_adm.startswith("Media Jornada PM")
    es_media_j_adm = es_mj_am_adm or es_mj_pm_adm
    turno_derecho_adm = es_media_j_adm or ("Turno derecho" in modalidad_adm)

    with st.form("form_digitacion_admin", clear_on_submit=False):
        sel_label = st.selectbox("Selecciona el Mensajero:", list(opciones_pers.keys()))
        cs1, cs2 = st.columns(2)
        sede_adm_sel = cs1.selectbox("📍 Sede / Cliente:", sedes_canaveral)
        veh_adm = cs2.selectbox("🚚 Vehículo:", vehiculos_disp)
        otra_sede_adm = st.text_input(
            "✍️ Si elegiste 'Otra sede / Otro cliente', escribe aquí el nombre:",
            placeholder="Ej. Éxito Chipichape, Carulla, Apoyo Externo...",
            key="adm_otra_sede_txt",
        ).strip()
        permitir_multi_adm = st.checkbox(
            "➕ Permitir turno adicional en otra sede/cliente en esta misma fecha",
            value=False,
            key="adm_allow_multi_sede",
        )

        if turno_derecho_adm:
            if es_mj_am_adm:
                d_in, d_out = time(8, 0), time(11, 30)
            elif es_mj_pm_adm:
                d_in, d_out = time(14, 0), time(17, 30)
            else:
                d_in, d_out = time(9, 0), time(15, 0)
            c1, c2, c3 = st.columns(3)
            f_turno = c1.date_input("Fecha:", value=hoy_colombia(), key="adm_f_turno")
            h_in = c2.time_input("Ingreso:", value=d_in, key=f"adm_h_in_{modalidad_adm}")
            h_out = c3.time_input("Salida Turno:", value=d_out, key=f"adm_h_out_{modalidad_adm}")
            h_sa = time(0, 0)
            h_ra = time(0, 0)
        else:
            c1, c2, c3, c4, c5 = st.columns(5)
            f_turno = c1.date_input("Fecha:", value=hoy_colombia(), key="adm_f_turno")
            h_in = c2.time_input("Ingreso:", value=time(7, 0), key="adm_h_in")
            h_sa = c3.time_input("Salida Alm.:", value=time(12, 0), key="adm_h_sa")
            h_ra = c4.time_input("Regreso Alm.:", value=time(13, 0), key="adm_h_ra")
            h_out = c5.time_input("Salida Turno:", value=time(16, 30), key="adm_h_out")

        c_obs, c_est = st.columns([2.2, 1])
        obs_adm = c_obs.text_input("Observación / Planilla:", placeholder="Ej. Cargado desde planilla física #104")
        est_adm = c_est.selectbox("Estado inicial:", ["Aprobado", "Pendiente Aprobación"])

        if st.form_submit_button("💾 Guardar Turno", type="primary", use_container_width=True):
            persona = opciones_pers[sel_label]
            f_str = f_turno.strftime("%Y-%m-%d")
            q_turno_adm = obtener_quincena_label(f_str)
            sede_adm = otra_sede_adm if sede_adm_sel == OPCION_OTRA_SEDE else sede_adm_sel
            if es_quincena_cerrada(q_turno_adm):
                st.error(
                    f"🔒 La quincena **{q_turno_adm}** está cerrada/congelada. "
                    "No se pueden agregar nuevas marcaciones a cortes ya liquidados."
                )
            elif sede_adm_sel == OPCION_OTRA_SEDE and not sede_adm:
                st.error("Por favor escribe el nombre de la sede o cliente en el campo correspondiente.")
            elif existe_turno_duplicado(
                persona["Cédula"],
                f_str,
                sede=(sede_adm if permitir_multi_adm else None),
                consultar_nube_si_vacio=True,
            ):
                st.error(
                    f"⚠️ Ya existe un turno registrado para {persona['Nombre Completo']} en la fecha {f_str}"
                    + (f" (Sede: {sede_adm})." if permitir_multi_adm else ". Marca la casilla de turno adicional si fue en otro cliente/sede.")
                )
            else:
                es_ph = es_esquema_por_hora(sede_adm, veh_adm)
                calc = calcular_jornada_automatica(
                    f_turno, h_in, h_sa, h_ra, h_out,
                    st.session_state.jornada_base, por_hora=es_ph,
                    sin_almuerzo=turno_derecho_adm, media_jornada=es_media_j_adm,
                )
                obs_limp_adm = obs_adm.strip()
                if es_mj_am_adm:
                    obs_final_adm = f"[MEDIA JORNADA AM] {obs_limp_adm}".strip()
                elif es_mj_pm_adm:
                    obs_final_adm = f"[MEDIA JORNADA PM] {obs_limp_adm}".strip()
                elif turno_derecho_adm:
                    obs_final_adm = obs_limp_adm if obs_limp_adm else "Turno derecho | Cargado por Administración"
                else:
                    obs_final_adm = obs_limp_adm if obs_limp_adm else "Cargado por Administración"
                fila = {
                    "ID_Reg": generar_siguiente_id_registro(),
                    "Fecha": f_str,
                    "Día": f_turno.day,
                    "Día Semana": calc["dia_semana"],
                    "Tipo Día": calc["tipo_dia"],
                    "Sede": sede_adm,
                    "Cédula": persona["Cédula"],
                    "Mensajero": persona["Nombre Completo"],
                    "Vehículo": veh_adm,
                    "Ingreso": h_in.strftime("%H:%M"),
                    "Salida Almuerzo": "00:00" if turno_derecho_adm else h_sa.strftime("%H:%M"),
                    "Regreso Almuerzo": "00:00" if turno_derecho_adm else h_ra.strftime("%H:%M"),
                    "Salida Turno": h_out.strftime("%H:%M"),
                    "Horas Netas": calc["horas_netas"],
                    "Horas Extras": calc["horas_extras"],
                    "Horas Dom/Fest": calc["horas_recargo_df"],
                    "Horas Nocturnas (7pm-6am)": calc["horas_nocturnas"],
                    "Validación": est_adm,
                    "Observación / Soporte": obs_final_adm,
                    "Registrado_En": ahora_colombia().strftime("%Y-%m-%d %H:%M:%S"),
                }
                aviso = st.empty()
                aviso.markdown(
                    '<div class="login-loading-box">⏳ Guardando turno y actualizando indicadores, por favor espere...</div>',
                    unsafe_allow_html=True,
                )
                res = guardar_fila_nube(
                    "Registros_Diarios",
                    fila,
                    usuario=st.session_state.auth["nombre"],
                    allow_multi_sede=permitir_multi_adm,
                )
                if res.get("ok"):
                    sincronizar_todo_desde_nube(mostrar_toast=False)
                    if est_adm == "Aprobado":
                        df_pref_auto = consolidar_desde_registros_aprobados()
                        if not df_pref_auto.empty:
                            upsert_prefactura_nube(df_pref_auto, mode="recalc", usuario=st.session_state.auth["nombre"])
                            sincronizar_todo_desde_nube(mostrar_toast=False)
                    aviso.empty()
                    st.session_state["flash_msg"] = (
                        "success",
                        f"✅ Turno de {persona['Nombre Completo']} ({f_str}) guardado y tablero actualizado.",
                    )
                    st.rerun()
                else:
                    aviso.empty()
                    st.error(f"Error al guardar: {res.get('error')}")


# ==============================================================================
# 10. CONTROLADOR PRINCIPAL DE SESIÓN Y VISTAS
# ==============================================================================
if not st.session_state.auth["autenticado"]:
    render_login()
else:
    rol_actual = st.session_state.auth["rol"]
    sede_usr_actual = st.session_state.auth.get("sede_asignada", "Todas")

    vigilar_actualizaciones_silenciosas(rol_actual, sede_usr_actual)

    toast_bg = st.session_state.pop("toast_bg_pendiente", None)
    if toast_bg:
        st.toast(toast_bg, icon="☁️")

    with st.sidebar:
        if RUTA_LOGO_SERGEM:
            st.image(str(RUTA_LOGO_SERGEM), use_container_width=True)
        st.markdown("### 🏢 SERGEM — Cañaveral")
        st.success(f"👤 **{st.session_state.auth['nombre']}**")

        c_sb1, c_sb2 = st.columns(2)
        if c_sb1.button("🔄 Sincronizar", use_container_width=True, key="sb_sync"):
            with st.spinner("⏳ Sincronizando base de datos..."):
                sincronizar_todo_desde_nube(mostrar_toast=True)
            st.rerun()
        if c_sb2.button("🚪 Salir", use_container_width=True, key="sb_salir"):
            cerrar_sesion_completa()

        if st.session_state.get("nube_conectada"):
            st.caption(f"🟢 Sincronización automática activa ({st.session_state.get('ultima_sincro', '')} CO)")
        else:
            st.caption("🔴 Sin conexión con la base de datos")

        st.divider()
        q_cerr_sb = sorted(obtener_quincenas_cerradas(), key=_clave_orden_quincena)
        txt_cerr_sb = ", ".join(q_cerr_sb) if q_cerr_sb else "Ninguna"
        st.info(
            "⏱️ **Reglas vigentes:** Jornada base **7.0 h** (o **3.5 h** en media jornada AM/PM), "
            "turno derecho, fechas exactas de novedades en Excel e **históricos protegidos**.\n\n"
            f"🔒 **Cortes congelados:** {txt_cerr_sb}"
        )
        st.caption("Desarrollado por **Gestión Logik**")

    render_encabezado_corporativo(mostrar_badges=True)

    if rol_actual == "trabajador":
        render_vista_trabajador()

    elif rol_actual == "encargado_punto":
        render_vista_encargado_punto(mostrar_cintillo_superior=True)

    elif rol_actual == "admin_sergem":
        render_barra_usuario_y_acciones(
            f'🔐 <b>Panel Administración SERGEM ({st.session_state.auth["nombre"]})</b> — Control total de prefacturación ejecutiva por grupos, nómina interna (total + detalle), validación en sitio y tarifas.',
            key_prefix="admin_sergem",
        )
        kpi_slot_admin = st.empty()
        st.write("")
        t1, t2, t3, t4, t5, t6 = st.tabs(
            [
                "📊 1. Prefactura y Glosas",
                "✅ 2. Marcaciones Diarias",
                "⚡ 3. Digitación Rápida",
                "💼 4. Nómina y Estadística",
                "👥 5. Personal y Usuarios",
                "💲 6. Tarifas y Jornada",
            ]
        )
        with t1:
            render_tab_prefactura(modo_auditor=False, kpi_placeholder=kpi_slot_admin)
        with t2:
            render_vista_encargado_punto(mostrar_cintillo_superior=False)
        with t3:
            render_tab_digitacion_rapida()
        with t4:
            render_tab_estadisticas_dias()
        with t5:
            render_tab_personal()
        with t6:
            render_tab_tarifas()

    elif rol_actual == "auditor_canaveral":
        render_barra_usuario_y_acciones(
            f'👨‍💼 <b>Auditoría Cañaveral ({st.session_state.auth["nombre"]})</b> — Revisión quincenal, glosas en columnas paralelas y descarga ejecutiva por grupos.',
            key_prefix="aud_canaveral",
        )
        kpi_slot_aud = st.empty()
        st.write("")
        ta1, ta2 = st.tabs(
            [
                "📊 1. Revisión de Prefactura y Autorización",
                "📋 2. Respaldo de Marcaciones Horarias (Solo Lectura)",
            ]
        )
        with ta1:
            render_tab_prefactura(modo_auditor=True, kpi_placeholder=kpi_slot_aud)
        with ta2:
            st.subheader("📋 Bitácora Horaria Auditada")
            df_bit = normalizar_df_registros(st.session_state.registros_diarios.copy())
            if "Horas Nocturnas (7pm-6am)" in df_bit.columns:
                df_bit = df_bit.drop(columns=["Horas Nocturnas (7pm-6am)"])
            if not df_bit.empty:
                df_bit["_Mes"] = df_bit["Fecha"].apply(_etiqueta_mes_desde_fecha)
                fb1, fb2, fb3 = st.columns([1.2, 1.2, 1.5])
                with fb1:
                    f_mes_b = st.selectbox("📅 Mes:", ["Todos los meses"] + sorted(df_bit["_Mes"].unique().tolist(), reverse=True), key="f_mes_bit")
                with fb2:
                    f_sede_b = st.selectbox("📍 Sede:", ["Todas"] + sorted(df_bit["Sede"].unique().tolist()), key="f_sede_bit")
                with fb3:
                    f_busq_b = st.text_input("🔎 Buscar Mensajero / Cédula:", key="f_busq_bit").strip().lower()

                if f_mes_b != "Todos los meses":
                    df_bit = df_bit[df_bit["_Mes"] == f_mes_b]
                if f_sede_b != "Todas":
                    df_bit = df_bit[df_bit["Sede"] == f_sede_b]
                if f_busq_b:
                    df_bit = df_bit[
                        df_bit["Mensajero"].str.lower().str.contains(f_busq_b, na=False)
                        | df_bit["Cédula"].str.lower().str.contains(f_busq_b, na=False)
                    ]
                df_bit = df_bit.drop(columns=["_Mes"]).sort_values(by="Fecha", ascending=False)
            st.dataframe(df_bit, use_container_width=True, hide_index=True)
