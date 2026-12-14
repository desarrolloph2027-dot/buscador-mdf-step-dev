import io
import re
import time
import hmac
import html
import threading
from datetime import datetime
import requests
import pandas as pd
import streamlit as st
from fpdf import FPDF
from openpyxl.styles import Font, PatternFill, Border, Side
from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload

# --- CONFIGURACIÓN DE PÁGINA ---
st.set_page_config(
    page_title="MDF STEP C.I | Portal Corporativo",
    page_icon="🔷",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# --- ESTILOS CSS EJECUTIVOS ---
st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&family=JetBrains+Mono:wght@400;500&display=swap');

    html {
        scroll-behavior: smooth;
    }
    html, body, [class*="css"] {
        font-family: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif !important;
        color: #0F172A;
    }
    .stApp {
        background-color: #F4F6F9;
    }

    /* Ocultar barra lateral y elementos nativos de Streamlit */
    #MainMenu { visibility: hidden; }
    footer { visibility: hidden; }
    [data-testid="stSidebar"], [data-testid="collapsedControl"] {
        display: none !important;
    }
    header[data-testid="stHeader"] {
        background: transparent !important;
        height: 0.5rem !important;
    }
    .stDeployButton, [data-testid="stToolbar"] {
        display: none !important;
    }

    /* Lienzo al 100% del ancho de pantalla con márgenes laterales simétricos */
    .block-container, [data-testid="stMainBlockContainer"] {
        padding-top: 1.4rem !important;
        padding-bottom: 4.5rem !important;
        padding-left: 2.2rem !important;
        padding-right: 2.2rem !important;
        max-width: 100% !important;
        width: 100% !important;
    }

    /* Barra superior de sesión */
    .mdf-topbar {
        display: flex;
        justify-content: flex-end;
        align-items: center;
        background: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-radius: 10px;
        padding: 9px 16px;
        margin-bottom: 12px;
        box-shadow: 0 1px 2px rgba(15, 23, 42, 0.03);
    }

    /* Cabecera Principal (Hero Banner) */
    .mdf-hero {
        background: linear-gradient(120deg, #0F172A 0%, #1E3A8A 55%, #1D4ED8 100%);
        padding: 20px 28px;
        border-radius: 14px;
        color: #FFFFFF;
        box-shadow: 0 10px 25px -5px rgba(30, 58, 138, 0.25);
        margin-bottom: 16px;
        display: flex;
        justify-content: space-between;
        align-items: center;
        border: 1px solid rgba(255, 255, 255, 0.08);
    }
    .mdf-hero-proc {
        background: linear-gradient(120deg, #0F172A 0%, #065F46 55%, #059669 100%);
        box-shadow: 0 10px 25px -5px rgba(5, 150, 105, 0.25);
    }
    .mdf-hero-title {
        margin: 0;
        font-size: 23px;
        font-weight: 700;
        color: #FFFFFF !important;
        letter-spacing: -0.3px;
    }
    .mdf-hero-sub {
        margin: 4px 0 0 0;
        font-size: 13px;
        color: #CBD5E1 !important;
        font-weight: 400;
    }
    .mdf-badge-ver {
        background: rgba(255, 255, 255, 0.12);
        backdrop-filter: blur(6px);
        border: 1px solid rgba(255, 255, 255, 0.2);
        color: #F8FAFC;
        padding: 5px 13px;
        border-radius: 999px;
        font-size: 12px;
        font-weight: 600;
        letter-spacing: 0.3px;
    }

    /* Tarjetas Selector de Módulo Principal */
    .mdf-hub-card {
        background: #FFFFFF;
        border: 1px solid #CBD5E1;
        border-radius: 16px;
        padding: 26px 28px 22px 28px;
        box-shadow: 0 10px 25px -5px rgba(15, 23, 42, 0.06);
        transition: transform 0.18s ease, box-shadow 0.18s ease;
        margin-bottom: 10px;
        min-height: 195px;
        display: flex;
        flex-direction: column;
        justify-content: space-between;
    }
    .mdf-hub-card:hover {
        transform: translateY(-2px);
        box-shadow: 0 16px 32px -8px rgba(15, 23, 42, 0.10);
    }
    .mdf-hub-icon {
        width: 50px;
        height: 50px;
        border-radius: 13px;
        display: flex;
        align-items: center;
        justify-content: center;
        font-size: 24px;
        margin-bottom: 12px;
    }

    /* Tarjeta de Login y Acceso Denegado */
    .mdf-auth-wrapper {
        max-width: 460px;
        margin: 48px auto 18px auto;
        background: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-radius: 16px;
        padding: 40px 36px 32px 36px;
        text-align: center;
        box-shadow: 0 20px 25px -5px rgba(15, 23, 42, 0.06), 0 8px 10px -6px rgba(15, 23, 42, 0.04);
    }
    .mdf-auth-icon {
        width: 56px;
        height: 56px;
        margin: 0 auto 16px auto;
        border-radius: 14px;
        display: flex;
        align-items: center;
        justify-content: center;
        font-size: 26px;
    }

    /* Tarjetas KPI */
    .mdf-kpi-grid {
        display: grid;
        grid-template-columns: repeat(4, minmax(180px, 1fr));
        gap: 14px;
        margin-bottom: 14px;
    }
    .mdf-kpi-card {
        background: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-radius: 11px;
        padding: 13px 18px;
        box-shadow: 0 1px 3px rgba(15, 23, 42, 0.03);
        transition: transform 0.15s ease, box-shadow 0.15s ease;
    }
    .mdf-kpi-card:hover {
        transform: translateY(-2px);
        box-shadow: 0 6px 16px rgba(15, 23, 42, 0.06);
    }
    .mdf-kpi-label {
        font-size: 11px;
        font-weight: 600;
        color: #64748B;
        text-transform: uppercase;
        letter-spacing: 0.5px;
    }
    .mdf-kpi-val {
        font-size: 22px;
        font-weight: 700;
        margin-top: 4px;
        letter-spacing: -0.5px;
    }
    .mdf-kpi-sub {
        font-size: 11px;
        color: #94A3B8;
        margin-top: 2px;
    }

    /* Pestañas estilo corporativo */
    .stTabs [data-baseweb="tab-list"] {
        gap: 8px;
        background-color: #E2E8F0;
        padding: 5px;
        border-radius: 12px;
    }
    .stTabs [data-baseweb="tab"] {
        height: 38px;
        border-radius: 8px;
        padding: 0 22px;
        font-weight: 600;
        font-size: 13.5px;
        color: #475569;
        background-color: transparent;
        border: none !important;
    }
    .stTabs [aria-selected="true"] {
        background-color: #FFFFFF !important;
        color: #1D4ED8 !important;
        box-shadow: 0 1px 3px rgba(15, 23, 42, 0.1);
    }
    .stTabs [data-baseweb="tab-highlight"], .stTabs [data-baseweb="tab-border"] {
        display: none !important;
    }

    /* Botones estilizados */
    .stButton > button[kind="primary"], .stDownloadButton > button {
        background: linear-gradient(180deg, #2563EB 0%, #1D4ED8 100%) !important;
        color: #FFFFFF !important;
        border: none !important;
        border-radius: 9px !important;
        font-weight: 600 !important;
        font-size: 13.5px !important;
        padding: 0.5rem 1.1rem !important;
        box-shadow: 0 2px 6px rgba(29, 78, 216, 0.22) !important;
        transition: all 0.15s ease !important;
    }
    .stButton > button[kind="primary"]:hover, .stDownloadButton > button:hover {
        background: linear-gradient(180deg, #1D4ED8 0%, #1E40AF 100%) !important;
        box-shadow: 0 4px 12px rgba(29, 78, 216, 0.32) !important;
    }
    .stButton > button[kind="secondary"] {
        background-color: #FFFFFF !important;
        color: #1E293B !important;
        border: 1px solid #CBD5E1 !important;
        border-radius: 9px !important;
        font-weight: 600 !important;
        font-size: 13px !important;
        box-shadow: 0 1px 2px rgba(15, 23, 42, 0.04) !important;
    }
    .stButton > button[kind="secondary"]:hover {
        background-color: #F8FAFC !important;
        border-color: #94A3B8 !important;
    }

    /* Vista previa de tabla estilo Excel en Carga Masiva */
    .mdf-excel-preview-box {
        background: #FFFFFF;
        border: 1px solid #CBD5E1;
        border-radius: 11px;
        padding: 14px 18px;
        margin-top: 10px;
        margin-bottom: 10px;
        box-shadow: 0 1px 3px rgba(15, 23, 42, 0.03);
    }
    .mdf-excel-preview-title {
        font-size: 13.5px;
        font-weight: 700;
        color: #1D4ED8;
        margin-bottom: 4px;
    }
    .mdf-excel-preview-sub {
        font-size: 12px;
        color: #64748B;
        margin-bottom: 10px;
    }
    .mdf-excel-table {
        width: 100%;
        max-width: 660px;
        border-collapse: collapse;
        font-size: 12.5px;
        background: #FFFFFF;
    }
    .mdf-excel-table th {
        background-color: #E2E8F0;
        color: #334155;
        font-weight: 700;
        text-align: center;
        padding: 6px 10px;
        border: 1px solid #CBD5E1;
    }
    .mdf-excel-table td {
        padding: 7px 12px;
        border: 1px solid #CBD5E1;
        font-family: 'JetBrains Mono', monospace;
        font-size: 12px;
        color: #0F172A;
    }
    .mdf-excel-row-num {
        background-color: #E2E8F0 !important;
        color: #334155 !important;
        font-family: 'Inter', sans-serif !important;
        font-weight: 700;
        text-align: center;
        width: 36px;
    }
    .mdf-excel-hdr-green {
        background-color: #14532D !important;
        color: #FFFFFF !important;
        font-family: 'Inter', sans-serif !important;
        font-weight: 700;
    }
    .mdf-badge-req {
        background-color: #FFFFFF;
        color: #14532D;
        font-size: 9.5px;
        font-weight: 800;
        padding: 2px 6px;
        border-radius: 4px;
        margin-left: 6px;
        letter-spacing: 0.3px;
        vertical-align: middle;
    }
    .mdf-badge-opt {
        background-color: #FFFFFF;
        color: #B45309;
        font-size: 9.5px;
        font-weight: 800;
        padding: 2px 6px;
        border-radius: 4px;
        margin-left: 6px;
        letter-spacing: 0.3px;
        vertical-align: middle;
    }

    /* Alertas corporativas */
    .mdf-alert {
        border-radius: 11px;
        padding: 13px 16px;
        margin-bottom: 12px;
        font-size: 13px;
    }
    .mdf-alert-red {
        background: #FEF2F2;
        border: 1px solid #FECACA;
        border-left: 5px solid #DC2626;
        color: #7F1D1D;
    }
    .mdf-alert-amber {
        background: #FFFBEB;
        border: 1px solid #FDE68A;
        border-left: 5px solid #D97706;
        color: #78350F;
    }
    .mdf-alert-list {
        margin-top: 6px;
        max-height: 125px;
        overflow-y: auto;
        background: rgba(255, 255, 255, 0.78);
        padding: 8px 12px;
        border-radius: 7px;
        border: 1px solid rgba(0, 0, 0, 0.06);
        line-height: 1.45;
    }

    /* Grilla adaptable de 2 columnas para fichas */
    .mdf-fichas-grid {
        display: grid;
        grid-template-columns: repeat(auto-fit, minmax(560px, 1fr));
        gap: 14px;
        align-items: start;
    }

    /* Tarjetas de Fichas Técnicas (ALTA DENSIDAD COMPACTA) */
    .mdf-ficha-card {
        background: #FFFFFF;
        border: 1px solid #CBD5E1;
        border-radius: 10px;
        margin-bottom: 4px;
        overflow: hidden;
        box-shadow: 0 1px 3px rgba(15, 23, 42, 0.04);
    }
    .mdf-ficha-head {
        background: #1E293B;
        color: #F8FAFC;
        padding: 6px 14px;
        font-size: 12.5px;
        font-weight: 600;
        display: flex;
        justify-content: space-between;
        align-items: center;
    }
    .mdf-ficha-head-proc {
        background: #065F46;
    }
    .mdf-ficha-table {
        width: 100%;
        border-collapse: collapse;
        font-size: 12px;
    }
    .mdf-ficha-table tr:nth-child(even) {
        background-color: #F8FAFC;
    }
    .mdf-ficha-table td {
        padding: 3px 12px !important;
        line-height: 1.28 !important;
        border-bottom: 1px solid #E2E8F0;
        vertical-align: middle;
    }
    .mdf-ficha-sec td {
        background-color: #EFF6FF !important;
        color: #1E3A8A !important;
        font-weight: 700 !important;
        font-size: 11px !important;
        text-transform: uppercase;
        letter-spacing: 0.5px;
        padding: 4px 12px !important;
    }
    .mdf-ficha-sec-proc td {
        background-color: #ECFDF5 !important;
        color: #065F46 !important;
    }
    .mdf-ficha-key {
        width: 40%;
        font-weight: 600;
        color: #475569;
    }
    .mdf-ficha-val {
        color: #0F172A;
        font-family: 'JetBrains Mono', monospace;
        font-size: 11.8px;
    }

    /* Botón flotante en esquina inferior derecha */
    .mdf-float-top {
        position: fixed;
        bottom: 24px;
        right: 26px;
        z-index: 9999;
        background: linear-gradient(135deg, #0F172A 0%, #1D4ED8 100%);
        color: #FFFFFF !important;
        text-decoration: none !important;
        padding: 11px 16px;
        border-radius: 999px;
        font-size: 13px;
        font-weight: 700;
        letter-spacing: 0.2px;
        box-shadow: 0 10px 25px rgba(15, 23, 42, 0.32);
        border: 2px solid #FFFFFF;
        display: inline-flex;
        align-items: center;
        gap: 6px;
        transition: transform 0.18s ease, box-shadow 0.18s ease;
    }
    .mdf-float-top:hover {
        transform: translateY(-3px) scale(1.03);
        box-shadow: 0 14px 30px rgba(29, 78, 216, 0.45);
        color: #FFFFFF !important;
    }
</style>
""", unsafe_allow_html=True)

# --- CONSTANTES DE TIEMPO DE SESIÓN (30 MINUTOS) ---
SESSION_TIMEOUT_SEG = 30 * 60  # 1800 segundos = 30 minutos

# --- ESTADO BASE LIMPIO POR USUARIO ---
defaults_sesion = {
    'modulo_activo': None,
    'auth_imports_ok': False,
    'auth_procurement_ok': False,
    'res_exactas': {'cards': [], 'excel': [], 'meta': []},
    'res_otra_feria': {'cards': [], 'excel': [], 'meta': []},
    'res_sap': {'cards': [], 'excel': [], 'meta': []},
    'incluir_otra_feria': None,
    'faltantes_po': [],
    'faltantes_para_sap': [],
    'faltantes_export': [],
    'problemas_otra_feria': [],
    'kpi_busqueda': None,
    'busqueda_activa': False,
    'modo_ultima_busqueda': 0,
    'excel_tiene_col_feria': False,
    'recuperados_directo_mdf': 0,
    'sap_consultado': False,
    'msg_sap': "",
    'proc_busqueda_activa': False,
    'proc_cards': [],
    'proc_excel': [],
    'proc_meta': [],
    'proc_faltantes': [],
    'proc_kpi': {'analizados': 0, 'encontrados': 0, 'no_encontrados': 0},
    'visita_inicial_registrada': False
}

def reiniciar_estado_sesion():
    for k, v in defaults_sesion.items():
        st.session_state[k] = v
    st.session_state.pop('_owner_email', None)
    st.session_state.pop('_last_activity_ts', None)

def cerrar_sesion_limpia():
    reiniciar_estado_sesion()
    st.logout()
    st.stop()

# --- CONTROL DE ACCESO OAUTH (GOOGLE LOGIN + LISTA BLANCA) ---
CORREOS_AUTORIZADOS = [str(c).strip().lower() for c in st.secrets.get("CORREOS_AUTORIZADOS", [])]

if not st.user.is_logged_in:
    reiniciar_estado_sesion()
    st.markdown("""
    <div class="mdf-auth-wrapper">
        <div class="mdf-auth-icon" style="background: #EFF6FF; color: #1D4ED8;">🔷</div>
        <div style="font-size: 11.5px; font-weight: 700; color: #2563EB; text-transform: uppercase; letter-spacing: 1px; margin-bottom: 6px;">
            MDF STEP C.I
        </div>
        <h2 style="margin: 0 0 10px 0; color: #0F172A; font-size: 22px; font-weight: 700;">
            Portal Técnico Corporativo
        </h2>
        <p style="color: #64748B; font-size: 14px; line-height: 1.5; margin-bottom: 6px;">
            Acceso restringido a personal autorizado.<br>Inicie sesión con su cuenta de Google institucional o habilitada.
        </p>
    </div>
    """, unsafe_allow_html=True)
    _, col_btn, _ = st.columns([1.35, 1.3, 1.35])
    with col_btn:
        if st.button("🔐 Continuar con Google", type="primary", use_container_width=True):
            st.login("google")
    st.stop()

usuario_actual = str(st.user.email).strip().lower()
nombre_usuario = str(getattr(st.user, "name", usuario_actual)).strip()

# --- CONTROL DE EXPIRACIÓN POR INACTIVIDAD (30 MINUTOS) Y AISLAMIENTO POR USUARIO ---
ahora_ts = time.time()
usuario_sesion_previo = st.session_state.get('_owner_email', '')
ultima_actividad_ts = st.session_state.get('_last_activity_ts', ahora_ts)

if usuario_sesion_previo and usuario_sesion_previo != usuario_actual:
    reiniciar_estado_sesion()
    st.session_state['_owner_email'] = usuario_actual
    st.session_state['_last_activity_ts'] = ahora_ts
elif (ahora_ts - ultima_actividad_ts) > SESSION_TIMEOUT_SEG:
    cerrar_sesion_limpia()
else:
    st.session_state['_owner_email'] = usuario_actual
    st.session_state['_last_activity_ts'] = ahora_ts

if usuario_actual not in CORREOS_AUTORIZADOS:
    st.markdown(f"""
    <div class="mdf-auth-wrapper" style="border-top: 4px solid #DC2626;">
        <div class="mdf-auth-icon" style="background: #FEF2F2; color: #DC2626;">⛔</div>
        <h2 style="margin: 0 0 10px 0; color: #DC2626; font-size: 21px; font-weight: 700;">
            Acceso No Autorizado
        </h2>
        <p style="color: #334155; font-size: 14px; line-height: 1.5; margin-bottom: 12px;">
            La cuenta <b>{html.escape(usuario_actual)}</b> no cuenta con permisos activos para ingresar a esta plataforma.
        </p>
        <p style="color: #64748B; font-size: 12.5px; margin-bottom: 4px;">
            Solicite la habilitación de su usuario a Pablo Huerta Berrios (Supply Chain).
        </p>
    </div>
    """, unsafe_allow_html=True)
    _, col_out, _ = st.columns([1.35, 1.3, 1.35])
    with col_out:
        if st.button("🚪 Cerrar sesión y cambiar cuenta", type="primary", use_container_width=True):
            cerrar_sesion_limpia()
    st.stop()

# --- INICIALIZACIÓN DE LLAVES FALTANTES EN SESIÓN ---
for k, v in defaults_sesion.items():
    if k not in st.session_state:
        st.session_state[k] = v

# --- CONSTANTES Y SECRETOS ---
HOJAS_AUXILIARES_EXCLUIDAS = {
    'MACH MADRE', 'CONBINACIONES', 'COMBINACIONES',
    'CLASIFICACIÓNMDF', 'CLASIFICACIONMDF', 'CLASIFICACION MDF', 'CLASIFICACIÓN MDF',
    'MDF SAP', 'MDF_SAP', 'MDFSAP'
}

URL_REGISTRO_VISITAS = st.secrets.get("URL_REGISTRO_VISITAS", "")
DRIVE_FILE_ID = str(st.secrets.get("DRIVE_FILE_ID", "")).strip()
STEP_FILE_ID = str(st.secrets.get("STEP_FILE_ID", "")).strip()

CLAVE_IMPORTS = str(st.secrets.get("CLAVE_IMPORTS", "CI2027")).strip()
CLAVE_PROCUREMENT = str(st.secrets.get("CLAVE_PROCUREMENT", "CIprocu.2027")).strip()

# Guardia de seguridad de módulo
if st.session_state.get('modulo_activo') == 'imports' and not st.session_state.get('auth_imports_ok'):
    st.session_state['modulo_activo'] = None
elif st.session_state.get('modulo_activo') == 'procurement' and not st.session_state.get('auth_procurement_ok'):
    st.session_state['modulo_activo'] = None

# --- CONEXIÓN AUTOMÁTICA A GOOGLE DRIVE ---
@st.cache_data(ttl=1800, show_spinner=False)
def descargar_archivo_desde_drive(file_id, nombre_param="DRIVE_FILE_ID"):
    tiene_sa = "gcp_service_account" in st.secrets
    if not tiene_sa and not file_id:
        return None, None, f"No se detectaron ni `gcp_service_account` ni `{nombre_param}` en la raíz de Secrets."
    if not tiene_sa:
        return None, None, "Falta el bloque `[gcp_service_account]` en la raíz de Secrets."
    if not file_id:
        return None, None, f"Falta `{nombre_param}` en la raíz de Secrets (colócalo arriba de `[auth]`)."
    try:
        creds_dict = dict(st.secrets["gcp_service_account"])
        creds = service_account.Credentials.from_service_account_info(
            creds_dict,
            scopes=["https://www.googleapis.com/auth/drive.readonly"]
        )
        service = build("drive", "v3", credentials=creds, cache_discovery=False)

        meta = service.files().get(
            fileId=file_id,
            fields="name, modifiedTime, size",
            supportsAllDrives=True
        ).execute()

        request = service.files().get_media(fileId=file_id, supportsAllDrives=True)
        fh = io.BytesIO()
        downloader = MediaIoBaseDownload(fh, request)
        done = False
        while not done:
            _, done = downloader.next_chunk()

        return fh.getvalue(), meta, None
    except Exception as e:
        return None, None, f"Error de Google Drive API: {e}"

# --- FUNCIONES UTILITARIAS GENERALES ---
def fmt_num(n):
    return f"{n:,}".replace(",", ".")

def registrar_visita_silenciosa(usuario, accion="Inicio Web", detalle=""):
    if not URL_REGISTRO_VISITAS or not str(URL_REGISTRO_VISITAS).startswith("http"):
        return
    def _enviar():
        try:
            requests.post(
                URL_REGISTRO_VISITAS,
                json={"usuario": usuario, "accion": accion, "detalle": detalle},
                timeout=6
            )
        except Exception:
            pass
    threading.Thread(target=_enviar, daemon=True).start()

if not st.session_state.get('visita_inicial_registrada'):
    registrar_visita_silenciosa(usuario_actual, "Inicio Sesión Web", nombre_usuario)
    st.session_state['visita_inicial_registrada'] = True

def formatear_fecha_drive(mod_raw):
    try:
        dt_utc = datetime.fromisoformat(mod_raw.replace("Z", "+00:00"))
        return dt_utc.astimezone().strftime("%d/%m/%Y %H:%M")
    except Exception:
        return str(mod_raw)[:16].replace("T", " ")

def generar_nombre_ficha_tecnica(meta_lista, prefijo="Ficha Tecnica de "):
    if not meta_lista:
        return "Reporte STEP"
    etiquetas, vistos = [], set()
    for m in meta_lista:
        po_val = str(m.get('po', 'N/A')).strip()
        sku_val = str(m.get('sku', '')).strip()
        if not sku_val:
            continue
        etq = f"{po_val} {sku_val}" if (po_val and po_val != "N/A") else sku_val
        if etq not in vistos:
            vistos.add(etq)
            etiquetas.append(etq)
    if not etiquetas:
        return "Reporte STEP"

    partes, largo = [], 0
    for idx, etq in enumerate(etiquetas):
        sep = ", " if idx > 0 else ""
        if largo + len(sep) + len(etq) <= 140:
            partes.append(etq)
            largo += len(sep) + len(etq)
        else:
            partes.append(f"y {len(etiquetas) - idx} mas")
            break
    return re.sub(r'[\\/*?:"<>|]', '', prefijo + ", ".join(partes)).strip()

def construir_bytes_excel_reporte(df_exp):
    while not df_exp.empty and str(df_exp.iloc[-1]['CAMPO']).strip() == '' and str(df_exp.iloc[-1]['DATO']).strip() == '':
        df_exp = df_exp.iloc[:-1]

    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine='openpyxl') as writer:
        df_exp[['CAMPO', 'DATO']].to_excel(writer, index=False, header=False, sheet_name='Reporte')
        ws = writer.sheets['Reporte']
        fill_header = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
        fill_sec = PatternFill(start_color="EEF2FF", end_color="EEF2FF", fill_type="solid")
        font_header = Font(bold=True, color="1F4E78")
        font_sec = Font(bold=True, color="1E3A8A", size=10)
        font_bold = Font(bold=True)
        borde_fino = Border(bottom=Side(style='thin', color='E0E0E0'))
        borde_cierre = Border(bottom=Side(style='medium', color='1D4ED8'))

        for row_idx, (_, r_data) in enumerate(df_exp.iterrows(), start=1):
            campo_txt = str(r_data['CAMPO'])
            tipo_fila = str(r_data.get('_TIPO', 'DATO'))
            ca, cb = ws.cell(row=row_idx, column=1), ws.cell(row=row_idx, column=2)
            if tipo_fila == 'CABECERA' or campo_txt.startswith('FUENTE:') or campo_txt.startswith('📂 FUENTE:') or campo_txt.startswith('📦 SKU:'):
                ca.fill = cb.fill = fill_header
                ca.font = cb.font = font_header
            elif tipo_fila == 'SECCION':
                ca.fill = cb.fill = fill_sec
                ca.font = cb.font = font_sec
            elif tipo_fila == 'SEPARADOR':
                ca.border = cb.border = borde_cierre
            elif tipo_fila != 'VACIO':
                if campo_txt in ['ORDEN DE COMPRA (PO)', 'SKU / MATERIAL', 'N° de SKU', 'Número de Feria']:
                    ca.font = cb.font = font_bold
                ca.border = cb.border = borde_fino

        for col_cells in ws.columns:
            max_l = max((len(str(c.value)) for c in col_cells if c.value), default=12)
            ws.column_dimensions[col_cells[0].column_letter].width = min(max_l + 3, 85)
    return buf.getvalue()

def construir_bytes_pdf_reporte(df_exp, subtitulo_pdf="BUSCADOR MDF STEP C.I - FICHAS TECNICAS"):
    pdf = FPDF(orientation='P', unit='mm', format='A4')
    pdf.set_auto_page_break(auto=True, margin=14)
    pdf.add_page()

    def _safe_txt(t):
        s = str(t).replace('📂', '').replace('📦', '').replace('→', '->').strip()
        return s.encode('latin-1', 'replace').decode('latin-1')

    pdf.set_font("Helvetica", "B", 13)
    pdf.set_text_color(29, 78, 216)
    pdf.cell(0, 8, _safe_txt(subtitulo_pdf), new_x="LMARGIN", new_y="NEXT")
    pdf.ln(2)

    for _, r_data in df_exp.iterrows():
        tipo_fila = str(r_data.get('_TIPO', 'DATO'))
        campo = _safe_txt(r_data.get('CAMPO', ''))
        dato = _safe_txt(r_data.get('DATO', ''))

        if tipo_fila == 'CABECERA' or campo.startswith('FUENTE:') or campo.startswith('SKU:'):
            if pdf.get_y() > 245:
                pdf.add_page()
            pdf.ln(2)
            pdf.set_fill_color(217, 225, 242)
            pdf.set_text_color(31, 78, 120)
            pdf.set_font("Helvetica", "B", 9.5)
            pdf.multi_cell(0, 6.5, f"  {campo}", fill=True)
        elif tipo_fila == 'SECCION':
            if pdf.get_y() > 268:
                pdf.add_page()
            pdf.set_fill_color(238, 242, 255)
            pdf.set_text_color(30, 58, 138)
            pdf.set_font("Helvetica", "B", 8.5)
            pdf.multi_cell(0, 5.5, f"  {campo}", fill=True)
        elif tipo_fila == 'SEPARADOR':
            pdf.set_draw_color(29, 78, 216)
            y_act = pdf.get_y() + 1.5
            pdf.line(10, y_act, 200, y_act)
            pdf.ln(4)
        elif tipo_fila == 'VACIO':
            continue
        else:
            es_clave = campo in ['ORDEN DE COMPRA (PO)', 'SKU / MATERIAL', 'N° de SKU', 'Número de Feria', 'Numero de Feria']
            pdf.set_text_color(32, 33, 36)
            pdf.set_font("Helvetica", "B" if es_clave else "", 8.5)
            y_ini = pdf.get_y()
            if y_ini > 272:
                pdf.add_page()
                y_ini = pdf.get_y()
            pdf.set_xy(10, y_ini)
            pdf.multi_cell(68, 5, campo)
            y_desp_c = pdf.get_y()

            pdf.set_xy(80, y_ini)
            pdf.multi_cell(120, 5, dato)
            y_desp_d = pdf.get_y()

            y_fin = max(y_desp_c, y_desp_d)
            pdf.set_draw_color(230, 230, 230)
            pdf.line(10, y_fin, 200, y_fin)
            pdf.set_y(y_fin + 0.5)

    return bytes(pdf.output())

def construir_bytes_excel_simple(lista_dicts, nombre_hoja="Datos"):
    buf = io.BytesIO()
    df_out = pd.DataFrame(lista_dicts) if lista_dicts else pd.DataFrame({'INFO': ['Sin registros']})
    with pd.ExcelWriter(buf, engine='openpyxl') as writer:
        df_out.to_excel(writer, index=False, sheet_name=nombre_hoja)
        ws = writer.sheets[nombre_hoja]
        for col_cells in ws.columns:
            max_l = max((len(str(c.value)) for c in col_cells if c.value), default=12)
            ws.column_dimensions[col_cells[0].column_letter].width = max_l + 4
    return buf.getvalue()

def renderizar_tarjeta_html(titulo_hoja, badge_derecha, filas_estructuradas, estilo_proc=False):
    filas_html = []
    cls_sec = "mdf-ficha-sec mdf-ficha-sec-proc" if estilo_proc else "mdf-ficha-sec"
    cls_head = "mdf-ficha-head mdf-ficha-head-proc" if estilo_proc else "mdf-ficha-head"
    icono = "📦" if estilo_proc else "📂"

    for k, v in filas_estructuradas:
        if k == "__SECCION__":
            filas_html.append(f"<tr class='{cls_sec}'><td colspan='2'>{html.escape(str(v))}</td></tr>")
        else:
            filas_html.append(
                f"<tr><td class='mdf-ficha-key'>{html.escape(str(k))}</td>"
                f"<td class='mdf-ficha-val'>{html.escape(str(v))}</td></tr>"
            )
    return (
        f"<div class='mdf-ficha-card'>"
        f"<div class='{cls_head}'><span>{icono} {html.escape(titulo_hoja)}</span>"
        f"<span style='font-size:11.5px; opacity:0.9;'>{html.escape(badge_derecha)}</span></div>"
        f"<table class='mdf-ficha-table'>{''.join(filas_html)}</table>"
        f"</div>"
    )

# --- FUNCIONES DE NEGOCIO: MÓDULO IMPORTS ---
def es_hoja_familia_mdf(nombre_hoja, df_h):
    nombre_up = re.sub(r'\s+', ' ', str(nombre_hoja)).strip().upper()
    if nombre_up in HOJAS_AUXILIARES_EXCLUIDAS:
        return False
    if df_h is None or df_h.empty or df_h.shape[1] < 8:
        return False
    cols_up = [re.sub(r'\s+', ' ', str(c)).strip().upper() for c in df_h.columns]
    tiene_sku = any(re.search(r'\bSKU\b', c) for c in cols_up)
    tiene_feria = any('FERIA' in c for c in cols_up)
    tiene_ficha_tecnica = any(
        k in c for c in cols_up
        for k in [
            'DESCRIPCIÓN SKU', 'DESCRIPCION SKU', 'NOMBRE DEL PRODUCTO',
            'GRUPO DE ANÁLISIS', 'GRUPO DE ANALISIS', 'CÓDIGO MADRE', 'CODIGO MADRE'
        ]
    )
    return tiene_sku and tiene_feria and tiene_ficha_tecnica

def obtener_col_sku_mdf(df_h):
    cols_h = [re.sub(r'\s+', ' ', str(c)).strip().upper() for c in df_h.columns]
    patron_sku_directo = re.compile(r'^(N[°ºO]\.?\s*(DE\s*)?|N[UÚ]MERO\s*(DE\s*)?|C[OÓ]DIGO\s*(DE\s*)?)?SKU$')
    for i, c in enumerate(cols_h):
        if patron_sku_directo.match(c):
            return i
    for i, c in enumerate(cols_h):
        if re.search(r'\bSKU\b', c) and 'DESC' not in c and 'NOM' not in c:
            muestra = df_h.iloc[:, i].dropna().astype(str).str.strip().head(30)
            if not muestra.empty and muestra.str.replace(r'\.0$', '', regex=True).str.isdigit().mean() > 0.5:
                return i
    for i, c in enumerate(cols_h):
        if c in ['MATERIAL', 'ARTICULO', 'ARTÍCULO']:
            muestra = df_h.iloc[:, i].dropna().astype(str).str.strip().head(30)
            if not muestra.empty and muestra.str.replace(r'\.0$', '', regex=True).str.isdigit().mean() > 0.5:
                return i
    return -1

def obtener_col_feria_mdf(df_h):
    cols_h = [re.sub(r'\s+', ' ', str(c)).strip().upper() for c in df_h.columns]
    for i, c in enumerate(cols_h):
        if c in ['NÚMERO DE FERIA', 'NUMERO DE FERIA', 'N° FERIA', 'Nº FERIA', 'FERIA']:
            return i
    for i, c in enumerate(cols_h):
        if 'FERIA' in c:
            return i
    return 0 if df_h.shape[1] > 0 else -1

def obtener_indices_madre(df, set_skus_mdf):
    cols = list(df.columns.astype(str).str.upper().str.strip())
    idx_po, idx_sku, idx_feria = 2, 3, 4

    po_prioritarios = ['PO', 'N° PO', 'Nº PO', 'N°PO', 'NºPO', 'ORDEN DE COMPRA', 'ORDEN COMPRA']
    for i, c in enumerate(cols):
        if c in po_prioritarios:
            idx_po = i
            break

    mejor_col_sku, max_coincidencias = -1, 0
    if set_skus_mdf:
        for i in range(df.shape[1]):
            if i == idx_po:
                continue
            vals = df.iloc[:, i].dropna().astype(str).str.replace(r'\.0$', '', regex=True).str.strip().str.upper()
            coincidencias = vals.isin(set_skus_mdf).sum()
            if coincidencias > max_coincidencias:
                max_coincidencias = coincidencias
                mejor_col_sku = i
    if mejor_col_sku != -1:
        idx_sku = mejor_col_sku

    feria_prioritarios = ['FERIA', 'N° FERIA', 'Nº FERIA', 'NUMERO DE FERIA', 'NÚMERO DE FERIA']
    for i, c in enumerate(cols):
        if c in feria_prioritarios or 'FERIA' in c:
            idx_feria = i
            break
    return idx_po, idx_sku, idx_feria

@st.cache_data(show_spinner=False)
def cargar_base_consolidada(file_bytes):
    xl = pd.ExcelFile(io.BytesIO(file_bytes))
    nombre_sap = None
    for rs in xl.sheet_names:
        if re.sub(r'\s+', ' ', rs).strip().upper() in {'MDF SAP', 'MDF_SAP', 'MDFSAP'}:
            nombre_sap = rs
            break

    df_madre = pd.read_excel(xl, sheet_name='Mach Madre', dtype=str)
    df_madre = df_madre.apply(lambda x: x.str.strip() if x.dtype == "object" else x)

    diccionario_hojas = {}
    hojas_cargadas_ok = []
    for rs in xl.sheet_names:
        nombre_limpio = re.sub(r'\s+', ' ', rs).strip().upper()
        if nombre_limpio in HOJAS_AUXILIARES_EXCLUIDAS:
            continue
        try:
            temp_df = pd.read_excel(xl, sheet_name=rs, dtype=str)
            if es_hoja_familia_mdf(rs, temp_df):
                temp_df = temp_df.apply(lambda x: x.str.strip() if x.dtype == "object" else x)
                diccionario_hojas[nombre_limpio] = temp_df
                hojas_cargadas_ok.append(nombre_limpio)
        except Exception:
            pass

    skus_unicos = set()
    for _, df_h in diccionario_hojas.items():
        col_sku_h = obtener_col_sku_mdf(df_h)
        if col_sku_h != -1:
            serie = df_h.iloc[:, col_sku_h].dropna().astype(str).str.replace(r'\.0$', '', regex=True).str.strip().str.upper()
            serie = serie[~serie.isin(['', 'NAN', 'NONE'])]
            skus_unicos.update(serie.unique())

    idx_po, idx_sku, idx_feria = obtener_indices_madre(df_madre, skus_unicos)

    pos_validas = df_madre.iloc[:, idx_po].dropna().astype(str).str.replace(r'\.0$', '', regex=True).str.strip().str.upper()
    pos_validas = pos_validas[~pos_validas.isin(['', 'NAN', 'NONE'])]
    total_pos = pos_validas.nunique()

    ferias_validas = df_madre.iloc[:, idx_feria].dropna().astype(str).str.replace(r'\.0$', '', regex=True).str.strip()
    ferias_nums = [int(re.sub(r'\D', '', f)) for f in ferias_validas if re.sub(r'\D', '', f) and int(re.sub(r'\D', '', f)) > 0]
    if ferias_nums:
        tope = max(ferias_nums)
        set_f = set(ferias_nums)
        for _, df_h in diccionario_hojas.items():
            cf = obtener_col_feria_mdf(df_h)
            if cf != -1:
                for fv in df_h.iloc[:, cf].dropna().astype(str):
                    dg = re.sub(r'\D', '', fv)
                    if dg and 0 < int(dg) <= tope:
                        set_f.add(int(dg))
        f_ord = sorted(set_f)
        total_ferias = len(f_ord)
        rango_ferias = f"Feria {f_ord[0]} a {f_ord[-1]}"
    else:
        total_ferias, rango_ferias = 0, "Sin registros"

    return {
        'df_madre': df_madre,
        'diccionario_hojas': diccionario_hojas,
        'hojas_ok': hojas_cargadas_ok,
        'skus_unicos': skus_unicos,
        'idx_po': idx_po,
        'idx_sku': idx_sku,
        'idx_feria': idx_feria,
        'nombre_sap': nombre_sap,
        'total_pos': total_pos,
        'total_ferias': total_ferias,
        'rango_ferias': rango_ferias
    }

@st.cache_data(show_spinner=False)
def cargar_hoja_mdf_sap(file_bytes, nombre_hoja_sap):
    xl = pd.ExcelFile(io.BytesIO(file_bytes))
    df_sap_raw = pd.read_excel(xl, sheet_name=nombre_hoja_sap, header=None, dtype=str)
    if df_sap_raw.shape[1] > 9:
        df_sap_raw['_SKU_CLEAN'] = (
            df_sap_raw.iloc[:, 4].fillna('').astype(str)
            .str.replace(r'\.0$', '', regex=True).str.strip().str.upper()
        )
        return df_sap_raw[df_sap_raw['_SKU_CLEAN'].str.len() >= 5].copy()
    return pd.DataFrame()

def limpiar_sku_madre(s_raw, po_str, feria_str, set_skus_mdf):
    s = str(s_raw).strip().replace('.0', '').upper()
    if s in set_skus_mdf:
        return s
    if po_str and s.startswith(po_str):
        resto = s[len(po_str):]
        if feria_str and resto.endswith(feria_str) and len(resto) > len(feria_str):
            return resto[:-len(feria_str)]
        if resto:
            return resto
    return s

def normalizar_feria_usuario(f_raw):
    f_str = str(f_raw).strip().upper()
    if f_str in ['', 'NAN', 'NONE']:
        return ''
    dig = re.sub(r'\D', '', f_str)
    return str(int(dig)) if dig else f_str

def detectar_columnas_subido(df_sub):
    idx_po_up = idx_sku_up = idx_feria_up = idx_feria_ref_up = -1
    po_exactos = {
        'PO', 'N° PO', 'Nº PO', 'N°PO', 'NºPO', 'NO. PO', 'NUMERO PO', 'NÚMERO PO',
        'ORDEN DE COMPRA', 'ORDEN COMPRA', 'OC', 'N° OC', 'Nº OC',
        'CM', 'N° CM', 'Nº CM', 'CONTRATO MARCO', 'CONTRATO'
    }
    for i, c in enumerate(df_sub.columns):
        if c in po_exactos:
            idx_po_up = i
        elif c in ['SKU', 'N° SKU', 'Nº SKU', 'N° DE SKU', 'Nº DE SKU', 'MATERIAL', 'ARTICULO', 'ARTÍCULO', 'CODIGO', 'CÓDIGO']:
            idx_sku_up = i
        elif 'FERIA' in c and ('REF' in c or 'ORIG' in c or 'ANTERIOR' in c):
            idx_feria_ref_up = i
        elif c in ['FERIA', 'N° FERIA', 'Nº FERIA', 'NUMERO FERIA', 'NÚMERO DE FERIA']:
            idx_feria_up = i

    if idx_po_up == -1:
        idx_po_up = next((i for i, c in enumerate(df_sub.columns) if re.search(r'\b(PO|CM|OC)\b', c) or 'ORDEN' in c or 'CONTRATO' in c), -1)
    if idx_sku_up == -1:
        idx_sku_up = next((i for i, c in enumerate(df_sub.columns) if (re.search(r'\bSKU\b', c) or 'MATERIAL' in c or 'ARTICULO' in c) and 'DESC' not in c and 'NOM' not in c), -1)
    if idx_feria_up == -1:
        idx_feria_up = next((i for i, c in enumerate(df_sub.columns) if 'FERIA' in c and i != idx_feria_ref_up), -1)
    return idx_po_up, idx_sku_up, idx_feria_up, idx_feria_ref_up

def procesar_busqueda_items(target_items, bd, modo_actual, faltantes_po=None, excel_tiene_feria=False):
    faltantes_po = faltantes_po or []
    diccionario_hojas = bd['diccionario_hojas']
    target_skus_set = set(item['sku'].upper() for item in target_items)
    ferias_obj_set = {item['feria'] for item in target_items if item['feria'] not in ["N/A", "SIN_FERIA_MACH"]}

    hallazgos = []
    for hoja, df in diccionario_hojas.items():
        col_sku_idx = obtener_col_sku_mdf(df)
        col_feria_idx = obtener_col_feria_mdf(df)
        df_temp = df.astype(str).replace(r'\.0$', '', regex=True).apply(lambda x: x.str.strip().str.upper())

        cols_cand = [col_sku_idx] if col_sku_idx != -1 else []
        for i in range(df.shape[1]):
            if i not in cols_cand and df_temp.iloc[:, i].isin(target_skus_set).any():
                cols_cand.append(i)

        for c_idx in cols_cand:
            col_b = df_temp.iloc[:, c_idx]
            mask = col_b.isin(target_skus_set)
            if not mask.any():
                continue
            for (_, row), tgt_sku in zip(df[mask].iterrows(), col_b[mask]):
                f_val = str(row.iloc[col_feria_idx]).strip().replace('.0', '') if col_feria_idx != -1 else str(row.iloc[0]).strip().replace('.0', '')
                try:
                    f_num = int(re.sub(r'\D', '', f_val))
                except Exception:
                    f_num = 0
                hallazgos.append({'sku': tgt_sku, 'f_num': f_num, 'f_texto': f_val, 'hoja': hoja, 'row': row})
            break

    hallazgos_por_sku = {}
    for h in hallazgos:
        hallazgos_por_sku.setdefault(h['sku'], []).append(h)

    def colapsar(opciones, feria_obj_str, es_exacta=False, sin_feria=False):
        if es_exacta:
            mejores = opciones
        elif sin_feria:
            mf = max(o['f_num'] for o in opciones)
            mejores = [o for o in opciones if o['f_num'] == mf]
        else:
            try:
                fn = int(re.sub(r'\D', '', str(feria_obj_str)))
            except Exception:
                fn = None
            if fn is not None:
                ant = [o for o in opciones if o['f_num'] < fn]
                elegida = max(ant, key=lambda o: o['f_num'])['f_num'] if ant else min(opciones, key=lambda o: abs(o['f_num'] - fn))['f_num']
                mejores = [o for o in opciones if o['f_num'] == elegida]
            else:
                mf = max(o['f_num'] for o in opciones)
                mejores = [o for o in opciones if o['f_num'] == mf]

        cols_orig = diccionario_hojas[mejores[0]['hoja']].columns
        ficha = {c: "" for c in cols_orig}
        for m in mejores:
            for c, val in zip(cols_orig, m['row'].values):
                v = str(val).strip().replace('.0', '')
                if v.lower() not in ['nan', 'none', '']:
                    if ficha[c] and v not in ficha[c]:
                        ficha[c] += f" | {v}"
                    elif not ficha[c]:
                        ficha[c] = v
        return {'hoja': mejores[0]['hoja'], 'f_hallada': mejores[0]['f_texto'], 'row': pd.Series(ficha)}

    c_perf, e_perf, m_perf = [], [], []
    c_disc, e_disc, m_disc = [], [], []
    no_enc, problemas = [], []
    rec_directo = 0

    for item in target_items:
        s_tgt, feria_obj, po_asoc = item['sku'], item['feria'], item['po']
        feria_orig = item.get('feria_orig', '')
        opc = hallazgos_por_sku.get(s_tgt, [])

        if opc:
            sin_f = (feria_obj == "SIN_FERIA_MACH")
            if sin_f:
                rec_directo += 1
                mf = colapsar(opc, feria_obj, sin_feria=True)
                es_exacta = True
            else:
                try:
                    fn_cmp = int(re.sub(r'\D', '', str(feria_obj)))
                except Exception:
                    fn_cmp = None
                opc_p = [o for o in opc if o['f_texto'] == feria_obj or (fn_cmp is not None and o['f_num'] == fn_cmp)]
                es_exacta = len(opc_p) > 0
                mf = colapsar(opc_p if es_exacta else opc, feria_obj, es_exacta=es_exacta)

            titulo = f"FUENTE: {mf['hoja']} | Objetivo: PO {po_asoc}"
            ex_rows = [{'CAMPO': f"📂 {titulo}", 'DATO': '', '_TIPO': 'CABECERA'}]
            pares_card = []

            if po_asoc != "N/A":
                ex_rows.append({'CAMPO': 'ORDEN DE COMPRA (PO)', 'DATO': po_asoc, '_TIPO': 'DATO'})
                ex_rows.append({'CAMPO': 'SKU / MATERIAL', 'DATO': s_tgt, '_TIPO': 'DATO'})
                pares_card.append(('ORDEN DE COMPRA (PO)', po_asoc))
                pares_card.append(('SKU / MATERIAL', s_tgt))

            for col, val in mf['row'].items():
                v = str(val).strip()
                if v.lower() not in ['nan', 'none', '']:
                    cs = str(col).split('.')[0].strip()
                    ex_rows.append({'CAMPO': cs, 'DATO': v, '_TIPO': 'DATO'})
                    pares_card.append((cs, v))

            ex_rows.append({'CAMPO': '', 'DATO': '', '_TIPO': 'SEPARADOR'})
            ex_rows.append({'CAMPO': '', 'DATO': '', '_TIPO': 'VACIO'})

            badge = f"PO {po_asoc} • SKU {s_tgt}" if po_asoc != "N/A" else f"SKU {s_tgt}"
            card_html = renderizar_tarjeta_html(f"FUENTE: {mf['hoja']}", badge, pares_card)

            if es_exacta:
                c_perf.append(card_html)
                e_perf.extend(ex_rows)
                m_perf.append({'po': po_asoc, 'sku': s_tgt})
            else:
                fh = mf['f_hallada']
                if modo_actual == 0:
                    problemas.append(f"• PO <b>{po_asoc}</b>: No está en su feria asignada, pero existe en Feria <b>{fh}</b> ({mf['hoja']}).")
                elif modo_actual == 1:
                    problemas.append(f"• SKU <b>{s_tgt}</b>: Buscaba Feria <b>{feria_obj}</b>; disponible en Feria <b>{fh}</b> ({mf['hoja']}).")
                else:
                    problemas.append(f"• PO <b>{po_asoc}</b> | SKU <b>{s_tgt}</b>: Buscaba Feria <b>{feria_obj}</b>; disponible en Feria <b>{fh}</b> ({mf['hoja']}).")
                c_disc.append(card_html)
                e_disc.extend(ex_rows)
                m_disc.append({'po': po_asoc, 'sku': s_tgt})
        else:
            no_enc.append({'po': po_asoc, 'sku': s_tgt, 'feria': feria_obj, 'feria_orig': feria_orig})

    vistos_f, falt_unicos = set(), []
    for fi in no_enc:
        k = (fi['po'], fi['sku'], fi['feria'])
        if k not in vistos_f:
            vistos_f.add(k)
            falt_unicos.append(fi)

    if modo_actual == 0:
        pos_tot = list(dict.fromkeys(list(faltantes_po) + [x['po'] for x in falt_unicos]))
        falt_exp = [{'PO': p} for p in pos_tot]
    elif modo_actual == 1:
        falt_exp = [{'SKU': x['sku'], 'FERIA': x['feria_orig']} for x in falt_unicos]
    else:
        falt_exp = [
            {'PO': x['po'], 'SKU': x['sku'], **({'FERIA': x['feria_orig']} if excel_tiene_feria else {})}
            for x in falt_unicos
        ]

    modos_str = {0: "Imports - Búsqueda por PO", 1: "Imports - Búsqueda SKUs", 2: "Imports - Carga Masiva Excel"}
    registrar_visita_silenciosa(usuario_actual, modos_str.get(modo_actual, "Imports - Consulta"), f"{len(target_items)} reg.")

    st.session_state['res_exactas'] = {'cards': c_perf, 'excel': e_perf, 'meta': m_perf}
    st.session_state['res_otra_feria'] = {'cards': c_disc, 'excel': e_disc, 'meta': m_disc}
    st.session_state['res_sap'] = {'cards': [], 'excel': [], 'meta': []}
    st.session_state['incluir_otra_feria'] = False if not c_disc else None
    st.session_state['faltantes_po'] = faltantes_po
    st.session_state['faltantes_para_sap'] = falt_unicos
    st.session_state['faltantes_export'] = falt_exp
    st.session_state['problemas_otra_feria'] = list(dict.fromkeys(problemas))
    st.session_state['modo_ultima_busqueda'] = modo_actual
    st.session_state['excel_tiene_col_feria'] = excel_tiene_feria
    st.session_state['recuperados_directo_mdf'] = rec_directo
    st.session_state['sap_consultado'] = False
    st.session_state['msg_sap'] = ""
    st.session_state['busqueda_activa'] = True
    st.session_state['kpi_busqueda'] = {
        'analizados': len(target_items) + len(faltantes_po),
        'exactas': len(c_perf),
        'otra_feria': len(c_disc),
        'no_encontrados': len(falt_unicos) + len(faltantes_po),
        'ferias_str': ", ".join(sorted(ferias_obj_set, key=lambda x: (0, int(x)) if x.isdigit() else (1, x))) if ferias_obj_set else "Búsqueda directa en hojas MDF",
        'skus_list': list(target_skus_set)
    }

# --- FUNCIONES DE NEGOCIO: MÓDULO PROCUREMENT (STEP.xlsx) ---
@st.cache_data(show_spinner=False)
def cargar_base_procurement(file_bytes):
    xl = pd.ExcelFile(io.BytesIO(file_bytes))
    hoja_obj = xl.sheet_names[0]
    for s in xl.sheet_names:
        if 'PROCUR' in s.upper():
            hoja_obj = s
            break
    df = pd.read_excel(xl, sheet_name=hoja_obj, dtype=str)
    df.columns = [re.sub(r'\s+', ' ', str(c)).strip() for c in df.columns]
    df = df.apply(lambda x: x.str.strip() if x.dtype == "object" else x)

    col_sku = None
    for c in df.columns:
        cu = c.upper()
        if cu in ['N° DE SKU', 'NUMERO DE SKU', 'NÚMERO DE SKU', 'SKU']:
            col_sku = c
            break
    if not col_sku:
        col_sku = next((c for c in df.columns if 'SKU' in c.upper() and 'DESC' not in c.upper()), df.columns[1])

    df['_SKU_NORM'] = df[col_sku].fillna('').astype(str).str.replace(r'\.0$', '', regex=True).str.strip().str.upper()
    df = df[~df['_SKU_NORM'].isin(['', 'NAN', 'NONE'])].copy()
    return df, hoja_obj, col_sku

def limpiar_val_step(val):
    if val is None or pd.isna(val):
        return ""
    s = str(val).strip()
    if s.lower() in ['', 'nan', 'none', 'nat']:
        return ""
    return re.sub(r'\.0$', '', s)

def obtener_campo_df(row, candidatos):
    cols_map = {c.upper(): c for c in row.index}
    for cand in candidatos:
        cu = cand.upper()
        if cu in cols_map:
            v = limpiar_val_step(row[cols_map[cu]])
            if v != "":
                return v
    return ""

def ejecutar_busqueda_procurement(lista_skus, df_proc):
    cards_out, excel_out, meta_out, faltantes_out = [], [], [], []
    encontrados = 0

    for sku in lista_skus:
        matches = df_proc[df_proc['_SKU_NORM'] == sku]
        if matches.empty:
            faltantes_out.append(sku)
            continue

        encontrados += 1
        if 'Número de Feria' in matches.columns:
            matches = matches.copy()
            matches['_F_ORD'] = matches['Número de Feria'].apply(lambda x: int(re.sub(r'\D', '', str(x))) if re.sub(r'\D', '', str(x)) else 0)
            matches = matches.sort_values('_F_ORD', ascending=False)
        row = matches.iloc[0]

        desc_sku = obtener_campo_df(row, ['Descripción SKU', 'Nombre del Producto Español'])
        feria_val = obtener_campo_df(row, ['Número de Feria'])
        status_val = obtener_campo_df(row, ['Indicador De Status Compra (Habilitado Para Compra)'])
        prov_val = obtener_campo_df(row, ['Nombre De Proveedor Regular'])

        req_lote = obtener_campo_df(row, ['Indicador De Requiere Lote']) or "Sin dato"

        moq1 = obtener_campo_df(row, ['Moq1 Cantidad'])
        moq1_t = obtener_campo_df(row, ['Moq1 Tipo'])
        moq2 = obtener_campo_df(row, ['Moq2 Cantidad'])
        moq3 = obtener_campo_df(row, ['Moq3 Cantidad'])

        incoterm = obtener_campo_df(row, ['Incoterms']) or "FOB"
        c1 = obtener_campo_df(row, ['Costo 1'])
        m1 = obtener_campo_df(row, ['Moneda 1'])
        c2 = obtener_campo_df(row, ['Costo 2'])
        m2 = obtener_campo_df(row, ['Moneda 2'])
        c3 = obtener_campo_df(row, ['Costo 3'])
        m3 = obtener_campo_df(row, ['Moneda 3'])

        pp_chile = obtener_campo_df(row, ['Valor Punta Precio Chile'])
        pp_id = obtener_campo_df(row, ['Id Punta Precio'])

        handling = obtener_campo_df(row, ['Handling Charge'])

        tipo_pago = obtener_campo_df(row, ['Tipo De Pago'])
        monto_pago = obtener_campo_df(row, ['Monto Pago'])
        status_pago = obtener_campo_df(row, ['Indicador De Status Pago'])
        refundable = obtener_campo_df(row, ['Indicador De Pago Refundable'])
        um_refund = obtener_campo_df(row, ['Unidad Medida Pago Refundable'])
        cant_min_refund = obtener_campo_df(row, ['Cantidad Mínima Pago Refundable'])

        inner_sug = obtener_campo_df(row, ['Inner Sugerido'])
        master_sug = obtener_campo_df(row, ['Master Sugerido'])
        vol_master = obtener_campo_df(row, ['Volumen Master Sugerido'])
        ancho_p = obtener_campo_df(row, ['Ancho Producto Más Pack Comercial (Cms)'])
        largo_p = obtener_campo_df(row, ['Largo Producto Más Pack Comercial (Cms)'])
        prof_p = obtener_campo_df(row, ['Profundidad Producto Más Pack Comercial (Cms)'])
        vol_pack = obtener_campo_df(row, ['Volumen Producto Con Pack Comercial'])

        filas_card = []
        ex_rows = [{'CAMPO': f"📦 SKU: {sku} | {desc_sku}", 'DATO': '', '_TIPO': 'CABECERA'}]

        def _add_sec(titulo_s):
            filas_card.append(('__SECCION__', titulo_s))
            ex_rows.append({'CAMPO': titulo_s, 'DATO': '', '_TIPO': 'SECCION'})

        def _add_kv(k, v):
            if v != "":
                filas_card.append((k, v))
                ex_rows.append({'CAMPO': k, 'DATO': v, '_TIPO': 'DATO'})

        _add_kv('N° de SKU', sku)
        _add_kv('Descripción SKU', desc_sku)
        _add_kv('Número de Feria', feria_val)
        _add_kv('Status Compra', status_val)
        _add_kv('Proveedor Regular', prov_val)

        _add_sec('1. Lote, Punta Precio (PP) y Handling')
        _add_kv('Requiere Lote', req_lote)
        _add_kv('Punta Precio Chile (PP)', f"${pp_chile}" if pp_chile else "Sin dato")
        if pp_id:
            _add_kv('ID Punta Precio', pp_id)
        _add_kv('Handling Charge', handling if handling != "" else "0")

        _add_sec(f'2. Costos {incoterm} (1, 2, 3)')
        _add_kv(f'{incoterm} 1', f"{m1} {c1}".strip() if c1 != "" else "Sin dato")
        _add_kv(f'{incoterm} 2', f"{m2} {c2}".strip() if c2 != "" else "0")
        _add_kv(f'{incoterm} 3', f"{m3} {c3}".strip() if c3 != "" else "Sin dato")

        _add_sec('3. Cantidades Mínimas (MOQ)')
        _add_kv('MOQ 1 Cantidad', f"{moq1} (Tipo: {moq1_t})" if (moq1 and moq1_t) else (moq1 or "Sin dato"))
        _add_kv('MOQ 2 Cantidad', moq2 if moq2 != "" else "0")
        _add_kv('MOQ 3 Cantidad', moq3 if moq3 != "" else "Sin dato")

        _add_sec('4. Molde / Condiciones de Pago')
        _add_kv('Tipo de Pago (Molde)', tipo_pago or "NO APLICA")
        _add_kv('Monto Pago', monto_pago if monto_pago != "" else "0")
        _add_kv('Status Pago', status_pago or "N")
        _add_kv('Pago Refundable', refundable or "N")
        if um_refund and um_refund != "NO APLICA":
            _add_kv('UM Pago Refundable', um_refund)
        if cant_min_refund and cant_min_refund != "0":
            _add_kv('Cant. Mínima Refundable', cant_min_refund)

        _add_sec('5. Embalaje y Dimensiones Pack')
        _add_kv('Inner Sugerido', inner_sug or "Sin dato")
        _add_kv('Master Sugerido', master_sug or "Sin dato")
        _add_kv('Volumen Master Sugerido', vol_master or "Sin dato")
        if any([ancho_p, largo_p, prof_p]):
            dims = f"{ancho_p or '-'} x {largo_p or '-'} x {prof_p or '-'} cm"
            _add_kv('Dimensiones Pack (An x La x Pr)', dims)
        if vol_pack:
            _add_kv('Volumen con Pack Comercial', vol_pack)

        ex_rows.append({'CAMPO': '', 'DATO': '', '_TIPO': 'SEPARADOR'})
        ex_rows.append({'CAMPO': '', 'DATO': '', '_TIPO': 'VACIO'})

        badge_p = f"Feria {feria_val}" if feria_val else "STEP Procurement"
        cards_out.append(renderizar_tarjeta_html(f"SKU {sku} • {desc_sku[:42]}", badge_p, filas_card, estilo_proc=True))
        excel_out.extend(ex_rows)
        meta_out.append({'po': 'N/A', 'sku': sku})

    registrar_visita_silenciosa(usuario_actual, "Procurement - Búsqueda SKU", f"{len(lista_skus)} SKUs")

    st.session_state['proc_busqueda_activa'] = True
    st.session_state['proc_cards'] = cards_out
    st.session_state['proc_excel'] = excel_out
    st.session_state['proc_meta'] = meta_out
    st.session_state['proc_faltantes'] = faltantes_out
    st.session_state['proc_kpi'] = {
        'analizados': len(lista_skus),
        'encontrados': encontrados,
        'no_encontrados': len(faltantes_out)
    }

# --- ANCLA SUPERIOR ABSOLUTA ---
st.markdown("<div id='top-pagina' style='scroll-margin-top: 24px;'></div>", unsafe_allow_html=True)

# --- BARRA SUPERIOR DE SESIÓN ACTIVA Y NAVEGACIÓN ---
if st.session_state.get('modulo_activo') is None:
    c_usr, c_btn_out = st.columns([6.5, 1.1])
    with c_usr:
        st.markdown("""
        <div class="mdf-topbar">
            <span style="font-size:11.5px; color:#1D4ED8; font-weight:600;">🔷 Portal Unificado Supply Chain • Sesión segura (30 min)</span>
        </div>
        """, unsafe_allow_html=True)
    with c_btn_out:
        if st.button("🚪 Cerrar sesión", type="secondary", use_container_width=True):
            cerrar_sesion_limpia()
else:
    c_usr, c_home, c_sync, c_btn_out = st.columns([4.2, 1.6, 1.3, 1.1])
    with c_usr:
        st.markdown("""
        <div class="mdf-topbar">
            <span style="font-size:11.5px; color:#059669; font-weight:600;">☁️ Drive En Línea • Sesión segura (30 min)</span>
        </div>
        """, unsafe_allow_html=True)
    with c_home:
        if st.button("⬅️ Menú Principal", type="secondary", use_container_width=True, help="Volver a seleccionar Imports o Procurement"):
            st.session_state['modulo_activo'] = None
            st.rerun()
    with c_sync:
        if st.button("🔄 Sincronizar Drive", type="secondary", use_container_width=True):
            descargar_archivo_desde_drive.clear()
            cargar_base_consolidada.clear()
            cargar_hoja_mdf_sap.clear()
            cargar_base_procurement.clear()
            st.rerun()
    with c_btn_out:
        if st.button("🚪 Cerrar sesión", type="secondary", use_container_width=True):
            cerrar_sesion_limpia()

# ==============================================================================
# VISTA 0: PANTALLA PRINCIPAL CON DOBLE CONTRASEÑA POR MÓDULO
# ==============================================================================
if st.session_state.get('modulo_activo') is None:
    st.markdown("""
    <div class="mdf-hero">
        <div>
            <h1 class="mdf-hero-title">🔷 PLATAFORMA CORPORATIVA STEP C.I</h1>
            <p class="mdf-hero-sub">Seleccione su área operativa e ingrese la clave de acceso correspondiente • Supply Chain</p>
        </div>
        <div class="mdf-badge-ver">v5.4 Dev • Doble Clave</div>
    </div>
    """, unsafe_allow_html=True)

    col_imp, col_proc = st.columns(2, gap="large")

    # --- TARJETA 1: IMPORTS ---
    with col_imp:
        estado_imp = "🔓 Desbloqueado en esta sesión" if st.session_state.get('auth_imports_ok') else "🔒 Requiere clave de Imports"
        color_est_imp = "#059669" if st.session_state.get('auth_imports_ok') else "#64748B"
        st.markdown(f"""
        <div class="mdf-hub-card" style="border-top: 5px solid #1D4ED8;">
            <div>
                <div style="display:flex; justify-content:space-between; align-items:center;">
                    <div class="mdf-hub-icon" style="background: #EFF6FF; color: #1D4ED8;">🚢</div>
                    <span style="font-size:11.5px; font-weight:600; color:{color_est_imp};">{estado_imp}</span>
                </div>
                <h2 style="margin: 4px 0 8px 0; font-size: 22px; font-weight: 700; color: #0F172A;">
                    1. IMPORTS — Buscador MDF STEP
                </h2>
                <p style="color: #475569; font-size: 13.8px; line-height: 1.55; margin-bottom: 0;">
                    Extracción y validación de fichas técnicas MDF por <b>Orden de Compra (PO)</b>, <b>SKU + Feria</b> o <b>Carga Masiva Excel</b>, con cruce automático en Mach Madre y respaldo MDF SAP.
                </p>
            </div>
        </div>
        """, unsafe_allow_html=True)

        if st.session_state.get('auth_imports_ok'):
            if st.button("🚢 Ingresar a Imports (MDF STEP)", type="primary", use_container_width=True, key="go_imports_unlocked"):
                st.session_state['modulo_activo'] = 'imports'
                st.rerun()
        else:
            with st.form("form_clave_imports", border=False):
                pwd_imp = st.text_input(
                    "Contraseña de acceso Imports",
                    type="password",
                    placeholder="Ingrese la clave del área Imports...",
                    key="input_pwd_imp"
                )
                sub_imp = st.form_submit_button("🔐 Validar e Ingresar a Imports", type="primary", use_container_width=True)
                if sub_imp:
                    if hmac.compare_digest(pwd_imp.strip(), CLAVE_IMPORTS):
                        st.session_state['auth_imports_ok'] = True
                        st.session_state['modulo_activo'] = 'imports'
                        registrar_visita_silenciosa(usuario_actual, "Acceso Módulo", "Imports (Clave OK)")
                        st.rerun()
                    else:
                        registrar_visita_silenciosa(usuario_actual, "Clave Incorrecta", "Imports")
                        st.error("⛔ Contraseña incorrecta para el módulo Imports.")

    # --- TARJETA 2: PROCUREMENT ---
    with col_proc:
        estado_proc = "🔓 Desbloqueado en esta sesión" if st.session_state.get('auth_procurement_ok') else "🔒 Requiere clave de Procurement"
        color_est_proc = "#059669" if st.session_state.get('auth_procurement_ok') else "#64748B"
        st.markdown(f"""
        <div class="mdf-hub-card" style="border-top: 5px solid #059669;">
            <div>
                <div style="display:flex; justify-content:space-between; align-items:center;">
                    <div class="mdf-hub-icon" style="background: #ECFDF5; color: #059669;">📦</div>
                    <span style="font-size:11.5px; font-weight:600; color:{color_est_proc};">{estado_proc}</span>
                </div>
                <h2 style="margin: 4px 0 8px 0; font-size: 22px; font-weight: 700; color: #0F172A;">
                    2. PROCUREMENT — Consulta STEP
                </h2>
                <p style="color: #475569; font-size: 13.8px; line-height: 1.55; margin-bottom: 0;">
                    Consulta directa por <b>SKU</b> de condiciones comerciales y logísticas: <b>Requiere Lote</b>, <b>MOQ</b>, <b>FOB (1, 2, 3)</b>, <b>Punta Precio (PP)</b>, <b>Handling</b>, <b>Molde</b> y <b>Pack</b>.
                </p>
            </div>
        </div>
        """, unsafe_allow_html=True)

        if st.session_state.get('auth_procurement_ok'):
            if st.button("📦 Ingresar a Procurement (STEP)", type="primary", use_container_width=True, key="go_proc_unlocked"):
                st.session_state['modulo_activo'] = 'procurement'
                st.rerun()
        else:
            with st.form("form_clave_procurement", border=False):
                pwd_proc = st.text_input(
                    "Contraseña de acceso Procurement",
                    type="password",
                    placeholder="Ingrese la clave del área Procurement...",
                    key="input_pwd_proc"
                )
                sub_proc = st.form_submit_button("🔐 Validar e Ingresar a Procurement", type="primary", use_container_width=True)
                if sub_proc:
                    if hmac.compare_digest(pwd_proc.strip(), CLAVE_PROCUREMENT):
                        st.session_state['auth_procurement_ok'] = True
                        st.session_state['modulo_activo'] = 'procurement'
                        registrar_visita_silenciosa(usuario_actual, "Acceso Módulo", "Procurement (Clave OK)")
                        st.rerun()
                    else:
                        registrar_visita_silenciosa(usuario_actual, "Clave Incorrecta", "Procurement")
                        st.error("⛔ Contraseña incorrecta para el módulo Procurement.")

    st.stop()

# ==============================================================================
# VISTA 1: MÓDULO IMPORTS (BUSCADOR MDF STEP ORIGINAL)
# ==============================================================================
if st.session_state.get('modulo_activo') == 'imports':
    st.markdown("""
    <div class="mdf-hero">
        <div>
            <h1 class="mdf-hero-title">🚢 IMPORTS • BUSCADOR MDF STEP C.I</h1>
            <p class="mdf-hero-sub">Plataforma Corporativa de Extracción y Validación Técnica • Supply Chain</p>
        </div>
        <div class="mdf-badge-ver">v5.4 Dev • Imports</div>
    </div>
    """, unsafe_allow_html=True)

    with st.spinner("☁️ Sincronizando Consolidado MDF desde Google Drive..."):
        bytes_consolidado, meta_drive, error_drive = descargar_archivo_desde_drive(DRIVE_FILE_ID, "DRIVE_FILE_ID")

    if not bytes_consolidado:
        st.error(f"❌ No se pudo conectar con Google Drive: {error_drive}")
        st.info("Verifica en **Manage app → Settings → Secrets** que `DRIVE_FILE_ID` esté en la raíz (antes de `[auth]`) y presiona **🔄 Sincronizar Drive**.")
        st.stop()

    nombre_arch = meta_drive.get("name", "Consolidado MDF")
    fecha_fmt = formatear_fecha_drive(meta_drive.get("modifiedTime", ""))

    with st.spinner("⏳ Indexando hojas técnicas MDF STEP..."):
        bd = cargar_base_consolidada(bytes_consolidado)

    st.caption(f"☁️ Base en línea: **{nombre_arch}** (Última modificación en Drive: `{fecha_fmt}`)")

    st.markdown(f"""
    <div class="mdf-kpi-grid">
        <div class="mdf-kpi-card" style="border-top: 3px solid #2563EB;">
            <div class="mdf-kpi-label">Familias MDF Activas</div>
            <div class="mdf-kpi-val" style="color:#0F172A;">{fmt_num(len(bd['hojas_ok']))}</div>
            <div class="mdf-kpi-sub">Hojas técnicas detectadas</div>
        </div>
        <div class="mdf-kpi-card" style="border-top: 3px solid #059669;">
            <div class="mdf-kpi-label">Órdenes de Compra (PO)</div>
            <div class="mdf-kpi-val" style="color:#059669;">{fmt_num(bd['total_pos'])}</div>
            <div class="mdf-kpi-sub">Registros únicos en Mach Madre</div>
        </div>
        <div class="mdf-kpi-card" style="border-top: 3px solid #D97706;">
            <div class="mdf-kpi-label">Catálogo de SKUs</div>
            <div class="mdf-kpi-val" style="color:#D97706;">{fmt_num(len(bd['skus_unicos']))}</div>
            <div class="mdf-kpi-sub">Códigos técnicos indexados</div>
        </div>
        <div class="mdf-kpi-card" style="border-top: 3px solid #0284C7;">
            <div class="mdf-kpi-label">Cobertura de Ferias</div>
            <div class="mdf-kpi-val" style="color:#0284C7;">{fmt_num(bd['total_ferias'])}</div>
            <div class="mdf-kpi-sub">{bd['rango_ferias']}</div>
        </div>
    </div>
    """, unsafe_allow_html=True)

    with st.expander(f"Ver listado de {len(bd['hojas_ok'])} Familias MDF cargadas"):
        st.code(", ".join(bd['hojas_ok']), language=None)

    tab1, tab2, tab3 = st.tabs([
        "📋  1. Búsqueda por PO",
        "🔎  2. Búsqueda por SKU",
        "📁  3. Carga Masiva Excel"
    ])

    with tab1:
        po_input = st.text_area(
            "Números de Orden de Compra (PO)",
            placeholder="Pegue aquí una o varias PO separadas por coma, espacio o salto de línea...",
            height=95
        )
        if st.button("🔎 Consultar por PO", type="primary", key="btn_po"):
            raw_pos = po_input.strip().upper()
            if not raw_pos:
                st.warning("⚠️ Ingrese al menos un número de PO.")
            else:
                lista_pos = list(dict.fromkeys([p.replace('.0', '') for p in re.split(r'[,\s]+', raw_pos) if p]))
                df_m = bd['df_madre']
                col_po_m = df_m.iloc[:, bd['idx_po']].astype(str).str.replace(r'\.0$', '', regex=True).str.strip().str.upper()
                res_po = df_m[col_po_m.isin(lista_pos)]
                pos_enc = set(res_po.iloc[:, bd['idx_po']].astype(str).str.replace(r'\.0$', '', regex=True).str.strip().str.upper())
                pos_falt = [p for p in lista_pos if p not in pos_enc]

                items_val, vistos = [], set()
                for _, r in res_po.iterrows():
                    p = str(r.iloc[bd['idx_po']]).strip().replace('.0', '').upper()
                    f = str(r.iloc[bd['idx_feria']]).strip().replace('.0', '').upper()
                    s = limpiar_sku_madre(r.iloc[bd['idx_sku']], p, f, bd['skus_unicos'])
                    if (p, s, f) not in vistos:
                        vistos.add((p, s, f))
                        items_val.append({'po': p, 'sku': s, 'feria': f, 'feria_orig': f})

                procesar_busqueda_items(items_val, bd, modo_actual=0, faltantes_po=pos_falt)

    with tab2:
        c_sku, c_fer = st.columns([4, 1])
        with c_sku:
            sku_input = st.text_area("Códigos SKU", placeholder="Pegue aquí uno o varios SKUs...", height=95)
        with c_fer:
            feria_input = st.text_input("N° Feria Objetivo", placeholder="Ej: 97")
        if st.button("🔎 Consultar por SKU", type="primary", key="btn_sku"):
            lista_skus = list(dict.fromkeys([s.replace('.0', '') for s in re.split(r'[,\s]+', sku_input.strip().upper()) if s]))
            feria_m = normalizar_feria_usuario(feria_input)
            if not lista_skus or not feria_m:
                st.warning("⚠️ Ingrese al menos un SKU y el N° de Feria.")
            else:
                items_sku = [{'po': 'N/A', 'sku': s, 'feria': feria_m, 'feria_orig': feria_m} for s in lista_skus]
                procesar_busqueda_items(items_sku, bd, modo_actual=1)

    with tab3:
        st.markdown("**Carga Masiva Automatizada desde Excel (.xlsx / .xls)**")
        st.caption("Suba su planilla Excel (de una o varias pestañas) para cruzar masivamente con Drive, o descargue el formato de ejemplo.")
        archivo_masivo = st.file_uploader("Planilla Excel (.xlsx / .xls)", type=["xlsx", "xls"], key="up_masivo", label_visibility="collapsed")

        if archivo_masivo and st.button("🔎 Subir Excel y Buscar", type="primary", key="btn_masivo"):
            xl_sub = pd.ExcelFile(io.BytesIO(archivo_masivo.getvalue()))
            hojas_val = []
            for nh in xl_sub.sheet_names:
                df_hs = pd.read_excel(xl_sub, sheet_name=nh, dtype=str)
                if df_hs.empty:
                    continue
                df_hs.columns = [re.sub(r'\s+', ' ', str(c)).strip().upper() for c in df_hs.columns]
                for col in df_hs.columns:
                    df_hs[col] = df_hs[col].apply(lambda v: re.sub(r'\.0$', '', str(v).strip().upper()) if pd.notna(v) else '')
                pi, si, fi, fri = detectar_columnas_subido(df_hs)
                if pi != -1 and si != -1:
                    hojas_val.append((df_hs, pi, si, fi, fri))

            if not hojas_val:
                st.error("❌ No se reconocieron encabezados de PO y SKU/Material en el archivo.")
            else:
                tiene_col_f = any((fi != -1 or fri != -1) for _, _, _, fi, fri in hojas_val)
                df_m = bd['df_madre']
                mapa_exacto, mapa_sku = {}, {}
                for pm, sm_raw, fm in zip(
                    df_m.iloc[:, bd['idx_po']].astype(str).str.replace(r'\.0$', '', regex=True).str.strip().str.upper(),
                    df_m.iloc[:, bd['idx_sku']].astype(str).str.replace(r'\.0$', '', regex=True).str.strip().str.upper(),
                    df_m.iloc[:, bd['idx_feria']].astype(str).str.replace(r'\.0$', '', regex=True).str.strip().str.upper()
                ):
                    if fm in ['NAN', 'NONE', '']:
                        continue
                    sm = limpiar_sku_madre(sm_raw, pm, fm, bd['skus_unicos'])
                    fn = int(re.sub(r'\D', '', fm)) if re.sub(r'\D', '', fm) else 0
                    if (pm, sm) not in mapa_exacto or fn > mapa_exacto[(pm, sm)][1]:
                        mapa_exacto[(pm, sm)] = (fm, fn)
                    if sm not in mapa_sku or fn > mapa_sku[sm][1]:
                        mapa_sku[sm] = (fm, fn)

                items_cm, vistos = [], set()
                for df_hs, pi, si, fi, fri in hojas_val:
                    for _, r in df_hs.iterrows():
                        p, s_raw = str(r.iloc[pi]).strip().upper(), str(r.iloc[si]).strip().upper()
                        if p in ['', 'NAN', 'NONE'] or s_raw in ['', 'NAN', 'NONE']:
                            continue
                        f_raw = str(r.iloc[fri]).strip().upper() if fri != -1 and str(r.iloc[fri]).strip().upper() not in ['', 'NAN', 'NONE'] else (
                            str(r.iloc[fi]).strip().upper() if fi != -1 and str(r.iloc[fi]).strip().upper() not in ['', 'NAN', 'NONE'] else ""
                        )
                        f_orig = normalizar_feria_usuario(f_raw)
                        s = limpiar_sku_madre(s_raw, p, f_orig, bd['skus_unicos'])
                        f = f_orig or (mapa_exacto[(p, s)][0] if (p, s) in mapa_exacto else (mapa_sku[s][0] if s in mapa_sku else "SIN_FERIA_MACH"))
                        if (p, s, f) not in vistos:
                            vistos.add((p, s, f))
                            items_cm.append({'po': p, 'sku': s, 'feria': f, 'feria_orig': f_orig})

                procesar_busqueda_items(items_cm, bd, modo_actual=2, excel_tiene_feria=tiene_col_f)

        # Vista previa visual de la estructura requerida del Excel + botón de descarga
        c_prev, c_btn_fmt = st.columns([4.2, 1.4])
        with c_prev:
            st.markdown("""
            <div class="mdf-excel-preview-box">
                <div class="mdf-excel-preview-title">📊 Vista previa del formato requerido (.xlsx / .xls)</div>
                <div class="mdf-excel-preview-sub">El orden de las columnas y pestañas (Renovación / Arrastre) se detecta automáticamente:</div>
                <table class="mdf-excel-table">
                    <thead>
                        <tr>
                            <th style="width:36px;"></th>
                            <th>A</th>
                            <th>B</th>
                            <th>C</th>
                        </tr>
                    </thead>
                    <tbody>
                        <tr>
                            <td class="mdf-excel-row-num">1</td>
                            <td class="mdf-excel-hdr-green">PO <span class="mdf-badge-req">OBLIGATORIO</span></td>
                            <td class="mdf-excel-hdr-green">Material <span class="mdf-badge-req">OBLIGATORIO</span></td>
                            <td class="mdf-excel-hdr-green">FERIA <span class="mdf-badge-opt">OPCIONAL</span></td>
                        </tr>
                        <tr>
                            <td class="mdf-excel-row-num">2</td>
                            <td>4600004263</td>
                            <td>3119685000025</td>
                            <td>96</td>
                        </tr>
                        <tr>
                            <td class="mdf-excel-row-num">3</td>
                            <td>4600004278</td>
                            <td>3209567000417</td>
                            <td style="font-style:italic; color:#64748B; font-family:'Inter',sans-serif;">(vacío → busca en Drive)</td>
                        </tr>
                    </tbody>
                </table>
            </div>
            """, unsafe_allow_html=True)
        with c_btn_fmt:
            st.write("")
            st.write("")
            st.write("")
            st.write("")
            st.write("")
            bytes_tpl = construir_bytes_excel_simple(
                [{'PO': '4600004263', 'Material': '3119685000025', 'FERIA': '96'}, {'PO': '4600004278', 'Material': '3209567000417', 'FERIA': ''}],
                nombre_hoja="Carga_MDF"
            )
            st.download_button("📄 Descargar Formato", data=bytes_tpl, file_name="Formato_Carga_MDF.xlsx", type="primary", use_container_width=True)

    if st.session_state.get('busqueda_activa'):
        st.markdown("<hr style='border:none; border-top:1px solid #CBD5E1; margin: 18px 0;'>", unsafe_allow_html=True)
        kpi = st.session_state['kpi_busqueda']

        cards_consolidado = list(st.session_state['res_exactas']['cards'])
        excel_consolidado = list(st.session_state['res_exactas']['excel'])
        meta_consolidado = list(st.session_state['res_exactas']['meta'])

        if st.session_state.get('incluir_otra_feria') is True:
            cards_consolidado.extend(st.session_state['res_otra_feria']['cards'])
            excel_consolidado.extend(st.session_state['res_otra_feria']['excel'])
            meta_consolidado.extend(st.session_state['res_otra_feria']['meta'])

        if st.session_state['res_sap']['cards']:
            cards_consolidado.extend(st.session_state['res_sap']['cards'])
            excel_consolidado.extend(st.session_state['res_sap']['excel'])
            meta_consolidado.extend(st.session_state['res_sap']['meta'])

        ca1, ca2, ca3, _ = st.columns([1.8, 1.8, 1.1, 1.3])
        nombre_base_rep = generar_nombre_ficha_tecnica(meta_consolidado)
        df_rep = pd.DataFrame(excel_consolidado) if excel_consolidado else pd.DataFrame()

        with ca1:
            if not df_rep.empty:
                st.download_button(
                    "📥 Descargar Reporte Excel",
                    data=construir_bytes_excel_reporte(df_rep),
                    file_name=f"{nombre_base_rep}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True
                )
        with ca2:
            if not df_rep.empty:
                st.download_button(
                    "🖨️ Exportar PDF Ejecutivo",
                    data=construir_bytes_pdf_reporte(df_rep),
                    file_name=f"{nombre_base_rep}.pdf",
                    mime="application/pdf",
                    use_container_width=True
                )
        with ca3:
            if st.button("🗑️ Limpiar", type="secondary", use_container_width=True):
                for k, v in defaults_sesion.items():
                    if k not in ['modulo_activo', 'auth_imports_ok', 'auth_procurement_ok', 'visita_inicial_registrada']:
                        st.session_state[k] = v
                st.rerun()

        st.markdown(f"""
        <div class="mdf-kpi-grid" style="margin-top: 10px;">
            <div class="mdf-kpi-card" style="border-left: 4px solid #2563EB;">
                <div class="mdf-kpi-label">Registros Analizados</div>
                <div class="mdf-kpi-val">{kpi['analizados']}</div>
            </div>
            <div class="mdf-kpi-card" style="border-left: 4px solid #059669;">
                <div class="mdf-kpi-label">Coincidencias Exactas</div>
                <div class="mdf-kpi-val" style="color:#059669;">{kpi['exactas']}</div>
            </div>
            <div class="mdf-kpi-card" style="border-left: 4px solid #D97706;">
                <div class="mdf-kpi-label">En Otra Feria</div>
                <div class="mdf-kpi-val" style="color:#D97706;">{kpi['otra_feria']}</div>
            </div>
            <div class="mdf-kpi-card" style="border-left: 4px solid #DC2626;">
                <div class="mdf-kpi-label">No Encontrados</div>
                <div class="mdf-kpi-val" style="color:#DC2626;">{len(st.session_state['faltantes_para_sap']) + len(st.session_state['faltantes_po'])}</div>
            </div>
        </div>
        """, unsafe_allow_html=True)

        if st.session_state.get('msg_sap'):
            st.success(st.session_state['msg_sap'])

        if st.session_state.get('faltantes_po'):
            st.markdown(
                f"<div class='mdf-alert mdf-alert-amber'><b>⚠️ POs no encontradas en Mach Madre ({len(st.session_state['faltantes_po'])}):</b> {', '.join(st.session_state['faltantes_po'])}</div>",
                unsafe_allow_html=True
            )

        falt_sap = st.session_state.get('faltantes_para_sap', [])
        if falt_sap:
            modo_u = st.session_state.get('modo_ultima_busqueda', 0)
            if modo_u == 0:
                lineas_r = [f"• PO <b>{x['po']}</b> | SKU <b>{x['sku']}</b>: Sin registro en familias MDF." for x in falt_sap]
            elif modo_u == 1:
                lineas_r = [f"• SKU <b>{x['sku']}</b> | Feria <b>{x['feria_orig']}</b>: Sin registro en familias MDF." for x in falt_sap]
            else:
                lineas_r = [f"• PO <b>{x['po']}</b> | SKU <b>{x['sku']}</b>: Sin registro en familias MDF." for x in falt_sap]

            titulo_r = (
                f"⚠️ Registros sin coincidencia en Consolidado ni en MDF SAP ({len(falt_sap)}):"
                if st.session_state.get('sap_consultado') else
                f"⚠️ Registros no encontrados en Consolidado MDF ({len(falt_sap)}):"
            )
            st.markdown(
                f"<div class='mdf-alert mdf-alert-red'><b>{titulo_r}</b><div class='mdf-alert-list'>{'<br>'.join(lineas_r)}</div></div>",
                unsafe_allow_html=True
            )

            cb1, cb2, _ = st.columns([1.6, 2.2, 3.2])
            with cb1:
                st.download_button(
                    "📥 Descargar Faltantes",
                    data=construir_bytes_excel_simple(st.session_state['faltantes_export'], "Faltantes"),
                    file_name="Listado_Faltantes_MDF.xlsx",
                    use_container_width=True
                )
            with cb2:
                if bd['nombre_sap'] and not st.session_state.get('sap_consultado'):
                    if st.button("🔎 Rescatar desde MDF SAP", type="primary", use_container_width=True):
                        with st.spinner("Consultando base de respaldo MDF SAP..."):
                            df_sap = cargar_hoja_mdf_sap(bytes_consolidado, bd['nombre_sap'])
                            skus_b = {x['sku'].upper() for x in falt_sap}
                            df_mat = df_sap[df_sap['_SKU_CLEAN'].isin(skus_b)] if not df_sap.empty else pd.DataFrame()

                            st.session_state['sap_consultado'] = True
                            if df_mat.empty:
                                st.warning("⚠️ Ninguno de los SKUs faltantes fue encontrado en la hoja MDF SAP.")
                            else:
                                grupos = {k: g for k, g in df_mat.groupby('_SKU_CLEAN', sort=False)}
                                c_sap, e_sap, m_sap, siguen = [], [], [], []
                                for it in falt_sap:
                                    st_sku, po_a = it['sku'].upper(), it['po']
                                    if st_sku not in grupos:
                                        siguen.append(it)
                                        continue
                                    grp = grupos[st_sku]
                                    tit = f"FUENTE: MDF SAP (Respaldo) | SKU: {st_sku}" + (f" | PO: {po_a}" if po_a != "N/A" else "")
                                    exs = [{'CAMPO': f"📂 {tit}", 'DATO': '', '_TIPO': 'CABECERA'}]
                                    pares_sap = []

                                    if po_a != "N/A":
                                        exs.append({'CAMPO': 'ORDEN DE COMPRA (PO)', 'DATO': po_a, '_TIPO': 'DATO'})
                                        pares_sap.append(('ORDEN DE COMPRA (PO)', po_a))
                                    exs.append({'CAMPO': 'N° de SKU', 'DATO': st_sku, '_TIPO': 'DATO'})
                                    pares_sap.append(('N° de SKU', st_sku))

                                    if grp.shape[1] > 14:
                                        paises = [str(v).strip() for v in grp.iloc[:, 14].dropna().unique() if str(v).strip().lower() not in ['', 'nan', 'none']]
                                        if paises:
                                            p_str = " / ".join(dict.fromkeys(paises))
                                            exs.append({'CAMPO': 'PAÍS DE ORIGEN (SAP)', 'DATO': p_str, '_TIPO': 'DATO'})
                                            pares_sap.append(('PAÍS DE ORIGEN (SAP)', p_str))

                                    vistos_par = set()
                                    for _, rs in grp.iterrows():
                                        comp = str(rs.iloc[1]).strip().replace('.0', '') if pd.notna(rs.iloc[1]) else '0'
                                        c_raw = str(rs.iloc[6]).strip() if pd.notna(rs.iloc[6]) else ''
                                        d_raw = str(rs.iloc[9]).strip() if pd.notna(rs.iloc[9]) else ''
                                        if c_raw.lower() in ['', 'nan', 'none'] or d_raw.lower() in ['', 'nan', 'none']:
                                            continue
                                        cf = f"[Comp {comp}] {c_raw}" if comp not in ['', '0', 'nan', 'None'] else c_raw
                                        if (cf.upper(), d_raw.upper()) in vistos_par:
                                            continue
                                        vistos_par.add((cf.upper(), d_raw.upper()))
                                        exs.append({'CAMPO': cf, 'DATO': d_raw, '_TIPO': 'DATO'})
                                        pares_sap.append((cf, d_raw))

                                    exs.append({'CAMPO': '', 'DATO': '', '_TIPO': 'SEPARADOR'})
                                    exs.append({'CAMPO': '', 'DATO': '', '_TIPO': 'VACIO'})

                                    badge_s = f"PO {po_a} • SKU {st_sku}" if po_a != "N/A" else f"SKU {st_sku}"
                                    c_sap.append(renderizar_tarjeta_html("FUENTE: MDF SAP (Respaldo)", badge_s, pares_sap))
                                    e_sap.extend(exs)
                                    m_sap.append({'po': po_a, 'sku': st_sku})

                                st.session_state['res_sap'] = {'cards': c_sap, 'excel': e_sap, 'meta': m_sap}
                                st.session_state['faltantes_para_sap'] = siguen
                                if modo_u == 0:
                                    st.session_state['faltantes_export'] = [{'PO': p} for p in dict.fromkeys(list(st.session_state['faltantes_po']) + [x['po'] for x in siguen])]
                                elif modo_u == 1:
                                    st.session_state['faltantes_export'] = [{'SKU': x['sku'], 'FERIA': x['feria_orig']} for x in siguen]
                                else:
                                    st.session_state['faltantes_export'] = [{'PO': x['po'], 'SKU': x['sku']} for x in siguen]

                                extra_msg = f" (Quedan {len(siguen)} sin registro en SAP)." if siguen else " (Se rescataron todos los faltantes)."
                                st.session_state['msg_sap'] = f"✅ Rescate en MDF SAP completado: Se agregaron {len(c_sap)} ficha(s) al reporte{extra_msg}"
                                st.rerun()

        if st.session_state['res_otra_feria']['cards']:
            st.markdown(
                f"<div class='mdf-alert mdf-alert-amber'><b>⚠️ Registros disponibles en otra feria distinta a la objetivo ({len(st.session_state['res_otra_feria']['cards'])}):</b><div class='mdf-alert-list'>{'<br>'.join(st.session_state['problemas_otra_feria'])}</div></div>",
                unsafe_allow_html=True
            )
            co1, co2, _ = st.columns([2, 2, 3])
            with co1:
                if st.button("✅ Adjuntarlos al reporte", type="primary", use_container_width=True):
                    st.session_state['incluir_otra_feria'] = True
                    st.rerun()
            with co2:
                if st.button("❌ Mantener solo exactas", type="secondary", use_container_width=True):
                    st.session_state['incluir_otra_feria'] = False
                    st.rerun()

        if cards_consolidado:
            st.markdown(f"#### 📄 Fichas Técnicas Extraídas ({len(cards_consolidado)})")
            st.markdown(f"<div class='mdf-fichas-grid'>{''.join(cards_consolidado)}</div>", unsafe_allow_html=True)

        st.markdown("""
        <a href="#top-pagina" class="mdf-float-top" title="Volver al inicio de la página">
            ⬆️ Volver al inicio
        </a>
        """, unsafe_allow_html=True)

# ==============================================================================
# VISTA 2: MÓDULO PROCUREMENT (CONSULTA STEP POR SKU)
# ==============================================================================
elif st.session_state.get('modulo_activo') == 'procurement':
    st.markdown("""
    <div class="mdf-hero mdf-hero-proc">
        <div>
            <h1 class="mdf-hero-title">📦 PROCUREMENT • CONSULTA COMERCIAL STEP</h1>
            <p class="mdf-hero-sub">Extracción de Lote, MOQ, Costos FOB, Punta Precio, Handling, Molde y Pack • Supply Chain</p>
        </div>
        <div class="mdf-badge-ver">v5.4 Dev • Procurement</div>
    </div>
    """, unsafe_allow_html=True)

    with st.spinner("☁️ Sincronizando archivo STEP desde Google Drive..."):
        bytes_step, meta_step, error_step = descargar_archivo_desde_drive(STEP_FILE_ID, "STEP_FILE_ID")

    if not bytes_step:
        st.error(f"❌ No se pudo conectar con el archivo STEP en Google Drive: {error_step}")
        st.info(
            "Para activar este módulo:\n"
            "1. Sube `STEP.xlsx` a Google Drive y compártelo (como Lector) con `lector-mdf-drive@buscador-mdf-step.iam.gserviceaccount.com`.\n"
            "2. Agrega `STEP_FILE_ID = \"ID_DEL_ARCHIVO_STEP\"` en la raíz de **Manage app → Settings → Secrets** (junto a `DRIVE_FILE_ID`).\n"
            "3. Presiona **🔄 Sincronizar Drive**."
        )
        st.stop()

    nombre_step = meta_step.get("name", "STEP.xlsx")
    fecha_step = formatear_fecha_drive(meta_step.get("modifiedTime", ""))

    with st.spinner("⏳ Indexando maestro comercial STEP..."):
        df_proc, hoja_proc, col_sku_proc = cargar_base_procurement(bytes_step)

    st.caption(f"☁️ Base en línea: **{nombre_step}** • Pestaña: `{hoja_proc}` (Última modificación en Drive: `{fecha_step}`)")

    total_skus_step = df_proc['_SKU_NORM'].nunique()
    habilitados = (df_proc.get('Indicador De Status Compra (Habilitado Para Compra)', pd.Series(dtype=str)).str.upper() == 'S').sum()
    con_lote = (df_proc.get('Indicador De Requiere Lote', pd.Series(dtype=str)).str.upper().isin(['S', 'SI', 'SÍ'])).sum()
    provs_unicos = df_proc.get('Nombre De Proveedor Regular', pd.Series(dtype=str)).dropna().nunique()

    st.markdown(f"""
    <div class="mdf-kpi-grid">
        <div class="mdf-kpi-card" style="border-top: 3px solid #059669;">
            <div class="mdf-kpi-label">SKUs Indexados STEP</div>
            <div class="mdf-kpi-val" style="color:#0F172A;">{fmt_num(total_skus_step)}</div>
            <div class="mdf-kpi-sub">Registros únicos en maestro</div>
        </div>
        <div class="mdf-kpi-card" style="border-top: 3px solid #2563EB;">
            <div class="mdf-kpi-label">Habilitados Compra</div>
            <div class="mdf-kpi-val" style="color:#2563EB;">{fmt_num(habilitados)}</div>
            <div class="mdf-kpi-sub">Status compra activo (S)</div>
        </div>
        <div class="mdf-kpi-card" style="border-top: 3px solid #D97706;">
            <div class="mdf-kpi-label">Requieren Lote</div>
            <div class="mdf-kpi-val" style="color:#D97706;">{fmt_num(con_lote)}</div>
            <div class="mdf-kpi-sub">SKUs con control de lote</div>
        </div>
        <div class="mdf-kpi-card" style="border-top: 3px solid #0284C7;">
            <div class="mdf-kpi-label">Proveedores Regulares</div>
            <div class="mdf-kpi-val" style="color:#0284C7;">{fmt_num(provs_unicos)}</div>
            <div class="mdf-kpi-sub">Proveedores activos STEP</div>
        </div>
    </div>
    """, unsafe_allow_html=True)

    sku_proc_input = st.text_area(
        "Números de SKU a consultar en Procurement",
        placeholder="Pegue aquí uno o varios SKUs separados por coma, espacio o salto de línea (Ej: 3090462000011, 3090462000288)...",
        height=95,
        key="txt_proc_sku"
    )
    if st.button("🔎 Consultar SKUs en Procurement", type="primary", key="btn_proc_buscar"):
        raw_s = sku_proc_input.strip().upper()
        if not raw_s:
            st.warning("⚠️ Ingrese al menos un código SKU para consultar.")
        else:
            lista_s = list(dict.fromkeys([re.sub(r'\.0$', '', s) for s in re.split(r'[,\s]+', raw_s) if s]))
            ejecutar_busqueda_procurement(lista_s, df_proc)

    if st.session_state.get('proc_busqueda_activa'):
        st.markdown("<hr style='border:none; border-top:1px solid #CBD5E1; margin: 18px 0;'>", unsafe_allow_html=True)
        pkpi = st.session_state['proc_kpi']
        df_proc_rep = pd.DataFrame(st.session_state['proc_excel']) if st.session_state['proc_excel'] else pd.DataFrame()
        nombre_proc_rep = generar_nombre_ficha_tecnica(st.session_state['proc_meta'], prefijo="Ficha Procurement STEP ")

        cp1, cp2, cp3, _ = st.columns([1.8, 1.8, 1.1, 1.3])
        with cp1:
            if not df_proc_rep.empty:
                st.download_button(
                    "📥 Descargar Excel Procurement",
                    data=construir_bytes_excel_reporte(df_proc_rep),
                    file_name=f"{nombre_proc_rep}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True
                )
        with cp2:
            if not df_proc_rep.empty:
                st.download_button(
                    "🖨️ Exportar PDF Procurement",
                    data=construir_bytes_pdf_reporte(df_proc_rep, subtitulo_pdf="PROCUREMENT STEP C.I - CONDICIONES COMERCIALES"),
                    file_name=f"{nombre_proc_rep}.pdf",
                    mime="application/pdf",
                    use_container_width=True
                )
        with cp3:
            if st.button("🗑️ Limpiar", type="secondary", use_container_width=True, key="btn_limpiar_proc"):
                st.session_state['proc_busqueda_activa'] = False
                st.session_state['proc_cards'] = []
                st.session_state['proc_excel'] = []
                st.session_state['proc_meta'] = []
                st.session_state['proc_faltantes'] = []
                st.rerun()

        st.markdown(f"""
        <div class="mdf-kpi-grid" style="margin-top: 10px; grid-template-columns: repeat(3, minmax(180px, 1fr));">
            <div class="mdf-kpi-card" style="border-left: 4px solid #2563EB;">
                <div class="mdf-kpi-label">SKUs Analizados</div>
                <div class="mdf-kpi-val">{pkpi['analizados']}</div>
            </div>
            <div class="mdf-kpi-card" style="border-left: 4px solid #059669;">
                <div class="mdf-kpi-label">Encontrados en STEP</div>
                <div class="mdf-kpi-val" style="color:#059669;">{pkpi['encontrados']}</div>
            </div>
            <div class="mdf-kpi-card" style="border-left: 4px solid #DC2626;">
                <div class="mdf-kpi-label">No Encontrados</div>
                <div class="mdf-kpi-val" style="color:#DC2626;">{pkpi['no_encontrados']}</div>
            </div>
        </div>
        """, unsafe_allow_html=True)

        if st.session_state.get('proc_faltantes'):
            st.markdown(
                f"<div class='mdf-alert mdf-alert-red'><b>⚠️ SKUs no encontrados en maestro STEP ({len(st.session_state['proc_faltantes'])}):</b> {', '.join(st.session_state['proc_faltantes'])}</div>",
                unsafe_allow_html=True
            )

        if st.session_state.get('proc_cards'):
            st.markdown(f"#### 📦 Fichas Comerciales STEP ({len(st.session_state['proc_cards'])})")
            st.markdown(f"<div class='mdf-fichas-grid'>{''.join(st.session_state['proc_cards'])}</div>", unsafe_allow_html=True)

        st.markdown("""
        <a href="#top-pagina" class="mdf-float-top" title="Volver al inicio de la página">
            ⬆️ Volver al inicio
        </a>
        """, unsafe_allow_html=True)
