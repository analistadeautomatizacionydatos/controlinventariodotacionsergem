import streamlit as st
import streamlit.components.v1 as components
import pandas as pd
import requests
from datetime import datetime, date, timedelta
import time
import os
import re
import unicodedata
import io
import json
import copy
import math
import base64
import zipfile
import hashlib
import html
import docx
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ROW_HEIGHT_RULE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

try:
    from PIL import Image
    PIL_OK = True
except Exception:
    PIL_OK = False

try:
    import pdfplumber
    PDFPLUMBER_OK = True
except Exception:
    PDFPLUMBER_OK = False

try:
    from pypdf import PdfReader
    PYPDF_OK = True
except Exception:
    PYPDF_OK = False

try:
    from reportlab.lib.pagesizes import letter, landscape
    from reportlab.lib import colors
    from reportlab.lib.units import inch
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.platypus import (
        SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle,
        PageBreak, Image as RLImage
    )
    REPORTLAB_OK = True
except Exception:
    REPORTLAB_OK = False

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.chart import BarChart, Reference
    OPENPYXL_OK = True
except Exception:
    OPENPYXL_OK = False

# ==============================================================================
# CONFIGURACIÓN DE PÁGINA, ÍCONO, LOGO Y PLANTILLA CORPORATIVA
# ==============================================================================
ICON_PATH = "sergem.ico" if os.path.exists("sergem.ico") else "📦"
LOGO_PATH = "sergemLogo.png" if os.path.exists("sergemLogo.png") else None

CIUDADES_RETIRO_PRESENCIAL_CALI = {"CALI", "JAMUNDI", "YUMBO", "PALMIRA"}
CONDICIONES_FISICAS_DEV = ["BUENO", "INTERMEDIO", "DETERIORADO"]

# Ficha técnica de consumo de tela por talla (BOM) — Bellatela + Distridose
BOM_TELAS_CATALOGO = [
    # (sku, descripcion, talla, metros_por_unidad, tipo_tela, tipo_maquila)
    ("CAM-M-XS",  "BLUSA / CAMISA DAMA", "XS",  1.05, "OXFORD",   "CAMISA"),
    ("CAM-M-S",   "BLUSA / CAMISA DAMA", "S",   1.10, "OXFORD",   "CAMISA"),
    ("CAM-M-M",   "BLUSA / CAMISA DAMA", "M",   1.10, "OXFORD",   "CAMISA"),
    ("CAM-M-L",   "BLUSA / CAMISA DAMA", "L",   1.20, "OXFORD",   "CAMISA"),
    ("CAM-M-XL",  "BLUSA / CAMISA DAMA", "XL",  1.25, "OXFORD",   "CAMISA"),
    ("CAM-M-XXL", "BLUSA / CAMISA DAMA", "XXL", 1.30, "OXFORD",   "CAMISA"),
    ("CAM-H-S",   "CAMISA HOMBRE",       "S",   1.50, "OXFORD",   "CAMISA"),
    ("CAM-H-M",   "CAMISA HOMBRE",       "M",   1.55, "OXFORD",   "CAMISA"),
    ("CAM-H-L",   "CAMISA HOMBRE",       "L",   1.60, "OXFORD",   "CAMISA"),
    ("CAM-H-XL",  "CAMISA HOMBRE",       "XL",  1.60, "OXFORD",   "CAMISA"),
    ("CAM-H-XXL", "CAMISA HOMBRE",       "XXL", 1.62, "OXFORD",   "CAMISA"),
    ("CAM-H-3XL", "CAMISA HOMBRE",       "3XL", 1.64, "OXFORD",   "CAMISA"),
    ("PAN-M-6",   "PANTALON DAMA",       "6",   1.05, "MINIMATT", "PANTALON"),
    ("PAN-M-8",   "PANTALON DAMA",       "8",   1.05, "MINIMATT", "PANTALON"),
    ("PAN-M-10",  "PANTALON DAMA",       "10",  1.08, "MINIMATT", "PANTALON"),
    ("PAN-M-12",  "PANTALON DAMA",       "12",  1.10, "MINIMATT", "PANTALON"),
    ("PAN-M-14",  "PANTALON DAMA",       "14",  1.10, "MINIMATT", "PANTALON"),
    ("PAN-M-16",  "PANTALON DAMA",       "16",  1.20, "MINIMATT", "PANTALON"),
    ("PAN-M-18",  "PANTALON DAMA",       "18",  1.25, "MINIMATT", "PANTALON"),
    ("PAN-H-28",  "PANTALON HOMBRE",     "28",  1.20, "MINIMATT", "PANTALON"),
    ("PAN-H-30",  "PANTALON HOMBRE",     "30",  1.20, "MINIMATT", "PANTALON"),
    ("PAN-H-32",  "PANTALON HOMBRE",     "32",  1.23, "MINIMATT", "PANTALON"),
    ("PAN-H-34",  "PANTALON HOMBRE",     "34",  1.25, "MINIMATT", "PANTALON"),
    ("PAN-H-36",  "PANTALON HOMBRE",     "36",  1.28, "MINIMATT", "PANTALON"),
    ("PAN-H-38",  "PANTALON HOMBRE",     "38",  1.30, "MINIMATT", "PANTALON"),
    ("PAN-H-40",  "PANTALON HOMBRE",     "40",  1.35, "MINIMATT", "PANTALON"),
    ("PAN-H-42",  "PANTALON HOMBRE",     "42",  1.40, "MINIMATT", "PANTALON"),
    ("PAN-H-44",  "PANTALON HOMBRE",     "44",  1.45, "MINIMATT", "PANTALON"),
]
PROTECTOR_CAMISA_METROS = 0.06

def _normalizar_sin_tildes(texto):
    s = unicodedata.normalize("NFKD", str(texto or "").strip().upper())
    return "".join(ch for ch in s if not unicodedata.combining(ch))

def requiere_despacho_intermunicipal(ciudad_str):
    """Retorna True si la ciudad es diferente a Cali, Jamundí, Yumbo o Palmira (requiere envío por terminal)."""
    norm = _normalizar_sin_tildes(ciudad_str)
    if not norm:
        return False
    # Tomar nombre base de ciudad (ej: "CALI - VALLE" -> "CALI")
    base = re.split(r"[-/,()]", norm)[0].strip()
    return base not in CIUDADES_RETIRO_PRESENCIAL_CALI

def obtener_ruta_plantilla_acta(es_servicios=False):
    if es_servicios:
        for cand in [
            "06_CARTA_ENTREGA_DOTACION_SERVICIOS.docx",
            os.path.join("plantillas", "06_CARTA_ENTREGA_DOTACION_SERVICIOS.docx"),
            "CARTA ENTREGA DOTACION X SERVICIOS.docx"
        ]:
            if os.path.exists(cand):
                return cand
    for cand in [
        "05_CARTA_ENTREGA_DOTACION.docx",
        os.path.join("plantillas", "05_CARTA_ENTREGA_DOTACION.docx"),
        "CARTA ENTREGA DOTACION.docx"
    ]:
        if os.path.exists(cand):
            return cand
    return None

def obtener_ruta_plantilla_devolucion():
    for cand in [
        "07_CARTA_DEVOLUCION_DOTACION.docx",
        os.path.join("plantillas", "07_CARTA_DEVOLUCION_DOTACION.docx"),
        "CARTA DEVOLUCION DOTACION.docx"
    ]:
        if os.path.exists(cand):
            return cand
    return None

def obtener_ruta_plantilla_rotulo():
    for cand in [
        "08_ROTULO_DESPACHO_INTERMUNICIPAL.docx",
        os.path.join("plantillas", "08_ROTULO_DESPACHO_INTERMUNICIPAL.docx"),
        "TERMINAL CALI.docx"
    ]:
        if os.path.exists(cand):
            return cand
    return None

st.set_page_config(
    page_title="SERGEM S.A.S. | Control de Inventario de Dotación",
    page_icon=ICON_PATH,
    layout="wide",
    initial_sidebar_state="expanded"
)

# ==============================================================================
# CSS CORPORATIVO SERGEM (MISMO ESTÁNDAR VISUAL QUE PORTAL DE REQUERIMIENTOS)
# ==============================================================================
st.markdown("""
<style>
    :root { color-scheme: light only; }
    .stApp {
        background-color: #F4F6F9 !important;
        color: #1E293B !important;
    }

    [data-stale="true"] {
        opacity: 1 !important;
        transition: none !important;
        cursor: wait !important;
    }
    [data-stale="true"] button {
        pointer-events: none !important;
        opacity: 0.45 !important;
        cursor: wait !important;
    }

    div[data-testid="stSpinner"] {
        position: fixed !important;
        top: 18px !important;
        left: 50% !important;
        transform: translateX(-50%) !important;
        z-index: 999999 !important;
        background-color: #FFFFFF !important;
        color: #0F172A !important;
        padding: 10px 22px !important;
        border-radius: 10px !important;
        border: 1px solid #CBD5E1 !important;
        border-left: 5px solid #D90429 !important;
        box-shadow: 0 6px 20px rgba(15, 23, 42, 0.16) !important;
        font-weight: 600 !important;
    }
    div[data-testid="stSpinner"] * {
        color: #0F172A !important;
        background-color: transparent !important;
    }

    #MainMenu {display: none !important; visibility: hidden !important;}
    footer {display: none !important; visibility: hidden !important;}
    [data-testid="stToolbarActions"] {display: none !important; visibility: hidden !important;}
    [data-testid="stDecoration"] {display: none !important; visibility: hidden !important;}
    [data-testid="stStatusWidget"] {display: none !important; visibility: hidden !important;}
    .stDeployButton {display: none !important; visibility: hidden !important;}
    div[class*="viewerBadge"] {display: none !important; visibility: hidden !important;}
    button[title="View app source on GitHub"] {display: none !important;}
    a[href*="github.com"] {display: none !important;}
    a[href*="streamlit.io"] {display: none !important;}

    header[data-testid="stHeader"] { background-color: transparent !important; }

    section[data-testid="stSidebar"] {
        background-color: #FFFFFF !important;
        border-right: 1px solid #E2E8F0 !important;
    }
    section[data-testid="stSidebar"] * { color: #1E293B !important; }

    .sergem-header {
        background: linear-gradient(135deg, #1E293B 0%, #0F172A 100%);
        border-bottom: 4px solid #D90429;
        padding: 16px 22px;
        border-radius: 12px;
        color: #FFFFFF !important;
        margin-bottom: 16px;
        box-shadow: 0 4px 12px rgba(15, 23, 42, 0.10);
    }
    .sergem-header h1 {
        color: #FFFFFF !important;
        font-size: 1.45rem !important;
        margin: 0 !important;
        font-weight: 700 !important;
    }
    .sergem-header p {
        color: #CBD5E1 !important;
        font-size: 0.9rem !important;
        margin: 4px 0 0 0 !important;
    }

    .kpi-card {
        background-color: #FFFFFF;
        border-radius: 10px 10px 4px 4px;
        padding: 12px 16px;
        border: 1px solid #E2E8F0;
        border-left: 5px solid #D90429;
        box-shadow: 0 2px 5px rgba(0, 0, 0, 0.04);
        margin-bottom: 4px;
    }
    .kpi-card.dark { border-left-color: #1E293B; }
    .kpi-card.amber { border-left-color: #F59E0B; }
    .kpi-card.emerald { border-left-color: #10B981; }
    .kpi-card.blue { border-left-color: #2563EB; }
    .kpi-card.active-kpi {
        background-color: #FFF1F2;
        border-color: #D90429;
    }
    .kpi-title {
        font-size: 0.72rem;
        font-weight: 700;
        text-transform: uppercase;
        color: #64748B !important;
        letter-spacing: 0.4px;
        margin-bottom: 3px;
    }
    .kpi-value {
        font-size: 1.55rem;
        font-weight: 800;
        color: #0F172A !important;
        line-height: 1.15;
    }
    .kpi-sub {
        font-size: 0.72rem;
        color: #64748B !important;
        margin-top: 3px;
    }

    .stock-bar {
        background-color: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-radius: 10px;
        padding: 10px 16px;
        margin-top: 8px;
        margin-bottom: 14px;
        display: flex;
        flex-wrap: wrap;
        gap: 10px;
        align-items: center;
        justify-content: space-between;
        box-shadow: 0 1px 4px rgba(0,0,0,0.03);
    }
    .stock-chip {
        background: #F8FAFC;
        border: 1px solid #E2E8F0;
        border-radius: 8px;
        padding: 5px 11px;
        font-size: 0.82rem;
        font-weight: 600;
        color: #1E293B;
    }
    .stock-badge {
        background: #D90429;
        color: #FFFFFF !important;
        padding: 2px 8px;
        border-radius: 12px;
        font-weight: 800;
        margin-left: 5px;
        font-size: 0.78rem;
    }
    .stock-badge.dark { background: #1E293B; }
    .stock-badge.emerald { background: #059669; }
    .stock-badge.amber { background: #D97706; }

    .stTabs [data-baseweb="tab-list"] {
        gap: 6px;
        background-color: #E2E8F0;
        padding: 5px;
        border-radius: 10px;
        flex-wrap: wrap;
    }
    .stTabs [data-baseweb="tab"] {
        border-radius: 7px;
        padding: 8px 14px;
        font-weight: 600;
        color: #334155 !important;
    }
    .stTabs [aria-selected="true"] {
        background-color: #FFFFFF !important;
        color: #D90429 !important;
        box-shadow: 0 1px 4px rgba(0,0,0,0.08);
    }

    button[kind="primary"], .stButton > button[data-testid="baseButton-primary"] {
        background-color: #D90429 !important;
        color: #FFFFFF !important;
        border: none !important;
        font-weight: 600 !important;
        border-radius: 8px !important;
    }
    button[kind="primary"]:hover {
        background-color: #B90322 !important;
    }
</style>
""", unsafe_allow_html=True)

# ==============================================================================
# CATÁLOGOS, CONSTANTES Y PERMISOS
# ==============================================================================
MESES_ES = {
    1: "enero", 2: "febrero", 3: "marzo", 4: "abril", 5: "mayo", 6: "junio",
    7: "julio", 8: "agosto", 9: "septiembre", 10: "octubre", 11: "noviembre", 12: "diciembre"
}

CATEGORIAS_SKU = [
    "Vestuario Operativo",
    "Calzado Seguridad",
    "Dotación Administrativa",
    "Calzado Administrativo",
    "Accesorios y Equipos",
    "EPP y Consumibles",
    "Activos e Identificación"
]

TIPOS_ACTIVO = ["Dotación", "Equipo Retornable", "Activo Retornable", "Consumible"]
GENEROS_SKU = ["HOMBRE", "MUJER", "UNISEX"]
UNIDADES_SKU = ["UND", "PAR", "KIT", "CAJA"]

MOTIVOS_ENTREGA = [
    "Ingreso Nuevo",
    "Dotación Periódica de Ley (I / II / III Periodo)",
    "Reposición por Avería / Desgaste",
    "Prestación de Servicios",
    "Cambio de Talla",
    "Servicio Especial / Temporada"
]

MOTIVOS_DEVOLUCION = [
    "Retiro Voluntario / Renuncia",
    "Terminación de Contrato / Despido",
    "No Ingresó / Desistió Post-Firma",
    "Cambio por Mal Estado / Avería",
    "Cambio de Talla",
    "Devolución de Activo / Equipo"
]

DESTINOS_DEVOLUCION = {
    "NUEVO_SIN_USO": "🟢 Nuevo sin uso (Reingresa a Stock Nuevo)",
    "RECUPERADO": "🔵 Recuperado Apto (Stock Recuperado, costo $0)",
    "CUARENTENA": "🟡 Cuarentena / Lavandería (Pendiente revisión)",
    "BAJA": "🔴 Mal Estado / Baja Definitiva (No suma a stock)"
}

AREAS_EMPRESA = ["OPERATIVA", "ADMINISTRATIVA", "COMERCIAL", "LOGÍSTICA"]
ROLES_SISTEMA = ["Administrador", "Gerencia", "Contratación y Bodega", "Consulta"]

COLS_SKU = [
    "SKU", "CATEGORIA", "PRENDA", "GENERO", "TALLA", "TIPO_ACTIVO", "UNIDAD",
    "STOCK_NUEVO", "STOCK_RECUPERADO", "STOCK_CUARENTENA", "STOCK_EN_CUSTODIA",
    "COSTO_PROMEDIO", "ULTIMO_COSTO", "PROVEEDOR_HABITUAL",
    "DEMANDA_MENSUAL_EST", "LEAD_TIME_DIAS", "STOCK_SEGURIDAD",
    "PUNTO_REORDEN", "STOCK_MAXIMO", "ACTIVO", "ULTIMA_ACTUALIZACION"
]

COLS_KARDEX = [
    "ID_MOV", "FECHA_HORA", "FECHA_MOV", "TIPO_MOV", "SUBTIPO_MOTIVO",
    "SKU", "PRENDA", "TALLA", "ESTADO_PRENDA", "CANTIDAD", "MOV_SIGNO",
    "COSTO_UNITARIO", "COSTO_TOTAL", "SALDO_POST_NUEVO", "SALDO_POST_RECUP",
    "BODEGA_ORIGEN", "BODEGA_DESTINO", "CEDULA_COLAB", "NOMBRE_COLAB",
    "CENTRO_COSTO", "DOC_REFERENCIA", "USUARIO", "OBSERVACIONES"
]

# ==============================================================================
# CONEXIÓN APPS SCRIPT, SEGURIDAD Y HELPERS
# ==============================================================================
def get_inv_url():
    if "APPS_SCRIPT_INV_URL" in st.secrets:
        return st.secrets["APPS_SCRIPT_INV_URL"]
    if "APPS_SCRIPT_URL" in st.secrets:
        return st.secrets["APPS_SCRIPT_URL"]
    raise KeyError("Configura APPS_SCRIPT_INV_URL en Streamlit Secrets.")

def get_req_bridge_url():
    """URL opcional del Apps Script del Portal de Requerimientos (app_v18.py) para importar candidatos."""
    return st.secrets.get("APPS_SCRIPT_REQ_URL", "")

def generar_token_sesion(usuario, pin):
    llave = f"SERGEM_INV_2026_{usuario}_{pin}_{get_inv_url()[:20]}"
    firma = hashlib.sha256(llave.encode("utf-8")).hexdigest()[:24]
    return f"{usuario}:{firma}"

def validar_token_sesion(token_str, usuarios_dict):
    if not token_str or ":" not in str(token_str):
        return None
    u_part, firma_part = str(token_str).split(":", 1)
    u_key = u_part.strip().lower()
    if u_key in usuarios_dict:
        esperado = generar_token_sesion(u_key, usuarios_dict[u_key]["pin"])
        if f"{u_key}:{firma_part}" == esperado:
            return usuarios_dict[u_key]
    return None

def obtener_permisos_rol(rol_str):
    r = str(rol_str).strip().lower()
    if "admin" in r or "gerencia" in r:
        return ["tablero", "gerencia_costos", "entregas", "compras", "devoluciones", "custodia", "requisiciones", "aprobar_req", "kardex", "catalogo", "conteo", "admin"]
    if "contrataci" in r or "bodega" in r:
        return ["tablero", "entregas", "compras", "devoluciones", "custodia", "requisiciones", "kardex", "conteo"]
    return ["tablero", "gerencia_costos", "kardex"]

def fmt_cop(val):
    try:
        return f"${int(round(float(val))):,}".replace(",", ".")
    except Exception:
        return "$0"

def fmt_cop_dec(val):
    """Formatea COP mostrando 2 decimales únicamente cuando existen centavos (ej. $21.199,20 / $80.300)."""
    try:
        v = round(float(val), 2)
        if abs(v - round(v)) < 0.005:
            return f"${int(round(v)):,}".replace(",", ".")
        s = f"{v:,.2f}"
        # Pasar de formato US (1,234.56) a CO (1.234,56)
        return "$" + s.replace(",", "_").replace(".", ",").replace("_", ".")
    except Exception:
        return "$0"

def _calcular_retenciones_factura(base_sin_iva, iva_pct, retefuente_pct=0.0, reteica_mil=0.0):
    """Calcula IVA, Retefuente (% sobre base) y ReteICA (tarifa x 1.000 sobre base) sin afectar el costo CPP."""
    base = round(float(base_sin_iva or 0.0), 2)
    iva_val = round(base * (float(iva_pct or 0.0) / 100.0), 2)
    total_bruto_iva = round(base + iva_val, 2)
    rf_pct = max(0.0, float(retefuente_pct or 0.0))
    ri_mil = max(0.0, float(reteica_mil or 0.0))
    rf_val = round(base * (rf_pct / 100.0), 2)
    ri_val = round(base * (ri_mil / 1000.0), 2)
    tot_ret = round(rf_val + ri_val, 2)
    neto_pagar = round(total_bruto_iva - tot_ret, 2)
    return {
        "base": base,
        "iva_val": iva_val,
        "total_bruto_iva": total_bruto_iva,
        "retefuente_pct": rf_pct,
        "retefuente": rf_val,
        "reteica_mil": ri_mil,
        "reteica": ri_val,
        "total_retenciones": tot_ret,
        "neto_a_pagar": neto_pagar
    }

def _parsear_retenciones_ingreso(id_ingreso, obs_str, params_dict, total_bruto_iva_fallback=0.0):
    """Recupera Retefuente, ReteICA y Neto a Pagar desde Parametros (RET_FAC_*) o desde OBSERVACIONES ([RET])."""
    key_p = f"RET_FAC_{str(id_ingreso).strip()}"
    val_p = str((params_dict or {}).get(key_p, "")).strip()
    if val_p:
        pts = val_p.split("|")
        if len(pts) >= 5:
            try:
                rf_p = float(pts[0])
                rf_v = float(pts[1])
                ri_m = float(pts[2])
                ri_v = float(pts[3])
                neto = float(pts[4])
                return {
                    "retefuente_pct": rf_p, "retefuente": rf_v,
                    "reteica_mil": ri_m, "reteica": ri_v,
                    "total_retenciones": round(rf_v + ri_v, 2),
                    "neto_a_pagar": neto,
                    "tiene_ret": (rf_v > 0 or ri_v > 0)
                }
            except Exception:
                pass
    obs = str(obs_str or "")
    if "[RET]" in obs.upper():
        def _extraer_co(pat):
            m = re.search(pat, obs, re.IGNORECASE)
            if not m:
                return 0.0
            t = m.group(1).strip().replace("$", "").replace(" ", "")
            if "," in t and "." in t:
                t = t.replace(".", "").replace(",", ".")
            elif "," in t:
                t = t.replace(",", ".")
            else:
                t = t.replace(".", "")
            try:
                return float(t)
            except Exception:
                return 0.0
        rf_v = _extraer_co(r"Retefuente[^:]*:\s*\$?\s*([\d.,]+)")
        ri_v = _extraer_co(r"ReteICA[^:]*:\s*\$?\s*([\d.,]+)")
        neto = _extraer_co(r"Neto a Pagar:\s*\$?\s*([\d.,]+)")
        if neto <= 0 and total_bruto_iva_fallback > 0:
            neto = round(total_bruto_iva_fallback - rf_v - ri_v, 2)
        return {
            "retefuente_pct": 0.0, "retefuente": rf_v,
            "reteica_mil": 0.0, "reteica": ri_v,
            "total_retenciones": round(rf_v + ri_v, 2),
            "neto_a_pagar": neto,
            "tiene_ret": (rf_v > 0 or ri_v > 0)
        }
    return {
        "retefuente_pct": 0.0, "retefuente": 0.0,
        "reteica_mil": 0.0, "reteica": 0.0,
        "total_retenciones": 0.0,
        "neto_a_pagar": round(float(total_bruto_iva_fallback or 0.0), 2),
        "tiene_ret": False
    }

def fecha_larga_es(d_obj):
    if isinstance(d_obj, str):
        dt = pd.to_datetime(d_obj, errors="coerce")
        d_obj = dt.date() if not pd.isna(dt) else date.today()
    return f"{d_obj.day:02d} de {MESES_ES[d_obj.month]} del {d_obj.year}"

def limpiar_texto_pdf(texto):
    if texto is None or (isinstance(texto, float) and pd.isna(texto)):
        return ""
    s = str(texto)
    for em in ["🔴", "🟠", "🟡", "🟢", "🔵", "⚪", "📦", "💰", "🚨", "🧥", "🧊", "✅", "⚠️", "↩️", "🚚", "📝", "🗺️", "📜", "⚙️"]:
        s = s.replace(em, "")
    s = "".join(ch for ch in s if 32 <= ord(ch) <= 255)
    s = re.sub(r"\s+", " ", s).strip()
    return html.escape(s, quote=False)

def preparar_archivo_soporte(uploaded_file):
    raw_bytes = uploaded_file.getvalue()
    mime = uploaded_file.type or "application/octet-stream"
    fname = uploaded_file.name
    if PIL_OK and mime.startswith("image/"):
        try:
            img = Image.open(io.BytesIO(raw_bytes))
            if img.mode in ("RGBA", "P"):
                img = img.convert("RGB")
            img.thumbnail((1400, 1400))
            buf = io.BytesIO()
            img.save(buf, format="JPEG", quality=76, optimize=True)
            raw_bytes = buf.getvalue()
            mime = "image/jpeg"
            if not fname.lower().endswith(".jpg"):
                fname = os.path.splitext(fname)[0] + ".jpg"
        except Exception:
            pass
    return base64.b64encode(raw_bytes).decode("utf-8"), mime, fname

def descargar_archivo_drive(file_id):
    url = get_inv_url()
    resp = requests.get(url, params={"action": "get_file", "file_id": file_id}, timeout=30)
    resp.raise_for_status()
    data = resp.json()
    if data.get("status") != "ok":
        raise Exception(data.get("message", "No se pudo descargar archivo de Drive"))
    return base64.b64decode(data["base64"]), data.get("mimeType", ""), data.get("name", "soporte")

@st.cache_data(ttl=20, show_spinner=False)
def cargar_datos_inventario():
    url = get_inv_url()
    resp = requests.get(url, timeout=30)
    resp.raise_for_status()
    data = resp.json()
    if data.get("status") != "ok":
        raise Exception(data.get("message", "Error leyendo base de datos en Apps Script"))

    def to_df(key, default_cols=None):
        rows = data.get(key, [])
        if rows:
            return pd.DataFrame(rows)
        return pd.DataFrame(columns=default_cols or [])

    df_sku = to_df("skus", COLS_SKU)
    df_kar = to_df("kardex", COLS_KARDEX)
    df_act = to_df("actas")
    df_com = to_df("compras")
    df_dev = to_df("devoluciones")
    df_req = to_df("requisiciones")
    df_cus = to_df("custodia")
    df_bod = to_df("bodegas")
    df_prv = to_df("proveedores")
    df_usr = to_df("usuarios")
    df_par = to_df("parametros")
    df_his = to_df("historial")

    if not df_sku.empty:
        num_cols = [
            "STOCK_NUEVO", "STOCK_RECUPERADO", "STOCK_CUARENTENA", "STOCK_EN_CUSTODIA",
            "COSTO_PROMEDIO", "ULTIMO_COSTO", "DEMANDA_MENSUAL_EST", "LEAD_TIME_DIAS",
            "STOCK_SEGURIDAD", "PUNTO_REORDEN", "STOCK_MAXIMO"
        ]
        for c in num_cols:
            if c in df_sku.columns:
                df_sku[c] = pd.to_numeric(df_sku[c], errors="coerce").fillna(0)
        df_sku["VALOR_STOCK_NUEVO"] = df_sku["STOCK_NUEVO"] * df_sku["COSTO_PROMEDIO"]
        df_sku["STOCK_TOTAL_DISP"] = df_sku["STOCK_NUEVO"] + df_sku["STOCK_RECUPERADO"]

        def calc_semaforo(r):
            stk = r["STOCK_NUEVO"]
            rop = r["PUNTO_REORDEN"]
            smx = r["STOCK_MAXIMO"]
            dem = r["DEMANDA_MENSUAL_EST"]
            if stk <= 0 and (rop > 0 or dem > 0):
                return "🔴 AGOTADO", 1
            if rop > 0 and stk <= rop:
                return "🟠 PEDIR YA (<= ROP)", 2
            if rop > 0 and stk <= rop * 1.35:
                return "🟡 STOCK BAJO", 3
            if smx > 0 and stk > smx * 1.5 and dem <= 2:
                return "🔵 EXCEDENTE / HUESO", 5
            if stk <= 0:
                return "⚪ SIN MOVIMIENTO", 6
            return "🟢 ÓPTIMO", 4

        sem = df_sku.apply(calc_semaforo, axis=1)
        df_sku["ESTADO_STOCK"] = [s[0] for s in sem]
        df_sku["ORDEN_SEM"] = [s[1] for s in sem]

        def calc_sugerido(r):
            if r["STOCK_NUEVO"] <= r["PUNTO_REORDEN"] and (r["PUNTO_REORDEN"] > 0 or r["DEMANDA_MENSUAL_EST"] > 0):
                objetivo = max(r["STOCK_MAXIMO"], r["PUNTO_REORDEN"] + 4)
                return max(0, int(math.ceil(objetivo - r["STOCK_NUEVO"])))
            return 0

        df_sku["SUGERIDO_PEDIR"] = df_sku.apply(calc_sugerido, axis=1)

    if not df_kar.empty:
        for c in ["CANTIDAD", "MOV_SIGNO", "COSTO_UNITARIO", "COSTO_TOTAL"]:
            if c in df_kar.columns:
                df_kar[c] = pd.to_numeric(df_kar[c], errors="coerce").fillna(0)

    return {
        "skus": df_sku, "kardex": df_kar, "actas": df_act, "compras": df_com,
        "devoluciones": df_dev, "requisiciones": df_req, "custodia": df_cus,
        "bodegas": df_bod, "proveedores": df_prv, "usuarios": df_usr,
        "parametros": df_par, "historial": df_his
    }

@st.cache_data(ttl=60, show_spinner=False)
def cargar_puente_contratacion():
    """Lee candidatos y tallas desde el Portal de Requerimientos (app_v18.py) si está configurado."""
    url_req = get_req_bridge_url()
    if not url_req:
        return pd.DataFrame()
    try:
        resp = requests.get(url_req, timeout=20)
        resp.raise_for_status()
        data = resp.json()
        if data.get("status") != "ok":
            return pd.DataFrame()
        df_c = pd.DataFrame(data.get("candidatos", []))
        df_r = pd.DataFrame(data.get("requerimientos", []))
        df_e = pd.DataFrame(data.get("expedientes", []))
        if df_c.empty:
            return pd.DataFrame()
        # Filtrar aprobados para contratación o contratados recientes
        df_c = df_c[df_c["ESTADO_CANDIDATO"].isin([
            "Aprobado - Pasa a Contratación (Juan Camilo)",
            "Contratado (Ingresó)"
        ])].copy()
        if df_c.empty:
            return pd.DataFrame()
        if not df_r.empty:
            df_c = df_c.merge(
                df_r[["ID_REQ", "CIUDAD", "CLIENTE", "CARGO", "CONTRATO"]],
                on="ID_REQ", how="left"
            )
        if not df_e.empty:
            cols_e = [c for c in ["ID_CAND", "TALLA_CAMISA", "TALLA_PANTALON", "TALLA_BOTAS"] if c in df_e.columns]
            df_c = df_c.merge(df_e[cols_e], on="ID_CAND", how="left")
        return df_c.iloc[::-1].reset_index(drop=True)
    except Exception:
        return pd.DataFrame()

def enviar_post_inv(payload, msg="⏳ Guardando transacción en Google Sheets..."):
    with st.spinner(msg):
        url = get_inv_url()
        resp = requests.post(url, json=payload, timeout=90)
        resp.raise_for_status()
        res = resp.json()
        if res.get("status") != "ok":
            raise Exception(res.get("message", "Error en Apps Script"))
        return res

def limpiar_cache():
    st.cache_data.clear()

# ==============================================================================
# GENERADORES DINÁMICOS DE DOCUMENTOS WORD (05, 06, 07 Y 08)
# Detección automática de desborde: conserva el diseño amplio original si ya cabe
# en 1 hoja, y solo ajusta progresivamente lo mínimo necesario si pasaría a 2 hojas.
# ==============================================================================
def _set_cell_text_preserve_font(cell, new_text, bold=None, align=None, font_name="Century Gothic", font_size_pt=None):
    """Reemplaza el texto de una celda preservando el estilo tipográfico corporativo."""
    if not cell.paragraphs:
        p = cell.add_paragraph()
    else:
        p = cell.paragraphs[0]
        for extra_p in cell.paragraphs[1:]:
            extra_p._element.getparent().remove(extra_p._element)

    if align is not None:
        p.alignment = align

    if p.runs:
        r0 = p.runs[0]
        r0.text = str(new_text)
        if bold is not None:
            r0.bold = bold
        if not r0.font.name:
            r0.font.name = font_name
        if font_size_pt is not None:
            r0.font.size = Pt(font_size_pt)
        for r in p.runs[1:]:
            r.text = ""
    else:
        r0 = p.add_run(str(new_text))
        r0.font.name = font_name
        if bold is not None:
            r0.bold = bold
        if font_size_pt is not None:
            r0.font.size = Pt(font_size_pt)

def _set_cell_width_xml(cell, inches_val):
    """Fija el ancho exacto de celda en XML (<w:tcW>) para evitar saltos de línea innecesarios."""
    twips = int(round(inches_val * 1440))
    tcPr = cell._tc.get_or_add_tcPr()
    for tcW in tcPr.findall(qn("w:tcW")):
        tcPr.remove(tcW)
    tcW = OxmlElement("w:tcW")
    tcW.set(qn("w:w"), str(twips))
    tcW.set(qn("w:type"), "dxa")
    tcPr.append(tcW)

def _set_table_col_widths_xml(table, widths_inches):
    """Actualiza tblGrid, tblW y cada celda para garantizar anchos exactos y limpios."""
    tbl = table._tbl
    total_twips = int(round(sum(widths_inches) * 1440))

    tblPr = tbl.tblPr
    if tblPr is not None:
        for el in tblPr.findall(qn("w:tblW")):
            tblPr.remove(el)
        tblW = OxmlElement("w:tblW")
        tblW.set(qn("w:w"), str(total_twips))
        tblW.set(qn("w:type"), "dxa")
        tblPr.append(tblW)

        for el in tblPr.findall(qn("w:tblLayout")):
            tblPr.remove(el)
        tblLayout = OxmlElement("w:tblLayout")
        tblLayout.set(qn("w:type"), "fixed")
        tblPr.append(tblLayout)

    tblGrid = tbl.tblGrid
    if tblGrid is not None:
        for gc in list(tblGrid):
            tblGrid.remove(gc)
        for w_in in widths_inches:
            gc = OxmlElement("w:gridCol")
            gc.set(qn("w:w"), str(int(round(w_in * 1440))))
            tblGrid.append(gc)

    for row in table.rows:
        for ci, w_in in enumerate(widths_inches):
            if ci < len(row.cells):
                _set_cell_width_xml(row.cells[ci], w_in)

def _set_row_cant_split(row):
    trPr = row._tr.get_or_add_trPr()
    if trPr.find(qn("w:cantSplit")) is None:
        trPr.append(OxmlElement("w:cantSplit"))

def _estimar_altura_p_pt(p_el, default_font_pt=11.0, default_after_pt=8.0, col_width_in=6.14):
    """Estima la altura real en puntos de un párrafo Word (<w:p>) calibrada contra docDefaults."""
    font_pt = default_font_pt
    for sz in p_el.findall(".//" + qn("w:sz")):
        v = sz.get(qn("w:val"))
        if v and v.isdigit():
            font_pt = int(v) / 2.0
            break

    sb_pt = 0.0
    sa_pt = default_after_pt
    line_mult = 1.08
    exact_line_pt = None

    pPr = p_el.find(qn("w:pPr"))
    if pPr is not None:
        sp = pPr.find(qn("w:spacing"))
        if sp is not None:
            if sp.get(qn("w:before")) is not None:
                sb_pt = int(sp.get(qn("w:before"))) / 20.0
            if sp.get(qn("w:after")) is not None:
                sa_pt = int(sp.get(qn("w:after"))) / 20.0
            if sp.get(qn("w:line")) is not None:
                lv = int(sp.get(qn("w:line")))
                lrule = sp.get(qn("w:lineRule"), "auto")
                if lrule == "exact":
                    exact_line_pt = lv / 20.0
                else:
                    line_mult = lv / 240.0

    txt_parts = []
    for r in p_el.findall("./" + qn("w:r")):
        for sub in r:
            st_tag = sub.tag.split("}")[-1]
            if st_tag == "t" and sub.text:
                txt_parts.append(sub.text)
            elif st_tag == "br" and sub.get(qn("w:type")) != "page":
                txt_parts.append("\n")
    txt = "".join(txt_parts)

    chars_per_line = max(18, int((col_width_in * 72.0) / (font_pt * 0.56)))
    n_lines = 0
    for seg in txt.split("\n"):
        if not seg.strip():
            n_lines += 1
        else:
            n_lines += max(1, math.ceil(len(seg) / chars_per_line))
    n_lines = max(1, n_lines)

    line_h = exact_line_pt if exact_line_pt is not None else (font_pt * 1.14 * line_mult)
    return sb_pt + sa_pt + (n_lines * line_h)

def _estimar_altura_acta_pt(doc):
    """Calcula la altura vertical estimada (en pt) del documento y la compara contra 1 página Carta."""
    sec = doc.sections[0]
    usable_h_pt = (sec.page_height.inches - sec.top_margin.inches - sec.bottom_margin.inches) * 72.0
    usable_w_in = sec.page_width.inches - sec.left_margin.inches - sec.right_margin.inches

    total_h = 0.0
    tbl_idx = 0
    for child in doc.element.body:
        tag = child.tag.split("}")[-1]
        if tag == "p":
            total_h += _estimar_altura_p_pt(child, default_font_pt=11.0, default_after_pt=8.0, col_width_in=usable_w_in)
        elif tag == "tbl":
            t = doc.tables[tbl_idx]
            tbl_idx += 1
            if tbl_idx == 1:
                total_h += 58.0
                continue
            for row in t.rows:
                row_min_h = row.height.pt if row.height else 16.0
                max_cell_h = 0.0
                seen_tcs = set()
                for cell in row.cells:
                    if id(cell._tc) in seen_tcs:
                        continue
                    seen_tcs.add(id(cell._tc))
                    cw_in = cell.width.inches if cell.width else (usable_w_in / max(1, len(row.cells)))
                    ch = 3.0
                    for p in cell.paragraphs:
                        ch += _estimar_altura_p_pt(p._element, default_font_pt=10.5, default_after_pt=0.0, col_width_in=max(0.8, cw_in - 0.14))
                    if ch > max_cell_h:
                        max_cell_h = ch
                total_h += max(row_min_h, max_cell_h)

    safe_limit = usable_h_pt - 34.0
    return total_h, usable_h_pt, safe_limit

def _quitar_parrafos_vacios_finales(doc):
    """Elimina párrafos vacíos al final del documento que generan una 2ª página en blanco."""
    body = doc.element.body
    for child in reversed(list(body)):
        tag = child.tag.split("}")[-1]
        if tag == "sectPr":
            continue
        if tag == "p":
            txt = "".join(child.itertext()).strip()
            has_img = (child.find(".//" + qn("w:drawing")) is not None or child.find(".//" + qn("w:pict")) is not None)
            if not txt and not has_img:
                body.remove(child)
                continue
        break

def _encontrar_parrafos_vacios_despues_ultima_tabla(doc):
    """Localiza los párrafos vacíos ubicados entre la última tabla y el bloque de firma."""
    body = doc.element.body
    total_tbls = len(doc.tables)
    if total_tbls == 0:
        return []
    vacios = []
    tbl_count = 0
    en_zona = False
    for child in list(body):
        tag = child.tag.split("}")[-1]
        if tag == "tbl":
            tbl_count += 1
            if tbl_count == total_tbls:
                en_zona = True
            continue
        if en_zona and tag == "p":
            txt = "".join(child.itertext()).strip()
            if txt:
                break
            vacios.append(child)
    return vacios

def _ajustar_documento_si_supera_una_pagina(doc, idx_tabla_articulos=2, widths_articulos=(3.90, 1.05, 1.05), idx_tabla_clausulas=3):
    """
    Detecta si el documento terminaría generándose en 2 hojas.
    - Si YA cabe en 1 hoja con el diseño original, NO lo comprime ni lo amontona.
    - Solo si detecta desborde a la 2ª hoja, aplica recortes suaves y progresivos
      (deteniéndose apenas cabe cómodamente en 1 sola hoja).
    """
    _quitar_parrafos_vacios_finales(doc)

    if idx_tabla_articulos is not None and len(doc.tables) > idx_tabla_articulos:
        t_art = doc.tables[idx_tabla_articulos]
        t_art.alignment = WD_TABLE_ALIGNMENT.CENTER
        _set_table_col_widths_xml(t_art, list(widths_articulos))
        for r in t_art.rows:
            _set_row_cant_split(r)

    if idx_tabla_clausulas is not None and len(doc.tables) > idx_tabla_clausulas:
        t_cla = doc.tables[idx_tabla_clausulas]
        t_cla.alignment = WD_TABLE_ALIGNMENT.CENTER
        for r in t_cla.rows:
            _set_row_cant_split(r)

    for p in doc.paragraphs:
        t_p = p.text.strip()
        if t_p in ("TRABAJADOR", "FIRMA TRABAJADOR:") or "____" in t_p:
            p.paragraph_format.keep_with_next = True

    est_h, usable_h, safe_lim = _estimar_altura_acta_pt(doc)
    if est_h <= safe_lim:
        return

    # PASO 1 (Suave): Recortar uno a uno los espacios vacíos sobrantes antes de la firma (deja mínimo 2)
    vacios_firma = _encontrar_parrafos_vacios_despues_ultima_tabla(doc)
    while len(vacios_firma) > 2 and est_h > safe_lim:
        el_rm = vacios_firma.pop()
        el_rm.getparent().remove(el_rm)
        est_h, usable_h, safe_lim = _estimar_altura_acta_pt(doc)
    if est_h <= safe_lim:
        return

    # PASO 2 (Moderado): Relajar ligeramente márgenes (0.98" -> 0.76") y limpiar línea vacía interna de cláusulas
    for sec in doc.sections:
        sec.top_margin = Inches(0.76)
        sec.bottom_margin = Inches(0.70)
        sec.left_margin = Inches(1.00)
        sec.right_margin = Inches(1.00)

    if idx_tabla_clausulas is not None and len(doc.tables) > idx_tabla_clausulas:
        t_cla = doc.tables[idx_tabla_clausulas]
        for ri, r in enumerate(t_cla.rows):
            if ri >= 1:
                r.height = Pt(36)
                r.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
            for cell in r.cells:
                if any(p.text.strip() for p in cell.paragraphs):
                    for p in list(cell.paragraphs):
                        if not p.text.strip():
                            p._element.getparent().remove(p._element)
                for p in cell.paragraphs:
                    p.paragraph_format.space_before = Pt(2)
                    p.paragraph_format.space_after = Pt(2)

    est_h, usable_h, safe_lim = _estimar_altura_acta_pt(doc)
    if est_h <= safe_lim:
        return

    # PASO 3 (Solo listas de ~9-13 artículos): Dejar 1 espacio antes de firma, márgenes 0.58" y tabla 10pt
    while len(vacios_firma) > 1 and est_h > safe_lim:
        el_rm = vacios_firma.pop()
        el_rm.getparent().remove(el_rm)
        est_h, usable_h, safe_lim = _estimar_altura_acta_pt(doc)

    if est_h > safe_lim:
        for sec in doc.sections:
            sec.top_margin = Inches(0.58)
            sec.bottom_margin = Inches(0.55)
            sec.left_margin = Inches(0.85)
            sec.right_margin = Inches(0.85)
        if idx_tabla_articulos is not None and len(doc.tables) > idx_tabla_articulos:
            for r in doc.tables[idx_tabla_articulos].rows:
                r.height = Pt(14)
                r.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
                for cell in r.cells:
                    for p in cell.paragraphs:
                        p.paragraph_format.space_before = Pt(0)
                        p.paragraph_format.space_after = Pt(0)
                        for run in p.runs:
                            run.font.size = Pt(10.0)
        if idx_tabla_clausulas is not None and len(doc.tables) > idx_tabla_clausulas:
            for ri, r in enumerate(doc.tables[idx_tabla_clausulas].rows):
                if ri >= 1:
                    r.height = Pt(28)
                for cell in r.cells:
                    for p in cell.paragraphs:
                        for run in p.runs:
                            run.font.size = Pt(9.5)
        for p in doc.paragraphs:
            if not p.text.strip():
                p.paragraph_format.space_after = Pt(2)
            else:
                p.paragraph_format.space_after = Pt(4)
                for run in p.runs:
                    run.font.size = Pt(10.0)
        est_h, usable_h, safe_lim = _estimar_altura_acta_pt(doc)

    if est_h <= safe_lim:
        return

    # PASO 4 (Listas extensas 14+ artículos): Compactación final garantizada a 1 hoja
    for sec in doc.sections:
        sec.top_margin = Inches(0.42)
        sec.bottom_margin = Inches(0.40)
        sec.left_margin = Inches(0.70)
        sec.right_margin = Inches(0.70)
    for el_rm in vacios_firma:
        if el_rm.getparent() is not None:
            el_rm.getparent().remove(el_rm)
    for p in doc.paragraphs:
        txt = p.text.strip()
        if not txt:
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            for run in p.runs:
                run.font.size = Pt(5.0)
        else:
            p.paragraph_format.space_before = Pt(8 if txt in ("TRABAJADOR", "FIRMA TRABAJADOR:") else (16 if "____" in txt else 1))
            p.paragraph_format.space_after = Pt(2)
            for run in p.runs:
                run.font.size = Pt(9.0)
    if idx_tabla_articulos is not None and len(doc.tables) > idx_tabla_articulos:
        for r in doc.tables[idx_tabla_articulos].rows:
            r.height = Pt(12.5)
            for cell in r.cells:
                for p in cell.paragraphs:
                    for run in p.runs:
                        run.font.size = Pt(8.5)
    if idx_tabla_clausulas is not None and len(doc.tables) > idx_tabla_clausulas:
        for ri, r in enumerate(doc.tables[idx_tabla_clausulas].rows):
            if ri >= 1:
                r.height = Pt(22)
            for cell in r.cells:
                for p in cell.paragraphs:
                    for run in p.runs:
                        run.font.size = Pt(8.5)

def _reemplazar_en_parrafo_preservando(p, reemplazos, ref_override=None):
    for r in p.runs:
        rtxt = r.text
        mod = False
        for k, v in reemplazos.items():
            if k in rtxt:
                rtxt = rtxt.replace(k, str(v))
                mod = True
        if mod:
            r.text = rtxt

    txt = p.text
    cambio = False
    for k, v in reemplazos.items():
        if k in txt:
            txt = txt.replace(k, str(v))
            cambio = True
    if ref_override and "REF. ENTREGA DOTACIÓN" in txt and ref_override not in txt:
        txt = ref_override
        cambio = True

    if cambio:
        if p.runs:
            ref_run = next((r for r in p.runs if r.font.name), p.runs[0])
            f_name = ref_run.font.name or "Century Gothic"
            f_bold = ref_run.bold
            f_size = ref_run.font.size
            p.runs[0].text = txt
            p.runs[0].font.name = f_name
            if f_bold is not None:
                p.runs[0].bold = f_bold
            if f_size is not None:
                p.runs[0].font.size = f_size
            for r in p.runs[1:]:
                r.text = ""
        else:
            r = p.add_run(txt)
            r.font.name = "Century Gothic"

def generar_carta_dotacion_docx(datos_acta, items_entregados):
    """
    Genera el Acta de Entrega de Dotación (.docx) usando:
    - 05_CARTA_ENTREGA_DOTACION.docx (Obra o Labor / Estándar)
    - 06_CARTA_ENTREGA_DOTACION_SERVICIOS.docx (Prestación de Servicios)
    Mantiene intacto el logo y el formato amplio original; solo compacta si detecta desborde a 2 hojas.
    """
    es_servicios = bool(datos_acta.get("es_servicios", False))
    ruta_pl = obtener_ruta_plantilla_acta(es_servicios=es_servicios)
    if not ruta_pl:
        raise FileNotFoundError("No se encontró la plantilla de Acta de Entrega de Dotación (.docx) en el repositorio.")

    doc = docx.Document(ruta_pl)

    # Detectar si la plantilla cargada es la de Servicios (3 tablas: Header, Artículos, Cláusulas)
    # o la Estándar (4 tablas: Header, Fechas, Artículos, Cláusulas)
    es_layout_servicios = (len(doc.tables) == 3)
    idx_t_art = 1 if es_layout_servicios else 2
    idx_t_cla = 2 if es_layout_servicios else 3

    id_acta = str(datos_acta.get("id_acta", "")).strip()
    nombre = str(datos_acta.get("nombre_colab", "")).strip().upper()
    cedula = str(datos_acta.get("cedula", "")).strip()
    area = str(datos_acta.get("area", "OPERATIVA")).strip().upper()
    responsable = str(datos_acta.get("responsable", "CAMILO BERRIO")).strip().upper()
    periodo = str(datos_acta.get("periodo_dotacion", "III PERIODO DOTACIÓN 2026")).strip().upper()
    if es_servicios and "PERIODO" in periodo:
        periodo_srv = f"DOTACIÓN {date.today().year}"
    else:
        periodo_srv = periodo

    f_ing_obj = datos_acta.get("fecha_ingreso", date.today())
    f_ent_obj = datos_acta.get("fecha_entrega", date.today())
    f_ing_larga = fecha_larga_es(f_ing_obj)
    f_ent_larga = fecha_larga_es(f_ent_obj)
    dt_ent = pd.to_datetime(f_ent_obj, errors="coerce")
    f_ent_corta = dt_ent.strftime("%d/%m/%Y") if not pd.isna(dt_ent) else date.today().strftime("%d/%m/%Y")

    # 1. Encabezado corporativo (Tabla 0)
    if len(doc.tables) >= 1:
        t0 = doc.tables[0]
        try:
            if len(t0.rows) >= 2 and len(t0.columns) >= 4:
                _set_cell_text_preserve_font(
                    t0.rows[1].cells[1],
                    periodo_srv if es_layout_servicios else periodo,
                    bold=True, align=WD_ALIGN_PARAGRAPH.CENTER
                )
                c_area = t0.rows[1].cells[2]
                if len(c_area.paragraphs) >= 2:
                    p_val = c_area.paragraphs[1]
                    if p_val.runs:
                        p_val.runs[0].text = area
                        for r in p_val.runs[1:]:
                            r.text = ""
                    else:
                        p_val.text = area
                c_resp = t0.rows[1].cells[3]
                if len(c_resp.paragraphs) >= 2:
                    p_val = c_resp.paragraphs[1]
                    if p_val.runs:
                        p_val.runs[0].text = responsable
                        for r in p_val.runs[1:]:
                            r.text = ""
                    else:
                        p_val.text = responsable
        except Exception:
            pass

    # 2. Reemplazos de variables en cuerpo y tablas no-artículos
    reemplazos = {
        "{{ID_ACTA}}": id_acta,
        "{{NOMBRE}}": nombre,
        "{{CEDULA}}": cedula,
        "{{AREA}}": area,
        "{{RESPONSABLE}}": responsable,
        "{{PERIODO}}": periodo_srv if es_layout_servicios else periodo,
        "{{FECHA_INGRESO_LARGA}}": f_ing_larga,
        "{{FECHA_ENTREGA_LARGA}}": f_ent_larga,
        "{{FECHA_ENTREGA_CORTA}}": f_ent_corta
    }
    ref_txt = f"REF. ENTREGA DOTACIÓN ({'SERVICIOS' if es_servicios else 'DOTACIÓN'}) — ACTA N.° {id_acta}" if es_servicios else f"REF. ENTREGA DOTACIÓN — ACTA N.° {id_acta}"

    for p in doc.paragraphs:
        _reemplazar_en_parrafo_preservando(p, reemplazos, ref_override=ref_txt if id_acta else None)
    for ti, t in enumerate(doc.tables):
        if ti == idx_t_art:
            continue
        for row in t.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    _reemplazar_en_parrafo_preservando(p, reemplazos)

    # 3. Tabla de Artículos Dinámica
    if len(doc.tables) > idx_t_art:
        t_art = doc.tables[idx_t_art]
        if len(t_art.rows) >= 2:
            plantilla_tr = copy.deepcopy(t_art.rows[1]._tr)
            while len(t_art.rows) > 1:
                t_art._tbl.remove(t_art.rows[-1]._tr)

            for it in items_entregados:
                nuevo_tr = copy.deepcopy(plantilla_tr)
                t_art._tbl.append(nuevo_tr)
                row_obj = t_art.rows[-1]

                prenda_lbl = str(it.get("prenda", "")).strip().upper()
                gen_lbl = str(it.get("genero", "")).strip().upper()
                if gen_lbl in ("HOMBRE", "MUJER") and gen_lbl not in prenda_lbl:
                    prenda_lbl = f"{prenda_lbl} ({gen_lbl})"
                cond_lbl = str(it.get("estado_prenda", "NUEVO")).strip().upper()
                if cond_lbl == "RECUPERADO":
                    prenda_lbl += " [RECUPERADA]"

                talla_lbl = str(it.get("talla", "UNICA")).strip().upper()
                cant_lbl = str(int(it.get("cantidad", 1)))

                _set_cell_text_preserve_font(row_obj.cells[0], prenda_lbl, align=WD_ALIGN_PARAGRAPH.LEFT)
                _set_cell_text_preserve_font(row_obj.cells[1], talla_lbl, align=WD_ALIGN_PARAGRAPH.CENTER)
                _set_cell_text_preserve_font(row_obj.cells[2], cant_lbl, align=WD_ALIGN_PARAGRAPH.CENTER)

    # 4. Detectar si desborda a 2 hojas y ajustar solo lo mínimo necesario
    _ajustar_documento_si_supera_una_pagina(doc, idx_tabla_articulos=idx_t_art, widths_articulos=(3.90, 1.05, 1.05), idx_tabla_clausulas=idx_t_cla)

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()

def generar_carta_devolucion_docx(dev_data):
    """
    Genera la Carta Oficial de Devolución de Dotación a partir de 07_CARTA_DEVOLUCION_DOTACION.docx.
    Marca automáticamente el motivo (Deteriorada / Renuncia / Terminación / Otro), llena la tabla dinámica
    con los artículos y su condición (BUENO / INTERMEDIO / DETERIORADO) y ajusta solo si excede 1 hoja.
    """
    ruta_pl = obtener_ruta_plantilla_devolucion()
    if not ruta_pl:
        raise FileNotFoundError("No se encontró la plantilla 07_CARTA_DEVOLUCION_DOTACION.docx en el repositorio.")

    doc = docx.Document(ruta_pl)

    id_dev = str(dev_data.get("id_dev", "")).strip()
    nombre = str(dev_data.get("nombre_colab", "")).strip().upper()
    cedula = str(dev_data.get("cedula", "")).strip()
    cargo = str(dev_data.get("cargo", "MENSAJERO")).strip().lower()
    area = str(dev_data.get("area", "OPERATIVA")).strip().upper()
    responsable = str(dev_data.get("responsable", "CAMILO BERRIO")).strip().upper()
    fecha_dev = fecha_larga_es(dev_data.get("fecha_dev", date.today()))
    motivo = str(dev_data.get("motivo_dev", "")).strip()
    mot_low = _normalizar_sin_tildes(motivo).lower()

    es_det = any(x in mot_low for x in ["mal estado", "averia", "deterior", "dano"])
    es_ren = any(x in mot_low for x in ["renuncia", "retiro voluntario"])
    es_ter = any(x in mot_low for x in ["terminacion", "despido"])
    es_otro = not (es_det or es_ren or es_ter)

    reemplazos = {
        "{{ID_DEV}}": id_dev,
        "{{AREA}}": area,
        "{{RESPONSABLE}}": responsable,
        "{{FECHA_DEVOLUCION}}": fecha_dev,
        "{{NOMBRE}}": nombre,
        "{{CEDULA}}": cedula,
        "{{CARGO}}": cargo,
        "{{CHK_DETERIORADA}}": "[ X ]" if es_det else "[   ]",
        "{{CHK_RENUNCIA}}": "[ X ]" if es_ren else "[   ]",
        "{{CHK_TERMINACION}}": "[ X ]" if es_ter else "[   ]",
        "{{CHK_OTRO}}": f"[ X ] ({motivo})" if es_otro else "[   ]"
    }

    for p in doc.paragraphs:
        _reemplazar_en_parrafo_preservando(p, reemplazos)
    for ti, t in enumerate(doc.tables):
        if ti == 3:
            continue
        for row in t.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    _reemplazar_en_parrafo_preservando(p, reemplazos)

    # Tabla 3: Artículos devueltos dinámicos
    items_dev = dev_data.get("items_devueltos", [])
    if len(doc.tables) >= 4:
        t3 = doc.tables[3]
        if len(t3.rows) >= 2:
            plantilla_tr = copy.deepcopy(t3.rows[1]._tr)
            while len(t3.rows) > 1:
                t3._tbl.remove(t3.rows[-1]._tr)

            if items_dev:
                for it in items_dev:
                    nuevo_tr = copy.deepcopy(plantilla_tr)
                    t3._tbl.append(nuevo_tr)
                    row_obj = t3.rows[-1]

                    prenda_lbl = str(it.get("prenda", "")).strip().upper()
                    gen_lbl = str(it.get("genero", "")).strip().upper()
                    if gen_lbl in ("HOMBRE", "MUJER") and gen_lbl not in prenda_lbl:
                        prenda_lbl = f"{prenda_lbl} ({gen_lbl})"
                    talla_lbl = str(it.get("talla", "UNICA")).strip().upper()
                    cant_lbl = str(int(it.get("cantidad", 1)))
                    cond_lbl = str(it.get("estado_fisico", "INTERMEDIO")).strip().upper()

                    _set_cell_text_preserve_font(row_obj.cells[0], prenda_lbl, align=WD_ALIGN_PARAGRAPH.LEFT)
                    _set_cell_text_preserve_font(row_obj.cells[1], talla_lbl, align=WD_ALIGN_PARAGRAPH.CENTER)
                    _set_cell_text_preserve_font(row_obj.cells[2], cant_lbl, align=WD_ALIGN_PARAGRAPH.CENTER)
                    _set_cell_text_preserve_font(row_obj.cells[3], cond_lbl, align=WD_ALIGN_PARAGRAPH.CENTER, font_size_pt=10)
            else:
                nuevo_tr = copy.deepcopy(plantilla_tr)
                t3._tbl.append(nuevo_tr)
                row_obj = t3.rows[-1]
                _set_cell_text_preserve_font(row_obj.cells[0], "SIN PRENDAS DEVUELTAS (VER DESCUENTO)", align=WD_ALIGN_PARAGRAPH.LEFT)
                _set_cell_text_preserve_font(row_obj.cells[1], "-", align=WD_ALIGN_PARAGRAPH.CENTER)
                _set_cell_text_preserve_font(row_obj.cells[2], "0", align=WD_ALIGN_PARAGRAPH.CENTER)
                _set_cell_text_preserve_font(row_obj.cells[3], "NO DEVUELTO", align=WD_ALIGN_PARAGRAPH.CENTER, font_size_pt=10)

    _ajustar_documento_si_supera_una_pagina(doc, idx_tabla_articulos=3, widths_articulos=(2.95, 0.85, 0.90, 1.30), idx_tabla_clausulas=None)

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()

def generar_rotulo_despacho_docx(datos_rotulo):
    """
    Genera el Rótulo de Despacho Intermunicipal (hablador para caja/paquete) a partir de
    08_ROTULO_DESPACHO_INTERMUNICIPAL.docx para envíos a ciudades distintas a Cali, Jamundí, Yumbo y Palmira.
    """
    ruta_pl = obtener_ruta_plantilla_rotulo()
    if not ruta_pl:
        raise FileNotFoundError("No se encontró la plantilla 08_ROTULO_DESPACHO_INTERMUNICIPAL.docx en el repositorio.")

    doc = docx.Document(ruta_pl)

    ciudad_dest = str(datos_rotulo.get("ciudad_destino", "")).strip().upper()
    nombre = str(datos_rotulo.get("nombre_colab", "")).strip().upper()
    cedula = str(datos_rotulo.get("cedula", "")).strip()
    celular = str(datos_rotulo.get("celular", "")).strip() or "N/R"
    ref_envio = str(datos_rotulo.get("referencia", "")).strip().upper() or "DOTACIÓN SERGEM"

    reemplazos = {
        "{{CIUDAD_DESTINO}}": ciudad_dest,
        "{{NOMBRE}}": nombre,
        "{{CEDULA}}": cedula,
        "{{CELULAR}}": celular,
        "{{REFERENCIA_ENVIO}}": ref_envio
    }

    for p in doc.paragraphs:
        for r in p.runs:
            rtxt = r.text
            mod = False
            for k, v in reemplazos.items():
                if k in rtxt:
                    rtxt = rtxt.replace(k, v)
                    mod = True
            if mod:
                r.text = rtxt
        # Fallback si alguna variable quedó partida entre runs
        txt = p.text
        if any(k in txt for k in reemplazos):
            for k, v in reemplazos.items():
                txt = txt.replace(k, v)
            if p.runs:
                p.runs[0].text = txt
                for r in p.runs[1:]:
                    r.text = ""
            else:
                p.text = txt

    _quitar_parrafos_vacios_finales(doc)
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()

def combinar_actas_docx(lista_bytes):
    """
    Combina múltiples documentos .docx basados en la misma plantilla en un solo Word (1 página por documento).
    Conserva los márgenes naturales del lote sin aplastar innecesariamente.
    """
    if not lista_bytes:
        return b""
    if len(lista_bytes) == 1:
        return lista_bytes[0]

    docs = [docx.Document(io.BytesIO(b)) for b in lista_bytes]
    base_doc = docs[0]
    base_body = base_doc.element.body
    sectPr = base_body.find(qn("w:sectPr"))

    min_top = min(d.sections[0].top_margin for d in docs)
    min_bot = min(d.sections[0].bottom_margin for d in docs)
    min_left = min(d.sections[0].left_margin for d in docs)
    min_right = min(d.sections[0].right_margin for d in docs)
    for sec in base_doc.sections:
        sec.top_margin = min_top
        sec.bottom_margin = min_bot
        sec.left_margin = min_left
        sec.right_margin = min_right

    max_docpr_id = 100
    for el in base_body.iter():
        if el.tag.endswith("}docPr"):
            try:
                cur_id = int(el.get("id", "0"))
                if cur_id > max_docpr_id:
                    max_docpr_id = cur_id
            except Exception:
                pass

    for next_doc in docs[1:]:
        p_brk = OxmlElement("w:p")
        pPr = OxmlElement("w:pPr")
        sp = OxmlElement("w:spacing")
        sp.set(qn("w:before"), "0")
        sp.set(qn("w:after"), "0")
        sp.set(qn("w:line"), "20")
        sp.set(qn("w:lineRule"), "exact")
        pPr.append(sp)
        p_brk.append(pPr)
        r_brk = OxmlElement("w:r")
        rPr = OxmlElement("w:rPr")
        sz = OxmlElement("w:sz")
        sz.set(qn("w:val"), "2")
        rPr.append(sz)
        r_brk.append(rPr)
        br = OxmlElement("w:br")
        br.set(qn("w:type"), "page")
        r_brk.append(br)
        p_brk.append(r_brk)
        if sectPr is not None:
            sectPr.addprevious(p_brk)
        else:
            base_body.append(p_brk)

        for child in list(next_doc.element.body):
            tag = child.tag.split("}")[-1]
            if tag in ("sectPr", "bookmarkStart", "bookmarkEnd"):
                continue
            cloned = copy.deepcopy(child)
            for sub in cloned.iter():
                if sub.tag.endswith("}docPr"):
                    max_docpr_id += 1
                    sub.set("id", str(max_docpr_id))
                    sub.set("name", f"Picture {max_docpr_id}")
            if sectPr is not None:
                sectPr.addprevious(cloned)
            else:
                base_body.append(cloned)

    buf = io.BytesIO()
    base_doc.save(buf)
    return buf.getvalue()

def empaquetar_actas_zip(lista_archivos):
    """Empaqueta una lista de archivos ({filename, bytes}) en un archivo .ZIP descargable."""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for ac in lista_archivos:
            zf.writestr(ac["filename"], ac["bytes"])
    return buf.getvalue()

# ==============================================================================
# GENERADORES DE REPORTES PDF (REQUISICIÓN, PAZ Y SALVO, INFORME GERENCIAL)
# ==============================================================================
def _pdf_header_sergem(titulo, subtitulo, ancho_total=7.5):
    styles = getSampleStyleSheet()
    c_slate = colors.HexColor("#1E293B")
    c_red = colors.HexColor("#D90429")
    st_t = ParagraphStyle("PTit", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=13, textColor=colors.white, leading=16)
    st_s = ParagraphStyle("PSub", parent=styles["Normal"], fontName="Helvetica", fontSize=8.5, textColor=colors.HexColor("#CBD5E1"), leading=11)

    hdr_txt = [
        Paragraph(limpiar_texto_pdf(titulo), st_t),
        Paragraph(limpiar_texto_pdf(subtitulo), st_s),
    ]
    if LOGO_PATH and os.path.exists(LOGO_PATH):
        try:
            logo = RLImage(LOGO_PATH, width=1.4 * inch, height=0.55 * inch, kind="proportional")
            tbl = Table([[logo, hdr_txt]], colWidths=[1.6 * inch, (ancho_total - 1.6) * inch])
        except Exception:
            tbl = Table([[hdr_txt]], colWidths=[ancho_total * inch])
    else:
        tbl = Table([[hdr_txt]], colWidths=[ancho_total * inch])

    tbl.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), c_slate),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 10),
        ("RIGHTPADDING", (0, 0), (-1, -1), 10),
        ("TOPPADDING", (0, 0), (-1, -1), 8),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
        ("LINEBELOW", (0, 0), (-1, -1), 3, c_red),
    ]))
    return tbl

def generar_pdf_requisicion(req_row):
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=letter, leftMargin=0.5 * inch, rightMargin=0.5 * inch, topMargin=0.45 * inch, bottomMargin=0.5 * inch)
    styles = getSampleStyleSheet()
    c_slate = colors.HexColor("#1E293B")
    c_border = colors.HexColor("#CBD5E1")
    c_zebra = colors.HexColor("#F8FAFC")
    st_cell = ParagraphStyle("RC", parent=styles["Normal"], fontName="Helvetica", fontSize=8.5, leading=11)
    st_bold = ParagraphStyle("RB", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=8.5, leading=11)
    st_th = ParagraphStyle("RTh", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=8.5, textColor=colors.white)

    id_req = req_row.get("ID_REQ_COMPRA", "")
    story = [
        _pdf_header_sergem(
            f"REQUISICIÓN DE COMPRA DE DOTACIÓN — {id_req}",
            f"SERGEM MENSAJERÍA S.A.S. | Fecha: {req_row.get('FECHA_SOLICITUD', '')} | Estado: {req_row.get('ESTADO', '')}",
            7.5
        ),
        Spacer(1, 12)
    ]

    meta = [
        [Paragraph(f"<b>Solicitado por:</b> {limpiar_texto_pdf(req_row.get('SOLICITADO_POR', ''))}", st_cell),
         Paragraph(f"<b>Prioridad:</b> {limpiar_texto_pdf(req_row.get('PRIORIDAD', ''))}", st_cell)],
        [Paragraph(f"<b>Proveedor sugerido:</b> {limpiar_texto_pdf(req_row.get('PROVEEDOR_SUGERIDO', ''))}", st_cell),
         Paragraph(f"<b>Aprobado por:</b> {limpiar_texto_pdf(req_row.get('APROBADO_POR', 'Pendiente'))}", st_cell)],
        [Paragraph(f"<b>Observaciones:</b> {limpiar_texto_pdf(req_row.get('OBSERVACIONES', ''))}", st_cell),
         Paragraph(f"<b>Presupuesto Estimado:</b> {fmt_cop(req_row.get('COSTO_ESTIMADO', 0))}", st_bold)]
    ]
    t_meta = Table(meta, colWidths=[4.2 * inch, 3.3 * inch])
    t_meta.setStyle(TableStyle([
        ("BOX", (0, 0), (-1, -1), 0.6, c_border),
        ("INNERGRID", (0, 0), (-1, -1), 0.4, c_border),
        ("BACKGROUND", (0, 0), (-1, -1), c_zebra),
        ("PADDING", (0, 0), (-1, -1), 6),
    ]))
    story.append(t_meta)
    story.append(Spacer(1, 12))

    try:
        items = json.loads(req_row.get("DETALLE_JSON", "[]") or "[]")
    except Exception:
        items = []

    rows = [[Paragraph(h, st_th) for h in ["SKU", "Prenda / Artículo", "Talla", "Stock Actual", "ROP", "Cant. Pedir", "Costo Est. Unit", "Subtotal Est."]]]
    tot_und = 0
    tot_val = 0
    for it in items:
        q = int(it.get("cantidad", 0))
        cu = float(it.get("costo_estimado", 0))
        sub = q * cu
        tot_und += q
        tot_val += sub
        rows.append([
            Paragraph(limpiar_texto_pdf(it.get("sku", "")), st_cell),
            Paragraph(limpiar_texto_pdf(it.get("prenda", "")), st_cell),
            Paragraph(limpiar_texto_pdf(it.get("talla", "")), st_cell),
            Paragraph(str(it.get("stock_actual", "")), st_cell),
            Paragraph(str(it.get("rop", "")), st_cell),
            Paragraph(f"<b>{q}</b>", st_bold),
            Paragraph(fmt_cop(cu), st_cell),
            Paragraph(fmt_cop(sub), st_bold),
        ])
    rows.append([
        Paragraph("<b>TOTAL REQUISICIÓN</b>", st_bold), "", "", "", "",
        Paragraph(f"<b>{tot_und}</b>", st_bold), "", Paragraph(f"<b>{fmt_cop(tot_val)}</b>", st_bold)
    ])

    t_det = Table(rows, colWidths=[0.95*inch, 1.85*inch, 0.55*inch, 0.72*inch, 0.55*inch, 0.78*inch, 1.0*inch, 1.1*inch], repeatRows=1)
    t_det.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), c_slate),
        ("ROWBACKGROUNDS", (0, 1), (-1, -2), [colors.white, c_zebra]),
        ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#E2E8F0")),
        ("GRID", (0, 0), (-1, -1), 0.4, c_border),
        ("ALIGN", (2, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("PADDING", (0, 0), (-1, -1), 5),
    ]))
    story.append(t_det)
    story.append(Spacer(1, 36))

    firmas = Table([
        [Paragraph("______________________________<br/><b>Elaborado / Solicitado por</b>", st_cell),
         Paragraph("______________________________<br/><b>Aprobado por Gerencia (Don José)</b>", st_cell)]
    ], colWidths=[3.75 * inch, 3.75 * inch])
    firmas.setStyle(TableStyle([("ALIGN", (0, 0), (-1, -1), "CENTER")]))
    story.append(firmas)

    doc.build(story)
    return buf.getvalue()

def generar_pdf_paz_y_salvo(dev_data):
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=letter, leftMargin=0.55 * inch, rightMargin=0.55 * inch, topMargin=0.45 * inch, bottomMargin=0.5 * inch)
    styles = getSampleStyleSheet()
    c_slate = colors.HexColor("#1E293B")
    c_border = colors.HexColor("#CBD5E1")
    st_cell = ParagraphStyle("PC", parent=styles["Normal"], fontName="Helvetica", fontSize=9, leading=12)
    st_bold = ParagraphStyle("PB", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=9, leading=12)
    st_th = ParagraphStyle("PTh", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=8.5, textColor=colors.white)

    id_dev = dev_data.get("id_dev", "")
    val_desc = float(dev_data.get("valor_descuento_nomina", 0))
    titulo = "ACTA DE DEVOLUCIÓN Y SOPORTE DE DESCUENTO" if val_desc > 0 else "ACTA DE DEVOLUCIÓN Y PAZ Y SALVO DE DOTACIÓN"

    story = [
        _pdf_header_sergem(
            f"{titulo} — {id_dev}",
            f"SERGEM MENSAJERÍA S.A.S. | Fecha: {dev_data.get('fecha_dev', _hoy_str_py())}",
            7.4
        ),
        Spacer(1, 12)
    ]

    info_rows = [
        [Paragraph(f"<b>Colaborador:</b> {limpiar_texto_pdf(dev_data.get('nombre_colab', ''))}", st_cell),
         Paragraph(f"<b>C.C.:</b> {limpiar_texto_pdf(dev_data.get('cedula', ''))}", st_cell)],
        [Paragraph(f"<b>Ciudad / Sede:</b> {limpiar_texto_pdf(dev_data.get('ciudad', ''))}", st_cell),
         Paragraph(f"<b>Motivo:</b> {limpiar_texto_pdf(dev_data.get('motivo_dev', ''))}", st_cell)],
        [Paragraph(f"<b>Estado Final:</b> {'CON DESCUENTO A NÓMINA' if val_desc > 0 else 'PAZ Y SALVO OK'}", st_bold),
         Paragraph(f"<b>Valor Descuento Nómina:</b> {fmt_cop(val_desc)}", st_bold)]
    ]
    t_inf = Table(info_rows, colWidths=[4.2 * inch, 3.2 * inch])
    t_inf.setStyle(TableStyle([
        ("BOX", (0, 0), (-1, -1), 0.6, c_border),
        ("INNERGRID", (0, 0), (-1, -1), 0.4, c_border),
        ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#F8FAFC")),
        ("PADDING", (0, 0), (-1, -1), 6),
    ]))
    story.append(t_inf)
    story.append(Spacer(1, 12))

    # Items devueltos
    story.append(Paragraph("1. ELEMENTOS DEVUELTOS POR EL COLABORADOR", st_bold))
    story.append(Spacer(1, 4))
    items_dev = dev_data.get("items_devueltos", [])
    rows_d = [[Paragraph(h, st_th) for h in ["SKU", "Artículo", "Talla", "Cant.", "Estado / Destino"]]]
    if items_dev:
        for it in items_dev:
            rows_d.append([
                Paragraph(limpiar_texto_pdf(it.get("sku", "")), st_cell),
                Paragraph(limpiar_texto_pdf(it.get("prenda", "")), st_cell),
                Paragraph(limpiar_texto_pdf(it.get("talla", "")), st_cell),
                Paragraph(str(it.get("cantidad", 0)), st_cell),
                Paragraph(limpiar_texto_pdf(f"{it.get('destino', '')} ({it.get('estado_fisico', '')})"), st_cell)
            ])
    else:
        rows_d.append([Paragraph("No se registraron prendas devueltas.", st_cell), "", "", "", ""])

    t_d = Table(rows_d, colWidths=[1.0*inch, 2.3*inch, 0.7*inch, 0.6*inch, 2.8*inch])
    t_d.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), c_slate),
        ("GRID", (0, 0), (-1, -1), 0.4, c_border),
        ("PADDING", (0, 0), (-1, -1), 5),
    ]))
    story.append(t_d)
    story.append(Spacer(1, 12))

    # Items faltantes
    items_falt = dev_data.get("items_faltantes", [])
    if items_falt or val_desc > 0:
        story.append(Paragraph("2. ELEMENTOS NO DEVUELTOS / PENDIENTES DE DESCUENTO", st_bold))
        story.append(Spacer(1, 4))
        rows_f = [[Paragraph(h, st_th) for h in ["SKU", "Artículo", "Talla", "Cant.", "Valor Descuento"]]]
        for it in items_falt:
            rows_f.append([
                Paragraph(limpiar_texto_pdf(it.get("sku", "")), st_cell),
                Paragraph(limpiar_texto_pdf(it.get("prenda", "")), st_cell),
                Paragraph(limpiar_texto_pdf(it.get("talla", "")), st_cell),
                Paragraph(str(it.get("cantidad", 0)), st_cell),
                Paragraph(fmt_cop(it.get("valor_descuento", 0)), st_bold)
            ])
        rows_f.append([Paragraph("<b>TOTAL A DESCONTAR EN LIQUIDACIÓN / NÓMINA</b>", st_bold), "", "", "", Paragraph(f"<b>{fmt_cop(val_desc)}</b>", st_bold)])
        t_f = Table(rows_f, colWidths=[1.0*inch, 2.8*inch, 0.7*inch, 0.6*inch, 2.3*inch])
        t_f.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#D90429")),
            ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#FEE2E2")),
            ("GRID", (0, 0), (-1, -1), 0.4, c_border),
            ("PADDING", (0, 0), (-1, -1), 5),
        ]))
        story.append(t_f)
        story.append(Spacer(1, 10))
        story.append(Paragraph(
            "Autorizo expresamente a SERGEM MENSAJERÍA S.A.S. a descontar de mi liquidación final o salarios el valor "
            "correspondiente a la dotación y/o elementos de trabajo no devueltos detallados en el presente documento.",
            st_cell
        ))

    if dev_data.get("observaciones"):
        story.append(Spacer(1, 8))
        story.append(Paragraph(f"<b>Observaciones:</b> {limpiar_texto_pdf(dev_data.get('observaciones'))}", st_cell))

    story.append(Spacer(1, 38))
    firmas = Table([
        [Paragraph(f"______________________________<br/><b>{limpiar_texto_pdf(dev_data.get('nombre_colab', ''))}</b><br/>C.C. {limpiar_texto_pdf(dev_data.get('cedula', ''))}", st_cell),
         Paragraph(f"______________________________<br/><b>Recibe Bodega / Contratación</b><br/>{limpiar_texto_pdf(dev_data.get('actor', ''))}", st_cell)]
    ], colWidths=[3.7 * inch, 3.7 * inch])
    firmas.setStyle(TableStyle([("ALIGN", (0, 0), (-1, -1), "CENTER")]))
    story.append(firmas)

    doc.build(story)
    return buf.getvalue()

def _construir_resumen_costos_prendas(df_sku, iva_pct=19.0, filtro_alcance="Solo Operativo"):
    """
    Agrupa los SKUs costeados (COSTO_PROMEDIO > 0) por Prenda/Línea y calcula
    Costo Promedio Sin IVA, Costo Con IVA, Último Costo, Lead Time, Existencias y Costo de Kits.
    """
    if df_sku.empty:
        return pd.DataFrame(), []

    df_c = df_sku[df_sku["COSTO_PROMEDIO"] > 0].copy()
    if filtro_alcance == "Solo Operativo":
        df_c = df_c[~df_c["CATEGORIA"].astype(str).str.lower().str.contains("administrativ", na=False)]
    elif filtro_alcance == "Solo Administrativo":
        df_c = df_c[df_c["CATEGORIA"].astype(str).str.lower().str.contains("administrativ", na=False)]

    if df_c.empty:
        return pd.DataFrame(), []

    mult_iva = 1.0 + (float(iva_pct) / 100.0)
    df_c["LINEA_COSTO"] = df_c.apply(
        lambda r: f"{r['PRENDA']}" if str(r["GENERO"]).upper() == "UNISEX" else f"{r['PRENDA']} ({r['GENERO']})",
        axis=1
    )

    grp = (
        df_c.groupby(["CATEGORIA", "LINEA_COSTO", "UNIDAD"], as_index=False)
        .agg(
            COSTO_SIN_IVA=("COSTO_PROMEDIO", "mean"),
            ULTIMO_SIN_IVA=("ULTIMO_COSTO", "mean"),
            LEAD_TIME=("LEAD_TIME_DIAS", "max"),
            STOCK_NUEVO=("STOCK_NUEVO", "sum"),
            VALOR_STOCK=("VALOR_STOCK_NUEVO", "sum"),
            PROVEEDOR=("PROVEEDOR_HABITUAL", "first")
        )
    )
    grp["COSTO_SIN_IVA"] = grp["COSTO_SIN_IVA"].round(0).astype(int)
    grp["ULTIMO_SIN_IVA"] = grp["ULTIMO_SIN_IVA"].round(0).astype(int)
    grp["IVA_VALOR"] = (grp["COSTO_SIN_IVA"] * (float(iva_pct) / 100.0)).round(0).astype(int)
    grp["COSTO_CON_IVA"] = (grp["COSTO_SIN_IVA"] * mult_iva).round(0).astype(int)
    grp["LEAD_TIME"] = grp["LEAD_TIME"].astype(int)
    grp["STOCK_NUEVO"] = grp["STOCK_NUEVO"].astype(int)
    grp = grp.sort_values(by=["CATEGORIA", "LINEA_COSTO"]).reset_index(drop=True)

    # Calcular Kits Operativos (2 Camisas + 2 Pantalones + 1 Par de Botas)
    def _precio_linea(patron_sku, col_p="COSTO_PROMEDIO"):
        sub = df_c[df_c["SKU"].astype(str).str.startswith(patron_sku)]
        return float(sub[col_p].mean()) if not sub.empty else 0.0

    c_cam = _precio_linea("CAM-H-")
    c_pan_cpp = _precio_linea("PAN-H-", "COSTO_PROMEDIO")
    c_pan_maq = _precio_linea("PAN-H-", "ULTIMO_COSTO") or c_pan_cpp
    c_bbj = _precio_linea("BCB-U-")
    c_bal = _precio_linea("BOT-H-")

    kits = []
    if c_cam > 0 and c_pan_cpp > 0 and c_bbj > 0:
        kb = round(2 * c_cam + 2 * c_pan_cpp + c_bbj)
        kb_maq = round(2 * c_cam + 2 * c_pan_maq + c_bbj)
        kits.append({
            "kit": "Kit Operativo Estándar (2 Camisas + 2 Pantalones + 1 Bota Caña Baja)",
            "sin_iva": int(kb),
            "iva": int(round(kb * (float(iva_pct) / 100.0))),
            "con_iva": int(round(kb * mult_iva)),
            "sin_iva_maquila": int(kb_maq),
            "con_iva_maquila": int(round(kb_maq * mult_iva))
        })
    if c_cam > 0 and c_pan_cpp > 0 and c_bal > 0:
        ka = round(2 * c_cam + 2 * c_pan_cpp + c_bal)
        ka_maq = round(2 * c_cam + 2 * c_pan_maq + c_bal)
        kits.append({
            "kit": 'Kit Operativo Bota Alta (2 Camisas + 2 Pantalones + 1 Bota Alta 8")',
            "sin_iva": int(ka),
            "iva": int(round(ka * (float(iva_pct) / 100.0))),
            "con_iva": int(round(ka * mult_iva)),
            "sin_iva_maquila": int(ka_maq),
            "con_iva_maquila": int(round(ka_maq * mult_iva))
        })

    return grp, kits

def _construir_explicacion_costos_gerencia(df_sku, iva_pct=19.0):
    """
    Construye la tabla ejecutiva de fácil lectura para Gerencia (Doña Yesenia y Don José)
    que explica el origen de cada costo: Tela Bellatela + Confección Distridose vs. Ribete vs. Dotakondor.
    """
    mult_iva = 1.0 + (float(iva_pct) / 100.0)
    tasa_iva = float(iva_pct) / 100.0

    def _get_live(prefix, col_c="COSTO_PROMEDIO", fallback=0):
        if df_sku.empty:
            return fallback
        sub = df_sku[df_sku["SKU"].astype(str).str.startswith(prefix)]
        if sub.empty:
            return fallback
        v = float(sub[col_c].mean())
        return int(round(v)) if v > 0 else fallback

    def _get_stock(prefixes):
        if df_sku.empty:
            return 0
        mask = df_sku["SKU"].astype(str).str.startswith(tuple(prefixes))
        return int(df_sku.loc[mask, "STOCK_NUEVO"].sum())

    c_cam = _get_live("CAM-H-", "COSTO_PROMEDIO", 30068)
    c_pan_cpp = _get_live("PAN-H-", "COSTO_PROMEDIO", 22554)
    c_pan_maq = _get_live("PAN-H-", "ULTIMO_COSTO", 21464)
    c_pan_rib = 32500
    c_bbj = _get_live("BCB-U-", "COSTO_PROMEDIO", 88823)
    c_bal = _get_live("BOT-H-", "COSTO_PROMEDIO", 108112)

    filas = [
        {
            "PRENDA": "Camisa Operativa (Hombre / Mujer)",
            "MODALIDAD": "Tela Propia + Maquila",
            "COMPOSICION": "Bellatela (1,49 m Oxford = $15.068) + Distridose (Corte y Confección = $15.000)",
            "COSTO_SIN_IVA": c_cam,
            "IVA": int(round(c_cam * tasa_iva)),
            "COSTO_CON_IVA": int(round(c_cam * mult_iva)),
            "ENTREGA": "30 días",
            "STOCK": _get_stock(["CAM-H-", "CAM-M-"])
        },
        {
            "PRENDA": "Pantalón Operativo — Maquila (Habitual)",
            "MODALIDAD": "Tela Propia + Maquila",
            "COMPOSICION": "Bellatela (1,42 m Minimatt = $5.964) + Distridose (Corte y Confección = $15.500)",
            "COSTO_SIN_IVA": c_pan_maq,
            "IVA": int(round(c_pan_maq * tasa_iva)),
            "COSTO_CON_IVA": int(round(c_pan_maq * mult_iva)),
            "ENTREGA": "30 días",
            "STOCK": _get_stock(["PAN-H-", "PAN-M-"])
        },
        {
            "PRENDA": "Pantalón Operativo — Ribete (Urgencia)",
            "MODALIDAD": "Prenda Terminada",
            "COMPOSICION": "Distridose pone tela y confección (+51,4% más costoso que maquila; evitar salvo urgencia)",
            "COSTO_SIN_IVA": c_pan_rib,
            "IVA": int(round(c_pan_rib * tasa_iva)),
            "COSTO_CON_IVA": int(round(c_pan_rib * mult_iva)),
            "ENTREGA": "30 días",
            "STOCK": 0
        },
        {
            "PRENDA": "Pantalón Operativo — Promedio Bodega (CPP)",
            "MODALIDAD": "Valorización Contable",
            "COMPOSICION": "Promedio ponderado real en inventario (mezcla 155 maquila + 17 ribete)",
            "COSTO_SIN_IVA": c_pan_cpp,
            "IVA": int(round(c_pan_cpp * tasa_iva)),
            "COSTO_CON_IVA": int(round(c_pan_cpp * mult_iva)),
            "ENTREGA": "30 días",
            "STOCK": _get_stock(["PAN-H-", "PAN-M-"])
        },
        {
            "PRENDA": "Botas Caña Baja (Ref. 1725500)",
            "MODALIDAD": "Compra Directa",
            "COMPOSICION": "Dotakondor S.A.S. — Bota Jumbo Seguridad Tridensidad Negro",
            "COSTO_SIN_IVA": c_bbj,
            "IVA": int(round(c_bbj * tasa_iva)),
            "COSTO_CON_IVA": int(round(c_bbj * mult_iva)),
            "ENTREGA": "3 a 5 días",
            "STOCK": _get_stock(["BCB-U-"])
        },
        {
            "PRENDA": 'Botas Seguridad Alta 8" (Ref. 1731501)',
            "MODALIDAD": "Compra Directa",
            "COMPOSICION": 'Dotakondor S.A.S. — Bota Alta Jumbo 8" Seguridad Tridensidad',
            "COSTO_SIN_IVA": c_bal,
            "IVA": int(round(c_bal * tasa_iva)),
            "COSTO_CON_IVA": int(round(c_bal * mult_iva)),
            "ENTREGA": "3 a 5 días",
            "STOCK": _get_stock(["BOT-H-"])
        }
    ]

    # Agregar automáticamente cualquier otro artículo nuevo que se costee a futuro (ej. Chaquetas, Maletines)
    prefijos_base = ("CAM-H-", "CAM-M-", "PAN-H-", "PAN-M-", "BCB-U-", "BOT-H-")
    if not df_sku.empty:
        extras = df_sku[(df_sku["COSTO_PROMEDIO"] > 0) & (~df_sku["SKU"].astype(str).str.startswith(prefijos_base))].copy()
        if not extras.empty:
            for prenda_ex, grp_ex in extras.groupby("PRENDA"):
                c_ex = int(round(float(grp_ex["COSTO_PROMEDIO"].mean())))
                lt_ex = int(grp_ex["LEAD_TIME_DIAS"].max())
                prv_ex = str(grp_ex["PROVEEDOR_HABITUAL"].iloc[0])
                filas.append({
                    "PRENDA": str(prenda_ex).title(),
                    "MODALIDAD": "Compra Directa",
                    "COMPOSICION": f"Proveedor: {prv_ex}",
                    "COSTO_SIN_IVA": c_ex,
                    "IVA": int(round(c_ex * tasa_iva)),
                    "COSTO_CON_IVA": int(round(c_ex * mult_iva)),
                    "ENTREGA": f"{lt_ex} días",
                    "STOCK": int(grp_ex["STOCK_NUEVO"].sum())
                })

    return pd.DataFrame(filas)

def _construir_costeo_por_tallas(
    df_sku,
    iva_pct=19.0,
    precio_ox=10084.0,
    precio_mm=4202.0,
    maq_cam=15000.0,
    maq_pan=15500.0,
    inc_protector=True,
    filtro_alcance="Solo Operativo"
):
    """
    Construye el costeo técnico y contable discriminado por cada SKU / Talla:
    - Para vestuario operativo (BOM_TELAS_CATALOGO): Tela Base + Protector (0,06 m en camisas) + Maquila.
    - Para calzado y otros artículos de compra directa costeados: Costo Unitario real en Maestra_SKU.
    """
    tasa_iva = float(iva_pct) / 100.0
    mult_iva = 1.0 + tasa_iva
    bom_map = {item[0]: item for item in BOM_TELAS_CATALOGO}

    sku_info = {}
    if not df_sku.empty:
        for _, r in df_sku.iterrows():
            sku_info[str(r["SKU"]).strip()] = r

    filas = []
    procesados = set()

    # 1. Prendas con Ficha Técnica de Consumo de Tela por Talla (BOM)
    if filtro_alcance != "Solo Administrativo":
        for sku, desc_bom, talla, mts_base, tipo_tela, tipo_maq in BOM_TELAS_CATALOGO:
            procesados.add(sku)
            r_live = sku_info.get(sku)
            prot_m = PROTECTOR_CAMISA_METROS if (inc_protector and tipo_maq == "CAMISA") else 0.0
            mts_tot = round(float(mts_base) + float(prot_m), 2)
            tarifa_m = float(precio_ox) if tipo_tela == "OXFORD" else float(precio_mm)
            c_tela = int(round(mts_tot * tarifa_m))
            c_maq = int(round(float(maq_cam) if tipo_maq == "CAMISA" else float(maq_pan)))
            c_tec_sin = c_tela + c_maq
            iva_tec = int(round(c_tec_sin * tasa_iva))
            c_tec_con = c_tec_sin + iva_tec

            cpp_bod = int(round(float(r_live["COSTO_PROMEDIO"]))) if r_live is not None else c_tec_sin
            stk_n = int(r_live["STOCK_NUEVO"]) if r_live is not None else 0
            val_bod = int(round(stk_n * cpp_bod))
            val_tec = int(round(stk_n * c_tec_sin))

            filas.append({
                "SKU": sku,
                "CATEGORIA": "Vestuario Operativo",
                "PRENDA": desc_bom,
                "TALLA": str(talla),
                "TIPO_TELA": tipo_tela,
                "TELA_BASE_M": float(mts_base),
                "PROTECTOR_M": float(prot_m),
                "TELA_TOTAL_M": mts_tot,
                "COSTO_TELA_SIN_IVA": c_tela,
                "COSTO_MAQ_COMPRA_SIN_IVA": c_maq,
                "COSTO_TECNICO_SIN_IVA": c_tec_sin,
                "IVA_TECNICO": iva_tec,
                "COSTO_TECNICO_CON_IVA": c_tec_con,
                "CPP_BODEGA_SIN_IVA": cpp_bod,
                "STOCK_NUEVO": stk_n,
                "VALOR_BODEGA_SIN_IVA": val_bod,
                "VALOR_TECNICO_STOCK": val_tec,
                "PROVEEDOR": "BELLATELA S.A.S. + DISTRIDOSE S.A.S."
            })

    # 2. Resto de SKUs costeados en Maestra_SKU (Botas Caña Baja, Botas Alta 8" y futuros artículos)
    if not df_sku.empty:
        for _, r in df_sku.iterrows():
            sku = str(r["SKU"]).strip()
            if sku in procesados:
                continue
            cpp_v = float(r.get("COSTO_PROMEDIO", 0) or 0)
            if cpp_v <= 0:
                continue
            cat_str = str(r.get("CATEGORIA", "")).strip()
            es_adm = "administrativ" in cat_str.lower()
            if filtro_alcance == "Solo Operativo" and es_adm:
                continue
            if filtro_alcance == "Solo Administrativo" and not es_adm:
                continue

            c_sin = int(round(cpp_v))
            iva_v = int(round(c_sin * tasa_iva))
            c_con = c_sin + iva_v
            stk_n = int(r.get("STOCK_NUEVO", 0) or 0)
            gen_s = str(r.get("GENERO", "")).strip().upper()
            pr_s = str(r.get("PRENDA", "")).strip().upper()
            pr_lbl = pr_s if gen_s == "UNISEX" else f"{pr_s} ({gen_s})"

            filas.append({
                "SKU": sku,
                "CATEGORIA": cat_str,
                "PRENDA": pr_lbl,
                "TALLA": str(r.get("TALLA", "")),
                "TIPO_TELA": "N/A",
                "TELA_BASE_M": 0.0,
                "PROTECTOR_M": 0.0,
                "TELA_TOTAL_M": 0.0,
                "COSTO_TELA_SIN_IVA": 0,
                "COSTO_MAQ_COMPRA_SIN_IVA": c_sin,
                "COSTO_TECNICO_SIN_IVA": c_sin,
                "IVA_TECNICO": iva_v,
                "COSTO_TECNICO_CON_IVA": c_con,
                "CPP_BODEGA_SIN_IVA": c_sin,
                "STOCK_NUEVO": stk_n,
                "VALOR_BODEGA_SIN_IVA": int(round(stk_n * c_sin)),
                "VALOR_TECNICO_STOCK": int(round(stk_n * c_sin)),
                "PROVEEDOR": str(r.get("PROVEEDOR_HABITUAL", ""))
            })

    return pd.DataFrame(filas)

def _calcular_capital_inmovilizado(df_sku):
    """Identifica SKUs con excedente / baja rotación (tallas hueso) con valor en bodega."""
    if df_sku.empty:
        return pd.DataFrame(), 0, 0.0
    df_h = df_sku[(df_sku["ORDEN_SEM"] == 5) & (df_sku["VALOR_STOCK_NUEVO"] > 0)].sort_values(by="VALOR_STOCK_NUEVO", ascending=False).copy()
    if df_h.empty:
        return df_h, 0, 0.0
    return df_h, int(df_h["STOCK_NUEVO"].sum()), float(df_h["VALOR_STOCK_NUEVO"].sum())

def generar_texto_costos_whatsapp(df_sku, iva_pct=19.0):
    """Genera un resumen ejecutivo en texto claro (explicando tela + maquila, ribete y botas) listo para WhatsApp."""
    df_exp = _construir_explicacion_costos_gerencia(df_sku, iva_pct=iva_pct)
    _, kits = _construir_resumen_costos_prendas(df_sku, iva_pct=iva_pct, filtro_alcance="Solo Operativo")
    if df_exp.empty:
        return "Aún no hay prendas costeadas en el inventario."

    mult_iva = 1.0 + (float(iva_pct) / 100.0)
    lineas = [
        f"*COSTOS UNITARIOS DOTACIÓN OPERATIVA — SERGEM S.A.S.*",
        f"_(Corte: {date.today().strftime('%d/%m/%Y')} · Base: Bellatela + Distridose + Dotakondor)_",
        ""
    ]
    for _, r in df_exp.iterrows():
        lineas.append(
            f"• *{r['PRENDA']}:* {fmt_cop(r['COSTO_SIN_IVA'])} sin IVA | *{fmt_cop(r['COSTO_CON_IVA'])}* con IVA {int(iva_pct)}% _(Entrega: {r['ENTREGA']})_"
        )

    if kits:
        lineas.append("")
        lineas.append("*COSTO KIT COMPLETO POR COLABORADOR (2 Camisas + 2 Pantalones + 1 Botas):*")
        for k in kits:
            lineas.append(f"• {k['kit']}: *{fmt_cop(k['sin_iva'])}* sin IVA | *{fmt_cop(k['con_iva'])}* con IVA")

    val_tot = float(df_sku["VALOR_STOCK_NUEVO"].sum())
    _, u_hue, val_hue = _calcular_capital_inmovilizado(df_sku)
    lineas.append("")
    lineas.append(f"*Valorización inventario actual en bodega:* {fmt_cop(val_tot)} sin IVA ({fmt_cop(val_tot * mult_iva)} con IVA).")
    if val_hue > 0 and val_tot > 0:
        pct_h = (val_hue / val_tot) * 100.0
        lineas.append(f"⚠️ *Alerta capital inmovilizado:* {u_hue} prendas en tallas de baja rotación = {fmt_cop(val_hue)} ({pct_h:.1f}% del stock).")
    return "\n".join(lineas)

def generar_informe_gerencial_excel(df_sku, df_kar, usuario_nombre, iva_pct=19.0):
    wb = openpyxl.Workbook()
    fill_dark = PatternFill("solid", fgColor="1E293B")
    fill_slate = PatternFill("solid", fgColor="334155")
    fill_red = PatternFill("solid", fgColor="D90429")
    fill_kpi = PatternFill("solid", fgColor="FFF1F2")
    fill_sub = PatternFill("solid", fgColor="F1F5F9")
    fill_ok = PatternFill("solid", fgColor="ECFDF5")
    fill_warn = PatternFill("solid", fgColor="FFFBEB")

    font_title = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    font_th = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    font_bold = Font(name="Calibri", size=10, bold=True, color="0F172A")
    font_norm = Font(name="Calibri", size=10, color="1E293B")
    font_muted = Font(name="Calibri", size=9, italic=True, color="475569")
    thin = Side(border_style="thin", color="CBD5E1")
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)

    tasa_iva = float(iva_pct) / 100.0

    # ==========================================================================
    # HOJA 1: Resumen_Gerencial (KPIs + Valorización + Gráfico Embebido)
    # ==========================================================================
    ws1 = wb.active
    ws1.title = "Resumen_Gerencial"
    ws1.merge_cells("A1:H1")
    ws1["A1"] = "SERGEM MENSAJERÍA S.A.S. — INFORME EJECUTIVO DE INVENTARIO Y COSTOS DE DOTACIÓN"
    ws1["A1"].font = font_title
    ws1["A1"].fill = fill_dark
    ws1["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws1.row_dimensions[1].height = 28

    ws1.merge_cells("A2:H2")
    ws1["A2"] = f"Generado: {datetime.now().strftime('%Y-%m-%d %H:%M')} | Elaborado por: {usuario_nombre} | Base contable sin IVA (IVA ref.: {int(iva_pct)}%)"
    ws1["A2"].font = font_muted
    ws1.row_dimensions[2].height = 18

    val_total = float(df_sku["VALOR_STOCK_NUEVO"].sum()) if not df_sku.empty else 0
    stk_nuevo = int(df_sku["STOCK_NUEVO"].sum()) if not df_sku.empty else 0
    stk_recup = int(df_sku["STOCK_RECUPERADO"].sum()) if not df_sku.empty else 0
    criticos = int(len(df_sku[df_sku["ORDEN_SEM"] <= 2])) if not df_sku.empty else 0
    df_al_all = df_sku[df_sku["SUGERIDO_PEDIR"] > 0].copy() if not df_sku.empty else pd.DataFrame()
    inv_rop_tot = float((df_al_all["SUGERIDO_PEDIR"] * df_al_all.apply(lambda r: r["ULTIMO_COSTO"] if r["ULTIMO_COSTO"] > 0 else r["COSTO_PROMEDIO"], axis=1)).sum()) if not df_al_all.empty else 0.0
    df_huesos, u_huesos, val_huesos = _calcular_capital_inmovilizado(df_sku)

    kpis = [
        ("Valorización Bodega (Sin IVA)", val_total, "$#,##0", True),
        (f"Valorización Bodega (Con IVA {int(iva_pct)}%)", val_total * (1 + tasa_iva), "$#,##0", False),
        ("Unidades Nuevas", stk_nuevo, "#,##0", False),
        ("Unidades Recuperadas", stk_recup, "#,##0", False),
        ("SKUs en Alerta ROP", criticos, "#,##0", True),
        ("Inversión Reposición ROP (Sin IVA)", inv_rop_tot, "$#,##0", True),
        ("Capital Inmovilizado (Huesos)", val_huesos, "$#,##0", False),
    ]
    for ci, (lbl, val, numfmt, is_red) in enumerate(kpis, start=1):
        c1 = ws1.cell(row=4, column=ci, value=lbl)
        c1.font = font_th
        c1.fill = fill_red if is_red else fill_dark
        c1.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c1.border = border_all
        c2 = ws1.cell(row=5, column=ci, value=val)
        c2.font = Font(name="Calibri", size=12, bold=True, color="D90429" if is_red else "0F172A")
        c2.fill = fill_kpi if is_red else fill_sub
        c2.number_format = numfmt
        c2.alignment = Alignment(horizontal="center", vertical="center")
        c2.border = border_all
    ws1.row_dimensions[4].height = 28
    ws1.row_dimensions[5].height = 24

    # Resumen por Categoría (con Valor Stock vs Inversión ROP para gráfico)
    ws1["A7"] = "VALORIZACIÓN ACTUAL VS. NECESIDAD DE REPOSICIÓN POR CATEGORÍA (SIN IVA)"
    ws1["A7"].font = font_bold
    headers_cat = ["Categoría", "SKUs", "Stock Nuevo", "Stock Recup.", "Cuarentena", "Custodia", "Valor Stock Actual", "Inversión Reposición ROP"]
    for ci, h in enumerate(headers_cat, start=1):
        c = ws1.cell(row=8, column=ci, value=h)
        c.font = font_th
        c.fill = fill_dark
        c.border = border_all
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws1.row_dimensions[8].height = 24

    r_idx = 9
    if not df_sku.empty:
        df_tmp = df_sku.copy()
        df_tmp["INV_ROP"] = df_tmp["SUGERIDO_PEDIR"] * df_tmp.apply(lambda r: r["ULTIMO_COSTO"] if r["ULTIMO_COSTO"] > 0 else r["COSTO_PROMEDIO"], axis=1)
        grp = df_tmp.groupby("CATEGORIA", as_index=False).agg(
            SKUS=("SKU", "count"),
            NUEVO=("STOCK_NUEVO", "sum"),
            RECUP=("STOCK_RECUPERADO", "sum"),
            CUAR=("STOCK_CUARENTENA", "sum"),
            CUS=("STOCK_EN_CUSTODIA", "sum"),
            VAL=("VALOR_STOCK_NUEVO", "sum"),
            ROP_INV=("INV_ROP", "sum")
        )
        r_ini_cat = r_idx
        for _, r in grp.iterrows():
            vals = [r["CATEGORIA"], int(r["SKUS"]), int(r["NUEVO"]), int(r["RECUP"]), int(r["CUAR"]), int(r["CUS"]), float(r["VAL"]), float(r["ROP_INV"])]
            for ci, v in enumerate(vals, start=1):
                c = ws1.cell(row=r_idx, column=ci, value=v)
                c.font = font_norm
                c.border = border_all
                if ci in (7, 8):
                    c.number_format = "$#,##0"
                    c.alignment = Alignment(horizontal="right")
                elif ci > 1:
                    c.number_format = "#,##0"
                    c.alignment = Alignment(horizontal="center")
            r_idx += 1
        r_fin_cat = r_idx - 1

        # Fila TOTAL con fórmulas SUM
        ws1.cell(row=r_idx, column=1, value="TOTAL GENERAL").font = font_bold
        ws1.cell(row=r_idx, column=1).fill = fill_sub
        ws1.cell(row=r_idx, column=1).border = border_all
        for ci in range(2, 9):
            col_l = get_column_letter(ci)
            c_tot = ws1.cell(row=r_idx, column=ci, value=f"=SUM({col_l}{r_ini_cat}:{col_l}{r_fin_cat})")
            c_tot.font = font_bold
            c_tot.fill = fill_sub
            c_tot.border = border_all
            if ci in (7, 8):
                c_tot.number_format = "$#,##0"
                c_tot.alignment = Alignment(horizontal="right")
            else:
                c_tot.number_format = "#,##0"
                c_tot.alignment = Alignment(horizontal="center")

        # Gráfico ejecutivo incrustado: Valor Stock Actual vs Inversión Reposición
        try:
            chart = BarChart()
            chart.type = "col"
            chart.grouping = "clustered"
            chart.title = "Valorización Actual vs. Inversión de Reposición (COP Sin IVA)"
            chart.y_axis.title = "Pesos COP"
            chart.x_axis.title = "Categoría"
            data_ref = Reference(ws1, min_col=7, max_col=8, min_row=8, max_row=r_fin_cat)
            cats_ref = Reference(ws1, min_col=1, min_row=r_ini_cat, max_row=r_fin_cat)
            chart.add_data(data_ref, titles_from_data=True)
            chart.set_categories(cats_ref)
            chart.width = 21
            chart.height = 10.5
            ws1.add_chart(chart, f"A{r_idx + 2}")
        except Exception:
            pass

    for ci, w in enumerate([26, 13, 15, 15, 13, 13, 22, 24], start=1):
        ws1.column_dimensions[get_column_letter(ci)].width = w

    # ==========================================================================
    # HOJA 2: Costos_Unitarios_y_Kits (Explicación completa para Gerencia)
    # ==========================================================================
    ws_cos = wb.create_sheet("Costos_Unitarios_y_Kits")
    ws_cos.merge_cells("A1:H1")
    ws_cos["A1"] = "ESTRUCTURA DE COSTOS UNITARIOS DE DOTACIÓN OPERATIVA Y KITS — SERGEM S.A.S."
    ws_cos["A1"].font = font_title
    ws_cos["A1"].fill = fill_dark
    ws_cos["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_cos.row_dimensions[1].height = 28

    ws_cos.merge_cells("A2:H2")
    ws_cos["A2"] = "Modelo productivo: Bellatela S.A.S. suministra la tela en rollos + Distridose S.A.S. realiza corte y confección (maquila). Dotakondor S.A.S. suministra el calzado."
    ws_cos["A2"].font = font_muted
    ws_cos.row_dimensions[2].height = 19

    df_exp = _construir_explicacion_costos_gerencia(df_sku, iva_pct=iva_pct)
    hdr_exp = ["Prenda / Referencia", "Modalidad", "Composición del Costo y Proveedores", "Costo Unit. Sin IVA", f"IVA ({int(iva_pct)}%)", "Costo Unit. Con IVA", "Entrega", "Stock Bodega"]
    for ci, h in enumerate(hdr_exp, start=1):
        c = ws_cos.cell(row=4, column=ci, value=h)
        c.font = font_th
        c.fill = fill_dark
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border_all
    ws_cos.row_dimensions[4].height = 24

    r_c = 5
    for _, rc in df_exp.iterrows():
        es_alerta_rib = "Ribete" in str(rc["PRENDA"])
        es_dest_cpp = "Promedio Bodega" in str(rc["PRENDA"])
        row_fill = fill_warn if es_alerta_rib else (fill_ok if es_dest_cpp else PatternFill("solid", fgColor="FFFFFF"))

        ws_cos.cell(row=r_c, column=1, value=rc["PRENDA"]).font = font_bold
        ws_cos.cell(row=r_c, column=2, value=rc["MODALIDAD"]).font = font_norm
        ws_cos.cell(row=r_c, column=3, value=rc["COMPOSICION"]).font = font_norm
        ws_cos.cell(row=r_c, column=4, value=int(rc["COSTO_SIN_IVA"])).font = font_bold
        ws_cos.cell(row=r_c, column=5, value=f"=ROUND(D{r_c}*{tasa_iva},0)").font = font_norm
        ws_cos.cell(row=r_c, column=6, value=f"=D{r_c}+E{r_c}").font = font_bold
        ws_cos.cell(row=r_c, column=7, value=rc["ENTREGA"]).font = font_norm
        ws_cos.cell(row=r_c, column=8, value=int(rc["STOCK"])).font = font_norm

        for ci in range(1, 9):
            cell = ws_cos.cell(row=r_c, column=ci)
            cell.border = border_all
            cell.fill = row_fill
            if ci in (4, 5, 6):
                cell.number_format = "$#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif ci in (2, 7, 8):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws_cos.row_dimensions[r_c].height = 24
        r_c += 1

    # Tabla de Kits Completos por Colaborador con fórmulas vivas
    _, kits_cos = _construir_resumen_costos_prendas(df_sku, iva_pct=iva_pct, filtro_alcance="Solo Operativo")
    if kits_cos:
        r_c += 1
        ws_cos.cell(row=r_c, column=1, value="COSTO DE KIT COMPLETO POR COLABORADOR (2 CAMISAS + 2 PANTALONES + 1 PAR DE BOTAS)").font = font_bold
        r_c += 1
        ws_cos.merge_cells(start_row=r_c, start_column=1, end_row=r_c, end_column=3)
        ws_cos.cell(row=r_c, column=1, value="Composición del Kit").font = font_th
        ws_cos.cell(row=r_c, column=4, value="Costo Kit Sin IVA").font = font_th
        ws_cos.cell(row=r_c, column=5, value=f"IVA ({int(iva_pct)}%)").font = font_th
        ws_cos.cell(row=r_c, column=6, value="Costo Kit Con IVA").font = font_th
        for ci in range(1, 7):
            ws_cos.cell(row=r_c, column=ci).fill = fill_red
            ws_cos.cell(row=r_c, column=ci).border = border_all
            ws_cos.cell(row=r_c, column=ci).alignment = Alignment(horizontal="center", vertical="center")
        ws_cos.row_dimensions[r_c].height = 22
        r_c += 1
        for k in kits_cos:
            ws_cos.merge_cells(start_row=r_c, start_column=1, end_row=r_c, end_column=3)
            ws_cos.cell(row=r_c, column=1, value=k["kit"]).font = font_bold
            ws_cos.cell(row=r_c, column=4, value=k["sin_iva"]).number_format = "$#,##0"
            ws_cos.cell(row=r_c, column=5, value=f"=ROUND(D{r_c}*{tasa_iva},0)").number_format = "$#,##0"
            ws_cos.cell(row=r_c, column=6, value=f"=D{r_c}+E{r_c}").number_format = "$#,##0"
            for ci in range(1, 7):
                ws_cos.cell(row=r_c, column=ci).border = border_all
                ws_cos.cell(row=r_c, column=ci).fill = fill_sub
                if ci in (4, 5, 6):
                    ws_cos.cell(row=r_c, column=ci).font = font_bold
                    ws_cos.cell(row=r_c, column=ci).alignment = Alignment(horizontal="right", vertical="center")
            ws_cos.row_dimensions[r_c].height = 22
            r_c += 1

    # Nota de capital inmovilizado
    if not df_huesos.empty:
        r_c += 1
        ws_cos.cell(row=r_c, column=1, value="ALERTA DE CAPITAL INMOVILIZADO EN TALLAS DE BAJA ROTACIÓN (FRENAR COMPRAS)").font = Font(name="Calibri", size=10, bold=True, color="D90429")
        r_c += 1
        for ci, h in enumerate(["SKU", "Prenda", "Talla", "Unidades Quietas", "Demanda/Mes", "Valor Inmovilizado (Sin IVA)"], start=1):
            c = ws_cos.cell(row=r_c, column=ci, value=h)
            c.font = font_th
            c.fill = fill_slate
            c.border = border_all
            c.alignment = Alignment(horizontal="center")
        r_c += 1
        r_hi = r_c
        for _, rh in df_huesos.iterrows():
            vals_h = [rh["SKU"], f"{rh['PRENDA']} ({rh['GENERO']})", str(rh["TALLA"]), int(rh["STOCK_NUEVO"]), float(rh["DEMANDA_MENSUAL_EST"]), float(rh["VALOR_STOCK_NUEVO"])]
            for ci, v in enumerate(vals_h, start=1):
                c = ws_cos.cell(row=r_c, column=ci, value=v)
                c.font = font_norm
                c.border = border_all
                c.fill = fill_warn
                if ci == 6:
                    c.number_format = "$#,##0"
                    c.alignment = Alignment(horizontal="right")
                elif ci in (3, 4, 5):
                    c.alignment = Alignment(horizontal="center")
            r_c += 1
        ws_cos.cell(row=r_c, column=1, value="TOTAL INMOVILIZADO").font = font_bold
        ws_cos.cell(row=r_c, column=4, value=f"=SUM(D{r_hi}:D{r_c-1})").font = font_bold
        ws_cos.cell(row=r_c, column=6, value=f"=SUM(F{r_hi}:F{r_c-1})").font = font_bold
        ws_cos.cell(row=r_c, column=6).number_format = "$#,##0"
        for ci in range(1, 7):
            ws_cos.cell(row=r_c, column=ci).fill = fill_sub
            ws_cos.cell(row=r_c, column=ci).border = border_all

    for ci, w in enumerate([34, 21, 52, 18, 15, 19, 13, 14], start=1):
        ws_cos.column_dimensions[get_column_letter(ci)].width = w

    # ==========================================================================
    # HOJA 3: Costeo_Por_Talla (Desglose exacto por SKU / Talla con fórmulas)
    # ==========================================================================
    ws_tal = wb.create_sheet("Costeo_Por_Talla")
    ws_tal.merge_cells("A1:L1")
    ws_tal["A1"] = "COSTEO DISCRIMINADO POR TALLA — TELA (BELLATELA) + CONFECCIÓN (DISTRIDOSE) Y CALZADO (DOTAKONDOR)"
    ws_tal["A1"].font = font_title
    ws_tal["A1"].fill = fill_dark
    ws_tal["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_tal.row_dimensions[1].height = 28

    ws_tal.merge_cells("A2:L2")
    ws_tal["A2"] = f"Incluye consumo técnico exacto por talla (camisas con 0,06 m de protector) | IVA referencia: {int(iva_pct)}%"
    ws_tal["A2"].font = font_muted
    ws_tal.row_dimensions[2].height = 18

    hdr_tal = [
        "SKU", "Categoría", "Prenda", "Talla", "Tela", "Consumo Total (m)",
        "Costo Tela (Sin IVA)", "Maquila / Compra (Sin IVA)", "Costo Técnico Sin IVA",
        f"IVA ({int(iva_pct)}%)", "Costo Técnico Con IVA", "Stock Nuevo"
    ]
    for ci, h in enumerate(hdr_tal, start=1):
        c = ws_tal.cell(row=4, column=ci, value=h)
        c.font = font_th
        c.fill = fill_dark
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border_all
    ws_tal.row_dimensions[4].height = 26
    ws_tal.freeze_panes = "A5"

    df_ct = _construir_costeo_por_tallas(df_sku, iva_pct=iva_pct, filtro_alcance="Solo Operativo")
    r_t = 5
    for _, rt in df_ct.iterrows():
        ws_tal.cell(row=r_t, column=1, value=rt["SKU"]).font = font_bold
        ws_tal.cell(row=r_t, column=2, value=rt["CATEGORIA"]).font = font_norm
        ws_tal.cell(row=r_t, column=3, value=rt["PRENDA"]).font = font_norm
        ws_tal.cell(row=r_t, column=4, value=str(rt["TALLA"])).font = font_bold
        ws_tal.cell(row=r_t, column=5, value=rt["TIPO_TELA"]).font = font_norm
        ws_tal.cell(row=r_t, column=6, value=float(rt["TELA_TOTAL_M"]) if rt["TELA_TOTAL_M"] > 0 else 0.0).font = font_norm
        ws_tal.cell(row=r_t, column=7, value=int(rt["COSTO_TELA_SIN_IVA"])).font = font_norm
        ws_tal.cell(row=r_t, column=8, value=int(rt["COSTO_MAQ_COMPRA_SIN_IVA"])).font = font_norm
        ws_tal.cell(row=r_t, column=9, value=f"=G{r_t}+H{r_t}").font = font_bold
        ws_tal.cell(row=r_t, column=10, value=f"=ROUND(I{r_t}*{tasa_iva},0)").font = font_norm
        ws_tal.cell(row=r_t, column=11, value=f"=I{r_t}+J{r_t}").font = font_bold
        ws_tal.cell(row=r_t, column=12, value=int(rt["STOCK_NUEVO"])).font = font_norm

        rfill = fill_sub if r_t % 2 == 0 else PatternFill("solid", fgColor="FFFFFF")
        for ci in range(1, 13):
            c = ws_tal.cell(row=r_t, column=ci)
            c.border = border_all
            c.fill = rfill
            if ci in (1, 4, 5, 12):
                c.alignment = Alignment(horizontal="center", vertical="center")
            elif ci == 6:
                c.number_format = "0.00"
                c.alignment = Alignment(horizontal="right", vertical="center")
            elif ci in (7, 8, 9, 10, 11):
                c.number_format = "$#,##0"
                c.alignment = Alignment(horizontal="right", vertical="center")
        r_t += 1

    ws_tal.auto_filter.ref = f"A4:L{max(5, r_t - 1)}"
    for ci, w in enumerate([13, 21, 25, 9, 11, 16, 18, 22, 20, 14, 20, 12], start=1):
        ws_tal.column_dimensions[get_column_letter(ci)].width = w

    # ==========================================================================
    # HOJA 3: Inventario_SKU
    # ==========================================================================
    ws2 = wb.create_sheet("Inventario_SKU")
    cols_inv = [
        "ESTADO_STOCK", "SKU", "CATEGORIA", "PRENDA", "GENERO", "TALLA",
        "STOCK_NUEVO", "STOCK_RECUPERADO", "STOCK_CUARENTENA", "STOCK_EN_CUSTODIA",
        "COSTO_PROMEDIO", "VALOR_STOCK_NUEVO", "DEMANDA_MENSUAL_EST", "LEAD_TIME_DIAS", "PUNTO_REORDEN", "SUGERIDO_PEDIR"
    ]
    for ci, col_n in enumerate(cols_inv, start=1):
        c = ws2.cell(row=1, column=ci, value=col_n)
        c.font = font_th
        c.fill = fill_dark
        c.border = border_all
        c.alignment = Alignment(horizontal="center")
    ws2.freeze_panes = "A2"
    for ri, (_, r) in enumerate(df_sku.iterrows(), start=2):
        for ci, col_n in enumerate(cols_inv, start=1):
            val = r.get(col_n, "")
            if col_n == "ESTADO_STOCK":
                val = html.unescape(limpiar_texto_pdf(val))
            c = ws2.cell(row=ri, column=ci, value=val)
            c.font = font_norm
            c.border = border_all
            if col_n in ("COSTO_PROMEDIO", "VALOR_STOCK_NUEVO"):
                c.number_format = "$#,##0"
    ws2.auto_filter.ref = f"A1:{get_column_letter(len(cols_inv))}{max(2, len(df_sku) + 1)}"
    for ci in range(1, len(cols_inv) + 1):
        ws2.column_dimensions[get_column_letter(ci)].width = 17

    # ==========================================================================
    # HOJA 4: Alertas_Reorden
    # ==========================================================================
    ws3 = wb.create_sheet("Alertas_Reorden")
    cols_al = ["ESTADO_STOCK", "SKU", "PRENDA", "GENERO", "TALLA", "STOCK_NUEVO", "LEAD_TIME_DIAS", "PUNTO_REORDEN", "STOCK_MAXIMO", "SUGERIDO_PEDIR", "ULTIMO_COSTO"]
    for ci, col_n in enumerate(cols_al, start=1):
        c = ws3.cell(row=1, column=ci, value=col_n)
        c.font = font_th
        c.fill = fill_red
        c.border = border_all
        c.alignment = Alignment(horizontal="center")
    ws3.cell(row=1, column=len(cols_al) + 1, value="INVERSION_EST_SIN_IVA").font = font_th
    ws3.cell(row=1, column=len(cols_al) + 1).fill = fill_red
    ws3.cell(row=1, column=len(cols_al) + 1).border = border_all
    ws3.freeze_panes = "A2"
    for ri, (_, r) in enumerate(df_al_all.iterrows(), start=2):
        for ci, col_n in enumerate(cols_al, start=1):
            val = html.unescape(limpiar_texto_pdf(r.get(col_n, ""))) if col_n == "ESTADO_STOCK" else r.get(col_n, "")
            c = ws3.cell(row=ri, column=ci, value=val)
            c.font = font_norm
            c.border = border_all
            if col_n == "ULTIMO_COSTO":
                c.number_format = "$#,##0"
        c_inv = ws3.cell(row=ri, column=len(cols_al) + 1, value=f"=J{ri}*K{ri}")
        c_inv.font = font_bold
        c_inv.number_format = "$#,##0"
        c_inv.border = border_all
    for ci in range(1, len(cols_al) + 2):
        ws3.column_dimensions[get_column_letter(ci)].width = 17

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

def generar_informe_gerencial_pdf(df_sku, usuario_nombre, iva_pct=19.0):
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=landscape(letter), leftMargin=0.45*inch, rightMargin=0.45*inch, topMargin=0.42*inch, bottomMargin=0.48*inch)
    styles = getSampleStyleSheet()
    c_slate = colors.HexColor("#1E293B")
    c_red = colors.HexColor("#D90429")
    c_muted = colors.HexColor("#64748B")
    c_border = colors.HexColor("#CBD5E1")
    c_zebra = colors.HexColor("#F8FAFC")
    c_warn = colors.HexColor("#FFFBEB")
    c_ok = colors.HexColor("#ECFDF5")

    st_cell = ParagraphStyle("GC", parent=styles["Normal"], fontName="Helvetica", fontSize=7.4, leading=9.5)
    st_bold = ParagraphStyle("GB", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=7.4, leading=9.5)
    st_th = ParagraphStyle("GTh", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=7.6, textColor=colors.white)
    st_sec = ParagraphStyle("GSec", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=9.5, textColor=c_slate, spaceBefore=8, spaceAfter=4)
    st_note = ParagraphStyle("GNt", parent=styles["Normal"], fontName="Helvetica-Oblique", fontSize=7.2, textColor=c_muted, leading=9)

    mult_iva = 1.0 + (float(iva_pct) / 100.0)
    val_tot = float(df_sku["VALOR_STOCK_NUEVO"].sum()) if not df_sku.empty else 0
    stk_n = int(df_sku["STOCK_NUEVO"].sum()) if not df_sku.empty else 0
    stk_r = int(df_sku["STOCK_RECUPERADO"].sum()) if not df_sku.empty else 0
    al_cnt = int(len(df_sku[df_sku["ORDEN_SEM"] <= 2])) if not df_sku.empty else 0
    df_huesos, u_huesos, val_huesos = _calcular_capital_inmovilizado(df_sku)
    pct_h = (val_huesos / val_tot * 100.0) if val_tot > 0 else 0.0

    story = [
        _pdf_header_sergem(
            "INFORME EJECUTIVO DE COSTOS, VALORIZACIÓN Y REORDEN DE DOTACIÓN",
            f"SERGEM MENSAJERÍA S.A.S. | Corte: {datetime.now().strftime('%Y-%m-%d %H:%M')} | Elaborado por: {usuario_nombre}",
            10.1
        ),
        Spacer(1, 8)
    ]

    # Tarjetas KPI Ejecutivas
    kpi_tbl = Table([[
        Paragraph(f"<b>VALORIZACIÓN BODEGA (SIN IVA)</b><br/><font size='11'>{fmt_cop(val_tot)}</font><br/><font color='#64748B'>Con IVA {int(iva_pct)}%: {fmt_cop(val_tot * mult_iva)}</font>", st_cell),
        Paragraph(f"<b>EXISTENCIAS FÍSICAS</b><br/><font size='11'>{stk_n:,} nuevas</font><br/><font color='#64748B'>Recuperadas aptas: {stk_r:,}</font>", st_cell),
        Paragraph(f"<b>ALERTAS DE REORDEN (ROP)</b><br/><font size='11' color='#D90429'>{al_cnt} SKUs</font><br/><font color='#64748B'>Ropa: 30d | Botas: 3-5d</font>", st_cell),
        Paragraph(f"<b>CAPITAL INMOVILIZADO (HUESOS)</b><br/><font size='11' color='#B45309'>{fmt_cop(val_huesos)}</font><br/><font color='#64748B'>{u_huesos} und ({pct_h:.1f}% del stock)</font>", st_cell),
    ]], colWidths=[2.525 * inch] * 4)
    kpi_tbl.setStyle(TableStyle([
        ("BOX", (0, 0), (-1, -1), 0.6, c_border),
        ("INNERGRID", (0, 0), (-1, -1), 0.5, c_border),
        ("BACKGROUND", (0, 0), (-1, -1), c_zebra),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("PADDING", (0, 0), (-1, -1), 7),
    ]))
    story.append(kpi_tbl)
    story.append(Spacer(1, 6))

    # 1. ESTRUCTURA EXPLICADA DE COSTOS UNITARIOS (TELA + CONFECCIÓN VS. RIBETE VS. BOTAS)
    story.append(Paragraph("1. ESTRUCTURA DE COSTOS UNITARIOS DE DOTACIÓN OPERATIVA (EXPLICACIÓN POR PROVEEDOR)", st_sec))
    story.append(Paragraph(
        "La ropa operativa se fabrica bajo modelo de tela propia + maquila: Bellatela S.A.S. suministra la tela en rollos y Distridose S.A.S. ejecuta el corte y confección. "
        "Dotakondor S.A.S. suministra el calzado terminado.",
        st_note
    ))
    story.append(Spacer(1, 4))

    df_exp = _construir_explicacion_costos_gerencia(df_sku, iva_pct=iva_pct)
    rows_e = [[Paragraph(h, st_th) for h in ["Prenda / Modalidad", "Composición del Costo y Proveedores", "Costo Sin IVA", f"IVA ({int(iva_pct)}%)", "Costo Con IVA", "Entrega", "Stock"]]]
    row_styles_e = [
        ("BACKGROUND", (0, 0), (-1, 0), c_slate),
        ("GRID", (0, 0), (-1, -1), 0.35, c_border),
        ("ALIGN", (2, 0), (6, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("PADDING", (0, 0), (-1, -1), 4),
    ]
    for idx_r, (_, rc) in enumerate(df_exp.iterrows(), start=1):
        rows_e.append([
            Paragraph(f"<b>{limpiar_texto_pdf(rc['PRENDA'])}</b><br/><font color='#64748B'>{limpiar_texto_pdf(rc['MODALIDAD'])}</font>", st_cell),
            Paragraph(limpiar_texto_pdf(rc["COMPOSICION"]), st_cell),
            Paragraph(f"<b>{fmt_cop(rc['COSTO_SIN_IVA'])}</b>", st_bold),
            Paragraph(fmt_cop(rc["IVA"]), st_cell),
            Paragraph(f"<b>{fmt_cop(rc['COSTO_CON_IVA'])}</b>", st_bold),
            Paragraph(limpiar_texto_pdf(rc["ENTREGA"]), st_cell),
            Paragraph(f"{int(rc['STOCK']):,}", st_cell),
        ])
        if "Ribete" in str(rc["PRENDA"]):
            row_styles_e.append(("BACKGROUND", (0, idx_r), (-1, idx_r), c_warn))
        elif "Promedio Bodega" in str(rc["PRENDA"]):
            row_styles_e.append(("BACKGROUND", (0, idx_r), (-1, idx_r), c_ok))
        elif idx_r % 2 == 0:
            row_styles_e.append(("BACKGROUND", (0, idx_r), (-1, idx_r), c_zebra))

    t_exp = Table(rows_e, colWidths=[2.15*inch, 3.65*inch, 0.98*inch, 0.85*inch, 1.02*inch, 0.80*inch, 0.65*inch], repeatRows=1)
    t_exp.setStyle(TableStyle(row_styles_e))
    story.append(t_exp)
    story.append(Spacer(1, 6))

    # 2. COSTO DE KITS COMPLETOS POR COLABORADOR
    _, kits_cos = _construir_resumen_costos_prendas(df_sku, iva_pct=iva_pct, filtro_alcance="Solo Operativo")
    if kits_cos:
        story.append(Paragraph("2. COSTO DE KIT COMPLETO POR COLABORADOR (2 CAMISAS + 2 PANTALONES + 1 PAR DE BOTAS)", st_sec))
        rows_k = [[Paragraph(h, st_th) for h in ["Composición del Kit Operativo", "Costo Kit Sin IVA (CPP)", f"IVA ({int(iva_pct)}%)", "Costo Kit Con IVA (Caja)", "Ref. 100% Maquila (Sin IVA)"]]]
        for k in kits_cos:
            rows_k.append([
                Paragraph(limpiar_texto_pdf(k["kit"]), st_bold),
                Paragraph(f"<b>{fmt_cop(k['sin_iva'])}</b>", st_bold),
                Paragraph(fmt_cop(k["iva"]), st_cell),
                Paragraph(f"<b>{fmt_cop(k['con_iva'])}</b>", st_bold),
                Paragraph(fmt_cop(k["sin_iva_maquila"]), st_cell),
            ])
        t_k = Table(rows_k, colWidths=[4.70*inch, 1.35*inch, 1.15*inch, 1.45*inch, 1.45*inch])
        t_k.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), c_slate),
            ("BACKGROUND", (0, 1), (-1, -1), colors.HexColor("#FFF1F2")),
            ("GRID", (0, 0), (-1, -1), 0.4, c_border),
            ("ALIGN", (1, 0), (-1, -1), "CENTER"),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("PADDING", (0, 0), (-1, -1), 4.5),
        ]))
        story.append(t_k)

    # Nueva página: Costeo Técnico Discriminado por Talla (Vestuario Operativo)
    df_ct_pdf = _construir_costeo_por_tallas(df_sku, iva_pct=iva_pct, filtro_alcance="Solo Operativo")
    df_ct_ropa = df_ct_pdf[df_ct_pdf["TIPO_TELA"] != "N/A"].copy() if not df_ct_pdf.empty else pd.DataFrame()
    if not df_ct_ropa.empty:
        story.append(PageBreak())
        story.append(Paragraph("3. COSTEO TÉCNICO DISCRIMINADO POR TALLA — VESTUARIO OPERATIVO (TELA + CONFECCIÓN)", st_sec))
        story.append(Paragraph(
            "Incluye consumo exacto de tela por talla (camisas y blusas incluyen 0,06 m de protector) más tarifa de maquila Distridose. "
            "El calzado Dotakondor mantiene tarifa uniforme por referencia ($88.823 Caña Baja / $108.112 Alta 8\" sin IVA).",
            st_note
        ))
        story.append(Spacer(1, 4))
        rows_ct = [[Paragraph(h, st_th) for h in [
            "SKU", "Prenda", "Talla", "Tela", "Metros", "Costo Tela", "Maquila", "Unit. Sin IVA", f"IVA ({int(iva_pct)}%)", "Unit. Con IVA", "Stock"
        ]]]
        for _, rt in df_ct_ropa.iterrows():
            rows_ct.append([
                Paragraph(limpiar_texto_pdf(rt["SKU"]), st_bold),
                Paragraph(limpiar_texto_pdf(rt["PRENDA"]), st_cell),
                Paragraph(limpiar_texto_pdf(rt["TALLA"]), st_bold),
                Paragraph(limpiar_texto_pdf(rt["TIPO_TELA"]), st_cell),
                Paragraph(f"{rt['TELA_TOTAL_M']:.2f}", st_cell),
                Paragraph(fmt_cop(rt["COSTO_TELA_SIN_IVA"]), st_cell),
                Paragraph(fmt_cop(rt["COSTO_MAQ_COMPRA_SIN_IVA"]), st_cell),
                Paragraph(f"<b>{fmt_cop(rt['COSTO_TECNICO_SIN_IVA'])}</b>", st_bold),
                Paragraph(fmt_cop(rt["IVA_TECNICO"]), st_cell),
                Paragraph(f"<b>{fmt_cop(rt['COSTO_TECNICO_CON_IVA'])}</b>", st_bold),
                Paragraph(str(int(rt["STOCK_NUEVO"])), st_cell),
            ])
        t_ct = Table(rows_ct, colWidths=[0.82*inch, 1.58*inch, 0.48*inch, 0.72*inch, 0.58*inch, 0.92*inch, 0.88*inch, 1.05*inch, 0.85*inch, 1.12*inch, 0.55*inch], repeatRows=1)
        t_ct.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), c_slate),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, c_zebra]),
            ("GRID", (0, 0), (-1, -1), 0.3, c_border),
            ("ALIGN", (2, 0), (4, -1), "CENTER"),
            ("ALIGN", (5, 1), (9, -1), "RIGHT"),
            ("ALIGN", (10, 0), (10, -1), "CENTER"),
            ("PADDING", (0, 0), (-1, -1), 2.8),
        ]))
        story.append(t_ct)

    # Nueva página para Alertas ROP + Capital Inmovilizado
    story.append(PageBreak())
    story.append(Paragraph("4. PLAN DE REPOSICIÓN INMEDIATA — SKUs BAJO PUNTO DE REORDEN (ROP)", st_sec))
    df_al = df_sku[df_sku["ORDEN_SEM"] <= 2].sort_values(by=["ORDEN_SEM", "SUGERIDO_PEDIR"], ascending=[True, False])
    rows_al = [[Paragraph(h, st_th) for h in ["Estado", "SKU", "Prenda", "Género", "Talla", "Stock", "Lead Time", "Dem./Mes", "ROP", "Sug. Pedir", "Inversión Est. (Sin IVA)"]]]
    tot_ped_u = 0
    tot_ped_v = 0.0
    for _, r in df_al.iterrows():
        cu = r["ULTIMO_COSTO"] if r["ULTIMO_COSTO"] > 0 else r["COSTO_PROMEDIO"]
        est_inv = r["SUGERIDO_PEDIR"] * cu
        tot_ped_u += int(r["SUGERIDO_PEDIR"])
        tot_ped_v += float(est_inv)
        rows_al.append([
            Paragraph(limpiar_texto_pdf(r["ESTADO_STOCK"]), st_bold),
            Paragraph(limpiar_texto_pdf(r["SKU"]), st_cell),
            Paragraph(limpiar_texto_pdf(r["PRENDA"]), st_cell),
            Paragraph(limpiar_texto_pdf(r["GENERO"]), st_cell),
            Paragraph(limpiar_texto_pdf(r["TALLA"]), st_cell),
            Paragraph(str(int(r["STOCK_NUEVO"])), st_bold),
            Paragraph(f"{int(r['LEAD_TIME_DIAS'])}d", st_cell),
            Paragraph(f"{r['DEMANDA_MENSUAL_EST']:.1f}", st_cell),
            Paragraph(str(int(r["PUNTO_REORDEN"])), st_cell),
            Paragraph(f"<b>{int(r['SUGERIDO_PEDIR'])}</b>", st_bold),
            Paragraph(fmt_cop(est_inv), st_cell),
        ])
    rows_al.append([
        Paragraph("<b>TOTAL REPOSICIÓN SUGERIDA</b>", st_bold), "", "", "", "", "", "", "", "",
        Paragraph(f"<b>{tot_ped_u:,}</b>", st_bold),
        Paragraph(f"<b>{fmt_cop(tot_ped_v)} (Con IVA: {fmt_cop(tot_ped_v * mult_iva)})</b>", st_bold)
    ])
    t_al = Table(rows_al, colWidths=[1.05*inch, 0.80*inch, 1.45*inch, 0.65*inch, 0.50*inch, 0.55*inch, 0.65*inch, 0.65*inch, 0.50*inch, 0.75*inch, 2.55*inch], repeatRows=1)
    t_al.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), c_red),
        ("ROWBACKGROUNDS", (0, 1), (-1, -2), [colors.white, c_zebra]),
        ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#E2E8F0")),
        ("GRID", (0, 0), (-1, -1), 0.35, c_border),
        ("ALIGN", (4, 0), (9, -1), "CENTER"),
        ("ALIGN", (10, 1), (10, -1), "RIGHT"),
        ("PADDING", (0, 0), (-1, -1), 3.5),
    ]))
    story.append(t_al)

    if not df_huesos.empty:
        story.append(Spacer(1, 10))
        story.append(Paragraph("5. ALERTA DE CAPITAL INMOVILIZADO — TALLAS CON EXCEDENTE / BAJA ROTACIÓN", st_sec))
        rows_h = [[Paragraph(h, st_th) for h in ["SKU", "Prenda", "Género", "Talla", "Unidades en Bodega", "Demanda/Mes", "Costo Unit.", "Valor Inmovilizado (Sin IVA)"]]]
        for _, rh in df_huesos.iterrows():
            rows_h.append([
                Paragraph(limpiar_texto_pdf(rh["SKU"]), st_bold),
                Paragraph(limpiar_texto_pdf(rh["PRENDA"]), st_cell),
                Paragraph(limpiar_texto_pdf(rh["GENERO"]), st_cell),
                Paragraph(limpiar_texto_pdf(rh["TALLA"]), st_cell),
                Paragraph(f"<b>{int(rh['STOCK_NUEVO']):,}</b>", st_bold),
                Paragraph(f"{rh['DEMANDA_MENSUAL_EST']:.1f}", st_cell),
                Paragraph(fmt_cop(rh["COSTO_PROMEDIO"]), st_cell),
                Paragraph(f"<b>{fmt_cop(rh['VALOR_STOCK_NUEVO'])}</b>", st_bold),
            ])
        t_h = Table(rows_h, colWidths=[1.05*inch, 2.15*inch, 0.90*inch, 0.70*inch, 1.30*inch, 1.05*inch, 1.15*inch, 1.80*inch], repeatRows=1)
        t_h.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), c_slate),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [c_warn, colors.white]),
            ("GRID", (0, 0), (-1, -1), 0.35, c_border),
            ("ALIGN", (2, 0), (6, -1), "CENTER"),
            ("ALIGN", (7, 1), (7, -1), "RIGHT"),
            ("PADDING", (0, 0), (-1, -1), 4),
        ]))
        story.append(t_h)

    def _footer_ger(canvas_obj, doc_obj):
        canvas_obj.saveState()
        canvas_obj.setFont("Helvetica", 7.5)
        canvas_obj.setFillColor(c_muted)
        canvas_obj.drawString(0.45 * inch, 0.25 * inch, "SERGEM Mensajería S.A.S. · Informe Ejecutivo de Costos e Inventario de Dotación")
        canvas_obj.drawRightString(landscape(letter)[0] - 0.45 * inch, 0.25 * inch, f"Página {doc_obj.page}")
        canvas_obj.restoreState()

    doc.build(story, onFirstPage=_footer_ger, onLaterPages=_footer_ger)
    return buf.getvalue()

def generar_solicitud_telas_maquila_excel(df_bom_sel, resumen_bom, usuario_nombre):
    """
    Genera el archivo Excel profesional de Solicitud de Compra de Telas (Bellatela)
    y Corte/Confección (Distridose) replicando el formato operativo con fórmulas vivas.
    """
    wb = openpyxl.Workbook()
    fill_dark = PatternFill("solid", fgColor="1E293B")
    fill_red = PatternFill("solid", fgColor="D90429")
    fill_ox = PatternFill("solid", fgColor="FEF3C7")
    fill_dama = PatternFill("solid", fgColor="E0F2FE")
    fill_mm = PatternFill("solid", fgColor="F1F5F9")
    fill_sub = PatternFill("solid", fgColor="E2E8F0")

    font_title = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    font_th = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    font_bold = Font(name="Calibri", size=10, bold=True, color="0F172A")
    font_norm = Font(name="Calibri", size=10, color="1E293B")
    font_muted = Font(name="Calibri", size=9, italic=True, color="475569")
    thin = Side(border_style="thin", color="CBD5E1")
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)

    iva_rate = float(resumen_bom.get("iva_pct", 19.0)) / 100.0
    p_ox = float(resumen_bom.get("precio_ox", 10084.0))
    p_mm = float(resumen_bom.get("precio_mm", 4202.0))
    c_maq_cam = float(resumen_bom.get("maquila_cam", 15000.0))
    c_maq_pan = float(resumen_bom.get("maquila_pan", 15500.0))

    ws = wb.active
    ws.title = "Solicitud_Tela_Maquila"
    ws.merge_cells("A1:I1")
    ws["A1"] = "SERGEM MENSAJERÍA S.A.S. — SOLICITUD DE COMPRA DE TELAS (BELLATELA) Y MAQUILA (DISTRIDOSE)"
    ws["A1"].font = font_title
    ws["A1"].fill = fill_dark
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 28

    ws.merge_cells("A2:I2")
    ws["A2"] = f"Fecha: {datetime.now().strftime('%Y-%m-%d %H:%M')} | Elaborado por: {usuario_nombre} | Valores base sin IVA (IVA ref.: {int(iva_rate*100)}%)"
    ws["A2"].font = font_muted
    ws.row_dimensions[2].height = 18

    headers = [
        "DESCRIPCIÓN", "TALLA", "TIPO TELA", "CANT. TELA X UND (m)",
        "PEDIDO TOTAL (UND)", "TELA TOTAL (m)", "COSTO TELA (Sin IVA)",
        "COSTO MAQUILA (Sin IVA)", "COSTO TOTAL (Sin IVA)"
    ]
    for ci, h in enumerate(headers, start=1):
        c = ws.cell(row=4, column=ci, value=h)
        c.font = font_th
        c.fill = fill_dark
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border_all
    ws.row_dimensions[4].height = 26
    ws.freeze_panes = "A5"

    r_cur = 5
    r_ini = r_cur
    for _, row in df_bom_sel.iterrows():
        desc = str(row["DESCRIPCION"])
        talla = str(row["TALLA"])
        tela_t = str(row["TIPO_TELA"])
        mts_u = float(row["CANT_TELA_UND"])
        qty = int(row["PEDIDO_TOTAL"])
        es_prot = (desc == "PROTECTOR DE CAMISA")

        p_m = p_ox if tela_t == "OXFORD" else p_mm
        c_maq = 0.0 if es_prot else (c_maq_cam if str(row["TIPO_MAQUILA"]) == "CAMISA" else c_maq_pan)

        ws.cell(row=r_cur, column=1, value=desc).font = font_bold if es_prot else font_norm
        ws.cell(row=r_cur, column=2, value=talla).font = font_norm
        ws.cell(row=r_cur, column=3, value=tela_t).font = font_norm
        ws.cell(row=r_cur, column=4, value=mts_u).font = font_norm
        ws.cell(row=r_cur, column=5, value=qty).font = font_bold
        ws.cell(row=r_cur, column=6, value=f"=ROUND(D{r_cur}*E{r_cur},2)").font = font_bold
        ws.cell(row=r_cur, column=7, value=f"=ROUND(F{r_cur}*{p_m},0)").font = font_norm
        ws.cell(row=r_cur, column=8, value=f"=ROUND(E{r_cur}*{c_maq},0)").font = font_norm
        ws.cell(row=r_cur, column=9, value=f"=G{r_cur}+H{r_cur}").font = font_bold

        row_fill = fill_sub if es_prot else (fill_dama if "DAMA" in desc else (fill_ox if tela_t == "OXFORD" else fill_mm))
        for ci in range(1, 10):
            cell = ws.cell(row=r_cur, column=ci)
            cell.border = border_all
            cell.fill = row_fill
            if ci in (2, 3, 5):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif ci in (4, 6):
                cell.number_format = "0.00"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif ci in (7, 8, 9):
                cell.number_format = "$#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
        ws.row_dimensions[r_cur].height = 20
        r_cur += 1

    r_fin = r_cur - 1
    if r_fin >= r_ini:
        ws.cell(row=r_cur, column=1, value="TOTALES PRODUCCIÓN").font = font_bold
        ws.cell(row=r_cur, column=5, value=f"=SUMIF(A{r_ini}:A{r_fin},\"<>PROTECTOR DE CAMISA\",E{r_ini}:E{r_fin})").font = font_bold
        ws.cell(row=r_cur, column=6, value=f"=SUM(F{r_ini}:F{r_fin})").font = font_bold
        ws.cell(row=r_cur, column=7, value=f"=SUM(G{r_ini}:G{r_fin})").font = font_bold
        ws.cell(row=r_cur, column=8, value=f"=SUM(H{r_ini}:H{r_fin})").font = font_bold
        ws.cell(row=r_cur, column=9, value=f"=SUM(I{r_ini}:I{r_fin})").font = font_bold
        for ci in range(1, 10):
            c = ws.cell(row=r_cur, column=ci)
            c.fill = fill_sub
            c.border = border_all
            if ci == 5:
                c.number_format = "#,##0"
                c.alignment = Alignment(horizontal="center")
            elif ci == 6:
                c.number_format = "0.00"
                c.alignment = Alignment(horizontal="right")
            elif ci in (7, 8, 9):
                c.number_format = "$#,##0"
                c.alignment = Alignment(horizontal="right")

    # Bloque Resumen por Proveedor (Bellatela + Distridose)
    r_cur += 2
    ws.merge_cells(start_row=r_cur, start_column=1, end_row=r_cur, end_column=9)
    ws.cell(row=r_cur, column=1, value="RESUMEN DE COMPRA POR PROVEEDOR (CON DESCUENTO DE SALDO EN TALLER)").font = font_th
    ws.cell(row=r_cur, column=1).fill = fill_red
    ws.cell(row=r_cur, column=1).alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[r_cur].height = 24
    r_cur += 1

    hdr_res = ["Proveedor", "Concepto", "Cant. Bruta", "Saldo Taller", "Neto a Pedir", "Rollos Est.", "Subtotal Sin IVA", f"IVA ({int(iva_rate*100)}%)", "Total Con IVA"]
    for ci, h in enumerate(hdr_res, start=1):
        c = ws.cell(row=r_cur, column=ci, value=h)
        c.font = font_th
        c.fill = fill_dark
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border_all
    r_cur += 1

    filas_prov = [
        ("BELLATELA S.A.S.", "Tela Oxford Camisero Celeste (m)", resumen_bom["ox_bruto"], resumen_bom["saldo_ox"], resumen_bom["ox_neto"], resumen_bom["rollos_ox"], resumen_bom["ox_sub"]),
        ("BELLATELA S.A.S.", "Tela Minimatt Pluss Turqui (m)", resumen_bom["mm_bruto"], resumen_bom["saldo_mm"], resumen_bom["mm_neto"], resumen_bom["rollos_mm"], resumen_bom["mm_sub"]),
        ("DISTRIDOSE S.A.S.", "Corte y Confección Camisa / Blusa (und)", resumen_bom["und_cam"], 0, resumen_bom["und_cam"], 0, resumen_bom["maq_cam_sub"]),
        ("DISTRIDOSE S.A.S.", "Corte y Confección Pantalón (und)", resumen_bom["und_pan"], 0, resumen_bom["und_pan"], 0, resumen_bom["maq_pan_sub"]),
    ]
    r_pi = r_cur
    for prov_n, conc, br, sal, net, rol_e, sub_v in filas_prov:
        ws.cell(row=r_cur, column=1, value=prov_n).font = font_bold
        ws.cell(row=r_cur, column=2, value=conc).font = font_norm
        ws.cell(row=r_cur, column=3, value=round(br, 2)).font = font_norm
        ws.cell(row=r_cur, column=4, value=round(sal, 2)).font = font_norm
        ws.cell(row=r_cur, column=5, value=round(net, 2)).font = font_bold
        ws.cell(row=r_cur, column=6, value=rol_e if rol_e > 0 else "-").font = font_bold
        ws.cell(row=r_cur, column=7, value=round(sub_v)).font = font_norm
        ws.cell(row=r_cur, column=8, value=f"=ROUND(G{r_cur}*{iva_rate},0)").font = font_norm
        ws.cell(row=r_cur, column=9, value=f"=G{r_cur}+H{r_cur}").font = font_bold
        for ci in range(1, 10):
            c = ws.cell(row=r_cur, column=ci)
            c.border = border_all
            if ci in (3, 4, 5):
                c.number_format = "0.00" if "(m)" in conc else "#,##0"
                c.alignment = Alignment(horizontal="right")
            elif ci == 6:
                c.alignment = Alignment(horizontal="center")
            elif ci in (7, 8, 9):
                c.number_format = "$#,##0"
                c.alignment = Alignment(horizontal="right")
        r_cur += 1

    ws.cell(row=r_cur, column=1, value="TOTAL INVERSIÓN LOTE").font = font_bold
    ws.cell(row=r_cur, column=7, value=f"=SUM(G{r_pi}:G{r_cur-1})").font = font_bold
    ws.cell(row=r_cur, column=8, value=f"=SUM(H{r_pi}:H{r_cur-1})").font = font_bold
    ws.cell(row=r_cur, column=9, value=f"=SUM(I{r_pi}:I{r_cur-1})").font = font_bold
    for ci in range(1, 10):
        c = ws.cell(row=r_cur, column=ci)
        c.fill = fill_sub
        c.border = border_all
        if ci in (7, 8, 9):
            c.number_format = "$#,##0"
            c.alignment = Alignment(horizontal="right")

    for ci, w in enumerate([26, 32, 14, 16, 16, 14, 20, 18, 20], start=1):
        ws.column_dimensions[get_column_letter(ci)].width = w

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

def generar_solicitud_telas_maquila_pdf(df_bom_sel, resumen_bom, usuario_nombre):
    """Genera la Orden Ejecutiva en PDF de Telas (Bellatela) y Corte/Confección (Distridose)."""
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=letter, leftMargin=0.48*inch, rightMargin=0.48*inch, topMargin=0.42*inch, bottomMargin=0.48*inch)
    styles = getSampleStyleSheet()
    c_slate = colors.HexColor("#1E293B")
    c_red = colors.HexColor("#D90429")
    c_border = colors.HexColor("#CBD5E1")
    c_zebra = colors.HexColor("#F8FAFC")
    st_cell = ParagraphStyle("BC", parent=styles["Normal"], fontName="Helvetica", fontSize=7.8, leading=10)
    st_bold = ParagraphStyle("BB", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=7.8, leading=10)
    st_th = ParagraphStyle("BTh", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=7.8, textColor=colors.white)
    st_sec = ParagraphStyle("BSec", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=9.5, textColor=c_slate, spaceBefore=8, spaceAfter=4)

    iva_pct = int(resumen_bom.get("iva_pct", 19))
    mult_iva = 1.0 + (iva_pct / 100.0)

    story = [
        _pdf_header_sergem(
            "SOLICITUD DE COMPRA DE TELAS Y ORDEN DE CONFECCIÓN",
            f"SERGEM MENSAJERÍA S.A.S. | Fecha: {date.today().strftime('%d/%m/%Y')} | Elaborado por: {usuario_nombre}",
            7.54
        ),
        Spacer(1, 8)
    ]

    # Resumen Proveedores
    story.append(Paragraph("1. RESUMEN DE COMPRA POR PROVEEDOR (BELLATELA + DISTRIDOSE)", st_sec))
    rows_p = [[Paragraph(h, st_th) for h in ["Proveedor", "Concepto", "Neto a Pedir", "Rollos", "Subtotal Sin IVA", f"Total Con IVA ({iva_pct}%)"]]]
    prov_items = [
        ("BELLATELA S.A.S.", "Oxford Camisero Celeste", f"{resumen_bom['ox_neto']:.2f} m", str(resumen_bom["rollos_ox"]), resumen_bom["ox_sub"]),
        ("BELLATELA S.A.S.", "Minimatt Pluss Turqui", f"{resumen_bom['mm_neto']:.2f} m", str(resumen_bom["rollos_mm"]), resumen_bom["mm_sub"]),
        ("DISTRIDOSE S.A.S.", "Maquila Camisa / Blusa", f"{int(resumen_bom['und_cam'])} und", "-", resumen_bom["maq_cam_sub"]),
        ("DISTRIDOSE S.A.S.", "Maquila Pantalón", f"{int(resumen_bom['und_pan'])} und", "-", resumen_bom["maq_pan_sub"]),
    ]
    tot_sub = 0.0
    for pn, conc, net_s, rol_s, sub_v in prov_items:
        tot_sub += sub_v
        rows_p.append([
            Paragraph(limpiar_texto_pdf(pn), st_bold),
            Paragraph(limpiar_texto_pdf(conc), st_cell),
            Paragraph(f"<b>{net_s}</b>", st_bold),
            Paragraph(rol_s, st_cell),
            Paragraph(fmt_cop(sub_v), st_cell),
            Paragraph(f"<b>{fmt_cop(sub_v * mult_iva)}</b>", st_bold),
        ])
    rows_p.append([
        Paragraph("<b>TOTAL PRESUPUESTO LOTE</b>", st_bold), "", "", "",
        Paragraph(f"<b>{fmt_cop(tot_sub)}</b>", st_bold),
        Paragraph(f"<b>{fmt_cop(tot_sub * mult_iva)}</b>", st_bold),
    ])
    t_p = Table(rows_p, colWidths=[1.35*inch, 1.85*inch, 1.00*inch, 0.54*inch, 1.35*inch, 1.45*inch])
    t_p.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), c_red),
        ("ROWBACKGROUNDS", (0, 1), (-1, -2), [colors.white, c_zebra]),
        ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#E2E8F0")),
        ("GRID", (0, 0), (-1, -1), 0.35, c_border),
        ("ALIGN", (2, 0), (3, -1), "CENTER"),
        ("ALIGN", (4, 1), (5, -1), "RIGHT"),
        ("PADDING", (0, 0), (-1, -1), 4),
    ]))
    story.append(t_p)

    # Detalle por talla
    story.append(Spacer(1, 6))
    story.append(Paragraph("2. DETALLE DE CONSUMO DE TELA Y CORTE POR TALLA", st_sec))
    rows_d = [[Paragraph(h, st_th) for h in ["Descripción", "Talla", "Tela", "Tela x Und (m)", "Pedido (Und)", "Tela Total (m)", "Costo Total (Sin IVA)"]]]
    for _, r in df_bom_sel.iterrows():
        rows_d.append([
            Paragraph(limpiar_texto_pdf(r["DESCRIPCION"]), st_bold if r["DESCRIPCION"] == "PROTECTOR DE CAMISA" else st_cell),
            Paragraph(limpiar_texto_pdf(r["TALLA"]), st_cell),
            Paragraph(limpiar_texto_pdf(r["TIPO_TELA"]), st_cell),
            Paragraph(f"{float(r['CANT_TELA_UND']):.2f}", st_cell),
            Paragraph(f"<b>{int(r['PEDIDO_TOTAL'])}</b>", st_bold),
            Paragraph(f"<b>{float(r['TELA_TOTAL']):.2f}</b>", st_bold),
            Paragraph(fmt_cop(r["COSTO_TOTAL_SIN_IVA"]), st_cell),
        ])
    t_d = Table(rows_d, colWidths=[2.05*inch, 0.58*inch, 0.85*inch, 0.95*inch, 0.85*inch, 0.95*inch, 1.31*inch], repeatRows=1)
    t_d.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), c_slate),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, c_zebra]),
        ("GRID", (0, 0), (-1, -1), 0.35, c_border),
        ("ALIGN", (1, 0), (5, -1), "CENTER"),
        ("ALIGN", (6, 1), (6, -1), "RIGHT"),
        ("PADDING", (0, 0), (-1, -1), 3.5),
    ]))
    story.append(t_d)
    story.append(Spacer(1, 28))

    firmas = Table([[
        Paragraph("______________________________<br/><b>Solicitado por</b>", st_cell),
        Paragraph("______________________________<br/><b>Aprobado por Gerencia</b>", st_cell)
    ]], colWidths=[3.77*inch, 3.77*inch])
    firmas.setStyle(TableStyle([("ALIGN", (0, 0), (-1, -1), "CENTER")]))
    story.append(firmas)

    doc.build(story)
    return buf.getvalue()

def generar_solicitud_bellatela_excel(resumen_bom, usuario_nombre):
    """
    Genera la Solicitud de Compra de Telas exclusiva para BELLATELA S.A.S. (.xlsx)
    sin incluir información de maquila ni de Distridose.
    """
    wb = openpyxl.Workbook()
    fill_dark = PatternFill("solid", fgColor="1E293B")
    fill_red = PatternFill("solid", fgColor="D90429")
    fill_sub = PatternFill("solid", fgColor="F1F5F9")
    fill_ox = PatternFill("solid", fgColor="EFF6FF")
    font_title = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    font_th = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    font_bold = Font(name="Calibri", size=10, bold=True, color="0F172A")
    font_norm = Font(name="Calibri", size=10, color="1E293B")
    font_muted = Font(name="Calibri", size=9, italic=True, color="475569")
    thin = Side(border_style="thin", color="CBD5E1")
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)

    iva_rate = float(resumen_bom.get("iva_pct", 19.0)) / 100.0
    p_ox = float(resumen_bom.get("precio_ox", 10084.0))
    p_mm = float(resumen_bom.get("precio_mm", 4202.0))

    ws = wb.active
    ws.title = "Solicitud_Telas_Bellatela"
    ws.merge_cells("A1:I1")
    ws["A1"] = "SERGEM MENSAJERÍA S.A.S. — SOLICITUD DE COMPRA DE TELAS (PROVEEDOR: BELLATELA S.A.S.)"
    ws["A1"].font = font_title
    ws["A1"].fill = fill_dark
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 28

    meta = [
        ("Proveedor:", "BELLATELA S.A.S.  |  NIT: 800138082-1", "Fecha Solicitud:", date.today().strftime("%d/%m/%Y")),
        ("Contacto / Correo:", "Flor María Villabón  |  bellatela.sa@bellatela.com", "Solicitado por:", usuario_nombre),
        ("Cliente / NIT:", "SERGEM MENSAJERÍA S.A.S.  |  NIT: 900561833-1", "Ciudad:", "Cali, Valle del Cauca"),
    ]
    for idx_m, (l1, v1, l2, v2) in enumerate(meta, start=3):
        ws.cell(row=idx_m, column=1, value=l1).font = font_bold
        ws.merge_cells(start_row=idx_m, start_column=2, end_row=idx_m, end_column=5)
        ws.cell(row=idx_m, column=2, value=v1).font = font_norm
        ws.cell(row=idx_m, column=6, value=l2).font = font_bold
        ws.merge_cells(start_row=idx_m, start_column=7, end_row=idx_m, end_column=9)
        ws.cell(row=idx_m, column=7, value=v2).font = font_norm
        for ci in range(1, 10):
            ws.cell(row=idx_m, column=ci).fill = fill_sub
            ws.cell(row=idx_m, column=ci).border = border_all
        ws.row_dimensions[idx_m].height = 20

    headers = [
        "REF. ITEM", "DESCRIPCIÓN TELA", "U.M.", "METROS A SOLICITAR",
        "ROLLOS SUGERIDOS", "PRECIO REF. $/m (Sin IVA)", "SUBTOTAL (Sin IVA)",
        f"IVA ({int(iva_rate*100)}%)", "TOTAL (Con IVA)"
    ]
    for ci, h in enumerate(headers, start=1):
        c = ws.cell(row=7, column=ci, value=h)
        c.font = font_th
        c.fill = fill_red
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border_all
    ws.row_dimensions[7].height = 26

    items_tel = []
    if resumen_bom.get("ox_neto", 0) > 0:
        items_tel.append(("094309", "OXFORD CAMISERO CELESTE", "MTS", float(resumen_bom["ox_neto"]), int(resumen_bom["rollos_ox"]), p_ox))
    if resumen_bom.get("mm_neto", 0) > 0:
        items_tel.append(("087866", "MINIMATT PLUSS TURQUI OSCURO", "MTS", float(resumen_bom["mm_neto"]), int(resumen_bom["rollos_mm"]), p_mm))

    r_cur = 8
    r_ini = r_cur
    for cod, desc, um, mts, rolls, pm in items_tel:
        ws.cell(row=r_cur, column=1, value=cod).font = font_bold
        ws.cell(row=r_cur, column=2, value=desc).font = font_bold
        ws.cell(row=r_cur, column=3, value=um).font = font_norm
        ws.cell(row=r_cur, column=4, value=round(mts, 2)).font = font_bold
        ws.cell(row=r_cur, column=5, value=rolls).font = font_bold
        ws.cell(row=r_cur, column=6, value=round(pm)).font = font_norm
        ws.cell(row=r_cur, column=7, value=f"=ROUND(D{r_cur}*F{r_cur},0)").font = font_norm
        ws.cell(row=r_cur, column=8, value=f"=ROUND(G{r_cur}*{iva_rate},0)").font = font_norm
        ws.cell(row=r_cur, column=9, value=f"=G{r_cur}+H{r_cur}").font = font_bold
        for ci in range(1, 10):
            c = ws.cell(row=r_cur, column=ci)
            c.border = border_all
            c.fill = fill_ox if r_cur % 2 == 0 else PatternFill("solid", fgColor="FFFFFF")
            if ci in (1, 3, 5):
                c.alignment = Alignment(horizontal="center", vertical="center")
            elif ci == 4:
                c.number_format = "0.00"
                c.alignment = Alignment(horizontal="right", vertical="center")
            elif ci in (6, 7, 8, 9):
                c.number_format = "$#,##0"
                c.alignment = Alignment(horizontal="right", vertical="center")
        ws.row_dimensions[r_cur].height = 24
        r_cur += 1

    if r_cur > r_ini:
        ws.cell(row=r_cur, column=1, value="TOTAL SOLICITUD TELAS").font = font_bold
        ws.merge_cells(start_row=r_cur, start_column=1, end_row=r_cur, end_column=3)
        ws.cell(row=r_cur, column=4, value=f"=SUM(D{r_ini}:D{r_cur-1})").font = font_bold
        ws.cell(row=r_cur, column=5, value=f"=SUM(E{r_ini}:E{r_cur-1})").font = font_bold
        ws.cell(row=r_cur, column=7, value=f"=SUM(G{r_ini}:G{r_cur-1})").font = font_bold
        ws.cell(row=r_cur, column=8, value=f"=SUM(H{r_ini}:H{r_cur-1})").font = font_bold
        ws.cell(row=r_cur, column=9, value=f"=SUM(I{r_ini}:I{r_cur-1})").font = font_bold
        for ci in range(1, 10):
            c = ws.cell(row=r_cur, column=ci)
            c.fill = fill_sub
            c.border = border_all
            if ci == 4:
                c.number_format = "0.00"
                c.alignment = Alignment(horizontal="right")
            elif ci == 5:
                c.alignment = Alignment(horizontal="center")
            elif ci in (7, 8, 9):
                c.number_format = "$#,##0"
                c.alignment = Alignment(horizontal="right")
        ws.row_dimensions[r_cur].height = 24

    r_cur += 2
    ws.merge_cells(start_row=r_cur, start_column=1, end_row=r_cur, end_column=9)
    ws.cell(row=r_cur, column=1, value="Nota: Los rollos sugeridos son aproximados según metraje estándar por rollo. Favor confirmar metraje exacto de despacho y factura electrónica a asisgerencia@sergemsas.com.").font = font_muted

    for ci, w in enumerate([14, 34, 8, 20, 17, 22, 19, 16, 20], start=1):
        ws.column_dimensions[get_column_letter(ci)].width = w

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

def generar_solicitud_bellatela_pdf(resumen_bom, usuario_nombre):
    """Genera la Solicitud de Compra de Telas en PDF exclusiva para BELLATELA S.A.S."""
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=letter, leftMargin=0.5*inch, rightMargin=0.5*inch, topMargin=0.45*inch, bottomMargin=0.5*inch)
    styles = getSampleStyleSheet()
    c_slate = colors.HexColor("#1E293B")
    c_red = colors.HexColor("#D90429")
    c_border = colors.HexColor("#CBD5E1")
    c_zebra = colors.HexColor("#F8FAFC")
    st_cell = ParagraphStyle("BLC", parent=styles["Normal"], fontName="Helvetica", fontSize=8.5, leading=11)
    st_bold = ParagraphStyle("BLB", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=8.5, leading=11)
    st_th = ParagraphStyle("BLTh", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=8.2, textColor=colors.white)

    iva_pct = int(resumen_bom.get("iva_pct", 19))
    mult_iva = 1.0 + (iva_pct / 100.0)
    p_ox = float(resumen_bom.get("precio_ox", 10084.0))
    p_mm = float(resumen_bom.get("precio_mm", 4202.0))

    story = [
        _pdf_header_sergem(
            "SOLICITUD DE COMPRA DE TELAS — BELLATELA S.A.S.",
            f"SERGEM MENSAJERÍA S.A.S. (NIT 900561833-1) | Fecha: {date.today().strftime('%d/%m/%Y')} | Solicitado por: {usuario_nombre}",
            7.5
        ),
        Spacer(1, 12)
    ]

    meta_tbl = Table([
        [Paragraph("<b>Proveedor:</b> BELLATELA S.A.S. (NIT 800138082-1)", st_cell),
         Paragraph("<b>Contacto:</b> Flor María Villabón · Tel: 602-4866876", st_cell)],
        [Paragraph("<b>Correo Proveedor:</b> bellatela.sa@bellatela.com", st_cell),
         Paragraph("<b>Facturar a:</b> SERGEM MENSAJERÍA S.A.S. · asisgerencia@sergemsas.com", st_cell)]
    ], colWidths=[3.75*inch, 3.75*inch])
    meta_tbl.setStyle(TableStyle([
        ("BOX", (0, 0), (-1, -1), 0.5, c_border),
        ("INNERGRID", (0, 0), (-1, -1), 0.35, c_border),
        ("BACKGROUND", (0, 0), (-1, -1), c_zebra),
        ("PADDING", (0, 0), (-1, -1), 6),
    ]))
    story.append(meta_tbl)
    story.append(Spacer(1, 14))

    rows = [[Paragraph(h, st_th) for h in ["Ref.", "Descripción Tela", "Metros", "Rollos Est.", "Ref. $/m Sin IVA", "Subtotal Sin IVA", f"Total Con IVA ({iva_pct}%)"]]]
    tot_m = 0.0
    tot_r = 0
    tot_sub = 0.0
    if resumen_bom.get("ox_neto", 0) > 0:
        m = float(resumen_bom["ox_neto"])
        r = int(resumen_bom["rollos_ox"])
        sub = float(resumen_bom["ox_sub"])
        tot_m += m; tot_r += r; tot_sub += sub
        rows.append([
            Paragraph("<b>094309</b>", st_bold), Paragraph("<b>OXFORD CAMISERO CELESTE</b>", st_bold),
            Paragraph(f"<b>{m:.2f} m</b>", st_bold), Paragraph(str(r), st_cell),
            Paragraph(fmt_cop(p_ox), st_cell), Paragraph(fmt_cop(sub), st_cell),
            Paragraph(f"<b>{fmt_cop(sub * mult_iva)}</b>", st_bold)
        ])
    if resumen_bom.get("mm_neto", 0) > 0:
        m = float(resumen_bom["mm_neto"])
        r = int(resumen_bom["rollos_mm"])
        sub = float(resumen_bom["mm_sub"])
        tot_m += m; tot_r += r; tot_sub += sub
        rows.append([
            Paragraph("<b>087866</b>", st_bold), Paragraph("<b>MINIMATT PLUSS TURQUI OSCURO</b>", st_bold),
            Paragraph(f"<b>{m:.2f} m</b>", st_bold), Paragraph(str(r), st_cell),
            Paragraph(fmt_cop(p_mm), st_cell), Paragraph(fmt_cop(sub), st_cell),
            Paragraph(f"<b>{fmt_cop(sub * mult_iva)}</b>", st_bold)
        ])
    rows.append([
        Paragraph("<b>TOTAL SOLICITUD</b>", st_bold), "",
        Paragraph(f"<b>{tot_m:.2f} m</b>", st_bold), Paragraph(f"<b>{tot_r}</b>", st_bold), "",
        Paragraph(f"<b>{fmt_cop(tot_sub)}</b>", st_bold),
        Paragraph(f"<b>{fmt_cop(tot_sub * mult_iva)}</b>", st_bold)
    ])

    t = Table(rows, colWidths=[0.65*inch, 2.05*inch, 0.85*inch, 0.65*inch, 1.00*inch, 1.10*inch, 1.20*inch])
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), c_red),
        ("ROWBACKGROUNDS", (0, 1), (-1, -2), [colors.white, c_zebra]),
        ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#E2E8F0")),
        ("GRID", (0, 0), (-1, -1), 0.4, c_border),
        ("ALIGN", (0, 0), (0, -1), "CENTER"),
        ("ALIGN", (2, 0), (3, -1), "CENTER"),
        ("ALIGN", (4, 1), (6, -1), "RIGHT"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("PADDING", (0, 0), (-1, -1), 6),
    ]))
    story.append(t)
    story.append(Spacer(1, 14))
    story.append(Paragraph(
        "<b>Observaciones de entrega:</b> Favor confirmar metraje exacto por rollo disponible y coordinar entrega con SERGEM Mensajería S.A.S. (Cali). "
        "Valores unitarios de referencia basados en última factura F115973.",
        st_cell
    ))
    story.append(Spacer(1, 42))

    firmas = Table([[
        Paragraph("______________________________<br/><b>Solicitado por</b>", st_cell),
        Paragraph("______________________________<br/><b>Aprobado por Gerencia</b>", st_cell)
    ]], colWidths=[3.75*inch, 3.75*inch])
    firmas.setStyle(TableStyle([("ALIGN", (0, 0), (-1, -1), "CENTER")]))
    story.append(firmas)
    doc.build(story)
    return buf.getvalue()

def generar_orden_distridose_excel(df_bom_sel, resumen_bom, usuario_nombre):
    """
    Genera la Orden de Corte y Confección (Maquila) exclusiva para DISTRIDOSE S.A.S. (.xlsx):
    Incluye tallas, unidades, consumo de tela suministrada por SERGEM y tarifas de maquila.
    NO revela precios de compra de tela de Bellatela.
    """
    wb = openpyxl.Workbook()
    fill_dark = PatternFill("solid", fgColor="1E293B")
    fill_red = PatternFill("solid", fgColor="D90429")
    fill_ox = PatternFill("solid", fgColor="FEF3C7")
    fill_dama = PatternFill("solid", fgColor="E0F2FE")
    fill_mm = PatternFill("solid", fgColor="F1F5F9")
    fill_sub = PatternFill("solid", fgColor="E2E8F0")

    font_title = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    font_th = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    font_bold = Font(name="Calibri", size=10, bold=True, color="0F172A")
    font_norm = Font(name="Calibri", size=10, color="1E293B")
    font_muted = Font(name="Calibri", size=9, italic=True, color="475569")
    thin = Side(border_style="thin", color="CBD5E1")
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)

    iva_rate = float(resumen_bom.get("iva_pct", 19.0)) / 100.0
    c_maq_cam = float(resumen_bom.get("maquila_cam", 15000.0))
    c_maq_pan = float(resumen_bom.get("maquila_pan", 15500.0))

    ws = wb.active
    ws.title = "Orden_Confeccion_Distridose"
    ws.merge_cells("A1:I1")
    ws["A1"] = "SERGEM MENSAJERÍA S.A.S. — ORDEN DE CORTE Y CONFECCIÓN / MAQUILA (PROVEEDOR: DISTRIDOSE S.A.S.)"
    ws["A1"].font = font_title
    ws["A1"].fill = fill_dark
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 28

    meta = [
        ("Taller / Proveedor:", "DISTRIDOSE S.A.S.  |  NIT: 900.606.587-8", "Fecha Orden:", date.today().strftime("%d/%m/%Y")),
        ("Contacto / Correo:", "Jesús Arbey Celis  |  contabilidad@distridose.com", "Solicitado por:", usuario_nombre),
        ("Modalidad:", "Corte y Confección (Tela suministrada por SERGEM S.A.S.)", "Plazo Entrega:", "30 días calendario"),
    ]
    for idx_m, (l1, v1, l2, v2) in enumerate(meta, start=3):
        ws.cell(row=idx_m, column=1, value=l1).font = font_bold
        ws.merge_cells(start_row=idx_m, start_column=2, end_row=idx_m, end_column=5)
        ws.cell(row=idx_m, column=2, value=v1).font = font_norm
        ws.cell(row=idx_m, column=6, value=l2).font = font_bold
        ws.merge_cells(start_row=idx_m, start_column=7, end_row=idx_m, end_column=9)
        ws.cell(row=idx_m, column=7, value=v2).font = font_norm
        for ci in range(1, 10):
            ws.cell(row=idx_m, column=ci).fill = fill_mm
            ws.cell(row=idx_m, column=ci).border = border_all
        ws.row_dimensions[idx_m].height = 20

    headers = [
        "DESCRIPCIÓN PRENDA", "TALLA", "TELA ASIGNADA", "CONSUMO X UND (m)",
        "CANTIDAD (UND)", "TELA TOTAL (m)", "TARIFA MAQUILA (Sin IVA)",
        "SUBTOTAL MAQUILA (Sin IVA)", f"TOTAL CON IVA ({int(iva_rate*100)}%)"
    ]
    for ci, h in enumerate(headers, start=1):
        c = ws.cell(row=7, column=ci, value=h)
        c.font = font_th
        c.fill = fill_dark
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border_all
    ws.row_dimensions[7].height = 26
    ws.freeze_panes = "A8"

    r_cur = 8
    r_ini = r_cur
    for _, row in df_bom_sel.iterrows():
        desc = str(row["DESCRIPCION"])
        talla = str(row["TALLA"])
        tela_t = str(row["TIPO_TELA"])
        mts_u = float(row["CANT_TELA_UND"])
        qty = int(row["PEDIDO_TOTAL"])
        es_prot = (desc == "PROTECTOR DE CAMISA")
        tarifa_m = 0.0 if es_prot else (c_maq_cam if str(row["TIPO_MAQUILA"]) == "CAMISA" else c_maq_pan)

        ws.cell(row=r_cur, column=1, value=desc).font = font_bold if es_prot else font_norm
        ws.cell(row=r_cur, column=2, value=talla).font = font_bold
        ws.cell(row=r_cur, column=3, value=tela_t).font = font_norm
        ws.cell(row=r_cur, column=4, value=mts_u).font = font_norm
        ws.cell(row=r_cur, column=5, value=qty).font = font_bold
        ws.cell(row=r_cur, column=6, value=f"=ROUND(D{r_cur}*E{r_cur},2)").font = font_bold
        ws.cell(row=r_cur, column=7, value=tarifa_m).font = font_norm
        ws.cell(row=r_cur, column=8, value=f"=ROUND(E{r_cur}*G{r_cur},0)").font = font_norm
        ws.cell(row=r_cur, column=9, value=f"=ROUND(H{r_cur}*{1.0 + iva_rate},0)").font = font_bold

        rfill = fill_sub if es_prot else (fill_dama if "DAMA" in desc else (fill_ox if tela_t == "OXFORD" else fill_mm))
        for ci in range(1, 10):
            c = ws.cell(row=r_cur, column=ci)
            c.border = border_all
            c.fill = rfill
            if ci in (2, 3, 5):
                c.alignment = Alignment(horizontal="center", vertical="center")
            elif ci in (4, 6):
                c.number_format = "0.00"
                c.alignment = Alignment(horizontal="right", vertical="center")
            elif ci in (7, 8, 9):
                c.number_format = "$#,##0"
                c.alignment = Alignment(horizontal="right", vertical="center")
        ws.row_dimensions[r_cur].height = 20
        r_cur += 1

    r_fin = r_cur - 1
    if r_fin >= r_ini:
        ws.cell(row=r_cur, column=1, value="TOTAL ORDEN DE CONFECCIÓN").font = font_bold
        ws.cell(row=r_cur, column=5, value=f'=SUMIF(A{r_ini}:A{r_fin},"<>PROTECTOR DE CAMISA",E{r_ini}:E{r_fin})').font = font_bold
        ws.cell(row=r_cur, column=6, value=f"=SUM(F{r_ini}:F{r_fin})").font = font_bold
        ws.cell(row=r_cur, column=8, value=f"=SUM(H{r_ini}:H{r_fin})").font = font_bold
        ws.cell(row=r_cur, column=9, value=f"=SUM(I{r_ini}:I{r_fin})").font = font_bold
        for ci in range(1, 10):
            c = ws.cell(row=r_cur, column=ci)
            c.fill = fill_sub
            c.border = border_all
            if ci == 5:
                c.number_format = "#,##0"
                c.alignment = Alignment(horizontal="center")
            elif ci == 6:
                c.number_format = "0.00"
                c.alignment = Alignment(horizontal="right")
            elif ci in (8, 9):
                c.number_format = "$#,##0"
                c.alignment = Alignment(horizontal="right")

    # Bloque de Control Físico de Tela Suministrada por SERGEM (sin precios de tela)
    r_cur += 2
    ws.merge_cells(start_row=r_cur, start_column=1, end_row=r_cur, end_column=6)
    ws.cell(row=r_cur, column=1, value="CONTROL DE TELA SUMINISTRADA POR SERGEM PARA ESTE CORTE (METROS)").font = font_th
    ws.cell(row=r_cur, column=1).fill = fill_red
    ws.cell(row=r_cur, column=1).alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[r_cur].height = 24
    r_cur += 1

    for ci, h in enumerate(["Tipo de Tela", "Consumo Requerido (m)", "Saldo Previo en Taller (m)", "Tela Nueva Enviada (m)", "Rollos Aprox.", "Observación"], start=1):
        c = ws.cell(row=r_cur, column=ci, value=h)
        c.font = font_th
        c.fill = fill_dark
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border_all
    r_cur += 1

    telas_fisicas = []
    if resumen_bom.get("ox_bruto", 0) > 0:
        telas_fisicas.append(("OXFORD CAMISERO CELESTE", resumen_bom["ox_bruto"], resumen_bom["saldo_ox"], resumen_bom["ox_neto"], resumen_bom["rollos_ox"], "Incluye protector de camisa"))
    if resumen_bom.get("mm_bruto", 0) > 0:
        telas_fisicas.append(("MINIMATT PLUSS TURQUI OSCURO", resumen_bom["mm_bruto"], resumen_bom["saldo_mm"], resumen_bom["mm_neto"], resumen_bom["rollos_mm"], "Pantalón operativo"))

    for tn, br, sal, net, rol, obs_t in telas_fisicas:
        ws.cell(row=r_cur, column=1, value=tn).font = font_bold
        ws.cell(row=r_cur, column=2, value=round(br, 2)).font = font_norm
        ws.cell(row=r_cur, column=3, value=round(sal, 2)).font = font_norm
        ws.cell(row=r_cur, column=4, value=round(net, 2)).font = font_bold
        ws.cell(row=r_cur, column=5, value=rol).font = font_bold
        ws.cell(row=r_cur, column=6, value=obs_t).font = font_norm
        for ci in range(1, 7):
            c = ws.cell(row=r_cur, column=ci)
            c.border = border_all
            if ci in (2, 3, 4):
                c.number_format = "0.00"
                c.alignment = Alignment(horizontal="right")
            elif ci == 5:
                c.alignment = Alignment(horizontal="center")
        r_cur += 1

    for ci, w in enumerate([26, 12, 16, 18, 16, 18, 22, 24, 22], start=1):
        ws.column_dimensions[get_column_letter(ci)].width = w

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

def generar_orden_distridose_pdf(df_bom_sel, resumen_bom, usuario_nombre):
    """Genera la Orden de Corte y Confección (Maquila) en PDF exclusiva para DISTRIDOSE S.A.S."""
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=letter, leftMargin=0.48*inch, rightMargin=0.48*inch, topMargin=0.42*inch, bottomMargin=0.48*inch)
    styles = getSampleStyleSheet()
    c_slate = colors.HexColor("#1E293B")
    c_red = colors.HexColor("#D90429")
    c_border = colors.HexColor("#CBD5E1")
    c_zebra = colors.HexColor("#F8FAFC")
    st_cell = ParagraphStyle("DSC", parent=styles["Normal"], fontName="Helvetica", fontSize=7.8, leading=10)
    st_bold = ParagraphStyle("DSB", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=7.8, leading=10)
    st_th = ParagraphStyle("DSTh", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=7.8, textColor=colors.white)
    st_sec = ParagraphStyle("DSSec", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=9.2, textColor=c_slate, spaceBefore=8, spaceAfter=4)

    iva_pct = int(resumen_bom.get("iva_pct", 19))
    mult_iva = 1.0 + (iva_pct / 100.0)
    c_maq_cam = float(resumen_bom.get("maquila_cam", 15000.0))
    c_maq_pan = float(resumen_bom.get("maquila_pan", 15500.0))

    story = [
        _pdf_header_sergem(
            "ORDEN DE CORTE Y CONFECCIÓN (MAQUILA) — DISTRIDOSE S.A.S.",
            f"SERGEM MENSAJERÍA S.A.S. (NIT 900561833-1) | Fecha: {date.today().strftime('%d/%m/%Y')} | Solicitado por: {usuario_nombre}",
            7.54
        ),
        Spacer(1, 8)
    ]

    meta_tbl = Table([
        [Paragraph("<b>Taller / Proveedor:</b> DISTRIDOSE S.A.S. (NIT 900.606.587-8)", st_cell),
         Paragraph("<b>Contacto:</b> Jesús Arbey Celis · contabilidad@distridose.com", st_cell)],
        [Paragraph("<b>Modalidad:</b> Corte y Confección con tela suministrada por SERGEM", st_cell),
         Paragraph("<b>Entrega esperada:</b> 30 días · Facturar a: asisgerencia@sergemsas.com", st_cell)]
    ], colWidths=[3.77*inch, 3.77*inch])
    meta_tbl.setStyle(TableStyle([
        ("BOX", (0, 0), (-1, -1), 0.5, c_border),
        ("INNERGRID", (0, 0), (-1, -1), 0.35, c_border),
        ("BACKGROUND", (0, 0), (-1, -1), c_zebra),
        ("PADDING", (0, 0), (-1, -1), 5),
    ]))
    story.append(meta_tbl)

    # 1. Detalle de Corte y Confección por Talla (sin precios de Bellatela)
    story.append(Paragraph("1. DETALLE DE PRENDAS A CONFECCIONAR POR TALLA", st_sec))
    rows_d = [[Paragraph(h, st_th) for h in ["Descripción", "Talla", "Tela", "m/Und", "Cant.", "Tela (m)", "Maquila Unit.", "Subtotal Maquila"]]]
    tot_und = 0
    tot_mts = 0.0
    tot_maq = 0.0
    for _, r in df_bom_sel.iterrows():
        es_prot = (str(r["DESCRIPCION"]) == "PROTECTOR DE CAMISA")
        q = int(r["PEDIDO_TOTAL"])
        m_tot = float(r["TELA_TOTAL"])
        tarifa = 0.0 if es_prot else (c_maq_cam if str(r["TIPO_MAQUILA"]) == "CAMISA" else c_maq_pan)
        sub_m = q * tarifa
        if not es_prot:
            tot_und += q
        tot_mts += m_tot
        tot_maq += sub_m
        rows_d.append([
            Paragraph(limpiar_texto_pdf(r["DESCRIPCION"]), st_bold if es_prot else st_cell),
            Paragraph(limpiar_texto_pdf(r["TALLA"]), st_bold),
            Paragraph(limpiar_texto_pdf(r["TIPO_TELA"]), st_cell),
            Paragraph(f"{float(r['CANT_TELA_UND']):.2f}", st_cell),
            Paragraph(f"<b>{q}</b>", st_bold),
            Paragraph(f"{m_tot:.2f}", st_cell),
            Paragraph(fmt_cop(tarifa) if tarifa > 0 else "Incluido", st_cell),
            Paragraph(fmt_cop(sub_m) if sub_m > 0 else "$0", st_bold if sub_m > 0 else st_cell),
        ])
    rows_d.append([
        Paragraph("<b>TOTAL MAQUILA (SIN IVA)</b>", st_bold), "", "", "",
        Paragraph(f"<b>{tot_und}</b>", st_bold), Paragraph(f"<b>{tot_mts:.2f}</b>", st_bold), "",
        Paragraph(f"<b>{fmt_cop(tot_maq)}</b>", st_bold)
    ])
    rows_d.append([
        Paragraph(f"<b>TOTAL MAQUILA CON IVA ({iva_pct}%)</b>", st_bold), "", "", "", "", "", "",
        Paragraph(f"<b>{fmt_cop(tot_maq * mult_iva)}</b>", st_bold)
    ])

    t_d = Table(rows_d, colWidths=[1.85*inch, 0.52*inch, 0.78*inch, 0.55*inch, 0.58*inch, 0.72*inch, 1.10*inch, 1.44*inch], repeatRows=1)
    t_d.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), c_slate),
        ("ROWBACKGROUNDS", (0, 1), (-1, -3), [colors.white, c_zebra]),
        ("BACKGROUND", (0, -2), (-1, -2), colors.HexColor("#E2E8F0")),
        ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#FFF1F2")),
        ("GRID", (0, 0), (-1, -1), 0.35, c_border),
        ("ALIGN", (1, 0), (5, -1), "CENTER"),
        ("ALIGN", (6, 1), (7, -1), "RIGHT"),
        ("PADDING", (0, 0), (-1, -1), 3.5),
    ]))
    story.append(t_d)

    # 2. Resumen Físico de Tela Suministrada (solo metros)
    story.append(Spacer(1, 6))
    story.append(Paragraph("2. RESUMEN DE TELA SUMINISTRADA POR SERGEM PARA EL CORTE", st_sec))
    rows_t = [[Paragraph(h, st_th) for h in ["Tipo de Tela", "Consumo Requerido", "Saldo en Taller", "Tela Nueva a Enviar", "Rollos Aprox."]]]
    if resumen_bom.get("ox_bruto", 0) > 0:
        rows_t.append([
            Paragraph("<b>OXFORD CAMISERO CELESTE</b>", st_bold),
            Paragraph(f"{resumen_bom['ox_bruto']:.2f} m", st_cell),
            Paragraph(f"{resumen_bom['saldo_ox']:.2f} m", st_cell),
            Paragraph(f"<b>{resumen_bom['ox_neto']:.2f} m</b>", st_bold),
            Paragraph(str(resumen_bom["rollos_ox"]), st_cell),
        ])
    if resumen_bom.get("mm_bruto", 0) > 0:
        rows_t.append([
            Paragraph("<b>MINIMATT PLUSS TURQUI OSCURO</b>", st_bold),
            Paragraph(f"{resumen_bom['mm_bruto']:.2f} m", st_cell),
            Paragraph(f"{resumen_bom['saldo_mm']:.2f} m", st_cell),
            Paragraph(f"<b>{resumen_bom['mm_neto']:.2f} m</b>", st_bold),
            Paragraph(str(resumen_bom["rollos_mm"]), st_cell),
        ])
    t_t = Table(rows_t, colWidths=[2.64*inch, 1.30*inch, 1.20*inch, 1.40*inch, 1.00*inch])
    t_t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), c_red),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, c_zebra]),
        ("GRID", (0, 0), (-1, -1), 0.35, c_border),
        ("ALIGN", (1, 0), (4, -1), "CENTER"),
        ("PADDING", (0, 0), (-1, -1), 4),
    ]))
    story.append(t_t)
    story.append(Spacer(1, 28))

    firmas = Table([[
        Paragraph("______________________________<br/><b>Autorizado por SERGEM S.A.S.</b>", st_cell),
        Paragraph("______________________________<br/><b>Recibido Taller (Distridose S.A.S.)</b>", st_cell)
    ]], colWidths=[3.77*inch, 3.77*inch])
    firmas.setStyle(TableStyle([("ALIGN", (0, 0), (-1, -1), "CENTER")]))
    story.append(firmas)
    doc.build(story)
    return buf.getvalue()

def _hoy_str_py():
    return date.today().strftime("%Y-%m-%d")

# ==============================================================================
# CARGA DE DATOS Y GESTIÓN DE SESIÓN
# ==============================================================================
try:
    DB = cargar_datos_inventario()
except Exception as e:
    st.error(f"❌ No se pudo conectar con Google Sheets (Apps Script): {e}")
    st.info("Verifica en Streamlit Secrets que `APPS_SCRIPT_INV_URL` apunte a la URL de la aplicación web desplegada.")
    st.stop()

df_sku = DB["skus"]
df_kar = DB["kardex"]
df_act = DB["actas"]
df_com = DB["compras"]
df_dev = DB["devoluciones"]
df_req = DB["requisiciones"]
df_cus = DB["custodia"]
df_bod = DB["bodegas"]
df_prv = DB["proveedores"]
df_usr = DB["usuarios"]
df_par = DB["parametros"]
df_his = DB["historial"]

PARAMS = {}
if not df_par.empty and "CLAVE" in df_par.columns:
    PARAMS = dict(zip(df_par["CLAVE"].astype(str), df_par["VALOR"].astype(str)))

usuarios_activos = {}
if not df_usr.empty and "USUARIO" in df_usr.columns:
    u_act = df_usr[df_usr["ACTIVO"].astype(str).str.upper().isin(["SI", "SÍ", "TRUE", "1"])]
    for _, r in u_act.iterrows():
        uk = str(r["USUARIO"]).strip().lower()
        usuarios_activos[uk] = {
            "usuario": str(r["USUARIO"]).strip(),
            "nombre": str(r["NOMBRE"]).strip(),
            "rol": str(r["ROL"]).strip(),
            "pin": str(r["PIN"]).strip(),
            "sede": str(r.get("SEDE_ASIGNADA", "Nacional")).strip()
        }
if not usuarios_activos:
    usuarios_activos = {"admin": {"usuario": "admin", "nombre": "Administrador SERGEM", "rol": "Administrador", "pin": "9999", "sede": "Nacional"}}

# Inicializar variables de estado
defaults_ss = {
    "inv_user": None,
    "kpi_filtro": "TODOS",
    "carrito_entrega": [],
    "ultima_acta_docx": None,
    "cola_actas_sesion": [],
    "ultimo_aviso_entrega": None,
    "carrito_compra": [],
    "carrito_dev_ok": [],
    "carrito_dev_falt": [],
    "ultimo_paz_salvo_pdf": None,
    "ultima_dev_docx": None,
    "prefill_colab": {},
    "ent_form_nonce": 0,
    "com_form_nonce": 0,
    "ultimo_aviso_compra": None,
    "dev_form_nonce": 0,
    "ultimo_aviso_dev": None,
    "dev_prefill": {},
    "bom_cantidades": {},
    "bom_editor_nonce": 0,
    "ocr_ultimo_resumen": None,
    "bel_stage2_data": None,
    "bel_stage2_nonce": 0,
    "ultimo_aviso_tela_s2": None,
    "cf_form_nonce": 0,
    "ultimo_aviso_cf": None,
    "cf_borrador_guardado": None,
    "cf_confirmar_envio": False
}
for k, v in defaults_ss.items():
    if k not in st.session_state:
        st.session_state[k] = v

if st.session_state.inv_user is None and "session" in st.query_params:
    u_rec = validar_token_sesion(st.query_params["session"], usuarios_activos)
    if u_rec:
        st.session_state.inv_user = u_rec

# ==============================================================================
# PANTALLA DE LOGIN CORPORATIVO
# ==============================================================================
if st.session_state.inv_user is None:
    _, col_c, _ = st.columns([1, 1.15, 1])
    with col_c:
        st.write("")
        st.write("")
        if LOGO_PATH:
            _, c_l, _ = st.columns([1, 2, 1])
            with c_l:
                st.image(LOGO_PATH, use_container_width=True)
        st.markdown("""
        <div style="text-align:center; margin-bottom:16px;">
            <h3 style="margin:0; color:#0F172A;">Control de Inventario de Dotación</h3>
            <p style="color:#64748B; font-size:0.9rem;">SERGEM Mensajería S.A.S. · Acceso Corporativo</p>
        </div>
        """, unsafe_allow_html=True)
        with st.form("login_inv_form"):
            u_in = st.text_input("Usuario", placeholder="Ej: juan.camilo / don.jose / admin").strip().lower()
            p_in = st.text_input("PIN / Contraseña", type="password", placeholder="••••")
            if st.form_submit_button("Ingresar al Sistema", type="primary", use_container_width=True):
                if u_in in usuarios_activos and str(p_in).strip() == str(usuarios_activos[u_in]["pin"]).strip():
                    st.session_state.inv_user = usuarios_activos[u_in]
                    st.query_params["session"] = generar_token_sesion(u_in, usuarios_activos[u_in]["pin"])
                    st.rerun()
                else:
                    st.error("❌ Usuario o PIN incorrectos, o cuenta inactiva.")
        st.stop()

# ==============================================================================
# BARRA LATERAL Y CABECERA INSTITUCIONAL
# ==============================================================================
user = st.session_state.inv_user
rol = user["rol"]
permisos = obtener_permisos_rol(rol)

with st.sidebar:
    if LOGO_PATH:
        st.image(LOGO_PATH, use_container_width=True)
    st.divider()
    st.markdown(f"""
    <div style="background:#F8FAFC; padding:12px; border-radius:8px; border:1px solid #E2E8F0; margin-bottom:12px;">
        <div style="font-size:0.72rem; color:#64748B; font-weight:700; text-transform:uppercase;">Sesión Activa</div>
        <div style="font-size:1.02rem; font-weight:700; color:#0F172A; margin-top:2px;">{user['nombre']}</div>
        <div style="display:inline-block; background:#FEE2E2; color:#D90429; font-size:0.76rem; font-weight:700; padding:2px 8px; border-radius:12px; margin-top:6px;">
            {user['rol']}
        </div>
        <div style="font-size:0.74rem; color:#64748B; margin-top:6px;">Sede: <b>{user['sede']}</b></div>
    </div>
    """, unsafe_allow_html=True)

    if st.button("🔄 Sincronizar Base de Datos", use_container_width=True):
        with st.spinner("⏳ Actualizando saldos desde Google Sheets..."):
            limpiar_cache()
        st.rerun()
    if st.button("🚪 Cerrar Sesión", use_container_width=True):
        for k in list(st.session_state.keys()):
            del st.session_state[k]
        if "session" in st.query_params:
            del st.query_params["session"]
        st.rerun()

    st.divider()
    st.caption("🚦 **Semáforo de Stock (ROP):**")
    st.caption("🔴 Agotado (Stock = 0)")
    st.caption("🟠 Pedir Ya (<= Punto Reorden)")
    st.caption("🟡 Stock Bajo (Cerca de ROP)")
    st.caption("🟢 Óptimo")
    st.caption("🔵 Excedente / Baja Rotación")

col_hl, col_ht = st.columns([1.15, 4.85])
with col_hl:
    if LOGO_PATH:
        st.image(LOGO_PATH, use_container_width=True)
with col_ht:
    st.markdown(f"""
    <div class="sergem-header">
        <h1>Sistema de Control de Inventario de Dotación</h1>
        <p>Bienvenido(a), <b>{user['nombre']}</b> · Perfil: <b>{rol}</b> · Periodo activo: <b>{PARAMS.get('PERIODO_DOTACION_ACTUAL', 'III PERIODO DOTACIÓN 2026')}</b></p>
    </div>
    """, unsafe_allow_html=True)

# ==============================================================================
# INDICADORES SUPERIORES CLICABLES (KPIs)
# ==============================================================================
val_total_inv = float(df_sku["VALOR_STOCK_NUEVO"].sum()) if not df_sku.empty else 0
und_nuevas = int(df_sku["STOCK_NUEVO"].sum()) if not df_sku.empty else 0
und_recup = int(df_sku["STOCK_RECUPERADO"].sum()) if not df_sku.empty else 0
und_cuar = int(df_sku["STOCK_CUARENTENA"].sum()) if not df_sku.empty else 0
und_cust = int(df_sku["STOCK_EN_CUSTODIA"].sum()) if not df_sku.empty else 0
n_criticos = int(len(df_sku[df_sku["ORDEN_SEM"] <= 2])) if not df_sku.empty else 0
n_huesos = int(len(df_sku[df_sku["ORDEN_SEM"] == 5])) if not df_sku.empty else 0
req_pend = int(len(df_req[df_req["ESTADO"] == "PENDIENTE APROBACION"])) if (not df_req.empty and "ESTADO" in df_req.columns) else 0

k1, k2, k3, k4 = st.columns(4)
f_act = st.session_state.kpi_filtro

with k1:
    cls = "active-kpi" if f_act == "TODOS" else ""
    st.markdown(f"""<div class="kpi-card emerald {cls}"><div class="kpi-title">💰 Valorización Stock Nuevo</div><div class="kpi-value">{fmt_cop(val_total_inv)}</div><div class="kpi-sub">{und_nuevas:,} und nuevas · {und_recup:,} recuperadas</div></div>""", unsafe_allow_html=True)
    if st.button("🔄 Ver Todo el Inventario", key="kpi_all", use_container_width=True):
        st.session_state.kpi_filtro = "TODOS"
        st.rerun()

with k2:
    cls = "active-kpi" if f_act == "CRITICOS" else ""
    st.markdown(f"""<div class="kpi-card {cls}"><div class="kpi-title">🚨 Alertas de Reorden (ROP)</div><div class="kpi-value">{n_criticos}</div><div class="kpi-sub">SKUs agotados o en punto de pedido</div></div>""", unsafe_allow_html=True)
    if st.button("🔎 Filtrar Críticos / ROP", key="kpi_crit", use_container_width=True):
        st.session_state.kpi_filtro = "CRITICOS"
        st.rerun()

with k3:
    cls = "active-kpi" if f_act == "TRANSITO" else ""
    st.markdown(f"""<div class="kpi-card amber {cls}"><div class="kpi-title">🧥 Cuarentena y Custodia</div><div class="kpi-value">{und_cuar + und_cust}</div><div class="kpi-sub">{und_cuar} en lavandería · {und_cust} en custodia</div></div>""", unsafe_allow_html=True)
    if st.button("🔎 Ver Cuarentena / Custodia", key="kpi_tran", use_container_width=True):
        st.session_state.kpi_filtro = "TRANSITO"
        st.rerun()

with k4:
    cls = "active-kpi" if f_act == "HUESOS" else ""
    st.markdown(f"""<div class="kpi-card blue {cls}"><div class="kpi-title">🧊 Excedentes / Req. Pendientes</div><div class="kpi-value">{n_huesos} <span style="font-size:0.9rem;color:#64748B;">/ {req_pend} req</span></div><div class="kpi-sub">Tallas sobrestockeadas · Req. por aprobar</div></div>""", unsafe_allow_html=True)
    if st.button("🔎 Filtrar Excedentes", key="kpi_hue", use_container_width=True):
        st.session_state.kpi_filtro = "HUESOS"
        st.rerun()

st.markdown(f"""
<div class="stock-bar">
    <div style="font-size:0.8rem; font-weight:700; color:#475569; text-transform:uppercase;">📦 Resumen Físico Global:</div>
    <div style="display:flex; flex-wrap:wrap; gap:8px;">
        <div class="stock-chip">Nuevas <span class="stock-badge emerald">{und_nuevas:,}</span></div>
        <div class="stock-chip">Recuperadas Aptas <span class="stock-badge dark">{und_recup:,}</span></div>
        <div class="stock-chip">Cuarentena <span class="stock-badge amber">{und_cuar:,}</span></div>
        <div class="stock-chip">En Custodia/Sedes <span class="stock-badge">{und_cust:,}</span></div>
        <div class="stock-chip">Actas Emitidas <span class="stock-badge dark">{len(df_act):,}</span></div>
    </div>
</div>
""", unsafe_allow_html=True)

# Notificación para roles Administrador y Gerencia ante conteos físicos pendientes de aprobación
_es_admin_o_ger = ("aprobar_req" in permisos)
_conteos_pend_global = []
if _es_admin_o_ger and PARAMS:
    for _pk, _pv in PARAMS.items():
        if str(_pk).startswith("CONTEO_PEND_") and str(_pv).startswith("PENDIENTE|"):
            _partes = str(_pv).split("|")
            _conteos_pend_global.append({
                "clave": str(_pk),
                "id_conteo": _partes[1] if len(_partes) > 1 else str(_pk),
                "fecha": _partes[2] if len(_partes) > 2 else "",
                "actor": _partes[3] if len(_partes) > 3 else "",
                "n_skus": _partes[4] if len(_partes) > 4 else "0",
                "resumen": _partes[5] if len(_partes) > 5 else ""
            })

if _es_admin_o_ger and _conteos_pend_global:
    _lista_txt = ", ".join([f"**{c['id_conteo']}** ({c['actor']}, {c['n_skus']} SKU(s))" for c in _conteos_pend_global])
    st.warning(
        f"🔔 **Notificación de Aprobación Pendiente (Administrador / Gerencia):** Hay **{_lista_txt}** "
        "esperando revisión en **📜 Kardex, Costos y Conteo → 📋 Conteo Físico (Auditoría)**."
    )

# ==============================================================================
# PESTAÑA 1: TABLERO GERENCIAL Y EXISTENCIAS
# ==============================================================================
def render_tab_tablero():
    st.subheader("📊 Tablero General de Existencias, Valorización y Punto de Reorden")
    if df_sku.empty:
        st.warning("La hoja Maestra_SKU está vacía. Ejecuta `inicializarSistemaDotacion()` en Apps Script.")
        return

    c1, c2, c3, c4 = st.columns(4)
    f_cat = c1.multiselect("Categoría", sorted(df_sku["CATEGORIA"].astype(str).unique()), key="tb_cat")
    f_gen = c2.multiselect("Género", sorted(df_sku["GENERO"].astype(str).unique()), key="tb_gen")
    f_sem = c3.multiselect("Semáforo Stock", sorted(df_sku["ESTADO_STOCK"].astype(str).unique()), key="tb_sem")
    f_txt = c4.text_input("Buscar SKU, prenda o talla", placeholder="Ej: CAM-H, BOTAS, 40...", key="tb_txt")

    df_v = df_sku.copy()
    if f_cat:
        df_v = df_v[df_v["CATEGORIA"].isin(f_cat)]
    if f_gen:
        df_v = df_v[df_v["GENERO"].isin(f_gen)]
    if f_sem:
        df_v = df_v[df_v["ESTADO_STOCK"].isin(f_sem)]
    if f_txt.strip():
        q = f_txt.strip()
        df_v = df_v[
            df_v["SKU"].astype(str).str.contains(q, case=False, na=False) |
            df_v["PRENDA"].astype(str).str.contains(q, case=False, na=False) |
            df_v["TALLA"].astype(str).str.contains(q, case=False, na=False)
        ]

    if st.session_state.kpi_filtro == "CRITICOS":
        df_v = df_v[df_v["ORDEN_SEM"] <= 2]
        st.info("🚨 **Filtro activo:** Mostrando únicamente SKUs Agotados o en Punto de Reorden (ROP).")
    elif st.session_state.kpi_filtro == "TRANSITO":
        df_v = df_v[(df_v["STOCK_CUARENTENA"] > 0) | (df_v["STOCK_EN_CUSTODIA"] > 0)]
        st.info("🧥 **Filtro activo:** Mostrando SKUs con unidades en Cuarentena o Custodia Temporal.")
    elif st.session_state.kpi_filtro == "HUESOS":
        df_v = df_v[df_v["ORDEN_SEM"] == 5]
        st.info("🧊 **Filtro activo:** Mostrando tallas con excedente / baja rotación.")

    df_v = df_v.sort_values(by=["ORDEN_SEM", "CATEGORIA", "PRENDA", "SKU"])

    cols_ver = [
        "ESTADO_STOCK", "SKU", "PRENDA", "GENERO", "TALLA",
        "STOCK_NUEVO", "STOCK_RECUPERADO", "STOCK_CUARENTENA", "STOCK_EN_CUSTODIA",
        "PUNTO_REORDEN", "SUGERIDO_PEDIR", "COSTO_PROMEDIO", "VALOR_STOCK_NUEVO"
    ]
    st.dataframe(
        df_v[cols_ver],
        use_container_width=True,
        hide_index=True,
        column_config={
            "ESTADO_STOCK": st.column_config.TextColumn("Semáforo", width="medium"),
            "STOCK_NUEVO": st.column_config.NumberColumn("Nuevo"),
            "STOCK_RECUPERADO": st.column_config.NumberColumn("Recup."),
            "STOCK_CUARENTENA": st.column_config.NumberColumn("Cuarent."),
            "STOCK_EN_CUSTODIA": st.column_config.NumberColumn("Custodia"),
            "PUNTO_REORDEN": st.column_config.NumberColumn("ROP"),
            "SUGERIDO_PEDIR": st.column_config.NumberColumn("Sug. Pedir"),
            "COSTO_PROMEDIO": st.column_config.NumberColumn("CPP ($)", format="$%d"),
            "VALOR_STOCK_NUEVO": st.column_config.NumberColumn("Valor Nuevo ($)", format="$%d"),
        }
    )

    st.download_button(
        "📥 Descargar Existencias Filtradas (.CSV)",
        data=df_v[cols_ver].to_csv(index=False).encode("utf-8-sig"),
        file_name=f"EXISTENCIAS_SERGEM_{date.today().strftime('%Y%m%d')}.csv",
        mime="text/csv",
        key="tb_dl_csv"
    )

    st.divider()
    g1, g2 = st.columns(2, gap="large")
    with g1:
        st.markdown("#### 📦 Existencias por Categoría (Nuevo vs. Recuperado)")
        grp_c = df_sku.groupby("CATEGORIA")[["STOCK_NUEVO", "STOCK_RECUPERADO"]].sum()
        st.bar_chart(grp_c)
    with g2:
        st.markdown("#### 🚨 Top 10 SKUs con Mayor Déficit (Sugerido a Pedir)")
        df_top_def = df_sku[df_sku["SUGERIDO_PEDIR"] > 0].sort_values(by="SUGERIDO_PEDIR", ascending=False).head(10)
        if not df_top_def.empty:
            st.bar_chart(df_top_def.set_index("SKU")["SUGERIDO_PEDIR"])
        else:
            st.success("🎉 ¡Sin déficit crítico! Todos los SKUs están por encima de su punto de reorden.")

# ==============================================================================
# PESTAÑA EJECUTIVA: COSTOS Y REPORTES GERENCIALES (DOÑA YESENIA / GERENCIA)
# ==============================================================================
def render_tab_gerencia_costos():
    st.subheader("💼 Costos Unitarios y Reportes Ejecutivos")

    iva_def = float(PARAMS.get("IVA_DEFECTO_PCT", 19) or 19)
    mult_iva = 1.0 + (iva_def / 100.0)

    c_v1, c_v2 = st.columns([1.6, 1.4])
    modo_iva = c_v1.radio(
        "Ver valores en tarjetas:",
        [f"Con IVA ({int(iva_def)}%) — Flujo de Caja", "Sin IVA — Base Contable"],
        horizontal=True,
        key="ger_modo_iva"
    )
    ver_con_iva = modo_iva.startswith("Con IVA")
    etq_iva = f"Con IVA {int(iva_def)}%" if ver_con_iva else "Sin IVA"

    alcance_filtro = c_v2.selectbox(
        "Alcance de dotación:",
        ["Solo Operativo", "Todo el Catálogo", "Solo Administrativo"],
        key="ger_alcance"
    )

    df_exp = _construir_explicacion_costos_gerencia(df_sku, iva_pct=iva_def)
    grp_cos, kits_cos = _construir_resumen_costos_prendas(df_sku, iva_pct=iva_def, filtro_alcance=alcance_filtro)

    # Tarjetas KPI de Costos Unitarios
    def _val_tarjeta(prenda_substr):
        sub = df_exp[df_exp["PRENDA"].str.contains(prenda_substr, case=False, na=False)]
        if sub.empty:
            return 0, 0
        r0 = sub.iloc[0]
        return int(r0["COSTO_SIN_IVA"]), int(r0["COSTO_CON_IVA"])

    cam_s, cam_c = _val_tarjeta("Camisa Operativa")
    pmq_s, pmq_c = _val_tarjeta("Maquila")
    pcp_s, pcp_c = _val_tarjeta("Promedio Bodega")
    bbj_s, bbj_c = _val_tarjeta("Botas Caña Baja")
    bal_s, bal_c = _val_tarjeta("Alta 8")

    tc1, tc2, tc3, tc4 = st.columns(4)
    with tc1:
        v_p = cam_c if ver_con_iva else cam_s
        v_s = f"Sin IVA: {fmt_cop(cam_s)}" if ver_con_iva else f"Con IVA: {fmt_cop(cam_c)}"
        st.markdown(f"""<div class="kpi-card dark"><div class="kpi-title">👕 Camisa Operativa ({etq_iva})</div><div class="kpi-value">{fmt_cop(v_p)}</div><div class="kpi-sub">{v_s} · Entrega 30d</div></div>""", unsafe_allow_html=True)
    with tc2:
        v_p = pcp_c if ver_con_iva else pcp_s
        v_m = pmq_c if ver_con_iva else pmq_s
        st.markdown(f"""<div class="kpi-card blue"><div class="kpi-title">👖 Pantalón Bodega CPP ({etq_iva})</div><div class="kpi-value">{fmt_cop(v_p)}</div><div class="kpi-sub">Maquila: {fmt_cop(v_m)} · Ribete: {fmt_cop(32500 * mult_iva if ver_con_iva else 32500)}</div></div>""", unsafe_allow_html=True)
    with tc3:
        v_p = bbj_c if ver_con_iva else bbj_s
        v_s = f"Sin IVA: {fmt_cop(bbj_s)}" if ver_con_iva else f"Con IVA: {fmt_cop(bbj_c)}"
        st.markdown(f"""<div class="kpi-card emerald"><div class="kpi-title">🥾 Bota Caña Baja ({etq_iva})</div><div class="kpi-value">{fmt_cop(v_p)}</div><div class="kpi-sub">{v_s} · Entrega 3-5d</div></div>""", unsafe_allow_html=True)
    with tc4:
        v_p = bal_c if ver_con_iva else bal_s
        v_s = f"Sin IVA: {fmt_cop(bal_s)}" if ver_con_iva else f"Con IVA: {fmt_cop(bal_c)}"
        st.markdown(f"""<div class="kpi-card"><div class="kpi-title">🥾 Bota Alta 8" ({etq_iva})</div><div class="kpi-value">{fmt_cop(v_p)}</div><div class="kpi-sub">{v_s} · Entrega 3-5d</div></div>""", unsafe_allow_html=True)

    if kits_cos:
        st.write("")
        kc_cols = st.columns(len(kits_cos))
        for idx_k, k in enumerate(kits_cos):
            vp_k = k["con_iva"] if ver_con_iva else k["sin_iva"]
            vs_k = f"Sin IVA: {fmt_cop(k['sin_iva'])} · Ref. 100% Maquila: {fmt_cop(k['con_iva_maquila'])}" if ver_con_iva else f"Con IVA: {fmt_cop(k['con_iva'])} · Ref. 100% Maquila: {fmt_cop(k['sin_iva_maquila'])}"
            with kc_cols[idx_k]:
                st.markdown(
                    f"""<div class="kpi-card amber"><div class="kpi-title">📦 {k['kit']}</div>"""
                    f"""<div class="kpi-value">{fmt_cop(vp_k)} <span style="font-size:0.85rem; color:#64748B;">({etq_iva})</span></div>"""
                    f"""<div class="kpi-sub">{vs_k}</div></div>""",
                    unsafe_allow_html=True
                )

    st.divider()

    # Tabla principal de Costos Unitarios con vista alternable: Resumen por Prenda vs Discriminado por Talla
    vh1, vh2 = st.columns([1.4, 1.6])
    vh1.markdown("#### 🏷️ Costos Unitarios")
    vista_costos = vh2.radio(
        "Nivel de detalle:",
        ["📋 Resumen por Prenda", "📐 Discriminado por Talla"],
        horizontal=True,
        label_visibility="collapsed",
        key="ger_vista_costos"
    )

    if vista_costos == "📋 Resumen por Prenda":
        if alcance_filtro == "Solo Administrativo":
            if grp_cos.empty:
                st.info("No hay prendas administrativas costeadas actualmente.")
            else:
                st.dataframe(
                    grp_cos[["CATEGORIA", "LINEA_COSTO", "UNIDAD", "COSTO_SIN_IVA", "IVA_VALOR", "COSTO_CON_IVA", "LEAD_TIME", "STOCK_NUEVO", "PROVEEDOR"]],
                    use_container_width=True, hide_index=True,
                    column_config={
                        "COSTO_SIN_IVA": st.column_config.NumberColumn("Sin IVA ($)", format="$%d"),
                        "IVA_VALOR": st.column_config.NumberColumn(f"IVA {int(iva_def)}% ($)", format="$%d"),
                        "COSTO_CON_IVA": st.column_config.NumberColumn("Con IVA ($)", format="$%d"),
                    }
                )
        else:
            st.dataframe(
                df_exp,
                use_container_width=True,
                hide_index=True,
                column_config={
                    "PRENDA": st.column_config.TextColumn("Prenda / Modalidad", width="medium"),
                    "MODALIDAD": st.column_config.TextColumn("Esquema", width="small"),
                    "COMPOSICION": st.column_config.TextColumn("Desglose y Proveedores", width="large"),
                    "COSTO_SIN_IVA": st.column_config.NumberColumn("Sin IVA ($)", format="$%d"),
                    "IVA": st.column_config.NumberColumn(f"IVA {int(iva_def)}% ($)", format="$%d"),
                    "COSTO_CON_IVA": st.column_config.NumberColumn("Con IVA ($)", format="$%d"),
                    "ENTREGA": st.column_config.TextColumn("Entrega"),
                    "STOCK": st.column_config.NumberColumn("Stock"),
                }
            )
    else:
        ft1, ft2 = st.columns([1.8, 1.2])
        inc_prot_cost = ft2.checkbox("Incluir Protector de Camisa (0,06 m)", value=True, key="ger_inc_prot_talla")
        df_ct_ui = _construir_costeo_por_tallas(df_sku, iva_pct=iva_def, inc_protector=inc_prot_cost, filtro_alcance=alcance_filtro)
        if df_ct_ui.empty:
            st.info("No hay SKUs costeados para el filtro seleccionado.")
        else:
            prendas_opts = ["Todas las Prendas"] + sorted(df_ct_ui["PRENDA"].unique().tolist())
            prenda_sel_t = ft1.selectbox("Filtrar por prenda:", prendas_opts, label_visibility="collapsed", key="ger_filt_prenda_talla")
            df_ct_show = df_ct_ui if prenda_sel_t == "Todas las Prendas" else df_ct_ui[df_ct_ui["PRENDA"] == prenda_sel_t]

            st.dataframe(
                df_ct_show[[
                    "SKU", "PRENDA", "TALLA", "TIPO_TELA", "TELA_TOTAL_M",
                    "COSTO_TELA_SIN_IVA", "COSTO_MAQ_COMPRA_SIN_IVA",
                    "COSTO_TECNICO_SIN_IVA", "IVA_TECNICO", "COSTO_TECNICO_CON_IVA",
                    "CPP_BODEGA_SIN_IVA", "STOCK_NUEVO"
                ]],
                use_container_width=True,
                hide_index=True,
                column_config={
                    "SKU": st.column_config.TextColumn("SKU", width="small"),
                    "PRENDA": st.column_config.TextColumn("Prenda", width="medium"),
                    "TALLA": st.column_config.TextColumn("Talla", width="small"),
                    "TIPO_TELA": st.column_config.TextColumn("Tela", width="small"),
                    "TELA_TOTAL_M": st.column_config.NumberColumn("Tela (m)", format="%.2f"),
                    "COSTO_TELA_SIN_IVA": st.column_config.NumberColumn("Costo Tela", format="$%d"),
                    "COSTO_MAQ_COMPRA_SIN_IVA": st.column_config.NumberColumn("Maquila / Compra", format="$%d"),
                    "COSTO_TECNICO_SIN_IVA": st.column_config.NumberColumn("Unit. Sin IVA", format="$%d"),
                    "IVA_TECNICO": st.column_config.NumberColumn(f"IVA {int(iva_def)}%", format="$%d"),
                    "COSTO_TECNICO_CON_IVA": st.column_config.NumberColumn("Unit. Con IVA", format="$%d"),
                    "CPP_BODEGA_SIN_IVA": st.column_config.NumberColumn("CPP Bodega", format="$%d"),
                    "STOCK_NUEVO": st.column_config.NumberColumn("Stock"),
                }
            )

    st.divider()

    # Capital Inmovilizado (tallas hueso) + Consumo por CENCO (solo si hay actas con costo)
    df_huesos, u_huesos, val_huesos = _calcular_capital_inmovilizado(df_sku)
    val_bodega = float(df_sku["VALOR_STOCK_NUEVO"].sum()) if not df_sku.empty else 0.0

    hay_consumo_actas = False
    df_ac_num = pd.DataFrame()
    if not df_act.empty and "COSTO_TOTAL" in df_act.columns:
        df_ac_num = df_act.copy()
        df_ac_num["COSTO_TOTAL"] = pd.to_numeric(df_ac_num["COSTO_TOTAL"], errors="coerce").fillna(0)
        df_ac_num["TOTAL_PRENDAS"] = pd.to_numeric(df_ac_num["TOTAL_PRENDAS"], errors="coerce").fillna(0)
        hay_consumo_actas = (df_ac_num["COSTO_TOTAL"].sum() > 0)

    if hay_consumo_actas:
        c_h, c_c = st.columns(2, gap="large")
    else:
        c_h = st.container()
        c_c = None

    with c_h:
        st.markdown("#### 🧊 Capital Inmovilizado (Tallas de Baja Rotación)")
        if df_huesos.empty:
            st.success("🎉 Sin capital inmovilizado en tallas de baja rotación.")
        else:
            pct_hue = (val_huesos / val_bodega * 100.0) if val_bodega > 0 else 0.0
            st.warning(
                f"**{u_huesos:,} prendas** quietas equivalentes a **{fmt_cop(val_huesos)} sin IVA** ({pct_hue:.1f}% del inventario)."
            )
            st.dataframe(
                df_huesos[["SKU", "PRENDA", "TALLA", "STOCK_NUEVO", "DEMANDA_MENSUAL_EST", "VALOR_STOCK_NUEVO"]],
                use_container_width=True,
                hide_index=True,
                column_config={
                    "STOCK_NUEVO": "Stock",
                    "DEMANDA_MENSUAL_EST": "Dem./Mes",
                    "VALOR_STOCK_NUEVO": st.column_config.NumberColumn("Valor Sin IVA", format="$%d")
                }
            )

    if c_c is not None:
        with c_c:
            st.markdown("#### 🏢 Consumo Entregado por Cliente (CENCO)")
            grp_cli = df_ac_num.groupby("CLIENTE_CENCO", as_index=False).agg(
                ACTAS=("ID_ACTA", "count"),
                PRENDAS=("TOTAL_PRENDAS", "sum"),
                COSTO_SIN_IVA=("COSTO_TOTAL", "sum")
            ).sort_values(by="COSTO_SIN_IVA", ascending=False)
            st.dataframe(
                grp_cli,
                use_container_width=True,
                hide_index=True,
                column_config={"COSTO_SIN_IVA": st.column_config.NumberColumn("Costo Sin IVA", format="$%d")}
            )

    st.divider()

    # Único Centro de Reportes Ejecutivos (PDF + Excel + WhatsApp opcional colapsado)
    st.markdown("#### 📥 Reportes Ejecutivos")
    rp1, rp2 = st.columns(2)
    with rp1:
        if REPORTLAB_OK:
            pdf_ger = generar_informe_gerencial_pdf(df_sku, user["nombre"], iva_pct=iva_def)
            st.download_button(
                "📕 Descargar Informe Ejecutivo de Costos y Valorización (.PDF)",
                data=pdf_ger,
                file_name=f"INFORME_EJECUTIVO_COSTOS_SERGEM_{date.today().strftime('%Y%m%d')}.pdf",
                mime="application/pdf",
                type="primary",
                use_container_width=True,
                key="ger_dl_pdf"
            )
    with rp2:
        if OPENPYXL_OK:
            xls_ger = generar_informe_gerencial_excel(df_sku, df_kar, user["nombre"], iva_pct=iva_def)
            st.download_button(
                "📗 Descargar Libro Financiero de Costos e Inventario (.XLSX)",
                data=xls_ger,
                file_name=f"LIBRO_FINANCIERO_DOTACION_SERGEM_{date.today().strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key="ger_dl_xls"
            )

    with st.expander("💬 Copiar Resumen de Costos para WhatsApp", expanded=False):
        st.code(generar_texto_costos_whatsapp(df_sku, iva_pct=iva_def), language="markdown")

# ==============================================================================
# PESTAÑA 2: ENTREGAS DE DOTACIÓN Y GENERACIÓN DE ACTA (.DOCX) + RÓTULO DESPACHO
# ==============================================================================
def _icono_prenda(prenda_str, categoria_str):
    p = str(prenda_str).upper()
    c = str(categoria_str).upper()
    if "CAMISA" in p or "BLUSA" in p:
        return "👕"
    if "PANTALON" in p or "PANTALÓN" in p:
        return "👖"
    if "BOTA" in p or "ZAPATO" in p or "CALZADO" in c:
        return "🥾"
    if "CHAQUETA" in p:
        return "🧥"
    if "MALETIN" in p or "MALETÍN" in p or "CAJON" in p or "PARRILLA" in p:
        return "🎒"
    if "TAPABOCA" in p or "EPP" in c:
        return "😷"
    if "CARNET" in p or "CELULAR" in p or "ACTIVO" in c:
        return "📱"
    return "📦"

def _orden_grupo_prenda(prenda_str, genero_str):
    p = str(prenda_str).upper()
    g = str(genero_str).upper()
    if "CAMISA OPERATIVA" in p and g == "HOMBRE": return 1
    if "PANTALON OPERATIVO" in p and g == "HOMBRE": return 2
    if "BOTAS SEGURIDAD" in p: return 3
    if "BOTAS CAÑA BAJA" in p: return 4
    if "CHAQUETA" in p: return 5
    if "CAMISA OPERATIVA" in p and g == "MUJER": return 6
    if "PANTALON OPERATIVO" in p and g == "MUJER": return 7
    if "BLUSA" in p: return 8
    if "PANTALON ADMINISTRATIVO" in p: return 9
    if "ZAPATOS" in p: return 10
    if "MALETIN" in p: return 11
    return 20

def _cant_default_prenda(prenda_str):
    p = str(prenda_str).upper()
    if any(x in p for x in ["CAMISA", "PANTALON", "PANTALÓN", "BLUSA"]):
        return 2
    return 1

def _limpiar_formulario_entrega():
    """Limpia por completo los campos y checkboxes del formulario de entrega para el siguiente colaborador."""
    old_nonce = st.session_state.get("ent_form_nonce", 0)
    prefijos_borrar = (
        f"ent_nom_{old_nonce}", f"ent_ced_{old_nonce}", f"ent_cel_{old_nonce}",
        f"ent_car_{old_nonce}", f"ent_area_{old_nonce}", f"ent_ciu_{old_nonce}",
        f"ent_cenco_{old_nonce}", f"ent_mot_{old_nonce}", f"ent_fmt_{old_nonce}",
        f"ent_per_{old_nonce}", f"ent_fing_{old_nonce}", f"ent_fent_{old_nonce}",
        f"ent_resp_{old_nonce}", f"ent_obs_{old_nonce}",
        f"chk_{old_nonce}_", f"qty_{old_nonce}_", f"cnd_{old_nonce}_"
    )
    for k in list(st.session_state.keys()):
        if k.startswith(prefijos_borrar):
            del st.session_state[k]
    st.session_state.prefill_colab = {}
    st.session_state.ent_form_nonce = old_nonce + 1

def _cb_marcar_acta_descargada(id_acta_target):
    for ac in st.session_state.get("cola_actas_sesion", []):
        if ac["id_acta"] == id_acta_target:
            ac["descargada"] = True
    cur_nonce = st.session_state.get("ent_form_nonce", 0)
    nom_actual = str(st.session_state.get(f"ent_nom_{cur_nonce}", "")).strip()
    ced_actual = str(st.session_state.get(f"ent_ced_{cur_nonce}", "")).strip()
    for ac in st.session_state.get("cola_actas_sesion", []):
        if ac["id_acta"] == id_acta_target and (nom_actual.upper() == ac["nombre"] or ced_actual == ac["cedula"]):
            _limpiar_formulario_entrega()
            break

def _cb_marcar_lote_descargado():
    for ac in st.session_state.get("cola_actas_sesion", []):
        ac["descargada"] = True

def render_tab_entregas():
    st.subheader("📦 Entrega de Dotación, Actas Oficiales y Rótulo de Despacho Intermunicipal")
    st.caption(
        "Al generar el acta, el inventario se descuenta inmediatamente y el formulario se limpia para atender al siguiente colaborador. "
        "Si el destino es fuera de Cali, Jamundí, Yumbo o Palmira, también genera automáticamente el Rótulo de Despacho Intermunicipal (.DOCX)."
    )

    nonce = st.session_state.get("ent_form_nonce", 0)
    bloquear_neg = (PARAMS.get("BLOQUEAR_STOCK_NEGATIVO", "SI").upper() == "SI")

    if st.session_state.get("ultimo_aviso_entrega"):
        st.success(st.session_state.ultimo_aviso_entrega)
        st.session_state.ultimo_aviso_entrega = None

    # Puente opcional con Portal de Requerimientos (app_v18.py)
    url_bridge = get_req_bridge_url()
    if url_bridge:
        with st.expander("🔗 Importar Colaborador y Tallas desde Portal de Requerimientos (sin doble digitación)", expanded=False):
            df_bridge = cargar_puente_contratacion()
            if df_bridge.empty:
                st.info("No hay candidatos pendientes en Contratación o contratados recientes en el portal de requerimientos.")
            else:
                cb1, cb2 = st.columns([2.5, 1])
                idx_sel = cb1.selectbox(
                    "Seleccione candidato aprobado/contratado:",
                    options=list(range(len(df_bridge))),
                    format_func=lambda i: f"{df_bridge.loc[i, 'NOMBRE_CANDIDATO']} | CC: {df_bridge.loc[i, 'CEDULA']} | {df_bridge.loc[i, 'CIUDAD']} — {df_bridge.loc[i, 'CLIENTE']} ({df_bridge.loc[i, 'CONTRATO']})",
                    key="sel_bridge_cand"
                )
                cb2.write("")
                cb2.write("")
                if cb2.button("⬇️ Cargar Datos y Marcar Tallas", type="primary", use_container_width=True):
                    r_b = df_bridge.loc[idx_sel]
                    _limpiar_formulario_entrega()
                    new_nonce = st.session_state.ent_form_nonce
                    t_cam = str(r_b.get("TALLA_CAMISA", "")).strip().upper()
                    t_pan = str(r_b.get("TALLA_PANTALON", "")).strip().upper()
                    t_bot = str(r_b.get("TALLA_BOTAS", "")).strip().upper()
                    cont_str = _normalizar_sin_tildes(r_b.get("CONTRATO", ""))
                    es_srv_imp = ("SERVICIO" in cont_str or "PRESTACION" in cont_str)
                    st.session_state.prefill_colab = {
                        "nombre": str(r_b.get("NOMBRE_CANDIDATO", "")).strip().upper(),
                        "cedula": str(r_b.get("CEDULA", "")).strip(),
                        "celular": str(r_b.get("TELEFONO", "")).strip(),
                        "cargo": str(r_b.get("CARGO", "")).strip(),
                        "ciudad": str(r_b.get("CIUDAD", "")).strip(),
                        "cliente": str(r_b.get("CLIENTE", "")).strip(),
                        "es_servicios": es_srv_imp,
                        "fecha_ingreso": str(r_b.get("FECHA_INGRESO", _hoy_str_py())).strip()[:10],
                        "t_cam": t_cam, "t_pan": t_pan, "t_bot": t_bot
                    }
                    # Solo pre-marcar kit completo si NO es por servicios (en servicios GH indica qué entregar)
                    if not es_srv_imp:
                        for sku_try, qty_try in [(f"CAM-H-{t_cam}", 2), (f"PAN-H-{t_pan}", 2), (f"BOT-H-{t_bot}", 1)]:
                            m_s = df_sku[df_sku["SKU"] == sku_try]
                            if not m_s.empty:
                                r0 = m_s.iloc[0]
                                sn, sr = int(r0["STOCK_NUEVO"]), int(r0["STOCK_RECUPERADO"])
                                if sn > 0:
                                    st.session_state[f"chk_{new_nonce}_{sku_try}"] = True
                                    st.session_state[f"qty_{new_nonce}_{sku_try}"] = min(qty_try, sn)
                                    st.session_state[f"cnd_{new_nonce}_{sku_try}"] = "NUEVO"
                                elif sr > 0:
                                    st.session_state[f"chk_{new_nonce}_{sku_try}"] = True
                                    st.session_state[f"qty_{new_nonce}_{sku_try}"] = min(qty_try, sr)
                                    st.session_state[f"cnd_{new_nonce}_{sku_try}"] = "RECUPERADO"
                    st.toast("✅ Datos del colaborador precargados desde Contratación.", icon="🔗")
                    st.rerun()

    pf = st.session_state.prefill_colab

    col_izq, col_der = st.columns([1.15, 1.45], gap="large")

    with col_izq:
        st.markdown("#### 1️⃣ Datos del Colaborador y Tipo de Formato")

        opciones_fmt = [
            "Obra o Labor / Estándar (05_CARTA_ENTREGA_DOTACION)",
            "Prestación de Servicios (06_CARTA_ENTREGA_DOTACION_SERVICIOS)"
        ]
        idx_fmt_def = 1 if pf.get("es_servicios") else 0
        fmt_sel = st.radio(
            "Formato de Acta a generar:",
            options=opciones_fmt,
            index=idx_fmt_def,
            key=f"ent_fmt_{nonce}"
        )
        es_servicios = ("Prestación de Servicios" in fmt_sel)

        if es_servicios:
            st.info("📋 **Contrato por Servicios:** selecciona en los desplegables de la derecha únicamente las prendas que Gestión Humana te indicó suministrar.")

        e1, e2 = st.columns(2)
        nom_col = e1.text_input("Nombre Completo del Colaborador *", value=pf.get("nombre", ""), key=f"ent_nom_{nonce}").strip().upper()
        ced_col = e2.text_input("Cédula (C.C.) *", value=pf.get("cedula", ""), key=f"ent_ced_{nonce}").strip()

        e3, e4, e5 = st.columns([1.1, 1.1, 1.0])
        cel_col = e3.text_input("Celular / Teléfono", value=pf.get("celular", ""), placeholder="Requerido para despacho", key=f"ent_cel_{nonce}").strip()
        cargo_col = e4.text_input("Cargo", value=pf.get("cargo", "MENSAJERO"), key=f"ent_car_{nonce}").strip().upper()
        area_col = e5.selectbox("Área (Acta)", AREAS_EMPRESA, key=f"ent_area_{nonce}")

        e6, e7 = st.columns(2)
        ciudad_col = e6.text_input("Ciudad / Sede *", value=pf.get("ciudad", "CALI"), key=f"ent_ciu_{nonce}").strip().upper()
        cenco_col = e7.text_input("Cliente / Centro de Costo (CENCO)", value=pf.get("cliente", "OPERACIÓN GENERAL"), key=f"ent_cenco_{nonce}").strip().upper()

        # Indicador automático de despacho intermunicipal vs presencial Cali
        es_intermunicipal = requiere_despacho_intermunicipal(ciudad_col)
        if ciudad_col:
            if es_intermunicipal:
                st.warning(
                    f"🚚 **Despacho Intermunicipal (`TERMINAL CALI – TERMINAL {ciudad_col}`):** "
                    "Al generar el acta también se generará automáticamente el **Rótulo de Despacho Intermunicipal (.DOCX)**."
                    + (" *(Recuerda digitar el Celular del destinatario)*" if not cel_col else "")
                )
            else:
                st.caption("🏢 **Entrega presencial en Sede Principal Cali** (Cali, Jamundí, Yumbo y Palmira reclaman en sede — no requiere rótulo de despacho).")

        e8, e9 = st.columns(2)
        idx_mot_def = MOTIVOS_ENTREGA.index("Prestación de Servicios") if es_servicios else 0
        motivo_ent = e8.selectbox("Motivo de Entrega", MOTIVOS_ENTREGA, index=idx_mot_def, key=f"ent_mot_{nonce}")
        if motivo_ent == "Prestación de Servicios":
            es_servicios = True
        periodo_def = f"DOTACIÓN {date.today().year}" if es_servicios else PARAMS.get("PERIODO_DOTACION_ACTUAL", "III PERIODO DOTACIÓN 2026")
        periodo_ent = e9.text_input("Periodo / Encabezado Acta", value=periodo_def, key=f"ent_per_{nonce}").strip().upper()

        e10, e11, e12 = st.columns(3)
        f_ing_def = pd.to_datetime(pf.get("fecha_ingreso"), errors="coerce")
        f_ing = e10.date_input("Fecha de Ingreso", value=f_ing_def.date() if not pd.isna(f_ing_def) else date.today(), key=f"ent_fing_{nonce}", disabled=es_servicios)
        f_ent = e11.date_input("Fecha de Entrega", value=date.today(), key=f"ent_fent_{nonce}")
        resp_ent = e12.text_input("Responsable (Acta)", value=PARAMS.get("RESPONSABLE_DEFAULT", user["nombre"].upper()), key=f"ent_resp_{nonce}").strip().upper()

        obs_ent = st.text_input("Observaciones internas (opcional)", placeholder="Ej: Entrega por ingreso en Éxito La Flora...", key=f"ent_obs_{nonce}")

    with col_der:
        st.markdown("#### 2️⃣ Seleccionar Dotación por Artículo (Desplegable con Checkboxes)")

        f_c1, f_c2 = st.columns([1.8, 1.2])
        filtro_gen_ent = f_c1.radio(
            "Filtrar artículos:",
            ["Todos", "Hombre", "Mujer", "Unisex / Otros"],
            horizontal=True,
            label_visibility="collapsed",
            key="ent_filt_gen"
        )
        solo_con_stock = f_c2.checkbox("Solo tallas con stock", value=False, key="ent_solo_stk")

        skus_activos = df_sku[df_sku["ACTIVO"].astype(str).str.upper() == "SI"].copy()
        if filtro_gen_ent == "Hombre":
            skus_activos = skus_activos[skus_activos["GENERO"].isin(["HOMBRE", "UNISEX"])]
        elif filtro_gen_ent == "Mujer":
            skus_activos = skus_activos[skus_activos["GENERO"].isin(["MUJER", "UNISEX"])]
        elif filtro_gen_ent == "Unisex / Otros":
            skus_activos = skus_activos[skus_activos["GENERO"] == "UNISEX"]

        skus_activos["_GRUPO"] = skus_activos.apply(
            lambda r: f"{r['PRENDA']}" if str(r["GENERO"]).upper() == "UNISEX" else f"{r['PRENDA']} ({r['GENERO']})",
            axis=1
        )
        skus_activos["_ORDEN"] = skus_activos.apply(lambda r: _orden_grupo_prenda(r["PRENDA"], r["GENERO"]), axis=1)

        grupos_meta = (
            skus_activos[["_GRUPO", "PRENDA", "GENERO", "CATEGORIA", "_ORDEN"]]
            .drop_duplicates(subset=["_GRUPO"])
            .sort_values(by=["_ORDEN", "_GRUPO"])
        )

        seleccionados_live = []

        for _, gm in grupos_meta.iterrows():
            g_nombre = gm["_GRUPO"]
            g_icono = _icono_prenda(gm["PRENDA"], gm["CATEGORIA"])
            df_g = skus_activos[skus_activos["_GRUPO"] == g_nombre].copy()
            if solo_con_stock:
                df_g = df_g[(df_g["STOCK_NUEVO"] > 0) | (df_g["STOCK_RECUPERADO"] > 0)]
            if df_g.empty:
                continue

            tot_disp_g = int(df_g["STOCK_NUEVO"].sum() + df_g["STOCK_RECUPERADO"].sum())
            marcados_g = sum(1 for sk in df_g["SKU"].tolist() if st.session_state.get(f"chk_{nonce}_{sk}", False))
            badge_g = f" — ✅ {marcados_g} seleccionada(s)" if marcados_g > 0 else f" ({tot_disp_g} disp.)"

            with st.expander(f"{g_icono} **{g_nombre}**{badge_g}", expanded=(marcados_g > 0)):
                lista_filas = list(df_g.iterrows())
                n_cols = 2 if len(lista_filas) > 1 else 1
                cols_grid = st.columns(n_cols)

                for idx_t, (_, rt) in enumerate(lista_filas):
                    sku_i = rt["SKU"]
                    talla_i = str(rt["TALLA"])
                    stk_n = int(rt["STOCK_NUEVO"])
                    stk_r = int(rt["STOCK_RECUPERADO"])
                    stk_tot = stk_n + stk_r
                    sin_stock = (stk_tot <= 0)
                    deshabilitado = (bloquear_neg and sin_stock)

                    col_actual = cols_grid[idx_t % n_cols]
                    with col_actual:
                        if stk_r > 0:
                            lbl_chk = f"Talla **{talla_i}** (N:{stk_n} | R:{stk_r})"
                        elif sin_stock:
                            lbl_chk = f"Talla {talla_i} — Agotado"
                        else:
                            lbl_chk = f"Talla **{talla_i}** ({stk_n} disp.)"

                        marcado = st.checkbox(
                            lbl_chk,
                            key=f"chk_{nonce}_{sku_i}",
                            disabled=deshabilitado
                        )

                        if marcado:
                            def_q_base = 1 if es_servicios else _cant_default_prenda(rt["PRENDA"])
                            if stk_n > 0 and stk_r > 0:
                                sc1, sc2 = st.columns([0.9, 1.1])
                                cond_i = sc2.selectbox(
                                    "Estado",
                                    ["NUEVO", "RECUPERADO"],
                                    key=f"cnd_{nonce}_{sku_i}",
                                    label_visibility="collapsed"
                                )
                                disp_cond = stk_n if cond_i == "NUEVO" else stk_r
                                max_q = max(1, disp_cond) if bloquear_neg else 50
                                def_q = min(def_q_base, max_q)
                                qty_i = sc1.number_input(
                                    "Cant.",
                                    min_value=1, max_value=max_q, value=def_q, step=1,
                                    key=f"qty_{nonce}_{sku_i}",
                                    label_visibility="collapsed"
                                )
                            else:
                                cond_i = "RECUPERADO" if (stk_n <= 0 and stk_r > 0) else "NUEVO"
                                disp_cond = stk_r if cond_i == "RECUPERADO" else stk_n
                                max_q = max(1, disp_cond) if bloquear_neg else 50
                                def_q = min(def_q_base, max_q)
                                sc1, sc2 = st.columns([1.0, 1.0])
                                qty_i = sc1.number_input(
                                    "Cant.",
                                    min_value=1, max_value=max_q, value=def_q, step=1,
                                    key=f"qty_{nonce}_{sku_i}",
                                    label_visibility="collapsed"
                                )
                                sc2.caption(f"× {rt['UNIDAD']} ({cond_i.title()})")

                            seleccionados_live.append({
                                "sku": sku_i,
                                "prenda": rt["PRENDA"],
                                "genero": rt["GENERO"],
                                "talla": talla_i,
                                "estado_prenda": cond_i,
                                "cantidad": int(qty_i),
                                "costo_unit": 0.0 if cond_i == "RECUPERADO" else float(rt["COSTO_PROMEDIO"])
                            })

        st.divider()
        st.markdown("**🛒 Resumen de Dotación Seleccionada para el Acta:**")
        if not seleccionados_live:
            st.info("Despliega cualquier artículo arriba (ej. Camisa, Pantalón, Botas) y marca la casilla de la talla a entregar.")
        else:
            tot_p = sum(it["cantidad"] for it in seleccionados_live)
            tot_c = sum(it["cantidad"] * it["costo_unit"] for it in seleccionados_live)
            for it in seleccionados_live:
                sub_c = it["cantidad"] * it["costo_unit"]
                st.markdown(
                    f"- **{it['cantidad']}x** {it['prenda']} ({it['genero']}) — **Talla {it['talla']}** `{it['estado_prenda']}` · {fmt_cop(sub_c)}"
                )
            etq_docs = "Acta Servicios (.DOCX)" if es_servicios else "Acta Estándar (.DOCX)"
            if es_intermunicipal:
                etq_docs += f" + 🏷️ Rótulo Despacho ({ciudad_col})"
            st.markdown(f"**Total prendas:** `{tot_p}` &nbsp;|&nbsp; **Costo:** `{fmt_cop(tot_c)}` &nbsp;|&nbsp; **Documentos:** `{etq_docs}`")

            b1, b2 = st.columns([2.2, 1])
            btn_lbl = "✅ Generar Acta + Rótulo y Descontar" if es_intermunicipal else "✅ Generar Acta y Descontar Inventario"
            if b1.button(btn_lbl, type="primary", use_container_width=True, key="btn_exec_entrega"):
                if not nom_col or not ced_col:
                    st.error("El Nombre y la Cédula del colaborador son obligatorios.")
                else:
                    try:
                        obs_final = obs_ent.strip()
                        if cel_col:
                            obs_final = f"{obs_final} | Tel: {cel_col}".strip(" |")
                        motivo_guardar = "Prestación de Servicios" if es_servicios else motivo_ent

                        res = enviar_post_inv({
                            "action": "registrar_entrega_acta",
                            "actor": user["nombre"],
                            "fecha_entrega": f_ent.strftime("%Y-%m-%d"),
                            "fecha_ingreso": f_ing.strftime("%Y-%m-%d"),
                            "cedula": ced_col,
                            "nombre_colab": nom_col,
                            "cargo": cargo_col,
                            "area": area_col,
                            "ciudad": ciudad_col,
                            "cliente_cenco": cenco_col,
                            "motivo_entrega": motivo_guardar,
                            "periodo_dotacion": periodo_ent,
                            "responsable": resp_ent,
                            "observaciones": obs_final,
                            "items": seleccionados_live
                        }, "⏳ Descontando inventario en tiempo real y generando documentos...")

                        id_acta_ok = res["id_acta"]
                        docx_bytes = generar_carta_dotacion_docx({
                            "id_acta": id_acta_ok,
                            "es_servicios": es_servicios,
                            "nombre_colab": nom_col,
                            "cedula": ced_col,
                            "area": area_col,
                            "responsable": resp_ent,
                            "periodo_dotacion": periodo_ent,
                            "fecha_ingreso": f_ing,
                            "fecha_entrega": f_ent
                        }, seleccionados_live)

                        # Si es ciudad intermunicipal, generar también el Rótulo de Despacho
                        rotulo_bytes = None
                        rotulo_fname = None
                        if es_intermunicipal and obtener_ruta_plantilla_rotulo():
                            rotulo_bytes = generar_rotulo_despacho_docx({
                                "ciudad_destino": ciudad_col,
                                "nombre_colab": nom_col,
                                "cedula": ced_col,
                                "celular": cel_col,
                                "referencia": f"ACTA {id_acta_ok} ({tot_p} PRENDA(S))"
                            })
                            ciudad_slug = re.sub(r"[^A-Z0-9]+", "_", _normalizar_sin_tildes(ciudad_col)).strip("_")
                            rotulo_fname = f"ROTULO_DESPACHO_{ciudad_slug}_{ced_col}_{id_acta_ok}.docx"

                        pref_acta = "CARTA_DOTACION_SERVICIOS" if es_servicios else "CARTA_ENTREGA_DOTACION"
                        resumen_items_txt = ", ".join([f"{it['cantidad']}x {it['prenda']} T.{it['talla']}" for it in seleccionados_live])
                        nueva_acta_obj = {
                            "id_acta": id_acta_ok,
                            "es_servicios": es_servicios,
                            "ciudad": ciudad_col,
                            "nombre": nom_col,
                            "cedula": ced_col,
                            "celular": cel_col,
                            "total_prendas": tot_p,
                            "resumen": resumen_items_txt,
                            "bytes": docx_bytes,
                            "filename": f"{pref_acta}_{ced_col}_{id_acta_ok}.docx",
                            "rotulo_bytes": rotulo_bytes,
                            "rotulo_filename": rotulo_fname,
                            "descargada": False
                        }
                        st.session_state.ultima_acta_docx = nueva_acta_obj
                        st.session_state.cola_actas_sesion.insert(0, nueva_acta_obj)

                        _limpiar_formulario_entrega()
                        limpiar_cache()
                        extra_rot = f" + **Rótulo de Despacho a {ciudad_col}**" if rotulo_bytes else ""
                        st.session_state.ultimo_aviso_entrega = (
                            f"✅ **Inventario actualizado y Acta {id_acta_ok}{extra_rot} generada(s)** para **{nom_col}** (CC {ced_col}). "
                            "El formulario ya quedó limpio para atender al siguiente colaborador."
                        )
                        st.rerun()
                    except Exception as e:
                        st.error(f"❌ No se pudo completar la entrega: {e}")

            if b2.button("🧹 Limpiar Formulario", use_container_width=True, key="btn_clr_ent"):
                _limpiar_formulario_entrega()
                st.rerun()

    # ==========================================================================
    # BANDEJA DE ACTAS Y RÓTULOS GENERADOS EN ESTA SESIÓN
    # ==========================================================================
    cola_actas = st.session_state.get("cola_actas_sesion", [])
    if cola_actas:
        st.divider()
        pend_imp = sum(1 for a in cola_actas if not a.get("descargada"))
        rotulos_en_cola = [a for a in cola_actas if a.get("rotulo_bytes")]
        st.markdown(
            f"#### 🖨️ Bandeja de Impresión ({len(cola_actas)} acta(s) · {len(rotulos_en_cola)} rótulo(s) intermunicipal · {pend_imp} pendiente(s))"
        )
        st.caption("El stock **ya fue descontado**. Puedes descargar cada documento individualmente o imprimir todo en lote:")

        if len(cola_actas) >= 2 or len(rotulos_en_cola) >= 2:
            cola_cron = list(reversed(cola_actas))
            # Empaquetar ZIP completo (actas + rótulos)
            archivos_zip = []
            for a in cola_cron:
                archivos_zip.append({"filename": a["filename"], "bytes": a["bytes"]})
                if a.get("rotulo_bytes"):
                    archivos_zip.append({"filename": a["rotulo_filename"], "bytes": a["rotulo_bytes"]})

            cols_lote = st.columns([1.6, 1.5, 1.3, 0.8]) if len(rotulos_en_cola) >= 2 else st.columns([1.8, 1.4, 0.9])
            if len(cola_actas) >= 2:
                cols_lote[0].download_button(
                    label=f"🖨️ Imprimir {len(cola_actas)} Actas en 1 Word (.DOCX)",
                    data=combinar_actas_docx([a["bytes"] for a in cola_cron]),
                    file_name=f"LOTE_ACTAS_DOTACION_{date.today().strftime('%Y%m%d')}_{len(cola_actas)}_personas.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    type="primary",
                    use_container_width=True,
                    on_click=_cb_marcar_lote_descargado,
                    key="dl_lote_merged_docx"
                )
            if len(rotulos_en_cola) >= 2:
                rot_cron = list(reversed(rotulos_en_cola))
                cols_lote[1].download_button(
                    label=f"🏷️ Imprimir {len(rot_cron)} Rótulos en 1 Word",
                    data=combinar_actas_docx([a["rotulo_bytes"] for a in rot_cron]),
                    file_name=f"LOTE_ROTULOS_DESPACHO_{date.today().strftime('%Y%m%d')}_{len(rot_cron)}_envios.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    use_container_width=True,
                    key="dl_lote_rotulos_docx"
                )
                idx_zip, idx_vac = 2, 3
            else:
                idx_zip, idx_vac = 1, 2

            cols_lote[idx_zip].download_button(
                label=f"📦 Descargar Todo (.ZIP)",
                data=empaquetar_actas_zip(archivos_zip),
                file_name=f"PAQUETE_DOTACION_{date.today().strftime('%Y%m%d')}.zip",
                mime="application/zip",
                use_container_width=True,
                on_click=_cb_marcar_lote_descargado,
                key="dl_lote_zip"
            )
            if cols_lote[idx_vac].button("🧹 Vaciar", use_container_width=True, key="btn_vaciar_cola_lote"):
                st.session_state.cola_actas_sesion = []
                st.session_state.ultima_acta_docx = None
                st.rerun()
        else:
            s1, s2 = st.columns([3.5, 1])
            if s2.button("🧹 Vaciar Bandeja", use_container_width=True, key="btn_vaciar_cola_1"):
                st.session_state.cola_actas_sesion = []
                st.session_state.ultima_acta_docx = None
                st.rerun()

        for ac in cola_actas:
            est_badge = "✅ Descargada" if ac.get("descargada") else "⏳ Pendiente"
            tipo_badge = "Servicios" if ac.get("es_servicios") else "Estándar"
            dest_badge = f" · 🚚 Despacho {ac.get('ciudad')}" if ac.get("rotulo_bytes") else ""
            with st.container(border=True):
                if ac.get("rotulo_bytes"):
                    q1, q2, q3, q4 = st.columns([2.3, 1.15, 1.15, 0.4])
                else:
                    q1, q2, q4 = st.columns([2.8, 1.3, 0.45])
                    q3 = None

                q1.markdown(
                    f"**{ac['id_acta']}** (`{tipo_badge}`) — **{ac['nombre']}** (CC: `{ac['cedula']}`) · `{est_badge}`{dest_badge}  \n"
                    f"<span style='font-size:0.84rem; color:#475569;'>{ac['resumen']}</span>",
                    unsafe_allow_html=True
                )
                q2.download_button(
                    label="⬇️ Acta (.DOCX)",
                    data=ac["bytes"],
                    file_name=ac["filename"],
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    type="primary" if not ac.get("descargada") else "secondary",
                    use_container_width=True,
                    on_click=_cb_marcar_acta_descargada,
                    args=(ac["id_acta"],),
                    key=f"dl_cola_{ac['id_acta']}"
                )
                if q3 is not None:
                    q3.download_button(
                        label="🏷️ Rótulo (.DOCX)",
                        data=ac["rotulo_bytes"],
                        file_name=ac["rotulo_filename"],
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        use_container_width=True,
                        key=f"dl_rot_{ac['id_acta']}"
                    )
                if q4.button("✖️", key=f"rm_cola_{ac['id_acta']}", help="Quitar de la bandeja (permanece en el historial)"):
                    st.session_state.cola_actas_sesion = [x for x in st.session_state.cola_actas_sesion if x["id_acta"] != ac["id_acta"]]
                    st.rerun()

    st.divider()
    st.markdown("#### 🗂️ Historial Permanente de Actas y Re-impresión (Individual, Lote o Rótulos)")
    if df_act.empty:
        st.info("Aún no se han emitido actas desde el sistema.")
    else:
        busq_a = st.text_input("Buscar por Cédula, Nombre, Ciudad, Fecha o ID de Acta:", placeholder="Ej: 1143928... o ACT-2026... o BOGOTA", key="busq_actas").strip()
        df_av = df_act.iloc[::-1].copy()
        if busq_a:
            df_av = df_av[
                df_av["ID_ACTA"].astype(str).str.contains(busq_a, case=False, na=False) |
                df_av["CEDULA"].astype(str).str.contains(busq_a, case=False, na=False) |
                df_av["NOMBRE_COLAB"].astype(str).str.contains(busq_a, case=False, na=False) |
                df_av["CIUDAD"].astype(str).str.contains(busq_a, case=False, na=False) |
                df_av["FECHA_ENTREGA"].astype(str).str.contains(busq_a, case=False, na=False)
            ]
        cols_act_v = [c for c in ["ID_ACTA", "FECHA_ENTREGA", "CEDULA", "NOMBRE_COLAB", "CIUDAD", "CLIENTE_CENCO", "MOTIVO_ENTREGA", "TOTAL_PRENDAS", "COSTO_TOTAL", "RESPONSABLE"] if c in df_av.columns]
        st.dataframe(df_av[cols_act_v], use_container_width=True, hide_index=True)

        if not df_av.empty:
            actas_reimp_sel = st.multiselect(
                "Selecciona 1 o varias actas del historial para re-imprimir (Acta y/o Rótulo Intermunicipal):",
                options=df_av["ID_ACTA"].tolist(),
                format_func=lambda x: f"{x} — {df_av.loc[df_av['ID_ACTA']==x, 'NOMBRE_COLAB'].values[0]} (CC: {df_av.loc[df_av['ID_ACTA']==x, 'CEDULA'].values[0]} · {df_av.loc[df_av['ID_ACTA']==x, 'CIUDAD'].values[0]})",
                key="msel_reimp_actas"
            )
            if actas_reimp_sel:
                try:
                    generadas_hist = []
                    rotulos_hist = []
                    for aid in actas_reimp_sel:
                        fila_re = df_av[df_av["ID_ACTA"] == aid].iloc[0]
                        items_re = json.loads(fila_re.get("DETALLE_JSON", "[]") or "[]")
                        mot_re = _normalizar_sin_tildes(fila_re.get("MOTIVO_ENTREGA", ""))
                        es_srv_re = ("SERVICIO" in mot_re or "PRESTACION" in mot_re)
                        b_re = generar_carta_dotacion_docx({
                            "id_acta": fila_re.get("ID_ACTA", ""),
                            "es_servicios": es_srv_re,
                            "nombre_colab": fila_re.get("NOMBRE_COLAB", ""),
                            "cedula": fila_re.get("CEDULA", ""),
                            "area": fila_re.get("AREA", "OPERATIVA"),
                            "responsable": fila_re.get("RESPONSABLE", "CAMILO BERRIO"),
                            "periodo_dotacion": fila_re.get("PERIODO_DOTACION", ""),
                            "fecha_ingreso": fila_re.get("FECHA_INGRESO", date.today()),
                            "fecha_entrega": fila_re.get("FECHA_ENTREGA", date.today())
                        }, items_re)
                        pref_r = "CARTA_DOTACION_SERVICIOS" if es_srv_re else "CARTA_ENTREGA_DOTACION"
                        generadas_hist.append({
                            "filename": f"{pref_r}_{fila_re.get('CEDULA','')}_{aid}.docx",
                            "bytes": b_re
                        })
                        ciu_re = str(fila_re.get("CIUDAD", "")).strip().upper()
                        if requiere_despacho_intermunicipal(ciu_re) and obtener_ruta_plantilla_rotulo():
                            obs_re = str(fila_re.get("OBSERVACIONES", ""))
                            m_tel = re.search(r"Tel:\s*([0-9+\-\s]{7,15})", obs_re)
                            tel_re = m_tel.group(1).strip() if m_tel else "N/R"
                            b_rot = generar_rotulo_despacho_docx({
                                "ciudad_destino": ciu_re,
                                "nombre_colab": fila_re.get("NOMBRE_COLAB", ""),
                                "cedula": fila_re.get("CEDULA", ""),
                                "celular": tel_re,
                                "referencia": f"ACTA {aid}"
                            })
                            ciu_sl = re.sub(r"[^A-Z0-9]+", "_", _normalizar_sin_tildes(ciu_re)).strip("_")
                            rotulos_hist.append({"filename": f"ROTULO_DESPACHO_{ciu_sl}_{fila_re.get('CEDULA','')}_{aid}.docx", "bytes": b_rot})

                    if len(generadas_hist) == 1:
                        if rotulos_hist:
                            r_c1, r_c2 = st.columns(2)
                            r_c1.download_button(
                                f"⬇️ Re-descargar {generadas_hist[0]['filename']}",
                                data=generadas_hist[0]["bytes"],
                                file_name=generadas_hist[0]["filename"],
                                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                                type="primary", use_container_width=True, key="btn_dl_reimp_1"
                            )
                            r_c2.download_button(
                                f"🏷️ Re-descargar Rótulo Despacho (.DOCX)",
                                data=rotulos_hist[0]["bytes"],
                                file_name=rotulos_hist[0]["filename"],
                                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                                use_container_width=True, key="btn_dl_reimp_rot_1"
                            )
                        else:
                            st.download_button(
                                f"⬇️ Re-descargar {generadas_hist[0]['filename']}",
                                data=generadas_hist[0]["bytes"],
                                file_name=generadas_hist[0]["filename"],
                                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                                type="primary", use_container_width=True, key="btn_dl_reimp_1"
                            )
                    else:
                        cols_rh = st.columns(3) if rotulos_hist else st.columns(2)
                        cols_rh[0].download_button(
                            f"🖨️ Imprimir {len(generadas_hist)} Actas en 1 Word",
                            data=combinar_actas_docx([g["bytes"] for g in generadas_hist]),
                            file_name=f"REIMPRESION_LOTE_{len(generadas_hist)}_ACTAS_{date.today().strftime('%Y%m%d')}.docx",
                            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                            type="primary", use_container_width=True, key="btn_dl_reimp_merged"
                        )
                        if rotulos_hist:
                            cols_rh[1].download_button(
                                f"🏷️ Imprimir {len(rotulos_hist)} Rótulos en 1 Word",
                                data=combinar_actas_docx([r["bytes"] for r in rotulos_hist]),
                                file_name=f"REIMPRESION_ROTULOS_{len(rotulos_hist)}_{date.today().strftime('%Y%m%d')}.docx",
                                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                                use_container_width=True, key="btn_dl_reimp_rot_merged"
                            )
                            cols_rh[2].download_button(
                                f"📦 Descargar Todo (.ZIP)",
                                data=empaquetar_actas_zip(generadas_hist + rotulos_hist),
                                file_name=f"REIMPRESION_COMPLETA_{date.today().strftime('%Y%m%d')}.zip",
                                mime="application/zip", use_container_width=True, key="btn_dl_reimp_zip"
                            )
                        else:
                            cols_rh[1].download_button(
                                f"📦 Descargar {len(generadas_hist)} Actas (.ZIP)",
                                data=empaquetar_actas_zip(generadas_hist),
                                file_name=f"REIMPRESION_ACTAS_{date.today().strftime('%Y%m%d')}.zip",
                                mime="application/zip", use_container_width=True, key="btn_dl_reimp_zip"
                            )
                except Exception as e:
                    st.warning(f"No se pudieron regenerar los documentos seleccionados: {e}")

# ==============================================================================
# PESTAÑA 3: INGRESOS DE MERCANCÍA Y FACTURAS DE PROVEEDORES
# ==============================================================================
def _preparar_grupos_skus(df_base, filtro_gen="Todos"):
    """Filtra por género y agrupa SKUs por artículo con el mismo orden corporativo de Entregas."""
    df_f = df_base.copy()
    if filtro_gen == "Hombre":
        df_f = df_f[df_f["GENERO"].isin(["HOMBRE", "UNISEX"])]
    elif filtro_gen == "Mujer":
        df_f = df_f[df_f["GENERO"].isin(["MUJER", "UNISEX"])]
    elif filtro_gen == "Unisex / Otros":
        df_f = df_f[df_f["GENERO"] == "UNISEX"]

    df_f["_GRUPO"] = df_f.apply(
        lambda r: f"{r['PRENDA']}" if str(r["GENERO"]).upper() == "UNISEX" else f"{r['PRENDA']} ({r['GENERO']})",
        axis=1
    )
    df_f["_ORDEN"] = df_f.apply(lambda r: _orden_grupo_prenda(r["PRENDA"], r["GENERO"]), axis=1)
    grupos_meta = (
        df_f[["_GRUPO", "PRENDA", "GENERO", "CATEGORIA", "_ORDEN"]]
        .drop_duplicates(subset=["_GRUPO"])
        .sort_values(by=["_ORDEN", "_GRUPO"])
    )
    return df_f, grupos_meta

def _parse_num_factura(s):
    if s is None:
        return 0.0
    txt = re.sub(r"[^0-9.,]", "", str(s))
    while txt.endswith(".") or txt.endswith(","):
        txt = txt[:-1]
    if "," in txt and "." in txt:
        if txt.rfind(",") > txt.rfind("."):
            txt = txt.replace(".", "").replace(",", ".")
        else:
            txt = txt.replace(",", "")
    elif "," in txt:
        parts = txt.split(",")
        if len(parts[-1]) == 2:
            txt = txt.replace(",", ".")
        else:
            txt = txt.replace(",", "")
    try:
        return float(txt)
    except Exception:
        return 0.0

def _ocr_imagen_nube_o_local(raw_bytes, filename="factura.jpg", mime_type="image/jpeg"):
    """
    Extrae texto de una foto o PDF escaneado sin saturar memoria en Streamlit Cloud:
    1. Si existe GEMINI_API_KEY en Secrets, usa Gemini Vision.
    2. Si no, usa OCR.space API (nivel gratuito) o pytesseract/easyocr si están instalados localmente.
    """
    # Comprimir imagen si es muy pesada para envío rápido
    img_bytes = raw_bytes
    img_mime = mime_type
    img_name = filename
    if PIL_OK and mime_type.startswith("image/"):
        try:
            im = Image.open(io.BytesIO(raw_bytes))
            if im.mode in ("RGBA", "P"):
                im = im.convert("RGB")
            im.thumbnail((1800, 1800))
            buf = io.BytesIO()
            im.save(buf, format="JPEG", quality=85, optimize=True)
            img_bytes = buf.getvalue()
            img_mime = "image/jpeg"
            img_name = os.path.splitext(filename)[0] + ".jpg"
        except Exception:
            pass

    # Opción 1: Gemini Vision (si está configurado en Secrets)
    gem_key = st.secrets.get("GEMINI_API_KEY", "")
    if gem_key:
        try:
            b64_img = base64.b64encode(img_bytes).decode("utf-8")
            url_g = f"https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key={gem_key}"
            payload_g = {
                "contents": [{
                    "parts": [
                        {"text": "Transcribe literalmente todo el texto, códigos, tallas, cantidades, precios unitarios y totales de esta factura en formato tabular claro sin omitir líneas."},
                        {"inline_data": {"mime_type": img_mime, "data": b64_img}}
                    ]
                }]
            }
            rg = requests.post(url_g, json=payload_g, timeout=45)
            if rg.status_code == 200:
                dg = rg.json()
                txt_g = dg["candidates"][0]["content"]["parts"][0]["text"]
                if txt_g.strip():
                    return txt_g, "Gemini Vision OCR"
        except Exception:
            pass

    # Opción 2: OCR.space API (gratuita, sin dependencias pesadas en Streamlit Cloud)
    try:
        ocr_key = st.secrets.get("OCR_SPACE_API_KEY", "helloworld")
        resp_o = requests.post(
            "https://api.ocr.space/parse/image",
            files={"file": (img_name, img_bytes, img_mime)},
            data={"apikey": ocr_key, "language": "spa", "isTable": "true", "OCREngine": "2"},
            timeout=45
        )
        if resp_o.status_code == 200:
            do = resp_o.json()
            parsed_list = do.get("ParsedResults") or []
            txt_o = "\n".join(p.get("ParsedText", "") for p in parsed_list).strip()
            if txt_o:
                return txt_o, "OCR.space (Nube)"
    except Exception:
        pass

    # Opción 3: Fallback local si corre en PC con pytesseract o easyocr
    if PIL_OK and mime_type.startswith("image/"):
        try:
            import pytesseract
            im = Image.open(io.BytesIO(img_bytes))
            txt_t = pytesseract.image_to_string(im, lang="spa")
            if txt_t.strip():
                return txt_t, "Tesseract Local"
        except Exception:
            pass

    return "", "Sin texto OCR"

def _extraer_texto_soporte_factura(uploaded_file):
    """
    Lee el texto de una factura digital PDF (instantáneo y 100% exacto) o ejecuta OCR si es foto/escaneo.
    Retorna (texto_extraido, metodo_usado).
    """
    raw_bytes = uploaded_file.getvalue()
    fname = uploaded_file.name
    mime = uploaded_file.type or ""

    if fname.lower().endswith(".pdf") or "pdf" in mime.lower():
        txt_pdf = ""
        if PDFPLUMBER_OK:
            try:
                with pdfplumber.open(io.BytesIO(raw_bytes)) as pdf:
                    txt_pdf = "\n".join(p.extract_text() or "" for p in pdf.pages).strip()
            except Exception:
                txt_pdf = ""
        if not txt_pdf and PYPDF_OK:
            try:
                reader = PdfReader(io.BytesIO(raw_bytes))
                txt_pdf = "\n".join(p.extract_text() or "" for p in reader.pages).strip()
            except Exception:
                txt_pdf = ""
        if len(txt_pdf) >= 40:
            return txt_pdf, "PDF Digital (Exacto)"
        # Si el PDF es un escaneo sin capa de texto, enviarlo a OCR
        txt_ocr, met_ocr = _ocr_imagen_nube_o_local(raw_bytes, filename=fname, mime_type="application/pdf")
        return txt_ocr, met_ocr

    return _ocr_imagen_nube_o_local(raw_bytes, filename=fname, mime_type=mime or "image/jpeg")

def _parsear_factura_sergem(raw_text):
    """
    Interpreta el texto extraído de facturas de proveedores de SERGEM:
    - BELLATELA S.A.S. (Telas Oxford y Minimatt)
    - DISTRIDOSE S.A.S. (Corte/Confección Maquila y Pantalón Ribete)
    - DOTAKONDOR S.A.S. (Botas de Seguridad Caña Baja y Alta 8")
    - Proveedores generales (extracción genérica por descripción/talla/cantidad/valor)
    """
    txt_up = str(raw_text or "").upper()
    res = {
        "proveedor": "",
        "nit": "",
        "tipo_doc": "Factura Electrónica",
        "num_factura": "",
        "fecha": "",
        "iva_pct": 19,
        "retefuente_pct": 0.0,
        "reteica_mil": 0.0,
        "nota_sin_tallas": "",
        "es_tela": False,
        "telas": [],
        "items": [],
        "subtotal_pdf": 0.0
    }

    # Extracción transversal de retenciones si aparecen en el resumen de la factura
    m_rf_gen = re.search(r"RETEFUENTE[\s|:=]+(\d+(?:[.,]\d+)?)\s*%", txt_up)
    if m_rf_gen:
        try:
            res["retefuente_pct"] = float(m_rf_gen.group(1).replace(",", "."))
        except Exception:
            pass
    m_ri_gen = re.search(r"RETEICA[\s|:=]+(\d+(?:[.,]\d+)?)\b", txt_up)
    if m_ri_gen:
        try:
            val_ri = float(m_ri_gen.group(1).replace(",", "."))
            if 0.1 <= val_ri <= 25.0:
                res["reteica_mil"] = val_ri
        except Exception:
            pass

    # 1. BELLATELA S.A.S. (TELAS)
    if "800138082" in txt_up or "BELLATELA" in txt_up:
        res["proveedor"] = "BELLATELA S.A.S. (TELAS)"
        res["nit"] = "800138082-1"
        res["es_tela"] = True

        m_fac = re.search(r"NUMERO:\s*([A-Z0-9\-]+)", txt_up)
        if m_fac:
            res["num_factura"] = m_fac.group(1).strip()

        m_fec = re.search(r"FECHA DE EMISION:\s*(\d{4})-([A-Z]{3})-(\d{2})", txt_up)
        meses_map = {"ENE":"01","FEB":"02","MAR":"03","ABR":"04","MAY":"05","JUN":"06","JUL":"07","AGO":"08","SEP":"09","OCT":"10","NOV":"11","DIC":"12"}
        if m_fec and m_fec.group(2) in meses_map:
            res["fecha"] = f"{m_fec.group(1)}-{meses_map[m_fec.group(2)]}-{m_fec.group(3)}"

        acum_tela = {}
        for m in re.finditer(r"(\d{3})\s+(\d{6})\s+([A-Z0-9\s]+?)\s+\d{2}\s+([\d.,]+)\s+MTS\s+([\d.,]+)\s+[\d.,]+\s+([\d.,]+)", txt_up):
            cod = m.group(2)
            desc = re.sub(r"\s+", " ", m.group(3)).strip()
            mts = _parse_num_factura(m.group(4))
            base_lin = _parse_num_factura(m.group(6))
            tipo_t = "OXFORD" if ("OXFORD" in desc or cod == "094309") else ("MINIMATT" if ("MINIMATT" in desc or cod == "087866") else desc)
            if tipo_t not in acum_tela:
                acum_tela[tipo_t] = {"cod": cod, "desc": desc, "tipo_tela": tipo_t, "metros": 0.0, "base_sin_iva": 0.0}
            acum_tela[tipo_t]["metros"] = round(acum_tela[tipo_t]["metros"] + mts, 3)
            acum_tela[tipo_t]["base_sin_iva"] = round(acum_tela[tipo_t]["base_sin_iva"] + base_lin, 2)

        for t_info in acum_tela.values():
            t_info["precio_m_sin_iva"] = round(t_info["base_sin_iva"] / t_info["metros"], 2) if t_info["metros"] > 0 else 0.0
            res["telas"].append(t_info)

        res["subtotal_pdf"] = sum(x["base_sin_iva"] for x in res["telas"])
        return res

    # 2. DOTAKONDOR S.A.S. (CALZADO)
    if "800204486" in txt_up or "DOTAKONDOR" in txt_up or "CALZADOKONDOR" in txt_up:
        res["proveedor"] = "DOTAKONDOR S.A.S. (CALZADO)"
        res["nit"] = "800204486-4"

        # Buscar primero el consecutivo real EMED (funciona tanto en PDF digital como en escaneos OCR)
        m_emed = re.search(r"\b(EMED\s*[\-]?\s*\d+)\b", txt_up)
        if m_emed:
            res["num_factura"] = re.sub(r"\s+", " ", m_emed.group(1)).strip()
        else:
            m_fac = re.search(r"FACTURA ELECTR[ÓO]NICA DE VENTA\s+([A-Z0-9\s\-]+?)\n", txt_up)
            if m_fac and re.search(r"\d", m_fac.group(1)):
                res["num_factura"] = re.sub(r"\s+", " ", m_fac.group(1)).strip()

        m_fec = re.search(r"(\d{2})/(\d{2})/(\d{4})\s+\d{2}:\d{2}:\d{2}", txt_up)
        if not m_fec:
            m_fec = re.search(r"FECHA\s*EMISI[ÓO]N[^\d]{0,60}(\d{2})/(\d{2})/(\d{4})", txt_up)
        if not m_fec:
            m_fec = re.search(r"(\d{2})/(\d{2})/(\d{4})", txt_up)
        if m_fec:
            res["fecha"] = f"{m_fec.group(3)}-{m_fec.group(2)}-{m_fec.group(1)}"

        acum_kon = {}
        # Paso A: Formato digital limpio (una línea por ítem), validando cuadre cant * vr_unit == vr_total
        hits_digital = list(re.finditer(r"(?:^|\n)\s*(\d{1,2})\s+(1725500|1731501|\d{7})\s+(\d{2})\s+(.+?)\s+(\d+)\s+([\d.,]+)\s+(19|0|5)\s+([\d.,]+)\s+([\d.,]+)", txt_up))
        zona_chk = re.split(r"\b(?:CUFE|TOTAL\s+CANTIDADES)\b", txt_up, maxsplit=1)[0]
        total_refs_kon = len(re.findall(r"(?<![\d])(?:[1IL])?(1725500|1731501)(?!\d)", zona_chk))
        if hits_digital and (total_refs_kon == 0 or len(hits_digital) >= total_refs_kon):
            cuadre_ok = True
            for m in hits_digital:
                cod = m.group(2)
                talla = m.group(3).strip()
                desc = m.group(4).strip()
                cant = int(m.group(5))
                vr_unit = int(round(_parse_num_factura(m.group(6))))
                vr_tot = round(_parse_num_factura(m.group(9)))
                if vr_unit > 0 and vr_tot > 0 and abs(cant * vr_unit - vr_tot) > max(200, vr_unit * 0.02):
                    cuadre_ok = False
                    break

                if cod == "1731501" or "ALTA" in desc or "8 PULGADAS" in desc:
                    sku = f"BOT-H-{talla}"
                    prenda = "BOTAS SEGURIDAD"
                    genero = "HOMBRE"
                else:
                    sku = f"BCB-U-{talla}"
                    prenda = "BOTAS CAÑA BAJA"
                    genero = "UNISEX"

                if sku not in acum_kon:
                    acum_kon[sku] = {
                        "sku": sku, "prenda": prenda, "genero": genero, "talla": talla,
                        "cantidad": 0, "cant_maquila": 0, "subtotal_maq_o_comp": 0.0,
                        "costo_unitario": vr_unit, "modalidad": "COMPRA_DIRECTA"
                    }
                acum_kon[sku]["cantidad"] += cant
                acum_kon[sku]["subtotal_maq_o_comp"] += cant * vr_unit
            if not cuadre_ok:
                acum_kon = {}

        # Paso B: Respaldo tolerante a OCR (CamScanner, OCR.space con tabulaciones, Gemini Vision con '|', saltos de línea)
        if not acum_kon:
            norm_kon = txt_up.replace("\r", "\n").replace("\t", " | ")
            # Unir celdas partidas con '|' en una sola línea lógica por fila
            norm_kon = re.sub(r"\s*\n\s*\|\s*", " | ", norm_kon)
            # Limitar la búsqueda a la tabla de ítems (antes de CUFE / totales si existen)
            zona_items = re.split(r"\b(?:CUFE|TOTAL\s+CANTIDADES)\b", norm_kon, maxsplit=1)[0]
            # Encontrar cada referencia (permitiendo un dígito/letra extra por ruido OCR delante de 1725500/1731501)
            code_hits = list(re.finditer(r"(?<![\d])(?:[1IL])?(1725500|1731501)(?!\d)", zona_items))
            for idx_h, mh in enumerate(code_hits):
                cod = mh.group(1)
                start_seg = mh.end()
                end_seg = code_hits[idx_h + 1].start() if idx_h + 1 < len(code_hits) else min(len(zona_items), start_seg + 280)
                seg = zona_items[start_seg:end_seg]
                # Quitar número de fila (SEC) del siguiente registro si quedó pegado al final del segmento
                seg = re.sub(r"\n\s*\d{1,2}[-.]?\s*[|]?\s*$", "", seg)

                # Talla: primer número de 2 dígitos en rango de calzado (33 a 48)
                m_tal = re.search(r"^[\s|\-.,:]{0,12}(3[3-9]|4[0-8])(?!\d)", seg)
                if not m_tal:
                    continue
                talla = m_tal.group(1)
                resto_seg = seg[m_tal.end():]

                # Extraer todos los tokens numéricos que siguen a 'PAR' (o a la descripción)
                m_par = re.search(r"\bPAR\b|P\s*NAERGRO", resto_seg)
                cola_num = resto_seg[m_par.end():] if m_par else resto_seg
                raw_nums = re.findall(r"\d[\d.,]*", cola_num)
                vals_num = []
                for rn in raw_nums:
                    v = _parse_num_factura(rn)
                    if v > 0:
                        vals_num.append((rn, v))

                # Detectar precio unitario dinámicamente (primera cifra monetaria razonable para botas)
                default_unit = 88823 if cod == "1725500" else 108112
                vr_unit = None
                idx_unit = None
                for i_v, (rn, v) in enumerate(vals_num):
                    if 55000 <= v <= 260000 and ("." in rn or "," in rn) and abs(v - round(v)) < 0.01:
                        vr_unit = int(round(v))
                        idx_unit = i_v
                        break
                if vr_unit is None:
                    vr_unit = default_unit

                # Determinar cantidad: buscar de atrás hacia adelante el VALOR TOTAL que sea múltiplo limpio de vr_unit
                # (ignora números pequeños de fila SEC o la columna de IVA y corrige ruido OCR como '101', '2/', '10/')
                cant = None
                for i_rev in range(len(vals_num) - 1, -1, -1):
                    if idx_unit is not None and i_rev == idx_unit:
                        continue
                    rn, v = vals_num[i_rev]
                    if v >= vr_unit * 0.95:
                        q_est = int(round(v / vr_unit))
                        if q_est >= 1 and abs(q_est * vr_unit - v) <= max(200.0, vr_unit * 0.015):
                            cant = q_est
                            break
                if cant is None and len(vals_num) >= 2:
                    # Si hay una sola unidad y el total coincide con el unitario
                    if any(abs(v - vr_unit) <= 50 and i_v != idx_unit for i_v, (_, v) in enumerate(vals_num)):
                        cant = 1
                if cant is None and idx_unit is not None and idx_unit >= 1:
                    q_raw = int(round(vals_num[idx_unit - 1][1]))
                    if 1 <= q_raw <= 500:
                        cant = q_raw
                if cant is None:
                    m_q_fb = re.search(r"^[\s|.\-]*(\d{1,3})", cola_num)
                    cant = int(m_q_fb.group(1)) if m_q_fb else 1

                if cod == "1731501" or "ALTA" in resto_seg[:70] or "8 PULG" in resto_seg[:70] or "8'PULG" in resto_seg[:70]:
                    sku = f"BOT-H-{talla}"
                    prenda = "BOTAS SEGURIDAD"
                    genero = "HOMBRE"
                else:
                    sku = f"BCB-U-{talla}"
                    prenda = "BOTAS CAÑA BAJA"
                    genero = "UNISEX"

                if sku not in acum_kon:
                    acum_kon[sku] = {
                        "sku": sku, "prenda": prenda, "genero": genero, "talla": talla,
                        "cantidad": 0, "cant_maquila": 0, "subtotal_maq_o_comp": 0.0,
                        "costo_unitario": vr_unit, "modalidad": "COMPRA_DIRECTA"
                    }
                acum_kon[sku]["cantidad"] += cant
                acum_kon[sku]["subtotal_maq_o_comp"] += cant * vr_unit

        res["items"] = list(acum_kon.values())
        res["subtotal_pdf"] = sum(x["subtotal_maq_o_comp"] for x in res["items"])
        return res

    # 3. DISTRIDOSE S.A.S. (CONFECCIÓN / RIBETE)
    if "900,606,587" in txt_up or "900606587" in txt_up or "DISTRIDOSE" in txt_up:
        res["proveedor"] = "DISTRIDOSE S.A.S. (CONFECCIÓN)"
        res["nit"] = "900.606.587-8"

        m_fac = re.search(r"N[°º]\s*([A-Z0-9\-]+)", txt_up)
        if m_fac:
            res["num_factura"] = m_fac.group(1).strip()

        m_fec = re.search(r"FECHA\s+(\d{2})/(\d{2})/(\d{4})", txt_up)
        if m_fec:
            res["fecha"] = f"{m_fec.group(3)}-{m_fec.group(2)}-{m_fec.group(1)}"

        acum_items = {}
        pattern_item = re.compile(
            r"(?:^|\n)\s*(\d{1,2})\s+(\d{7,10})\s+(910|912|037|\d{3})\s+(.+?)(?=(?:\n\s*\d{1,2}\s+\d{7,10}\s+\d{3}\s+)|\nDESPACHO A|\Z)",
            re.DOTALL
        )
        for m in pattern_item.finditer(txt_up):
            cod = m.group(3).strip()
            bloque = m.group(4)

            m_num = re.search(r"([\d.,]+)\s+([\d.,]+)\s+[\d.,]+\s+(\d{1,2}(?:\.\d+)?)\s+[\d.,]+\s+([\d.,]+)", bloque)
            if not m_num:
                continue
            vr_unit = _parse_num_factura(m_num.group(1))
            cant = int(round(_parse_num_factura(m_num.group(2))))

            m_talla = re.search(r"TALLA:\s*([A-Z0-9]+)", bloque)
            talla = m_talla.group(1).strip() if m_talla else "UNICA"

            es_dama = any(w in bloque for w in ["DAMA", "MUJER", "BLUSA"])
            gen = "MUJER" if es_dama else "HOMBRE"

            if cod == "910" or "CAMISA" in bloque or "BLUSA" in bloque:
                sku = f"CAM-{'M' if es_dama else 'H'}-{talla}"
                prenda = "CAMISA OPERATIVA"
                modalidad = "MAQUILA_CAMISA"
            elif cod == "037" or "RIBETE" in bloque:
                sku = f"PAN-{'M' if es_dama else 'H'}-{talla}"
                prenda = "PANTALON OPERATIVO"
                modalidad = "TERMINADO_RIBETE"
            else:
                sku = f"PAN-{'M' if es_dama else 'H'}-{talla}"
                prenda = "PANTALON OPERATIVO"
                modalidad = "MAQUILA_PANTALON"

            key_it = (sku, modalidad)
            if key_it not in acum_items:
                acum_items[key_it] = {
                    "sku": sku, "prenda": prenda, "genero": gen, "talla": talla,
                    "cantidad": 0, "subtotal_sin_iva": 0.0, "costo_unitario": round(vr_unit), "modalidad": modalidad
                }
            acum_items[key_it]["cantidad"] += cant
            acum_items[key_it]["subtotal_sin_iva"] += cant * vr_unit

        by_sku = {}
        for (sku, mod), it in acum_items.items():
            if sku not in by_sku:
                by_sku[sku] = {
                    "sku": sku, "prenda": it["prenda"], "genero": it["genero"], "talla": it["talla"],
                    "cantidad": 0, "subtotal_maq_o_comp": 0.0, "cant_maquila": 0, "modalidad": mod
                }
            by_sku[sku]["cantidad"] += it["cantidad"]
            by_sku[sku]["subtotal_maq_o_comp"] += it["subtotal_sin_iva"]
            if mod.startswith("MAQUILA"):
                by_sku[sku]["cant_maquila"] += it["cantidad"]
            else:
                by_sku[sku]["modalidad"] = "MIXTO_MAQUILA_RIBETE" if by_sku[sku]["cant_maquila"] > 0 else mod

        for sku, it in by_sku.items():
            it["costo_unitario"] = round(it["subtotal_maq_o_comp"] / it["cantidad"])
            res["items"].append(it)

        res["subtotal_pdf"] = sum(x["subtotal_maq_o_comp"] for x in res["items"])
        return res

    # 3B. DOTACIONES BURCOA S.A.S.
    if "901047003" in txt_up or "901.047.003" in txt_up or "BURCOA" in txt_up:
        res["proveedor"] = "DOTACIONES BURCOA S.A.S."
        res["nit"] = "901.047.003-3"

        m_fev = re.search(r"\b(FEV\s*[\-]?\s*\d+)\b", txt_up)
        if m_fev:
            res["num_factura"] = re.sub(r"\s+", " ", m_fev.group(1)).strip()

        m_fec_b = re.search(r"(\d{2})/(\d{2})/(\d{4})", txt_up)
        if m_fec_b:
            res["fecha"] = f"{m_fec_b.group(3)}-{m_fec_b.group(2)}-{m_fec_b.group(1)}"

        # Detectar si la línea agrupa prendas sin desglose de tallas (ej. CAMISA OXFORD ML M131021 | 73.00 | 44,000.00)
        m_lin_b = re.search(r"(CAMISA[^\n]{0,60}|PANTAL[ÓO]N[^\n]{0,60})\s+(\d+(?:[.,]\d+)?)\s+([\d.,]+)", txt_up)
        if m_lin_b:
            desc_b = re.sub(r"\s+", " ", m_lin_b.group(1)).strip()
            q_b = int(round(_parse_num_factura(m_lin_b.group(2))))
            u_b = int(round(_parse_num_factura(m_lin_b.group(3))))
            res["subtotal_pdf"] = float(q_b * u_b)
            res["nota_sin_tallas"] = (
                f"La factura {res['num_factura'] or ''} agrupa **{q_b}x {desc_b}** @ {fmt_cop(u_b)} sin IVA **sin desglose de tallas**. "
                "Marca manualmente la distribución por talla en la columna derecha (se aplicará Retefuente y ReteICA si ya quedaron detectadas)."
            )
        return res

    # 4. EXTRACTOR GENÉRICO PARA OTROS PROVEEDORES (NIT / N° FACTURA / FECHA)
    m_nit_g = re.search(r"NIT[:.\s]*([\d.,\-]+)", txt_up)
    if m_nit_g:
        res["nit"] = m_nit_g.group(1).strip()
    m_fac_g = re.search(r"(?:FACTURA|N[°º]|NUMERO)[:.\s]*([A-Z0-9\-]{3,20})", txt_up)
    if m_fac_g:
        res["num_factura"] = m_fac_g.group(1).strip()
    return res

def _prorratear_tela_sobre_confeccion(items_conf, base_ox_sin_iva=0.0, base_mm_sin_iva=0.0, modo="tecnico_por_talla"):
    """
    Prorratea automáticamente la factura de tela (Bellatela, sin IVA) sobre las prendas
    confeccionadas en maquila (Distridose) usando el consumo técnico por talla (BOM + 0,06 m protector).
    """
    bom_map = {x[0]: x for x in BOM_TELAS_CATALOGO}
    peso_ox_tot = 0.0
    peso_mm_tot = 0.0

    for it in items_conf:
        q_maq = int(it.get("cant_maquila", 0))
        if q_maq <= 0:
            it["_peso_ox"] = 0.0
            it["_peso_mm"] = 0.0
            continue
        sku = it["sku"]
        b_info = bom_map.get(sku)
        if modo == "tecnico_por_talla" and b_info:
            mts_u = float(b_info[3]) + (PROTECTOR_CAMISA_METROS if b_info[5] == "CAMISA" else 0.0)
        else:
            mts_u = 1.0

        if sku.startswith("CAM-"):
            it["_peso_ox"] = q_maq * mts_u
            it["_peso_mm"] = 0.0
            peso_ox_tot += it["_peso_ox"]
        elif sku.startswith("PAN-"):
            it["_peso_ox"] = 0.0
            it["_peso_mm"] = q_maq * mts_u
            peso_mm_tot += it["_peso_mm"]
        else:
            it["_peso_ox"] = 0.0
            it["_peso_mm"] = 0.0

    resultado = []
    for it in items_conf:
        nuevo = dict(it)
        asig_tela = 0.0
        if peso_ox_tot > 0 and it["_peso_ox"] > 0 and base_ox_sin_iva > 0:
            asig_tela += base_ox_sin_iva * (it["_peso_ox"] / peso_ox_tot)
        if peso_mm_tot > 0 and it["_peso_mm"] > 0 and base_mm_sin_iva > 0:
            asig_tela += base_mm_sin_iva * (it["_peso_mm"] / peso_mm_tot)

        tot_final_sku = float(it.get("subtotal_maq_o_comp", 0.0)) + asig_tela
        cant_tot = max(1, int(it["cantidad"]))
        nuevo["tela_asignada_sin_iva"] = round(asig_tela)
        nuevo["costo_unitario"] = int(round(tot_final_sku / cant_tot))
        resultado.append(nuevo)
    return resultado


def _siguiente_id_proveedor(df_prv_in):
    """Genera el siguiente código PRV-XXX consecutivo leyendo la hoja Proveedores."""
    max_num = 0
    if df_prv_in is not None and not df_prv_in.empty and "ID_PROV" in df_prv_in.columns:
        for val in df_prv_in["ID_PROV"].astype(str):
            m = re.search(r"(\d+)", val)
            if m:
                n = int(m.group(1))
                if n > max_num:
                    max_num = n
    return f"PRV-{max_num + 1:03d}"

def _proveedor_existe_en_maestra(df_prv_in, razon_social, nit_str=""):
    """Verifica si el proveedor ya existe por NIT (normalizado) o por Razón Social."""
    if df_prv_in is None or df_prv_in.empty:
        return False
    nit_norm = re.sub(r"[^0-9]", "", str(nit_str or ""))
    rs_norm = re.sub(r"\s+", " ", str(razon_social or "").strip().upper())
    if nit_norm and "NIT" in df_prv_in.columns:
        for existing_nit in df_prv_in["NIT"].astype(str):
            ex_n = re.sub(r"[^0-9]", "", existing_nit)
            if ex_n and (ex_n == nit_norm or (len(nit_norm) >= 8 and ex_n.startswith(nit_norm[:9]))):
                return True
    if rs_norm and "RAZON_SOCIAL" in df_prv_in.columns:
        for existing_rs in df_prv_in["RAZON_SOCIAL"].astype(str):
            if re.sub(r"\s+", " ", existing_rs.strip().upper()) == rs_norm:
                return True
    return False

def _limpiar_formulario_compra():
    old_n = st.session_state.get("com_form_nonce", 0)
    prefijos = (
        f"com_prov_{old_n}", f"com_prov_otro_{old_n}", f"com_nit_otro_{old_n}",
        f"com_nit_sel_{old_n}", f"com_tdoc_{old_n}", f"com_nfac_{old_n}",
        f"com_frec_{old_n}", f"com_req_asoc_{old_n}", f"com_iva_{old_n}",
        f"com_retf_{old_n}", f"com_reica_{old_n}", f"com_file_{old_n}", f"com_obs_{old_n}",
        f"cchk_{old_n}_", f"cqty_{old_n}_", f"ccst_{old_n}_", f"cuni_{old_n}_"
    )
    for k in list(st.session_state.keys()):
        if k.startswith(prefijos):
            del st.session_state[k]
    st.session_state.carrito_compra = []
    st.session_state.ocr_ultimo_resumen = None
    st.session_state.com_form_nonce = old_n + 1

def _guardar_borrador_conteo_respaldo(datos_borrador):
    """Guarda el borrador del conteo fisico en session_state y query_params."""
    st.session_state.cf_borrador_guardado = datos_borrador
    try:
        raw_j = json.dumps(datos_borrador, ensure_ascii=False).encode("utf-8")
        b64_d = base64.urlsafe_b64encode(raw_j).decode("ascii")
        if len(b64_d) < 3500:
            st.query_params["cf_draft"] = b64_d
    except Exception:
        pass

def _cargar_borrador_conteo_respaldo():
    """Recupera borrador del conteo desde session_state o query_params."""
    if st.session_state.get("cf_borrador_guardado"):
        return st.session_state.cf_borrador_guardado
    try:
        b64_d = st.query_params.get("cf_draft", "")
        if b64_d:
            raw_j = base64.urlsafe_b64decode(str(b64_d).encode("ascii")).decode("utf-8")
            obj = json.loads(raw_j)
            if isinstance(obj, dict):
                st.session_state.cf_borrador_guardado = obj
                return obj
    except Exception:
        pass
    return None

def _limpiar_borrador_conteo():
    st.session_state.cf_borrador_guardado = None
    st.session_state.cf_confirmar_envio = False
    try:
        if "cf_draft" in st.query_params:
            del st.query_params["cf_draft"]
    except Exception:
        pass

def _limpiar_formulario_devolucion():
    old_n = st.session_state.get("dev_form_nonce", 0)
    prefijos = (
        f"dev_ced_{old_n}", f"dev_nom_{old_n}", f"dev_ciu_{old_n}",
        f"dev_mot_{old_n}", f"dev_fec_{old_n}", f"dev_obs_{old_n}",
        f"dok_chk_{old_n}_", f"dok_qty_{old_n}_", f"dok_dst_{old_n}_", f"dok_fis_{old_n}_",
        f"dfa_chk_{old_n}_", f"dfa_qty_{old_n}_", f"dfa_val_{old_n}_"
    )
    for k in list(st.session_state.keys()):
        if k.startswith(prefijos):
            del st.session_state[k]
    st.session_state.carrito_dev_ok = []
    st.session_state.carrito_dev_falt = []
    st.session_state.dev_prefill = {}
    st.session_state.dev_form_nonce = old_n + 1

def _obtener_lotes_distridose_pendientes(df_com, df_kar, params_dict):
    """
    Identifica ingresos de Distridose / Confección registrados sin factura de tela Bellatela
    y reconstruye sus ítems desde Kardex_Movimientos.
    """
    if df_com.empty or df_kar.empty:
        return []

    lotes = []
    for _, rc in df_com.iloc[::-1].iterrows():
        id_ing = str(rc.get("ID_INGRESO", "")).strip()
        if not id_ing:
            continue
        # Si ya fue costeado con tela Bellatela en etapa 2, omitir de pendientes
        if str(params_dict.get(f"TELA_APLICADA_{id_ing}", "")).startswith("SI"):
            continue

        prov = str(rc.get("PROVEEDOR", "")).upper()
        obs = str(rc.get("OBSERVACIONES", "")).upper()
        num_fac = str(rc.get("NUM_FACTURA_REMISION", "")).strip()
        fec_rec = str(rc.get("FECHA_RECEPCION", "")).strip()[:10]
        tot_u = int(pd.to_numeric(rc.get("TOTAL_UNIDADES", 0), errors="coerce") or 0)
        sub_f = float(pd.to_numeric(rc.get("SUBTOTAL", 0), errors="coerce") or 0)

        es_distridose = ("DISTRIDOSE" in prov) and ("BELLATELA" not in prov)
        tiene_marca_pend = ("PENDIENTE TELA" in obs)
        if not (es_distridose or tiene_marca_pend):
            continue

        # Buscar líneas en Kardex asociadas a este ingreso
        df_k_sub = df_kar[
            (df_kar["TIPO_MOV"].astype(str) == "COMPRA") &
            (df_kar["DOC_REFERENCIA"].astype(str).str.strip() == num_fac)
        ].copy()
        if df_k_sub.empty:
            continue

        items_lote = []
        for _, rk in df_k_sub.iterrows():
            sku = str(rk.get("SKU", "")).strip()
            q = int(pd.to_numeric(rk.get("CANTIDAD", 0), errors="coerce") or 0)
            cu = float(pd.to_numeric(rk.get("COSTO_UNITARIO", 0), errors="coerce") or 0)
            if q <= 0 or not sku:
                continue

            # Deducir cuántas unidades del SKU fueron maquila vs Ribete terminado ($32.500)
            if sku.startswith("CAM-"):
                q_maq = q
            elif sku.startswith("PAN-"):
                if cu >= 30000:
                    q_maq = 0
                elif cu <= 22000:
                    q_maq = q
                else:
                    # Mezcla ponderada entre maquila ($15.500) y ribete ($32.500)
                    q_maq = max(0, min(q, int(round((32500.0 * q - cu * q) / 17000.0))))
            else:
                q_maq = 0

            items_lote.append({
                "sku": sku,
                "prenda": str(rk.get("PRENDA", "")).strip(),
                "talla": str(rk.get("TALLA", "")).strip(),
                "cantidad": q,
                "cant_maquila": q_maq,
                "costo_unitario": round(cu),
                "subtotal_maq_o_comp": round(q * cu)
            })

        if items_lote:
            lotes.append({
                "id_ingreso": id_ing,
                "fecha": fec_rec,
                "proveedor": str(rc.get("PROVEEDOR", "")).strip(),
                "num_factura": num_fac,
                "total_unidades": tot_u,
                "subtotal_confeccion": sub_f,
                "items": items_lote
            })
    return lotes

def render_tab_compras():
    st.subheader("🚚 Ingresos de Mercancía y Costeo de Facturas")

    lotes_pendientes = _obtener_lotes_distridose_pendientes(df_com, df_kar, PARAMS)
    badge_pend = f" ({len(lotes_pendientes)} pendiente)" if lotes_pendientes else ""

    sub_ing, sub_tela = st.tabs([
        "📥 1. Registrar Ingreso de Mercancía (Factura / Remisión)",
        f"🧵 2. Aplicar Tela (Bellatela) a Lote de Confección{badge_pend}"
    ])

    # ==========================================================================
    # SUB-TAB 1: INGRESO DE MERCANCÍA (JUAN CAMILO / BODEGA / COMPRAS)
    # ==========================================================================
    with sub_ing:
        st.caption(
            "Adjunta la factura digital (.PDF) o foto (.JPG/.PNG) para auto-rellenar proveedor, factura, tallas y cantidades. "
            "Si llega solo la factura de **Distridose**, puedes registrarla de inmediato para dar ingreso físico a bodega y luego aplicar la tela de **Bellatela** en la pestaña 2."
        )

        cnonce = st.session_state.get("com_form_nonce", 0)

        if st.session_state.get("ultimo_aviso_compra"):
            st.success(st.session_state.ultimo_aviso_compra)
            st.session_state.ultimo_aviso_compra = None

        with st.container(border=True):
            st.markdown("#### ⚡ Lectura Automática de Factura(s) (PDF / Foto)")
            soportes_up = st.file_uploader(
                "📎 Adjuntar Factura(s) en PDF o Foto (puedes subir 1 archivo —ej. Distridose o Dotakondor— o 2 juntos si ya tienes Bellatela + Distridose)",
                type=["pdf", "jpg", "jpeg", "png"],
                accept_multiple_files=True,
                key=f"com_file_{cnonce}"
            )

            if soportes_up:
                ac1, ac2, ac3 = st.columns([1.4, 1.3, 1.3])
                modo_prorr_ui = ac2.selectbox(
                    "Prorrateo de tela (si aplica):",
                    ["Técnico por talla (BOM + protector)", "Uniforme por prenda"],
                    label_visibility="collapsed",
                    key=f"com_modo_prorr_{cnonce}"
                )
                tela_manual_ox = ac3.number_input(
                    "Tela Oxford adicional sin IVA ($) (opcional)",
                    min_value=0, value=0, step=10000,
                    help="Opcional: úsalo solo si no subes el PDF de Bellatela pero quieres sumar el valor de tela aquí mismo.",
                    label_visibility="collapsed",
                    key=f"com_tel_man_{cnonce}"
                )

                if ac1.button("⚡ Leer Factura(s) y Auto-rellenar Todo", type="primary", use_container_width=True, key=f"btn_parse_fac_{cnonce}"):
                    with st.spinner("⏳ Leyendo documento(s), extrayendo tallas y calculando costos..."):
                        parsed_docs = []
                        metodos_usados = []
                        for uf in soportes_up:
                            txt_ext, met_ext = _extraer_texto_soporte_factura(uf)
                            p_doc = _parsear_factura_sergem(txt_ext)
                            p_doc["_filename"] = uf.name
                            p_doc["_metodo"] = met_ext
                            parsed_docs.append(p_doc)
                            metodos_usados.append(f"{uf.name} ({met_ext})")

                        docs_tela = [d for d in parsed_docs if d.get("es_tela")]
                        docs_prendas = [d for d in parsed_docs if not d.get("es_tela")]

                        ox_base_auto = float(tela_manual_ox)
                        mm_base_auto = 0.0
                        facs_tela_nums = []
                        for dt in docs_tela:
                            if dt.get("num_factura"):
                                facs_tela_nums.append(dt["num_factura"])
                            for t_inf in dt.get("telas", []):
                                if t_inf["tipo_tela"] == "OXFORD":
                                    ox_base_auto += float(t_inf["base_sin_iva"])
                                elif t_inf["tipo_tela"] == "MINIMATT":
                                    mm_base_auto += float(t_inf["base_sin_iva"])

                        items_finales = []
                        for dp in docs_prendas:
                            items_finales.extend(dp.get("items", []))

                        hubo_prorrateo = False
                        if items_finales and (ox_base_auto > 0 or mm_base_auto > 0):
                            modo_key = "tecnico_por_talla" if modo_prorr_ui.startswith("Técnico") else "uniforme_por_prenda"
                            items_finales = _prorratear_tela_sobre_confeccion(items_finales, ox_base_auto, mm_base_auto, modo=modo_key)
                            hubo_prorrateo = True

                        prov_lista_disp = df_prv["RAZON_SOCIAL"].tolist() if (not df_prv.empty and "RAZON_SOCIAL" in df_prv.columns) else []

                        if docs_tela and docs_prendas:
                            prov_detectado = "BELLATELA S.A.S. + DISTRIDOSE S.A.S."
                            nit_detectado = "800138082-1 / 900.606.587-8"
                            nums_p = [d["num_factura"] for d in docs_prendas if d.get("num_factura")]
                            fac_detectada = " + ".join(facs_tela_nums + nums_p)
                            fec_detectada = docs_prendas[0].get("fecha") or docs_tela[0].get("fecha")
                        elif docs_prendas:
                            d0 = docs_prendas[0]
                            prov_detectado = d0.get("proveedor", "")
                            nit_detectado = d0.get("nit", "")
                            fac_detectada = " + ".join([d["num_factura"] for d in docs_prendas if d.get("num_factura")])
                            fec_detectada = d0.get("fecha", "")
                        elif docs_tela:
                            d0 = docs_tela[0]
                            prov_detectado = d0.get("proveedor", "")
                            nit_detectado = d0.get("nit", "")
                            fac_detectada = " + ".join(facs_tela_nums)
                            fec_detectada = d0.get("fecha", "")
                        else:
                            prov_detectado, nit_detectado, fac_detectada, fec_detectada = "", "", "", ""

                        for k in list(st.session_state.keys()):
                            if k.startswith((f"cchk_{cnonce}_", f"cqty_{cnonce}_", f"ccst_{cnonce}_")):
                                del st.session_state[k]

                        if prov_detectado:
                            if prov_detectado in prov_lista_disp:
                                st.session_state[f"com_prov_{cnonce}"] = prov_detectado
                                st.session_state[f"com_nit_sel_{cnonce}"] = nit_detectado
                            else:
                                st.session_state[f"com_prov_{cnonce}"] = "Otro (escribir abajo)"
                                st.session_state[f"com_prov_otro_{cnonce}"] = prov_detectado
                                st.session_state[f"com_nit_otro_{cnonce}"] = nit_detectado

                        if fac_detectada:
                            st.session_state[f"com_nfac_{cnonce}"] = fac_detectada

                        if fec_detectada:
                            dt_p = pd.to_datetime(fec_detectada, errors="coerce")
                            if not pd.isna(dt_p):
                                st.session_state[f"com_frec_{cnonce}"] = dt_p.date()

                        rf_det = max([float(d.get("retefuente_pct", 0.0) or 0.0) for d in docs_prendas] or [0.0])
                        ri_det = max([float(d.get("reteica_mil", 0.0) or 0.0) for d in docs_prendas] or [0.0])
                        if rf_det > 0:
                            st.session_state[f"com_retf_{cnonce}"] = round(rf_det, 2)
                        if ri_det > 0:
                            st.session_state[f"com_reica_{cnonce}"] = round(ri_det, 2)
                        notas_sin_talla = [d.get("nota_sin_tallas", "") for d in docs_prendas if d.get("nota_sin_tallas")]

                        skus_validos = set(df_sku["SKU"].astype(str).tolist()) if not df_sku.empty else set()
                        skus_marcados_ok = 0
                        skus_no_hallados = []
                        for it in items_finales:
                            sk = str(it["sku"]).strip()
                            if sk in skus_validos:
                                st.session_state[f"cchk_{cnonce}_{sk}"] = True
                                st.session_state[f"cqty_{cnonce}_{sk}"] = int(it["cantidad"])
                                st.session_state[f"ccst_{cnonce}_{sk}"] = int(it["costo_unitario"])
                                skus_marcados_ok += 1
                            else:
                                skus_no_hallados.append(f"{sk} ({it['cantidad']}x)")

                        es_solo_distridose = ("DISTRIDOSE" in prov_detectado.upper() and not hubo_prorrateo)
                        nota_auto = f"Auto-leído ({', '.join(metodos_usados)})"
                        if hubo_prorrateo:
                            nota_auto += f" | Tela prorrateada: Oxford {fmt_cop(ox_base_auto)}, Minimatt {fmt_cop(mm_base_auto)}"
                        elif es_solo_distridose:
                            nota_auto += " | [PENDIENTE TELA BELLATELA]"
                        st.session_state[f"com_obs_{cnonce}"] = nota_auto

                        st.session_state.ocr_ultimo_resumen = {
                            "ok": skus_marcados_ok,
                            "total_und": sum(int(x["cantidad"]) for x in items_finales),
                            "solo_tela": (len(docs_tela) > 0 and len(docs_prendas) == 0),
                            "solo_distridose": es_solo_distridose,
                            "ox_base": ox_base_auto,
                            "mm_base": mm_base_auto,
                            "prorrateado": hubo_prorrateo,
                            "no_hallados": skus_no_hallados,
                            "notas_sin_tallas": notas_sin_talla,
                            "retefuente_pct": rf_det,
                            "reteica_mil": ri_det
                        }
                        st.rerun()

            res_ocr = st.session_state.get("ocr_ultimo_resumen")
            if res_ocr:
                if res_ocr.get("solo_tela"):
                    st.info(
                        f"🧵 Detectada factura de tela **Bellatela** (Oxford `{fmt_cop(res_ocr['ox_base'])}` + Minimatt `{fmt_cop(res_ocr['mm_base'])}` sin IVA). "
                        "Si las prendas ya ingresaron antes con factura de Distridose, ve a la pestaña **🧵 2. Aplicar Tela (Bellatela) a Lote de Confección** para cargarla allí."
                    )
                elif res_ocr.get("ok", 0) > 0:
                    if res_ocr.get("solo_distridose"):
                        st.success(
                            f"✅ **Factura Distridose leída ({res_ocr['ok']} SKUs · {res_ocr['total_und']:,} unidades).** "
                            "Guarda el ingreso ahora para sumar las unidades al stock con costo inicial de confección; luego Doña Yesenia o tú podrán cargar la factura de tela de **Bellatela** en la pestaña **🧵 2**."
                        )
                    else:
                        msg_pr = " con **prorrateo automático de Tela + Confección**" if res_ocr.get("prorrateado") else ""
                        st.success(
                            f"✅ **¡Listo!** Se marcaron automáticamente **{res_ocr['ok']} SKUs ({res_ocr['total_und']:,} unidades)**{msg_pr}. "
                            "Verifica el resumen y presiona **💾 Registrar Ingreso y Actualizar Costos CPP**."
                        )
                    if res_ocr.get("no_hallados"):
                        st.info("ℹ️ Tallas no halladas en `Maestra_SKU`: " + ", ".join(res_ocr["no_hallados"]))
                elif res_ocr.get("notas_sin_tallas"):
                    for nt in res_ocr["notas_sin_tallas"]:
                        st.info(f"ℹ️ {nt}")
                    if res_ocr.get("retefuente_pct", 0) > 0 or res_ocr.get("reteica_mil", 0) > 0:
                        st.success(
                            f"✅ Retenciones detectadas y precargadas: **Retefuente {res_ocr.get('retefuente_pct', 0):.2f}%** · "
                            f"**ReteICA {res_ocr.get('reteica_mil', 0):.2f} × 1.000**."
                        )
                else:
                    st.warning("⚠️ No se detectaron líneas de prendas reconocibles en el archivo. Marca los artículos manualmente abajo.")

        col_c1, col_c2 = st.columns([1.1, 1.5], gap="large")
        with col_c1:
            st.markdown("#### 1️⃣ Datos de la Factura / Remisión")
            prov_lista = df_prv["RAZON_SOCIAL"].tolist() if (not df_prv.empty and "RAZON_SOCIAL" in df_prv.columns) else ["PROVEEDOR GENERAL"]
            prov_sel = st.selectbox("Proveedor *", prov_lista + ["Otro (escribir abajo)"], key=f"com_prov_{cnonce}")
            nit_def = ""
            if prov_sel == "Otro (escribir abajo)":
                prov_final = st.text_input("Nombre del Proveedor *", key=f"com_prov_otro_{cnonce}").strip().upper()
                nit_final = st.text_input("NIT del Proveedor", key=f"com_nit_otro_{cnonce}").strip()
            else:
                prov_final = prov_sel
                if not df_prv.empty and "NIT" in df_prv.columns:
                    m_p = df_prv[df_prv["RAZON_SOCIAL"] == prov_sel]
                    nit_def = str(m_p.iloc[0]["NIT"]) if not m_p.empty else ""
                nit_final = st.text_input("NIT del Proveedor", value=nit_def, key=f"com_nit_sel_{cnonce}").strip()

            d1, d2 = st.columns(2)
            tipo_doc = d1.selectbox("Tipo de Documento", ["Factura Electrónica", "Remisión de Proveedor", "Cuenta de Cobro", "Otro"], key=f"com_tdoc_{cnonce}")
            num_fac = d2.text_input("Número de Factura / Remisión *", placeholder="Ej: FEDD-5668", key=f"com_nfac_{cnonce}").strip().upper()

            d3, d4 = st.columns(2)
            f_rec = d3.date_input("Fecha de Recepción", value=date.today(), key=f"com_frec_{cnonce}")
            reqs_ab = ["(Sin requisición asociada)"]
            if not df_req.empty and "ESTADO" in df_req.columns:
                ra = df_req[df_req["ESTADO"].isin(["APROBADA", "RECIBIDA PARCIAL", "PENDIENTE APROBACION"])]
                reqs_ab += ra["ID_REQ_COMPRA"].tolist()
            req_asoc = d4.selectbox("Asociar a Requisición (opcional)", reqs_ab, key=f"com_req_asoc_{cnonce}")

            t1, t2, t3 = st.columns([0.95, 1.05, 1.15])
            iva_pct = t1.selectbox("IVA factura", [19, 0, 5], format_func=lambda x: f"{x}%", key=f"com_iva_{cnonce}")
            retefuente_pct = t2.number_input(
                "Retefuente (%)",
                min_value=0.0, max_value=20.0, value=0.0, step=0.1, format="%.2f",
                help="Se calcula sobre la base sin IVA. Ej: 2.5% compras declarante, 3.5% no declarante, 4% servicios. No altera el costo CPP del inventario.",
                key=f"com_retf_{cnonce}"
            )
            reteica_mil = t3.number_input(
                "ReteICA (× 1.000)",
                min_value=0.0, max_value=25.0, value=0.0, step=0.1, format="%.2f",
                help="Tarifa por mil sobre la base sin IVA. Ej: 6.6 en Cali para confección de prendas (Act. 1410). No altera el costo CPP.",
                key=f"com_reica_{cnonce}"
            )
            if retefuente_pct > 0 or reteica_mil > 0:
                st.caption("ℹ️ *Las retenciones se descuentan del **Neto a Pagar** al proveedor; el costo CPP en bodega conserva la base unitaria sin IVA.*")
            obs_com = st.text_input("Observaciones de recepción", placeholder="Ej: Recibido en bodega...", key=f"com_obs_{cnonce}")

        with col_c2:
            st.markdown("#### 2️⃣ Prendas Recibidas por Artículo")

            fc1, fc2 = st.columns([1.8, 1.2])
            filtro_gen_com = fc1.radio(
                "Filtrar artículos:",
                ["Todos", "Hombre", "Mujer", "Unisex / Otros"],
                horizontal=True,
                label_visibility="collapsed",
                key="com_filt_gen"
            )
            solo_rop_com = fc2.checkbox("Solo tallas bajo ROP", value=False, key="com_solo_rop")

            skus_com_df, grupos_com = _preparar_grupos_skus(df_sku, filtro_gen_com)
            items_compra_live = []
            alertas_sobrecosto = []

            for _, gm in grupos_com.iterrows():
                g_nombre = gm["_GRUPO"]
                g_icono = _icono_prenda(gm["PRENDA"], gm["CATEGORIA"])
                df_g = skus_com_df[skus_com_df["_GRUPO"] == g_nombre].copy()
                if solo_rop_com:
                    df_g = df_g[df_g["SUGERIDO_PEDIR"] > 0]
                if df_g.empty:
                    continue

                skus_g = df_g["SKU"].tolist()
                marcados_g = sum(1 for sk in skus_g if st.session_state.get(f"cchk_{cnonce}_{sk}", False))
                tot_stk_g = int(df_g["STOCK_NUEVO"].sum())
                badge_g = f" — ✅ {marcados_g} talla(s) a ingresar" if marcados_g > 0 else f" (Stock actual: {tot_stk_g})"

                with st.expander(f"{g_icono} **{g_nombre}**{badge_g}", expanded=(marcados_g > 0)):
                    if marcados_g >= 2:
                        u1, u2 = st.columns([1.5, 1.1])
                        costo_unif = u1.number_input(
                            "Aplicar mismo costo unitario ($) a tallas marcadas:",
                            min_value=0, max_value=5000000, value=0, step=1000,
                            key=f"cuni_{cnonce}_{g_nombre}"
                        )
                        u2.write("")
                        u2.write("")
                        if u2.button("⚡ Aplicar costo", key=f"btn_cuni_{cnonce}_{g_nombre}", use_container_width=True):
                            for sk_u in skus_g:
                                if st.session_state.get(f"cchk_{cnonce}_{sk_u}", False):
                                    st.session_state[f"ccst_{cnonce}_{sk_u}"] = int(costo_unif)
                            st.rerun()

                    lista_filas = list(df_g.iterrows())
                    n_cols = 2 if len(lista_filas) > 1 else 1
                    cols_grid = st.columns(n_cols)

                    for idx_t, (_, rt) in enumerate(lista_filas):
                        sku_i = rt["SKU"]
                        talla_i = str(rt["TALLA"])
                        stk_n = int(rt["STOCK_NUEVO"])
                        sug_i = int(rt["SUGERIDO_PEDIR"])
                        ult_c = float(rt["ULTIMO_COSTO"] if rt["ULTIMO_COSTO"] > 0 else rt["COSTO_PROMEDIO"])

                        col_actual = cols_grid[idx_t % n_cols]
                        with col_actual:
                            tag_rop = f" · 🚨 Pedir {sug_i}" if sug_i > 0 else ""
                            lbl_chk = f"Talla **{talla_i}** (Stock: {stk_n}{tag_rop})"
                            marcado = st.checkbox(lbl_chk, key=f"cchk_{cnonce}_{sku_i}")

                            if marcado:
                                sc1, sc2 = st.columns([0.85, 1.35])
                                def_q = sug_i if sug_i > 0 else 10
                                qty_i = sc1.number_input(
                                    "Cant.",
                                    min_value=1, max_value=5000, value=int(def_q), step=1,
                                    key=f"cqty_{cnonce}_{sku_i}"
                                )
                                cost_i = sc2.number_input(
                                    "Costo Unit. ($)",
                                    min_value=0, max_value=5000000, value=int(round(ult_c)), step=1000,
                                    key=f"ccst_{cnonce}_{sku_i}"
                                )
                                if ult_c > 0 and cost_i > ult_c * 1.10:
                                    var_pct = ((cost_i - ult_c) / ult_c) * 100
                                    alertas_sobrecosto.append(f"{sku_i}: +{var_pct:.1f}% sobre último costo ({fmt_cop(ult_c)})")

                                items_compra_live.append({
                                    "sku": sku_i,
                                    "prenda": rt["PRENDA"],
                                    "genero": rt["GENERO"],
                                    "talla": talla_i,
                                    "cantidad": int(qty_i),
                                    "costo_unitario": float(cost_i),
                                    "ultimo_costo_prev": ult_c
                                })

            st.divider()
            st.markdown("**🛒 Resumen de Factura / Mercancía a Ingresar:**")
            if alertas_sobrecosto:
                st.warning("⚠️ **Alerta de sobrecosto (>10%):** " + " | ".join(alertas_sobrecosto))

            if not items_compra_live:
                st.info("Adjunta la factura arriba y pulsa **⚡ Leer Factura(s)**, o despliega cualquier artículo y marca las tallas manualmente.")
            else:
                sub_tot = 0.0
                und_tot = 0
                for it in items_compra_live:
                    lin = it["cantidad"] * it["costo_unitario"]
                    sub_tot += lin
                    und_tot += it["cantidad"]
                    st.markdown(
                        f"- **{it['cantidad']}x** {it['prenda']} ({it['genero']}) — **Talla {it['talla']}** "
                        f"@ {fmt_cop(it['costo_unitario'])} = **{fmt_cop(lin)}**"
                    )

                calc_ret = _calcular_retenciones_factura(sub_tot, iva_pct, retefuente_pct, reteica_mil)
                iva_val = calc_ret["iva_val"]
                tot_fac = calc_ret["total_bruto_iva"]
                rf_val = calc_ret["retefuente"]
                ri_val = calc_ret["reteica"]
                tot_ret = calc_ret["total_retenciones"]
                neto_pagar = calc_ret["neto_a_pagar"]

                linea_ret_html = ""
                if tot_ret > 0:
                    linea_ret_html = (
                        f"<div style='margin-top:6px; padding-top:6px; border-top:1px dashed #CBD5E1;'>"
                        f"<b>− Retefuente ({retefuente_pct:.2f}%):</b> -{fmt_cop_dec(rf_val)} &nbsp;|&nbsp; "
                        f"<b>− ReteICA ({reteica_mil:.2f}‰):</b> -{fmt_cop_dec(ri_val)} &nbsp;|&nbsp; "
                        f"<b style='color:#059669;'>NETO A PAGAR: {fmt_cop_dec(neto_pagar)}</b></div>"
                    )
                st.markdown(f"""
                <div style="background:#F8FAFC; padding:10px 14px; border-radius:8px; border:1px solid #CBD5E1; margin:8px 0;">
                    <b>Unidades:</b> {und_tot:,} &nbsp;|&nbsp; <b>Subtotal (Base):</b> {fmt_cop_dec(sub_tot)} &nbsp;|&nbsp;
                    <b>IVA ({iva_pct}%):</b> {fmt_cop_dec(iva_val)} &nbsp;|&nbsp; <b style="color:#D90429;">TOTAL BRUTO FACT.: {fmt_cop_dec(tot_fac)}</b>
                    {linea_ret_html}
                </div>
                """, unsafe_allow_html=True)

                bc1, bc2 = st.columns([2.2, 1])
                if bc1.button("💾 Registrar Ingreso y Actualizar Costos CPP", type="primary", use_container_width=True, key="btn_save_com"):
                    if not prov_final or not num_fac:
                        st.error("El Proveedor y el Número de Factura/Remisión son obligatorios.")
                    else:
                        try:
                            obs_guardar = obs_com.strip()
                            if "DISTRIDOSE" in prov_final.upper() and "BELLATELA" not in prov_final.upper() and "PENDIENTE TELA" not in obs_guardar.upper():
                                obs_guardar = f"{obs_guardar} | [PENDIENTE TELA BELLATELA]".strip(" |")
                            if tot_ret > 0:
                                tag_ret = (
                                    f"[RET] Retefuente {retefuente_pct:.2f}%: {fmt_cop_dec(rf_val)} | "
                                    f"ReteICA {reteica_mil:.2f}x1000: {fmt_cop_dec(ri_val)} | "
                                    f"Total Ret.: {fmt_cop_dec(tot_ret)} | Neto a Pagar: {fmt_cop_dec(neto_pagar)}"
                                )
                                obs_guardar = f"{obs_guardar} | {tag_ret}".strip(" |")

                            payload = {
                                "action": "registrar_compra_ingreso",
                                "actor": user["nombre"],
                                "fecha_recepcion": f_rec.strftime("%Y-%m-%d"),
                                "proveedor": prov_final,
                                "nit_proveedor": nit_final,
                                "tipo_doc": tipo_doc,
                                "num_factura": num_fac,
                                "id_requisicion": "" if req_asoc.startswith("(") else req_asoc,
                                "iva": round(iva_val),
                                "retefuente_pct": round(float(retefuente_pct), 2),
                                "retefuente": round(float(rf_val), 2),
                                "reteica_mil": round(float(reteica_mil), 2),
                                "reteica": round(float(ri_val), 2),
                                "total_retenciones": round(float(tot_ret), 2),
                                "total_a_pagar": round(float(neto_pagar), 2),
                                "observaciones": obs_guardar,
                                "items": items_compra_live
                            }
                            if soportes_up:
                                if len(soportes_up) == 1:
                                    b64_s, mime_s, fname_s = preparar_archivo_soporte(soportes_up[0])
                                    payload["archivo_base64"] = b64_s
                                    payload["archivo_mime"] = mime_s
                                    payload["archivo_nombre"] = fname_s
                                else:
                                    zip_buf = io.BytesIO()
                                    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
                                        for uf in soportes_up:
                                            zf.writestr(uf.name, uf.getvalue())
                                    fac_slug = re.sub(r"[^A-Z0-9]+", "_", num_fac).strip("_") or "LOTE"
                                    payload["archivo_base64"] = base64.b64encode(zip_buf.getvalue()).decode("utf-8")
                                    payload["archivo_mime"] = "application/zip"
                                    payload["archivo_nombre"] = f"SOPORTES_{fac_slug}.zip"

                            # Auto-registrar proveedor nuevo en la pestaña Proveedores si no existe
                            prv_creado_msg = ""
                            if not _proveedor_existe_en_maestra(df_prv, prov_final, nit_final):
                                try:
                                    nuevo_id_prv = _siguiente_id_proveedor(df_prv)
                                    enviar_post_inv({
                                        "action": "upsert_proveedor",
                                        "actor": user["nombre"],
                                        "data": {
                                            "ID_PROV": nuevo_id_prv,
                                            "RAZON_SOCIAL": prov_final,
                                            "NIT": nit_final,
                                            "CONTACTO": "",
                                            "TELEFONO": "",
                                            "CORREO": "",
                                            "CIUDAD": "Cali",
                                            "LEAD_TIME_PROM_DIAS": 10,
                                            "CONDICION_PAGO": "Crédito / Contado",
                                            "ACTIVO": "SI"
                                        }
                                    }, f"⏳ Registrando proveedor nuevo ({nuevo_id_prv}) en catálogo...")
                                    prv_creado_msg = f" · Proveedor creado: **{nuevo_id_prv} ({prov_final})**"
                                except Exception:
                                    pass

                            res = enviar_post_inv(payload, "⏳ Registrando ingreso, recalculando CPP y subiendo soporte...")
                            if tot_ret > 0 and res.get("id_ingreso"):
                                val_ret_param = (
                                    f"{float(retefuente_pct):.2f}|{float(rf_val):.2f}|"
                                    f"{float(reteica_mil):.2f}|{float(ri_val):.2f}|"
                                    f"{float(neto_pagar):.2f}|{user['nombre']}|{_hoy_str_py()}"
                                )
                                try:
                                    enviar_post_inv({
                                        "action": "update_parametro",
                                        "actor": user["nombre"],
                                        "clave": f"RET_FAC_{res['id_ingreso']}",
                                        "valor": val_ret_param
                                    }, "⏳ Guardando Retefuente y ReteICA de la factura...")
                                except Exception:
                                    pass
                            _limpiar_formulario_compra()
                            limpiar_cache()
                            txt_ret_ok = (
                                f" · Retenciones: -{fmt_cop_dec(tot_ret)} · **Neto a pagar: {fmt_cop_dec(neto_pagar)}**"
                                if tot_ret > 0 else ""
                            )
                            st.session_state.ultimo_aviso_compra = (
                                f"✅ **Ingreso {res['id_ingreso']} registrado con éxito** ({res['total_unidades']:,} unidades · "
                                f"Total factura {fmt_cop_dec(res['total_factura'])}{txt_ret_ok}{prv_creado_msg}). Inventario y CPP actualizados."
                            )
                            st.rerun()
                        except Exception as e:
                            st.error(f"❌ Error registrando ingreso: {e}")

                if bc2.button("🧹 Limpiar Selección", use_container_width=True, key="btn_clr_com"):
                    _limpiar_formulario_compra()
                    st.rerun()

        st.divider()
        st.markdown("#### 📚 Historial de Ingresos y Facturas Registradas")
        if df_com.empty:
            st.info("No hay ingresos por compra registrados todavía.")
        else:
            # Enriquecer tabla con Retefuente, ReteICA y Neto a Pagar (sin modificar Code.gs ni Sheets)
            df_cm_view = df_com.iloc[::-1].copy()
            rf_col, ri_col, neto_col = [], [], []
            for _, r_cm in df_cm_view.iterrows():
                id_i = str(r_cm.get("ID_INGRESO", "")).strip()
                obs_i = str(r_cm.get("OBSERVACIONES", ""))
                tot_i = float(pd.to_numeric(r_cm.get("TOTAL_FACTURA", 0), errors="coerce") or 0.0)
                inf_r = _parsear_retenciones_ingreso(id_i, obs_i, PARAMS, total_bruto_iva_fallback=tot_i)
                rf_col.append(inf_r["retefuente"])
                ri_col.append(inf_r["reteica"])
                neto_col.append(inf_r["neto_a_pagar"] if inf_r["tiene_ret"] else tot_i)
            df_cm_view["RETEFUENTE"] = rf_col
            df_cm_view["RETEICA"] = ri_col
            df_cm_view["NETO_A_PAGAR"] = neto_col

            cols_cm = [c for c in [
                "ID_INGRESO", "FECHA_RECEPCION", "PROVEEDOR", "TIPO_DOC",
                "NUM_FACTURA_REMISION", "TOTAL_UNIDADES", "TOTAL_FACTURA",
                "RETEFUENTE", "RETEICA", "NETO_A_PAGAR", "USUARIO_REGISTRO", "LINK_DRIVE_SOPORTE"
            ] if c in df_cm_view.columns]
            st.dataframe(
                df_cm_view[cols_cm],
                use_container_width=True,
                hide_index=True,
                column_config={
                    "TOTAL_FACTURA": st.column_config.NumberColumn("Total Bruto Fact.", format="$%.2f"),
                    "RETEFUENTE": st.column_config.NumberColumn("Retefuente", format="$%.2f"),
                    "RETEICA": st.column_config.NumberColumn("ReteICA", format="$%.2f"),
                    "NETO_A_PAGAR": st.column_config.NumberColumn("Neto a Pagar", format="$%.2f"),
                    "LINK_DRIVE_SOPORTE": st.column_config.LinkColumn("Soporte Drive")
                }
            )

            # Panel rápido para aplicar / corregir Retefuente y ReteICA sobre una factura YA ingresada (ej. FEV 1849)
            with st.expander("🧾 Aplicar o Editar Retefuente / ReteICA a una Factura Ya Registrada", expanded=False):
                st.caption(
                    "Úsalo cuando un ingreso ya fue guardado (no afecta stock ni costo promedio CPP — solo actualiza el valor neto a pagar al proveedor)."
                )
                opts_ret_idx = list(range(len(df_cm_view)))
                sel_ri = st.selectbox(
                    "Selecciona el ingreso registrado:",
                    options=opts_ret_idx,
                    format_func=lambda i: (
                        f"{df_cm_view.iloc[i].get('ID_INGRESO', '')} — {df_cm_view.iloc[i].get('PROVEEDOR', '')} | "
                        f"Fact. {df_cm_view.iloc[i].get('NUM_FACTURA_REMISION', '')} ({str(df_cm_view.iloc[i].get('FECHA_RECEPCION', ''))[:10]})"
                    ),
                    key=f"sel_ret_hist_{cnonce}"
                )
                r_sel_h = df_cm_view.iloc[sel_ri]
                id_ing_h = str(r_sel_h.get("ID_INGRESO", "")).strip()
                obs_h = str(r_sel_h.get("OBSERVACIONES", ""))
                tot_h = float(pd.to_numeric(r_sel_h.get("TOTAL_FACTURA", 0), errors="coerce") or 0.0)
                sub_raw = float(pd.to_numeric(r_sel_h.get("SUBTOTAL", 0), errors="coerce") or 0.0) if "SUBTOTAL" in r_sel_h.index else 0.0
                iva_raw = float(pd.to_numeric(r_sel_h.get("IVA", 0), errors="coerce") or 0.0) if "IVA" in r_sel_h.index else 0.0

                if sub_raw > 0:
                    base_def_h = sub_raw
                    iva_pct_h = round((iva_raw / sub_raw) * 100.0) if iva_raw > 0 else 0
                elif tot_h > 0:
                    base_def_h = round(tot_h / 1.19, 2)
                    iva_pct_h = 19
                else:
                    base_def_h = 0.0
                    iva_pct_h = 19

                prev_ret_h = _parsear_retenciones_ingreso(id_ing_h, obs_h, PARAMS, total_bruto_iva_fallback=tot_h)
                rh1, rh2, rh3, rh4 = st.columns([1.2, 0.85, 1.0, 1.05])
                base_h_in = rh1.number_input(
                    "Base Gravable Sin IVA ($)",
                    min_value=0.0, value=float(base_def_h), step=1000.0, format="%.2f",
                    key=f"rh_base_{id_ing_h}"
                )
                iva_h_in = rh2.selectbox(
                    "IVA (%)",
                    [19, 0, 5],
                    index=[19, 0, 5].index(iva_pct_h) if iva_pct_h in (19, 0, 5) else 0,
                    key=f"rh_iva_{id_ing_h}"
                )
                rf_h_in = rh3.number_input(
                    "Retefuente (%)",
                    min_value=0.0, max_value=20.0,
                    value=float(prev_ret_h.get("retefuente_pct", 0.0) or 0.0),
                    step=0.1, format="%.2f",
                    key=f"rh_rf_{id_ing_h}"
                )
                ri_h_in = rh4.number_input(
                    "ReteICA (× 1.000)",
                    min_value=0.0, max_value=25.0,
                    value=float(prev_ret_h.get("reteica_mil", 0.0) or 0.0),
                    step=0.1, format="%.2f",
                    key=f"rh_ri_{id_ing_h}"
                )
                calc_h = _calcular_retenciones_factura(base_h_in, iva_h_in, rf_h_in, ri_h_in)
                st.info(
                    f"**Vista previa {id_ing_h} ({r_sel_h.get('NUM_FACTURA_REMISION', '')}):** "
                    f"Base `{fmt_cop_dec(calc_h['base'])}` + IVA `{fmt_cop_dec(calc_h['iva_val'])}` = `{fmt_cop_dec(calc_h['total_bruto_iva'])}`  \n"
                    f"− Retefuente ({rf_h_in:.2f}%): **`-{fmt_cop_dec(calc_h['retefuente'])}`** &nbsp;|&nbsp; "
                    f"− ReteICA ({ri_h_in:.2f}‰): **`-{fmt_cop_dec(calc_h['reteica'])}`** &nbsp;|&nbsp; "
                    f"**Neto a Pagar: `{fmt_cop_dec(calc_h['neto_a_pagar'])}`**"
                )
                if st.button(f"💾 Guardar Retenciones en {id_ing_h}", type="primary", key=f"btn_save_rh_{id_ing_h}"):
                    try:
                        val_p_h = (
                            f"{float(rf_h_in):.2f}|{float(calc_h['retefuente']):.2f}|"
                            f"{float(ri_h_in):.2f}|{float(calc_h['reteica']):.2f}|"
                            f"{float(calc_h['neto_a_pagar']):.2f}|{user['nombre']}|{_hoy_str_py()}"
                        )
                        enviar_post_inv({
                            "action": "update_parametro",
                            "actor": user["nombre"],
                            "clave": f"RET_FAC_{id_ing_h}",
                            "valor": val_p_h
                        }, f"⏳ Guardando Retefuente y ReteICA para {id_ing_h}...")
                        limpiar_cache()
                        st.session_state.ultimo_aviso_compra = (
                            f"✅ **Retenciones guardadas en {id_ing_h} ({r_sel_h.get('NUM_FACTURA_REMISION', '')}):** "
                            f"Retefuente `-{fmt_cop_dec(calc_h['retefuente'])}` · ReteICA `-{fmt_cop_dec(calc_h['reteica'])}` · "
                            f"**Neto a Pagar: `{fmt_cop_dec(calc_h['neto_a_pagar'])}`**. (Stock y CPP sin cambios)."
                        )
                        st.rerun()
                    except Exception as e:
                        st.error(f"❌ Error guardando retenciones: {e}")

    # ==========================================================================
    # SUB-TAB 2: APLICAR FACTURA DE TELA (BELLATELA) A LOTE CONFECCIONADO
    # ==========================================================================
    with sub_tela:
        st.caption(
            "Usa esta opción cuando Juan Camilo ya ingresó las prendas con la factura de **Distridose** y posteriormente Doña Yesenia o tú "
            "reciben la factura de tela de **Bellatela S.A.S.** para sumar el costo de la tela y recalcular el CPP por talla."
        )

        if st.session_state.get("ultimo_aviso_tela_s2"):
            st.success(st.session_state.ultimo_aviso_tela_s2)
            st.session_state.ultimo_aviso_tela_s2 = None

        s2_nonce = st.session_state.get("bel_stage2_nonce", 0)

        if not lotes_pendientes:
            st.success("🎉 No hay lotes de confección (Distridose) pendientes por asignar costo de tela Bellatela.")
        else:
            idx_lote = st.selectbox(
                "1️⃣ Selecciona el ingreso de confección (Distridose) al cual cargar la tela:",
                options=list(range(len(lotes_pendientes))),
                format_func=lambda i: (
                    f"{lotes_pendientes[i]['id_ingreso']} — {lotes_pendientes[i]['proveedor']} | "
                    f"Factura {lotes_pendientes[i]['num_factura']} ({lotes_pendientes[i]['fecha']}) | "
                    f"{lotes_pendientes[i]['total_unidades']:,} und · Confección: {fmt_cop(lotes_pendientes[i]['subtotal_confeccion'])}"
                ),
                key=f"sel_lote_s2_{s2_nonce}"
            )
            lote_sel = lotes_pendientes[idx_lote]

            with st.container(border=True):
                st.markdown("#### 2️⃣ Cargar Factura de Tela — BELLATELA S.A.S. (PDF / Foto o Valores Directos)")
                bel_up = st.file_uploader(
                    "📎 Adjuntar Factura Bellatela (.PDF, .JPG, .PNG)",
                    type=["pdf", "jpg", "jpeg", "png"],
                    key=f"bel_file_s2_{s2_nonce}"
                )

                if bel_up is not None:
                    if st.button("⚡ Leer Factura Bellatela Automáticamente", type="primary", key=f"btn_read_bel_s2_{s2_nonce}"):
                        with st.spinner("⏳ Extrayendo metros y valores base de tela..."):
                            txt_b, met_b = _extraer_texto_soporte_factura(bel_up)
                            pb = _parsear_factura_sergem(txt_b)
                            ox_b = sum(float(t["base_sin_iva"]) for t in pb.get("telas", []) if t["tipo_tela"] == "OXFORD")
                            mm_b = sum(float(t["base_sin_iva"]) for t in pb.get("telas", []) if t["tipo_tela"] == "MINIMATT")
                            st.session_state.bel_stage2_data = {
                                "num_fac": pb.get("num_factura", ""),
                                "ox_base": round(ox_b),
                                "mm_base": round(mm_b),
                                "metodo": met_b
                            }
                            st.rerun()

                b_data = st.session_state.get("bel_stage2_data") or {}
                if b_data:
                    st.info(
                        f"📄 Factura leída ({b_data.get('metodo', '')}): **{b_data.get('num_fac', 'N/R')}** · "
                        f"Oxford sin IVA: **{fmt_cop(b_data.get('ox_base', 0))}** · Minimatt sin IVA: **{fmt_cop(b_data.get('mm_base', 0))}**"
                    )

                f1, f2, f3, f4 = st.columns([1.1, 1.2, 1.2, 1.3])
                fac_bel_num = f1.text_input(
                    "N° Factura Bellatela *",
                    value=b_data.get("num_fac", ""),
                    placeholder="Ej: F115973",
                    key=f"bel_nfac_s2_{s2_nonce}"
                ).strip().upper()
                ox_s2_val = f2.number_input(
                    "Base Oxford Sin IVA ($)",
                    min_value=0, value=int(b_data.get("ox_base", 0)), step=10000,
                    key=f"bel_ox_s2_{s2_nonce}"
                )
                mm_s2_val = f3.number_input(
                    "Base Minimatt Sin IVA ($)",
                    min_value=0, value=int(b_data.get("mm_base", 0)), step=10000,
                    key=f"bel_mm_s2_{s2_nonce}"
                )
                modo_s2 = f4.selectbox(
                    "Método prorrateo",
                    ["Técnico por talla (BOM + protector)", "Uniforme por prenda"],
                    key=f"bel_modo_s2_{s2_nonce}"
                )

            if ox_s2_val > 0 or mm_s2_val > 0:
                modo_k2 = "tecnico_por_talla" if modo_s2.startswith("Técnico") else "uniforme_por_prenda"
                items_calc = _prorratear_tela_sobre_confeccion(
                    lote_sel["items"], float(ox_s2_val), float(mm_s2_val), modo=modo_k2
                )

                # Calcular proyección exacta de CPP y Último Costo por cada SKU
                sku_live_map = {}
                if not df_sku.empty:
                    for _, rs in df_sku.iterrows():
                        sku_live_map[str(rs["SKU"]).strip()] = rs

                preview_rows = []
                updates_sku = []
                for it in items_calc:
                    sk = it["sku"]
                    q_lote = int(it["cantidad"])
                    asig_tot = float(it.get("tela_asignada_sin_iva", 0))
                    asig_unit = asig_tot / max(1, q_lote)
                    c_unit_final = int(it["costo_unitario"])

                    r_sk = sku_live_map.get(sk)
                    stk_act = int(r_sk["STOCK_NUEVO"]) if r_sk is not None else 0
                    cpp_act = float(r_sk["COSTO_PROMEDIO"]) if r_sk is not None else 0.0

                    if stk_act > 0 and asig_tot > 0:
                        und_capitalizables = min(stk_act, q_lote)
                        cpp_nuevo = int(round(cpp_act + (asig_unit * und_capitalizables) / stk_act))
                    elif stk_act <= 0:
                        cpp_nuevo = c_unit_final
                    else:
                        cpp_nuevo = int(round(cpp_act))

                    preview_rows.append({
                        "SKU": sk,
                        "Prenda": it["prenda"],
                        "Talla": it["talla"],
                        "Cant. Lote": q_lote,
                        "Tela Asig./Und": int(round(asig_unit)),
                        "Costo Final/Und": c_unit_final,
                        "Stock Bodega": stk_act,
                        "CPP Actual": int(round(cpp_act)),
                        "Nuevo CPP": cpp_nuevo
                    })
                    updates_sku.append({
                        "SKU": sk,
                        "COSTO_PROMEDIO": cpp_nuevo,
                        "ULTIMO_COSTO": c_unit_final,
                        "PROVEEDOR_HABITUAL": "BELLATELA S.A.S. + DISTRIDOSE S.A.S."
                    })

                st.markdown("#### 3️⃣ Vista Previa de Recálculo de Costo Promedio Ponderado (CPP)")
                st.dataframe(
                    pd.DataFrame(preview_rows),
                    use_container_width=True,
                    hide_index=True,
                    column_config={
                        "Tela Asig./Und": st.column_config.NumberColumn("Tela Asig./Und", format="$%d"),
                        "Costo Final/Und": st.column_config.NumberColumn("Costo Final/Und", format="$%d"),
                        "CPP Actual": st.column_config.NumberColumn("CPP Actual", format="$%d"),
                        "Nuevo CPP": st.column_config.NumberColumn("Nuevo CPP", format="$%d"),
                    }
                )

                if st.button("✅ Aplicar Costo de Tela Bellatela y Actualizar CPP", type="primary", use_container_width=True, key=f"btn_apply_bel_s2_{s2_nonce}"):
                    if not fac_bel_num:
                        st.error("Digita el N° de Factura de Bellatela (ej: F115973).")
                    else:
                        try:
                            with st.spinner("⏳ Actualizando CPP por talla en Maestra_SKU y registrando trazabilidad..."):
                                for up_d in updates_sku:
                                    enviar_post_inv({
                                        "action": "upsert_sku",
                                        "actor": user["nombre"],
                                        "data": up_d
                                    }, f"⏳ Actualizando costo de {up_d['SKU']}...")

                                enviar_post_inv({
                                    "action": "update_parametro",
                                    "actor": user["nombre"],
                                    "clave": f"TELA_APLICADA_{lote_sel['id_ingreso']}",
                                    "valor": (
                                        f"SI | Bellatela {fac_bel_num} aplicada a {lote_sel['id_ingreso']} ({lote_sel['num_factura']}) | "
                                        f"Oxford: {fmt_cop(ox_s2_val)} | Minimatt: {fmt_cop(mm_s2_val)} | Por: {user['nombre']} ({_hoy_str_py()})"
                                    )
                                }, "⏳ Registrando cierre de prorrateo...")

                            st.session_state.bel_stage2_data = None
                            st.session_state.bel_stage2_nonce = s2_nonce + 1
                            limpiar_cache()
                            st.session_state.ultimo_aviso_tela_s2 = (
                                f"✅ **Costo de tela Bellatela ({fac_bel_num}) aplicado al lote {lote_sel['id_ingreso']} ({lote_sel['num_factura']}).** "
                                f"Se recalcularon {len(updates_sku)} SKUs en el inventario."
                            )
                            st.rerun()
                        except Exception as e:
                            st.error(f"❌ Error aplicando costo de tela: {e}")

# ==============================================================================
# PESTAÑA 4: DEVOLUCIONES, CUARENTENA Y CARTA DE DEVOLUCIÓN (.DOCX / .PDF)
# ==============================================================================
def render_tab_devoluciones():
    st.subheader("↩️ Devoluciones de Colaboradores, Cuarentena y Carta Oficial de Devolución")
    sub1, sub2 = st.tabs(["↩️ Registrar Devolución / Retiro", "🧼 Gestión de Cuarentena / Lavandería"])

    with sub1:
        st.caption(
            "Recibe dotación por retiro, despido, desistimiento o mal estado con selección desplegable. "
            "Genera la Carta Oficial de Devolución (07_CARTA_DEVOLUCION_DOTACION.docx) y el soporte PDF de Paz y Salvo / Descuento a Nómina."
        )

        dnonce = st.session_state.get("dev_form_nonce", 0)
        dpf = st.session_state.get("dev_prefill", {})

        if st.session_state.get("ultimo_aviso_dev"):
            st.success(st.session_state.ultimo_aviso_dev)
            st.session_state.ultimo_aviso_dev = None

        d1, d2, d3 = st.columns([1.2, 1.6, 1.2])
        ced_dev = d1.text_input("Cédula del Colaborador *", value=dpf.get("cedula", ""), key=f"dev_ced_{dnonce}").strip()

        nom_sug = dpf.get("nombre", "")
        ciu_sug = dpf.get("ciudad", "CALI")
        car_sug = dpf.get("cargo", "MENSAJERO")
        items_previos_colab = []
        if ced_dev and not df_act.empty and "CEDULA" in df_act.columns:
            actas_c = df_act[df_act["CEDULA"].astype(str).str.strip() == ced_dev]
            if not actas_c.empty:
                if not nom_sug:
                    nom_sug = str(actas_c.iloc[-1].get("NOMBRE_COLAB", ""))
                if ciu_sug == "CALI":
                    ciu_sug = str(actas_c.iloc[-1].get("CIUDAD", "CALI"))
                if car_sug == "MENSAJERO" and "CARGO" in actas_c.columns:
                    car_sug = str(actas_c.iloc[-1].get("CARGO", "MENSAJERO")) or "MENSAJERO"
                with st.expander(f"📋 Historial de Dotación Entregada a C.C. {ced_dev} ({len(actas_c)} acta(s))", expanded=True):
                    for _, ac in actas_c.iterrows():
                        try:
                            dets = json.loads(ac.get("DETALLE_JSON", "[]") or "[]")
                            resumen_p = ", ".join([f"{x['cantidad']}x {x['prenda']} T.{x['talla']}" for x in dets])
                            items_previos_colab.extend(dets)
                        except Exception:
                            resumen_p = ""
                        st.markdown(f"- **`{ac['ID_ACTA']}`** ({ac['FECHA_ENTREGA']} · {ac['MOTIVO_ENTREGA']}): {resumen_p}")

                    if items_previos_colab:
                        if st.button("⚡ Marcar automáticamente estas prendas como Devueltas", key=f"btn_pref_dev_{dnonce}"):
                            for it_p in items_previos_colab:
                                sk_p = it_p.get("sku", "")
                                if sk_p:
                                    st.session_state[f"dok_chk_{dnonce}_{sk_p}"] = True
                                    st.session_state[f"dok_qty_{dnonce}_{sk_p}"] = int(it_p.get("cantidad", 1))
                                    st.session_state[f"dok_dst_{dnonce}_{sk_p}"] = "CUARENTENA"
                                    st.session_state[f"dok_fis_{dnonce}_{sk_p}"] = "INTERMEDIO"
                            st.toast("✅ Prendas entregadas marcadas en la columna de devolución.", icon="⚡")
                            st.rerun()

        nom_dev = d2.text_input("Nombre Completo *", value=nom_sug, key=f"dev_nom_{dnonce}").strip().upper()
        ciu_dev = d3.text_input("Ciudad / Sede", value=ciu_sug, key=f"dev_ciu_{dnonce}").strip().upper()

        d4, d5, d6, d7 = st.columns([1.3, 1.0, 0.9, 1.0])
        mot_dev = d4.selectbox("Motivo de Devolución *", MOTIVOS_DEVOLUCION, key=f"dev_mot_{dnonce}")
        car_dev = d5.text_input("Cargo (Carta)", value=car_sug, key=f"dev_car_{dnonce}").strip().upper()
        area_dev = d6.selectbox("Área (Carta)", AREAS_EMPRESA, key=f"dev_area_{dnonce}")
        resp_dev = d7.text_input("Responsable (Carta)", value=PARAMS.get("RESPONSABLE_DEFAULT", user["nombre"].upper()), key=f"dev_resp_{dnonce}").strip().upper()

        d8, d9 = st.columns([1.0, 2.2])
        f_dev = d8.date_input("Fecha de Devolución", value=date.today(), key=f"dev_fec_{dnonce}")
        obs_dev = d9.text_input("Observaciones", placeholder="Ej: Botas rotas por uso, camisa sin estrenar...", key=f"dev_obs_{dnonce}")

        st.divider()
        filtro_gen_dev = st.radio(
            "Filtrar artículos en devolución:",
            ["Todos", "Hombre", "Mujer", "Unisex / Otros"],
            horizontal=True,
            key="dev_filt_gen"
        )

        skus_dev_df, grupos_dev = _preparar_grupos_skus(df_sku, filtro_gen_dev)

        col_ok, col_fa = st.columns(2, gap="large")
        items_dev_ok_live = []
        items_dev_falt_live = []

        # COLUMNA IZQUIERDA: PRENDAS QUE SÍ DEVUELVE
        with col_ok:
            st.markdown("#### ✅ Prendas que SÍ Devuelve")
            for _, gm in grupos_dev.iterrows():
                g_nombre = gm["_GRUPO"]
                g_icono = _icono_prenda(gm["PRENDA"], gm["CATEGORIA"])
                df_g = skus_dev_df[skus_dev_df["_GRUPO"] == g_nombre].copy()
                if df_g.empty:
                    continue

                skus_g = df_g["SKU"].tolist()
                marc_g = sum(1 for sk in skus_g if st.session_state.get(f"dok_chk_{dnonce}_{sk}", False))
                badge_g = f" — ✅ {marc_g} marcada(s)" if marc_g > 0 else ""

                with st.expander(f"{g_icono} **{g_nombre}**{badge_g}", expanded=(marc_g > 0)):
                    lista_filas = list(df_g.iterrows())
                    n_cols = 2 if len(lista_filas) > 1 else 1
                    cols_grid = st.columns(n_cols)

                    for idx_t, (_, rt) in enumerate(lista_filas):
                        sku_i = rt["SKU"]
                        talla_i = str(rt["TALLA"])
                        with cols_grid[idx_t % n_cols]:
                            marcado = st.checkbox(f"Talla **{talla_i}**", key=f"dok_chk_{dnonce}_{sku_i}")
                            if marcado:
                                sc1, sc2 = st.columns([0.75, 1.45])
                                q_i = sc1.number_input(
                                    "Cant.", min_value=1, max_value=50, value=1, step=1,
                                    key=f"dok_qty_{dnonce}_{sku_i}"
                                )
                                fis_i = sc2.selectbox(
                                    "Condición (Carta)",
                                    CONDICIONES_FISICAS_DEV,
                                    index=1,  # INTERMEDIO
                                    key=f"dok_fis_{dnonce}_{sku_i}"
                                )
                                dst_def_idx = 3 if fis_i == "DETERIORADO" else (1 if fis_i == "BUENO" else 2)
                                dst_i = st.selectbox(
                                    "Destino en Inventario",
                                    list(DESTINOS_DEVOLUCION.keys()),
                                    index=dst_def_idx,
                                    format_func=lambda k: DESTINOS_DEVOLUCION[k].split(" (")[0],
                                    key=f"dok_dst_{dnonce}_{sku_i}"
                                )
                                items_dev_ok_live.append({
                                    "sku": sku_i,
                                    "prenda": rt["PRENDA"],
                                    "genero": rt["GENERO"],
                                    "talla": talla_i,
                                    "cantidad": int(q_i),
                                    "destino": dst_i,
                                    "estado_fisico": fis_i
                                })

        # COLUMNA DERECHA: PRENDAS NO DEVUELTAS / DESCUENTO NÓMINA
        with col_fa:
            st.markdown("#### ❌ Prendas NO Devueltas (Descuento Nómina)")
            for _, gm in grupos_dev.iterrows():
                g_nombre = gm["_GRUPO"]
                g_icono = _icono_prenda(gm["PRENDA"], gm["CATEGORIA"])
                df_g = skus_dev_df[skus_dev_df["_GRUPO"] == g_nombre].copy()
                if df_g.empty:
                    continue

                skus_g = df_g["SKU"].tolist()
                marc_g = sum(1 for sk in skus_g if st.session_state.get(f"dfa_chk_{dnonce}_{sk}", False))
                badge_g = f" — ❌ {marc_g} faltante(s)" if marc_g > 0 else ""

                with st.expander(f"{g_icono} **{g_nombre}**{badge_g}", expanded=(marc_g > 0)):
                    lista_filas = list(df_g.iterrows())
                    n_cols = 2 if len(lista_filas) > 1 else 1
                    cols_grid = st.columns(n_cols)

                    for idx_t, (_, rt) in enumerate(lista_filas):
                        sku_i = rt["SKU"]
                        talla_i = str(rt["TALLA"])
                        cpp_i = int(round(float(rt["COSTO_PROMEDIO"])))
                        with cols_grid[idx_t % n_cols]:
                            lbl_fa = f"Talla **{talla_i}**" + (f" ({fmt_cop(cpp_i)})" if cpp_i > 0 else "")
                            marcado = st.checkbox(lbl_fa, key=f"dfa_chk_{dnonce}_{sku_i}")
                            if marcado:
                                sc1, sc2 = st.columns([0.8, 1.4])
                                q_f = sc1.number_input(
                                    "Cant.", min_value=1, max_value=50, value=1, step=1,
                                    key=f"dfa_qty_{dnonce}_{sku_i}"
                                )
                                val_f = sc2.number_input(
                                    "Descuento ($ total)",
                                    min_value=0, max_value=5000000, value=int(cpp_i * q_f), step=1000,
                                    key=f"dfa_val_{dnonce}_{sku_i}"
                                )
                                items_dev_falt_live.append({
                                    "sku": sku_i,
                                    "prenda": rt["PRENDA"],
                                    "genero": rt["GENERO"],
                                    "talla": talla_i,
                                    "cantidad": int(q_f),
                                    "valor_descuento": float(val_f)
                                })

        st.divider()
        st.markdown("**📋 Resumen de Devolución / Liquidación:**")
        if not items_dev_ok_live and not items_dev_falt_live:
            st.info("Despliega los artículos arriba y marca las tallas devueltas (izquierda) o no devueltas para descuento (derecha).")
        else:
            r_ok, r_fa = st.columns(2)
            with r_ok:
                st.markdown("**✅ Devueltas:**")
                if not items_dev_ok_live:
                    st.caption("Ninguna prenda devuelta marcada.")
                else:
                    for it in items_dev_ok_live:
                        st.markdown(f"- **{it['cantidad']}x** {it['prenda']} ({it['genero']}) **T.{it['talla']}** `{it['estado_fisico']}` → `{it['destino']}`")
            with r_fa:
                st.markdown("**❌ Faltantes / Descuento:**")
                tot_desc = sum(x["valor_descuento"] for x in items_dev_falt_live)
                if not items_dev_falt_live:
                    st.caption("Sin faltantes — Paz y Salvo limpio.")
                else:
                    for it in items_dev_falt_live:
                        st.markdown(f"- **{it['cantidad']}x** {it['prenda']} ({it['genero']}) **T.{it['talla']}** → **{fmt_cop(it['valor_descuento'])}**")
                    st.error(f"💸 **Total a descontar en liquidación/nómina:** {fmt_cop(tot_desc)}")

            bd1, bd2 = st.columns([2.5, 1])
            if bd1.button("💾 Registrar Devolución y Generar Carta Oficial (.DOCX + .PDF)", type="primary", use_container_width=True, key="btn_save_dev"):
                if not ced_dev or not nom_dev:
                    st.error("Cédula y Nombre son obligatorios.")
                else:
                    try:
                        tot_desc_calc = sum(x["valor_descuento"] for x in items_dev_falt_live)
                        dest_res = ", ".join(sorted(set(x["destino"] for x in items_dev_ok_live))) or "SOLO DESCUENTO"
                        res = enviar_post_inv({
                            "action": "registrar_devolucion",
                            "actor": user["nombre"],
                            "fecha_dev": f_dev.strftime("%Y-%m-%d"),
                            "cedula": ced_dev,
                            "nombre_colab": nom_dev,
                            "ciudad": ciu_dev,
                            "motivo_dev": mot_dev,
                            "estado_fisico": obs_dev.strip(),
                            "destino_resumen": dest_res,
                            "items_devueltos": items_dev_ok_live,
                            "items_faltantes": items_dev_falt_live,
                            "valor_descuento_nomina": tot_desc_calc,
                            "observaciones": obs_dev.strip()
                        }, "⏳ Registrando devolución y actualizando inventarios...")

                        dev_doc_payload = {
                            "id_dev": res["id_dev"],
                            "fecha_dev": f_dev.strftime("%Y-%m-%d"),
                            "cedula": ced_dev,
                            "nombre_colab": nom_dev,
                            "cargo": car_dev,
                            "area": area_dev,
                            "responsable": resp_dev,
                            "ciudad": ciu_dev,
                            "motivo_dev": mot_dev,
                            "items_devueltos": items_dev_ok_live,
                            "items_faltantes": items_dev_falt_live,
                            "valor_descuento_nomina": tot_desc_calc,
                            "observaciones": obs_dev.strip(),
                            "actor": user["nombre"]
                        }

                        # 1. Generar Carta Oficial de Devolución (.DOCX)
                        if obtener_ruta_plantilla_devolucion():
                            dev_docx_b = generar_carta_devolucion_docx(dev_doc_payload)
                            st.session_state.ultima_dev_docx = {
                                "id_dev": res["id_dev"],
                                "nombre": nom_dev,
                                "bytes": dev_docx_b,
                                "filename": f"CARTA_DEVOLUCION_DOTACION_{ced_dev}_{res['id_dev']}.docx"
                            }

                        # 2. Generar soporte Paz y Salvo / Descuento Nómina (.PDF)
                        if REPORTLAB_OK:
                            pdf_ps = generar_pdf_paz_y_salvo(dev_doc_payload)
                            st.session_state.ultimo_paz_salvo_pdf = {
                                "id_dev": res["id_dev"],
                                "nombre": nom_dev,
                                "bytes": pdf_ps,
                                "filename": f"PAZ_Y_SALVO_DOTACION_{ced_dev}_{res['id_dev']}.pdf"
                            }

                        _limpiar_formulario_devolucion()
                        limpiar_cache()
                        st.session_state.ultimo_aviso_dev = (
                            f"✅ **Devolución {res['id_dev']} registrada** para **{nom_dev}** (CC {ced_dev}). "
                            "El inventario fue actualizado y tus documentos están listos para descargar abajo."
                        )
                        st.rerun()
                    except Exception as e:
                        st.error(f"❌ Error registrando devolución: {e}")

            if bd2.button("🧹 Limpiar Selección", use_container_width=True, key="btn_clr_dev"):
                _limpiar_formulario_devolucion()
                st.rerun()

        # Botones de descarga inmediata de Carta Word + Paz y Salvo PDF
        if st.session_state.get("ultima_dev_docx") or st.session_state.get("ultimo_paz_salvo_pdf"):
            st.markdown("##### 📄 Documentos de la Última Devolución Registrada:")
            dd1, dd2 = st.columns(2)
            if st.session_state.get("ultima_dev_docx"):
                ud = st.session_state.ultima_dev_docx
                dd1.download_button(
                    f"⬇️ Descargar Carta Devolución Oficial (.DOCX)",
                    data=ud["bytes"],
                    file_name=ud["filename"],
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    type="primary",
                    use_container_width=True,
                    key="dl_last_dev_docx"
                )
            if st.session_state.get("ultimo_paz_salvo_pdf"):
                ps = st.session_state.ultimo_paz_salvo_pdf
                dd2.download_button(
                    f"📕 Descargar Paz y Salvo / Descuento (.PDF)",
                    data=ps["bytes"],
                    file_name=ps["filename"],
                    mime="application/pdf",
                    use_container_width=True,
                    key="dl_last_dev_pdf"
                )

        if not df_dev.empty:
            st.divider()
            st.markdown("#### 📋 Historial de Devoluciones y Re-descarga de Cartas (.DOCX)")
            cols_dv = [c for c in ["ID_DEV", "FECHA_DEV", "CEDULA", "NOMBRE_COLAB", "MOTIVO_DEV", "DESTINO_INVENTARIO", "VALOR_DESCUENTO_NOMINA", "PAZ_Y_SALVO_ESTADO", "OBSERVACIONES"] if c in df_dev.columns]
            df_dv_rev = df_dev.iloc[::-1].copy()
            st.dataframe(df_dv_rev[cols_dv], use_container_width=True, hide_index=True)

            if obtener_ruta_plantilla_devolucion() and not df_dv_rev.empty:
                rd1, rd2 = st.columns([2.2, 1])
                id_dev_re = rd1.selectbox(
                    "Re-descargar Carta de Devolución (.DOCX):",
                    options=df_dv_rev["ID_DEV"].tolist(),
                    format_func=lambda x: f"{x} — {df_dv_rev.loc[df_dv_rev['ID_DEV']==x, 'NOMBRE_COLAB'].values[0]} (CC: {df_dv_rev.loc[df_dv_rev['ID_DEV']==x, 'CEDULA'].values[0]})",
                    key="sel_reimp_dev"
                )
                fila_dr = df_dv_rev[df_dv_rev["ID_DEV"] == id_dev_re].iloc[0]
                try:
                    its_dr = json.loads(fila_dr.get("ITEMS_DEVUELTOS_JSON", "[]") or "[]")
                    b_dr = generar_carta_devolucion_docx({
                        "id_dev": fila_dr.get("ID_DEV", ""),
                        "fecha_dev": fila_dr.get("FECHA_DEV", date.today()),
                        "cedula": fila_dr.get("CEDULA", ""),
                        "nombre_colab": fila_dr.get("NOMBRE_COLAB", ""),
                        "cargo": "MENSAJERO",
                        "area": "OPERATIVA",
                        "responsable": PARAMS.get("RESPONSABLE_DEFAULT", "CAMILO BERRIO"),
                        "motivo_dev": fila_dr.get("MOTIVO_DEV", ""),
                        "items_devueltos": its_dr
                    })
                    rd2.write("")
                    rd2.write("")
                    rd2.download_button(
                        "⬇️ Re-descargar Carta (.DOCX)",
                        data=b_dr,
                        file_name=f"CARTA_DEVOLUCION_DOTACION_{fila_dr.get('CEDULA','')}_{id_dev_re}.docx",
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        use_container_width=True,
                        key="btn_reimp_dev_docx"
                    )
                except Exception as e:
                    rd2.warning(f"No se pudo regenerar: {e}")

    with sub2:
        st.markdown("#### 🧼 Stock Pendiente en Cuarentena / Lavandería")
        df_cuar = df_sku[df_sku["STOCK_CUARENTENA"] > 0]
        if df_cuar.empty:
            st.success("🎉 No hay prendas pendientes en cuarentena / lavandería.")
        else:
            st.dataframe(df_cuar[["SKU", "PRENDA", "GENERO", "TALLA", "STOCK_CUARENTENA"]], use_container_width=True, hide_index=True)
            q1, q2, q3 = st.columns(3)
            sku_q = q1.selectbox("SKU a liberar:", df_cuar["SKU"].tolist(), key="cuar_sku")
            max_q = int(df_cuar.loc[df_cuar["SKU"] == sku_q, "STOCK_CUARENTENA"].values[0])
            cant_q = q2.number_input("Cantidad", min_value=1, max_value=max_q, value=max_q, key="cuar_qty")
            dest_q = q3.selectbox("Destino final", ["RECUPERADO", "BAJA"], key="cuar_dest")
            obs_q = st.text_input("Nota de revisión / lavandería", key="cuar_obs")
            if st.button("✅ Confirmar Movimiento de Cuarentena", type="primary"):
                try:
                    enviar_post_inv({
                        "action": "mover_cuarentena",
                        "actor": user["nombre"],
                        "sku": sku_q,
                        "cantidad": int(cant_q),
                        "destino": dest_q,
                        "observaciones": obs_q.strip()
                    }, "⏳ Liberando prendas de cuarentena...")
                    limpiar_cache()
                    st.success("✅ Stock de cuarentena actualizado.")
                    time.sleep(1)
                    st.rerun()
                except Exception as e:
                    st.error(f"Error: {e}")

# ==============================================================================
# PESTAÑA 5: TRASLADOS A SEDES Y CUSTODIA TEMPORAL
# ==============================================================================
def render_tab_custodia():
    st.subheader("🗺️ Traslados a Sedes Satélite y Custodia Temporal")
    st.caption("Controla dotación enviada a Palmira, Terminal Bogotá, Medellín o en custodia temporal (ej. Alexandra / Lukas) para que ninguna prenda quede en el limbo.")

    c1, c2 = st.columns([1.1, 1.5], gap="large")
    with c1:
        st.markdown("#### 📤 Registrar Envío en Traslado / Custodia")
        bods = df_bod[df_bod["ID_BODEGA"] != "BOD-01"] if (not df_bod.empty and "ID_BODEGA" in df_bod.columns) else pd.DataFrame()
        opciones_bod = [f"{r['ID_BODEGA']} - {r['NOMBRE_BODEGA']}" for _, r in bods.iterrows()] if not bods.empty else ["BOD-02 - Sede Palmira", "BOD-03 - Terminal Bogotá"]

        with st.form("form_custodia_envio"):
            bod_dest = st.selectbox("Sede o Custodio Destino *", opciones_bod)
            resp_cus = st.text_input("Persona Responsable que Recibe *", placeholder="Ej: Alexandra / Jahn Lukas / Conductor Van")
            skus_disp = df_sku[(df_sku["STOCK_NUEVO"] > 0) | (df_sku["STOCK_RECUPERADO"] > 0)]
            if skus_disp.empty:
                st.warning("No hay stock disponible para trasladar.")
                sku_cus = None
            else:
                sku_cus = st.selectbox(
                    "Prenda a enviar *",
                    skus_disp["SKU"].tolist(),
                    format_func=lambda s: f"{s} | {skus_disp.loc[skus_disp['SKU']==s, 'PRENDA'].values[0]} T.{skus_disp.loc[skus_disp['SKU']==s, 'TALLA'].values[0]} (N:{int(skus_disp.loc[skus_disp['SKU']==s, 'STOCK_NUEVO'].values[0])} / R:{int(skus_disp.loc[skus_disp['SKU']==s, 'STOCK_RECUPERADO'].values[0])})"
                )
            cc1, cc2 = st.columns(2)
            cond_cus = cc1.selectbox("Condición", ["NUEVO", "RECUPERADO"])
            qty_cus = cc2.number_input("Cantidad", min_value=1, max_value=200, value=1)
            cand_asig = st.text_input("Candidato destinado (opcional)", placeholder="Ej: Si es para un ingreso específico")
            obs_cus = st.text_input("Observaciones / Guía de envío")

            if st.form_submit_button("🚚 Registrar Envío en Custodia", type="primary", use_container_width=True):
                if not sku_cus or not resp_cus.strip():
                    st.error("Selecciona una prenda e indica el responsable.")
                else:
                    try:
                        res = enviar_post_inv({
                            "action": "registrar_custodia",
                            "actor": user["nombre"],
                            "bodega_custodio": bod_dest,
                            "responsable_custodio": resp_cus.strip().upper(),
                            "sku": sku_cus,
                            "estado_prenda": cond_cus,
                            "cantidad": int(qty_cus),
                            "candidato_asignado": cand_asig.strip().upper(),
                            "observaciones": obs_cus.strip()
                        }, "⏳ Registrando traslado en custodia...")
                        limpiar_cache()
                        st.success(f"✅ Traslado **{res['id_custodia']}** registrado.")
                        time.sleep(1)
                        st.rerun()
                    except Exception as e:
                        st.error(f"❌ {e}")

    with c2:
        st.markdown("#### 📋 Prendas Actualmente en Custodia / Tránsito")
        if df_cus.empty:
            st.info("No hay registros de custodia.")
        else:
            abiertas_c = df_cus[df_cus["ESTADO"].isin(["EN CUSTODIA", "PARCIAL"])].copy()
            if abiertas_c.empty:
                st.success("🎉 No hay prendas pendientes en custodia o tránsito.")
            else:
                st.dataframe(
                    abiertas_c[["ID_CUSTODIA", "FECHA_ENVIO", "BODEGA_CUSTODIO", "RESPONSABLE_CUSTODIO", "SKU", "PRENDA", "TALLA", "CANTIDAD_PENDIENTE", "CANDIDATO_ASIGNADO"]],
                    use_container_width=True, hide_index=True
                )
                with st.form("form_cerrar_cus"):
                    id_c_sel = st.selectbox("Seleccione traslado a cerrar / liquidar:", abiertas_c["ID_CUSTODIA"].tolist())
                    f_c = abiertas_c[abiertas_c["ID_CUSTODIA"] == id_c_sel].iloc[0]
                    max_p = int(f_c["CANTIDAD_PENDIENTE"])
                    x1, x2 = st.columns(2)
                    tipo_ci = x1.selectbox("Resolución", ["ENTREGADO_FINAL", "RETORNO_BODEGA"], format_func=lambda k: "✅ Confirmar Entregado a Colaborador" if k == "ENTREGADO_FINAL" else "↩️ Retornó a Bodega Principal (No ingresó)")
                    qty_ci = x2.number_input("Cantidad a cerrar", min_value=1, max_value=max_p, value=max_p)
                    obs_ci = st.text_input("Nota de cierre / Nombre del colaborador final")
                    if st.form_submit_button("💾 Cerrar / Actualizar Custodia", type="primary", use_container_width=True):
                        try:
                            enviar_post_inv({
                                "action": "cerrar_custodia",
                                "actor": user["nombre"],
                                "id_custodia": id_c_sel,
                                "tipo_cierre": tipo_ci,
                                "cantidad": int(qty_ci),
                                "observaciones": obs_ci.strip()
                            }, "⏳ Actualizando custodia...")
                            limpiar_cache()
                            st.success(f"✅ Custodia {id_c_sel} actualizada.")
                            time.sleep(1)
                            st.rerun()
                        except Exception as e:
                            st.error(f"Error: {e}")

    st.divider()
    with st.expander("🏷️ Generar Rótulo de Despacho Intermunicipal Individual (08_ROTULO_DESPACHO_INTERMUNICIPAL.docx)", expanded=False):
        st.caption("Útil para rotular cajas o paquetes enviados por terminal a cualquier ciudad diferente a Cali, Jamundí, Yumbo y Palmira.")
        rt1, rt2, rt3, rt4 = st.columns(4)
        r_ciu = rt1.text_input("Ciudad Destino (Terminal) *", placeholder="Ej: BOGOTA / MEDELLIN / PEREIRA", key="cus_rot_ciu").strip().upper()
        r_nom = rt2.text_input("Nombre Destinatario *", placeholder="Nombre de quien reclama", key="cus_rot_nom").strip().upper()
        r_ced = rt3.text_input("Cédula Destinatario *", key="cus_rot_ced").strip()
        r_cel = rt4.text_input("Celular Destinatario *", key="cus_rot_cel").strip()
        r_ref = st.text_input("Referencia del envío", value="ENVÍO DOTACIÓN SERGEM", key="cus_rot_ref").strip().upper()

        if r_ciu and not requiere_despacho_intermunicipal(r_ciu):
            st.info("🏢 Nota: Cali, Jamundí, Yumbo y Palmira normalmente reclaman presencialmente en la sede principal de Cali.")

        if r_ciu and r_nom and r_ced and obtener_ruta_plantilla_rotulo():
            b_rot_cus = generar_rotulo_despacho_docx({
                "ciudad_destino": r_ciu,
                "nombre_colab": r_nom,
                "cedula": r_ced,
                "celular": r_cel,
                "referencia": r_ref
            })
            c_sl = re.sub(r"[^A-Z0-9]+", "_", _normalizar_sin_tildes(r_ciu)).strip("_")
            st.download_button(
                f"🏷️ Descargar Rótulo de Despacho a {r_ciu} (.DOCX)",
                data=b_rot_cus,
                file_name=f"ROTULO_DESPACHO_{c_sl}_{r_ced}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                type="primary",
                use_container_width=True,
                key="btn_dl_cus_rot"
            )
        else:
            st.caption("Completa Ciudad Destino, Nombre y Cédula para habilitar la descarga del rótulo.")

# ==============================================================================
# PESTAÑA 6: REQUISICIONES DE COMPRA (ROP + PLANIFICADOR TELAS Y MAQUILA)
# ==============================================================================
def render_tab_requisiciones():
    st.subheader("📝 Requisiciones de Compra y Planificación de Telas / Confección")
    sub_rop, sub_bom = st.tabs([
        "📋 Requisición Estándar (ROP) y Aprobaciones",
        "🧵 Planificador de Telas (Bellatela) y Confección (Distridose)"
    ])

    # --------------------------------------------------------------------------
    # SUB-TAB 1: REQUISICIÓN ESTÁNDAR (ROP) + BANDEJA DE APROBACIÓN
    # --------------------------------------------------------------------------
    with sub_rop:
        st.markdown("#### 1️⃣ Generador Automático de Requisición (SKUs bajo Punto de Reorden)")
        df_rop = df_sku[df_sku["SUGERIDO_PEDIR"] > 0].copy()
        if df_rop.empty:
            st.success("🎉 Ningún SKU está por debajo del Punto de Reorden en este momento.")
        else:
            st.warning(f"🚨 Hay **{len(df_rop)} SKUs** por debajo o iguales a su Punto de Reorden. Ajusta las cantidades que deseas pedir en la tabla:")
            df_edit_in = df_rop[["SKU", "PRENDA", "GENERO", "TALLA", "STOCK_NUEVO", "PUNTO_REORDEN", "SUGERIDO_PEDIR", "ULTIMO_COSTO", "COSTO_PROMEDIO"]].copy()
            df_edit_in["COSTO_REF"] = df_edit_in.apply(lambda r: r["ULTIMO_COSTO"] if r["ULTIMO_COSTO"] > 0 else r["COSTO_PROMEDIO"], axis=1)
            df_edit_in["INCLUIR"] = True
            df_edit_in["CANT_PEDIR"] = df_edit_in["SUGERIDO_PEDIR"].astype(int)

            editado = st.data_editor(
                df_edit_in[["INCLUIR", "SKU", "PRENDA", "GENERO", "TALLA", "STOCK_NUEVO", "PUNTO_REORDEN", "CANT_PEDIR", "COSTO_REF"]],
                use_container_width=True,
                hide_index=True,
                disabled=["SKU", "PRENDA", "GENERO", "TALLA", "STOCK_NUEVO", "PUNTO_REORDEN"],
                column_config={
                    "INCLUIR": st.column_config.CheckboxColumn("Pedir"),
                    "CANT_PEDIR": st.column_config.NumberColumn("Cant. a Pedir", min_value=0, step=1),
                    "COSTO_REF": st.column_config.NumberColumn("Costo Est. Unit ($)", min_value=0, step=1000, format="$%d")
                },
                key="ed_req_rop"
            )

            sel_pedir = editado[(editado["INCLUIR"] == True) & (editado["CANT_PEDIR"] > 0)]
            tot_u_req = int(sel_pedir["CANT_PEDIR"].sum()) if not sel_pedir.empty else 0
            tot_v_req = float((sel_pedir["CANT_PEDIR"] * sel_pedir["COSTO_REF"]).sum()) if not sel_pedir.empty else 0

            r1, r2, r3 = st.columns([1.4, 1.0, 1.6])
            prov_sug = r1.selectbox("Proveedor Sugerido", df_prv["RAZON_SOCIAL"].tolist() if not df_prv.empty else ["Por Definir"], key="req_prov_sug")
            prio_req = r2.selectbox("Prioridad", ["URGENTE", "ALTA", "NORMAL"], key="req_prio")
            obs_req = r3.text_input("Justificación / Observaciones", value="Reposición automática por Punto de Reorden (ROP)", key="req_obs")

            st.info(f"📋 **Resumen borrador:** `{len(sel_pedir)}` SKUs · **`{tot_u_req:,}` unidades** · Presupuesto estimado: **`{fmt_cop(tot_v_req)}`**")

            if st.button("📨 Crear Requisición y Enviar a Aprobación de Gerencia", type="primary", disabled=sel_pedir.empty, key="btn_crear_req_rop"):
                items_req = []
                for _, rr in sel_pedir.iterrows():
                    items_req.append({
                        "sku": rr["SKU"], "prenda": f"{rr['PRENDA']} ({rr['GENERO']})", "talla": str(rr["TALLA"]),
                        "stock_actual": int(rr["STOCK_NUEVO"]), "rop": int(rr["PUNTO_REORDEN"]),
                        "cantidad": int(rr["CANT_PEDIR"]), "costo_estimado": float(rr["COSTO_REF"])
                    })
                try:
                    res = enviar_post_inv({
                        "action": "crear_requisicion",
                        "actor": user["nombre"],
                        "prioridad": prio_req,
                        "proveedor_sugerido": prov_sug,
                        "total_unidades": tot_u_req,
                        "costo_estimado": round(tot_v_req),
                        "observaciones": obs_req.strip(),
                        "items": items_req
                    }, "⏳ Creando requisición de compra...")
                    limpiar_cache()
                    st.success(f"✅ Requisición **{res['id_requisicion']}** creada y lista para aprobación de Don José.")
                    time.sleep(1.2)
                    st.rerun()
                except Exception as e:
                    st.error(f"Error creando requisición: {e}")

        st.divider()
        st.markdown("#### 2️⃣ Bandeja de Requisiciones, Aprobación (Gerencia) y Descarga PDF")
        if df_req.empty:
            st.info("No hay requisiciones generadas aún.")
        else:
            cols_rq = [c for c in ["ID_REQ_COMPRA", "FECHA_SOLICITUD", "SOLICITADO_POR", "PRIORIDAD", "PROVEEDOR_SUGERIDO", "TOTAL_UNIDADES_SOLIC", "UNIDADES_RECIBIDAS", "COSTO_ESTIMADO", "ESTADO", "APROBADO_POR"] if c in df_req.columns]
            st.dataframe(df_req[cols_rq].iloc[::-1], use_container_width=True, hide_index=True)

            req_sel = st.selectbox("Seleccione Requisición para ver PDF o Aprobar:", df_req["ID_REQ_COMPRA"].iloc[::-1].tolist(), key="sel_req_ver")
            row_rq = df_req[df_req["ID_REQ_COMPRA"] == req_sel].iloc[0].to_dict()

            b_pdf, b_apr, b_rec = st.columns([1.4, 1, 1])
            with b_pdf:
                if REPORTLAB_OK:
                    pdf_rq = generar_pdf_requisicion(row_rq)
                    st.download_button(
                        f"📕 Descargar Requisición {req_sel} (.PDF)",
                        data=pdf_rq,
                        file_name=f"REQUISICION_{req_sel}.pdf",
                        mime="application/pdf",
                        use_container_width=True
                    )
            if "aprobar_req" in permisos and row_rq.get("ESTADO") == "PENDIENTE APROBACION":
                if b_apr.button("✅ Aprobar Requisición", type="primary", use_container_width=True):
                    enviar_post_inv({"action": "actualizar_requisicion", "actor": user["nombre"], "id_requisicion": req_sel, "estado": "APROBADA"}, "⏳ Aprobando requisición...")
                    limpiar_cache()
                    st.success(f"✅ Requisición {req_sel} APROBADA.")
                    time.sleep(1)
                    st.rerun()
                if b_rec.button("❌ Rechazar", use_container_width=True):
                    enviar_post_inv({"action": "actualizar_requisicion", "actor": user["nombre"], "id_requisicion": req_sel, "estado": "RECHAZADA"}, "⏳ Rechazando requisición...")
                    limpiar_cache()
                    st.warning(f"Requisición {req_sel} marcada como RECHAZADA.")
                    time.sleep(1)
                    st.rerun()

    # --------------------------------------------------------------------------
    # SUB-TAB 2: PLANIFICADOR DE TELAS (BELLATELA) + CONFECCIÓN (DISTRIDOSE)
    # --------------------------------------------------------------------------
    with sub_bom:
        st.caption(
            "Calcula automáticamente los metros y rollos de tela a pedir a **Bellatela S.A.S.** (incluyendo protector de camisa 0,06 m) "
            "y el costo de corte y confección con **Distridose S.A.S.** por talla."
        )

        iva_def = float(PARAMS.get("IVA_DEFECTO_PCT", 19) or 19)
        mult_iva = 1.0 + (iva_def / 100.0)
        b_nonce = st.session_state.get("bom_editor_nonce", 0)

        # Acciones rápidas para cargar cantidades desde ROP o empezar en cero
        ba1, ba2, ba3 = st.columns([1.6, 1.1, 1.3])
        if ba1.button("⚡ Cargar Cantidades Sugeridas desde ROP", type="primary", use_container_width=True, key="btn_bom_load_rop"):
            mapa_sug = {}
            if not df_sku.empty:
                for _, rs in df_sku.iterrows():
                    mapa_sug[str(rs["SKU"])] = int(rs.get("SUGERIDO_PEDIR", 0))
            st.session_state.bom_cantidades = mapa_sug
            st.session_state.bom_editor_nonce = b_nonce + 1
            st.rerun()
        if ba2.button("🧹 Poner Todo en 0", use_container_width=True, key="btn_bom_clear"):
            st.session_state.bom_cantidades = {}
            st.session_state.bom_editor_nonce = b_nonce + 1
            st.rerun()
        inc_protector = ba3.checkbox("Incluir Protector de Camisa (0,06 m)", value=True, key="bom_inc_prot")

        # Parámetros compactos de tarifas y saldo de tela en taller
        with st.expander("⚙️ Tarifas de Tela, Confección y Saldo en Taller (Editar si cambian precios)", expanded=False):
            p1, p2, p3, p4 = st.columns(4)
            precio_ox = p1.number_input("Oxford $/m (Sin IVA)", min_value=0, value=10084, step=100, key="bom_p_ox")
            precio_mm = p2.number_input("Minimatt $/m (Sin IVA)", min_value=0, value=4202, step=100, key="bom_p_mm")
            maq_cam = p3.number_input("Maquila Camisa (Sin IVA)", min_value=0, value=15000, step=500, key="bom_m_cam")
            maq_pan = p4.number_input("Maquila Pantalón (Sin IVA)", min_value=0, value=15500, step=500, key="bom_m_pan")

            p5, p6, p7, p8 = st.columns(4)
            saldo_ox = p5.number_input("Saldo Oxford en Taller (m)", min_value=0.0, value=0.0, step=1.0, key="bom_sal_ox")
            saldo_mm = p6.number_input("Saldo Minimatt en Taller (m)", min_value=0.0, value=0.0, step=1.0, help="Ej: 18,84 m sobrantes de F115973", key="bom_sal_mm")
            mts_rollo_ox = p7.number_input("Metros / Rollo Oxford", min_value=10.0, value=58.0, step=1.0, key="bom_rol_ox")
            mts_rollo_mm = p8.number_input("Metros / Rollo Minimatt", min_value=10.0, value=55.0, step=1.0, key="bom_rol_mm")

        # Construir tabla editable con stock actual, ROP y consumo técnico exacto
        stk_map = {}
        rop_map = {}
        if not df_sku.empty:
            for _, rs in df_sku.iterrows():
                sk = str(rs["SKU"])
                stk_map[sk] = int(rs.get("STOCK_NUEVO", 0))
                rop_map[sk] = int(rs.get("PUNTO_REORDEN", 0))

        cant_prev = st.session_state.get("bom_cantidades", {})
        filas_bom_in = []
        for sk, desc, talla, mts_u, tipo_t, tipo_m in BOM_TELAS_CATALOGO:
            filas_bom_in.append({
                "SKU": sk,
                "DESCRIPCION": desc,
                "TALLA": talla,
                "STOCK": stk_map.get(sk, 0),
                "ROP": rop_map.get(sk, 0),
                "CANT_TELA_UND": float(mts_u),
                "PEDIDO_TOTAL": int(cant_prev.get(sk, 0)),
                "TIPO_TELA": tipo_t,
                "TIPO_MAQUILA": tipo_m
            })
        df_bom_in = pd.DataFrame(filas_bom_in)

        df_bom_ed = st.data_editor(
            df_bom_in,
            use_container_width=True,
            hide_index=True,
            disabled=["SKU", "DESCRIPCION", "TALLA", "STOCK", "ROP", "TIPO_TELA", "TIPO_MAQUILA"],
            column_config={
                "SKU": st.column_config.TextColumn("SKU", width="small"),
                "DESCRIPCION": st.column_config.TextColumn("Prenda", width="medium"),
                "TALLA": st.column_config.TextColumn("Talla", width="small"),
                "STOCK": st.column_config.NumberColumn("Stock", width="small"),
                "ROP": st.column_config.NumberColumn("ROP", width="small"),
                "CANT_TELA_UND": st.column_config.NumberColumn("Tela x Und (m)", min_value=0.10, max_value=5.00, step=0.01, format="%.2f"),
                "PEDIDO_TOTAL": st.column_config.NumberColumn("Pedido Total (Und)", min_value=0, max_value=5000, step=1),
                "TIPO_TELA": st.column_config.TextColumn("Tela", width="small"),
                "TIPO_MAQUILA": None
            },
            key=f"ed_bom_telas_{b_nonce}"
        )

        # Calcular totales exactos de las filas con PEDIDO_TOTAL > 0
        df_sel = df_bom_ed[df_bom_ed["PEDIDO_TOTAL"] > 0].copy()
        if df_sel.empty:
            st.info("Haz clic en **⚡ Cargar Cantidades Sugeridas desde ROP** o digita cantidades en **Pedido Total (Und)** para calcular metros de tela y costos.")
        else:
            df_sel["TELA_TOTAL"] = (df_sel["PEDIDO_TOTAL"] * df_sel["CANT_TELA_UND"]).round(2)
            df_sel["COSTO_TELA_SIN_IVA"] = df_sel.apply(
                lambda r: round(r["TELA_TOTAL"] * (precio_ox if r["TIPO_TELA"] == "OXFORD" else precio_mm)), axis=1
            )
            df_sel["COSTO_MAQ_SIN_IVA"] = df_sel.apply(
                lambda r: round(r["PEDIDO_TOTAL"] * (maq_cam if r["TIPO_MAQUILA"] == "CAMISA" else maq_pan)), axis=1
            )
            df_sel["COSTO_TOTAL_SIN_IVA"] = df_sel["COSTO_TELA_SIN_IVA"] + df_sel["COSTO_MAQ_SIN_IVA"]

            und_cam = int(df_sel[df_sel["TIPO_MAQUILA"] == "CAMISA"]["PEDIDO_TOTAL"].sum())
            und_pan = int(df_sel[df_sel["TIPO_MAQUILA"] == "PANTALON"]["PEDIDO_TOTAL"].sum())

            # Agregar fila automática de Protector de Camisa (0.06 m Oxford por cada camisa/blusa)
            if inc_protector and und_cam > 0:
                mts_prot = round(und_cam * PROTECTOR_CAMISA_METROS, 2)
                c_prot = round(mts_prot * precio_ox)
                fila_prot = pd.DataFrame([{
                    "SKU": "INS-PROT-U", "DESCRIPCION": "PROTECTOR DE CAMISA", "TALLA": "U",
                    "STOCK": 0, "ROP": 0, "CANT_TELA_UND": PROTECTOR_CAMISA_METROS,
                    "PEDIDO_TOTAL": und_cam, "TIPO_TELA": "OXFORD", "TIPO_MAQUILA": "INSUMO",
                    "TELA_TOTAL": mts_prot, "COSTO_TELA_SIN_IVA": c_prot,
                    "COSTO_MAQ_SIN_IVA": 0, "COSTO_TOTAL_SIN_IVA": c_prot
                }])
                df_sel_full = pd.concat([df_sel, fila_prot], ignore_index=True)
            else:
                df_sel_full = df_sel.copy()

            ox_bruto = round(float(df_sel_full[df_sel_full["TIPO_TELA"] == "OXFORD"]["TELA_TOTAL"].sum()), 2)
            mm_bruto = round(float(df_sel_full[df_sel_full["TIPO_TELA"] == "MINIMATT"]["TELA_TOTAL"].sum()), 2)
            ox_neto = round(max(0.0, ox_bruto - saldo_ox), 2)
            mm_neto = round(max(0.0, mm_bruto - saldo_mm), 2)

            rollos_ox = math.ceil(ox_neto / mts_rollo_ox) if ox_neto > 0 else 0
            rollos_mm = math.ceil(mm_neto / mts_rollo_mm) if mm_neto > 0 else 0

            ox_sub = round(ox_neto * precio_ox)
            mm_sub = round(mm_neto * precio_mm)
            bellatela_sub = ox_sub + mm_sub
            maq_cam_sub = round(und_cam * maq_cam)
            maq_pan_sub = round(und_pan * maq_pan)
            distridose_sub = maq_cam_sub + maq_pan_sub
            lote_sub = bellatela_sub + distridose_sub
            lote_con_iva = round(lote_sub * mult_iva)

            # Tarjetas Ejecutivas del Pedido de Producción
            m1, m2, m3 = st.columns(3)
            with m1:
                st.markdown(f"""
                <div class="kpi-card blue">
                    <div class="kpi-title">🧵 Bellatela S.A.S. (Telas)</div>
                    <div class="kpi-value">{fmt_cop(bellatela_sub * mult_iva)} <span style="font-size:0.78rem;color:#64748B;">c/IVA</span></div>
                    <div class="kpi-sub">Oxford: <b>{ox_neto:.2f} m</b> ({rollos_ox} rollos) · Minimatt: <b>{mm_neto:.2f} m</b> ({rollos_mm} rollos) · Sin IVA: {fmt_cop(bellatela_sub)}</div>
                </div>
                """, unsafe_allow_html=True)
            with m2:
                st.markdown(f"""
                <div class="kpi-card dark">
                    <div class="kpi-title">✂️ Distridose S.A.S. (Maquila)</div>
                    <div class="kpi-value">{fmt_cop(distridose_sub * mult_iva)} <span style="font-size:0.78rem;color:#64748B;">c/IVA</span></div>
                    <div class="kpi-sub">Camisas/Blusas: <b>{und_cam:,}</b> · Pantalones: <b>{und_pan:,}</b> · Sin IVA: {fmt_cop(distridose_sub)}</div>
                </div>
                """, unsafe_allow_html=True)
            with m3:
                st.markdown(f"""
                <div class="kpi-card">
                    <div class="kpi-title">💰 Total Consolidado Lote</div>
                    <div class="kpi-value">{fmt_cop(lote_con_iva)} <span style="font-size:0.78rem;color:#64748B;">c/IVA</span></div>
                    <div class="kpi-sub"><b>{und_cam + und_pan:,} prendas</b> · Sin IVA: {fmt_cop(lote_sub)} · IVA {int(iva_def)}%: {fmt_cop(lote_con_iva - lote_sub)}</div>
                </div>
                """, unsafe_allow_html=True)

            resumen_bom = {
                "iva_pct": iva_def, "precio_ox": precio_ox, "precio_mm": precio_mm,
                "maquila_cam": maq_cam, "maquila_pan": maq_pan,
                "ox_bruto": ox_bruto, "mm_bruto": mm_bruto,
                "saldo_ox": saldo_ox, "saldo_mm": saldo_mm,
                "ox_neto": ox_neto, "mm_neto": mm_neto,
                "rollos_ox": rollos_ox, "rollos_mm": rollos_mm,
                "ox_sub": ox_sub, "mm_sub": mm_sub,
                "und_cam": und_cam, "und_pan": und_pan,
                "maq_cam_sub": maq_cam_sub, "maq_pan_sub": maq_pan_sub
            }

            st.write("")
            st.markdown("#### 📤 Documentos Independientes por Proveedor (Listos para Enviar)")
            hoy_tag = date.today().strftime("%Y%m%d")
            sp_bel, sp_dis = st.columns(2, gap="large")

            # --- BLOQUE 1: BELLATELA S.A.S. (SOLO COMPRA DE TELAS) ---
            with sp_bel:
                with st.container(border=True):
                    st.markdown("##### 🧵 1. Compra de Telas — BELLATELA S.A.S.")
                    st.caption("Documento exclusivo de metros y rollos de tela (sin tarifas de confección ni datos de Distridose).")
                    hay_tela_pedir = (ox_neto > 0 or mm_neto > 0)
                    if not hay_tela_pedir:
                        st.info("Con el saldo en taller se cubre este lote (0 m nuevos por comprar a Bellatela).")
                    else:
                        bb1, bb2 = st.columns(2)
                        if REPORTLAB_OK:
                            pdf_bel = generar_solicitud_bellatela_pdf(resumen_bom, user["nombre"])
                            bb1.download_button(
                                "📕 Solicitud Bellatela (.PDF)",
                                data=pdf_bel,
                                file_name=f"SOLICITUD_TELAS_BELLATELA_{hoy_tag}.pdf",
                                mime="application/pdf",
                                type="primary",
                                use_container_width=True,
                                key="dl_bel_pdf"
                            )
                        if OPENPYXL_OK:
                            xls_bel = generar_solicitud_bellatela_excel(resumen_bom, user["nombre"])
                            bb2.download_button(
                                "📗 Solicitud Bellatela (.XLSX)",
                                data=xls_bel,
                                file_name=f"SOLICITUD_TELAS_BELLATELA_{hoy_tag}.xlsx",
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                use_container_width=True,
                                key="dl_bel_xlsx"
                            )
                        if st.button("📨 Crear Requisición Formal — Bellatela", use_container_width=True, key="btn_req_bel"):
                            items_bel = []
                            if ox_neto > 0:
                                items_bel.append({"sku": "TEL-OXF-094309", "prenda": "OXFORD CAMISERO CELESTE (MTS)", "talla": f"{rollos_ox} rollos", "stock_actual": saldo_ox, "rop": 0, "cantidad": int(math.ceil(ox_neto)), "costo_estimado": float(precio_ox)})
                            if mm_neto > 0:
                                items_bel.append({"sku": "TEL-MIN-087866", "prenda": "MINIMATT PLUSS TURQUI OSCURO (MTS)", "talla": f"{rollos_mm} rollos", "stock_actual": saldo_mm, "rop": 0, "cantidad": int(math.ceil(mm_neto)), "costo_estimado": float(precio_mm)})
                            try:
                                res_b = enviar_post_inv({
                                    "action": "crear_requisicion",
                                    "actor": user["nombre"],
                                    "prioridad": "ALTA",
                                    "proveedor_sugerido": "BELLATELA S.A.S. (TELAS)",
                                    "total_unidades": int(math.ceil(ox_neto + mm_neto)),
                                    "costo_estimado": int(round(bellatela_sub)),
                                    "observaciones": f"Compra de telas | Oxford: {ox_neto:.2f} m ({rollos_ox} rollos) | Minimatt: {mm_neto:.2f} m ({rollos_mm} rollos)",
                                    "items": items_bel
                                }, "⏳ Creando requisición para Bellatela...")
                                limpiar_cache()
                                st.success(f"✅ Requisición **{res_b['id_requisicion']}** creada para Bellatela S.A.S.")
                                time.sleep(1.0)
                                st.rerun()
                            except Exception as e:
                                st.error(f"Error: {e}")

            # --- BLOQUE 2: DISTRIDOSE S.A.S. (SOLO CORTE Y CONFECCIÓN / MAQUILA) ---
            with sp_dis:
                with st.container(border=True):
                    st.markdown("##### ✂️ 2. Corte y Confección — DISTRIDOSE S.A.S.")
                    st.caption("Orden exclusiva de corte por talla, tela suministrada (metros) y maquila (sin precios de Bellatela).")
                    bd1, bd2 = st.columns(2)
                    if REPORTLAB_OK:
                        pdf_dis = generar_orden_distridose_pdf(df_sel_full, resumen_bom, user["nombre"])
                        bd1.download_button(
                            "📕 Orden Distridose (.PDF)",
                            data=pdf_dis,
                            file_name=f"ORDEN_CONFECCION_DISTRIDOSE_{hoy_tag}.pdf",
                            mime="application/pdf",
                            type="primary",
                            use_container_width=True,
                            key="dl_dis_pdf"
                        )
                    if OPENPYXL_OK:
                        xls_dis = generar_orden_distridose_excel(df_sel_full, resumen_bom, user["nombre"])
                        bd2.download_button(
                            "📗 Orden Distridose (.XLSX)",
                            data=xls_dis,
                            file_name=f"ORDEN_CONFECCION_DISTRIDOSE_{hoy_tag}.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            use_container_width=True,
                            key="dl_dis_xlsx"
                        )
                    if st.button("📨 Crear Requisición Formal — Distridose", use_container_width=True, key="btn_req_dis"):
                        items_dis = []
                        for _, rr in df_sel.iterrows():
                            tar_m = float(maq_cam if rr["TIPO_MAQUILA"] == "CAMISA" else maq_pan)
                            items_dis.append({
                                "sku": rr["SKU"], "prenda": f"MAQUILA {rr['DESCRIPCION']}", "talla": str(rr["TALLA"]),
                                "stock_actual": int(rr["STOCK"]), "rop": int(rr["ROP"]),
                                "cantidad": int(rr["PEDIDO_TOTAL"]), "costo_estimado": tar_m
                            })
                        try:
                            res_d = enviar_post_inv({
                                "action": "crear_requisicion",
                                "actor": user["nombre"],
                                "prioridad": "ALTA",
                                "proveedor_sugerido": "DISTRIDOSE S.A.S. (CONFECCIÓN)",
                                "total_unidades": int(und_cam + und_pan),
                                "costo_estimado": int(round(distridose_sub)),
                                "observaciones": f"Orden de maquila | {und_cam} camisas/blusas + {und_pan} pantalones | Tela asignada: Oxford {ox_bruto:.2f}m, Minimatt {mm_bruto:.2f}m",
                                "items": items_dis
                            }, "⏳ Creando requisición para Distridose...")
                            limpiar_cache()
                            st.success(f"✅ Requisición **{res_d['id_requisicion']}** creada para Distridose S.A.S.")
                            time.sleep(1.0)
                            st.rerun()
                        except Exception as e:
                            st.error(f"Error: {e}")

            # Descarga opcional consolidada (ZIP con los archivos separados + Control Interno SERGEM)
            paq_archivos = []
            if REPORTLAB_OK and (ox_neto > 0 or mm_neto > 0):
                paq_archivos.append({"filename": f"01_BELLATELA/SOLICITUD_TELAS_BELLATELA_{hoy_tag}.pdf", "bytes": generar_solicitud_bellatela_pdf(resumen_bom, user["nombre"])})
            if OPENPYXL_OK and (ox_neto > 0 or mm_neto > 0):
                paq_archivos.append({"filename": f"01_BELLATELA/SOLICITUD_TELAS_BELLATELA_{hoy_tag}.xlsx", "bytes": generar_solicitud_bellatela_excel(resumen_bom, user["nombre"])})
            if REPORTLAB_OK:
                paq_archivos.append({"filename": f"02_DISTRIDOSE/ORDEN_CONFECCION_DISTRIDOSE_{hoy_tag}.pdf", "bytes": generar_orden_distridose_pdf(df_sel_full, resumen_bom, user["nombre"])})
            if OPENPYXL_OK:
                paq_archivos.append({"filename": f"02_DISTRIDOSE/ORDEN_CONFECCION_DISTRIDOSE_{hoy_tag}.xlsx", "bytes": generar_orden_distridose_excel(df_sel_full, resumen_bom, user["nombre"])})
                paq_archivos.append({"filename": f"03_CONTROL_INTERNO_SERGEM/CONSOLIDADO_LOTE_COSTOS_{hoy_tag}.xlsx", "bytes": generar_solicitud_telas_maquila_excel(df_sel_full, resumen_bom, user["nombre"])})

            if paq_archivos:
                st.download_button(
                    "📦 Descargar Paquete Completo Separado por Carpetas (.ZIP: Bellatela + Distridose + Control Interno)",
                    data=empaquetar_actas_zip(paq_archivos),
                    file_name=f"PAQUETE_COMPRA_DOTACION_SEPARADO_{hoy_tag}.zip",
                    mime="application/zip",
                    use_container_width=True,
                    key="dl_bom_zip_sep"
                )

# ==============================================================================
# PESTAÑA 7: KARDEX, CATÁLOGO (COSTOS / ROP) Y CONTEO FÍSICO
# ==============================================================================
def render_tab_kardex_catalogo():
    st.subheader("📜 Kardex Inmutable, Parámetros de Costos/ROP y Toma Física")
    sub_k, sub_cat, sub_cf = st.tabs(["📜 Kardex Histórico", "🏷️ Catálogo SKUs, Costos y ROP", "📋 Conteo Físico (Auditoría)"])

    with sub_k:
        if df_kar.empty:
            st.info("No hay movimientos en el Kardex.")
        else:
            kf1, kf2, kf3 = st.columns(3)
            tipos_m = sorted(df_kar["TIPO_MOV"].astype(str).unique())
            f_tm = kf1.multiselect("Tipo de Movimiento", tipos_m, key="kar_tm")
            f_sku_k = kf2.text_input("Filtrar por SKU o Prenda", key="kar_sku")
            f_ter = kf3.text_input("Filtrar por Cédula, Colaborador o Documento", key="kar_ter")

            df_kv = df_kar.iloc[::-1].copy()
            if f_tm:
                df_kv = df_kv[df_kv["TIPO_MOV"].isin(f_tm)]
            if f_sku_k.strip():
                q = f_sku_k.strip()
                df_kv = df_kv[df_kv["SKU"].astype(str).str.contains(q, case=False, na=False) | df_kv["PRENDA"].astype(str).str.contains(q, case=False, na=False)]
            if f_ter.strip():
                q = f_ter.strip()
                df_kv = df_kv[
                    df_kv["CEDULA_COLAB"].astype(str).str.contains(q, case=False, na=False) |
                    df_kv["NOMBRE_COLAB"].astype(str).str.contains(q, case=False, na=False) |
                    df_kv["DOC_REFERENCIA"].astype(str).str.contains(q, case=False, na=False)
                ]
            st.dataframe(df_kv, use_container_width=True, hide_index=True)
            st.download_button(
                "📥 Descargar Kardex Filtrado (.CSV)",
                data=df_kv.to_csv(index=False).encode("utf-8-sig"),
                file_name=f"KARDEX_SERGEM_{date.today()}.csv",
                mime="text/csv"
            )

    with sub_cat:
        if "catalogo" not in permisos:
            st.info("Solo Gerencia y Administrador pueden editar costos maestros, parámetros de ROP o crear nuevos SKUs.")
        else:
            modo_s = st.radio("Acción:", ["✏️ Editar Costo / ROP de SKU Existente", "➕ Crear Nuevo SKU"], horizontal=True)
            if modo_s.startswith("✏️"):
                sku_ed = st.selectbox("Seleccione SKU:", df_sku["SKU"].tolist(), key="cat_ed_sku")
                rs = df_sku[df_sku["SKU"] == sku_ed].iloc[0]
                with st.form("form_edit_sku"):
                    x1, x2, x3, x4 = st.columns(4)
                    n_cpp = x1.number_input("Costo Promedio ($)", min_value=0, value=int(rs["COSTO_PROMEDIO"]), step=1000)
                    n_ult = x2.number_input("Último Costo ($)", min_value=0, value=int(rs["ULTIMO_COSTO"]), step=1000)
                    n_dem = x3.number_input("Demanda Mensual Est.", min_value=0.0, value=float(rs["DEMANDA_MENSUAL_EST"]), step=0.5)
                    n_lt = x4.number_input("Lead Time Prov. (días)", min_value=1, value=int(rs["LEAD_TIME_DIAS"] or 10))
                    x5, x6, x7, x8 = st.columns(4)
                    n_seg = x5.number_input("Stock Seguridad", min_value=0, value=int(rs["STOCK_SEGURIDAD"]))
                    n_max = x6.number_input("Stock Máximo", min_value=0, value=int(rs["STOCK_MAXIMO"]))
                    n_prv = x7.text_input("Proveedor Habitual", value=str(rs["PROVEEDOR_HABITUAL"]))
                    n_act = x8.selectbox("Activo", ["SI", "NO"], index=0 if str(rs["ACTIVO"]).upper() == "SI" else 1)

                    rop_prev = math.ceil((n_dem / 30.0) * n_lt + n_seg) if n_dem > 0 else n_seg
                    st.caption(f"📐 Punto de Reorden (ROP) resultante con estos parámetros: **{rop_prev} unidades**")

                    if st.form_submit_button("💾 Guardar Cambios del SKU", type="primary", use_container_width=True):
                        enviar_post_inv({
                            "action": "upsert_sku",
                            "actor": user["nombre"],
                            "data": {
                                "SKU": sku_ed, "COSTO_PROMEDIO": n_cpp, "ULTIMO_COSTO": n_ult,
                                "DEMANDA_MENSUAL_EST": n_dem, "LEAD_TIME_DIAS": n_lt,
                                "STOCK_SEGURIDAD": n_seg, "STOCK_MAXIMO": n_max,
                                "PROVEEDOR_HABITUAL": n_prv, "ACTIVO": n_act
                            }
                        }, "⏳ Actualizando SKU...")
                        limpiar_cache()
                        st.success(f"✅ SKU {sku_ed} actualizado.")
                        time.sleep(1)
                        st.rerun()
            else:
                with st.form("form_new_sku"):
                    n1, n2, n3, n4 = st.columns(4)
                    c_sku = n1.text_input("Código SKU * (ej: GOR-U-U)").strip().upper()
                    c_cat = n2.selectbox("Categoría", CATEGORIAS_SKU)
                    c_pre = n3.text_input("Nombre Prenda * (ej: GORRA CORPORATIVA)").strip().upper()
                    c_gen = n4.selectbox("Género", GENEROS_SKU)
                    n5, n6, n7, n8 = st.columns(4)
                    c_tal = n5.text_input("Talla * (ej: UNICA, M, 40)").strip().upper()
                    c_tip = n6.selectbox("Tipo Activo", TIPOS_ACTIVO)
                    c_und = n7.selectbox("Unidad", UNIDADES_SKU)
                    c_cos = n8.number_input("Costo Inicial ($)", min_value=0, value=0, step=1000)
                    if st.form_submit_button("➕ Crear SKU en Catálogo", type="primary", use_container_width=True):
                        if not c_sku or not c_pre or not c_tal:
                            st.error("SKU, Prenda y Talla son obligatorios.")
                        else:
                            enviar_post_inv({
                                "action": "upsert_sku",
                                "actor": user["nombre"],
                                "data": {
                                    "SKU": c_sku, "CATEGORIA": c_cat, "PRENDA": c_pre, "GENERO": c_gen,
                                    "TALLA": c_tal, "TIPO_ACTIVO": c_tip, "UNIDAD": c_und,
                                    "COSTO_PROMEDIO": c_cos, "ULTIMO_COSTO": c_cos, "ACTIVO": "SI"
                                }
                            }, "⏳ Creando SKU...")
                            limpiar_cache()
                            st.success(f"✅ SKU {c_sku} creado.")
                            time.sleep(1)
                            st.rerun()

    with sub_cf:
        if "conteo" not in permisos:
            st.info("No tienes permisos para registrar o revisar conteos físicos.")
        else:
            st.markdown("#### 📋 Toma de Inventario Físico (Ingreso Directo por Talla)")
            st.caption(
                "Abre el artículo y digita directamente en cada cajita de talla la cantidad física contada (ideal para celular). "
                "El ajuste quedará **PENDIENTE DE APROBACIÓN** para los roles **Administrador** y **Gerencia** (nadie aprueba su propio conteo)."
            )

            cf_nonce = st.session_state.get("cf_form_nonce", 0)
            es_aprobador_cf = ("aprobar_req" in permisos)

            borrador_rec = _cargar_borrador_conteo_respaldo()
            if borrador_rec and not st.session_state.get(f"_cf_init_{cf_nonce}"):
                if borrador_rec.get("condicion") in ("NUEVO", "RECUPERADO"):
                    st.session_state[f"cf_cond_{cf_nonce}"] = borrador_rec["condicion"]
                if borrador_rec.get("obs"):
                    st.session_state[f"cf_obs_{cf_nonce}"] = borrador_rec["obs"]
                for sk_b, val_b in (borrador_rec.get("cantidades") or {}).items():
                    st.session_state[f"cf_num_{cf_nonce}_{sk_b}"] = int(val_b)
                st.session_state[f"_cf_init_{cf_nonce}"] = True

            if st.session_state.get("ultimo_aviso_cf"):
                st.success(st.session_state.ultimo_aviso_cf)
                st.session_state.ultimo_aviso_cf = None

            pendientes_cf = []
            if es_aprobador_cf and PARAMS:
                for pk, pv in PARAMS.items():
                    if str(pk).startswith("CONTEO_PEND_") and str(pv).startswith("PENDIENTE|"):
                        pts = str(pv).split("|")
                        id_c_p = pts[1] if len(pts) > 1 else str(pk)
                        fec_c_p = pts[2] if len(pts) > 2 else ""
                        act_c_p = pts[3] if len(pts) > 3 else ""
                        n_sk_p = pts[4] if len(pts) > 4 else "0"
                        obs_c_p = pts[5] if len(pts) > 5 else ""
                        b64_p = pts[6] if len(pts) > 6 else ""
                        items_c_p = []
                        if b64_p:
                            try:
                                items_c_p = json.loads(base64.b64decode(b64_p.encode("utf-8")).decode("utf-8"))
                            except Exception:
                                items_c_p = []
                        pendientes_cf.append({
                            "clave": str(pk),
                            "id_conteo": id_c_p,
                            "fecha": fec_c_p,
                            "actor": act_c_p,
                            "n_skus": n_sk_p,
                            "obs": obs_c_p,
                            "items": items_c_p
                        })

            if pendientes_cf:
                with st.container(border=True):
                    st.markdown("##### 🔔 Conteos Físicos Pendientes de Aprobación (Administrador / Gerencia)")
                    for pcf in pendientes_cf:
                        mismo_actor = (str(pcf["actor"]).strip().lower() == str(user["nombre"]).strip().lower())
                        with st.expander(
                            f"⏳ **{pcf['id_conteo']}** · Reportado por: **{pcf['actor']}** ({pcf['fecha']}) · {pcf['n_skus']} SKU(s)",
                            expanded=True
                        ):
                            if pcf["obs"]:
                                st.caption(f"📝 Motivo / Soporte: {pcf['obs']}")
                            if pcf["items"]:
                                df_prev_c = pd.DataFrame(pcf["items"])
                                cols_show_c = [c for c in ["sku", "prenda", "talla", "estado_prenda", "teorico", "fisico", "diferencia", "impacto_sin_iva"] if c in df_prev_c.columns]
                                st.dataframe(df_prev_c[cols_show_c], use_container_width=True, hide_index=True)

                            if mismo_actor:
                                st.info(
                                    f"🔒 **Segregación de funciones:** Este conteo fue registrado por **{pcf['actor']}**. "
                                    "Debe ser aprobado o rechazado por otro usuario con rol **Administrador** o **Gerencia**."
                                )
                            else:
                                ac_b1, ac_b2 = st.columns(2)
                                if ac_b1.button(
                                    f"✅ Aprobar y Aplicar al Inventario ({pcf['id_conteo']})",
                                    type="primary",
                                    use_container_width=True,
                                    key=f"btn_apr_cf_{pcf['id_conteo']}"
                                ):
                                    try:
                                        for it_ap in pcf["items"]:
                                            enviar_post_inv({
                                                "action": "registrar_ajuste_conteo",
                                                "actor": f"{user['nombre']} (Aprueba conteo de {pcf['actor']})",
                                                "sku": it_ap["sku"],
                                                "estado_prenda": it_ap.get("estado_prenda", "NUEVO"),
                                                "conteo_fisico": int(it_ap["fisico"]),
                                                "observaciones": f"[{pcf['id_conteo']} - Aprobado por {user['nombre']} | Reg.: {pcf['actor']}] {pcf['obs']}"
                                            }, f"⏳ Aplicando ajuste de {it_ap['sku']}...")

                                        enviar_post_inv({
                                            "action": "update_parametro",
                                            "actor": user["nombre"],
                                            "clave": pcf["clave"],
                                            "valor": f"APROBADO|{pcf['id_conteo']}|Por:{user['nombre']}|Fecha:{_hoy_str_py()}"
                                        }, "⏳ Cerrando solicitud de conteo...")

                                        limpiar_cache()
                                        st.session_state.ultimo_aviso_cf = (
                                            f"✅ **Conteo {pcf['id_conteo']} APROBADO y aplicado al inventario y Kardex** "
                                            f"({len(pcf['items'])} SKU(s) actualizados)."
                                        )
                                        st.rerun()
                                    except Exception as e:
                                        st.error(f"❌ Error al aprobar conteo: {e}")

                                if ac_b2.button(
                                    f"❌ Rechazar Conteo ({pcf['id_conteo']})",
                                    use_container_width=True,
                                    key=f"btn_rec_cf_{pcf['id_conteo']}"
                                ):
                                    try:
                                        enviar_post_inv({
                                            "action": "update_parametro",
                                            "actor": user["nombre"],
                                            "clave": pcf["clave"],
                                            "valor": f"RECHAZADO|{pcf['id_conteo']}|Por:{user['nombre']}|Fecha:{_hoy_str_py()}"
                                        }, "⏳ Rechazando conteo...")
                                        limpiar_cache()
                                        st.session_state.ultimo_aviso_cf = f"🛑 Conteo **{pcf['id_conteo']}** rechazado."
                                        st.rerun()
                                    except Exception as e:
                                        st.error(f"❌ Error al rechazar conteo: {e}")

            st.divider()

            cf_h1, cf_h2, cf_h3 = st.columns([1.8, 1.0, 1.2])
            filtro_gen_cf = cf_h1.radio(
                "Filtrar artículos:",
                ["Todos", "Hombre", "Mujer", "Unisex / Otros"],
                horizontal=True,
                label_visibility="collapsed",
                key="cf_filt_gen"
            )
            cond_cf = cf_h2.selectbox("Condición", ["NUEVO", "RECUPERADO"], key=f"cf_cond_{cf_nonce}")
            solo_stk_cf = cf_h3.checkbox("Solo tallas con stock > 0", value=False, key="cf_solo_stk")

            skus_cf_df, grupos_cf = _preparar_grupos_skus(df_sku, filtro_gen_cf)

            contadas_en_grupo_map = {}
            for _, r_all in df_sku.iterrows():
                sk_a = str(r_all["SKU"])
                teor_a = int(r_all["STOCK_NUEVO"] if cond_cf == "NUEVO" else r_all["STOCK_RECUPERADO"])
                k_num = f"cf_num_{cf_nonce}_{sk_a}"
                if k_num in st.session_state:
                    v_dig = int(st.session_state[k_num])
                    if v_dig != teor_a:
                        grp_a = f"{r_all['PRENDA']}" if str(r_all["GENERO"]).upper() == "UNISEX" else f"{r_all['PRENDA']} ({r_all['GENERO']})"
                        contadas_en_grupo_map[grp_a] = contadas_en_grupo_map.get(grp_a, 0) + 1

            items_con_diff = []
            for _, gm in grupos_cf.iterrows():
                g_nombre = gm["_GRUPO"]
                g_icono = _icono_prenda(gm["PRENDA"], gm["CATEGORIA"])
                df_g = skus_cf_df[skus_cf_df["_GRUPO"] == g_nombre].copy()
                if solo_stk_cf:
                    col_chk_stk = "STOCK_NUEVO" if cond_cf == "NUEVO" else "STOCK_RECUPERADO"
                    df_g = df_g[df_g[col_chk_stk] > 0]
                if df_g.empty:
                    continue

                n_cont_g = contadas_en_grupo_map.get(g_nombre, 0)
                tot_g = int(df_g["STOCK_NUEVO" if cond_cf == "NUEVO" else "STOCK_RECUPERADO"].sum())
                badge_g = f" — ✅ {n_cont_g} talla(s) contada(s)" if n_cont_g > 0 else f" (Sistema: {tot_g})"

                with st.expander(f"{g_icono} **{g_nombre}**{badge_g}", expanded=(n_cont_g > 0)):
                    for _, rt in df_g.iterrows():
                        sku_i = str(rt["SKU"])
                        talla_i = str(rt["TALLA"])
                        teorico_i = int(rt["STOCK_NUEVO"] if cond_cf == "NUEVO" else rt["STOCK_RECUPERADO"])
                        cpp_i = float(rt["COSTO_PROMEDIO"]) if cond_cf == "NUEVO" else 0.0

                        row_l, row_r = st.columns([1.15, 1.35], vertical_alignment="center")
                        with row_l:
                            st.markdown(f"**Talla {talla_i}** · <span style='color:#64748B;'>Sistema: {teorico_i}</span>", unsafe_allow_html=True)
                        with row_r:
                            fisico_i = st.number_input(
                                f"Cantidad física Talla {talla_i}",
                                min_value=0,
                                max_value=10000,
                                value=teorico_i,
                                step=1,
                                label_visibility="collapsed",
                                key=f"cf_num_{cf_nonce}_{sku_i}"
                            )

                        diff_i = int(fisico_i) - teorico_i
                        if diff_i != 0:
                            items_con_diff.append({
                                "sku": sku_i,
                                "prenda": str(rt["PRENDA"]),
                                "talla": talla_i,
                                "estado_prenda": cond_cf,
                                "teorico": teorico_i,
                                "fisico": int(fisico_i),
                                "diferencia": diff_i,
                                "impacto_sin_iva": int(round(abs(diff_i) * cpp_i))
                            })

            st.divider()

            obs_cf = st.text_input(
                "Motivo / Soporte de la Toma Física *",
                placeholder="Ej: Conteo físico completo de bodega verificado hoy...",
                key=f"cf_obs_{cf_nonce}"
            )

            dict_cajas_actuales = {}
            for k_s, v_s in st.session_state.items():
                if str(k_s).startswith(f"cf_num_{cf_nonce}_"):
                    sk_extraido = str(k_s).replace(f"cf_num_{cf_nonce}_", "", 1)
                    dict_cajas_actuales[sk_extraido] = int(v_s)

            if dict_cajas_actuales or obs_cf.strip():
                _guardar_borrador_conteo_respaldo({
                    "condicion": cond_cf,
                    "obs": obs_cf.strip(),
                    "cantidades": dict_cajas_actuales,
                    "actualizado": datetime.now().strftime("%H:%M:%S")
                })

            b_respaldo = st.session_state.get("cf_borrador_guardado")
            if b_respaldo and b_respaldo.get("actualizado"):
                st.caption(f"🛡️ *Progreso guardado automáticamente en esta sesión/URL ({b_respaldo['actualizado']}) — no se pierde si minimizas o recargas.*")

            if not items_con_diff:
                st.info("Digita las cantidades físicas reales en las tallas que desees ajustar; aquí aparecerá el resumen final cuando hayas terminado todo.")
            else:
                st.markdown("**📊 Resumen Final de Diferencias Detectadas (Listo para Revisar y Enviar):**")
                for it_d in items_con_diff:
                    st.markdown(
                        f"- **{it_d['prenda']} — Talla {it_d['talla']}** (`{it_d['sku']}`): "
                        f"Sistema `{it_d['teorico']}` → Físico **`{it_d['fisico']}`** (`{it_d['diferencia']:+d}` und · {fmt_cop(it_d['impacto_sin_iva'])})"
                    )

                c_sub1, c_sub2 = st.columns([2.2, 1])
                if c_sub1.button(
                    "📤 Enviar Conteo Final a Aprobación",
                    type="primary",
                    use_container_width=True,
                    key=f"btn_pre_enviar_cf_{cf_nonce}"
                ):
                    if not obs_cf.strip():
                        st.session_state.cf_confirmar_envio = False
                        st.error("Indica el motivo / soporte del conteo físico antes de enviarlo a aprobación.")
                    else:
                        st.session_state.cf_confirmar_envio = True

                if c_sub2.button("🧹 Limpiar Todo el Conteo", use_container_width=True, key=f"btn_clr_cf_{cf_nonce}"):
                    for k in list(st.session_state.keys()):
                        if k.startswith((f"cf_num_{cf_nonce}_", f"cf_obs_{cf_nonce}", f"cf_cond_{cf_nonce}", f"_cf_init_{cf_nonce}")):
                            del st.session_state[k]
                    _limpiar_borrador_conteo()
                    st.session_state.cf_form_nonce = cf_nonce + 1
                    st.rerun()

                if st.session_state.get("cf_confirmar_envio"):
                    if not obs_cf.strip():
                        st.session_state.cf_confirmar_envio = False
                        st.error("Indica el motivo / soporte del conteo físico antes de enviarlo a aprobación.")
                    else:
                        with st.container(border=True):
                            st.warning(
                                f"⚠️ **¿Confirmas que ya terminaste todo el conteo y deseas enviar {len(items_con_diff)} diferencia(s) a aprobación "
                                f"de Administrador y Gerencia?**"
                            )
                            cf_y, cf_n = st.columns(2)
                            if cf_y.button(
                                "✅ Sí, enviar a aprobación ahora",
                                type="primary",
                                use_container_width=True,
                                key=f"btn_conf_yes_cf_{cf_nonce}"
                            ):
                                try:
                                    id_cnt = "CNT-" + datetime.now().strftime("%Y%m%d-%H%M%S")
                                    obs_limpia = obs_cf.strip().replace("|", "/")
                                    b64_items = base64.b64encode(json.dumps(items_con_diff, ensure_ascii=False).encode("utf-8")).decode("utf-8")
                                    valor_param = f"PENDIENTE|{id_cnt}|{_hoy_str_py()}|{user['nombre']}|{len(items_con_diff)}|{obs_limpia}|{b64_items}"

                                    enviar_post_inv({
                                        "action": "update_parametro",
                                        "actor": user["nombre"],
                                        "clave": f"CONTEO_PEND_{id_cnt}",
                                        "valor": valor_param
                                    }, "⏳ Enviando conteo físico a aprobación de Administrador y Gerencia...")

                                    for k in list(st.session_state.keys()):
                                        if k.startswith((f"cf_num_{cf_nonce}_", f"cf_obs_{cf_nonce}", f"cf_cond_{cf_nonce}", f"_cf_init_{cf_nonce}")):
                                            del st.session_state[k]
                                    _limpiar_borrador_conteo()
                                    st.session_state.cf_form_nonce = cf_nonce + 1
                                    limpiar_cache()
                                    st.session_state.ultimo_aviso_cf = (
                                        f"📤 **Conteo físico {id_cnt} enviado a aprobación** ({len(items_con_diff)} talla(s) con diferencia). "
                                        "Los roles **Administrador** y **Gerencia** ya tienen la notificación activa."
                                    )
                                    st.rerun()
                                except Exception as e:
                                    st.error(f"❌ Error enviando conteo a aprobación: {e}")

                            if cf_n.button(
                                "↩️ No, seguir editando",
                                use_container_width=True,
                                key=f"btn_conf_no_cf_{cf_nonce}"
                            ):
                                st.session_state.cf_confirmar_envio = False
                                st.rerun()

# ==============================================================================
# PESTAÑA 8: ADMINISTRACIÓN, PROVEEDORES, USUARIOS Y AUDITORÍA
# ==============================================================================
def render_tab_admin():
    st.subheader("⚙️ Administración del Sistema, Proveedores y Bitácora")
    sa1, sa2, sa3, sa4 = st.tabs(["🏢 Proveedores y Bodegas", "👥 Usuarios y PIN", "🔧 Parámetros", "🛡️ Auditoría"])

    with sa1:
        c_p, c_b = st.columns(2, gap="large")
        with c_p:
            st.markdown("##### 🏢 Proveedores")
            if not df_prv.empty:
                st.dataframe(df_prv, use_container_width=True, hide_index=True)
            with st.form("form_prv"):
                p_id = st.text_input("ID Proveedor (ej: PRV-003)").strip().upper()
                p_rs = st.text_input("Razón Social *").strip().upper()
                p_nit = st.text_input("NIT").strip()
                p_tel = st.text_input("Teléfono / Contacto").strip()
                p_lt = st.number_input("Lead Time Promedio (días)", min_value=1, value=10)
                if st.form_submit_button("💾 Guardar Proveedor", type="primary", use_container_width=True):
                    if p_id and p_rs:
                        enviar_post_inv({
                            "action": "upsert_proveedor", "actor": user["nombre"],
                            "data": {"ID_PROV": p_id, "RAZON_SOCIAL": p_rs, "NIT": p_nit, "TELEFONO": p_tel, "LEAD_TIME_PROM_DIAS": p_lt, "ACTIVO": "SI"}
                        }, "⏳ Guardando proveedor...")
                        limpiar_cache()
                        st.success("✅ Proveedor guardado.")
                        st.rerun()
        with c_b:
            st.markdown("##### 🗺️ Bodegas y Custodios")
            if not df_bod.empty:
                st.dataframe(df_bod, use_container_width=True, hide_index=True)
            with st.form("form_bod"):
                b_id = st.text_input("ID Bodega (ej: BOD-05 o CUS-03)").strip().upper()
                b_nom = st.text_input("Nombre Sede / Custodio *").strip()
                b_tip = st.selectbox("Tipo", ["Sede Satélite", "Custodio Temporal", "Bodega Principal"])
                b_ciu = st.text_input("Ciudad").strip()
                b_res = st.text_input("Responsable").strip()
                if st.form_submit_button("💾 Guardar Bodega / Custodio", type="primary", use_container_width=True):
                    if b_id and b_nom:
                        enviar_post_inv({
                            "action": "upsert_bodega", "actor": user["nombre"],
                            "data": {"ID_BODEGA": b_id, "NOMBRE_BODEGA": b_nom, "TIPO": b_tip, "CIUDAD": b_ciu, "RESPONSABLE": b_res, "ACTIVO": "SI"}
                        }, "⏳ Guardando bodega...")
                        limpiar_cache()
                        st.success("✅ Bodega guardada.")
                        st.rerun()

    with sa2:
        if not df_usr.empty:
            st.dataframe(df_usr, use_container_width=True, hide_index=True)
        with st.form("form_usr"):
            u1, u2, u3 = st.columns(3)
            ul = u1.text_input("Usuario (login) *").strip().lower()
            un = u2.text_input("Nombre Completo *").strip()
            ur = u3.selectbox("Rol", ROLES_SISTEMA)
            u4, u5, u6 = st.columns(3)
            up = u4.text_input("PIN *", max_chars=8).strip()
            us = u5.text_input("Sede Asignada", value="Nacional").strip()
            ua = u6.selectbox("Activo", ["SI", "NO"])
            if st.form_submit_button("💾 Crear / Actualizar Usuario", type="primary", use_container_width=True):
                if ul and un and up:
                    enviar_post_inv({
                        "action": "upsert_usuario", "actor": user["nombre"],
                        "data": {"USUARIO": ul, "NOMBRE": un, "ROL": ur, "PIN": up, "SEDE_ASIGNADA": us, "ACTIVO": ua}
                    }, "⏳ Guardando usuario...")
                    limpiar_cache()
                    st.success("✅ Usuario guardado.")
                    st.rerun()

    with sa3:
        if not df_par.empty:
            st.dataframe(df_par, use_container_width=True, hide_index=True)
        with st.form("form_par"):
            p_k = st.selectbox("Parámetro a modificar:", ["PERIODO_DOTACION_ACTUAL", "RESPONSABLE_DEFAULT", "BLOQUEAR_STOCK_NEGATIVO", "IVA_DEFECTO_PCT"])
            p_v = st.text_input("Nuevo Valor", value=PARAMS.get(p_k, ""))
            if st.form_submit_button("💾 Actualizar Parámetro", type="primary"):
                enviar_post_inv({"action": "update_parametro", "actor": user["nombre"], "clave": p_k, "valor": p_v.strip()}, "⏳ Actualizando...")
                limpiar_cache()
                st.success("✅ Parámetro actualizado.")
                st.rerun()

    with sa4:
        if not df_his.empty:
            st.dataframe(df_his.iloc[::-1], use_container_width=True, hide_index=True)
        else:
            st.info("Sin registros de auditoría todavía.")

# ==============================================================================
# RENDERIZADO DE PESTAÑAS SEGÚN ROL
# ==============================================================================
tabs_cfg = []
if "tablero" in permisos:
    tabs_cfg.append(("📊 Tablero y Stock", render_tab_tablero))
if "gerencia_costos" in permisos:
    tabs_cfg.append(("💼 Costos y Gerencia", render_tab_gerencia_costos))
if "entregas" in permisos:
    tabs_cfg.append(("📦 Entregas y Actas", render_tab_entregas))
if "compras" in permisos:
    tabs_cfg.append(("🚚 Ingresos / Facturas", render_tab_compras))
if "devoluciones" in permisos:
    tabs_cfg.append(("↩️ Devoluciones y Paz y Salvo", render_tab_devoluciones))
if "custodia" in permisos:
    tabs_cfg.append(("🗺️ Custodia / Sedes", render_tab_custodia))
if "requisiciones" in permisos:
    tabs_cfg.append(("📝 Requisiciones (ROP)", render_tab_requisiciones))
if "kardex" in permisos:
    tabs_cfg.append(("📜 Kardex, Costos y Conteo", render_tab_kardex_catalogo))
if "admin" in permisos:
    tabs_cfg.append(("⚙️ Administración", render_tab_admin))

st_tabs = st.tabs([t[0] for t in tabs_cfg])
for idx, (_, fn) in enumerate(tabs_cfg):
    with st_tabs[idx]:
        fn()
