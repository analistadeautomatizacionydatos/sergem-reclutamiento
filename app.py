import streamlit as st
import streamlit.components.v1 as components
import pandas as pd
import requests
from datetime import datetime, date, timedelta
import time
import os
import re
import io
import json
import base64
import zipfile
import hashlib
import html
from urllib.parse import quote
import docx

try:
    from PIL import Image, ImageOps
    PIL_OK = True
except Exception:
    PIL_OK = False

try:
    from reportlab.lib.pagesizes import letter, landscape
    from reportlab.lib import colors
    from reportlab.lib.units import inch
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.platypus import (
        SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle,
        PageBreak, Image as RLImage
    )
    from reportlab.graphics.shapes import Drawing, String
    from reportlab.graphics.charts.barcharts import HorizontalBarChart
    REPORTLAB_OK = True
except Exception:
    REPORTLAB_OK = False

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    OPENPYXL_OK = True
except Exception:
    OPENPYXL_OK = False

try:
    from pypdf import PdfReader, PdfWriter
    PYPDF_OK = True
except Exception:
    PYPDF_OK = False

# ==============================================================================
# CONFIGURACIÓN DE PÁGINA E ÍCONO DEL NAVEGADOR
# ==============================================================================
ICON_PATH = "sergem.ico" if os.path.exists("sergem.ico") else "🚚"
LOGO_PATH = "sergemLogo.png" if os.path.exists("sergemLogo.png") else None

st.set_page_config(
    page_title="SERGEM S.A.S. | Gestión de Requerimientos",
    page_icon=ICON_PATH,
    layout="wide",
    initial_sidebar_state="expanded"
)

# ==============================================================================
# CSS CORPORATIVO, ANTI-PARPADEO Y BLOQUEO LIMPIO DE BOTONES EN ACCIÓN MANUAL
# ==============================================================================
st.markdown("""
<style>
    :root { color-scheme: light only; }
    .stApp {
        background-color: #F4F6F9 !important;
        color: #1E293B !important;
    }

    /* Mantener la pantalla siempre nítida (sin desteñirse), bloqueando SOLO los botones al hacer clic */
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

    /* Aviso flotante limpio y elegante solo cuando se guarda un cambio */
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
    div[class*="profileContainer"] {display: none !important; visibility: hidden !important;}
    div[class*="StatusWidget"] {display: none !important; visibility: hidden !important;}
    button[title="View app source on GitHub"] {display: none !important;}
    a[href*="github.com"] {display: none !important;}
    a[href*="streamlit.io"] {display: none !important;}

    header[data-testid="stHeader"] {
        background-color: transparent !important;
    }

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
        font-size: 1.65rem;
        font-weight: 800;
        color: #0F172A !important;
        line-height: 1.1;
    }
    .kpi-sub {
        font-size: 0.72rem;
        color: #64748B !important;
        margin-top: 3px;
    }

    .veh-bar {
        background-color: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-radius: 10px;
        padding: 10px 16px;
        margin-top: 8px;
        margin-bottom: 14px;
        display: flex;
        flex-wrap: wrap;
        gap: 12px;
        align-items: center;
        justify-content: space-between;
        box-shadow: 0 1px 4px rgba(0,0,0,0.03);
    }
    .veh-item {
        background: #F8FAFC;
        border: 1px solid #E2E8F0;
        border-radius: 8px;
        padding: 6px 12px;
        font-size: 0.84rem;
        font-weight: 600;
        color: #1E293B;
    }
    .veh-badge {
        background: #D90429;
        color: #FFFFFF !important;
        padding: 2px 8px;
        border-radius: 12px;
        font-weight: 800;
        margin-left: 6px;
        font-size: 0.8rem;
    }

    .req-queue-card {
        background-color: #FFFFFF;
        border: 1px solid #CBD5E1;
        border-left: 5px solid #94A3B8;
        border-radius: 8px;
        padding: 10px 12px;
        margin-bottom: 6px;
    }
    .req-queue-card.selected {
        background-color: #FFF1F2;
        border-color: #D90429;
        border-left: 6px solid #D90429;
    }
    .req-queue-card.urgente { border-left-color: #D90429; }
    .req-queue-card.proxima { border-left-color: #F59E0B; }
    .req-queue-card.atiempo { border-left-color: #10B981; }

    .stTabs [data-baseweb="tab-list"] {
        gap: 6px;
        background-color: #E2E8F0;
        padding: 5px;
        border-radius: 10px;
        flex-wrap: wrap;
    }
    .stTabs [data-baseweb="tab"] {
        border-radius: 7px;
        padding: 8px 16px;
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

    /* Cajas de carga de documentos compactas para subida en bloque */
    div[data-testid="stFileUploaderDropzone"] {
        padding: 0.42rem 0.65rem !important;
        min-height: 0 !important;
        background-color: #FFFFFF !important;
    }
    div[data-testid="stFileUploaderDropzoneInstructions"] {
        font-size: 0.78rem !important;
    }
    section[data-testid="stFileUploaderDropzone"] small {
        font-size: 0.72rem !important;
    }

    @media (max-width: 768px) {
        .sergem-header { padding: 12px 14px; }
        .sergem-header h1 { font-size: 1.15rem !important; }
        .kpi-value { font-size: 1.35rem; }
        .stTabs [data-baseweb="tab"] { padding: 6px 10px; font-size: 0.8rem; }
    }
</style>
""", unsafe_allow_html=True)

# ==============================================================================
# CATÁLOGOS MAESTROS Y PERMISOS DE ROL
# ==============================================================================
ESTRUCTURA_ZONAS = {
    "John Pulido": {
        "Eje Cafetero": ["Armenia", "Calarcá", "La Tebaida", "Circasia", "Manizales", "Pereira", "Dosquebradas"],
        "Valle del Cauca": ["Cali", "Palmira", "Jamundí", "Tuluá", "Buga", "Zarzal", "Roldanillo", "Cartago", "Caicedonia", "Yumbo"],
        "Cauca": ["Popayán"]
    },
    "Julieth Hernández": {
        "Bogotá - Cundinamarca": ["Bogotá", "Chía", "Soacha", "Girardot", "Ricaurte"],
        "Santanderes": ["Bucaramanga", "Cúcuta", "Pamplona", "Barrancabermeja"],
        "Llanos y Sur": ["Villavicencio", "Neiva", "Pasto", "Ibagué"],
        "Costa Atlántica": ["Barranquilla", "Cartagena", "Santa Marta"]
    },
    "Jahn Lukas": {
        "Antioquia": ["Medellín", "Rionegro", "Itagüí", "Bello", "La Ceja", "Envigado", "Sabaneta"]
    },
    "John Jairo": {
        "Eje Cafetero": ["Pereira", "Armenia", "Manizales", "Dosquebradas"],
        "Valle del Cauca": ["Cali", "Palmira", "Tuluá", "Buga"]
    },
    "Alexxa": {
        "Bogotá - Cundinamarca": ["Bogotá", "Chía", "Soacha"]
    },
    "Yesenia": {
        "Nacional": ["Cali", "Bogotá", "Medellín", "Barranquilla", "Cartagena", "Pereira", "Bucaramanga", "Ibagué"]
    }
}

CLIENTES_MAESTRO = [
    "Grupo Éxito", "Carulla", "Surtimax", "Super Inter", "Olímpica",
    "Cañaveral", "Constructora Bolívar", "BIOS", "Surtifamiliar",
    "Agromercado", "Notaría 7", "Unidosis", "Buñuelos San Lucas",
    "Supernumerario / Varios", "Otro (Especificar más adelante)"
]

CARGOS_MAESTRO = [
    "Mensajero Tiempo Completo",
    "Mensajero Medio Tiempo",
    "Mensajero por Turnos / Apoyo",
    "Mensajero Moto Eléctrica",
    "Conductor Van / Carry Tiempo Completo",
    "Conductor Van / Carry por Servicios",
    "Conductor Motocarguero Tiempo Completo",
    "Shopper / Alistador",
    "Auxiliar Logístico / Bodega",
    "Auxiliar de Autenticación y Registro",
    "Digitador",
    "Supernumerario",
    "Otro"
]

VEHICULOS_MAESTRO = [
    "Moto",
    "Van / Carry",
    "Motocarguero",
    "Moto Eléctrica (Empresa)",
    "Sin vehículo (A pie / Vehículo del cliente)",
    "N/A"
]

CATEGORIAS_UNIFICADAS = [
    "🏍️ Moto",
    "🚐 Van / Carry",
    "🛺 Motocarguero",
    "🛒 Shopper / Alistador",
    "🚶 Supernumerario / Otros"
]

PLACAS_VAN_OPCIONES = [
    "Placa Blanca (Servicio Público / Especial)",
    "Placa Amarilla (Particular)",
    "Indiferente / N/A"
]

PICO_Y_PLACA_MOTO_OPCIONES = [
    "N/A (Sin restricción)",
    "Pico y placa Lunes",
    "Pico y placa Martes",
    "Pico y placa Miércoles",
    "Pico y placa Jueves",
    "Pico y placa Viernes",
    "Pico y placa Sábado",
    "Exento / Sin pico y placa"
]

CONTRATOS_MAESTRO = [
    "Obra o Labor",
    "Prestación de Servicios"
]

MOTIVOS_MAESTRO = [
    "Cupo Fijo Nuevo",
    "Reemplazo por Renuncia / Retiro",
    "Supernumerario (Relevos / Descansos)",
    "Cubrimiento de Vacaciones / Incapacidad",
    "Apoyo Temporada / Alta Demanda"
]

NOVEDADES_JEFE_ZONA = [
    "Desistido - No se presentó a firmar contrato",
    "Desistido - No se presentó a inducción / primer día",
    "Desistido - Aceptó otra oferta / No contesta",
    "No apto en operación - Rechazado en prueba / almacén",
    "Documentación o vehículo no cumple requisito",
    "Cupo cancelado por el cliente (Cerrar vacante)"
]

EPS_MAESTRO = [
    "SURA", "SALUD TOTAL", "NUEVA EPS", "SANITAS", "SOS", "FAMISANAR",
    "COMPENSAR", "EMSSANAR", "COMFENALCO VALLE", "COOSALUD", "MUTUAL SER",
    "CAJACOPI", "SAVIA SALUD", "ALIANSALUD", "OTRA"
]

ARL_MAESTRO = ["SURA", "POSITIVA", "COLMENA", "BOLIVAR", "OTRA"]

AFP_MAESTRO = ["PORVENIR", "PROTECCION", "COLPENSIONES", "COLFONDOS", "N/A"]

CAJAS_MAESTRO = [
    "COMFANDI", "COMPENSAR", "COMFAMA", "COMFENALCO QUINDIO",
    "COMFAMILIAR RISARALDA", "COMFAMILIARES CALDAS", "COMFAMILIAR ATLANTICO",
    "COMFENALCO CARTAGENA", "COMFENALCO SANTANDER", "COMFENALCO TOLIMA",
    "COMFACAUCA", "COMFAMILIAR HUILA", "COMFAMILIAR NARIÑO", "COFREM",
    "CAJACOPI", "COMFANORTE", "COMFAMILIAR MAGDALENA", "CAJAMAG", "OTRA"
]

ESTADOS_AFILIACION_ALEJO = [
    "🟨 Solicitud enviada (espera radicado)",
    "🟦 Pendiente radicar con mensajero",
    "🟥 Pendiente por archivar",
    "🟩 OK / Afiliado"
]

DIGITADO_NOMINA_OPCIONES = [
    "NO",
    "SI"
]

ROLES_SISTEMA = ["Jefe de Zona", "Gestión Humana", "Contratación", "Afiliaciones", "Gerencia", "Administrador"]
ESTADOS_REQ = ["Activa", "Contratación", "En pausa", "Cancelada", "Cerrada"]
ESTADOS_CANDIDATO = [
    "En filtro / Entrevista GH",
    "Enviado a Jefe de Zona",
    "En prueba operativa / Cliente",
    "Validando documentos / Vehículo",
    "Aprobado - Pasa a Contratación (Juan Camilo)",
    "Contratado (Ingresó)",
    "Desistido Post-Firma (Reportado por Jefe de Zona)",
    "Desistido (Reportado por Jefe de Zona)",
    "Vacante Cancelada - Pendiente Anular Carpeta",
    "Desistido - Documentos Anulados (Camilo)",
    "Desiste / No contesta",
    "Rechazado"
]

COLS_REQ = [
    "ID_REQ", "FECHA_SOLICITUD", "FECHA_OBJETIVO", "SOLICITANTE", "REGIONAL",
    "CIUDAD", "CLIENTE", "CARGO", "VEHICULO", "CANTIDAD", "SALARIO",
    "RODAMIENTO", "AUX_DATOS", "CONTRATO", "MOTIVO", "ANALISTA_GH",
    "ESTADO", "OBSERVACIONES", "ULTIMA_ACTUALIZACION"
]

COLS_CAND = [
    "ID_CAND", "ID_REQ", "FECHA_REGISTRO", "NOMBRE_CANDIDATO", "CEDULA",
    "TELEFONO", "PLACA_VEHICULO", "ESTADO_CANDIDATO", "FECHA_INGRESO",
    "ANALISTA", "NOTAS_SEGUIMIENTO", "ESTADO_AFILIACION"
]

COLS_AFIL = [
    "ID_AFIL", "ID_CAND", "ID_REQ", "CC", "FECHA_INGRESO", "CIUDAD",
    "NOMBRE", "EPS", "ARL", "AFP", "CAJA", "ESTADO_TRAMITE",
    "DIGITADO_NOMINA", "NOVEDADES", "ULTIMA_ACTUALIZACION"
]

COLS_TRAS = [
    "ID_TRAS", "FECHA_SOLICITUD", "NOMBRE", "CC", "EPS_ACTUAL",
    "EPS_TRASLADO", "FECHA_EFECTIVA", "ESTADO", "OBSERVACIONES"
]

AUTORIZADORES_URGENCIA = [
    "Doña Diana",
    "Don José",
    "Dra. Yesenia"
]

DOCS_REQUISITOS_GH = [
    ("cedula", "1. Cédula (ambos lados)"),
    ("licencia", "2. Licencia de conducción (ambos lados)"),
    ("tarjeta_propiedad", "3. Tarjeta de propiedad (ambos lados)"),
    ("soat", "4. SOAT"),
    ("tecnomecanica", "5. Tecnomecánica"),
    ("hoja_vida", "6. Hoja de vida"),
    ("diploma", "7. Diploma de bachiller o acta de grado (opcional)"),
    ("libreta_militar", "8. Libreta militar (opcional)"),
    ("certificados_lab", "9. Certificados laborales (opcional)"),
    ("pruebas_valentin", "10. Pruebas Valentín"),
    ("encuesta_salud", "11. Encuesta de salud de los trabajadores"),
    ("cuestionario_vial", "12. Cuestionario técnico sobre seguridad vial"),
    ("entrevista_psicologica", "13. Entrevista psicológica (ambos lados)"),
    ("foto_vehiculo", "14. Foto del vehículo (Moto / Van / Motocarguero)")
]

DOCS_VEHICULO_KEYS = {"licencia", "tarjeta_propiedad", "soat", "tecnomecanica", "foto_vehiculo"}
DOCS_SOLO_MOTO_KEYS = {"cuestionario_vial"}
DOCS_OPCIONALES_KEYS = {"libreta_militar", "diploma", "certificados_lab", "foto_vehiculo"}

DOCS_AFILIACIONES_ALEJO = [
    ("soporte_afiliacion_eps", "1. Soporte de Afiliación EPS"),
    ("soporte_afiliacion_arl", "2. Soporte de Afiliación ARL"),
    ("carnet_arl", "3. Carnet de ARL"),
    ("soporte_afiliacion_afp", "4. Soporte de Afiliación AFP (Pensión)"),
    ("soporte_afiliacion_caja", "5. Soporte de Afiliación Caja de Compensación"),
    ("soporte_afiliacion_otros", "6. Otros Soportes / Radicados de Afiliación")
]

EMAIL_AFILIACIONES_ZIMBRA = "recepcion@sergemsas.com"

PLANTILLAS_CONTRATO_MAP = {
    "01_CONTRATO_OBRA_LABOR.docx": "Mensajero con Moto — Tiempo Completo (Temporada)",
    "01B_CONTRATO_VAN_MOTOCARGUERO.docx": "Conductor Van / Carry / Motocarguero (Temporada)",
    "01C_CONTRATO_ALMACENISTA_SHOPPER.docx": "Almacenista / Shopper / Auxiliar",
    "01D_CONTRATO_MEDIO_TIEMPO_TEMPORADA.docx": "Mensajero con Moto — Medio Tiempo (Temporada)",
    "01E_CONTRATO_MEDIO_TIEMPO_FIJO.docx": "Mensajero con Moto — Medio Tiempo (Cliente / Fijo)",
    "01F_CONTRATO_CONDUCTOR_VEHICULO_CLIENTE.docx": "Conductor con Vehículo del Cliente (Temporada)"
}

def sugerir_plantilla_contrato(cargo_str, vehiculo_str):
    c = str(cargo_str or "").strip().lower()
    v = str(vehiculo_str or "").strip().lower()
    if any(x in c for x in ["shopper", "alistador", "auxiliar", "digitador", "almacen"]):
        return "01C_CONTRATO_ALMACENISTA_SHOPPER.docx"
    if "medio tiempo" in c:
        return "01D_CONTRATO_MEDIO_TIEMPO_TEMPORADA.docx"
    if "vehículo del cliente" in v or "vehiculo del cliente" in v or ("conductor" in c and ("sin vehículo" in v or "sin vehiculo" in v)):
        return "01F_CONTRATO_CONDUCTOR_VEHICULO_CLIENTE.docx"
    if any(x in v for x in ["van", "carry", "motocarguero", "carguero"]) or any(x in c for x in ["van", "carry", "motocarguero"]):
        return "01B_CONTRATO_VAN_MOTOCARGUERO.docx"
    return "01_CONTRATO_OBRA_LABOR.docx"

def obtener_docs_requeridos(cargo_str, vehiculo_str):
    c = str(cargo_str or "").strip().lower()
    v = str(vehiculo_str or "").strip().lower()
    sin_vehiculo_propio = (
        any(x in c for x in ["shopper", "alistador", "auxiliar", "digitador"]) or
        any(x in v for x in ["sin vehículo", "sin vehiculo", "n/a", "empresa"]) or
        v == ""
    )
    es_moto = (
        ("moto" in v and "carguero" not in v) or
        ("moto" in c and "carguero" not in c)
    )
    resultado = []
    for d in DOCS_REQUISITOS_GH:
        k = d[0]
        if sin_vehiculo_propio and k in DOCS_VEHICULO_KEYS:
            continue
        if k in DOCS_SOLO_MOTO_KEYS and not es_moto:
            continue
        resultado.append(d)
    return resultado

MESES_ES = {
    1: "enero", 2: "febrero", 3: "marzo", 4: "abril", 5: "mayo", 6: "junio",
    7: "julio", 8: "agosto", 9: "septiembre", 10: "octubre", 11: "noviembre", 12: "diciembre"
}

COLS_EXP = [
    "ID_CAND", "ID_REQ", "CORREO", "DIRECCION", "BARRIO", "RODAMIENTO",
    "ALTURA", "PESO", "TALLA_CAMISA", "TALLA_PANTALON", "TALLA_BOTAS",
    "CONTACTO_EMERG_1", "CONTACTO_EMERG_2", "CARPETA_DRIVE_ID",
    "CARPETA_DRIVE_URL", "DOCS_JSON", "ULTIMA_ACTUALIZACION"
]

COLS_HIST = ["FECHA_HORA", "USUARIO", "MODULO", "ID_REGISTRO", "ACCION", "DETALLE"]

def formatear_fecha_larga_mayus(fecha_val):
    dt = pd.to_datetime(fecha_val, errors="coerce")
    if pd.isna(dt):
        dt = pd.Timestamp(date.today())
    return f"{dt.day:02d} DE {MESES_ES[dt.month].upper()} DEL {dt.year}"

def construir_mensaje_whatsapp_jefe(nombre_jefe, ciudad_vacante):
    """Genera el mensaje profesional predeterminado de WhatsApp para todos los Jefes de Zona."""
    nom = str(nombre_jefe or "").strip() or "el equipo de Operaciones Logísticas"
    ciu = str(ciudad_vacante or "").strip()
    ciu_txt = f"en la ciudad de {ciu}" if ciu else "en su ciudad"

    primer_nombre = nom.split()[0].lower()
    nombres_fem = {
        "julieth", "alexxa", "alexa", "yesenia", "carolina", "maría", "maria",
        "diana", "gina", "leydi", "adriana", "valentina", "laura", "ana",
        "paula", "andrea", "camila", "daniela", "sandra", "natalia", "marcela"
    }
    nombres_masc = {
        "john", "jahn", "juan", "javier", "alejandro", "josé", "jose",
        "carlos", "andrés", "andres", "luis", "diego", "david", "jorge",
        "pedro", "sebastián", "sebastian", "camilo", "miguel"
    }
    if primer_nombre in nombres_fem:
        cierre_gen = "atenta"
    elif primer_nombre in nombres_masc:
        cierre_gen = "atento"
    else:
        cierre_gen = "pendiente"

    return (
        f"Buen día, ¿cómo está? Mucho gusto.\n\n"
        f"Mi nombre es {nom}, soy Jefe de Operaciones Logísticas de la empresa SERGEM Mensajería S.A.S. "
        f"Me comunico con usted porque me han indicado que está interesado(a) en una vacante que tenemos disponible {ciu_txt}.\n\n"
        f"Quisiera saber si tiene disponibilidad para agendar una entrevista.\n\n"
        f"Quedo {cierre_gen} a su respuesta. Muchas gracias."
    )

def construir_cuerpo_correo_afiliacion_html(
    nom_cand, cedula, fecha_ingreso, ciudad, telefono,
    direccion_completa, correo_cand, placa,
    talla_camisa, talla_pantalon, talla_botas, contacto_emergencia
):
    nom_e = html.escape(str(nom_cand or "SIN NOMBRE").strip().upper())
    ced_e = html.escape(str(cedula or "Pendiente").strip())
    fec_e = html.escape(formatear_fecha_larga_mayus(fecha_ingreso))
    ciu_e = html.escape(str(ciudad or "Pendiente").strip().upper())
    cel_e = html.escape(str(telefono or "Pendiente").strip() or "Pendiente")
    dir_e = html.escape(str(direccion_completa or "Pendiente por registrar").strip())
    cor_e = html.escape(str(correo_cand or "Pendiente").strip() or "Pendiente")
    pla_e = html.escape(str(placa or "N/A").strip().upper() or "N/A")
    cam_e = html.escape(str(talla_camisa or "Pendiente").strip().upper() or "Pendiente")
    pan_e = html.escape(str(talla_pantalon or "Pendiente").strip() or "Pendiente")
    bot_e = html.escape(str(talla_botas or "Pendiente").strip() or "Pendiente")
    eme_e = html.escape(str(contacto_emergencia or "Pendiente por registrar").strip())

    return (
        '<div style="font-family: Arial, Helvetica, sans-serif; font-size: 13px; color: #1E293B; line-height: 1.45;">'
        '<div style="border: 1px solid #475569; padding: 14px 16px; max-width: 650px; background: #FFFFFF;">'
        '<p style="margin: 0 0 4px 0;">Cordial saludo,</p>'
        '<p style="margin: 0 0 14px 0;">Solicito por favor tu colaboración con la afiliación del siguiente empleado:</p>'
        '<table style="border-collapse: collapse; width: 100%; font-size: 13px;">'
        f'<tr><td style="padding: 2px 10px 2px 0; width: 150px;">Nombre:</td><td style="padding: 2px 0; font-weight: bold; color: #0F172A;">{nom_e}</td></tr>'
        f'<tr><td style="padding: 2px 10px 2px 0;">Identificación:</td><td style="padding: 2px 0; font-weight: bold; color: #0369A1;">{ced_e}</td></tr>'
        f'<tr><td style="padding: 2px 10px 2px 0;">Fecha de Ingreso:</td><td style="padding: 2px 0; font-weight: bold; color: #0F172A;">{fec_e}</td></tr>'
        f'<tr><td style="padding: 2px 10px 2px 0;">Ciudad:</td><td style="padding: 2px 0; font-weight: bold; color: #0F172A;">{ciu_e}</td></tr>'
        f'<tr><td style="padding: 2px 10px 2px 0;">Celular:</td><td style="padding: 2px 0; font-weight: bold; color: #0369A1;">{cel_e}</td></tr>'
        f'<tr><td style="padding: 2px 10px 2px 0;">Dirección:</td><td style="padding: 2px 0; font-weight: bold; color: #0369A1;">{dir_e}</td></tr>'
        f'<tr><td style="padding: 2px 10px 2px 0;">Correo:</td><td style="padding: 2px 0; color: #0369A1;">{cor_e}</td></tr>'
        f'<tr><td style="padding: 2px 10px 2px 0;">Placa:</td><td style="padding: 2px 0; font-weight: bold; color: #0369A1;">{pla_e}</td></tr>'
        '</table>'
        '<p style="margin: 14px 0 12px 0;">Alejandro, solicito por favor tu colaboración con la dotación:</p>'
        f'<p style="margin: 2px 0;">Camisa: <b>{cam_e}</b></p>'
        f'<p style="margin: 2px 0;">Pantalón: <b>{pan_e}</b></p>'
        f'<p style="margin: 2px 0;">Botas: <b>{bot_e}</b></p>'
        '</div>'
        f'<p style="margin: 16px 0 12px 0;"><b>CONTACTO DE EMERGENCIA:</b> {eme_e}</p>'
        '<p style="margin: 12px 0 0 0; font-size: 12px; color: #64748B; font-style: italic;">Mensaje enviado automáticamente por parte del área de Gestión Humana.</p>'
        '</div>'
    )


def _enviar_via_smtp_zimbra(smtp_cfg, asunto, html_body, destinatario, adj_bytes=None, adj_name="cedula.pdf", adj_mime="application/pdf"):
    import smtplib
    from email.mime.multipart import MIMEMultipart
    from email.mime.text import MIMEText
    from email.mime.base import MIMEBase
    from email import encoders

    host = str(smtp_cfg.get("SMTP_HOST", "") or "").strip()
    port = int(smtp_cfg.get("SMTP_PORT", 587) or 587)
    user_smtp = str(smtp_cfg.get("SMTP_USER", "") or "").strip()
    pass_smtp = str(smtp_cfg.get("SMTP_PASS", "") or "").strip()
    from_addr = str(smtp_cfg.get("SMTP_FROM", "") or user_smtp).strip()
    use_ssl = str(smtp_cfg.get("SMTP_SSL", "false") or "false").strip().lower() in ("true", "1", "si", "yes")

    if not host or not user_smtp or not pass_smtp or not from_addr:
        raise ValueError("Faltan parámetros SMTP de Zimbra en st.secrets (SMTP_HOST, SMTP_USER, SMTP_PASS).")

    msg = MIMEMultipart("mixed")
    msg["From"] = f"SERGEM - Gestión Humana <{from_addr}>"
    msg["To"] = destinatario
    msg["Subject"] = asunto

    alt_part = MIMEMultipart("alternative")
    texto_plano = re.sub(r"<[^>]+>", " ", html_body)
    texto_plano = re.sub(r"\s+", " ", texto_plano).strip()
    alt_part.attach(MIMEText(texto_plano, "plain", "utf-8"))
    alt_part.attach(MIMEText(html_body, "html", "utf-8"))
    msg.attach(alt_part)

    if adj_bytes:
        main_t, sub_t = ("application", "octet-stream")
        if adj_mime and "/" in adj_mime:
            main_t, sub_t = adj_mime.split("/", 1)
        parte_adj = MIMEBase(main_t, sub_t)
        parte_adj.set_payload(adj_bytes)
        encoders.encode_base64(parte_adj)
        parte_adj.add_header("Content-Disposition", f'attachment; filename="{os.path.basename(adj_name) or "cedula.pdf"}"')
        msg.attach(parte_adj)

    if use_ssl or port == 465:
        with smtplib.SMTP_SSL(host, port, timeout=25) as server:
            server.login(user_smtp, pass_smtp)
            server.sendmail(from_addr, [destinatario], msg.as_string())
    else:
        with smtplib.SMTP(host, port, timeout=25) as server:
            server.ehlo()
            try:
                server.starttls()
                server.ehlo()
            except Exception:
                pass
            server.login(user_smtp, pass_smtp)
            server.sendmail(from_addr, [destinatario], msg.as_string())


def enviar_correo_afiliacion_zimbra(
    actor_nombre, id_cand, id_req, nom_cand, cedula, telefono,
    placa, ciudad, fecha_ingreso, exp_dict=None, docs_dict=None,
    destinatario=EMAIL_AFILIACIONES_ZIMBRA
):
    """Envía el correo de afiliación y dotación por SMTP de Zimbra (si está configurado en st.secrets) o vía Apps Script."""
    exp_d = exp_dict or {}
    docs_d = docs_dict or {}
    dir_partes = [
        str(exp_d.get("DIRECCION", "") or "").strip(),
        str(exp_d.get("BARRIO", "") or "").strip()
    ]
    direccion_completa = " - ".join([p for p in dir_partes if p]) or "Pendiente por registrar"
    emerg_partes = [
        str(exp_d.get("CONTACTO_EMERG_1", "") or "").strip(),
        str(exp_d.get("CONTACTO_EMERG_2", "") or "").strip()
    ]
    contacto_emergencia = " / ".join([p for p in emerg_partes if p]) or "Pendiente por registrar"
    ced_file_id = ""
    if isinstance(docs_d.get("cedula"), dict):
        ced_file_id = str(docs_d["cedula"].get("file_id", "") or "").strip()

    nom_upper = str(nom_cand or "").strip().upper()
    asunto = f"SOLICITUD DE AFILIACIÓN - {nom_upper}"
    html_cuerpo = construir_cuerpo_correo_afiliacion_html(
        nom_cand=nom_upper,
        cedula=cedula,
        fecha_ingreso=fecha_ingreso,
        ciudad=ciudad,
        telefono=telefono,
        direccion_completa=direccion_completa,
        correo_cand=exp_d.get("CORREO", ""),
        placa=placa,
        talla_camisa=exp_d.get("TALLA_CAMISA", ""),
        talla_pantalon=exp_d.get("TALLA_PANTALON", ""),
        talla_botas=exp_d.get("TALLA_BOTAS", ""),
        contacto_emergencia=contacto_emergencia
    )

    # Opción 1: Envío directo por servidor SMTP de Zimbra (no requiere cuenta de Gmail)
    smtp_cfg = st.secrets.get("ZIMBRA_SMTP", None)
    if smtp_cfg:
        try:
            adj_b, adj_m, adj_n = None, "application/pdf", f"cedula_{cedula or nom_upper}.pdf"
            if ced_file_id:
                try:
                    adj_b, adj_m, adj_n = descargar_archivo_privado_drive(ced_file_id)
                except Exception:
                    adj_b = None
            with st.spinner(f"📧 Enviando correo desde Zimbra a {destinatario}..."):
                _enviar_via_smtp_zimbra(smtp_cfg, asunto, html_cuerpo, destinatario, adj_b, adj_n, adj_m)
                enviar_post_apps_script({
                    "action": "log_historial",
                    "actor": actor_nombre,
                    "modulo": "Expedientes",
                    "id_registro": str(id_cand or id_req or ""),
                    "accion": "Correo afiliación Zimbra",
                    "detalle": f"Enviado vía SMTP a {destinatario} para {nom_upper}"
                }, mostrar_spinner=False)
            return True, ""
        except Exception as e_smtp:
            return False, f"SMTP Zimbra: {e_smtp}"

    # Opción 2: Envío vía Google Apps Script (requiere buzón Gmail activo en la cuenta de Google)
    payload = {
        "action": "send_email_afiliacion",
        "actor": actor_nombre,
        "to": destinatario,
        "id_cand": str(id_cand or ""),
        "id_req": str(id_req or ""),
        "nombre": nom_upper,
        "cedula": str(cedula or "").strip(),
        "fecha_ingreso_larga": formatear_fecha_larga_mayus(fecha_ingreso),
        "ciudad": str(ciudad or "").strip().upper(),
        "celular": str(telefono or "").strip() or "Pendiente",
        "direccion": direccion_completa,
        "correo": str(exp_d.get("CORREO", "") or "").strip() or "Pendiente",
        "placa": str(placa or "").strip().upper() or "N/A",
        "talla_camisa": str(exp_d.get("TALLA_CAMISA", "") or "").strip().upper() or "Pendiente",
        "talla_pantalon": str(exp_d.get("TALLA_PANTALON", "") or "").strip() or "Pendiente",
        "talla_botas": str(exp_d.get("TALLA_BOTAS", "") or "").strip() or "Pendiente",
        "contacto_emergencia": contacto_emergencia,
        "cedula_file_id": ced_file_id
    }
    try:
        enviar_post_apps_script(
            payload,
            f"📧 Enviando correo de afiliación a {destinatario}..."
        )
        return True, ""
    except Exception as e_mail:
        return False, str(e_mail)

# ==============================================================================
# CONEXIÓN A GOOGLE APPS SCRIPT, SEGURIDAD DE SESIÓN Y UTILIDADES
# ==============================================================================
def get_apps_script_url():
    return st.secrets["APPS_SCRIPT_URL"]

def generar_token_sesion(usuario, pin):
    llave_interna = f"SERGEM_SAS_2026_{usuario}_{pin}_{get_apps_script_url()[:20]}"
    firma = hashlib.sha256(llave_interna.encode("utf-8")).hexdigest()[:24]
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

def limpiar_col_fecha(serie):
    return pd.to_datetime(serie, errors="coerce").dt.strftime("%Y-%m-%d").fillna("")

def sugerir_caja_por_ciudad(ciudad_str):
    c = str(ciudad_str).strip().lower()
    if any(x in c for x in ["cali", "palmira", "jamund", "tulu", "buga", "zarzal", "roldanillo", "cartago", "caicedonia", "yumbo", "cerrito"]):
        return "COMFANDI"
    if any(x in c for x in ["bogot", "chía", "chia", "soacha", "girardot", "ricaurte"]):
        return "COMPENSAR"
    if any(x in c for x in ["medell", "rionegro", "itag", "bello", "ceja", "envigado", "sabaneta"]):
        return "COMFAMA"
    if any(x in c for x in ["armenia", "calarc", "tebaida", "circasia"]):
        return "COMFENALCO QUINDIO"
    if any(x in c for x in ["pereira", "dosquebradas"]):
        return "COMFAMILIAR RISARALDA"
    if "manizales" in c:
        return "COMFAMILIARES CALDAS"
    if "barranquilla" in c:
        return "COMFAMILIAR ATLANTICO"
    if "cartagena" in c:
        return "COMFENALCO CARTAGENA"
    if any(x in c for x in ["bucaramanga", "barrancabermeja"]):
        return "COMFENALCO SANTANDER"
    if "ibagu" in c:
        return "COMFENALCO TOLIMA"
    if "popay" in c:
        return "COMFACAUCA"
    if "neiva" in c:
        return "COMFAMILIAR HUILA"
    if "pasto" in c:
        return "COMFAMILIAR NARIÑO"
    if "villavicencio" in c:
        return "COFREM"
    if any(x in c for x in ["cúcuta", "cucuta", "pamplona"]):
        return "COMFANORTE"
    if "santa marta" in c:
        return "CAJAMAG"
    return "COMFANDI"

def comprimir_pdf_bytes(raw_bytes):
    """Comprime un PDF reduciendo imágenes internas y flujos si pypdf está disponible."""
    if not PYPDF_OK:
        return raw_bytes
    try:
        reader = PdfReader(io.BytesIO(raw_bytes))
        writer = PdfWriter()
        for page in reader.pages:
            writer.add_page(page)
        for page in writer.pages:
            try:
                page.compress_content_streams()
            except Exception:
                pass
            if PIL_OK:
                try:
                    for img_obj in page.images:
                        im = Image.open(io.BytesIO(img_obj.data))
                        if im.mode in ("RGBA", "P"):
                            im = im.convert("RGB")
                        im.thumbnail((1280, 1280))
                        img_obj.replace(im, quality=65)
                except Exception:
                    pass
        buf = io.BytesIO()
        writer.write(buf)
        comp_bytes = buf.getvalue()
        if 0 < len(comp_bytes) < len(raw_bytes):
            return comp_bytes
    except Exception:
        pass
    return raw_bytes

def _es_archivo_pdf(uploaded_file, raw_bytes=None):
    mime = (getattr(uploaded_file, "type", "") or "").lower()
    fname = (getattr(uploaded_file, "name", "") or "").lower()
    if mime == "application/pdf" or fname.endswith(".pdf"):
        return True
    if raw_bytes is None:
        raw_bytes = uploaded_file.getvalue()
    return raw_bytes[:5] == b"%PDF-"

def _es_archivo_imagen(uploaded_file, raw_bytes=None):
    mime = (getattr(uploaded_file, "type", "") or "").lower()
    fname = (getattr(uploaded_file, "name", "") or "").lower()
    if mime.startswith("image/") or fname.endswith((".jpg", ".jpeg", ".png", ".webp", ".bmp")):
        return True
    if raw_bytes is None:
        raw_bytes = uploaded_file.getvalue()
    return raw_bytes[:3] == b"\xff\xd8\xff" or raw_bytes[:8] == b"\x89PNG\r\n\x1a\n"

def _abrir_imagen_normalizada(raw_bytes, max_dim=1400):
    img = Image.open(io.BytesIO(raw_bytes))
    try:
        img = ImageOps.exif_transpose(img)
    except Exception:
        pass
    if img.mode in ("RGBA", "LA", "P"):
        fondo = Image.new("RGB", img.size, (255, 255, 255))
        if img.mode == "P":
            img = img.convert("RGBA")
        fondo.paste(img, mask=img.split()[-1] if img.mode in ("RGBA", "LA") else None)
        img = fondo
    elif img.mode != "RGB":
        img = img.convert("RGB")
    img.thumbnail((max_dim, max_dim), Image.LANCZOS)
    return img

def comprimir_archivo_para_drive(uploaded_file):
    raw_bytes = uploaded_file.getvalue()
    mime = uploaded_file.type or "application/octet-stream"
    fname = uploaded_file.name

    if _es_archivo_pdf(uploaded_file, raw_bytes):
        mime = "application/pdf"
        if not fname.lower().endswith(".pdf"):
            fname = os.path.splitext(fname)[0] + ".pdf"
        if len(raw_bytes) > 2 * 1024 * 1024:
            raw_bytes = comprimir_pdf_bytes(raw_bytes)
        if len(raw_bytes) > 25 * 1024 * 1024:
            size_mb = len(raw_bytes) / (1024 * 1024)
            raise ValueError(f"Incluso después de comprimir, el PDF pesa {size_mb:.1f} MB y supera el límite máximo de 25 MB.")
    elif PIL_OK and _es_archivo_imagen(uploaded_file, raw_bytes):
        try:
            img = _abrir_imagen_normalizada(raw_bytes, max_dim=1280)
            buf = io.BytesIO()
            img.save(buf, format="JPEG", quality=72, optimize=True)
            raw_bytes = buf.getvalue()
            mime = "image/jpeg"
            if not fname.lower().endswith(".jpg"):
                fname = os.path.splitext(fname)[0] + ".jpg"
        except Exception:
            pass
    return base64.b64encode(raw_bytes).decode("utf-8"), mime, fname

def preparar_archivos_para_drive(uploaded_files):
    """
    Soporta 1 o varios archivos (ej. cara delantera y trasera):
    - 1 archivo: lo comprime normal (JPG o PDF).
    - 2+ imágenes: las une verticalmente en un solo JPG comprimido.
    - 2+ PDFs o mezcla de PDF(s) + imagen(es): los une en orden en un solo PDF multipágina.
    """
    if not uploaded_files:
        raise ValueError("No se seleccionó ningún archivo.")
    if len(uploaded_files) == 1:
        return comprimir_archivo_para_drive(uploaded_files[0])

    archivos_info = []
    hay_pdf = False
    for uf in uploaded_files:
        raw_b = uf.getvalue()
        es_pdf = _es_archivo_pdf(uf, raw_b)
        es_img = (not es_pdf) and _es_archivo_imagen(uf, raw_b)
        if not es_pdf and not es_img:
            raise ValueError(f"El archivo '{uf.name}' no es una imagen (JPG/PNG) ni un PDF válido.")
        if es_pdf:
            hay_pdf = True
        archivos_info.append((uf, raw_b, es_pdf, es_img))

    base_name = os.path.splitext(uploaded_files[0].name)[0]

    # Caso 1: Hay al menos un PDF (2+ PDFs o mezcla PDF + fotos) -> unir todo en un solo PDF multipágina
    if hay_pdf:
        if not PYPDF_OK:
            raise ValueError("La librería pypdf no está disponible para unir múltiples PDFs. Verifica requirements.txt.")
        writer = PdfWriter()
        for uf, raw_b, es_pdf, es_img in archivos_info:
            if es_pdf:
                reader = PdfReader(io.BytesIO(raw_b))
                if reader.is_encrypted:
                    try:
                        reader.decrypt("")
                    except Exception:
                        raise ValueError(f"El PDF '{uf.name}' está protegido con contraseña y no se pudo unir.")
                for page in reader.pages:
                    writer.add_page(page)
            else:
                if not PIL_OK:
                    raise ValueError("La librería Pillow no está disponible para convertir imágenes a PDF.")
                img = _abrir_imagen_normalizada(raw_b, max_dim=1400)
                buf_img_pdf = io.BytesIO()
                img.save(buf_img_pdf, format="PDF", resolution=120.0)
                reader_img = PdfReader(io.BytesIO(buf_img_pdf.getvalue()))
                for page in reader_img.pages:
                    writer.add_page(page)

        buf_out = io.BytesIO()
        writer.write(buf_out)
        merged_pdf = buf_out.getvalue()
        if len(merged_pdf) > 2 * 1024 * 1024:
            merged_pdf = comprimir_pdf_bytes(merged_pdf)
        if len(merged_pdf) > 25 * 1024 * 1024:
            size_mb = len(merged_pdf) / (1024 * 1024)
            raise ValueError(f"El PDF unido pesa {size_mb:.1f} MB y supera el límite máximo de 25 MB.")
        return base64.b64encode(merged_pdf).decode("utf-8"), "application/pdf", f"{base_name}_unido.pdf"

    # Caso 2: Todos son imágenes -> unirlas verticalmente en un solo JPG comprimido
    if not PIL_OK:
        raise ValueError("La librería de imágenes (Pillow) no está disponible para unir las fotos.")

    imgs = []
    target_w = 1200
    for uf, raw_b, _, _ in archivos_info:
        im = _abrir_imagen_normalizada(raw_b, max_dim=2400)
        w, h = im.size
        if w > target_w:
            new_h = int(h * (target_w / float(w)))
            im = im.resize((target_w, new_h), Image.LANCZOS)
        imgs.append(im)

    max_w = max(im.width for im in imgs)
    sep = 24
    total_h = sum(im.height for im in imgs) + sep * (len(imgs) - 1) + 20
    canvas = Image.new("RGB", (max_w + 20, total_h), (255, 255, 255))

    y_offset = 10
    for im in imgs:
        x_offset = 10 + (max_w - im.width) // 2
        canvas.paste(im, (x_offset, y_offset))
        y_offset += im.height + sep

    buf = io.BytesIO()
    canvas.save(buf, format="JPEG", quality=72, optimize=True)
    raw_bytes = buf.getvalue()
    return base64.b64encode(raw_bytes).decode("utf-8"), "image/jpeg", f"{base_name}_unido.jpg"

def mostrar_vista_previa_documento(dp):
    """Muestra imágenes o PDFs directamente en pantalla sin obligar a descargarlos (PDF.js evita bloqueo de Chrome)."""
    mime = str(dp.get("mime", "")).lower()
    fname = str(dp.get("name", "")).lower()
    if mime.startswith("image/") or fname.endswith((".jpg", ".jpeg", ".png")):
        st.image(dp["bytes"], width=480)
    elif mime == "application/pdf" or fname.endswith(".pdf"):
        b64_pdf = base64.b64encode(dp["bytes"]).decode("utf-8")
        pdf_html = f"""
        <!DOCTYPE html>
        <html>
        <head>
            <script src="https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js"></script>
            <style>
                body {{ margin: 0; padding: 10px; background: #F1F5F9; font-family: sans-serif; text-align: center; }}
                canvas {{ display: block; margin: 0 auto 12px auto; box-shadow: 0 2px 8px rgba(0,0,0,0.12); background: #FFF; max-width: 100%; height: auto; }}
                #status {{ color: #475569; font-size: 13px; margin-bottom: 8px; }}
            </style>
        </head>
        <body>
            <div id="status">⏳ Renderizando documento PDF...</div>
            <div id="pdf-container"></div>
            <script>
                pdfjsLib.GlobalWorkerOptions.workerSrc = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
                const raw = atob("{b64_pdf}");
                const uint8Array = new Uint8Array(raw.length);
                for (let i = 0; i < raw.length; i++) uint8Array[i] = raw.charCodeAt(i);

                pdfjsLib.getDocument({{ data: uint8Array }}).promise.then(function(pdf) {{
                    document.getElementById('status').innerText = '📄 ' + pdf.numPages + ' página(s)';
                    const container = document.getElementById('pdf-container');
                    for (let pageNum = 1; pageNum <= pdf.numPages; pageNum++) {{
                        pdf.getPage(pageNum).then(function(page) {{
                            const scale = 1.35;
                            const viewport = page.getViewport({{ scale: scale }});
                            const canvas = document.createElement('canvas');
                            const context = canvas.getContext('2d');
                            canvas.height = viewport.height;
                            canvas.width = viewport.width;
                            container.appendChild(canvas);
                            page.render({{ canvasContext: context, viewport: viewport }});
                        }});
                    }}
                }}).catch(function(err) {{
                    document.getElementById('status').innerText = '⚠️ No se pudo previsualizar el PDF. Usa el botón de descarga.';
                }});
            </script>
        </body>
        </html>
        """
        components.html(pdf_html, height=620, scrolling=True)
    else:
        st.info("Vista previa no disponible para este formato. Usa el botón de descarga.")

def descargar_archivo_privado_drive(file_id):
    url = get_apps_script_url()
    resp = requests.get(url, params={"action": "get_file", "file_id": file_id}, timeout=30)
    resp.raise_for_status()
    data = resp.json()
    if data.get("status") != "ok":
        raise Exception(data.get("message", "No se pudo leer el archivo de Drive"))
    return base64.b64decode(data["base64"]), data.get("mimeType", ""), data.get("name", "documento")

def reemplazar_marcadores_docx(ruta_plantilla, reemplazos):
    doc = docx.Document(ruta_plantilla)
    def proc_p(p):
        txt = p.text
        cambio = False
        for k, v in reemplazos.items():
            if k in txt:
                txt = txt.replace(k, str(v))
                cambio = True
        if cambio:
            if p.runs:
                p.runs[0].text = txt
                for r in p.runs[1:]:
                    r.text = ""
            else:
                p.text = txt

    for p in doc.paragraphs:
        proc_p(p)
    for t in doc.tables:
        for row in t.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    proc_p(p)
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()

def generar_kit_contratacion_zip(reemplazos, solo_dotacion=False, contrato_filename="01_CONTRATO_OBRA_LABOR.docx", docs_gh_descargados=None, docs_afil_descargados=None):
    buf_zip = io.BytesIO()
    carpeta_pl = "plantillas"
    prefijo_kit = "01_Kit_Contratacion/" if (docs_gh_descargados or docs_afil_descargados) else ""
    with zipfile.ZipFile(buf_zip, "w", zipfile.ZIP_DEFLATED) as zf:
        if solo_dotacion:
            pl_dot = os.path.join(carpeta_pl, "05_CARTA_ENTREGA_DOTACION.docx")
            if os.path.exists(pl_dot):
                zf.writestr(f"{prefijo_kit}05_CARTA_ENTREGA_DOTACION.docx", reemplazar_marcadores_docx(pl_dot, reemplazos))
        else:
            if os.path.exists(carpeta_pl):
                # 1. Agregar solo la plantilla de contrato seleccionada (o fallback a 01_CONTRATO_OBRA_LABOR.docx)
                ruta_c = os.path.join(carpeta_pl, contrato_filename)
                if not os.path.exists(ruta_c):
                    ruta_c = os.path.join(carpeta_pl, "01_CONTRATO_OBRA_LABOR.docx")
                if os.path.exists(ruta_c):
                    zf.writestr(f"{prefijo_kit}{os.path.basename(ruta_c)}", reemplazar_marcadores_docx(ruta_c, reemplazos))

                # 2. Agregar los demás Word (02 a 05) y todos los PDFs (06 a 14)
                for fn in sorted(os.listdir(carpeta_pl)):
                    if fn.startswith("01") and fn.lower().endswith(".docx"):
                        continue
                    ruta = os.path.join(carpeta_pl, fn)
                    if fn.lower().endswith(".docx"):
                        zf.writestr(f"{prefijo_kit}{fn}", reemplazar_marcadores_docx(ruta, reemplazos))
                    elif fn.lower().endswith(".pdf"):
                        with open(ruta, "rb") as f_pdf:
                            zf.writestr(f"{prefijo_kit}{fn}", f_pdf.read())

        # 3. Agregar documentos cargados por Gestión Humana (desde Google Drive)
        if docs_gh_descargados:
            for fname_gh, fbytes_gh in docs_gh_descargados:
                zf.writestr(f"02_Documentos_Gestion_Humana/{fname_gh}", fbytes_gh)

        # 4. Agregar soportes de Afiliación y Carnet ARL cargados por Afiliaciones
        if docs_afil_descargados:
            for fname_af, fbytes_af in docs_afil_descargados:
                zf.writestr(f"03_Soportes_Afiliacion_ARL/{fname_af}", fbytes_af)

    return buf_zip.getvalue()

def limpiar_texto_pdf(texto):
    """Limpia emojis y caracteres no soportados por fuentes estándar de ReportLab preservando tildes y ñ."""
    if texto is None or (isinstance(texto, float) and pd.isna(texto)):
        return ""
    s = str(texto)
    reemplazos_emoji = {
        "🔴": "", "🟠": "", "🟡": "", "🟢": "", "⚪": "", "🔵": "", "⏸️": "",
        "🏍️": "", "🚐": "", "🛺": "", "🛒": "", "🚶": "",
        "✅": "[OK]", "✍️": "[Firma]", "🔎": "[Proceso]", "⚠️": "[Alerta]",
        "🏥": "", "⏳": "", "🚨": "", "🎯": "", "👥": "", "⚡": "[URGENTE]"
    }
    for k, v in reemplazos_emoji.items():
        s = s.replace(k, v)
    # Conservar caracteres Latin-1 imprimibles (incluye tildes y ñ)
    s = "".join(ch for ch in s if 32 <= ord(ch) <= 255)
    s = re.sub(r"\s+", " ", s).strip()
    return html.escape(s, quote=False)

def generar_reporte_gerencial_pdf(df_vista, filtros_resumen, usuario_nombre):
    """Genera un informe ejecutivo en PDF (horizontal) con KPIs, desgloses, gráficos y tabla detallada."""
    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf,
        pagesize=landscape(letter),
        leftMargin=0.45 * inch,
        rightMargin=0.45 * inch,
        topMargin=0.45 * inch,
        bottomMargin=0.5 * inch,
        title="Informe Gerencial de Requerimientos - SERGEM S.A.S."
    )

    styles = getSampleStyleSheet()
    c_dark = colors.HexColor("#0F172A")
    c_slate = colors.HexColor("#1E293B")
    c_red = colors.HexColor("#D90429")
    c_amber = colors.HexColor("#D97706")
    c_emerald = colors.HexColor("#059669")
    c_muted = colors.HexColor("#64748B")
    c_border = colors.HexColor("#CBD5E1")
    c_bg_light = colors.HexColor("#F8FAFC")
    c_zebra = colors.HexColor("#F1F5F9")

    st_title = ParagraphStyle("SgtTitle", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=14, textColor=colors.white, leading=17)
    st_sub = ParagraphStyle("SgtSub", parent=styles["Normal"], fontName="Helvetica", fontSize=8.5, textColor=colors.HexColor("#CBD5E1"), leading=11)
    st_sec = ParagraphStyle("SgtSec", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=10.5, textColor=c_dark, spaceBefore=8, spaceAfter=5)
    st_cell = ParagraphStyle("SgtCell", parent=styles["Normal"], fontName="Helvetica", fontSize=7.2, textColor=c_dark, leading=9)
    st_cell_b = ParagraphStyle("SgtCellB", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=7.2, textColor=c_dark, leading=9)
    st_th = ParagraphStyle("SgtTh", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=7.4, textColor=colors.white, leading=9)
    st_kpi_lbl = ParagraphStyle("SgtKpiLbl", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=7.2, textColor=c_muted, leading=9)
    st_kpi_val = ParagraphStyle("SgtKpiVal", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=18, textColor=c_dark, leading=21)
    st_kpi_sub = ParagraphStyle("SgtKpiSub", parent=styles["Normal"], fontName="Helvetica", fontSize=7, textColor=c_muted, leading=9)

    story = []

    # 1. ENCABEZADO CORPORATIVO
    ahora_str = datetime.now().strftime("%Y-%m-%d %H:%M")
    hdr_txt = [
        Paragraph("INFORME EJECUTIVO DE REQUERIMIENTOS Y VACANTES", st_title),
        Paragraph(f"SERGEM MENSAJERÍA S.A.S. &nbsp;|&nbsp; Generado: {ahora_str} &nbsp;|&nbsp; Por: {limpiar_texto_pdf(usuario_nombre)}", st_sub),
        Paragraph(f"Filtros aplicados: {limpiar_texto_pdf(filtros_resumen)}", st_sub),
    ]
    if LOGO_PATH and os.path.exists(LOGO_PATH):
        try:
            logo_img = RLImage(LOGO_PATH, width=1.45 * inch, height=0.58 * inch, kind="proportional")
            hdr_data = [[logo_img, hdr_txt]]
            hdr_tbl = Table(hdr_data, colWidths=[1.65 * inch, 8.45 * inch])
        except Exception:
            hdr_tbl = Table([[hdr_txt]], colWidths=[10.1 * inch])
    else:
        hdr_tbl = Table([[hdr_txt]], colWidths=[10.1 * inch])

    hdr_tbl.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), c_slate),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 10),
        ("RIGHTPADDING", (0, 0), (-1, -1), 10),
        ("TOPPADDING", (0, 0), (-1, -1), 8),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
        ("LINEBELOW", (0, 0), (-1, -1), 3, c_red),
    ]))
    story.append(hdr_tbl)
    story.append(Spacer(1, 10))

    # 2. TARJETAS KPI RESUMEN (calculadas sobre la vista filtrada)
    df_calc = df_vista.copy()
    vig = df_calc[df_calc["ESTADO"].isin(["Activa", "Contratación"])]
    n_sol = len(df_calc)
    n_urg = len(vig[vig["ORDEN_PRIO"] <= 3])
    n_pend_gh = int(vig["PENDIENTES_GH"].sum()) if not vig.empty else 0
    n_firma = int(vig["EN_FIRMA"].sum()) if not vig.empty else 0
    n_pend_tot = int(vig["PENDIENTES"].sum()) if not vig.empty else 0
    n_contr = int(df_calc["CONTRATADOS"].sum()) if not df_calc.empty else 0

    def kpi_box(titulo, valor, sub, color_borde):
        t = Table([
            [Paragraph(titulo, st_kpi_lbl)],
            [Paragraph(str(valor), st_kpi_val)],
            [Paragraph(sub, st_kpi_sub)]
        ], colWidths=[2.38 * inch])
        t.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, -1), colors.white),
            ("BOX", (0, 0), (-1, -1), 0.6, c_border),
            ("LINEBEFORE", (0, 0), (0, -1), 3.5, color_borde),
            ("LEFTPADDING", (0, 0), (-1, -1), 8),
            ("TOPPADDING", (0, 0), (-1, -1), 4),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ]))
        return t

    kpi_row = Table([[
        kpi_box("URGENTES / VENCIDAS", n_urg, f"De {n_sol} solicitudes en vista", c_red),
        kpi_box("PENDIENTES POR CONSEGUIR (GH)", n_pend_gh, "Cupos sin candidato asignado", c_slate),
        kpi_box("EN FIRMA (CONTRATACIÓN)", n_firma, "Listos para firma / acta", c_amber),
        kpi_box("TOTAL CUPOS POR INGRESAR", n_pend_tot, f"Contratados en vista: {n_contr}", c_emerald),
    ]], colWidths=[2.525 * inch] * 4)
    kpi_row.setStyle(TableStyle([
        ("LEFTPADDING", (0, 0), (-1, -1), 2),
        ("RIGHTPADDING", (0, 0), (-1, -1), 2),
        ("TOPPADDING", (0, 0), (-1, -1), 0),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
    ]))
    story.append(kpi_row)
    story.append(Spacer(1, 10))

    # 3. DESGLOSE GERENCIAL (POR PERFIL/VEHÍCULO, CIUDAD, CLIENTE Y JEFE DE ZONA)
    story.append(Paragraph("RESUMEN DE INDICADORES POR PERFIL, CIUDAD, CLIENTE Y JEFE DE ZONA", st_sec))

    df_kpi_base = vig if not vig.empty else df_calc

    def tabla_resumen(df_src, col_grp, titulo_col, max_filas=8, col_w_name=2.05):
        if df_src.empty or col_grp not in df_src.columns:
            return Table([[Paragraph("Sin datos", st_cell)]], colWidths=[4.95 * inch])
        grp = (
            df_src.groupby(col_grp, as_index=False)
            .agg(
                REQS=("ID_REQ", "count"),
                CUPOS=("CANTIDAD", "sum"),
                GH=("PENDIENTES_GH", "sum"),
                FIR=("EN_FIRMA", "sum"),
                TOT=("PENDIENTES", "sum")
            )
            .sort_values(by=["TOT", "GH", "CUPOS"], ascending=[False, False, False])
        )
        grp = grp.head(max_filas)
        rows = [[
            Paragraph(titulo_col, st_th),
            Paragraph("Reqs.", st_th),
            Paragraph("Cupos Solic.", st_th),
            Paragraph("Pend. GH", st_th),
            Paragraph("Firma", st_th),
            Paragraph("Tot. Pend.", st_th),
        ]]
        for _, r in grp.iterrows():
            rows.append([
                Paragraph(limpiar_texto_pdf(r[col_grp])[:30], st_cell),
                Paragraph(str(int(r["REQS"])), st_cell),
                Paragraph(str(int(r["CUPOS"])), st_cell),
                Paragraph(str(int(r["GH"])), st_cell),
                Paragraph(str(int(r["FIR"])), st_cell),
                Paragraph(f"<b>{int(r['TOT'])}</b>", st_cell_b),
            ])
        t = Table(rows, colWidths=[col_w_name * inch, 0.46 * inch, 0.68 * inch, 0.60 * inch, 0.50 * inch, 0.66 * inch])
        t.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), c_slate),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, c_bg_light]),
            ("GRID", (0, 0), (-1, -1), 0.35, c_border),
            ("ALIGN", (1, 0), (-1, -1), "CENTER"),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("TOPPADDING", (0, 0), (-1, -1), 3),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
            ("LEFTPADDING", (0, 0), (-1, -1), 4),
            ("RIGHTPADDING", (0, 0), (-1, -1), 4),
        ]))
        return t

    t_veh = tabla_resumen(df_kpi_base, "CATEGORIA_UNIFICADA", "Tipo de Vehículo / Perfil", max_filas=6)
    t_ciu = tabla_resumen(df_kpi_base, "CIUDAD", "Top Ciudades (Pendientes)", max_filas=8)
    t_cli = tabla_resumen(df_kpi_base, "CLIENTE", "Top Clientes (Pendientes)", max_filas=8)
    t_jef = tabla_resumen(df_kpi_base, "SOLICITANTE", "Jefe de Zona (Solicitante)", max_filas=8)

    grid_kpis_1 = Table([[t_veh, t_ciu]], colWidths=[5.05 * inch, 5.05 * inch])
    grid_kpis_1.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 0),
        ("RIGHTPADDING", (0, 0), (-1, -1), 4),
    ]))
    story.append(grid_kpis_1)
    story.append(Spacer(1, 8))

    grid_kpis_2 = Table([[t_cli, t_jef]], colWidths=[5.05 * inch, 5.05 * inch])
    grid_kpis_2.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 0),
        ("RIGHTPADDING", (0, 0), (-1, -1), 4),
    ]))
    story.append(grid_kpis_2)

    # 4. GRÁFICO HORIZONTAL DE CUPOS PENDIENTES POR CIUDAD (Top 8)
    if not df_kpi_base.empty:
        grp_ciu_ch = (
            df_kpi_base.groupby("CIUDAD", as_index=False)["PENDIENTES"].sum()
            .query("PENDIENTES > 0")
            .sort_values(by="PENDIENTES", ascending=False)
            .head(8)
        )
        if not grp_ciu_ch.empty:
            story.append(Spacer(1, 8))
            d_chart = Drawing(720, 145)
            d_chart.add(String(0, 132, "Distribución de Cupos Pendientes por Ciudad (Top 8)", fontName="Helvetica-Bold", fontSize=9.5, fillColor=c_dark))
            bc = HorizontalBarChart()
            bc.x = 115
            bc.y = 14
            bc.height = 110
            bc.width = 570
            # Invertir para que la mayor ciudad aparezca arriba
            labels_ch = [html.unescape(limpiar_texto_pdf(x))[:20] for x in grp_ciu_ch["CIUDAD"].tolist()][::-1]
            vals_ch = [int(x) for x in grp_ciu_ch["PENDIENTES"].tolist()][::-1]
            bc.data = [vals_ch]
            bc.categoryAxis.categoryNames = labels_ch
            bc.categoryAxis.labels.fontName = "Helvetica"
            bc.categoryAxis.labels.fontSize = 7.5
            bc.valueAxis.valueMin = 0
            bc.valueAxis.valueMax = max(vals_ch) + max(1, int(max(vals_ch) * 0.15))
            bc.valueAxis.labels.fontName = "Helvetica"
            bc.valueAxis.labels.fontSize = 7.5
            bc.bars[0].fillColor = c_red
            bc.bars[0].strokeColor = colors.white
            bc.barLabelFormat = "%d"
            bc.barLabels.nudge = 8
            bc.barLabels.fontName = "Helvetica-Bold"
            bc.barLabels.fontSize = 7.5
            d_chart.add(bc)
            story.append(d_chart)

    # 5. DETALLE COMPLETO DE LA TABLA FILTRADA (NUEVA PÁGINA)
    story.append(PageBreak())
    story.append(Paragraph(f"DETALLE DE REQUERIMIENTOS ({len(df_calc)} registros)", st_sec))

    encabezados = [
        "Prioridad", "ID", "F. Ingreso", "Estado", "Jefe Zona",
        "Ciudad", "Cliente", "Cargo / Vehículo", "Contrato", "Cupos", "Avance / Persona"
    ]
    col_widths = [
        0.95 * inch, 0.62 * inch, 0.68 * inch, 0.68 * inch, 0.90 * inch,
        0.80 * inch, 0.95 * inch, 1.50 * inch, 0.80 * inch, 0.62 * inch, 1.60 * inch
    ]

    filas_det = [[Paragraph(h, st_th) for h in encabezados]]
    for _, r in df_calc.iterrows():
        prio_txt = limpiar_texto_pdf(r.get("PRIORIDAD", ""))
        prio_color = "#0F172A"
        if "PRIORIDAD" in prio_txt or "VENCIDA" in prio_txt or "HOY" in prio_txt:
            prio_color = "#DC2626"
        elif "URGENTE" in prio_txt:
            prio_color = "#EA580C"
        elif "PRÓXIMA" in prio_txt or "PROXIMA" in prio_txt:
            prio_color = "#B45309"
        elif "A TIEMPO" in prio_txt:
            prio_color = "#059669"

        cargo_veh = f"{limpiar_texto_pdf(r.get('CARGO', ''))} ({limpiar_texto_pdf(r.get('VEHICULO', ''))})"
        cupos_txt = f"S:{int(r.get('CANTIDAD', 0))} C:{int(r.get('CONTRATADOS', 0))}<br/>F:{int(r.get('EN_FIRMA', 0))} P:{int(r.get('PENDIENTES_GH', 0))}"

        filas_det.append([
            Paragraph(f'<font color="{prio_color}"><b>{prio_txt}</b></font>', st_cell),
            Paragraph(f"<b>{limpiar_texto_pdf(r.get('ID_REQ', ''))}</b>", st_cell),
            Paragraph(limpiar_texto_pdf(r.get("FECHA_OBJETIVO", "")), st_cell),
            Paragraph(limpiar_texto_pdf(r.get("ESTADO", "")), st_cell),
            Paragraph(limpiar_texto_pdf(r.get("SOLICITANTE", "")), st_cell),
            Paragraph(limpiar_texto_pdf(r.get("CIUDAD", "")), st_cell),
            Paragraph(limpiar_texto_pdf(r.get("CLIENTE", "")), st_cell),
            Paragraph(cargo_veh, st_cell),
            Paragraph(limpiar_texto_pdf(r.get("CONTRATO", "")), st_cell),
            Paragraph(cupos_txt, st_cell),
            Paragraph(limpiar_texto_pdf(r.get("PERSONAL_CUBIERTO", ""))[:130], st_cell),
        ])

    tbl_det = Table(filas_det, colWidths=col_widths, repeatRows=1)
    tbl_det.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), c_slate),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, c_zebra]),
        ("GRID", (0, 0), (-1, -1), 0.35, c_border),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("TOPPADDING", (0, 0), (-1, -1), 3.5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3.5),
        ("LEFTPADDING", (0, 0), (-1, -1), 3.5),
        ("RIGHTPADDING", (0, 0), (-1, -1), 3.5),
    ]))
    story.append(tbl_det)
    story.append(Spacer(1, 6))
    story.append(Paragraph("Convenciones de Cupos: S = Solicitados | C = Contratados | F = En Firma (Contratación) | P = Pendientes por Conseguir (GH).", st_kpi_sub))

    def _footer(canvas_obj, doc_obj):
        canvas_obj.saveState()
        canvas_obj.setFont("Helvetica", 7.5)
        canvas_obj.setFillColor(c_muted)
        canvas_obj.drawString(0.45 * inch, 0.28 * inch, "SERGEM Mensajería S.A.S. · Informe Gerencial de Requerimientos y Selección")
        canvas_obj.drawRightString(landscape(letter)[0] - 0.45 * inch, 0.28 * inch, f"Página {doc_obj.page}")
        canvas_obj.restoreState()

    doc.build(story, onFirstPage=_footer, onLaterPages=_footer)
    return buf.getvalue()

def generar_reporte_gerencial_excel(df_vista, filtros_resumen, usuario_nombre):
    """Genera un archivo Excel (.xlsx) gerencial con 2 hojas: KPIs_Gerenciales y Detalle_Vacantes."""
    wb = openpyxl.Workbook()

    # Estilos corporativos SERGEM
    fill_dark = PatternFill("solid", fgColor="1E293B")
    fill_red = PatternFill("solid", fgColor="D90429")
    fill_sub = PatternFill("solid", fgColor="F1F5F9")
    fill_kpi = PatternFill("solid", fgColor="FFF1F2")
    font_title = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    font_sub = Font(name="Calibri", size=9.5, italic=True, color="475569")
    font_sec = Font(name="Calibri", size=11, bold=True, color="0F172A")
    font_th = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    font_bold = Font(name="Calibri", size=10, bold=True, color="0F172A")
    font_kpi_val = Font(name="Calibri", size=15, bold=True, color="D90429")
    font_norm = Font(name="Calibri", size=10, color="1E293B")
    thin = Side(border_style="thin", color="CBD5E1")
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)

    df_calc = df_vista.copy()
    vig = df_calc[df_calc["ESTADO"].isin(["Activa", "Contratación"])]
    df_kpi_base = vig if not vig.empty else df_calc

    # ==========================================================================
    # HOJA 1: KPIs_Gerenciales
    # ==========================================================================
    ws_kpi = wb.active
    ws_kpi.title = "KPIs_Gerenciales"
    ws_kpi.views.sheetView[0].showGridLines = True

    ws_kpi.merge_cells("A1:F1")
    ws_kpi["A1"] = "SERGEM MENSAJERÍA S.A.S. — INFORME GERENCIAL DE REQUERIMIENTOS"
    ws_kpi["A1"].font = font_title
    ws_kpi["A1"].fill = fill_dark
    ws_kpi["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_kpi.row_dimensions[1].height = 28

    ahora_str = datetime.now().strftime("%Y-%m-%d %H:%M")
    ws_kpi.merge_cells("A2:F2")
    ws_kpi["A2"] = f"Generado: {ahora_str} | Por: {html.unescape(limpiar_texto_pdf(usuario_nombre))} | Filtros: {html.unescape(limpiar_texto_pdf(filtros_resumen))}"
    ws_kpi["A2"].font = font_sub
    ws_kpi.row_dimensions[2].height = 18

    # Tarjetas KPI resumen
    n_sol = len(df_calc)
    n_cupos_sol = int(df_kpi_base["CANTIDAD"].sum()) if not df_kpi_base.empty else 0
    n_urg = len(vig[vig["ORDEN_PRIO"] <= 3])
    n_pend_gh = int(vig["PENDIENTES_GH"].sum()) if not vig.empty else 0
    n_firma = int(vig["EN_FIRMA"].sum()) if not vig.empty else 0
    n_pend_tot = int(vig["PENDIENTES"].sum()) if not vig.empty else 0
    n_contr = int(df_calc["CONTRATADOS"].sum()) if not df_calc.empty else 0

    kpis_top = [
        ("Reqs. en Vista", n_sol),
        ("Cupos Solicitados", n_cupos_sol),
        ("Urgentes / Vencidas", n_urg),
        ("Pendientes por Conseguir (GH)", n_pend_gh),
        ("En Firma (Contratación)", n_firma),
        ("Total Cupos por Ingresar", n_pend_tot),
    ]
    for idx_k, (lbl_k, val_k) in enumerate(kpis_top, start=1):
        c_lbl = ws_kpi.cell(row=4, column=idx_k, value=lbl_k)
        c_lbl.font = font_th
        c_lbl.fill = fill_red if idx_k in (3, 6) else fill_dark
        c_lbl.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c_lbl.border = border_all

        c_val = ws_kpi.cell(row=5, column=idx_k, value=val_k)
        c_val.font = font_kpi_val
        c_val.fill = fill_kpi
        c_val.alignment = Alignment(horizontal="center", vertical="center")
        c_val.border = border_all
    ws_kpi.row_dimensions[4].height = 26
    ws_kpi.row_dimensions[5].height = 26

    # Función auxiliar para escribir tablas de desglose en la hoja KPIs
    fila_actual = 7
    def escribir_bloque_kpi(titulo_bloque, col_grp, nombre_col_1):
        nonlocal fila_actual
        ws_kpi.cell(row=fila_actual, column=1, value=titulo_bloque).font = font_sec
        fila_actual += 1

        headers_b = [nombre_col_1, "Reqs.", "Cupos Solic.", "Pend. GH", "En Firma", "Total Pend."]
        for ci, h_txt in enumerate(headers_b, start=1):
            c = ws_kpi.cell(row=fila_actual, column=ci, value=h_txt)
            c.font = font_th
            c.fill = fill_dark
            c.alignment = Alignment(horizontal="center" if ci > 1 else "left", vertical="center")
            c.border = border_all
        ws_kpi.row_dimensions[fila_actual].height = 20
        fila_actual += 1

        if not df_kpi_base.empty and col_grp in df_kpi_base.columns:
            grp = (
                df_kpi_base.groupby(col_grp, as_index=False)
                .agg(
                    REQS=("ID_REQ", "count"),
                    CUPOS=("CANTIDAD", "sum"),
                    GH=("PENDIENTES_GH", "sum"),
                    FIR=("EN_FIRMA", "sum"),
                    TOT=("PENDIENTES", "sum")
                )
                .sort_values(by=["TOT", "GH", "CUPOS"], ascending=[False, False, False])
            )
            fila_ini_datos = fila_actual
            for _, r in grp.iterrows():
                vals_r = [
                    html.unescape(limpiar_texto_pdf(r[col_grp])),
                    int(r["REQS"]), int(r["CUPOS"]), int(r["GH"]), int(r["FIR"]), int(r["TOT"])
                ]
                for ci, val in enumerate(vals_r, start=1):
                    c = ws_kpi.cell(row=fila_actual, column=ci, value=val)
                    c.font = font_bold if ci == 6 else font_norm
                    c.alignment = Alignment(horizontal="center" if ci > 1 else "left", vertical="center")
                    c.border = border_all
                fila_actual += 1

            # Fila de Total con fórmulas SUM
            fila_fin_datos = fila_actual - 1
            if fila_fin_datos >= fila_ini_datos:
                ws_kpi.cell(row=fila_actual, column=1, value="TOTAL").font = font_bold
                ws_kpi.cell(row=fila_actual, column=1).fill = fill_sub
                ws_kpi.cell(row=fila_actual, column=1).border = border_all
                for ci in range(2, 7):
                    col_ltr = get_column_letter(ci)
                    c_tot = ws_kpi.cell(row=fila_actual, column=ci, value=f"=SUM({col_ltr}{fila_ini_datos}:{col_ltr}{fila_fin_datos})")
                    c_tot.font = font_bold
                    c_tot.fill = fill_sub
                    c_tot.alignment = Alignment(horizontal="center", vertical="center")
                    c_tot.border = border_all
                fila_actual += 1
        fila_actual += 2

    escribir_bloque_kpi("1. DESGLOSE POR TIPO DE VEHÍCULO / PERFIL", "CATEGORIA_UNIFICADA", "Tipo de Vehículo / Perfil")
    escribir_bloque_kpi("2. DESGLOSE POR CIUDAD", "CIUDAD", "Ciudad")
    escribir_bloque_kpi("3. DESGLOSE POR CLIENTE", "CLIENTE", "Cliente")
    escribir_bloque_kpi("4. DESGLOSE POR JEFE DE ZONA (SOLICITANTE)", "SOLICITANTE", "Jefe de Zona")

    # Anchos de columna Hoja KPIs
    for col_i, w_val in enumerate([34, 15, 18, 22, 18, 22], start=1):
        ws_kpi.column_dimensions[get_column_letter(col_i)].width = w_val

    # ==========================================================================
    # HOJA 2: Detalle_Vacantes
    # ==========================================================================
    ws_det = wb.create_sheet(title="Detalle_Vacantes")
    cols_det_map = [
        ("PRIORIDAD", "Prioridad"),
        ("ID_REQ", "ID"),
        ("FECHA_SOLICITUD", "F. Solicitud"),
        ("FECHA_OBJETIVO", "F. Ingreso"),
        ("ESTADO", "Estado"),
        ("SOLICITANTE", "Jefe de Zona"),
        ("REGIONAL", "Regional"),
        ("CIUDAD", "Ciudad"),
        ("CLIENTE", "Cliente"),
        ("CARGO", "Cargo"),
        ("VEHICULO", "Vehículo"),
        ("CONTRATO", "Tipo Contrato"),
        ("CANTIDAD", "Solicitados"),
        ("CONTRATADOS", "Contratados"),
        ("EN_FIRMA", "En Firma"),
        ("PENDIENTES_GH", "Pend. GH"),
        ("PENDIENTES", "Total Pend."),
        ("PERSONAL_CUBIERTO", "Avance / Persona"),
        ("ANALISTA_GH", "Analista GH"),
        ("OBSERVACIONES", "Observaciones")
    ]

    for ci, (_, h_lbl) in enumerate(cols_det_map, start=1):
        c = ws_det.cell(row=1, column=ci, value=h_lbl)
        c.font = font_th
        c.fill = fill_dark
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border_all
    ws_det.row_dimensions[1].height = 22
    ws_det.freeze_panes = "A2"

    num_cols = {"CANTIDAD", "CONTRATADOS", "EN_FIRMA", "PENDIENTES_GH", "PENDIENTES"}
    for ri, (_, row_d) in enumerate(df_calc.iterrows(), start=2):
        for ci, (col_k, _) in enumerate(cols_det_map, start=1):
            raw_v = row_d.get(col_k, "")
            if col_k in num_cols:
                val = int(raw_v) if pd.notna(raw_v) and str(raw_v).strip() != "" else 0
            else:
                val = html.unescape(limpiar_texto_pdf(raw_v))
            c = ws_det.cell(row=ri, column=ci, value=val)
            c.font = font_norm
            c.alignment = Alignment(horizontal="center" if col_k in num_cols else "left", vertical="center")
            c.border = border_all

    # Autofiltro y ajuste automático de anchos
    last_col_ltr = get_column_letter(len(cols_det_map))
    ws_det.auto_filter.ref = f"A1:{last_col_ltr}{len(df_calc) + 1}"
    for ci, (col_k, h_lbl) in enumerate(cols_det_map, start=1):
        max_len = len(h_lbl)
        for ri in range(2, min(len(df_calc) + 2, 100)):
            v_str = str(ws_det.cell(row=ri, column=ci).value or "")
            if len(v_str) > max_len:
                max_len = len(v_str)
        ws_det.column_dimensions[get_column_letter(ci)].width = min(max(max_len + 3, 12), 42)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

@st.cache_data(ttl=30, show_spinner=False)
def cargar_datos():
    url = get_apps_script_url()
    last_err = None
    for intento in range(2):
        try:
            resp = requests.get(url, timeout=45)
            resp.raise_for_status()
            data = resp.json()
            break
        except (requests.exceptions.Timeout, requests.exceptions.ConnectionError) as e_net:
            last_err = e_net
            if intento == 0:
                time.sleep(1.2)
            else:
                raise last_err
    
    if data.get("status") != "ok":
        raise Exception(data.get("message", "Error desconocido en Apps Script"))
        
    df_req = pd.DataFrame(data.get("requerimientos", [])) if data.get("requerimientos") else pd.DataFrame(columns=COLS_REQ)
    df_cand = pd.DataFrame(data.get("candidatos", [])) if data.get("candidatos") else pd.DataFrame(columns=COLS_CAND)
    df_users = pd.DataFrame(data.get("usuarios", [])) if data.get("usuarios") else pd.DataFrame()
    df_hist = pd.DataFrame(data.get("historial", [])) if data.get("historial") else pd.DataFrame(columns=COLS_HIST)
    df_afil = pd.DataFrame(data.get("afiliaciones", [])) if data.get("afiliaciones") else pd.DataFrame(columns=COLS_AFIL)
    df_tras = pd.DataFrame(data.get("traslados", [])) if data.get("traslados") else pd.DataFrame(columns=COLS_TRAS)
    df_exp = pd.DataFrame(data.get("expedientes", [])) if data.get("expedientes") else pd.DataFrame(columns=COLS_EXP)
    
    if not df_req.empty:
        df_req["CANTIDAD"] = pd.to_numeric(df_req["CANTIDAD"], errors="coerce").fillna(1).astype(int)
        df_req["FECHA_SOLICITUD"] = limpiar_col_fecha(df_req["FECHA_SOLICITUD"])
        df_req["FECHA_OBJETIVO"] = limpiar_col_fecha(df_req["FECHA_OBJETIVO"])
    if not df_cand.empty:
        df_cand["FECHA_REGISTRO"] = limpiar_col_fecha(df_cand["FECHA_REGISTRO"])
        df_cand["FECHA_INGRESO"] = limpiar_col_fecha(df_cand["FECHA_INGRESO"])
        if "ESTADO_AFILIACION" not in df_cand.columns:
            df_cand["ESTADO_AFILIACION"] = ""
    if not df_afil.empty:
        df_afil["FECHA_INGRESO"] = limpiar_col_fecha(df_afil["FECHA_INGRESO"])
    if not df_tras.empty:
        df_tras["FECHA_SOLICITUD"] = limpiar_col_fecha(df_tras["FECHA_SOLICITUD"])
        df_tras["FECHA_EFECTIVA"] = limpiar_col_fecha(df_tras["FECHA_EFECTIVA"])
        
    return df_req, df_cand, df_users, df_hist, df_afil, df_tras, df_exp

def enviar_post_apps_script(payload, mensaje_carga="⏳ Guardando cambios en el sistema, por favor espera...", mostrar_spinner=True):
    def _do_post():
        url = get_apps_script_url()
        resp = requests.post(url, json=payload, timeout=90)
        resp.raise_for_status()
        res_json = resp.json()
        if res_json.get("status") != "ok":
            raise Exception(res_json.get("message", "Error guardando en Google Sheets"))
        return res_json

    if mostrar_spinner:
        with st.spinner(mensaje_carga):
            return _do_post()
    return _do_post()

def limpiar_cache():
    st.cache_data.clear()

def generar_nuevo_id(df, prefijo, col_id):
    if df.empty or col_id not in df.columns:
        return f"{prefijo}-0001"
    numeros = (
        df[col_id]
        .astype(str)
        .str.extract(r'(\d+)')[0]
        .dropna()
        .astype(int)
    )
    siguiente = (numeros.max() + 1) if not numeros.empty else 1
    return f"{prefijo}-{siguiente:04d}"

def calcular_prioridad(row):
    estado = str(row.get("ESTADO", ""))
    if estado in ["Cerrada", "Cancelada"]:
        return "⚪ Finalizada", 99, 999, "normal"
    if estado == "En pausa":
        return "⏸️ En Pausa", 50, 999, "normal"

    obs_str = str(row.get("OBSERVACIONES", ""))
    m_urg = re.search(r"URGENTE\s*-\s*Autoriza:\s*([^\]|]+)", obs_str, flags=re.IGNORECASE)
    if m_urg:
        aut = m_urg.group(1).strip()
        return f"⚡ PRIORIDAD MÁXIMA ({aut})", 0, -9999, "urgente"

    f_obj = pd.to_datetime(row.get("FECHA_OBJETIVO"), errors="coerce")
    if pd.isna(f_obj):
        return "🔵 Sin fecha ingreso", 40, 999, "normal"

    dias_restantes = (f_obj.date() - date.today()).days
    if dias_restantes < 0:
        return f"🔴 VENCIDA ({abs(dias_restantes)}d)", 1, dias_restantes, "urgente"
    elif dias_restantes == 0:
        return "🔴 INGRESA HOY", 2, dias_restantes, "urgente"
    elif dias_restantes <= 2:
        return f"🟠 URGENTE ({dias_restantes}d)", 3, dias_restantes, "urgente"
    elif dias_restantes <= 5:
        return f"🟡 PRÓXIMA ({dias_restantes}d)", 4, dias_restantes, "proxima"
    else:
        return f"🟢 A TIEMPO ({dias_restantes}d)", 5, dias_restantes, "atiempo"

def clasificar_categoria_unificada(row):
    v = str(row.get("VEHICULO", "")).lower()
    c = str(row.get("CARGO", "")).lower()
    if "moto eléctrica" in v or "moto electrica" in v or "moto" == v.strip() or ("moto" in v and "carguero" not in v):
        return "🏍️ Moto"
    if "van" in v or "carry" in v:
        return "🚐 Van / Carry"
    if "motocarguero" in v or "carguero" in v:
        return "🛺 Motocarguero"
    if "shopper" in c or "alistador" in c:
        return "🛒 Shopper / Alistador"
    return "🚶 Supernumerario / Otros"

def obtener_permisos_rol(rol_str):
    r = str(rol_str).strip().lower()
    if "admin" in r or "gerencia" in r:
        return ["tablero", "nueva_solicitud", "gestion_humana", "contratacion", "afiliaciones", "admin"]
    if "humana" in r or "gh" in r:
        return ["tablero", "gestion_humana"]
    if "contrataci" in r:
        return ["tablero", "contratacion"]
    if "afiliaci" in r:
        return ["tablero", "afiliaciones"]
    return ["tablero", "nueva_solicitud"]

def extraer_persona_historica(obs_str):
    txt = str(obs_str)
    if "[Histórico seguimiento]:" not in txt:
        return ""
    seg = txt.split("[Histórico seguimiento]:", 1)[1].strip()
    m = re.search(r'(?:ACTIVO[^-\n]*-|BACKUP\s*-|INGRESA\s+)([A-ZÁÉÍÓÚÑ\s]{5,45})', seg)
    if m:
        nombre = re.sub(r'\s+', ' ', m.group(1)).strip(" -|.")
        if len(nombre.split()) >= 2:
            return nombre
    return ""

def preparar_busqueda_reapertura(df_reqs_cerr, df_cands_all):
    """Agrega nombres/cédulas de trabajadores contratados a cada vacante cerrada para buscar y mostrar fácil."""
    df_out = df_reqs_cerr.copy()
    mapa_noms_disp = {}
    mapa_busq_cand = {}

    if not df_cands_all.empty:
        c_contr = df_cands_all[df_cands_all["ESTADO_CANDIDATO"] == "Contratado (Ingresó)"]
        for rid, grp in c_contr.groupby("ID_REQ"):
            noms = [str(n).strip() for n in grp["NOMBRE_CANDIDATO"].dropna().tolist() if str(n).strip()]
            ceds = [str(c).strip() for c in grp["CEDULA"].dropna().tolist() if str(c).strip()]
            if noms:
                if len(noms) <= 3:
                    mapa_noms_disp[rid] = ", ".join(noms)
                else:
                    mapa_noms_disp[rid] = ", ".join(noms[:3]) + f" (+{len(noms) - 3} más)"
            mapa_busq_cand[rid] = " ".join(noms + ceds)

        # También incluir nombres/cédulas de otros candidatos en el texto de búsqueda por si buscan un desistido
        for rid, grp in df_cands_all.groupby("ID_REQ"):
            noms_all = [str(n).strip() for n in grp["NOMBRE_CANDIDATO"].dropna().tolist() if str(n).strip()]
            ceds_all = [str(c).strip() for c in grp["CEDULA"].dropna().tolist() if str(c).strip()]
            prev_txt = mapa_busq_cand.get(rid, "")
            mapa_busq_cand[rid] = (prev_txt + " " + " ".join(noms_all + ceds_all)).strip()

    def _nom_visible(row):
        rid = row["ID_REQ"]
        if rid in mapa_noms_disp and mapa_noms_disp[rid]:
            return mapa_noms_disp[rid]
        hist_n = extraer_persona_historica(row.get("OBSERVACIONES", ""))
        return hist_n if hist_n else "Sin trabajador registrado"

    def _txt_busqueda(row):
        rid = row["ID_REQ"]
        partes = [
            str(rid),
            str(row.get("CIUDAD", "")),
            str(row.get("CLIENTE", "")),
            str(row.get("SOLICITANTE", "")),
            str(row.get("CARGO", "")),
            str(row.get("ESTADO", "")),
            mapa_busq_cand.get(rid, ""),
            extraer_persona_historica(row.get("OBSERVACIONES", ""))
        ]
        return " ".join(partes)

    df_out["_NOMBRES_REAB"] = df_out.apply(_nom_visible, axis=1)
    df_out["_BUSQ_REAB"] = df_out.apply(_txt_busqueda, axis=1)
    return df_out

def filtrar_notificaciones_perfil(df_hist, user_obj, df_req_all):
    if df_hist.empty or "FECHA_HORA" not in df_hist.columns:
        return pd.DataFrame()

    rol_u = str(user_obj["rol"]).strip().lower()
    nombre_u = str(user_obj["nombre"]).strip().lower()

    df_otros = df_hist[df_hist["USUARIO"].astype(str).str.strip().str.lower() != nombre_u].copy()
    if df_otros.empty:
        return pd.DataFrame()

    # Filtrar ruido de cargas individuales de PDFs/fotos y ediciones menores de ficha
    mask_ruido = (
        df_otros["MODULO"].astype(str).str.strip().str.lower().isin(["expedientes", "usuarios"]) |
        df_otros["ACCION"].astype(str).str.contains("Carga de documento|Ficha de ingreso|Correo afiliación", case=False, na=False)
    )
    df_limpio = df_otros[~mask_ruido].copy()
    if df_limpio.empty:
        return pd.DataFrame()

    # Gestión Humana: nuevas solicitudes, cancelaciones/cierres/pausas/reactivaciones, desistimientos y cierre de ciclo
    if "humana" in rol_u:
        mask = (
            df_limpio["ACCION"].astype(str).str.contains(
                "Creación de solicitud|Reactivación|Cierre automático|Alerta documental",
                case=False, na=False
            ) |
            df_limpio["DETALLE"].astype(str).str.contains(
                r"Estado:\s*(?:Cancelada|Cerrada|En pausa|Activa)|Cancelad|Desistido|Contratado \(Ingresó\)|REAPERTURA",
                case=False, na=False
            )
        )
        return df_limpio[mask]

    # Contratación (Juan Camilo): envíos a contratación, desistimientos y alertas documentales
    if "contrataci" in rol_u:
        mask = (
            df_limpio["ACCION"].astype(str).str.contains("Alerta documental", case=False, na=False) |
            df_limpio["DETALLE"].astype(str).str.contains(
                "Juan Camilo|Pasó a Contratación|Desistido|Vacante Cancelada|Anular",
                case=False, na=False
            )
        )
        return df_limpio[mask]

    # Afiliaciones (Alejandro): envíos a contratación desde GH, cierres de ciclo (Contratado) y desistimientos/cancelaciones
    if "afiliaci" in rol_u:
        mask = (
            df_limpio["ACCION"].astype(str).str.contains("Alerta documental", case=False, na=False) |
            df_limpio["DETALLE"].astype(str).str.contains(
                r"Juan Camilo|Pasó a Contratación|Aprobado - Pasa a Contratación|Contratado \(Ingresó\)|Desistido|Vacante Cancelada",
                case=False, na=False
            )
        )
        return df_limpio[mask]

    # Jefe de Zona: solo novedades de sus propias vacantes (candidato conseguido, enviado a JZ, contratación o ciclo cerrado)
    if "jefe de zona" in rol_u:
        mis_reqs = set(
            df_req_all[df_req_all["SOLICITANTE"].astype(str).str.strip().str.lower() == nombre_u]["ID_REQ"].astype(str).tolist()
        )
        if not mis_reqs:
            return pd.DataFrame()
        patron_reqs = "|".join([re.escape(r) for r in mis_reqs])
        mask_mias = (
            df_limpio["ID_REGISTRO"].astype(str).isin(mis_reqs) |
            df_limpio["ACCION"].astype(str).str.contains(patron_reqs, case=False, na=False)
        )
        mask_ev = (
            df_limpio["ACCION"].astype(str).str.contains(
                "Registro de candidato|Cambio estado candidato|Cierre automático|Alerta documental|Reactivación",
                case=False, na=False
            ) |
            df_limpio["DETALLE"].astype(str).str.contains(
                r"Contratado \(Ingresó\)|Estado:\s*(?:Cancelada|Cerrada|En pausa|Activa|Contratación)",
                case=False, na=False
            )
        )
        return df_limpio[mask_mias & mask_ev]

    # Gerencia y Administrador: todos los eventos clave del ciclo (sin ruido de archivos)
    return df_limpio

def generar_sonido_alerta_b64():
    """Genera un timbre suave de 2 tonos en formato WAV (base64) sin depender de archivos externos."""
    import math, struct, wave
    sr = 16000
    buf = io.BytesIO()
    with wave.open(buf, "wb") as wf:
        wf.setnchannels(1)
        wf.setsampwidth(2)
        wf.setframerate(sr)
        frames = bytearray()
        # Dos notas agradables: C6 (1046.5 Hz) y E6 (1318.5 Hz)
        for freq, dur in [(1046.5, 0.14), (1318.5, 0.24)]:
            n = int(sr * dur)
            for i in range(n):
                env = min(1.0, i / 400.0) * max(0.0, 1.0 - (i / float(n)) ** 1.6)
                val = int(14000 * env * math.sin(2.0 * math.pi * freq * i / sr))
                frames.extend(struct.pack("<h", val))
        wf.writeframes(bytes(frames))
    return base64.b64encode(buf.getvalue()).decode("ascii")

AUDIO_ALERTA_B64 = generar_sonido_alerta_b64()

def disparar_alerta_escritorio_js(eventos_lista, nonce_id):
    """Reproduce sonido, lanza notificación nativa de Windows/navegador y parpadea el título de la pestaña."""
    if not eventos_lista:
        return
    primer = eventos_lista[-1]
    titulo = f"SERGEM · {primer['accion']}"
    if len(eventos_lista) > 1:
        cuerpo = f"({len(eventos_lista)} novedades) {primer['usuario']}: {primer['detalle']}"
    else:
        cuerpo = f"{primer['usuario']}: {primer['detalle']}"

    titulo_js = json.dumps(titulo[:90])
    cuerpo_js = json.dumps(cuerpo[:220])
    n_cnt = len(eventos_lista)

    html_alert = f"""
    <audio id="sergem_beep_{nonce_id}" autoplay>
        <source src="data:audio/wav;base64,{AUDIO_ALERTA_B64}" type="audio/wav">
    </audio>
    <script>
    (function() {{
        const titulo = {titulo_js};
        const cuerpo = {cuerpo_js};

        // 1. Reproducir sonido (elemento audio + respaldo Web Audio API)
        try {{
            const a = document.getElementById("sergem_beep_{nonce_id}");
            if (a) {{ a.volume = 0.85; a.play().catch(function(){{}}); }}
        }} catch(e) {{}}
        try {{
            const AC = window.AudioContext || window.webkitAudioContext;
            if (AC) {{
                const ctx = new AC();
                const now = ctx.currentTime;
                [1046.5, 1318.5].forEach(function(freq, idx) {{
                    const osc = ctx.createOscillator();
                    const g = ctx.createGain();
                    osc.type = "sine";
                    osc.frequency.setValueAtTime(freq, now + idx * 0.14);
                    g.gain.setValueAtTime(0.18, now + idx * 0.14);
                    g.gain.exponentialRampToValueAtTime(0.001, now + idx * 0.14 + 0.24);
                    osc.connect(g); g.connect(ctx.destination);
                    osc.start(now + idx * 0.14);
                    osc.stop(now + idx * 0.14 + 0.25);
                }});
            }}
        }} catch(e) {{}}

        // 2. Notificación nativa de escritorio (funciona incluso minimizado si el usuario dio permiso)
        function lanzarNotif(win) {{
            try {{
                if (win && ("Notification" in win) && win.Notification.permission === "granted") {{
                    new win.Notification(titulo, {{ body: cuerpo, tag: "sergem_alert_{nonce_id}" }});
                    return true;
                }}
            }} catch(e) {{}}
            return false;
        }}
        if (!lanzarNotif(window.parent)) {{
            lanzarNotif(window);
        }}

        // 3. Aviso visual en la pestaña del navegador
        try {{
            const docP = window.parent.document;
            const origTitle = docP.title.replace(/^🔔\\s*\\(\\d+\\)\\s*/, "");
            docP.title = "🔔 ({n_cnt}) " + origTitle;
            setTimeout(function() {{ docP.title = origTitle; }}, 12000);
        }} catch(e) {{}}
    }})();
    </script>
    """
    components.html(html_alert, height=0, width=0)

# ==============================================================================
# CARGA INICIAL Y RESTAURACIÓN AUTOMÁTICA DE SESIÓN AL REFRESCAR (F5)
# ==============================================================================
try:
    datos_ok = cargar_datos()
    st.session_state["_ultimo_snapshot_ok"] = datos_ok
    df_req_global, df_cand, df_users, df_hist, df_afil, df_tras, df_exp = datos_ok
except Exception as e:
    if "_ultimo_snapshot_ok" in st.session_state:
        df_req_global, df_cand, df_users, df_hist, df_afil, df_tras, df_exp = st.session_state["_ultimo_snapshot_ok"]
        st.toast("⚠️ Google Sheets tardó en responder; mostrando última sincronización válida.", icon="⏳")
    else:
        st.error(f"No se pudo conectar con Google Sheets. Verifica APPS_SCRIPT_URL: {e}")
        st.stop()

usuarios_activos = {}
if not df_users.empty and "USUARIO" in df_users.columns:
    df_u_act = df_users[df_users["ACTIVO"].astype(str).str.upper().isin(["SI", "SÍ", "TRUE", "1"])]
    for _, r in df_u_act.iterrows():
        u_key = str(r["USUARIO"]).strip().lower()
        usuarios_activos[u_key] = {
            "usuario": str(r["USUARIO"]).strip(),
            "nombre": str(r["NOMBRE"]).strip(),
            "rol": str(r["ROL"]).strip(),
            "pin": str(r["PIN"]).strip(),
            "regional": str(r.get("REGIONAL_ASIGNADA", "Nacional")).strip()
        }

if not usuarios_activos:
    usuarios_activos = {
        "admin": {"usuario": "admin", "nombre": "Administrador SERGEM", "rol": "Administrador", "pin": "9999", "regional": "Nacional"}
    }

if "usuario_actual" not in st.session_state:
    st.session_state.usuario_actual = None
if "req_seleccionado_gh" not in st.session_state:
    st.session_state.req_seleccionado_gh = None
if "borrador_solicitud" not in st.session_state:
    st.session_state.borrador_solicitud = None
if "ns_edicion" not in st.session_state:
    st.session_state.ns_edicion = None
if "ultimo_hist_visto" not in st.session_state:
    st.session_state.ultimo_hist_visto = None
if "kpi_filtro_activo" not in st.session_state:
    st.session_state.kpi_filtro_activo = "TODOS"
if "doc_preview" not in st.session_state:
    st.session_state.doc_preview = None
if "exp_open_cand" not in st.session_state:
    st.session_state.exp_open_cand = None
if "docs_local_cache" not in st.session_state:
    st.session_state.docs_local_cache = {}
if "kit_zip_ready" not in st.session_state:
    st.session_state.kit_zip_ready = None
if "alerta_escritorio_pendiente" not in st.session_state:
    st.session_state.alerta_escritorio_pendiente = None
if "alerta_nonce" not in st.session_state:
    st.session_state.alerta_nonce = 0

if st.session_state.usuario_actual is None and "session" in st.query_params:
    usuario_recuperado = validar_token_sesion(st.query_params["session"], usuarios_activos)
    if usuario_recuperado is not None:
        st.session_state.usuario_actual = usuario_recuperado

# ==============================================================================
# PANTALLA DE LOGIN CORPORATIVO
# ==============================================================================
if st.session_state.usuario_actual is None:
    _, col_centro, _ = st.columns([1, 1.15, 1])
    with col_centro:
        st.write("")
        st.write("")
        if LOGO_PATH:
            _, c_l2, _ = st.columns([1, 2, 1])
            with c_l2:
                st.image(LOGO_PATH, use_container_width=True)

        st.markdown("""
        <div style="text-align:center; margin-bottom: 16px;">
            <h3 style="margin:0; color:#0F172A;">Portal de Requerimientos y Selección</h3>
            <p style="color:#64748B; font-size:0.9rem;">Acceso Corporativo · Ingrese sus credenciales asignadas</p>
        </div>
        """, unsafe_allow_html=True)

        with st.form("login_form"):
            user_input = st.text_input("Usuario", placeholder="Ej: nombre.apellido").strip().lower()
            pin_input = st.text_input("Contraseña / PIN", type="password", placeholder="••••")
            submit_login = st.form_submit_button("Ingresar al Sistema", type="primary", use_container_width=True)

            if submit_login:
                if not user_input or not pin_input:
                    st.warning("Por favor digite su usuario y contraseña.")
                elif user_input in usuarios_activos and str(pin_input).strip() == str(usuarios_activos[user_input]["pin"]).strip():
                    user_ok = usuarios_activos[user_input]
                    st.session_state.usuario_actual = user_ok
                    st.query_params["session"] = generar_token_sesion(user_input, user_ok["pin"])
                    st.rerun()
                else:
                    st.error("❌ Usuario o contraseña incorrectos, o cuenta inactiva.")
        st.stop()

# ==============================================================================
# VIGILANCIA SILENCIOSA EN SEGUNDO PLANO (SIN PARPADEO NI PANTALLA BLANCA)
# ==============================================================================
user = st.session_state.usuario_actual
rol = user["rol"]
permisos = obtener_permisos_rol(rol)
es_jefe_zona = (str(rol).strip().lower() == "jefe de zona")
puede_editar_contrato = (
    "admin" in permisos or
    "gerencia" in str(rol).strip().lower() or
    user["usuario"].strip().lower() in ["yesenia.beltran", "julieth.hernandez", "admin"]
)

@st.fragment(run_every="35s")
def vigilar_actualizaciones_silenciosas():
    try:
        df_r_bg, _, _, df_h_bg, _, _, _ = cargar_datos()
        notifs_bg = filtrar_notificaciones_perfil(df_h_bg, user, df_r_bg)
        total_n = len(notifs_bg)
        if total_n > 0:
            notifs_bg = notifs_bg.copy()
            notifs_bg["FECHA_HORA_STR"] = notifs_bg["FECHA_HORA"].astype(str).str.strip()
            ult = notifs_bg.iloc[-1]
            firma_actual = (total_n, str(ult["FECHA_HORA_STR"]), str(ult.get("ACCION", "")), str(ult.get("DETALLE", "")))

            if st.session_state.ultimo_hist_visto is None:
                st.session_state.ultimo_hist_visto = firma_actual
            elif firma_actual != st.session_state.ultimo_hist_visto:
                prev_cnt = st.session_state.ultimo_hist_visto[0] if isinstance(st.session_state.ultimo_hist_visto, tuple) else total_n - 1
                diff = max(1, total_n - prev_cnt)
                nuevos = notifs_bg.tail(min(diff, 3))
                st.session_state.ultimo_hist_visto = firma_actual

                lista_ev = []
                for _, ev in nuevos.iterrows():
                    lista_ev.append({
                        "usuario": str(ev.get("USUARIO", "")),
                        "accion": str(ev.get("ACCION", "")),
                        "detalle": str(ev.get("DETALLE", "")),
                        "id_reg": str(ev.get("ID_REGISTRO", ""))
                    })
                st.session_state.alerta_nonce += 1
                st.session_state.alerta_escritorio_pendiente = (st.session_state.alerta_nonce, lista_ev)
                st.rerun(scope="app")
        else:
            if st.session_state.ultimo_hist_visto is None:
                st.session_state.ultimo_hist_visto = (0, "", "", "")
    except Exception:
        pass

vigilar_actualizaciones_silenciosas()

# Disparar toast + sonido + notificación nativa de Windows si hay alerta nueva
if st.session_state.alerta_escritorio_pendiente is not None:
    nonce_al, evs_al = st.session_state.alerta_escritorio_pendiente
    for ev in evs_al:
        st.toast(
            f"🔔 **{ev['accion']}** ({ev['usuario']}): {ev['detalle']}",
            icon="🚨"
        )
    disparar_alerta_escritorio_js(evs_al, nonce_al)
    st.session_state.alerta_escritorio_pendiente = None

# ==============================================================================
# BARRA LATERAL Y CABECERA INSTITUCIONAL
# ==============================================================================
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
        <div style="font-size:0.74rem; color:#64748B; margin-top:6px;">
            Zona: <b>{user['regional']}</b>
        </div>
    </div>
    """, unsafe_allow_html=True)

    if st.button("🔄 Sincronizar Datos", use_container_width=True):
        with st.spinner("⏳ Sincronizando base de datos..."):
            limpiar_cache()
        st.rerun()
    if st.button("🚪 Cerrar Sesión", use_container_width=True):
        st.session_state.usuario_actual = None
        st.session_state.req_seleccionado_gh = None
        st.session_state.borrador_solicitud = None
        st.session_state.ns_edicion = None
        st.session_state.ultimo_hist_visto = None
        st.session_state.kpi_filtro_activo = "TODOS"
        st.session_state.doc_preview = None
        st.session_state.exp_open_cand = None
        st.session_state.docs_local_cache = {}
        st.session_state.kit_zip_ready = None
        st.session_state.alerta_escritorio_pendiente = None
        if "session" in st.query_params:
            del st.query_params["session"]
        st.rerun()

    st.divider()
    st.caption("🔔 **Alertas en Escritorio y Sonido:**")
    components.html(f"""
    <div style="font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif; padding: 2px 0;">
        <button id="btnActivarAlertas" style="width:100%; background:#1E293B; color:#FFF; border:none; border-radius:7px; padding:8px 10px; font-size:12.5px; font-weight:600; cursor:pointer; margin-bottom:6px;">
            🔔 Activar Alertas y Sonido
        </button>
        <div id="estadoAlertas" style="font-size:11.5px; color:#475569; text-align:center;">Verificando permisos...</div>
    </div>
    <audio id="testBeep" preload="auto">
        <source src="data:audio/wav;base64,{AUDIO_ALERTA_B64}" type="audio/wav">
    </audio>
    <script>
    (function() {{
        const btn = document.getElementById("btnActivarAlertas");
        const stEl = document.getElementById("estadoAlertas");
        const audio = document.getElementById("testBeep");

        function getNotifObj() {{
            try {{ if (window.parent && "Notification" in window.parent) return window.parent.Notification; }} catch(e) {{}}
            if ("Notification" in window) return window.Notification;
            return null;
        }}

        function actualizarUI() {{
            const N = getNotifObj();
            if (!N) {{
                stEl.innerHTML = "⚠️ Navegador sin soporte de escritorio (solo sonido).";
                return;
            }}
            if (N.permission === "granted") {{
                btn.innerText = "🔊 Probar Alerta y Sonido";
                btn.style.background = "#059669";
                stEl.innerHTML = "✅ Alertas activas (funciona minimizado)";
                stEl.style.color = "#059669";
            }} else if (N.permission === "denied") {{
                btn.innerText = "🔇 Permiso bloqueado en Chrome";
                btn.style.background = "#64748B";
                stEl.innerHTML = "Habilita notificaciones en el candado de la barra URL.";
                stEl.style.color = "#DC2626";
            }} else {{
                btn.innerText = "🔔 Activar Alertas y Sonido";
                btn.style.background = "#1E293B";
                stEl.innerHTML = "Haz clic una vez para recibir avisos minimizado.";
            }}
        }}

        function sonar() {{
            try {{ audio.currentTime = 0; audio.volume = 0.85; audio.play().catch(function(){{}}); }} catch(e) {{}}
        }}

        btn.addEventListener("click", function() {{
            sonar();
            const N = getNotifObj();
            if (!N) return;
            if (N.permission === "granted") {{
                try {{ new N("SERGEM · Alertas Activas", {{ body: "Las notificaciones de escritorio y sonido funcionan correctamente." }}); }} catch(e) {{}}
            }} else {{
                N.requestPermission().then(function(p) {{
                    actualizarUI();
                    if (p === "granted") {{
                        try {{ new N("SERGEM · Alertas Activadas", {{ body: "Recibirás avisos aquí aunque minimices el navegador." }}); }} catch(e) {{}}
                    }}
                }});
            }}
        }});

        actualizarUI();
    }})();
    </script>
    """, height=76)

    st.divider()
    st.caption("🚦 **Semáforo de Prioridad:**")
    st.caption("⚡ Prioridad máxima (autorizada)")
    st.caption("🔴 Vencida o ingresa hoy")
    st.caption("🟠 Urgente (1 a 2 días)")
    st.caption("🟡 Próxima (3 a 5 días)")
    st.caption("🟢 A tiempo (+5 días)")

col_h_logo, col_h_txt = st.columns([1.15, 4.85])
with col_h_logo:
    if LOGO_PATH:
        st.image(LOGO_PATH, use_container_width=True)
with col_h_txt:
    subtitulo_vista = f"Mis Requerimientos ({user['nombre']})" if es_jefe_zona else f"Perfil: {rol} · Vista Consolidada"
    st.markdown(f"""
    <div class="sergem-header">
        <h1>Control de Requerimientos y Captación de Personal</h1>
        <p>Bienvenido(a), <b>{user['nombre']}</b> · <b>{subtitulo_vista}</b></p>
    </div>
    """, unsafe_allow_html=True)

notifs_perfil = filtrar_notificaciones_perfil(df_hist, user, df_req_global)
if not notifs_perfil.empty:
    notifs_perfil = notifs_perfil.copy()
    notifs_perfil["FECHA_HORA_STR"] = notifs_perfil["FECHA_HORA"].astype(str).str.strip()
    hoy_str = date.today().strftime("%Y-%m-%d")
    novedades_hoy = notifs_perfil[notifs_perfil["FECHA_HORA_STR"].str.startswith(hoy_str)].tail(6).iloc[::-1]
    if not novedades_hoy.empty:
        with st.expander(f"🔔 Novedades Recientes para tu Perfil ({len(novedades_hoy)} hoy)", expanded=False):
            for _, nv in novedades_hoy.iterrows():
                hora_corta = nv["FECHA_HORA_STR"][11:16] if len(nv["FECHA_HORA_STR"]) >= 16 else nv["FECHA_HORA_STR"]
                st.markdown(
                    f"- **`{hora_corta}`** · **{nv['USUARIO']}** ({nv['ACCION']} — `{nv['ID_REGISTRO']}`): {nv['DETALLE']}"
                )

# ==============================================================================
# FILTRADO DE PRIVACIDAD POR ROL Y PROCESAMIENTO DE DATOS
# ==============================================================================
df_req = df_req_global.copy()

if not df_req.empty and es_jefe_zona:
    nombre_jefe = user["nombre"].strip().lower()
    df_req = df_req[df_req["SOLICITANTE"].astype(str).str.strip().str.lower() == nombre_jefe].copy()

if not df_req.empty:
    nombres_contratados_map = {}
    nombres_firma_map = {}
    nombres_proceso_gh_map = {}
    nombres_desistidos_map = {}

    if not df_cand.empty:
        df_c_ok = df_cand[df_cand["ESTADO_CANDIDATO"] == "Contratado (Ingresó)"]
        df_c_fir = df_cand[df_cand["ESTADO_CANDIDATO"] == "Aprobado - Pasa a Contratación (Juan Camilo)"]
        df_c_gh = df_cand[df_cand["ESTADO_CANDIDATO"].isin([
            "En filtro / Entrevista GH",
            "Enviado a Jefe de Zona",
            "En prueba operativa / Cliente",
            "Validando documentos / Vehículo"
        ])]
        df_c_des = df_cand[df_cand["ESTADO_CANDIDATO"].isin([
            "Desistido (Reportado por Jefe de Zona)",
            "Desistido Post-Firma (Reportado por Jefe de Zona)",
            "Vacante Cancelada - Pendiente Anular Carpeta",
            "Desistido - Documentos Anulados (Camilo)"
        ])]

        contratados = df_c_ok.groupby("ID_REQ").size()
        en_firma = df_c_fir.groupby("ID_REQ").size()

        def fmt_contratado(row_c):
            nom = str(row_c["NOMBRE_CANDIDATO"]).strip()
            af = str(row_c.get("ESTADO_AFILIACION", "")).strip()
            if af == "Afiliado Completo":
                return f"✅ {nom} (🏥 Afiliado)"
            return f"✅ {nom} (⏳ Pend. Afiliación)"

        df_c_ok = df_c_ok.copy()
        df_c_ok["LABEL_OK"] = df_c_ok.apply(fmt_contratado, axis=1)

        df_c_gh = df_c_gh.copy()
        df_c_gh["LABEL_GH"] = df_c_gh.apply(
            lambda r: f"🔎 {str(r['NOMBRE_CANDIDATO']).strip()} [{r['ESTADO_CANDIDATO']}]", axis=1
        )

        nombres_contratados_map = df_c_ok.groupby("ID_REQ")["LABEL_OK"].apply(lambda s: ", ".join(s)).to_dict()
        nombres_firma_map = df_c_fir.groupby("ID_REQ")["NOMBRE_CANDIDATO"].apply(
            lambda s: ", ".join(s.astype(str).str.strip())
        ).to_dict()
        nombres_proceso_gh_map = df_c_gh.groupby("ID_REQ")["LABEL_GH"].apply(lambda s: ", ".join(s)).to_dict()
        nombres_desistidos_map = df_c_des.groupby("ID_REQ")["NOMBRE_CANDIDATO"].apply(
            lambda s: ", ".join(s.astype(str).str.strip())
        ).to_dict()
        
        df_req["CONTRATADOS"] = df_req["ID_REQ"].map(contratados).fillna(0).astype(int)
        df_req["EN_FIRMA"] = df_req["ID_REQ"].map(en_firma).fillna(0).astype(int)
    else:
        df_req["CONTRATADOS"] = 0
        df_req["EN_FIRMA"] = 0

    def construir_personal_cubierto(row):
        rid = row["ID_REQ"]
        partes = []
        if rid in nombres_contratados_map and nombres_contratados_map[rid]:
            partes.append(nombres_contratados_map[rid])
        if rid in nombres_firma_map and nombres_firma_map[rid]:
            partes.append(f"✍️ En firma: {nombres_firma_map[rid]}")
        if rid in nombres_proceso_gh_map and nombres_proceso_gh_map[rid]:
            partes.append(nombres_proceso_gh_map[rid])
        if rid in nombres_desistidos_map and nombres_desistidos_map[rid]:
            partes.append(f"⚠️ Desistió/Cancelado: {nombres_desistidos_map[rid]}")
        if partes:
            return " | ".join(partes)
        if str(row.get("ESTADO", "")) == "Cerrada":
            hist_nom = extraer_persona_historica(row.get("OBSERVACIONES", ""))
            if hist_nom:
                return f"✅ {hist_nom}"
        return "— Pendiente —"

    df_req["PERSONAL_CUBIERTO"] = df_req.apply(construir_personal_cubierto, axis=1)
    df_req["PENDIENTES"] = (df_req["CANTIDAD"] - df_req["CONTRATADOS"]).clip(lower=0)
    df_req["PENDIENTES_GH"] = (df_req["CANTIDAD"] - df_req["CONTRATADOS"] - df_req["EN_FIRMA"]).clip(lower=0)
    
    prioridades = df_req.apply(calcular_prioridad, axis=1)
    df_req["PRIORIDAD"] = [p[0] for p in prioridades]
    df_req["ORDEN_PRIO"] = [p[1] for p in prioridades]
    df_req["DIAS_PARA_INGRESO"] = [p[2] for p in prioridades]
    df_req["CLASE_PRIO"] = [p[3] for p in prioridades]
    df_req["CATEGORIA_UNIFICADA"] = df_req.apply(clasificar_categoria_unificada, axis=1)

# ==============================================================================
# INDICADORES SUPERIORES CLICABLES (KPIs SEPARADOS: GH vs. JUAN CAMILO)
# ==============================================================================
k1, k2, k3, k4 = st.columns(4)
if not df_req.empty:
    vigentes = df_req[df_req["ESTADO"].isin(["Activa", "Contratación"])]
    urgentes = vigentes[vigentes["ORDEN_PRIO"] <= 3]
    cupos_pend_gh = int(vigentes["PENDIENTES_GH"].sum())
    personas_en_firma = int(vigentes["EN_FIRMA"].sum())
    cupos_pend_total = int(vigentes["PENDIENTES"].sum())

    cat_counts = vigentes.groupby("CATEGORIA_UNIFICADA")["PENDIENTES_GH"].sum().to_dict()
    pend_moto = int(cat_counts.get("🏍️ Moto", 0))
    pend_van = int(cat_counts.get("🚐 Van / Carry", 0))
    pend_carguero = int(cat_counts.get("🛺 Motocarguero", 0))
    pend_shopper = int(cat_counts.get("🛒 Shopper / Alistador", 0))
    pend_supernum = int(cat_counts.get("🚶 Supernumerario / Otros", 0))
else:
    urgentes = []
    cupos_pend_gh = personas_en_firma = cupos_pend_total = 0
    pend_moto = pend_van = pend_carguero = pend_shopper = pend_supernum = 0

f_act = st.session_state.kpi_filtro_activo

with k1:
    cls_k1 = "active-kpi" if f_act == "URGENTES" else ""
    st.markdown(f"""<div class="kpi-card {cls_k1}"><div class="kpi-title">🚨 Urgentes / Vencidas</div><div class="kpi-value">{len(urgentes)}</div><div class="kpi-sub">Solicitudes prioridad inmediata</div></div>""", unsafe_allow_html=True)
    if st.button("🔎 Filtrar Urgentes", key="btn_kpi_urg", use_container_width=True):
        st.session_state.kpi_filtro_activo = "URGENTES"
        st.rerun()

with k2:
    cls_k2 = "active-kpi" if f_act == "PEND_GH" else ""
    st.markdown(f"""<div class="kpi-card dark {cls_k2}"><div class="kpi-title">🎯 Pendientes por Conseguir (GH)</div><div class="kpi-value">{cupos_pend_gh}</div><div class="kpi-sub">Cupos sin candidato aún</div></div>""", unsafe_allow_html=True)
    if st.button("🔎 Filtrar Pendientes GH", key="btn_kpi_gh", use_container_width=True):
        st.session_state.kpi_filtro_activo = "PEND_GH"
        st.rerun()

with k3:
    cls_k3 = "active-kpi" if f_act == "EN_FIRMA" else ""
    st.markdown(f"""<div class="kpi-card amber {cls_k3}"><div class="kpi-title">✍️ Por Firmar (Juan Camilo)</div><div class="kpi-value">{personas_en_firma}</div><div class="kpi-sub">Personas listas para contrato</div></div>""", unsafe_allow_html=True)
    if st.button("🔎 Filtrar En Firma", key="btn_kpi_firma", use_container_width=True):
        st.session_state.kpi_filtro_activo = "EN_FIRMA"
        st.rerun()

with k4:
    cls_k4 = "active-kpi" if f_act == "TODOS" else ""
    st.markdown(f"""<div class="kpi-card emerald {cls_k4}"><div class="kpi-title">👥 Total Cupos por Ingresar</div><div class="kpi-value">{cupos_pend_total}</div><div class="kpi-sub">Pend. GH + En Firma</div></div>""", unsafe_allow_html=True)
    if st.button("🔄 Ver Todas Abiertas", key="btn_kpi_all", use_container_width=True):
        st.session_state.kpi_filtro_activo = "TODOS"
        st.rerun()

st.markdown(f"""
<div class="veh-bar">
    <div style="font-size:0.8rem; font-weight:700; color:#475569; text-transform:uppercase;">
        🎯 Cupos Pendientes por Conseguir (GH):
    </div>
    <div style="display:flex; flex-wrap:wrap; gap:8px;">
        <div class="veh-item">🏍️ Moto <span class="veh-badge">{pend_moto}</span></div>
        <div class="veh-item">🚐 Van / Carry <span class="veh-badge">{pend_van}</span></div>
        <div class="veh-item">🛺 Motocarguero <span class="veh-badge">{pend_carguero}</span></div>
        <div class="veh-item">🛒 Shopper / Alistador <span class="veh-badge">{pend_shopper}</span></div>
        <div class="veh-item">🚶 Supernumerario / Otros <span class="veh-badge">{pend_supernum}</span></div>
    </div>
</div>
""", unsafe_allow_html=True)

# ==============================================================================
# PESTAÑAS DEL SISTEMA
# ==============================================================================
def render_cargador_documentos_bloque(
    cid, id_req, nom_cand, cedula_cand,
    docs_catalogo, docs_up, key_prefix,
    preview_cand_key, titulo_seccion,
    opcionales_keys=None, mantener_exp_abierto=False,
    extras_catalogo=None
):
    """Muestra todos los documentos en lista con su caja de carga al lado derecho y un solo botón para guardar en bloque."""
    opt_set = set(opcionales_keys or [])
    st.markdown(f"**{titulo_seccion}**")
    st.caption(
        "Arrastra o selecciona 1, 2 o más archivos en cualquier fila (fotos por lado y lado, varios PDFs o mezcla de PDF y foto); "
        "el sistema los une automáticamente en un solo documento. Las filas vacías quedan pendientes para después. Al terminar, haz clic en el botón de guardar al final."
    )

    fb_key = f"bulk_fb_{key_prefix}_{cid}"
    if st.session_state.get(fb_key):
        fb_data = st.session_state.pop(fb_key)
        if fb_data.get("ok"):
            st.success(f"✅ Se guardaron **{len(fb_data['ok'])} documento(s)** en Drive: " + ", ".join(fb_data["ok"]))
        if fb_data.get("err"):
            st.error("❌ Algunos archivos no se pudieron subir: " + " | ".join(fb_data["err"]))

    pendientes_subir = []
    errores_validacion = []
    keys_en_catalogo = {k for k, _ in docs_catalogo}

    # Encabezado de columnas
    h1, h2, h3 = st.columns([1.45, 1.95, 0.55])
    h1.caption("**Documento**")
    h2.caption("**Arrastrar o seleccionar archivo(s) (JPG, PNG, PDF máx. 25 MB)**")
    h3.caption("**Vista**")

    for dk, dlabel in docs_catalogo:
        ya_cargado = (dk in docs_up)
        n_key = f"uf_n_{key_prefix}_{cid}_{dk}"
        if n_key not in st.session_state:
            st.session_state[n_key] = 0

        r1, r2, r3 = st.columns([1.45, 1.95, 0.55])
        with r1:
            if ya_cargado:
                st.markdown(f"✅ **{dlabel}**")
                st.caption("Cargado · sube otro si deseas reemplazar")
            else:
                ico = "▫️" if dk in opt_set else "⏳"
                st.markdown(f"{ico} **{dlabel}**")

        with r2:
            up_files = st.file_uploader(
                dlabel,
                type=["jpg", "jpeg", "png", "pdf"],
                accept_multiple_files=True,
                key=f"uf_{key_prefix}_{cid}_{dk}_{st.session_state[n_key]}",
                label_visibility="collapsed"
            )
            if up_files:
                hay_pdf = any(_es_archivo_pdf(uf) for uf in up_files)
                total_mb = sum(len(uf.getvalue()) for uf in up_files) / (1024 * 1024)
                if len(up_files) > 1 and hay_pdf and not PYPDF_OK:
                    msg_e = f"{dlabel}: falta la librería pypdf en requirements.txt para unir varios PDFs."
                    st.error(f"❌ {msg_e}")
                    errores_validacion.append(msg_e)
                elif total_mb > 45:
                    msg_e = f"{dlabel}: los archivos suman {total_mb:.1f} MB y superan el límite máximo permitido."
                    st.error(f"❌ {msg_e}")
                    errores_validacion.append(msg_e)
                else:
                    if len(up_files) > 1:
                        if hay_pdf:
                            st.caption(f"🧩 Se unirán automáticamente los {len(up_files)} archivos en un solo PDF.")
                        else:
                            st.caption(f"🧩 Se unirán automáticamente las {len(up_files)} fotos en un solo archivo.")
                    pendientes_subir.append((dk, dlabel, up_files, n_key))

        with r3:
            if ya_cargado:
                dinfo = docs_up[dk]
                if st.button("👁️ Ver", key=f"ver_{key_prefix}_{cid}_{dk}", use_container_width=True):
                    if mantener_exp_abierto:
                        st.session_state.exp_open_cand = cid
                    try:
                        with st.spinner("⏳ Cargando documento desde Drive..."):
                            fbytes, fmime, fname = descargar_archivo_privado_drive(dinfo["file_id"])
                            st.session_state.doc_preview = {
                                "cand": preview_cand_key,
                                "label": f"{dlabel} — {nom_cand}",
                                "bytes": fbytes,
                                "mime": fmime,
                                "name": fname
                            }
                    except Exception as e_ver:
                        st.error(f"❌ No se pudo abrir: {e_ver}")
            else:
                st.markdown("<div style='text-align:center; color:#94A3B8; font-size:0.8rem; padding-top:8px;'>—</div>", unsafe_allow_html=True)

        st.markdown("<hr style='margin:4px 0 8px 0; border:none; border-top:1px solid #E2E8F0;'>", unsafe_allow_html=True)

    # Si existen documentos cargados previamente que no están en el catálogo filtrado actual (ej. cambio de cargo)
    if extras_catalogo:
        extras_presentes = [(k, lbl) for k, lbl in extras_catalogo if k in docs_up and k not in keys_en_catalogo]
        if extras_presentes:
            st.caption("📁 Otros documentos cargados previamente en el expediente:")
            for dk_ex, dl_ex in extras_presentes:
                ex1, ex2 = st.columns([3.4, 0.55])
                ex1.markdown(f"✅ **{dl_ex}**")
                if ex2.button("👁️ Ver", key=f"ver_ex_{key_prefix}_{cid}_{dk_ex}", use_container_width=True):
                    if mantener_exp_abierto:
                        st.session_state.exp_open_cand = cid
                    try:
                        with st.spinner("⏳ Cargando documento desde Drive..."):
                            fbytes, fmime, fname = descargar_archivo_privado_drive(docs_up[dk_ex]["file_id"])
                            st.session_state.doc_preview = {
                                "cand": preview_cand_key,
                                "label": f"{dl_ex} — {nom_cand}",
                                "bytes": fbytes,
                                "mime": fmime,
                                "name": fname
                            }
                    except Exception as e_ex:
                        st.error(f"❌ No se pudo abrir: {e_ex}")

    n_listos = len(pendientes_subir)
    if errores_validacion:
        st.warning(f"⚠️ Hay {len(errores_validacion)} fila(s) con error de archivo. Corrígelas o quítalas; las demás filas válidas sí se pueden guardar.")

    lbl_btn_bloque = (
        f"☁️ Guardar Todos los Documentos Seleccionados ({n_listos})"
        if n_listos > 0 else
        "☁️ Selecciona uno o más archivos arriba para Guardar en Bloque"
    )
    if st.button(
        lbl_btn_bloque,
        key=f"btn_up_all_{key_prefix}_{cid}",
        type="primary",
        use_container_width=True,
        disabled=(n_listos == 0)
    ):
        if mantener_exp_abierto:
            st.session_state.exp_open_cand = cid
        prog = st.progress(0.0, text=f"⏳ Iniciando carga en bloque de {n_listos} documento(s)...")
        ok_list = []
        err_list = []
        for idx_u, (dk_u, dlabel_u, files_u, n_key_u) in enumerate(pendientes_subir, start=1):
            prog.progress((idx_u - 1) / float(n_listos), text=f"⏳ Subiendo ({idx_u}/{n_listos}): {dlabel_u}...")
            try:
                b64_str, mime_f, fname_f = preparar_archivos_para_drive(files_u)
                res_up = enviar_post_apps_script({
                    "action": "upload_doc_candidato",
                    "actor": user["nombre"],
                    "id_cand": cid,
                    "id_req": str(id_req or ""),
                    "nombre_cand": str(nom_cand or ""),
                    "cedula": str(cedula_cand or ""),
                    "doc_key": dk_u,
                    "filename": f"{dk_u}_{fname_f}",
                    "mimeType": mime_f,
                    "base64": b64_str
                }, mostrar_spinner=False)
                st.session_state[n_key_u] += 1
                st.session_state.docs_local_cache.setdefault(cid, {})[dk_u] = {
                    "file_id": res_up.get("file_id", ""),
                    "name": f"{dk_u}_{fname_f}",
                    "mimeType": mime_f
                }
                ok_list.append(dlabel_u)
            except Exception as e_u:
                err_list.append(f"{dlabel_u}: {e_u}")
            prog.progress(idx_u / float(n_listos), text=f"✅ Procesado {idx_u}/{n_listos}")

        prog.empty()
        st.session_state[fb_key] = {"ok": ok_list, "err": err_list}
        if ok_list:
            st.toast(f"✅ {len(ok_list)} documento(s) guardado(s) en Google Drive.", icon="☁️")
        st.rerun()

    if st.session_state.doc_preview and st.session_state.doc_preview.get("cand") == preview_cand_key:
        dp = st.session_state.doc_preview
        st.divider()
        p_c1, p_c2 = st.columns([3, 1])
        p_c1.markdown(f"**🔎 Vista previa: {dp['label']}** (`{dp['name']}`)")
        if p_c2.button("✖️ Cerrar", key=f"cls_{key_prefix}_{cid}", use_container_width=True):
            st.session_state.doc_preview = None
            st.rerun()
        mostrar_vista_previa_documento(dp)
        st.download_button(
            "⬇️ Descargar este archivo",
            data=dp["bytes"],
            file_name=dp["name"],
            mime=dp["mime"],
            key=f"dl_prev_{key_prefix}_{cid}"
        )


def render_tab_tablero():
    titulo_tab = f"Mis Solicitudes Radicadas ({user['nombre']})" if es_jefe_zona else "Panorama General de Vacantes"
    st.subheader(titulo_tab)
    if df_req.empty:
        st.info("No tienes requerimientos registrados actualmente.")
        return

    if st.session_state.kpi_filtro_activo != "TODOS":
        etiquetas_kpi = {
            "URGENTES": "🚨 Mostrando solo solicitudes Urgentes / Vencidas",
            "PEND_GH": "🎯 Mostrando solo vacantes con cupos Pendientes por Conseguir (GH)",
            "EN_FIRMA": "✍️ Mostrando solo vacantes con personal En Firma de Contrato (Juan Camilo)"
        }
        st.info(f"**Filtro rápido activo:** {etiquetas_kpi.get(st.session_state.kpi_filtro_activo, '')} *(haz clic en '🔄 Ver Todas Abiertas' arriba para quitarlo)*.")

    if es_jefe_zona:
        col_f1, col_f2, col_f3 = st.columns(3)
        filtro_estado = col_f1.multiselect("Estado", options=ESTADOS_REQ, default=["Activa", "Contratación", "En pausa"], key="f_est_jz")
        filtro_categoria = col_f2.multiselect("Tipo de Vehículo / Cargo", options=CATEGORIAS_UNIFICADAS, key="f_cat_jz")
        filtro_ciudad = col_f3.text_input("Buscar Ciudad, Cliente, Cargo o Persona", placeholder="Ej: Cali, Éxito, Shopper...", key="f_ciu_jz")
        filtro_jefe = []
    else:
        col_f1, col_f2, col_f3, col_f4 = st.columns(4)
        filtro_estado = col_f1.multiselect("Estado", options=ESTADOS_REQ, default=["Activa", "Contratación", "En pausa"], key="f_est_all")
        filtro_categoria = col_f2.multiselect("Tipo de Vehículo / Cargo", options=CATEGORIAS_UNIFICADAS, key="f_cat_all")
        filtro_jefe = col_f3.multiselect("Jefe de Zona", options=sorted(df_req["SOLICITANTE"].astype(str).unique()), key="f_jef_all")
        filtro_ciudad = col_f4.text_input("Buscar Ciudad, Cliente, Cargo o Persona", placeholder="Ej: Cali, Éxito, Shopper...", key="f_ciu_all")

    df_vista = df_req.copy()
    if filtro_estado:
        df_vista = df_vista[df_vista["ESTADO"].isin(filtro_estado)]
    if filtro_categoria:
        df_vista = df_vista[df_vista["CATEGORIA_UNIFICADA"].isin(filtro_categoria)]
    if filtro_jefe:
        df_vista = df_vista[df_vista["SOLICITANTE"].isin(filtro_jefe)]
    if filtro_ciudad:
        mask = (
            df_vista["CIUDAD"].astype(str).str.contains(filtro_ciudad, case=False, na=False) |
            df_vista["CLIENTE"].astype(str).str.contains(filtro_ciudad, case=False, na=False) |
            df_vista["CARGO"].astype(str).str.contains(filtro_ciudad, case=False, na=False) |
            df_vista["PERSONAL_CUBIERTO"].astype(str).str.contains(filtro_ciudad, case=False, na=False)
        )
        df_vista = df_vista[mask]

    if st.session_state.kpi_filtro_activo == "URGENTES":
        df_vista = df_vista[(df_vista["ESTADO"].isin(["Activa", "Contratación"])) & (df_vista["ORDEN_PRIO"] <= 3)]
    elif st.session_state.kpi_filtro_activo == "PEND_GH":
        df_vista = df_vista[(df_vista["ESTADO"].isin(["Activa", "Contratación"])) & (df_vista["PENDIENTES_GH"] > 0)]
    elif st.session_state.kpi_filtro_activo == "EN_FIRMA":
        df_vista = df_vista[(df_vista["EN_FIRMA"] > 0) | (df_vista["ESTADO"] == "Contratación")]

    df_vista = df_vista.sort_values(by=["ORDEN_PRIO", "DIAS_PARA_INGRESO", "FECHA_SOLICITUD"], ascending=[True, True, True])

    cols_mostrar = [
        "PRIORIDAD", "ID_REQ", "FECHA_SOLICITUD", "FECHA_OBJETIVO", "ESTADO",
        "SOLICITANTE", "CIUDAD", "CLIENTE", "CARGO", "VEHICULO", "CONTRATO",
        "CANTIDAD", "CONTRATADOS", "EN_FIRMA", "PENDIENTES_GH", "PERSONAL_CUBIERTO",
        "ANALISTA_GH", "OBSERVACIONES"
    ]
    st.dataframe(
        df_vista[cols_mostrar],
        use_container_width=True,
        hide_index=True,
        column_config={
            "PRIORIDAD": st.column_config.TextColumn("Prioridad", width="medium"),
            "ID_REQ": st.column_config.TextColumn("ID", width="small"),
            "FECHA_SOLICITUD": st.column_config.TextColumn("F. Solicitud"),
            "FECHA_OBJETIVO": st.column_config.TextColumn("F. Ingreso"),
            "CONTRATO": st.column_config.TextColumn("Tipo Contrato"),
            "CANTIDAD": st.column_config.NumberColumn("Solic."),
            "CONTRATADOS": st.column_config.NumberColumn("Contr."),
            "EN_FIRMA": st.column_config.NumberColumn("Firma"),
            "PENDIENTES_GH": st.column_config.NumberColumn("Pend. GH"),
            "PERSONAL_CUBIERTO": st.column_config.TextColumn("Avance / Persona(s) que Cubren el Cupo", width="large"),
        }
    )

    # Exportación Gerencial a Excel y PDF (Exclusivo Gerencia y Administrador)
    puede_exportar_gerencial = any(x in str(rol).strip().lower() for x in ["gerencia", "admin"])
    if not df_vista.empty and puede_exportar_gerencial:
        partes_filt = []
        if filtro_estado:
            partes_filt.append("Estados: " + ", ".join(filtro_estado))
        if filtro_categoria:
            partes_filt.append("Perfil: " + ", ".join(filtro_categoria))
        if filtro_jefe:
            partes_filt.append("Jefe: " + ", ".join(filtro_jefe))
        if filtro_ciudad:
            partes_filt.append(f"Búsqueda: '{filtro_ciudad}'")
        if st.session_state.kpi_filtro_activo != "TODOS":
            partes_filt.append(f"KPI: {st.session_state.kpi_filtro_activo}")
        filtros_txt = " | ".join(partes_filt) if partes_filt else "Todas las vacantes visibles"

        st.caption("💡 Aplica cualquier filtro arriba (Estado, Vehículo, Jefe de Zona o Ciudad) y exporta el informe gerencial con KPIs y tabla detallada:")
        c_exp1, c_exp2 = st.columns(2)
        with c_exp1:
            if OPENPYXL_OK:
                xlsx_bytes = generar_reporte_gerencial_excel(df_vista, filtros_txt, user["nombre"])
                st.download_button(
                    label="📗 Exportar Informe Gerencial a Excel (KPIs + Tabla .XLSX)",
                    data=xlsx_bytes,
                    file_name=f"INFORME_GERENCIAL_SERGEM_{date.today().strftime('%Y%m%d')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                    use_container_width=True,
                    key="btn_dl_xlsx_gerencial"
                )
            else:
                st.warning("Para habilitar Excel, agrega `openpyxl` en `requirements.txt`.")
        with c_exp2:
            if REPORTLAB_OK:
                pdf_bytes = generar_reporte_gerencial_pdf(df_vista, filtros_txt, user["nombre"])
                st.download_button(
                    label="📕 Exportar Informe Gerencial a PDF (KPIs + Gráficos .PDF)",
                    data=pdf_bytes,
                    file_name=f"INFORME_GERENCIAL_SERGEM_{date.today().strftime('%Y%m%d')}.pdf",
                    mime="application/pdf",
                    use_container_width=True,
                    key="btn_dl_pdf_gerencial"
                )
            else:
                st.warning("Para habilitar PDF, agrega `reportlab` en `requirements.txt`.")

    if puede_editar_contrato:
        with st.expander("📝 Definir o Actualizar Tipo de Contrato de una Solicitud (Gerencia / Julieth)"):
            st.caption("Permite asignar o unificar si el contrato de la vacante es Obra o Labor o Prestación de Servicios.")
            reqs_edit_c = df_req[df_req["ESTADO"].isin(["Activa", "Contratación", "En pausa"])]
            if not reqs_edit_c.empty:
                c_ec1, c_ec2, c_ec3 = st.columns([2, 1.3, 1])
                req_c_sel = c_ec1.selectbox(
                    "Seleccione la Solicitud (REQ):",
                    options=reqs_edit_c["ID_REQ"].tolist(),
                    format_func=lambda x: f"{x} - {reqs_edit_c.loc[reqs_edit_c['ID_REQ']==x, 'CIUDAD'].values[0]} ({reqs_edit_c.loc[reqs_edit_c['ID_REQ']==x, 'CLIENTE'].values[0]}) | Actual: {reqs_edit_c.loc[reqs_edit_c['ID_REQ']==x, 'CONTRATO'].values[0]}",
                    key="sel_edit_contrato_req"
                )
                nuevo_contrato_sel = c_ec2.selectbox("Nuevo Tipo de Contrato:", CONTRATOS_MAESTRO, key="sel_edit_contrato_val")
                c_ec3.write("")
                c_ec3.write("")
                if c_ec3.button("💾 Actualizar Contrato", use_container_width=True, key="btn_edit_contrato"):
                    try:
                        enviar_post_apps_script({
                            "action": "update_requerimiento",
                            "actor": user["nombre"],
                            "id_req": req_c_sel,
                            "contrato": nuevo_contrato_sel,
                            "ultima_actualizacion": datetime.now().strftime("%Y-%m-%d %H:%M")
                        }, "⏳ Actualizando tipo de contrato...")
                        limpiar_cache()
                        st.success(f"✅ Contrato de {req_c_sel} actualizado a {nuevo_contrato_sel}.")
                        time.sleep(1)
                        st.rerun()
                    except Exception as e:
                        st.error(f"Error actualizando contrato: {e}")

    if es_jefe_zona or "admin" in permisos:
        st.divider()
        # PANEL DE DATOS DE CONTACTO Y FOTO DEL VEHÍCULO PARA JEFES DE ZONA (Y GERENCIA/ADMIN)
        reqs_ab_ids = set(df_req[df_req["ESTADO"].isin(["Activa", "Contratación", "En pausa"])]["ID_REQ"].astype(str).tolist())
        cands_vis_jz = pd.DataFrame()
        if not df_cand.empty and reqs_ab_ids:
            cands_vis_jz = df_cand[
                (df_cand["ID_REQ"].astype(str).isin(reqs_ab_ids)) &
                (~df_cand["ESTADO_CANDIDATO"].isin([
                    "Desistido (Reportado por Jefe de Zona)",
                    "Desistido Post-Firma (Reportado por Jefe de Zona)",
                    "Vacante Cancelada - Pendiente Anular Carpeta",
                    "Desistido - Documentos Anulados (Camilo)",
                    "Desiste / No contesta",
                    "Rechazado"
                ]))
            ].copy()

        n_env_jz = int((cands_vis_jz["ESTADO_CANDIDATO"] == "Enviado a Jefe de Zona").sum()) if not cands_vis_jz.empty else 0
        tit_cands_jz = (
            f"👥 Candidatos en Mis Vacantes — Datos de Contacto y Foto del Vehículo ({len(cands_vis_jz)} en proceso · {n_env_jz} enviado(s) a Jefe de Zona)"
            if es_jefe_zona else
            f"👥 Candidatos en Vacantes Abiertas — Datos de Contacto y Foto del Vehículo ({len(cands_vis_jz)} en proceso · {n_env_jz} enviado(s) a Jefe de Zona)"
        )
        with st.expander(tit_cands_jz, expanded=(es_jefe_zona and n_env_jz > 0)):
            if cands_vis_jz.empty:
                st.info("Aún no hay candidatos activos registrados por Gestión Humana para las vacantes abiertas.")
            else:
                cands_vis_jz = cands_vis_jz.merge(
                    df_req[["ID_REQ", "CIUDAD", "CLIENTE", "CARGO", "VEHICULO", "SOLICITANTE"]],
                    on="ID_REQ",
                    how="left"
                )
                # Priorizar los que están en etapa "Enviado a Jefe de Zona" arriba del todo
                cands_vis_jz["_ORD_ETAPA"] = cands_vis_jz["ESTADO_CANDIDATO"].apply(
                    lambda e: 0 if e == "Enviado a Jefe de Zona" else (1 if e != "Contratado (Ingresó)" else 2)
                )
                cands_vis_jz = cands_vis_jz.sort_values(by=["_ORD_ETAPA", "FECHA_REGISTRO"], ascending=[True, False])

                c_fjz1, c_fjz2 = st.columns([1.4, 1.6])
                solo_env_jz = c_fjz1.checkbox(
                    "Mostrar solo 'Enviado a Jefe de Zona'",
                    value=(es_jefe_zona and n_env_jz > 0),
                    key="chk_solo_env_jz"
                )
                busq_cjz = c_fjz2.text_input(
                    "Buscar candidato por nombre, ciudad, cliente o placa:",
                    placeholder="Ej: Carlos, Cali, Éxito, ABC12D...",
                    key="busq_cand_jz",
                    label_visibility="collapsed"
                ).strip()

                df_cjz_show = cands_vis_jz.copy()
                if solo_env_jz:
                    df_cjz_show = df_cjz_show[df_cjz_show["ESTADO_CANDIDATO"] == "Enviado a Jefe de Zona"]
                if busq_cjz:
                    b_jz = re.escape(busq_cjz)
                    df_cjz_show = df_cjz_show[
                        df_cjz_show["NOMBRE_CANDIDATO"].astype(str).str.contains(b_jz, case=False, na=False) |
                        df_cjz_show["CEDULA"].astype(str).str.contains(b_jz, case=False, na=False) |
                        df_cjz_show["CIUDAD"].astype(str).str.contains(b_jz, case=False, na=False) |
                        df_cjz_show["CLIENTE"].astype(str).str.contains(b_jz, case=False, na=False) |
                        df_cjz_show["PLACA_VEHICULO"].astype(str).str.contains(b_jz, case=False, na=False)
                    ]

                if df_cjz_show.empty:
                    st.info("No hay candidatos con ese filtro.")
                else:
                    for _, rc_jz in df_cjz_show.iterrows():
                        cid_jz = rc_jz["ID_CAND"]
                        exp_jz = df_exp[df_exp["ID_CAND"] == cid_jz].iloc[0].to_dict() if (not df_exp.empty and cid_jz in df_exp["ID_CAND"].values) else {}
                        try:
                            docs_jz = json.loads(exp_jz.get("DOCS_JSON", "{}") or "{}")
                        except Exception:
                            docs_jz = {}
                        if cid_jz in st.session_state.docs_local_cache:
                            docs_jz.update(st.session_state.docs_local_cache[cid_jz])

                        tel_raw = str(rc_jz.get("TELEFONO", "") or "").strip()
                        tel_digits = re.sub(r"\D", "", tel_raw)
                        nombre_remitente_wa = user["nombre"] if es_jefe_zona else (str(rc_jz.get("SOLICITANTE", "") or "").strip() or user["nombre"])
                        msg_wa = construir_mensaje_whatsapp_jefe(nombre_remitente_wa, str(rc_jz.get("CIUDAD", "") or "").strip())
                        msg_wa_enc = quote(msg_wa, safe="")
                        wa_url = (
                            f"https://wa.me/57{tel_digits}?text={msg_wa_enc}"
                            if len(tel_digits) == 10 else
                            (f"https://wa.me/{tel_digits}?text={msg_wa_enc}" if len(tel_digits) >= 11 else "")
                        )

                        with st.container(border=True):
                            jc1, jc2 = st.columns([2.1, 0.9])
                            etq_est_jz = "🟡 **ENVIADO A JEFE DE ZONA**" if rc_jz["ESTADO_CANDIDATO"] == "Enviado a Jefe de Zona" else f"`{rc_jz['ESTADO_CANDIDATO']}`"
                            dir_txt = f"{exp_jz.get('DIRECCION', '')} {exp_jz.get('BARRIO', '')}".strip()
                            jc1.markdown(
                                f"**{rc_jz['NOMBRE_CANDIDATO']}** ({rc_jz['ID_REQ']} · {rc_jz['CIUDAD']} — {rc_jz['CLIENTE']}) &nbsp;|&nbsp; {etq_est_jz}\n\n"
                                f"🪪 **CC:** `{rc_jz['CEDULA'] or 'N/R'}` &nbsp;|&nbsp; 📞 **Tel/WhatsApp:** `{tel_raw or 'N/R'}` &nbsp;|&nbsp; 🏍️ **Placa:** `{rc_jz['PLACA_VEHICULO'] or 'N/A'}`\n\n"
                                f"💼 **Cargo:** {rc_jz['CARGO']} ({rc_jz['VEHICULO']})"
                                + (f" &nbsp;|&nbsp; 📍 **Dir/Barrio:** {dir_txt}" if dir_txt else "")
                                + (f" &nbsp;|&nbsp; ✉️ **Correo:** {exp_jz.get('CORREO')}" if exp_jz.get("CORREO") else "")
                                + (f"\n\n📝 **Notas GH:** {rc_jz['NOTAS_SEGUIMIENTO']}" if str(rc_jz.get("NOTAS_SEGUIMIENTO", "")).strip() else "")
                            )
                            with jc2:
                                if wa_url:
                                    st.link_button("💬 Abrir WhatsApp", wa_url, use_container_width=True)
                                if "foto_vehiculo" in docs_jz:
                                    if st.button("📸 Ver Foto Vehículo", key=f"ver_veh_jz_{cid_jz}", type="primary", use_container_width=True):
                                        try:
                                            with st.spinner("⏳ Cargando foto del vehículo desde Drive..."):
                                                fbytes, fmime, fname = descargar_archivo_privado_drive(docs_jz["foto_vehiculo"]["file_id"])
                                                st.session_state.doc_preview = {
                                                    "cand": f"jz_{cid_jz}",
                                                    "label": f"Foto del vehículo — {rc_jz['NOMBRE_CANDIDATO']}",
                                                    "bytes": fbytes,
                                                    "mime": fmime,
                                                    "name": fname
                                                }
                                        except Exception as e_fv:
                                            st.error(f"No se pudo abrir la foto: {e_fv}")
                                else:
                                    st.caption("📷 Foto del vehículo: pendiente por subir en GH")
                                if "carnet_arl" in docs_jz:
                                    if st.button("🪪 Ver Carnet ARL", key=f"ver_arl_jz_{cid_jz}", use_container_width=True):
                                        try:
                                            with st.spinner("⏳ Cargando Carnet de ARL desde Drive..."):
                                                fbytes, fmime, fname = descargar_archivo_privado_drive(docs_jz["carnet_arl"]["file_id"])
                                                st.session_state.doc_preview = {
                                                    "cand": f"jz_{cid_jz}",
                                                    "label": f"Carnet de ARL — {rc_jz['NOMBRE_CANDIDATO']}",
                                                    "bytes": fbytes,
                                                    "mime": fmime,
                                                    "name": fname
                                                }
                                        except Exception as e_arl_jz:
                                            st.error(f"No se pudo abrir el Carnet de ARL: {e_arl_jz}")

                            if st.session_state.doc_preview and st.session_state.doc_preview.get("cand") == f"jz_{cid_jz}":
                                dp = st.session_state.doc_preview
                                st.divider()
                                p_j1, p_j2 = st.columns([3, 1])
                                p_j1.markdown(f"**🔎 {dp['label']}** (`{dp['name']}`)")
                                if p_j2.button("✖️ Cerrar foto", key=f"cls_jz_{cid_jz}", use_container_width=True):
                                    st.session_state.doc_preview = None
                                    st.rerun()
                                mostrar_vista_previa_documento(dp)

        with st.expander("📢 Reportar Novedad sobre Candidato o Vacante (Ej: Desistido / No llegó a firmar)", expanded=False):
            st.caption("Si un candidato no se presentó a firmar contrato o a trabajar, repórtalo aquí para alertar de inmediato a Contratación (Juan Camilo) y reactivar el cupo en Gestión Humana.")
            
            reqs_abiertas_zona = df_req[df_req["ESTADO"].isin(["Activa", "Contratación", "En pausa"])]
            if reqs_abiertas_zona.empty:
                st.info("No hay solicitudes abiertas disponibles para reportar novedades.")
            else:
                ids_zona = reqs_abiertas_zona["ID_REQ"].tolist()
                c_nov1, c_nov2 = st.columns([1.4, 1.6])
                
                req_nov = c_nov1.selectbox(
                    "1. Seleccione la Solicitud (REQ):",
                    options=ids_zona,
                    format_func=lambda x: f"{x} - {reqs_abiertas_zona.loc[reqs_abiertas_zona['ID_REQ']==x, 'CIUDAD'].values[0]} ({reqs_abiertas_zona.loc[reqs_abiertas_zona['ID_REQ']==x, 'CLIENTE'].values[0]}) · {reqs_abiertas_zona.loc[reqs_abiertas_zona['ID_REQ']==x, 'ESTADO'].values[0]}",
                    key="sel_req_nov"
                )

                cands_de_req = df_cand[
                    (df_cand["ID_REQ"] == req_nov) &
                    (~df_cand["ESTADO_CANDIDATO"].isin([
                        "Desistido (Reportado por Jefe de Zona)",
                        "Desistido Post-Firma (Reportado por Jefe de Zona)",
                        "Vacante Cancelada - Pendiente Anular Carpeta",
                        "Desistido - Documentos Anulados (Camilo)",
                        "Desiste / No contesta",
                        "Rechazado"
                    ]))
                ] if not df_cand.empty else pd.DataFrame()

                opciones_cand = ["(Novedad general sobre la vacante — sin candidato específico)"]
                mapa_cand_id = {}
                if not cands_de_req.empty:
                    for _, rc in cands_de_req.iterrows():
                        etiqueta = f"{rc['ID_CAND']} - {rc['NOMBRE_CANDIDATO']} [{rc['ESTADO_CANDIDATO']}]"
                        opciones_cand.append(etiqueta)
                        mapa_cand_id[etiqueta] = rc["ID_CAND"]

                cand_nov_sel = c_nov2.selectbox("2. Seleccione el Candidato involucrado:", opciones_cand, key="sel_cand_nov")
                
                c_nov3, c_nov4 = st.columns([1.4, 1.6])
                motivo_nov = c_nov3.selectbox("3. Tipo de Novedad / Estado:", NOVEDADES_JEFE_ZONA, key="sel_mot_nov")
                detalle_nov = c_nov4.text_input("4. Detalle adicional (opcional):", placeholder="Ej: Se citó a las 8am en almacén y no contestó llamadas...", key="txt_det_nov")

                if st.button("🚨 Registrar Novedad y Notificar al Equipo", type="primary", key="btn_reg_nov"):
                    try:
                        ahora = datetime.now().strftime("%Y-%m-%d %H:%M")
                        obs_previa = str(reqs_abiertas_zona.loc[reqs_abiertas_zona["ID_REQ"] == req_nov, "OBSERVACIONES"].values[0])
                        nota_completa = f"[{date.today()} - {user['nombre']}] {motivo_nov}"
                        if detalle_nov.strip():
                            nota_completa += f": {detalle_nov.strip()}"

                        es_cancelacion = ("Cancelar vacante" in motivo_nov or "Cerrar vacante" in motivo_nov)
                        nuevo_estado_req = "Cancelada" if es_cancelacion else "Activa"

                        if cand_nov_sel in mapa_cand_id:
                            id_c_target = mapa_cand_id[cand_nov_sel]
                            enviar_post_apps_script({
                                "action": "update_candidato_estado",
                                "actor": user["nombre"],
                                "id_cand": id_c_target,
                                "id_req": req_nov,
                                "estado_candidato": "Desistido (Reportado por Jefe de Zona)",
                                "nota_extra": nota_completa,
                                "reactivar_req": not es_cancelacion
                            }, "⏳ Registrando novedad y notificando a Contratación...")

                        enviar_post_apps_script({
                            "action": "update_requerimiento",
                            "actor": user["nombre"],
                            "id_req": req_nov,
                            "estado": nuevo_estado_req,
                            "observaciones": f"{obs_previa} | ⚠️ {nota_completa}",
                            "ultima_actualizacion": ahora
                        }, "⏳ Actualizando estado de la solicitud...")

                        limpiar_cache()
                        st.success(f"✅ Novedad registrada en **{req_nov}**. Contratación (Juan Camilo) y Gestión Humana ya pueden visualizar el estado.")
                        time.sleep(1.5)
                        st.rerun()
                    except Exception as e:
                        st.error(f"Error registrando novedad: {e}")

        # Bloque de reapertura de vacantes cerradas/canceladas (Jefe de Zona: solo las suyas; Gerencia/Admin: todas)
        puede_reabrir_tab = (
            es_jefe_zona or
            any(x in str(rol).strip().lower() for x in ["gerencia", "admin"])
        )
        if puede_reabrir_tab:
            titulo_reab = (
                "🔓 Reabrir Mis Vacantes Cerradas o Canceladas (Abandono Post-Firma / Reactivación)"
                if es_jefe_zona else
                "🔓 Reabrir Vacante Cerrada o Cancelada (Abandono Post-Firma / Reactivación)"
            )
            with st.expander(titulo_reab, expanded=False):
                st.caption(
                    "Si una persona ya firmó contrato y cerró la vacante pero no se presentó a trabajar o abandonó el puesto, "
                    "reactívala aquí. El cupo volverá automáticamente a Gestión Humana y se generará alerta de retiro/liquidación "
                    "para Contratación (Juan Camilo) y Afiliaciones (Alejandro)."
                )
                reqs_cerr_disp = df_req[df_req["ESTADO"].isin(["Cerrada", "Cancelada"])].copy()
                if reqs_cerr_disp.empty:
                    st.info("No hay vacantes cerradas o canceladas disponibles para reactivar.")
                else:
                    reqs_cerr_disp = preparar_busqueda_reapertura(reqs_cerr_disp.iloc[::-1], df_cand)
                    busq_reab_tab = st.text_input(
                        "🔍 Buscar vacante cerrada por nombre del trabajador, cédula, cliente, ciudad o ID:",
                        placeholder="Ej: Juan Pérez, Éxito, Bogotá, 100523...",
                        key="tab_busq_reabrir"
                    ).strip()
                    if busq_reab_tab:
                        reqs_cerr_filt = reqs_cerr_disp[
                            reqs_cerr_disp["_BUSQ_REAB"].str.contains(re.escape(busq_reab_tab), case=False, na=False)
                        ]
                    else:
                        reqs_cerr_filt = reqs_cerr_disp

                    if reqs_cerr_filt.empty:
                        st.warning(f"No se encontraron vacantes cerradas/canceladas que coincidan con '{busq_reab_tab}'.")
                    else:
                        r_c1, r_c2 = st.columns([1.55, 1.45])
                        req_reab_tab = r_c1.selectbox(
                            "1. Seleccione la vacante cerrada/cancelada a reactivar:",
                            options=reqs_cerr_filt["ID_REQ"].tolist(),
                            format_func=lambda x: (
                                f"{x} | {reqs_cerr_filt.loc[reqs_cerr_filt['ID_REQ']==x, 'CIUDAD'].values[0]} — "
                                f"{reqs_cerr_filt.loc[reqs_cerr_filt['ID_REQ']==x, 'CLIENTE'].values[0]} | "
                                f"👤 {reqs_cerr_filt.loc[reqs_cerr_filt['ID_REQ']==x, '_NOMBRES_REAB'].values[0]} "
                                f"({reqs_cerr_filt.loc[reqs_cerr_filt['ID_REQ']==x, 'ESTADO'].values[0]})"
                            ),
                            key="tab_sel_reabrir_req"
                        )

                        cands_contr_tab = df_cand[
                            (df_cand["ID_REQ"] == req_reab_tab) &
                            (df_cand["ESTADO_CANDIDATO"] == "Contratado (Ingresó)")
                        ] if not df_cand.empty else pd.DataFrame()

                        opc_cand_reab = []
                        mapa_cand_reab = {}
                        idx_cand_def = 0
                        if not cands_contr_tab.empty:
                            for i_c, (_, rc) in enumerate(cands_contr_tab.iterrows()):
                                etq = f"{rc['ID_CAND']} - {rc['NOMBRE_CANDIDATO']} (CC: {rc['CEDULA'] or 'N/R'} · Ingreso: {rc['FECHA_INGRESO'] or 'N/R'})"
                                opc_cand_reab.append(etq)
                                mapa_cand_reab[etq] = rc
                                if busq_reab_tab and (
                                    busq_reab_tab.lower() in str(rc["NOMBRE_CANDIDATO"]).lower() or
                                    busq_reab_tab.lower() in str(rc["CEDULA"]).lower()
                                ):
                                    idx_cand_def = i_c
                            opc_cand_reab.append("(No retirar trabajador — solo cambiar estado de la vacante)")
                        else:
                            opc_cand_reab.append("(Sin trabajador contratado registrado — solo reactivar vacante)")

                        cand_reab_sel = r_c2.selectbox(
                            "2. Trabajador que no se presentó / abandonó (libera el cupo en GH):",
                            options=opc_cand_reab,
                            index=idx_cand_def,
                            key="tab_sel_reabrir_cand"
                        )

                        fila_req_reab = reqs_cerr_disp[reqs_cerr_disp["ID_REQ"] == req_reab_tab].iloc[0]
                        if not cands_contr_tab.empty and cand_reab_sel not in mapa_cand_reab:
                            if int(fila_req_reab.get("CANTIDAD", 1)) <= len(cands_contr_tab):
                                st.warning("⚠️ Esta vacante ya tiene todos sus cupos marcados como contratados. Si no seleccionas el trabajador que abandonó, el contador de **Pend. GH** seguirá en 0.")

                        r_c3, r_c4 = st.columns([2.0, 1.0])
                        motivo_reab_tab = r_c3.text_input(
                            "3. Motivo de reactivación / abandono (obligatorio para trazabilidad) *",
                            placeholder="Ej: Firmó contrato pero no se presentó al primer día / abandonó el servicio...",
                            key="tab_txt_motivo_reab"
                        )
                        nueva_f_ing_tab = r_c4.date_input(
                            "4. Nueva fecha planeada de ingreso:",
                            value=date.today() + timedelta(days=2),
                            key="tab_fec_reab"
                        )

                        if st.button("🔓 Reactivar Vacante y Liberar Cupo", type="primary", key="btn_tab_reabrir_req"):
                            if not motivo_reab_tab.strip():
                                st.warning("Por favor escribe el motivo de la reactivación para dejar trazabilidad en la auditoría.")
                            else:
                                try:
                                    ahora = datetime.now().strftime("%Y-%m-%d %H:%M")
                                    obs_ant = str(fila_req_reab.get("OBSERVACIONES", "")).strip()
                                    det_cand_txt = ""

                                    if cand_reab_sel in mapa_cand_reab:
                                        rc_obj = mapa_cand_reab[cand_reab_sel]
                                        id_c_ab = str(rc_obj["ID_CAND"])
                                        nom_c_ab = str(rc_obj["NOMBRE_CANDIDATO"])
                                        det_cand_txt = f" | Trabajador retirado/desistido post-firma: {nom_c_ab} ({id_c_ab})"
                                        enviar_post_apps_script({
                                            "action": "update_candidato_estado",
                                            "actor": user["nombre"],
                                            "id_cand": id_c_ab,
                                            "id_req": req_reab_tab,
                                            "estado_candidato": "Desistido Post-Firma (Reportado por Jefe de Zona)",
                                            "nota_extra": f"[{date.today()} - {user['nombre']}] Abandono/Desistimiento post-firma: {motivo_reab_tab.strip()}",
                                            "reactivar_req": True
                                        }, f"⏳ Liberando cupo de {nom_c_ab} y notificando a Contratación y Afiliaciones...")

                                    nota_reap = f"[{date.today()} - {user['nombre']}] REAPERTURA ({fila_req_reab['ESTADO']} -> Activa): {motivo_reab_tab.strip()}{det_cand_txt}"
                                    obs_nueva = f"{obs_ant} | {nota_reap}" if obs_ant else nota_reap

                                    enviar_post_apps_script({
                                        "action": "update_requerimiento",
                                        "actor": user["nombre"],
                                        "id_req": req_reab_tab,
                                        "estado": "Activa",
                                        "fecha_objetivo": nueva_f_ing_tab.strftime("%Y-%m-%d"),
                                        "observaciones": obs_nueva,
                                        "ultima_actualizacion": ahora
                                    }, f"⏳ Reactivando vacante {req_reab_tab}...")

                                    limpiar_cache()
                                    st.success(
                                        f"✅ Vacante **{req_reab_tab}** reactivada a **Activa** con nueva fecha de ingreso **{nueva_f_ing_tab.strftime('%Y-%m-%d')}**. "
                                        "Gestión Humana, Contratación y Afiliaciones ya pueden ver el movimiento."
                                    )
                                    time.sleep(1.4)
                                    st.rerun()
                                except Exception as e:
                                    st.error(f"Error reactivando vacante: {e}")

def render_tab_nueva_solicitud():
    st.subheader("Radicar Nueva Solicitud de Personal")
    st.caption("La solicitud llegará automáticamente a la bandeja compartida de Gestión Humana (Carolina y María José).")
    
    if st.session_state.borrador_solicitud is not None:
        b = st.session_state.borrador_solicitud
        st.warning("⚠️ **Verifica que todos los datos sean correctos antes de radicar la solicitud:**")
        st.markdown(f"""
        <div style="background:#FFFFFF; border:2px solid #D90429; border-radius:10px; padding:18px; margin-bottom:14px;">
            <h4 style="margin:0 0 10px 0; color:#D90429;">📋 Resumen de Solicitud a Enviar</h4>
            <div style="display:grid; grid-template-columns: repeat(3, 1fr); gap:10px; font-size:0.9rem;">
                <div><b>Solicitante:</b> {b['solicitante']}</div>
                <div><b>Regional:</b> {b['regional']}</div>
                <div><b>Ciudad:</b> {b['ciudad']}</div>
                <div><b>Cliente:</b> {b['cliente']}</div>
                <div><b>Cargo:</b> {b['cargo']}</div>
                <div><b>Vehículo:</b> {b['vehiculo']}</div>
                <div><b>Cantidad:</b> {b['cantidad']} persona(s)</div>
                <div><b>Tipo de Contrato:</b> {b['contrato']}</div>
                <div><b>Motivo:</b> {b['motivo']}</div>
                <div style="grid-column: span 3;"><b>📅 Fecha Planeada de Ingreso:</b> <span style="color:#D90429; font-weight:700;">{b['fecha_obj']}</span></div>
                {('<div style="grid-column: span 3; background:#FEE2E2; color:#B91C1C; padding:8px 10px; border-radius:6px; font-weight:700;">⚡ URGENCIA COMERCIAL (PRIORIDAD MÁXIMA) · Autorizada por: ' + b.get('autoriza_urgencia', '') + '</div>') if b.get('es_urgente') else ''}
                <div style="grid-column: span 3; background:#F8FAFC; padding:8px; border-radius:6px;"><b>📝 Observaciones:</b> {b['observaciones']}</div>
            </div>
        </div>
        """, unsafe_allow_html=True)

        c_conf1, c_conf2 = st.columns(2)
        if c_conf1.button("✅ Sí, Todo Está Bien — Radicar Solicitud", type="primary", use_container_width=True, key="btn_conf_rad"):
            try:
                nuevo_id = generar_nuevo_id(df_req_global, "REQ", "ID_REQ")
                ahora = datetime.now().strftime("%Y-%m-%d %H:%M")
                hoy = date.today().strftime("%Y-%m-%d")
                
                fila = [
                    nuevo_id, hoy, b["fecha_obj"], b["solicitante"], b["regional"],
                    b["ciudad"], b["cliente"], b["cargo"], b["vehiculo"], int(b["cantidad"]),
                    0, 0, 0, b["contrato"], b["motivo"], "Gestión Humana (Compartida)",
                    "Activa", b["observaciones"], ahora
                ]
                enviar_post_apps_script({
                    "action": "add_requerimiento",
                    "actor": user["nombre"],
                    "row": fila
                }, "⏳ Radicando solicitud en el sistema, por favor espera...")
                st.session_state.borrador_solicitud = None
                st.session_state.ns_edicion = None
                limpiar_cache()
                st.success(f"🎉 Solicitud **{nuevo_id}** enviada exitosamente a Gestión Humana.")
                time.sleep(1.5)
                st.rerun()
            except Exception as e:
                st.error(f"Error guardando solicitud: {e}")

        if c_conf2.button("✏️ No, Volver y Corregir Datos", use_container_width=True, key="btn_canc_rad"):
            st.session_state.ns_edicion = dict(st.session_state.borrador_solicitud)
            st.session_state.borrador_solicitud = None
            st.rerun()
        return

    prev = st.session_state.get("ns_edicion") or {}

    col_z1, col_z2, col_z3 = st.columns(3)
    jefes_lista = list(ESTRUCTURA_ZONAS.keys())
    
    if es_jefe_zona and user["nombre"] in jefes_lista:
        solicitante = col_z1.selectbox("Jefe de Zona Solicitante *", [user["nombre"]], disabled=True, key="ns_sol_jz")
    else:
        sol_prev = prev.get("solicitante")
        if sol_prev in jefes_lista:
            idx_jefe = jefes_lista.index(sol_prev)
        else:
            idx_jefe = jefes_lista.index(user["nombre"]) if user["nombre"] in jefes_lista else 0
        solicitante = col_z1.selectbox("Jefe de Zona Solicitante *", jefes_lista, index=idx_jefe, key="ns_sol_all")

    regionales_disp = list(ESTRUCTURA_ZONAS[solicitante].keys())
    reg_prev = prev.get("regional")
    idx_reg = regionales_disp.index(reg_prev) if reg_prev in regionales_disp else 0
    regional = col_z2.selectbox("Regional *", regionales_disp, index=idx_reg, key="ns_reg")

    ciudades_disp = ESTRUCTURA_ZONAS[solicitante][regional] + ["Otra ciudad"]
    ciu_prev = prev.get("ciudad_sel")
    idx_ciu = ciudades_disp.index(ciu_prev) if ciu_prev in ciudades_disp else 0
    ciudad_sel = col_z3.selectbox("Ciudad *", ciudades_disp, index=idx_ciu, key="ns_ciu")
    
    ciudad_final = ciudad_sel
    if ciudad_sel == "Otra ciudad":
        ciudad_final = st.text_input(
            "Especifique el nombre de la ciudad *",
            value=prev.get("ciudad_otra", ""),
            key="ns_ciu_otra"
        ).strip().title()

    # Construir lista dinámica: catálogo base + clientes nuevos ya guardados en Google Sheets
    clientes_base = [c for c in CLIENTES_MAESTRO if not c.startswith("Otro (")]
    clientes_seen = {c.strip().lower() for c in clientes_base}
    clientes_extra = []
    if not df_req_global.empty and "CLIENTE" in df_req_global.columns:
        for val_c in df_req_global["CLIENTE"].dropna().astype(str):
            vc = val_c.strip()
            vc_low = vc.lower()
            if vc and not vc_low.startswith("otro (") and vc_low not in clientes_seen:
                clientes_extra.append(vc)
                clientes_seen.add(vc_low)
    clientes_opciones = clientes_base + sorted(clientes_extra) + ["Otro (Especificar más adelante)"]

    c_a, c_b, c_c = st.columns(3)
    cli_prev = prev.get("cliente_sel", prev.get("cliente"))
    idx_cli = clientes_opciones.index(cli_prev) if cli_prev in clientes_opciones else 0
    cliente_sel = c_a.selectbox("Cliente / Operación *", clientes_opciones, index=idx_cli, key="ns_cli")

    car_prev = prev.get("cargo")
    idx_car = CARGOS_MAESTRO.index(car_prev) if car_prev in CARGOS_MAESTRO else 0
    cargo = c_b.selectbox("Cargo Requerido *", CARGOS_MAESTRO, index=idx_car, key="ns_car")

    veh_prev = prev.get("vehiculo")
    idx_veh = VEHICULOS_MAESTRO.index(veh_prev) if veh_prev in VEHICULOS_MAESTRO else 0
    vehiculo = c_c.selectbox("Vehículo Requerido *", VEHICULOS_MAESTRO, index=idx_veh, key="ns_veh")

    cliente = cliente_sel
    if cliente_sel == "Otro (Especificar más adelante)":
        cliente = st.text_input(
            "Especifique el nombre del Cliente *",
            value=prev.get("cliente_otro", ""),
            placeholder="Ej: Pollos Industria Bogotá",
            key="ns_cli_otro"
        ).strip().title()

    especificacion_vehiculo = ""
    placa_van_sel = prev.get("placa_van", PLACAS_VAN_OPCIONES[0])
    pico_placa_sel = prev.get("pico_placa", PICO_Y_PLACA_MOTO_OPCIONES[0])

    if vehiculo == "Van / Carry":
        idx_pv = PLACAS_VAN_OPCIONES.index(placa_van_sel) if placa_van_sel in PLACAS_VAN_OPCIONES else 0
        placa_van = st.selectbox("🚐 Tipo de Placa Requerida (Van / Carry) *", PLACAS_VAN_OPCIONES, index=idx_pv, key="ns_placa_van")
        placa_van_sel = placa_van
        especificacion_vehiculo = f"[{placa_van}]"
    elif vehiculo in ["Moto", "Moto Eléctrica (Empresa)"]:
        idx_pp = PICO_Y_PLACA_MOTO_OPCIONES.index(pico_placa_sel) if pico_placa_sel in PICO_Y_PLACA_MOTO_OPCIONES else 0
        pico_placa = st.selectbox("🏍️ Restricción / Pico y Placa Requerida *", PICO_Y_PLACA_MOTO_OPCIONES, index=idx_pp, key="ns_pico_moto")
        pico_placa_sel = pico_placa
        if pico_placa != "N/A (Sin restricción)":
            especificacion_vehiculo = f"[{pico_placa}]"

    c_urg1, c_urg2 = st.columns([1.4, 1.6])
    es_urgente_sel = c_urg1.checkbox(
        "⚡ Marcar como URGENCIA COMERCIAL (Prioridad Máxima sobre todas las demás)",
        value=bool(prev.get("es_urgente", False)),
        key="ns_es_urgente"
    )
    autoriza_urg_sel = ""
    if es_urgente_sel:
        aut_prev = prev.get("autoriza_urgencia")
        idx_aut = AUTORIZADORES_URGENCIA.index(aut_prev) if aut_prev in AUTORIZADORES_URGENCIA else 0
        autoriza_urg_sel = c_urg2.selectbox(
            "¿Quién autoriza esta prioridad máxima? *",
            options=AUTORIZADORES_URGENCIA,
            index=idx_aut,
            key="ns_autoriza_urg"
        )
        st.warning(f"⚡ Esta solicitud quedará fijada en el **primer lugar de la bandeja** por encima incluso de las vencidas (Autoriza: **{autoriza_urg_sel}**).")

    with st.form("form_nueva_solicitud"):
        c_d, c_e, c_f, c_g = st.columns(4)
        cantidad = c_d.number_input("Cantidad de personas *", min_value=1, max_value=50, value=int(prev.get("cantidad", 1)))

        con_prev = prev.get("contrato")
        idx_con = CONTRATOS_MAESTRO.index(con_prev) if con_prev in CONTRATOS_MAESTRO else 0
        contrato = c_e.selectbox("Tipo de Contrato *", CONTRATOS_MAESTRO, index=idx_con)

        mot_prev = prev.get("motivo")
        idx_mot = MOTIVOS_MAESTRO.index(mot_prev) if mot_prev in MOTIVOS_MAESTRO else 0
        motivo = c_f.selectbox("Motivo de la Solicitud *", MOTIVOS_MAESTRO, index=idx_mot)

        f_prev_dt = pd.to_datetime(prev.get("fecha_obj"), errors="coerce")
        f_def = f_prev_dt.date() if not pd.isna(f_prev_dt) else (date.today() + timedelta(days=2))
        fecha_obj = c_g.date_input("📅 Fecha planeada de ingreso *", value=f_def)
        
        observaciones = st.text_area(
            "Observaciones y Requisitos Específicos (Horarios, dirección almacén, parrilla/canastillas) *",
            value=prev.get("obs_raw", ""),
            placeholder="Ej: Horario de lunes a sábado 8am a 5pm, almacén Éxito Country, debe tener parrilla metálica..."
        )
        
        revisar = st.form_submit_button("🔍 Revisar y Enviar Solicitud", type="primary", use_container_width=True)
        
        if revisar:
            if not ciudad_final or not cliente or not observaciones.strip():
                st.error("Por favor completa la ciudad, el nombre del cliente y las observaciones/horarios del servicio.")
            else:
                prefijo_urg = f"[⚡ URGENTE - Autoriza: {autoriza_urg_sel}]" if (es_urgente_sel and autoriza_urg_sel) else ""
                obs_armada = f"{prefijo_urg} {especificacion_vehiculo} {observaciones.strip()}".strip()
                st.session_state.borrador_solicitud = {
                    "solicitante": solicitante,
                    "regional": regional,
                    "ciudad": ciudad_final,
                    "ciudad_sel": ciudad_sel,
                    "ciudad_otra": ciudad_final if ciudad_sel == "Otra ciudad" else "",
                    "cliente": cliente,
                    "cliente_sel": cliente_sel,
                    "cliente_otro": cliente if cliente_sel == "Otro (Especificar más adelante)" else "",
                    "cargo": cargo,
                    "vehiculo": vehiculo,
                    "placa_van": placa_van_sel,
                    "pico_placa": pico_placa_sel,
                    "es_urgente": bool(es_urgente_sel),
                    "autoriza_urgencia": autoriza_urg_sel,
                    "cantidad": int(cantidad),
                    "contrato": contrato,
                    "motivo": motivo,
                    "fecha_obj": fecha_obj.strftime("%Y-%m-%d"),
                    "obs_raw": observaciones.strip(),
                    "observaciones": obs_armada
                }
                st.rerun()

def render_tab_gestion_humana():
    if df_req.empty:
        st.info("No hay requerimientos registrados.")
        return

    abiertas = df_req[df_req["ESTADO"].isin(["Activa", "Contratación", "En pausa"])].sort_values(
        by=["ORDEN_PRIO", "DIAS_PARA_INGRESO", "FECHA_SOLICITUD"], ascending=[True, True, True]
    ).copy()

    if abiertas.empty:
        st.success("🎉 No hay requerimientos abiertos pendientes por gestionar.")
        return

    col_cola, col_detalle = st.columns([1.15, 1.85], gap="large")

    with col_cola:
        st.markdown("#### 📥 Bandeja de Vacantes")
        filtro_rapido = st.radio(
            "Filtro rápido:",
            options=["🎯 Pendientes GH", "🔴 Solo Vencidas / Urgentes", "✍️ En Contratación", "Todas Abiertas"],
            horizontal=True,
            label_visibility="collapsed",
            key="gh_filtro_rad"
        )
        filtro_cat_gh = st.multiselect(
            "Filtrar por perfil / vehículo:",
            options=CATEGORIAS_UNIFICADAS,
            placeholder="Filtrar por Moto, Van, Shopper...",
            label_visibility="collapsed",
            key="gh_cat_filter"
        )
        busq_cola = st.text_input("Buscar rápido", placeholder="🔍 Ciudad, cliente, cargo o ID...", label_visibility="collapsed", key="gh_busq")

        cola_filtrada = abiertas.copy()
        if filtro_rapido == "🎯 Pendientes GH":
            cola_filtrada = cola_filtrada[cola_filtrada["PENDIENTES_GH"] > 0]
        elif filtro_rapido == "🔴 Solo Vencidas / Urgentes":
            cola_filtrada = cola_filtrada[(cola_filtrada["ORDEN_PRIO"] <= 3) & (cola_filtrada["PENDIENTES_GH"] > 0)]
        elif filtro_rapido == "✍️ En Contratación":
            cola_filtrada = cola_filtrada[cola_filtrada["ESTADO"] == "Contratación"]

        if filtro_cat_gh:
            cola_filtrada = cola_filtrada[cola_filtrada["CATEGORIA_UNIFICADA"].isin(filtro_cat_gh)]

        if busq_cola.strip():
            b = busq_cola.strip()
            cola_filtrada = cola_filtrada[
                cola_filtrada["ID_REQ"].astype(str).str.contains(b, case=False, na=False) |
                cola_filtrada["CIUDAD"].astype(str).str.contains(b, case=False, na=False) |
                cola_filtrada["CLIENTE"].astype(str).str.contains(b, case=False, na=False) |
                cola_filtrada["CARGO"].astype(str).str.contains(b, case=False, na=False) |
                cola_filtrada["VEHICULO"].astype(str).str.contains(b, case=False, na=False) |
                cola_filtrada["SOLICITANTE"].astype(str).str.contains(b, case=False, na=False)
            ]

        if cola_filtrada.empty:
            st.warning("No hay solicitudes con ese filtro.")
        else:
            ids_disp = cola_filtrada["ID_REQ"].tolist()
            if st.session_state.req_seleccionado_gh not in ids_disp:
                st.session_state.req_seleccionado_gh = ids_disp[0]

            with st.container(height=620):
                for _, r_item in cola_filtrada.iterrows():
                    rid = r_item["ID_REQ"]
                    es_sel = (rid == st.session_state.req_seleccionado_gh)
                    clase_css = "selected" if es_sel else r_item["CLASE_PRIO"]
                    
                    st.markdown(f"""
                    <div class="req-queue-card {clase_css}">
                        <div style="display:flex; justify-content:space-between; font-size:0.78rem; font-weight:700;">
                            <span>{r_item['PRIORIDAD']}</span>
                            <span style="color:#475569;">{rid} · {r_item['ESTADO']}</span>
                        </div>
                        <div style="font-size:0.95rem; font-weight:800; color:#0F172A; margin-top:2px;">
                            {r_item['CIUDAD']} — {r_item['CLIENTE']}
                        </div>
                        <div style="font-size:0.8rem; color:#334155;">
                            💼 {r_item['CARGO']} ({r_item['VEHICULO']}) · Pend. GH: <b>{r_item['PENDIENTES_GH']}</b> | Firma: <b>{r_item['EN_FIRMA']}</b>
                        </div>
                        <div style="font-size:0.74rem; color:#64748B; margin-top:2px;">
                            👤 Jefe: {r_item['SOLICITANTE']} | 🎯 Ingreso: <b>{r_item['FECHA_OBJETIVO']}</b>
                        </div>
                    </div>
                    """, unsafe_allow_html=True)
                    
                    btn_label = "✅ Seleccionada" if es_sel else f"Gestionar {rid} ➡️"
                    if st.button(btn_label, key=f"sel_{rid}", use_container_width=True, disabled=es_sel):
                        st.session_state.req_seleccionado_gh = rid
                        st.rerun()

    with col_detalle:
        req_sel_id = st.session_state.req_seleccionado_gh
        if req_sel_id and req_sel_id in df_req["ID_REQ"].values:
            datos_actuales = df_req[df_req["ID_REQ"] == req_sel_id].iloc[0]

            st.markdown(f"""
            <div style="background:#FFFFFF; padding:16px; border-radius:10px; border:1px solid #CBD5E1; margin-bottom:12px;">
                <div style="display:flex; justify-content:space-between; align-items:center;">
                    <h3 style="margin:0; color:#0F172A;">{datos_actuales['ID_REQ']} · {datos_actuales['CIUDAD']} ({datos_actuales['CLIENTE']})</h3>
                    <span style="background:#FEE2E2; color:#D90429; padding:4px 10px; border-radius:14px; font-weight:700; font-size:0.82rem;">
                        {datos_actuales['PRIORIDAD']}
                    </span>
                </div>
                <p style="margin:6px 0 10px 0; color:#475569; font-size:0.88rem;">
                    <b>Cargo:</b> {datos_actuales['CARGO']} &nbsp;|&nbsp; <b>Vehículo:</b> {datos_actuales['VEHICULO']} &nbsp;|&nbsp; <b>Contrato:</b> {datos_actuales['CONTRATO']}
                </p>
                <div style="display:grid; grid-template-columns: repeat(3, 1fr); gap:8px; background:#F8FAFC; padding:10px; border-radius:8px; font-size:0.82rem;">
                    <div><span style="color:#64748B;">Solicitada:</span><br><b>{datos_actuales['FECHA_SOLICITUD']}</b></div>
                    <div><span style="color:#64748B;">Ingreso Plan:</span><br><b>{datos_actuales['FECHA_OBJETIVO']}</b></div>
                    <div><span style="color:#64748B;">Cupos:</span><br><b>Pend. GH: {datos_actuales['PENDIENTES_GH']} | Firma: {datos_actuales['EN_FIRMA']} | Contr: {datos_actuales['CONTRATADOS']}</b></div>
                </div>
                <div style="margin-top:10px; font-size:0.85rem; color:#1E293B; background:#FFFBEB; padding:8px 12px; border-left:3px solid #F59E0B; border-radius:4px;">
                    <b>📝 Requisito ({datos_actuales['SOLICITANTE']}):</b> {datos_actuales['OBSERVACIONES']}
                </div>
            </div>
            """, unsafe_allow_html=True)

            with st.expander("⚙️ Cambiar Estado, Reprogramar Fecha o Agregar Nota"):
                with st.form("form_estado_req"):
                    f_c1, f_c2, f_c3 = st.columns(3)
                    idx_est = ESTADOS_REQ.index(datos_actuales["ESTADO"]) if datos_actuales["ESTADO"] in ESTADOS_REQ else 0
                    nuevo_estado = f_c1.selectbox("Estado Vacante", ESTADOS_REQ, index=idx_est)
                    
                    f_obj_actual = pd.to_datetime(datos_actuales["FECHA_OBJETIVO"], errors="coerce")
                    f_obj_default = f_obj_actual.date() if not pd.isna(f_obj_actual) else date.today()
                    nueva_fecha_obj = f_c2.date_input("Nueva Fecha Ingreso", value=f_obj_default)
                    
                    analista_auto = user["nombre"]
                    f_c3.text_input("Gestionado por", value=analista_auto, disabled=True)
                    nota_add = st.text_input("Nota de seguimiento (opcional)")
                    
                    if st.form_submit_button("💾 Guardar Cambios de Vacante", type="primary", use_container_width=True):
                        try:
                            obs_final = str(datos_actuales["OBSERVACIONES"])
                            if nota_add.strip():
                                obs_final += f" | [{date.today()} - {user['nombre']}] {nota_add.strip()}"
                            ahora = datetime.now().strftime("%Y-%m-%d %H:%M")
                            
                            enviar_post_apps_script({
                                "action": "update_requerimiento",
                                "actor": user["nombre"],
                                "id_req": req_sel_id,
                                "analista_gh": analista_auto,
                                "estado": nuevo_estado,
                                "fecha_objetivo": nueva_fecha_obj.strftime("%Y-%m-%d"),
                                "observaciones": obs_final,
                                "ultima_actualizacion": ahora
                            }, "⏳ Guardando cambios de la vacante, por favor espera...")
                            limpiar_cache()
                            st.success(f"✅ Vacante {req_sel_id} actualizada a '{nuevo_estado}'.")
                            time.sleep(1)
                            st.rerun()
                        except Exception as e:
                            st.error(f"Error: {e}")

            st.markdown("#### 👥 Candidatos en Proceso para esta Vacante")
            cands_req = df_cand[df_cand["ID_REQ"] == req_sel_id] if not df_cand.empty else pd.DataFrame(columns=COLS_CAND)
            
            if not cands_req.empty:
                for _, c_row in cands_req.iterrows():
                    cid = c_row["ID_CAND"]
                    est_actual_c = str(c_row["ESTADO_CANDIDATO"]).strip()
                    with st.container(border=True):
                        ca, cb = st.columns([1.6, 1.4])
                        ca.markdown(
                            f"**{c_row['NOMBRE_CANDIDATO']}** (`{cid}`)\n\n"
                            f"CC: {c_row['CEDULA'] or 'N/R'} · Tel: {c_row['TELEFONO'] or 'N/R'} · Placa: {c_row['PLACA_VEHICULO'] or 'N/A'}\n\n"
                            f"Estado actual: `{est_actual_c}`"
                        )
                        
                        with cb:
                            if est_actual_c == "Contratado (Ingresó)":
                                st.success("✅ Ya ingresó a laborar")
                            else:
                                opciones_avance_gh = [
                                    "En filtro / Entrevista GH",
                                    "Enviado a Jefe de Zona",
                                    "En prueba operativa / Cliente",
                                    "Validando documentos / Vehículo",
                                    "Aprobado - Pasa a Contratación (Juan Camilo)",
                                    "Desiste / No contesta",
                                    "Rechazado"
                                ]
                                idx_c = opciones_avance_gh.index(est_actual_c) if est_actual_c in opciones_avance_gh else 0
                                nuevo_est_c = st.selectbox(
                                    "Cambiar etapa del candidato:",
                                    options=opciones_avance_gh,
                                    index=idx_c,
                                    key=f"sel_est_{cid}"
                                )
                                nota_c_avance = st.text_input(
                                    "Nota de avance (opcional)",
                                    key=f"nota_est_{cid}",
                                    placeholder="Ej: Enviado a entrevista con John..."
                                )
                                if st.button("💾 Actualizar Etapa", key=f"btn_est_{cid}", type="primary", use_container_width=True):
                                    pasar_a_cont = (nuevo_est_c == "Aprobado - Pasa a Contratación (Juan Camilo)")
                                    enviar_post_apps_script({
                                        "action": "update_candidato_estado",
                                        "actor": user["nombre"],
                                        "id_cand": cid,
                                        "id_req": req_sel_id,
                                        "estado_candidato": nuevo_est_c,
                                        "fecha_ingreso": str(datos_actuales["FECHA_OBJETIVO"]) if pasar_a_cont else "",
                                        "nota_extra": f"[{user['nombre']}] {nota_c_avance.strip()}" if nota_c_avance.strip() else "",
                                        "pasar_req_a_contratacion": pasar_a_cont
                                    }, f"⏳ Actualizando etapa de {c_row['NOMBRE_CANDIDATO']}...")

                                    contrato_req_gh = str(datos_actuales.get("CONTRATO", "") or "").strip().lower()
                                    es_prest_req_gh = ("prestación" in contrato_req_gh or "prestacion" in contrato_req_gh or "servicios" in contrato_req_gh)
                                    if pasar_a_cont and est_actual_c != "Aprobado - Pasa a Contratación (Juan Camilo)" and not es_prest_req_gh:
                                        exp_mail = df_exp[df_exp["ID_CAND"] == cid].iloc[0].to_dict() if (not df_exp.empty and cid in df_exp["ID_CAND"].values) else {}
                                        try:
                                            docs_mail = json.loads(exp_mail.get("DOCS_JSON", "{}") or "{}")
                                        except Exception:
                                            docs_mail = {}
                                        if cid in st.session_state.docs_local_cache:
                                            docs_mail.update(st.session_state.docs_local_cache[cid])
                                        ok_m, err_m = enviar_correo_afiliacion_zimbra(
                                            actor_nombre=user["nombre"],
                                            id_cand=cid,
                                            id_req=req_sel_id,
                                            nom_cand=c_row["NOMBRE_CANDIDATO"],
                                            cedula=c_row["CEDULA"],
                                            telefono=c_row["TELEFONO"],
                                            placa=c_row["PLACA_VEHICULO"],
                                            ciudad=datos_actuales["CIUDAD"],
                                            fecha_ingreso=str(datos_actuales["FECHA_OBJETIVO"]),
                                            exp_dict=exp_mail,
                                            docs_dict=docs_mail
                                        )
                                        if ok_m:
                                            st.toast(f"📧 Correo de solicitud enviado a {EMAIL_AFILIACIONES_ZIMBRA} (Zimbra).", icon="✉️")
                                        else:
                                            st.warning(f"⚠️ Candidato pasó a Contratación y Afiliaciones, pero el correo a Zimbra no pudo enviarse: {err_m}")

                                    limpiar_cache()
                                    st.success(f"✅ Etapa de {c_row['NOMBRE_CANDIDATO']} actualizada.")
                                    time.sleep(0.8)
                                    st.rerun()

                        # FICHA DE INGRESO Y DOCUMENTOS (GOOGLE DRIVE)
                        exp_row = df_exp[df_exp["ID_CAND"] == cid].iloc[0].to_dict() if (not df_exp.empty and cid in df_exp["ID_CAND"].values) else {}
                        try:
                            docs_up = json.loads(exp_row.get("DOCS_JSON", "{}") or "{}")
                        except Exception:
                            docs_up = {}
                        # Mezclar con caché local instantánea (evita recargar las 7 hojas de Sheets tras cada archivo)
                        if cid in st.session_state.docs_local_cache:
                            docs_up.update(st.session_state.docs_local_cache[cid])

                        docs_req_cand = obtener_docs_requeridos(datos_actuales.get("CARGO", ""), datos_actuales.get("VEHICULO", ""))
                        docs_oblig_cand = [d for d in docs_req_cand if d[0] not in DOCS_OPCIONALES_KEYS]
                        cargados_req = [d for d in docs_req_cand if d[0] in docs_up]
                        faltantes_oblig = [d[1] for d in docs_oblig_cand if d[0] not in docs_up]

                        abrir_exp = (st.session_state.get("exp_open_cand") == cid)
                        with st.expander(f"📋 Ficha de Ingreso y Documentos para Contratación ({len(cargados_req)}/{len(docs_req_cand)} cargados)", expanded=abrir_exp):
                            if faltantes_oblig:
                                st.warning(f"⚠️ **Documentos obligatorios pendientes ({len(faltantes_oblig)}):** " + ", ".join(faltantes_oblig))
                            else:
                                st.success("✅ Todos los documentos obligatorios para este cargo están cargados.")
                            with st.form(f"form_exp_{cid}"):
                                e1, e2, e3 = st.columns(3)
                                e_cor = e1.text_input("Correo electrónico", value=str(exp_row.get("CORREO", "")))
                                e_dir = e2.text_input("Dirección de residencia", value=str(exp_row.get("DIRECCION", "")))
                                e_bar = e3.text_input("Barrio", value=str(exp_row.get("BARRIO", "")))

                                e4, e5, e6 = st.columns(3)
                                e_rod = e4.text_input("Rodamiento (ej: $350.000)", value=str(exp_row.get("RODAMIENTO", "")))
                                e_alt = e5.text_input("Altura (ej: 1.75 m)", value=str(exp_row.get("ALTURA", "")))
                                e_pes = e6.text_input("Peso (ej: 74 kg)", value=str(exp_row.get("PESO", "")))

                                t1, t2, t3 = st.columns(3)
                                e_cam = t1.text_input("Talla Camisa", value=str(exp_row.get("TALLA_CAMISA", "")))
                                e_pan = t2.text_input("Talla Pantalón", value=str(exp_row.get("TALLA_PANTALON", "")))
                                e_bot = t3.text_input("Talla Botas", value=str(exp_row.get("TALLA_BOTAS", "")))

                                ce1, ce2 = st.columns(2)
                                e_c1 = ce1.text_input("Contacto Emergencia 1 (Nombre - Parentesco - Tel)", value=str(exp_row.get("CONTACTO_EMERG_1", "")))
                                e_c2 = ce2.text_input("Contacto Emergencia 2 (Nombre - Parentesco - Tel)", value=str(exp_row.get("CONTACTO_EMERG_2", "")))

                                if st.form_submit_button("💾 Guardar Ficha de Ingreso", use_container_width=True):
                                    enviar_post_apps_script({
                                        "action": "save_expediente",
                                        "actor": user["nombre"],
                                        "id_cand": cid,
                                        "id_req": req_sel_id,
                                        "nombre_cand": c_row["NOMBRE_CANDIDATO"],
                                        "correo": e_cor.strip(),
                                        "direccion": e_dir.strip(),
                                        "barrio": e_bar.strip(),
                                        "rodamiento": e_rod.strip(),
                                        "altura": e_alt.strip(),
                                        "peso": e_pes.strip(),
                                        "talla_camisa": e_cam.strip().upper(),
                                        "talla_pantalon": e_pan.strip(),
                                        "talla_botas": e_bot.strip(),
                                        "contacto_emerg_1": e_c1.strip(),
                                        "contacto_emerg_2": e_c2.strip()
                                    }, "⏳ Guardando ficha de ingreso...")
                                    st.session_state.exp_open_cand = cid
                                    limpiar_cache()
                                    st.toast("✅ Ficha de ingreso guardada.", icon="💾")
                                    st.rerun()

                            contrato_req_gh_btn = str(datos_actuales.get("CONTRATO", "") or "").strip().lower()
                            es_prest_gh_btn = ("prestación" in contrato_req_gh_btn or "prestacion" in contrato_req_gh_btn or "servicios" in contrato_req_gh_btn)
                            if est_actual_c in ["Aprobado - Pasa a Contratación (Juan Camilo)", "Contratado (Ingresó)"] and not es_prest_gh_btn:
                                if st.button(
                                    f"📧 Enviar / Reenviar Correo de Afiliación a Alejandro ({EMAIL_AFILIACIONES_ZIMBRA})",
                                    key=f"btn_resend_zimbra_gh_{cid}",
                                    use_container_width=True
                                ):
                                    ok_r, err_r = enviar_correo_afiliacion_zimbra(
                                        actor_nombre=user["nombre"],
                                        id_cand=cid,
                                        id_req=req_sel_id,
                                        nom_cand=c_row["NOMBRE_CANDIDATO"],
                                        cedula=c_row["CEDULA"],
                                        telefono=c_row["TELEFONO"],
                                        placa=c_row["PLACA_VEHICULO"],
                                        ciudad=datos_actuales["CIUDAD"],
                                        fecha_ingreso=str(c_row.get("FECHA_INGRESO") or datos_actuales["FECHA_OBJETIVO"]),
                                        exp_dict=exp_row,
                                        docs_dict=docs_up
                                    )
                                    if ok_r:
                                        st.success(f"✅ Correo de afiliación y dotación enviado a {EMAIL_AFILIACIONES_ZIMBRA}.")
                                    else:
                                        st.error(f"❌ No se pudo enviar el correo a Zimbra: {err_r}")

                            st.divider()
                            render_cargador_documentos_bloque(
                                cid=cid,
                                id_req=req_sel_id,
                                nom_cand=c_row["NOMBRE_CANDIDATO"],
                                cedula_cand=str(c_row["CEDULA"]),
                                docs_catalogo=docs_req_cand,
                                docs_up=docs_up,
                                key_prefix="gh",
                                preview_cand_key=f"gh_{cid}",
                                titulo_seccion="📎 Carga en Bloque de Documentos a Google Drive (Gestión Humana):",
                                opcionales_keys=DOCS_OPCIONALES_KEYS,
                                mantener_exp_abierto=True,
                                extras_catalogo=DOCS_REQUISITOS_GH
                            )
            else:
                st.info("Aún no hay candidatos postulados para esta vacante. Registra el primero abajo:")

            with st.expander("➕ Registrar Nuevo Candidato", expanded=True):
                with st.form("form_nuevo_cand", clear_on_submit=True):
                    cc1, cc2, cc3 = st.columns(3)
                    nom_cand = cc1.text_input("Nombre Completo *").strip().upper()
                    ced_cand = cc2.text_input("Cédula *").strip()
                    tel_cand = cc3.text_input("Teléfono / WhatsApp").strip()
                    
                    cc4, cc5, cc6 = st.columns(3)
                    placa_cand = cc4.text_input("Placa Vehículo").strip().upper()
                    est_cand = cc5.selectbox("Estado Inicial", [
                        "En filtro / Entrevista GH",
                        "Enviado a Jefe de Zona",
                        "En prueba operativa / Cliente",
                        "Validando documentos / Vehículo",
                        "Aprobado - Pasa a Contratación (Juan Camilo)"
                    ])
                    fec_ing = cc6.date_input("Fecha estimada ingreso", value=date.today())
                    notas_c = st.text_input("Notas rápidas (Ej: Enviado a jefe de zona, papeles completos)")
                    
                    if st.form_submit_button("💾 Guardar Candidato", type="primary", use_container_width=True):
                        if not nom_cand or not ced_cand:
                            st.error("El nombre y la cédula del candidato son obligatorios.")
                        else:
                            try:
                                id_c = generar_nuevo_id(df_cand, "CAN", "ID_CAND")
                                pasar_cont = (est_cand == "Aprobado - Pasa a Contratación (Juan Camilo)")
                                
                                enviar_post_apps_script({
                                    "action": "add_candidato",
                                    "actor": user["nombre"],
                                    "id_req": req_sel_id,
                                    "pasar_req_a_contratacion": pasar_cont,
                                    "row": [
                                        id_c, req_sel_id, date.today().strftime("%Y-%m-%d"),
                                        nom_cand, ced_cand, tel_cand, placa_cand,
                                        est_cand, fec_ing.strftime("%Y-%m-%d"), user["nombre"], notas_c, ""
                                    ]
                                }, f"⏳ Guardando candidato {nom_cand}...")
                                enviar_post_apps_script({
                                    "action": "update_requerimiento",
                                    "actor": user["nombre"],
                                    "id_req": req_sel_id,
                                    "analista_gh": user["nombre"],
                                    "estado": "Contratación" if pasar_cont else datos_actuales["ESTADO"],
                                    "observaciones": str(datos_actuales["OBSERVACIONES"]),
                                    "ultima_actualizacion": datetime.now().strftime("%Y-%m-%d %H:%M")
                                }, "⏳ Sincronizando estado de la vacante...")
                                contrato_req_new = str(datos_actuales.get("CONTRATO", "") or "").strip().lower()
                                es_prest_req_new = ("prestación" in contrato_req_new or "prestacion" in contrato_req_new or "servicios" in contrato_req_new)
                                if pasar_cont and not es_prest_req_new:
                                    ok_mn, err_mn = enviar_correo_afiliacion_zimbra(
                                        actor_nombre=user["nombre"],
                                        id_cand=id_c,
                                        id_req=req_sel_id,
                                        nom_cand=nom_cand,
                                        cedula=ced_cand,
                                        telefono=tel_cand,
                                        placa=placa_cand,
                                        ciudad=datos_actuales["CIUDAD"],
                                        fecha_ingreso=fec_ing.strftime("%Y-%m-%d"),
                                        exp_dict={},
                                        docs_dict={}
                                    )
                                    if ok_mn:
                                        st.toast(f"📧 Correo de solicitud enviado a {EMAIL_AFILIACIONES_ZIMBRA} (Zimbra).", icon="✉️")
                                    else:
                                        st.warning(f"⚠️ Candidato creado y enviado a Contratación/Afiliaciones, pero el correo a Zimbra no pudo enviarse: {err_mn}")
                                limpiar_cache()
                                st.success(f"✅ Candidato {nom_cand} registrado.")
                                time.sleep(1)
                                st.rerun()
                            except Exception as e:
                                st.error(f"Error registrando candidato: {e}")

def render_tab_contratacion():
    st.subheader("✍️ Gestión de Contratación y Documentación (Juan Camilo Berrío)")
    st.caption("Control de firmas de contrato, actas de dotación (Prestación de Servicios) y anulación documental.")

    if df_cand.empty:
        st.info("No hay candidatos en proceso de contratación.")
        return

    df_cand_req = df_cand.merge(
        df_req_global[["ID_REQ", "CIUDAD", "CLIENTE", "CARGO", "VEHICULO", "CONTRATO", "SOLICITANTE", "ESTADO"]],
        on="ID_REQ",
        how="left"
    )

    # 1. ALERTA DOCUMENTAL: Desistidos, Vacante Cancelada o Cerrada manualmente con candidato en firma
    mask_alerta = (
        df_cand_req["ESTADO_CANDIDATO"].isin([
            "Desistido (Reportado por Jefe de Zona)",
            "Desistido Post-Firma (Reportado por Jefe de Zona)",
            "Vacante Cancelada - Pendiente Anular Carpeta"
        ]) |
        (
            (df_cand_req["ESTADO_CANDIDATO"] == "Aprobado - Pasa a Contratación (Juan Camilo)") &
            (df_cand_req["ESTADO"].isin(["Cancelada", "Cerrada"]))
        )
    )
    desistidos_pendientes = df_cand_req[mask_alerta].copy()

    if not desistidos_pendientes.empty:
        st.error(f"🚨 **ATENCIÓN DOCUMENTAL:** Hay **{len(desistidos_pendientes)} candidato(s)** por desistimiento o vacante cerrada/cancelada. Por favor anula/archiva su carpeta de contrato y confirma abajo:")
        st.dataframe(
            desistidos_pendientes[[
                "ID_CAND", "ID_REQ", "NOMBRE_CANDIDATO", "CEDULA",
                "CIUDAD", "CLIENTE", "SOLICITANTE", "ESTADO", "NOTAS_SEGUIMIENTO"
            ]],
            use_container_width=True,
            hide_index=True,
            column_config={"ESTADO": st.column_config.TextColumn("Estado Vacante")}
        )

        c_des1, c_des2 = st.columns([2.2, 1])
        cand_anular = c_des1.selectbox(
            "Seleccione candidato para confirmar anulación/archivo de carpeta:",
            options=desistidos_pendientes["ID_CAND"].tolist(),
            format_func=lambda x: f"{x} - {desistidos_pendientes.loc[desistidos_pendientes['ID_CAND']==x, 'NOMBRE_CANDIDATO'].values[0]} ({desistidos_pendientes.loc[desistidos_pendientes['ID_CAND']==x, 'CLIENTE'].values[0]} - {desistidos_pendientes.loc[desistidos_pendientes['ID_CAND']==x, 'ESTADO'].values[0]})",
            key="sel_cand_anular"
        )
        c_des2.write("")
        c_des2.write("")
        if c_des2.button("📁 Confirmar Carpeta Anulada / Archivada", use_container_width=True, key="btn_cand_anular"):
            try:
                id_req_des = desistidos_pendientes.loc[desistidos_pendientes["ID_CAND"] == cand_anular, "ID_REQ"].values[0]
                enviar_post_apps_script({
                    "action": "update_candidato_estado",
                    "actor": user["nombre"],
                    "id_cand": cand_anular,
                    "id_req": id_req_des,
                    "estado_candidato": "Desistido - Documentos Anulados (Camilo)",
                    "nota_extra": f"Carpeta anulada/archivada por {user['nombre']} el {date.today()}"
                }, "⏳ Registrando anulación documental...")
                limpiar_cache()
                st.success("✅ Anulación documental registrada en la traza.")
                time.sleep(1.2)
                st.rerun()
            except Exception as e:
                st.error(f"Error registrando anulación: {e}")
        st.divider()

    # 2. PERSONAL LISTO PARA FIRMA O ACTA DE ENTREGA (Excluye vacantes ya canceladas o cerradas)
    st.markdown("#### 📋 Personal Listo para Firma de Contrato / Acta de Entrega")
    en_proceso_firma = df_cand_req[
        (df_cand_req["ESTADO_CANDIDATO"] == "Aprobado - Pasa a Contratación (Juan Camilo)") &
        (~df_cand_req["ESTADO"].isin(["Cancelada", "Cerrada"]))
    ].copy()
    
    if en_proceso_firma.empty:
        st.success("🎉 ¡Al día! No hay candidatos pendientes por firma o acta de entrega en este momento.")
    else:
        st.dataframe(
            en_proceso_firma[[
                "ID_CAND", "ID_REQ", "NOMBRE_CANDIDATO", "CEDULA", "TELEFONO",
                "CIUDAD", "CLIENTE", "CARGO", "VEHICULO", "CONTRATO", "SOLICITANTE", "FECHA_INGRESO"
            ]],
            use_container_width=True,
            hide_index=True
        )
        
        st.markdown("#### Gestionar Candidato Seleccionado")
        cand_firmar = st.selectbox(
            "Seleccione el candidato a gestionar:",
            options=en_proceso_firma["ID_CAND"].tolist(),
            format_func=lambda x: f"{x} - {en_proceso_firma.loc[en_proceso_firma['ID_CAND']==x, 'NOMBRE_CANDIDATO'].values[0]} ({en_proceso_firma.loc[en_proceso_firma['ID_CAND']==x, 'CLIENTE'].values[0]} · {en_proceso_firma.loc[en_proceso_firma['ID_CAND']==x, 'CONTRATO'].values[0]})",
            key="sel_cand_firmar"
        )

        fila_cand_sel = en_proceso_firma[en_proceso_firma["ID_CAND"] == cand_firmar].iloc[0]
        contrato_sel = str(fila_cand_sel.get("CONTRATO", "")).strip().lower()
        es_prestacion = ("prestación" in contrato_sel or "prestacion" in contrato_sel or "servicios" in contrato_sel)

        exp_c = df_exp[df_exp["ID_CAND"] == cand_firmar].iloc[0].to_dict() if (not df_exp.empty and cand_firmar in df_exp["ID_CAND"].values) else {}
        try:
            docs_c = json.loads(exp_c.get("DOCS_JSON", "{}") or "{}")
        except Exception:
            docs_c = {}

        docs_req_jc = obtener_docs_requeridos(fila_cand_sel.get("CARGO", ""), fila_cand_sel.get("VEHICULO", ""))
        docs_oblig_jc = [d for d in docs_req_jc if d[0] not in DOCS_OPCIONALES_KEYS]
        cargados_jc = [d for d in docs_req_jc if d[0] in docs_c]
        faltantes_jc = [d[1] for d in docs_oblig_jc if d[0] not in docs_c]

        # A. EXPEDIENTE DIGITAL Y VISOR PRIVADO DE DOCUMENTOS
        with st.expander(f"📂 Expediente Digital y Visor de Documentos ({len(cargados_jc)}/{len(docs_req_jc)} en Drive)", expanded=True):
            if faltantes_jc:
                st.warning(f"⚠️ **Faltan {len(faltantes_jc)} documento(s) obligatorio(s) por subir:** " + ", ".join(faltantes_jc))
            c_info, c_docs = st.columns([1.15, 1.35], gap="large")
            with c_info:
                st.markdown(f"""
                **Nombre:** {fila_cand_sel['NOMBRE_CANDIDATO']} | **CC:** {fila_cand_sel['CEDULA'] or 'N/R'}  
                **Celular:** {fila_cand_sel['TELEFONO'] or 'N/R'} | **Correo:** {exp_c.get('CORREO') or 'N/R'}  
                **Dirección:** {exp_c.get('DIRECCION') or 'N/R'} ({exp_c.get('BARRIO') or 'Sin barrio'})  
                **Ciudad / Cliente:** {fila_cand_sel['CIUDAD']} — {fila_cand_sel['CLIENTE']}  
                **Placa:** {fila_cand_sel['PLACA_VEHICULO'] or 'N/A'} | **Rodamiento:** {exp_c.get('RODAMIENTO') or 'N/R'}  
                **Tallas:** Camisa `{exp_c.get('TALLA_CAMISA') or '-'}` · Pantalón `{exp_c.get('TALLA_PANTALON') or '-'}` · Botas `{exp_c.get('TALLA_BOTAS') or '-'}` *(Alt: {exp_c.get('ALTURA') or '-'}, Peso: {exp_c.get('PESO') or '-'})*  
                **Emergencia 1:** {exp_c.get('CONTACTO_EMERG_1') or 'N/R'}  
                **Emergencia 2:** {exp_c.get('CONTACTO_EMERG_2') or 'N/R'}
                """)
                if not es_prestacion:
                    if st.button(
                        f"📧 Enviar / Reenviar Correo de Afiliación a Alejandro ({EMAIL_AFILIACIONES_ZIMBRA})",
                        key=f"btn_resend_zimbra_jc_{cand_firmar}",
                        use_container_width=True
                    ):
                        ok_jc_m, err_jc_m = enviar_correo_afiliacion_zimbra(
                            actor_nombre=user["nombre"],
                            id_cand=cand_firmar,
                            id_req=fila_cand_sel["ID_REQ"],
                            nom_cand=fila_cand_sel["NOMBRE_CANDIDATO"],
                            cedula=fila_cand_sel["CEDULA"],
                            telefono=fila_cand_sel["TELEFONO"],
                            placa=fila_cand_sel["PLACA_VEHICULO"],
                            ciudad=fila_cand_sel["CIUDAD"],
                            fecha_ingreso=fila_cand_sel["FECHA_INGRESO"],
                            exp_dict=exp_c,
                            docs_dict=docs_c
                        )
                        if ok_jc_m:
                            st.success(f"✅ Correo de solicitud enviado a {EMAIL_AFILIACIONES_ZIMBRA}.")
                        else:
                            st.error(f"❌ No se pudo enviar el correo a Zimbra: {err_jc_m}")
            with c_docs:
                docs_gh_presentes = [d for d in DOCS_REQUISITOS_GH if d[0] in docs_c]
                docs_af_presentes = [d for d in DOCS_AFILIACIONES_ALEJO if d[0] in docs_c]
                if not docs_gh_presentes and not docs_af_presentes:
                    st.info("Gestión Humana aún no ha subido documentos a Drive para este candidato.")
                else:
                    for dk, dlabel in docs_gh_presentes:
                        dinfo = docs_c[dk]
                        r_d1, r_d2 = st.columns([2.2, 1])
                        r_d1.markdown(f"✅ **{dlabel}**")
                        if r_d2.button("👁️ Ver", key=f"ver_{cand_firmar}_{dk}", use_container_width=True):
                            with st.spinner("⏳ Cargando documento privado desde Drive..."):
                                fbytes, fmime, fname = descargar_archivo_privado_drive(dinfo["file_id"])
                                st.session_state.doc_preview = {"cand": cand_firmar, "label": dlabel, "bytes": fbytes, "mime": fmime, "name": fname}
                    if docs_af_presentes:
                        st.markdown("**🏥 Soportes de Afiliación y Carnet ARL (Afiliaciones):**")
                        for dk_af, dlabel_af in docs_af_presentes:
                            dinfo_af = docs_c[dk_af]
                            r_a1, r_a2 = st.columns([2.2, 1])
                            r_a1.markdown(f"🏥 **{dlabel_af}**")
                            if r_a2.button("👁️ Ver", key=f"ver_af_{cand_firmar}_{dk_af}", use_container_width=True):
                                with st.spinner("⏳ Cargando soporte de afiliación desde Drive..."):
                                    fbytes, fmime, fname = descargar_archivo_privado_drive(dinfo_af["file_id"])
                                    st.session_state.doc_preview = {"cand": cand_firmar, "label": dlabel_af, "bytes": fbytes, "mime": fmime, "name": fname}

            if st.session_state.doc_preview and st.session_state.doc_preview.get("cand") == cand_firmar:
                dp = st.session_state.doc_preview
                st.divider()
                p_c1, p_c2 = st.columns([3, 1])
                p_c1.markdown(f"**🔎 Vista previa: {dp['label']}** (`{dp['name']}`)")
                if p_c2.button("✖️ Cerrar", key=f"cls_jc_{cand_firmar}", use_container_width=True):
                    st.session_state.doc_preview = None
                    st.rerun()
                mostrar_vista_previa_documento(dp)
                st.download_button("⬇️ Descargar este archivo", data=dp["bytes"], file_name=dp["name"], mime=dp["mime"], key=f"dl_prev_{cand_firmar}")

        # A2. CORRECCIÓN DE DATOS DEL CANDIDATO Y FICHA DE INGRESO (CONTRATACIÓN)
        with st.expander("✏️ Corregir Datos del Candidato / Ficha de Ingreso (si hubo error de digitación en GH)", expanded=False):
            st.caption("Cualquier corrección que guardes aquí se actualiza en Google Sheets y se refleja de inmediato en el Kit de Contratación.")
            with st.form(f"form_edit_jc_{cand_firmar}"):
                st.markdown("**Datos principales del candidato:**")
                jc_e1, jc_e2, jc_e3, jc_e4 = st.columns(4)
                ed_nom = jc_e1.text_input("Nombre Completo *", value=str(fila_cand_sel.get("NOMBRE_CANDIDATO", "") or "")).strip().upper()
                ed_ced = jc_e2.text_input("Cédula *", value=str(fila_cand_sel.get("CEDULA", "") or "")).strip()
                ed_tel = jc_e3.text_input("Teléfono / WhatsApp", value=str(fila_cand_sel.get("TELEFONO", "") or "")).strip()
                ed_pla = jc_e4.text_input("Placa Vehículo", value=str(fila_cand_sel.get("PLACA_VEHICULO", "") or "")).strip().upper()

                st.markdown("**Datos complementarios y tallas (Ficha de Ingreso):**")
                jc_f1, jc_f2, jc_f3 = st.columns(3)
                ed_cor = jc_f1.text_input("Correo electrónico", value=str(exp_c.get("CORREO", "") or "")).strip()
                ed_dir = jc_f2.text_input("Dirección", value=str(exp_c.get("DIRECCION", "") or "")).strip()
                ed_bar = jc_f3.text_input("Barrio", value=str(exp_c.get("BARRIO", "") or "")).strip()

                jc_f4, jc_f5, jc_f6 = st.columns(3)
                ed_rod = jc_f4.text_input("Rodamiento", value=str(exp_c.get("RODAMIENTO", "") or "")).strip()
                ed_alt = jc_f5.text_input("Altura", value=str(exp_c.get("ALTURA", "") or "")).strip()
                ed_pes = jc_f6.text_input("Peso", value=str(exp_c.get("PESO", "") or "")).strip()

                jc_t1, jc_t2, jc_t3 = st.columns(3)
                ed_cam = jc_t1.text_input("Talla Camisa", value=str(exp_c.get("TALLA_CAMISA", "") or "")).strip().upper()
                ed_pan = jc_t2.text_input("Talla Pantalón", value=str(exp_c.get("TALLA_PANTALON", "") or "")).strip()
                ed_bot = jc_t3.text_input("Talla Botas", value=str(exp_c.get("TALLA_BOTAS", "") or "")).strip()

                jc_c1, jc_c2 = st.columns(2)
                ed_em1 = jc_c1.text_input("Contacto Emergencia 1", value=str(exp_c.get("CONTACTO_EMERG_1", "") or "")).strip()
                ed_em2 = jc_c2.text_input("Contacto Emergencia 2", value=str(exp_c.get("CONTACTO_EMERG_2", "") or "")).strip()

                if st.form_submit_button("💾 Guardar Correcciones del Candidato", type="primary", use_container_width=True):
                    if not ed_nom or not ed_ced:
                        st.error("El Nombre Completo y la Cédula son obligatorios.")
                    else:
                        try:
                            enviar_post_apps_script({
                                "action": "update_candidato_datos",
                                "actor": user["nombre"],
                                "id_cand": cand_firmar,
                                "id_req": str(fila_cand_sel.get("ID_REQ", "")),
                                "nombre_candidato": ed_nom,
                                "cedula": ed_ced,
                                "telefono": ed_tel,
                                "placa_vehiculo": ed_pla
                            }, "⏳ Actualizando datos principales del candidato...")

                            enviar_post_apps_script({
                                "action": "save_expediente",
                                "actor": user["nombre"],
                                "id_cand": cand_firmar,
                                "id_req": str(fila_cand_sel.get("ID_REQ", "")),
                                "nombre_cand": ed_nom,
                                "correo": ed_cor,
                                "direccion": ed_dir,
                                "barrio": ed_bar,
                                "rodamiento": ed_rod,
                                "altura": ed_alt,
                                "peso": ed_pes,
                                "talla_camisa": ed_cam,
                                "talla_pantalon": ed_pan,
                                "talla_botas": ed_bot,
                                "contacto_emerg_1": ed_em1,
                                "contacto_emerg_2": ed_em2
                            }, "⏳ Guardando ficha de ingreso corregida...")

                            st.session_state.kit_zip_ready = None
                            limpiar_cache()
                            st.toast(f"✅ Datos de {ed_nom} actualizados correctamente.", icon="✏️")
                            st.rerun()
                        except Exception as e_ed:
                            st.error(f"Error guardando correcciones: {e_ed}")

        # B. GENERADOR AUTOMÁTICO DEL KIT DE CONTRATACIÓN (.ZIP)
        with st.expander("📦 Generar Kit de Contratación Automático (Word diligenciados + PDFs)", expanded=False):
            pl_sugerida = sugerir_plantilla_contrato(fila_cand_sel.get("CARGO", ""), fila_cand_sel.get("VEHICULO", ""))
            pl_keys = list(PLANTILLAS_CONTRATO_MAP.keys())
            contrato_pl_sel = st.selectbox(
                "📄 Plantilla de Contrato a generar (preseleccionada según el cargo):",
                options=pl_keys,
                index=pl_keys.index(pl_sugerida) if pl_sugerida in pl_keys else 0,
                format_func=lambda k: PLANTILLAS_CONTRATO_MAP[k],
                key=f"pl_cont_{cand_firmar}"
            )
            g1, g2, g3, g4 = st.columns(4)
            f_ing_dt = pd.to_datetime(fila_cand_sel.get("FECHA_INGRESO"), errors="coerce")
            g_fing = g1.date_input("Fecha de Ingreso (Contrato)", value=f_ing_dt.date() if not pd.isna(f_ing_dt) else date.today(), key=f"g_fi_{cand_firmar}")
            g_sal = g2.text_input("Salario Mensual", value="$ 1.750.905", key=f"g_sal_{cand_firmar}")
            g_aux = g3.text_input("Auxilio de Transporte", value="$ 249.095", key=f"g_aux_{cand_firmar}")
            g_des = g4.selectbox("Día Descanso (Otrosí)", ["LUNES", "MARTES", "MIÉRCOLES", "JUEVES", "VIERNES", "SÁBADO", "DOMINGO"], index=1, key=f"g_des_{cand_firmar}")

            st.caption("Datos de Tarjeta de Propiedad (para el Contrato de Obra o Labor):")
            v1, v2, v3, v4 = st.columns(4)
            v_tipo = v1.text_input("Tipo Vehículo", value="MOTOCICLETA", key=f"v_t_{cand_firmar}")
            v_mod = v2.text_input("Modelo", value="", key=f"v_m_{cand_firmar}")
            v_pla = v3.text_input("Placa", value=str(fila_cand_sel.get("PLACA_VEHICULO", "")), key=f"v_p_{cand_firmar}")
            v_mar = v4.text_input("Marca - Línea", value="", key=f"v_ml_{cand_firmar}")
            v5, v6, v7, v8 = st.columns(4)
            v_col = v5.text_input("Color", value="", key=f"v_c_{cand_firmar}")
            v_cil = v6.text_input("Cilindraje", value="", key=f"v_ci_{cand_firmar}")
            v_cha = v7.text_input("Chasis", value="", key=f"v_ch_{cand_firmar}")
            v_mot = v8.text_input("Motor", value="", key=f"v_mo_{cand_firmar}")
            v9, v10 = st.columns(2)
            v_lic = v9.text_input("No. Licencia", value=str(fila_cand_sel.get("CEDULA", "")), key=f"v_l_{cand_firmar}")
            v_pro = v10.text_input("Propietario", value=str(fila_cand_sel.get("NOMBRE_CANDIDATO", "")), key=f"v_pr_{cand_firmar}")

            dia_s = f"{g_fing.day:02d}"
            mes_s = MESES_ES[g_fing.month]
            anio_s = str(g_fing.year)
            reemp = {
                "{{NOMBRE}}": str(fila_cand_sel["NOMBRE_CANDIDATO"]).strip().upper(),
                "{{CEDULA}}": str(fila_cand_sel["CEDULA"]).strip(),
                "{{DIRECCION}}": f"{exp_c.get('DIRECCION', '')} {exp_c.get('BARRIO', '')}".strip() or "N/R",
                "{{SALARIO}}": g_sal, "{{AUX_TRANSPORTE}}": g_aux, "{{CARGO}}": str(fila_cand_sel["CARGO"]).upper(),
                "{{CIUDAD}}": str(fila_cand_sel["CIUDAD"]).title(), "{{CIUDAD_MAYUS}}": str(fila_cand_sel["CIUDAD"]).upper(),
                "{{CLIENTE}}": str(fila_cand_sel.get("CLIENTE", "")).upper(),
                "{{DIA}}": dia_s, "{{MES}}": mes_s, "{{MES_MAYUS}}": mes_s.upper(), "{{ANIO}}": anio_s,
                "{{FECHA_INGRESO_LARGA}}": f"{dia_s} de {mes_s} del {anio_s}",
                "{{FECHA_INGRESO_MAYUS}}": f"{dia_s} DE {mes_s.upper()} DE {anio_s}",
                "{{FECHA_ENTREGA_LARGA}}": f"{date.today().day:02d} de {MESES_ES[date.today().month]} del {date.today().year}",
                "{{DIA_DESCANSO}}": g_des,
                "{{TALLA_CAMISA}}": str(exp_c.get("TALLA_CAMISA", "L") or "L"),
                "{{TALLA_PANTALON}}": str(exp_c.get("TALLA_PANTALON", "32") or "32"),
                "{{TALLA_BOTAS}}": str(exp_c.get("TALLA_BOTAS", "40") or "40"),
                "{{TIPO_VEHICULO}}": v_tipo.upper(), "{{MODELO}}": v_mod.upper(), "{{PLACA}}": v_pla.upper(),
                "{{MARCA_LINEA}}": v_mar.upper(), "{{COLOR}}": v_col.upper(), "{{CILINDRAJE}}": v_cil.upper(),
                "{{CHASIS}}": v_cha.upper(), "{{MOTOR}}": v_mot.upper(), "{{LICENCIA}}": v_lic.upper(), "{{PROPIETARIO}}": v_pro.upper()
            }

            incluir_gh = False
            if docs_c:
                incluir_gh = st.checkbox(
                    f"📎 Incluir también los {len(docs_c)} documento(s) cargados por Gestión Humana en la misma carpeta (.ZIP)",
                    value=True,
                    key=f"inc_gh_{cand_firmar}"
                )

            nombre_base_cand = fila_cand_sel['NOMBRE_CANDIDATO'].replace(' ', '_')
            if incluir_gh and docs_c:
                if st.button("⚙️ Preparar Carpeta Completa (Kit + Documentos GH)", type="primary", use_container_width=True, key=f"prep_zip_{cand_firmar}"):
                    docs_descargados = []
                    docs_afil_desc = []
                    errores_dl = []
                    with st.spinner(f"⏳ Empacando Kit y descargando {len(docs_c)} documento(s) desde Drive..."):
                        for dk, dlabel in DOCS_REQUISITOS_GH:
                            if dk in docs_c:
                                dinfo = docs_c[dk]
                                try:
                                    fb, _, fn_orig = descargar_archivo_privado_drive(dinfo["file_id"])
                                    docs_descargados.append((fn_orig, fb))
                                except Exception as e_dl:
                                    errores_dl.append(f"{dlabel}: {e_dl}")
                        for dk_a, dlabel_a in DOCS_AFILIACIONES_ALEJO:
                            if dk_a in docs_c:
                                dinfo_a = docs_c[dk_a]
                                try:
                                    fb_a, _, fn_orig_a = descargar_archivo_privado_drive(dinfo_a["file_id"])
                                    docs_afil_desc.append((fn_orig_a, fb_a))
                                except Exception as e_dla:
                                    errores_dl.append(f"{dlabel_a}: {e_dla}")
                        zip_bytes_full = generar_kit_contratacion_zip(
                            reemp,
                            solo_dotacion=es_prestacion,
                            contrato_filename=contrato_pl_sel,
                            docs_gh_descargados=docs_descargados,
                            docs_afil_descargados=docs_afil_desc
                        )
                        st.session_state.kit_zip_ready = {
                            "cand": cand_firmar,
                            "bytes": zip_bytes_full,
                            "name": f"EXPEDIENTE_COMPLETO_{nombre_base_cand}.zip",
                            "count_gh": len(docs_descargados),
                            "errores": errores_dl
                        }

                if st.session_state.kit_zip_ready and st.session_state.kit_zip_ready.get("cand") == cand_firmar:
                    kz = st.session_state.kit_zip_ready
                    if kz.get("errores"):
                        st.warning("⚠️ Algunos archivos de Drive no se pudieron adjuntar: " + "; ".join(kz["errores"]))
                    st.success(f"✅ Carpeta lista con el Kit de Contratación + {kz['count_gh']} documento(s) de Gestión Humana.")
                    st.download_button(
                        label="⬇️ Descargar Carpeta Completa (.ZIP)",
                        data=kz["bytes"],
                        file_name=kz["name"],
                        mime="application/zip",
                        type="primary",
                        use_container_width=True,
                        key=f"dl_full_zip_{cand_firmar}"
                    )
            else:
                zip_bytes = generar_kit_contratacion_zip(reemp, solo_dotacion=es_prestacion, contrato_filename=contrato_pl_sel)
                nombre_zip = f"KIT_{'DOTACION' if es_prestacion else 'CONTRATACION'}_{nombre_base_cand}.zip"
                st.download_button(
                    label="📦 Descargar Acta de Dotación (.ZIP)" if es_prestacion else "📦 Descargar Kit Completo de Contratación (14 Docs .ZIP)",
                    data=zip_bytes,
                    file_name=nombre_zip,
                    mime="application/zip",
                    type="primary",
                    use_container_width=True
                )

        if es_prestacion:
            st.info("📦 **Contrato por Prestación de Servicios:** La fecha de ingreso la coordina directamente el Jefe de Zona. Solo confirma el envío del acta de entrega de dotación.")
            if st.button("📦 Enviar Acta de Entrega", type="primary", key="btn_acta_entrega"):
                try:
                    id_req_asociado = fila_cand_sel["ID_REQ"]
                    cant_pedida = int(df_req_global.loc[df_req_global["ID_REQ"] == id_req_asociado, "CANTIDAD"].values[0])
                    ya_contratados = len(df_cand[(df_cand["ID_REQ"] == id_req_asociado) & (df_cand["ESTADO_CANDIDATO"] == "Contratado (Ingresó)")])
                    cerrar_automatico = ((ya_contratados + 1) >= cant_pedida)

                    enviar_post_apps_script({
                        "action": "update_candidato_estado",
                        "actor": user["nombre"],
                        "id_cand": cand_firmar,
                        "id_req": id_req_asociado,
                        "estado_candidato": "Contratado (Ingresó)",
                        "fecha_ingreso": "",
                        "nota_extra": f"Acta de entrega de dotación enviada por {user['nombre']} el {date.today()} (Prestación de Servicios)",
                        "pasar_req_a_contratacion": False,
                        "reactivar_req": False,
                        "cerrar_req": cerrar_automatico
                    }, "⏳ Registrando envío de acta de entrega...")

                    limpiar_cache()
                    st.success(f"✅ Acta de entrega registrada para {fila_cand_sel['NOMBRE_CANDIDATO']}.")
                    time.sleep(1.5)
                    st.rerun()
                except Exception as e:
                    st.error(f"Error registrando acta de entrega: {e}")
        else:
            col_f_b, col_f_c = st.columns(2)
            fecha_real_ing = col_f_b.date_input("Fecha real de ingreso", value=date.today(), key="fec_real_ing")
            accion_firma = col_f_c.selectbox("Resultado", ["Contratado (Ingresó)", "Desistido - Documentos Anulados (Camilo)", "Desiste / No contesta"], key="acc_firma")
            
            if st.button("✅ Confirmar Estado de Contratación", type="primary", key="btn_conf_firma"):
                try:
                    id_req_asociado = fila_cand_sel["ID_REQ"]
                    cant_pedida = int(df_req_global.loc[df_req_global["ID_REQ"] == id_req_asociado, "CANTIDAD"].values[0])
                    ya_contratados = len(df_cand[(df_cand["ID_REQ"] == id_req_asociado) & (df_cand["ESTADO_CANDIDATO"] == "Contratado (Ingresó)")])
                    cerrar_automatico = (accion_firma == "Contratado (Ingresó)" and (ya_contratados + 1) >= cant_pedida)
                    reactivar_vacante = (accion_firma != "Contratado (Ingresó)")
                    
                    enviar_post_apps_script({
                        "action": "update_candidato_estado",
                        "actor": user["nombre"],
                        "id_cand": cand_firmar,
                        "id_req": id_req_asociado,
                        "estado_candidato": accion_firma,
                        "fecha_ingreso": fecha_real_ing.strftime("%Y-%m-%d"),
                        "pasar_req_a_contratacion": False,
                        "reactivar_req": reactivar_vacante,
                        "cerrar_req": cerrar_automatico
                    }, "⏳ Confirmando estado de contratación...")
                    
                    if cerrar_automatico:
                        st.toast(f"¡Todos los cupos de {id_req_asociado} fueron cubiertos! Solicitud marcada como CERRADA.")
                    elif accion_firma == "Contratado (Ingresó)":
                        st.toast("Trabajador contratado. Ya aparece en la bandeja de Afiliaciones (Alejandro Ordóñez).")
                        
                    limpiar_cache()
                    st.success("✅ Estado actualizado correctamente.")
                    time.sleep(1.5)
                    st.rerun()
                except Exception as e:
                    st.error(f"Error confirmando contratación: {e}")

    st.divider()
    traza_camilo = df_cand_req[
        df_cand_req["ESTADO_CANDIDATO"].isin([
            "Contratado (Ingresó)",
            "Desistido - Documentos Anulados (Camilo)",
            "Desistido (Reportado por Jefe de Zona)",
            "Desistido Post-Firma (Reportado por Jefe de Zona)",
            "Vacante Cancelada - Pendiente Anular Carpeta"
        ])
    ].copy()

    if not traza_camilo.empty:
        with st.expander(f"🗂️ Traza Histórica de Contratación y Desistimientos ({len(traza_camilo)} registros)", expanded=False):
            st.dataframe(
                traza_camilo[[
                    "ID_CAND", "ID_REQ", "NOMBRE_CANDIDATO", "CEDULA",
                    "CIUDAD", "CLIENTE", "ESTADO_CANDIDATO", "FECHA_INGRESO", "NOTAS_SEGUIMIENTO"
                ]].iloc[::-1],
                use_container_width=True,
                hide_index=True
            )

def render_panel_soportes_afiliacion(cid, id_req, nom_cand, cedula_cand, tel_cand="", placa_cand="", key_prefix="af_pend"):
    """Muestra Ficha/Dotación, Cédula (GH) y gestor de carga/vista previa de Soportes de Afiliación y Carnet de ARL."""
    if not str(cid or "").strip():
        st.info("Este registro histórico no está vinculado a un expediente de candidato (ID_CAND vacío).")
        return

    exp_af = df_exp[df_exp["ID_CAND"] == cid].iloc[0].to_dict() if (not df_exp.empty and cid in df_exp["ID_CAND"].values) else {}
    try:
        docs_af = json.loads(exp_af.get("DOCS_JSON", "{}") or "{}")
    except Exception:
        docs_af = {}
    if cid in st.session_state.docs_local_cache:
        docs_af.update(st.session_state.docs_local_cache[cid])

    cargados_af = [d for d in DOCS_AFILIACIONES_ALEJO if d[0] in docs_af]
    tiene_carnet = ("carnet_arl" in docs_af)
    badge_arl = "✅ Carnet ARL cargado" if tiene_carnet else "⏳ Pendiente Carnet ARL"

    with st.expander(
        f"📎 Soportes de Afiliación, Carnet de ARL y Ficha del Colaborador ({len(cargados_af)} soporte(s) · {badge_arl})",
        expanded=(key_prefix == "af_pend")
    ):
        # 1. Resumen de Ficha de Ingreso / Dotación + acceso rápido a la Cédula cargada por GH
        dir_af = " - ".join([p for p in [str(exp_af.get("DIRECCION", "") or "").strip(), str(exp_af.get("BARRIO", "") or "").strip()] if p]) or "N/R"
        emerg_af = " / ".join([p for p in [str(exp_af.get("CONTACTO_EMERG_1", "") or "").strip(), str(exp_af.get("CONTACTO_EMERG_2", "") or "").strip()] if p]) or "N/R"
        f_col1, f_col2 = st.columns([2.2, 1.0])
        f_col1.markdown(
            f"**📞 Celular:** `{tel_cand or 'N/R'}` &nbsp;|&nbsp; **✉️ Correo:** `{exp_af.get('CORREO') or 'N/R'}` &nbsp;|&nbsp; **🏍️ Placa:** `{placa_cand or 'N/A'}`\n\n"
            f"**📍 Dirección:** {dir_af}\n\n"
            f"**👕 Dotación:** Camisa `{exp_af.get('TALLA_CAMISA') or '-'}` · Pantalón `{exp_af.get('TALLA_PANTALON') or '-'}` · Botas `{exp_af.get('TALLA_BOTAS') or '-'}`\n\n"
            f"**🆘 Contacto Emergencia:** {emerg_af}"
        )
        with f_col2:
            if "cedula" in docs_af:
                if st.button("🪪 Ver / Descargar Cédula (GH)", key=f"ver_ced_{key_prefix}_{cid}", use_container_width=True):
                    try:
                        with st.spinner("⏳ Cargando cédula desde Drive..."):
                            fb_c, fm_c, fn_c = descargar_archivo_privado_drive(docs_af["cedula"]["file_id"])
                            st.session_state.doc_preview = {
                                "cand": f"{key_prefix}_{cid}",
                                "label": f"Cédula — {nom_cand}",
                                "bytes": fb_c,
                                "mime": fm_c,
                                "name": fn_c
                            }
                    except Exception as e_ced:
                        st.error(f"No se pudo abrir la cédula: {e_ced}")
            else:
                st.caption("🪪 Cédula: aún no cargada en Drive por GH")

        st.divider()
        render_cargador_documentos_bloque(
            cid=cid,
            id_req=id_req,
            nom_cand=nom_cand,
            cedula_cand=cedula_cand,
            docs_catalogo=DOCS_AFILIACIONES_ALEJO,
            docs_up=docs_af,
            key_prefix=key_prefix,
            preview_cand_key=f"{key_prefix}_{cid}",
            titulo_seccion="☁️ Carga en Bloque de Soportes de Afiliación y Carnet de ARL:",
            opcionales_keys={"soporte_afiliacion_otros"},
            mantener_exp_abierto=False
        )


def render_tab_afiliaciones():
    c_tit, c_btn_adres = st.columns([3.2, 1.3])
    with c_tit:
        st.subheader("🏥 Gestión de Afiliaciones y Seguridad Social (Alejandro Ordóñez)")
        st.caption("Control de EPS, ARL, AFP, Caja de Compensación, soportes/Carnet ARL, digitación en Helisa/Siigo y Traslados.")
    with c_btn_adres:
        st.link_button("🔎 Abrir Portal ADRES (Consultar EPS)", "https://www.adres.gov.co/consulte-su-eps", use_container_width=True)

    sub_af, sub_tr = st.tabs(["📋 Afiliaciones de Ingresos", "🔄 Traslados EPS / AFP"])

    with sub_af:
        # Alerta independiente de retiros por desistimiento (post-firma o si ya se inició afiliación antes de desistir)
        if not df_cand.empty:
            ids_con_afil = set(df_afil["ID_CAND"].dropna().astype(str).str.strip().tolist()) if not df_afil.empty else set()
            cand_post = df_cand[
                (df_cand["ESTADO_CANDIDATO"] == "Desistido Post-Firma (Reportado por Jefe de Zona)") |
                (
                    (df_cand["ESTADO_CANDIDATO"] == "Desistido - Documentos Anulados (Camilo)") &
                    (df_cand["NOTAS_SEGUIMIENTO"].astype(str).str.contains("post-firma", case=False, na=False))
                ) |
                (
                    df_cand["ESTADO_CANDIDATO"].isin([
                        "Desistido (Reportado por Jefe de Zona)",
                        "Vacante Cancelada - Pendiente Anular Carpeta",
                        "Desistido - Documentos Anulados (Camilo)",
                        "Desiste / No contesta"
                    ]) &
                    df_cand["ID_CAND"].astype(str).str.strip().isin(ids_con_afil)
                )
            ].copy()
            if not cand_post.empty:
                cand_post = cand_post.merge(
                    df_req_global[["ID_REQ", "CIUDAD", "CLIENTE", "CARGO", "CONTRATO", "SOLICITANTE"]],
                    on="ID_REQ",
                    how="left"
                )
                mask_p_ret = cand_post["CONTRATO"].astype(str).str.lower().str.contains("prestaci|servicios", na=False)
                cand_post = cand_post[~mask_p_ret].copy()

                if not cand_post.empty:
                    if not df_afil.empty:
                        af_ret_info = df_afil[["ID_CAND", "ID_AFIL", "EPS", "ARL", "AFP", "CAJA", "ESTADO_TRAMITE", "NOVEDADES"]].copy()
                        cand_post = cand_post.merge(af_ret_info, on="ID_CAND", how="left")
                    else:
                        for c_r in ["ID_AFIL", "EPS", "ARL", "AFP", "CAJA", "ESTADO_TRAMITE", "NOVEDADES"]:
                            cand_post[c_r] = ""
                    cand_post = cand_post[cand_post["ESTADO_TRAMITE"].fillna("") != "⬜ Retiro / Desistido OK"].copy()

                if not cand_post.empty:
                    st.error(
                        f"🚨 **ALERTA DE RETIRO POST-FIRMA:** Hay **{len(cand_post)} colaborador(es)** que firmaron contrato pero "
                        "no se presentaron a trabajar o abandonaron. Por favor gestiona su retiro/anulación en Seguridad Social y confirma abajo:"
                    )
                    st.dataframe(
                        cand_post[[
                            "ID_CAND", "ID_REQ", "CEDULA", "NOMBRE_CANDIDATO", "CIUDAD",
                            "FECHA_INGRESO", "SOLICITANTE", "EPS", "NOTAS_SEGUIMIENTO"
                        ]],
                        use_container_width=True,
                        hide_index=True
                    )
                    cr1, cr2 = st.columns([2.2, 1])
                    cand_ret_sel = cr1.selectbox(
                        "Seleccione colaborador para confirmar retiro / anulación atendida:",
                        options=cand_post["ID_CAND"].tolist(),
                        format_func=lambda x: f"{x} - {cand_post.loc[cand_post['ID_CAND']==x, 'NOMBRE_CANDIDATO'].values[0]} (CC: {cand_post.loc[cand_post['ID_CAND']==x, 'CEDULA'].values[0]} · {cand_post.loc[cand_post['ID_CAND']==x, 'CIUDAD'].values[0]})",
                        key="sel_af_ret_post"
                    )
                    cr2.write("")
                    cr2.write("")
                    if cr2.button("✅ Confirmar Retiro Atendido", use_container_width=True, key="btn_af_ret_ok"):
                        try:
                            fr = cand_post[cand_post["ID_CAND"] == cand_ret_sel].iloc[0]
                            nov_prev_r = str(fr.get("NOVEDADES", "")).strip() if pd.notna(fr.get("NOVEDADES")) else ""
                            nov_new_r = f"{nov_prev_r} | Retiro/anulación post-firma atendida por {user['nombre']} el {date.today()}".strip(" |")
                            enviar_post_apps_script({
                                "action": "upsert_afiliacion",
                                "actor": user["nombre"],
                                "id_afil": str(fr.get("ID_AFIL", "")).strip() if pd.notna(fr.get("ID_AFIL")) else "",
                                "id_cand": cand_ret_sel,
                                "id_req": str(fr.get("ID_REQ", "")),
                                "cc": str(fr.get("CEDULA", "")),
                                "fecha_ingreso": str(fr.get("FECHA_INGRESO", "")),
                                "ciudad": str(fr.get("CIUDAD", "")),
                                "nombre": str(fr.get("NOMBRE_CANDIDATO", "")),
                                "eps": str(fr.get("EPS", "")).strip() if pd.notna(fr.get("EPS")) else "",
                                "arl": str(fr.get("ARL", "")).strip() if pd.notna(fr.get("ARL")) else "",
                                "afp": str(fr.get("AFP", "")).strip() if pd.notna(fr.get("AFP")) else "",
                                "caja": str(fr.get("CAJA", "")).strip() if pd.notna(fr.get("CAJA")) else "",
                                "estado_tramite": "⬜ Retiro / Desistido OK",
                                "digitado_nomina": "NO",
                                "novedades": nov_new_r
                            }, "⏳ Registrando confirmación de retiro en Afiliaciones...")
                            limpiar_cache()
                            st.success("✅ Retiro post-firma registrado como atendido.")
                            time.sleep(1.0)
                            st.rerun()
                        except Exception as e:
                            st.error(f"Error confirmando retiro: {e}")
                    st.divider()

        contratados_df = pd.DataFrame()
        if not df_cand.empty:
            contratados_df = df_cand[
                df_cand["ESTADO_CANDIDATO"].isin([
                    "Aprobado - Pasa a Contratación (Juan Camilo)",
                    "Contratado (Ingresó)"
                ])
            ].copy()

        if not contratados_df.empty:
            contratados_df = contratados_df.merge(
                df_req_global[["ID_REQ", "CIUDAD", "CLIENTE", "CARGO", "CONTRATO", "ESTADO"]],
                on="ID_REQ",
                how="left"
            )
            # Excluir contratos por Prestación de Servicios (no requieren afiliación por SERGEM)
            mask_prest_af = contratados_df["CONTRATO"].astype(str).str.lower().str.contains("prestaci|servicios", na=False)
            contratados_df = contratados_df[~mask_prest_af].copy()
            # Excluir candidatos en firma cuya vacante ya fue cancelada o cerrada manualmente
            mask_canc_firma = (
                (contratados_df["ESTADO_CANDIDATO"] == "Aprobado - Pasa a Contratación (Juan Camilo)") &
                (contratados_df["ESTADO"].isin(["Cancelada", "Cerrada"]))
            )
            contratados_df = contratados_df[~mask_canc_firma].copy()

            contratados_df["ETAPA_CONTRATO"] = contratados_df["ESTADO_CANDIDATO"].apply(
                lambda e: "✅ Contrato Firmado" if e == "Contratado (Ingresó)" else "✍️ En Contratación (GH)"
            )

            # Resumen rápido de soportes cargados en Drive (Afiliaciones + Carnet ARL)
            mapa_docs_af = {}
            if not df_exp.empty and "ID_CAND" in df_exp.columns:
                for _, rx in df_exp.iterrows():
                    icx = str(rx.get("ID_CAND", "")).strip()
                    try:
                        dj = json.loads(rx.get("DOCS_JSON", "{}") or "{}")
                    except Exception:
                        dj = {}
                    if icx in st.session_state.docs_local_cache:
                        dj.update(st.session_state.docs_local_cache[icx])
                    n_sop = sum(1 for k, _ in DOCS_AFILIACIONES_ALEJO if k in dj)
                    tiene_c_arl = ("carnet_arl" in dj)
                    if n_sop == 0:
                        mapa_docs_af[icx] = "⏳ Sin soportes"
                    elif tiene_c_arl:
                        mapa_docs_af[icx] = f"✅ {n_sop} doc(s) · 🪪 ARL"
                    else:
                        mapa_docs_af[icx] = f"📎 {n_sop} doc(s) (falta ARL)"
            contratados_df["SOPORTES_DRIVE"] = contratados_df["ID_CAND"].map(mapa_docs_af).fillna("⏳ Sin soportes")

        if not contratados_df.empty:
            if not df_afil.empty:
                afil_slim = df_afil[["ID_CAND", "ID_AFIL", "EPS", "ARL", "AFP", "CAJA", "ESTADO_TRAMITE", "DIGITADO_NOMINA", "NOVEDADES"]].copy()
                contratados_df = contratados_df.merge(afil_slim, on="ID_CAND", how="left")
            else:
                for col_e in ["ID_AFIL", "EPS", "ARL", "AFP", "CAJA", "ESTADO_TRAMITE", "DIGITADO_NOMINA", "NOVEDADES"]:
                    contratados_df[col_e] = ""

            contratados_df["ESTADO_TRAMITE"] = contratados_df["ESTADO_TRAMITE"].replace("", "⏳ Pendiente Iniciar").fillna("⏳ Pendiente Iniciar")
            contratados_df["DIGITADO_NOMINA"] = contratados_df["DIGITADO_NOMINA"].replace("", "NO").fillna("NO")

            pendientes_af = contratados_df[
                (contratados_df["ESTADO_TRAMITE"] != "🟩 OK / Afiliado") |
                (contratados_df["DIGITADO_NOMINA"] == "NO")
            ]
            completados_af = contratados_df[
                (contratados_df["ESTADO_TRAMITE"] == "🟩 OK / Afiliado") &
                (contratados_df["DIGITADO_NOMINA"] != "NO")
            ]

            ca1, ca2, ca3 = st.columns(3)
            ca1.metric("⏳ Pendientes (Afiliar o Digitar)", len(pendientes_af))
            ca2.metric("✅ Afiliados y Digitados (OK)", len(completados_af))
            ca3.metric("📚 Total Registros en Hoja Afiliaciones", len(df_afil))

            st.markdown("#### ⏳ Bandeja de Pendientes (Recibidos de Gestión Humana y Contratación)")
            if pendientes_af.empty:
                st.success("🎉 ¡Al día! Todos los trabajadores en contratación o contratados están afiliados y digitados en nómina.")
            else:
                st.dataframe(
                    pendientes_af[[
                        "ETAPA_CONTRATO", "ID_CAND", "CEDULA", "NOMBRE_CANDIDATO", "CIUDAD", "FECHA_INGRESO",
                        "EPS", "ARL", "AFP", "CAJA", "ESTADO_TRAMITE", "DIGITADO_NOMINA", "SOPORTES_DRIVE", "NOVEDADES"
                    ]],
                    use_container_width=True,
                    hide_index=True,
                    column_config={
                        "ETAPA_CONTRATO": st.column_config.TextColumn("Etapa Contrato"),
                        "SOPORTES_DRIVE": st.column_config.TextColumn("Soportes / ARL")
                    }
                )

                st.divider()
                st.markdown("#### ✏️ Diligenciar / Actualizar Afiliación del Colaborador")
                cand_af_sel = st.selectbox(
                    "Seleccione trabajador a gestionar:",
                    options=pendientes_af["ID_CAND"].tolist(),
                    format_func=lambda x: f"{pendientes_af.loc[pendientes_af['ID_CAND']==x, 'NOMBRE_CANDIDATO'].values[0]} | CC: {pendientes_af.loc[pendientes_af['ID_CAND']==x, 'CEDULA'].values[0]} | {pendientes_af.loc[pendientes_af['ID_CAND']==x, 'CIUDAD'].values[0]} ({pendientes_af.loc[pendientes_af['ID_CAND']==x, 'ETAPA_CONTRATO'].values[0]})",
                    key="sel_cand_af_full"
                )

                fila_af = pendientes_af[pendientes_af["ID_CAND"] == cand_af_sel].iloc[0]
                ciudad_trab = str(fila_af.get("CIUDAD", "")).strip()
                caja_sugerida = sugerir_caja_por_ciudad(ciudad_trab)

                st.info(f"📋 **Datos del ingreso:** `{fila_af['NOMBRE_CANDIDATO']}` · **CC:** `{fila_af['CEDULA'] or 'Sin cédula'}` · **Ciudad:** `{ciudad_trab}` · **Ingreso:** `{fila_af['FECHA_INGRESO']}` · **Estado Contrato:** {fila_af['ETAPA_CONTRATO']}")

                with st.form("form_gestion_afiliacion"):
                    af1, af2, af3, af4 = st.columns(4)
                    eps_actual = str(fila_af.get("EPS", "")).strip().upper()
                    idx_eps = EPS_MAESTRO.index(eps_actual) if eps_actual in EPS_MAESTRO else 0
                    eps_sel = af1.selectbox("EPS (Consultada en ADRES)", EPS_MAESTRO, index=idx_eps)

                    arl_actual = str(fila_af.get("ARL", "SURA")).strip().upper() or "SURA"
                    idx_arl = ARL_MAESTRO.index(arl_actual) if arl_actual in ARL_MAESTRO else 0
                    arl_sel = af2.selectbox("ARL", ARL_MAESTRO, index=idx_arl)

                    afp_actual = str(fila_af.get("AFP", "")).strip().upper()
                    idx_afp = AFP_MAESTRO.index(afp_actual) if afp_actual in AFP_MAESTRO else 0
                    afp_sel = af3.selectbox("AFP (Pensión)", AFP_MAESTRO, index=idx_afp)

                    caja_actual = str(fila_af.get("CAJA", "")).strip().upper() or caja_sugerida
                    idx_caja = CAJAS_MAESTRO.index(caja_actual) if caja_actual in CAJAS_MAESTRO else 0
                    caja_sel = af4.selectbox("Caja de Compensación", CAJAS_MAESTRO, index=idx_caja)

                    af5, af6, af7 = st.columns([1.4, 1.2, 1.8])
                    est_tr_actual = str(fila_af.get("ESTADO_TRAMITE", "")).strip()
                    idx_est_tr = ESTADOS_AFILIACION_ALEJO.index(est_tr_actual) if est_tr_actual in ESTADOS_AFILIACION_ALEJO else 0
                    est_tr_sel = af5.selectbox("Estado del Trámite (Semáforo)", ESTADOS_AFILIACION_ALEJO, index=idx_est_tr)

                    dig_actual = str(fila_af.get("DIGITADO_NOMINA", "NO")).strip()
                    idx_dig = DIGITADO_NOMINA_OPCIONES.index(dig_actual) if dig_actual in DIGITADO_NOMINA_OPCIONES else 0
                    dig_sel = af6.selectbox("Creado en Siigo y servicios.sergemsas", DIGITADO_NOMINA_OPCIONES, index=idx_dig)

                    nov_actual = str(fila_af.get("NOVEDADES", "")).strip() if pd.notna(fila_af.get("NOVEDADES")) else ""
                    nov_af = af7.text_input("Novedades / Radicado", value=nov_actual, placeholder="Ej: Radicado EPS #12345, pendiente certificado...")

                    if st.form_submit_button("💾 Guardar Afiliación en Base de Datos", type="primary", use_container_width=True):
                        try:
                            enviar_post_apps_script({
                                "action": "upsert_afiliacion",
                                "actor": user["nombre"],
                                "id_afil": str(fila_af.get("ID_AFIL", "")).strip() if pd.notna(fila_af.get("ID_AFIL")) else "",
                                "id_cand": cand_af_sel,
                                "id_req": str(fila_af.get("ID_REQ", "")),
                                "cc": str(fila_af.get("CEDULA", "")),
                                "fecha_ingreso": str(fila_af.get("FECHA_INGRESO", "")),
                                "ciudad": ciudad_trab,
                                "nombre": str(fila_af.get("NOMBRE_CANDIDATO", "")),
                                "eps": eps_sel,
                                "arl": arl_sel,
                                "afp": afp_sel,
                                "caja": caja_sel,
                                "estado_tramite": est_tr_sel,
                                "digitado_nomina": dig_sel,
                                "novedades": nov_af.strip()
                            }, "⏳ Guardando datos de afiliación...")
                            limpiar_cache()
                            st.success(f"✅ Afiliación de {fila_af['NOMBRE_CANDIDATO']} guardada correctamente.")
                            time.sleep(1.2)
                            st.rerun()
                        except Exception as e:
                            st.error(f"Error guardando afiliación: {e}")

                render_panel_soportes_afiliacion(
                    cid=cand_af_sel,
                    id_req=fila_af.get("ID_REQ", ""),
                    nom_cand=fila_af.get("NOMBRE_CANDIDATO", ""),
                    cedula_cand=fila_af.get("CEDULA", ""),
                    tel_cand=fila_af.get("TELEFONO", ""),
                    placa_cand=fila_af.get("PLACA_VEHICULO", ""),
                    key_prefix="af_pend"
                )
        else:
            st.info("Aún no hay trabajadores enviados a Contratación o marcados como Contratado (Ingresó).")

        st.divider()
        with st.expander(f"📚 Base Histórica de Afiliaciones ({len(df_afil)} registros)", expanded=False):
            if df_afil.empty:
                st.info("Aún no hay registros guardados en la hoja Afiliaciones.")
            else:
                busq_af = st.text_input("Buscar en Afiliaciones por Nombre, CC o EPS:", key="busq_hist_af")
                df_af_v = df_afil.copy()
                if busq_af.strip():
                    b = busq_af.strip()
                    df_af_v = df_af_v[
                        df_af_v["NOMBRE"].astype(str).str.contains(b, case=False, na=False) |
                        df_af_v["CC"].astype(str).str.contains(b, case=False, na=False) |
                        df_af_v["EPS"].astype(str).str.contains(b, case=False, na=False)
                    ]
                st.dataframe(df_af_v.iloc[::-1], use_container_width=True, hide_index=True)

                if not df_af_v.empty:
                    st.divider()
                    st.markdown("#### ✏️ Corregir / Modificar Afiliación Existente")
                    st.caption("Usa el buscador de arriba para filtrar por nombre o cédula y selecciona el registro a corregir:")
                    df_af_rec = df_af_v.iloc[::-1].head(100)
                    id_af_edit = st.selectbox(
                        "Seleccione registro a modificar:",
                        options=df_af_rec["ID_AFIL"].tolist(),
                        format_func=lambda x: f"{x} | {df_af_rec.loc[df_af_rec['ID_AFIL']==x, 'NOMBRE'].values[0]} | CC: {df_af_rec.loc[df_af_rec['ID_AFIL']==x, 'CC'].values[0]} ({df_af_rec.loc[df_af_rec['ID_AFIL']==x, 'ESTADO_TRAMITE'].values[0]})",
                        key="sel_edit_af_hist"
                    )
                    fila_h = df_af_rec[df_af_rec["ID_AFIL"] == id_af_edit].iloc[0]

                    with st.form("form_edit_af_hist"):
                        h1, h2, h3, h4 = st.columns(4)
                        h_eps_act = str(fila_h.get("EPS", "")).strip().upper()
                        eps_opts = EPS_MAESTRO if h_eps_act in EPS_MAESTRO or not h_eps_act else [h_eps_act] + EPS_MAESTRO
                        h_eps = h1.selectbox("EPS", eps_opts, index=eps_opts.index(h_eps_act) if h_eps_act in eps_opts else 0)

                        h_arl_act = str(fila_h.get("ARL", "SURA")).strip().upper() or "SURA"
                        arl_opts = ARL_MAESTRO if h_arl_act in ARL_MAESTRO else [h_arl_act] + ARL_MAESTRO
                        h_arl = h2.selectbox("ARL", arl_opts, index=arl_opts.index(h_arl_act) if h_arl_act in arl_opts else 0)

                        h_afp_act = str(fila_h.get("AFP", "")).strip().upper()
                        afp_opts = AFP_MAESTRO if h_afp_act in AFP_MAESTRO or not h_afp_act else [h_afp_act] + AFP_MAESTRO
                        h_afp = h3.selectbox("AFP", afp_opts, index=afp_opts.index(h_afp_act) if h_afp_act in afp_opts else 0)

                        h_caj_act = str(fila_h.get("CAJA", "")).strip().upper()
                        caj_opts = CAJAS_MAESTRO if h_caj_act in CAJAS_MAESTRO or not h_caj_act else [h_caj_act] + CAJAS_MAESTRO
                        h_caj = h4.selectbox("Caja de Compensación", caj_opts, index=caj_opts.index(h_caj_act) if h_caj_act in caj_opts else 0)

                        h5, h6, h7 = st.columns([1.4, 1.2, 1.8])
                        h_est_act = str(fila_h.get("ESTADO_TRAMITE", "")).strip()
                        est_opts = ESTADOS_AFILIACION_ALEJO if h_est_act in ESTADOS_AFILIACION_ALEJO or not h_est_act else [h_est_act] + ESTADOS_AFILIACION_ALEJO
                        h_est = h5.selectbox("Estado del Trámite", est_opts, index=est_opts.index(h_est_act) if h_est_act in est_opts else 0)

                        h_dig_act = str(fila_h.get("DIGITADO_NOMINA", "NO")).strip()
                        dig_opts = DIGITADO_NOMINA_OPCIONES if h_dig_act in DIGITADO_NOMINA_OPCIONES else [h_dig_act] + DIGITADO_NOMINA_OPCIONES
                        h_dig = h6.selectbox("Creado en Siigo y servicios.sergemsas", dig_opts, index=dig_opts.index(h_dig_act) if h_dig_act in dig_opts else 0)

                        h_nov_act = str(fila_h.get("NOVEDADES", "")).strip() if pd.notna(fila_h.get("NOVEDADES")) else ""
                        h_nov = h7.text_input("Novedades / Radicado", value=h_nov_act)

                        if st.form_submit_button("💾 Guardar Corrección de Afiliación", type="primary", use_container_width=True):
                            try:
                                enviar_post_apps_script({
                                    "action": "upsert_afiliacion",
                                    "actor": user["nombre"],
                                    "id_afil": str(fila_h.get("ID_AFIL", "")).strip(),
                                    "id_cand": str(fila_h.get("ID_CAND", "")).strip() if pd.notna(fila_h.get("ID_CAND")) else "",
                                    "id_req": str(fila_h.get("ID_REQ", "")).strip() if pd.notna(fila_h.get("ID_REQ")) else "",
                                    "cc": str(fila_h.get("CC", "")).strip(),
                                    "fecha_ingreso": str(fila_h.get("FECHA_INGRESO", "")).strip(),
                                    "ciudad": str(fila_h.get("CIUDAD", "")).strip(),
                                    "nombre": str(fila_h.get("NOMBRE", "")).strip(),
                                    "eps": h_eps,
                                    "arl": h_arl,
                                    "afp": h_afp,
                                    "caja": h_caj,
                                    "estado_tramite": h_est,
                                    "digitado_nomina": h_dig,
                                    "novedades": h_nov.strip()
                                }, "⏳ Guardando corrección de afiliación...")
                                limpiar_cache()
                                st.success(f"✅ Afiliación {id_af_edit} actualizada correctamente.")
                                time.sleep(1.2)
                                st.rerun()
                            except Exception as e:
                                st.error(f"Error actualizando afiliación: {e}")

                    id_cand_h = str(fila_h.get("ID_CAND", "")).strip() if pd.notna(fila_h.get("ID_CAND")) else ""
                    tel_h = ""
                    pla_h = ""
                    if id_cand_h and not df_cand.empty and id_cand_h in df_cand["ID_CAND"].values:
                        c_h_row = df_cand[df_cand["ID_CAND"] == id_cand_h].iloc[0]
                        tel_h = str(c_h_row.get("TELEFONO", "") or "")
                        pla_h = str(c_h_row.get("PLACA_VEHICULO", "") or "")
                    render_panel_soportes_afiliacion(
                        cid=id_cand_h,
                        id_req=str(fila_h.get("ID_REQ", "")).strip() if pd.notna(fila_h.get("ID_REQ")) else "",
                        nom_cand=str(fila_h.get("NOMBRE", "")).strip(),
                        cedula_cand=str(fila_h.get("CC", "")).strip(),
                        tel_cand=tel_h,
                        placa_cand=pla_h,
                        key_prefix="af_hist"
                    )

    with sub_tr:
        st.markdown("#### 🔄 Control de Traslados de EPS / AFP")
        if not df_tras.empty:
            st.dataframe(df_tras.iloc[::-1], use_container_width=True, hide_index=True)
        else:
            st.info("No hay traslados registrados aún en la plataforma.")

        col_tr1, col_tr2 = st.columns(2, gap="large")
        with col_tr1:
            with st.expander("➕ Registrar Nuevo Traslado EPS / AFP", expanded=True):
                with st.form("form_nuevo_traslado", clear_on_submit=True):
                    t_nom = st.text_input("Nombre Completo del Colaborador *").strip().upper()
                    t_cc = st.text_input("Cédula *").strip()
                    tc1, tc2 = st.columns(2)
                    t_actual = tc1.selectbox("EPS / AFP Actual", EPS_MAESTRO + AFP_MAESTRO)
                    t_dest = tc2.selectbox("EPS / AFP Destino (Traslado)", EPS_MAESTRO + AFP_MAESTRO)
                    t_efec = st.date_input("Fecha Efectiva de Traslado", value=date.today() + timedelta(days=30))
                    t_obs = st.text_input("Observaciones / Radicado", placeholder="Ej: Radicado con asesora Sanitas...")

                    if st.form_submit_button("💾 Guardar Traslado", type="primary", use_container_width=True):
                        if not t_nom or not t_cc:
                            st.error("Nombre y Cédula son obligatorios.")
                        else:
                            try:
                                id_t = generar_nuevo_id(df_tras, "TRA", "ID_TRAS")
                                enviar_post_apps_script({
                                    "action": "add_traslado",
                                    "actor": user["nombre"],
                                    "row": [
                                        id_t, date.today().strftime("%Y-%m-%d"), t_nom, t_cc,
                                        t_actual, t_dest, t_efec.strftime("%Y-%m-%d"),
                                        "En trámite", t_obs.strip()
                                    ]
                                }, "⏳ Guardando traslado...")
                                limpiar_cache()
                                st.success(f"✅ Traslado {id_t} registrado.")
                                time.sleep(1)
                                st.rerun()
                            except Exception as e:
                                st.error(f"Error guardando traslado: {e}")

        with col_tr2:
            if not df_tras.empty:
                with st.expander("✏️ Actualizar Estado de un Traslado", expanded=True):
                    tras_sel = st.selectbox(
                        "Seleccione traslado:",
                        options=df_tras["ID_TRAS"].tolist(),
                        format_func=lambda x: f"{x} - {df_tras.loc[df_tras['ID_TRAS']==x, 'NOMBRE'].values[0]} ({df_tras.loc[df_tras['ID_TRAS']==x, 'ESTADO'].values[0]})",
                        key="sel_edit_tras"
                    )
                    fila_t = df_tras[df_tras["ID_TRAS"] == tras_sel].iloc[0]
                    with st.form("form_edit_tras"):
                        et_est = st.selectbox("Nuevo Estado", ["En trámite", "Radicado", "Traslado Efectivo", "Rechazado / Cancelado"])
                        f_ef_act = pd.to_datetime(fila_t["FECHA_EFECTIVA"], errors="coerce")
                        et_fec = st.date_input("Fecha Efectiva", value=f_ef_act.date() if not pd.isna(f_ef_act) else date.today())
                        et_obs = st.text_input("Observaciones", value=str(fila_t.get("OBSERVACIONES", "")))
                        if st.form_submit_button("💾 Actualizar Traslado", use_container_width=True):
                            enviar_post_apps_script({
                                "action": "update_traslado",
                                "actor": user["nombre"],
                                "id_tras": tras_sel,
                                "estado": et_est,
                                "fecha_efectiva": et_fec.strftime("%Y-%m-%d"),
                                "observaciones": et_obs.strip()
                            }, "⏳ Actualizando traslado...")
                            limpiar_cache()
                            st.success("✅ Traslado actualizado.")
                            time.sleep(1)
                            st.rerun()

def render_tab_admin():
    st.subheader("⚙️ Control de Usuarios, Auditoría y Respaldos (Gerencia / Admin)")

    # ==========================================================================
    # PANEL EXCLUSIVO USUARIO MÁSTER (admin): REABRIR VACANTES CERRADAS/CANCELADAS
    # ==========================================================================
    es_admin_o_gerencia = (
        user["usuario"].strip().lower() == "admin" or
        any(x in str(rol).strip().lower() for x in ["administrador", "gerencia"])
    )

    if es_admin_o_gerencia:
        with st.expander("🔓 Reabrir Vacante Cerrada o Cancelada (Gerencia / Administrador)", expanded=True):
            st.caption("Permite reactivar una solicitud cerrada o cancelada y, si hubo abandono post-firma, retirar al trabajador para liberar el cupo en Gestión Humana y notificar a Contratación y Afiliaciones.")
            reqs_finalizadas = df_req_global[df_req_global["ESTADO"].isin(["Cerrada", "Cancelada"])].copy()

            if reqs_finalizadas.empty:
                st.info("No hay vacantes cerradas o canceladas en la base de datos.")
            else:
                reqs_finalizadas = preparar_busqueda_reapertura(reqs_finalizadas.iloc[::-1], df_cand)
                busq_reab_adm = st.text_input(
                    "🔍 Buscar vacante cerrada por nombre del trabajador, cédula, cliente, ciudad o ID:",
                    placeholder="Ej: Juan Pérez, Éxito, Cali, 100523...",
                    key="adm_busq_reabrir"
                ).strip()
                if busq_reab_adm:
                    reqs_fin_filt = reqs_finalizadas[
                        reqs_finalizadas["_BUSQ_REAB"].str.contains(re.escape(busq_reab_adm), case=False, na=False)
                    ]
                else:
                    reqs_fin_filt = reqs_finalizadas

                if reqs_fin_filt.empty:
                    st.warning(f"No se encontraron vacantes cerradas/canceladas que coincidan con '{busq_reab_adm}'.")
                else:
                    col_r1, col_r2 = st.columns([1.6, 1.4])

                    req_reabrir = col_r1.selectbox(
                        "Seleccione la vacante a reactivar:",
                        options=reqs_fin_filt["ID_REQ"].tolist(),
                        format_func=lambda x: (
                            f"{x} | {reqs_fin_filt.loc[reqs_fin_filt['ID_REQ']==x, 'CIUDAD'].values[0]} — "
                            f"{reqs_fin_filt.loc[reqs_fin_filt['ID_REQ']==x, 'CLIENTE'].values[0]} | "
                            f"👤 {reqs_fin_filt.loc[reqs_fin_filt['ID_REQ']==x, '_NOMBRES_REAB'].values[0]} "
                            f"({reqs_fin_filt.loc[reqs_fin_filt['ID_REQ']==x, 'ESTADO'].values[0]})"
                        ),
                        key="adm_sel_reabrir"
                    )

                    cands_contr_adm = df_cand[
                        (df_cand["ID_REQ"] == req_reabrir) &
                        (df_cand["ESTADO_CANDIDATO"] == "Contratado (Ingresó)")
                    ] if not df_cand.empty else pd.DataFrame()

                    opc_adm_c = []
                    mapa_adm_c = {}
                    idx_adm_def = 0
                    if not cands_contr_adm.empty:
                        for i_a, (_, rca) in enumerate(cands_contr_adm.iterrows()):
                            etq_a = f"{rca['ID_CAND']} - {rca['NOMBRE_CANDIDATO']} (CC: {rca['CEDULA'] or 'N/R'})"
                            opc_adm_c.append(etq_a)
                            mapa_adm_c[etq_a] = rca
                            if busq_reab_adm and (
                                busq_reab_adm.lower() in str(rca["NOMBRE_CANDIDATO"]).lower() or
                                busq_reab_adm.lower() in str(rca["CEDULA"]).lower()
                            ):
                                idx_adm_def = i_a
                        opc_adm_c.append("(No retirar trabajador — solo cambiar estado)")
                    else:
                        opc_adm_c.append("(Sin trabajador contratado registrado)")

                    cand_reab_adm = col_r2.selectbox(
                        "Trabajador que abandonó / liberar cupo:",
                        options=opc_adm_c,
                        index=idx_adm_def,
                        key="adm_sel_reabrir_cand"
                    )

                    col_r3, col_r4, col_r5 = st.columns([1.0, 2.0, 1.0])
                    nuevo_est_reabrir = col_r3.selectbox(
                        "Pasar a estado:",
                        ["Activa", "Contratación", "En pausa"],
                        key="adm_est_reabrir"
                    )
                    motivo_reabrir = col_r4.text_input(
                        "Motivo de reapertura (obligatorio) *",
                        placeholder="Ej: Abandono post-firma / Cambio de candidato...",
                        key="adm_motivo_reabrir"
                    )
                    nueva_f_adm = col_r5.date_input(
                        "Nueva F. Ingreso:",
                        value=date.today() + timedelta(days=2),
                        key="adm_fec_reabrir"
                    )

                    if st.button("🔓 Reactivar Vacante Ahora", type="primary", key="btn_adm_reabrir"):
                        if not motivo_reabrir.strip():
                            st.warning("Por favor indica el motivo de la reapertura para dejarlo en la auditoría.")
                        else:
                            try:
                                fila_r = reqs_finalizadas[reqs_finalizadas["ID_REQ"] == req_reabrir].iloc[0]
                                obs_ant = str(fila_r.get("OBSERVACIONES", "")).strip()
                                det_c_adm = ""

                                if cand_reab_adm in mapa_adm_c:
                                    rca_obj = mapa_adm_c[cand_reab_adm]
                                    det_c_adm = f" | Trabajador retirado/desistido post-firma: {rca_obj['NOMBRE_CANDIDATO']} ({rca_obj['ID_CAND']})"
                                    enviar_post_apps_script({
                                        "action": "update_candidato_estado",
                                        "actor": user["nombre"],
                                        "id_cand": str(rca_obj["ID_CAND"]),
                                        "id_req": req_reabrir,
                                        "estado_candidato": "Desistido Post-Firma (Reportado por Jefe de Zona)",
                                        "nota_extra": f"[{date.today()} - {user['nombre']}] Abandono/Desistimiento post-firma: {motivo_reabrir.strip()}",
                                        "reactivar_req": (nuevo_est_reabrir == "Activa")
                                    }, f"⏳ Liberando cupo de {rca_obj['NOMBRE_CANDIDATO']}...")

                                nota_reap = f"[{date.today()} - {user['nombre']}] REAPERTURA ({fila_r['ESTADO']} -> {nuevo_est_reabrir}): {motivo_reabrir.strip()}{det_c_adm}"
                                obs_nueva = f"{obs_ant} | {nota_reap}" if obs_ant else nota_reap

                                enviar_post_apps_script({
                                    "action": "update_requerimiento",
                                    "actor": user["nombre"],
                                    "id_req": req_reabrir,
                                    "estado": nuevo_est_reabrir,
                                    "fecha_objetivo": nueva_f_adm.strftime("%Y-%m-%d"),
                                    "observaciones": obs_nueva,
                                    "ultima_actualizacion": datetime.now().strftime("%Y-%m-%d %H:%M")
                                }, f"⏳ Reactivando {req_reabrir} a estado '{nuevo_est_reabrir}'...")

                                limpiar_cache()
                                st.success(f"✅ Vacante **{req_reabrir}** reactivada a **{nuevo_est_reabrir}**. Ya vuelve a aparecer en el Tablero y en Gestión Humana.")
                                time.sleep(1.2)
                                st.rerun()
                            except Exception as e:
                                st.error(f"Error reactivando vacante: {e}")

        st.divider()

    # ==========================================================================
    # GESTIÓN DE USUARIOS Y RESPALDOS
    # ==========================================================================
    c_u_list, c_u_form = st.columns([1.4, 1], gap="large")

    with c_u_list:
        st.markdown("#### 👥 Usuarios Registrados en el Sistema")
        if not df_users.empty:
            st.dataframe(df_users, use_container_width=True, hide_index=True)

        st.divider()
        st.markdown("#### 📥 Exportar Respaldos (.CSV compatible con Excel)")
        c_dl1, c_dl2, c_dl3 = st.columns(3)
        c_dl1.download_button(
            label="📄 Requerimientos (.csv)",
            data=df_req_global.to_csv(index=False).encode("utf-8-sig"),
            file_name=f"REQUERIMIENTOS_SERGEM_{date.today()}.csv",
            mime="text/csv",
            use_container_width=True,
            key="dl_req_csv"
        )
        c_dl2.download_button(
            label="📄 Candidatos (.csv)",
            data=df_cand.to_csv(index=False).encode("utf-8-sig"),
            file_name=f"CANDIDATOS_SERGEM_{date.today()}.csv",
            mime="text/csv",
            use_container_width=True,
            key="dl_cand_csv"
        )
        c_dl3.download_button(
            label="📄 Afiliaciones (.csv)",
            data=df_afil.to_csv(index=False).encode("utf-8-sig"),
            file_name=f"AFILIACIONES_SERGEM_{date.today()}.csv",
            mime="text/csv",
            use_container_width=True,
            key="dl_afil_csv"
        )

    with c_u_form:
        modo_u = st.radio("Acción sobre usuarios:", ["➕ Crear Nuevo Usuario", "✏️ Modificar Usuario Existente"], horizontal=True, key="adm_modo_u")

        if modo_u == "➕ Crear Nuevo Usuario":
            with st.form("form_crear_usuario", clear_on_submit=True):
                u_login = st.text_input("Usuario de acceso (ej: pedro.perez) *").strip().lower()
                u_nombre = st.text_input("Nombre Completo *").strip()
                u_rol = st.selectbox("Rol / Perfil *", ROLES_SISTEMA)
                u_pin = st.text_input("PIN / Contraseña (4 a 8 caracteres) *", max_chars=8).strip()
                u_reg = st.text_input("Regional Asignada", value="Nacional").strip()
                u_act = st.selectbox("Estado", ["SI", "NO"])

                if st.form_submit_button("✅ Guardar Nuevo Usuario", type="primary", use_container_width=True):
                    if not u_login or not u_nombre or not u_pin:
                        st.error("Usuario, Nombre y PIN son obligatorios.")
                    elif u_login in usuarios_activos:
                        st.error("Ese usuario ya existe.")
                    else:
                        try:
                            enviar_post_apps_script({
                                "action": "add_usuario",
                                "actor": user["nombre"],
                                "row": [u_login, u_nombre, u_rol, u_pin, u_reg, u_act]
                            }, "⏳ Creando usuario...")
                            limpiar_cache()
                            st.success(f"✅ Usuario **{u_login}** creado exitosamente.")
                            time.sleep(1)
                            st.rerun()
                        except Exception as e:
                            st.error(f"Error creando usuario: {e}")

        else:
            if not df_users.empty and "USUARIO" in df_users.columns:
                lista_u_edit = df_users["USUARIO"].astype(str).str.strip().tolist()
                u_sel_edit = st.selectbox("Seleccione usuario a modificar:", lista_u_edit, key="adm_sel_u_edit")
                fila_u = df_users[df_users["USUARIO"].astype(str).str.strip() == u_sel_edit].iloc[0]

                with st.form("form_editar_usuario"):
                    e_nombre = st.text_input("Nombre Completo", value=str(fila_u["NOMBRE"])).strip()
                    idx_r = ROLES_SISTEMA.index(str(fila_u["ROL"]).strip()) if str(fila_u["ROL"]).strip() in ROLES_SISTEMA else 0
                    e_rol = st.selectbox("Rol / Perfil", ROLES_SISTEMA, index=idx_r)
                    e_pin = st.text_input("Nuevo PIN / Contraseña", value=str(fila_u["PIN"]).strip(), max_chars=8).strip()
                    e_reg = st.text_input("Regional Asignada", value=str(fila_u.get("REGIONAL_ASIGNADA", "Nacional")).strip())
                    idx_act = 0 if str(fila_u.get("ACTIVO", "SI")).strip().upper() in ["SI", "SÍ"] else 1
                    e_act = st.selectbox("Activo (SI = Puede entrar / NO = Bloqueado)", ["SI", "NO"], index=idx_act)

                    if st.form_submit_button("💾 Actualizar Usuario", type="primary", use_container_width=True):
                        try:
                            enviar_post_apps_script({
                                "action": "update_usuario",
                                "actor": user["nombre"],
                                "usuario": u_sel_edit,
                                "nombre": e_nombre,
                                "rol": e_rol,
                                "pin": e_pin,
                                "regional": e_reg,
                                "activo": e_act
                            }, "⏳ Actualizando usuario...")
                            limpiar_cache()
                            st.success(f"✅ Usuario **{u_sel_edit}** actualizado.")
                            time.sleep(1)
                            st.rerun()
                        except Exception as e:
                            st.error(f"Error actualizando usuario: {e}")

    st.divider()
    st.markdown("#### 📜 Bitácora de Auditoría y Trazabilidad (Últimos Movimientos)")
    if df_hist.empty:
        st.info("Aún no se han registrado movimientos en la bitácora de auditoría.")
    else:
        st.dataframe(df_hist.iloc[::-1], use_container_width=True, hide_index=True)

# ==============================================================================
# RENDERIZADO DE PESTAÑAS HABILITADAS PARA EL PERFIL
# ==============================================================================
tabs_config = []
if "tablero" in permisos:
    tabs_config.append(("📊 Tablero General", render_tab_tablero))
if "nueva_solicitud" in permisos:
    tabs_config.append(("➕ Nueva Solicitud", render_tab_nueva_solicitud))
if "gestion_humana" in permisos:
    tabs_config.append(("👩‍💼 Gestión Humana (Bandeja Rápida)", render_tab_gestion_humana))
if "contratacion" in permisos:
    tabs_config.append(("✍️ Contratación (Firma)", render_tab_contratacion))
if "afiliaciones" in permisos:
    tabs_config.append(("🏥 Afiliaciones (Seguridad Social)", render_tab_afiliaciones))
if "admin" in permisos:
    tabs_config.append(("⚙️ Administración y Auditoría", render_tab_admin))

st_tabs = st.tabs([t[0] for t in tabs_config])
for idx, (_, render_fn) in enumerate(tabs_config):
    with st_tabs[idx]:
        render_fn()
