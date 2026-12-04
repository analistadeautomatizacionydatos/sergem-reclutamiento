import streamlit as st
import pandas as pd
import requests
from datetime import datetime, date
import time
import os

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
# CSS CORPORATIVO RESPONSIVO Y BLINDADO CONTRA TEMAS DEL NAVEGADOR
# ==============================================================================
st.markdown("""
<style>
    /* Forzar paleta clara corporativa independiente del navegador */
    :root {
        color-scheme: light only;
    }
    .stApp {
        background-color: #F4F6F9 !important;
        color: #1E293B !important;
    }
    /* Ocultar menú hamburguesa de desarrollo y footer de Streamlit */
    #MainMenu {visibility: hidden;}
    footer {visibility: hidden;}
    header[data-testid="stHeader"] {
        background-color: rgba(244, 246, 249, 0.85) !important;
    }

    /* Barra lateral corporativa */
    section[data-testid="stSidebar"] {
        background-color: #FFFFFF !important;
        border-right: 1px solid #E2E8F0 !important;
    }
    section[data-testid="stSidebar"] * {
        color: #1E293B !important;
    }

    /* Banner superior institucional */
    .sergem-header {
        background: linear-gradient(135deg, #1E293B 0%, #0F172A 100%);
        border-bottom: 4px solid #D90429;
        padding: 18px 24px;
        border-radius: 12px;
        color: #FFFFFF !important;
        margin-bottom: 20px;
        box-shadow: 0 4px 12px rgba(15, 23, 42, 0.10);
    }
    .sergem-header h1 {
        color: #FFFFFF !important;
        font-size: 1.55rem !important;
        margin: 0 !important;
        font-weight: 700 !important;
        letter-spacing: -0.3px;
    }
    .sergem-header p {
        color: #CBD5E1 !important;
        font-size: 0.92rem !important;
        margin: 4px 0 0 0 !important;
    }

    /* Tarjetas KPI */
    .kpi-card {
        background-color: #FFFFFF;
        border-radius: 10px;
        padding: 16px 18px;
        border: 1px solid #E2E8F0;
        border-left: 5px solid #D90429;
        box-shadow: 0 2px 6px rgba(0, 0, 0, 0.04);
        margin-bottom: 10px;
    }
    .kpi-card.dark { border-left-color: #1E293B; }
    .kpi-card.amber { border-left-color: #F59E0B; }
    .kpi-card.emerald { border-left-color: #10B981; }
    .kpi-title {
        font-size: 0.78rem;
        font-weight: 700;
        text-transform: uppercase;
        color: #64748B !important;
        letter-spacing: 0.5px;
        margin-bottom: 4px;
    }
    .kpi-value {
        font-size: 1.85rem;
        font-weight: 800;
        color: #0F172A !important;
        line-height: 1.1;
    }
    .kpi-sub {
        font-size: 0.78rem;
        color: #64748B !important;
        margin-top: 4px;
    }

    /* Pestañas modernas */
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
        background-color: transparent;
    }
    .stTabs [aria-selected="true"] {
        background-color: #FFFFFF !important;
        color: #D90429 !important;
        box-shadow: 0 1px 4px rgba(0,0,0,0.08);
    }

    /* Botones primarios corporativos */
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

    /* Caja de Login */
    .login-box {
        background-color: #FFFFFF;
        padding: 28px;
        border-radius: 14px;
        border: 1px solid #E2E8F0;
        box-shadow: 0 10px 25px rgba(0,0,0,0.06);
        text-align: center;
    }

    /* Ajustes Responsivos para Móviles y Tablets */
    @media (max-width: 768px) {
        .sergem-header { padding: 14px 16px; }
        .sergem-header h1 { font-size: 1.2rem !important; }
        .kpi-value { font-size: 1.45rem; }
        .stTabs [data-baseweb="tab"] { padding: 6px 10px; font-size: 0.82rem; }
    }
</style>
""", unsafe_allow_html=True)

# ==============================================================================
# CATÁLOGOS MAESTROS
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
    "Supernumerario / Varios", "Otro (Especificar en observaciones)"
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

CONTRATOS_MAESTRO = [
    "Obra o Labor",
    "Indefinido",
    "Prestación de Servicios",
    "Por Turnos / Apoyo"
]

MOTIVOS_MAESTRO = [
    "Cupo Fijo Nuevo",
    "Reemplazo por Renuncia / Retiro",
    "Supernumerario (Relevos / Descansos)",
    "Cubrimiento de Vacaciones / Incapacidad",
    "Apoyo Temporada / Alta Demanda"
]

ANALISTAS_GH = ["Sin asignar", "Carolina", "María José"]
ESTADOS_REQ = ["Activa", "Contratación", "En pausa", "Cancelada", "Cerrada"]
ESTADOS_CANDIDATO = [
    "En filtro / Entrevista GH",
    "Enviado a Jefe de Zona",
    "Aprobado - Pasa a Contratación (Juan Camilo)",
    "Contratado (Ingresó)",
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
    "ANALISTA", "NOTAS_SEGUIMIENTO"
]

# ==============================================================================
# CONEXIÓN A GOOGLE APPS SCRIPT
# ==============================================================================
def get_apps_script_url():
    return st.secrets["APPS_SCRIPT_URL"]

@st.cache_data(ttl=15)
def cargar_datos():
    url = get_apps_script_url()
    resp = requests.get(url, timeout=25)
    resp.raise_for_status()
    data = resp.json()
    
    if data.get("status") != "ok":
        raise Exception(data.get("message", "Error desconocido en Apps Script"))
        
    data_req = data.get("requerimientos", [])
    data_cand = data.get("candidatos", [])
    data_users = data.get("usuarios", [])
    
    df_req = pd.DataFrame(data_req) if data_req else pd.DataFrame(columns=COLS_REQ)
    df_cand = pd.DataFrame(data_cand) if data_cand else pd.DataFrame(columns=COLS_CAND)
    df_users = pd.DataFrame(data_users) if data_users else pd.DataFrame()
    
    if not df_req.empty:
        df_req["CANTIDAD"] = pd.to_numeric(df_req["CANTIDAD"], errors="coerce").fillna(1).astype(int)
        df_req["SALARIO"] = pd.to_numeric(df_req["SALARIO"], errors="coerce").fillna(0)
        df_req["RODAMIENTO"] = pd.to_numeric(df_req["RODAMIENTO"], errors="coerce").fillna(0)
        
    return df_req, df_cand, df_users

def enviar_post_apps_script(payload):
    url = get_apps_script_url()
    resp = requests.post(url, json=payload, timeout=25)
    resp.raise_for_status()
    res_json = resp.json()
    if res_json.get("status") != "ok":
        raise Exception(res_json.get("message", "Error guardando en Google Sheets"))
    return res_json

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
        return "⚪ Finalizada", 99, 999
    if estado == "En pausa":
        return "⏸️ En Pausa", 50, 999

    f_obj = pd.to_datetime(row.get("FECHA_OBJETIVO"), errors="coerce")
    if pd.isna(f_obj):
        return "🔵 Sin fecha ingreso", 40, 999

    dias_restantes = (f_obj.date() - date.today()).days
    if dias_restantes < 0:
        return f"🔴 VENCIDA ({abs(dias_restantes)}d)", 1, dias_restantes
    elif dias_restantes == 0:
        return "🔴 INGRESA HOY", 2, dias_restantes
    elif dias_restantes <= 2:
        return f"🟠 URGENTE ({dias_restantes}d)", 3, dias_restantes
    elif dias_restantes <= 5:
        return f"🟡 PRÓXIMA ({dias_restantes}d)", 4, dias_restantes
    else:
        return f"🟢 A TIEMPO ({dias_restantes}d)", 5, dias_restantes

# ==============================================================================
# CARGA INICIAL Y PANTALLA DE LOGIN CORPORATIVO
# ==============================================================================
try:
    df_req, df_cand, df_users = cargar_datos()
except Exception as e:
    st.error(f"No se pudo conectar con Google Sheets. Verifica APPS_SCRIPT_URL y el despliegue de Apps Script: {e}")
    st.stop()

# Filtrar usuarios activos desde Google Sheets
usuarios_activos = {}
if not df_users.empty and "USUARIO" in df_users.columns:
    df_u_act = df_users[df_users["ACTIVO"].astype(str).str.upper().isin(["SI", "SÍ", "TRUE", "1"])]
    for _, r in df_u_act.iterrows():
        usuarios_activos[str(r["USUARIO"]).strip()] = {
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

# ==============================================================================
# VISTA DE INICIO DE SESIÓN (CUANDO NO HA INGRESADO)
# ==============================================================================
if st.session_state.usuario_actual is None:
    col_izq, col_centro, col_der = st.columns([1, 1.3, 1])
    with col_centro:
        st.write("")
        st.write("")
        if LOGO_PATH:
            c_l1, c_l2, c_l3 = st.columns([1, 2, 1])
            with c_l2:
                st.image(LOGO_PATH, use_container_width=True)
        else:
            st.markdown("<h2 style='text-align:center; color:#D90429;'>SERGEM Mensajería S.A.S.</h2>", unsafe_allow_html=True)

        st.markdown("""
        <div style="text-align:center; margin-bottom: 18px;">
            <h3 style="margin:0; color:#0F172A;">Portal de Requerimientos y Selección</h3>
            <p style="color:#64748B; font-size:0.9rem;">Gestión Humana · Operaciones · Contratación</p>
        </div>
        """, unsafe_allow_html=True)

        with st.form("login_form"):
            user_key = st.selectbox(
                "Seleccione su usuario",
                options=list(usuarios_activos.keys()),
                format_func=lambda k: f"{usuarios_activos[k]['nombre']} — ({usuarios_activos[k]['rol']})"
            )
            pin_input = st.text_input("PIN de acceso (4 dígitos)", type="password", max_chars=6)
            submit_login = st.form_submit_button("Ingresar al Sistema", type="primary", use_container_width=True)

            if submit_login:
                if str(pin_input).strip() == str(usuarios_activos[user_key]["pin"]).strip():
                    st.session_state.usuario_actual = usuarios_activos[user_key]
                    st.rerun()
                else:
                    st.error("❌ PIN incorrecto. Verifique su clave o consulte con Gestión Humana.")
        st.stop()

# ==============================================================================
# USUARIO AUTENTICADO: BARRA LATERAL Y CABECERA CORPORATIVA
# ==============================================================================
user = st.session_state.usuario_actual
rol = user["rol"]

with st.sidebar:
    if LOGO_PATH:
        st.image(LOGO_PATH, use_container_width=True)
    else:
        st.markdown("### 🚚 SERGEM S.A.S.")
    st.divider()
    st.markdown(f"""
    <div style="background:#F8FAFC; padding:12px; border-radius:8px; border:1px solid #E2E8F0; margin-bottom:12px;">
        <div style="font-size:0.75rem; color:#64748B; font-weight:700; text-transform:uppercase;">Sesión Activa</div>
        <div style="font-size:1.05rem; font-weight:700; color:#0F172A; margin-top:2px;">{user['nombre']}</div>
        <div style="display:inline-block; background:#FEE2E2; color:#D90429; font-size:0.78rem; font-weight:700; padding:2px 8px; border-radius:12px; margin-top:6px;">
            {user['rol']}
        </div>
    </div>
    """, unsafe_allow_html=True)

    if st.button("🔄 Sincronizar Datos", use_container_width=True):
        limpiar_cache()
        st.rerun()
    if st.button("🚪 Cerrar Sesión", use_container_width=True):
        st.session_state.usuario_actual = None
        st.rerun()

    st.divider()
    st.caption("🚦 **Guía de Prioridad (Fecha Ingreso):**")
    st.caption("🔴 Vencida o ingresa hoy")
    st.caption("🟠 Urgente (1 a 2 días)")
    st.caption("🟡 Próxima (3 a 5 días)")
    st.caption("🟢 A tiempo (+5 días)")

# Banner superior con Logo + Título
col_h_logo, col_h_txt = st.columns([1.2, 4.8])
with col_h_logo:
    if LOGO_PATH:
        st.image(LOGO_PATH, use_container_width=True)
with col_h_txt:
    st.markdown(f"""
    <div class="sergem-header">
        <h1>Control de Requerimientos y Captación de Personal</h1>
        <p>Bienvenido(a), <b>{user['nombre']}</b> · Trazabilidad operativa en tiempo real</p>
    </div>
    """, unsafe_allow_html=True)

# ==============================================================================
# PROCESAMIENTO DE DATOS, FECHAS Y PRIORIDADES
# ==============================================================================
if not df_req.empty:
    if not df_cand.empty:
        contratados = df_cand[df_cand["ESTADO_CANDIDATO"] == "Contratado (Ingresó)"].groupby("ID_REQ").size()
        en_firma = df_cand[df_cand["ESTADO_CANDIDATO"] == "Aprobado - Pasa a Contratación (Juan Camilo)"].groupby("ID_REQ").size()
        enviados = df_cand[df_cand["ESTADO_CANDIDATO"] == "Enviado a Jefe de Zona"].groupby("ID_REQ").size()
        
        df_req["CONTRATADOS"] = df_req["ID_REQ"].map(contratados).fillna(0).astype(int)
        df_req["EN_FIRMA"] = df_req["ID_REQ"].map(en_firma).fillna(0).astype(int)
        df_req["ENVIADOS_JEFE"] = df_req["ID_REQ"].map(enviados).fillna(0).astype(int)
    else:
        df_req["CONTRATADOS"] = 0
        df_req["EN_FIRMA"] = 0
        df_req["ENVIADOS_JEFE"] = 0
        
    df_req["PENDIENTES"] = (df_req["CANTIDAD"] - df_req["CONTRATADOS"]).clip(lower=0)
    df_req["DIAS_ABIERTA"] = (
        pd.to_datetime(date.today()) - pd.to_datetime(df_req["FECHA_SOLICITUD"], errors="coerce")
    ).dt.days.fillna(0).astype(int)

    prioridades = df_req.apply(calcular_prioridad, axis=1)
    df_req["PRIORIDAD"] = [p[0] for p in prioridades]
    df_req["ORDEN_PRIO"] = [p[1] for p in prioridades]
    df_req["DIAS_PARA_INGRESO"] = [p[2] for p in prioridades]

# ==============================================================================
# TARJETAS KPI SUPERIORES
# ==============================================================================
k1, k2, k3, k4, k5 = st.columns(5)
if not df_req.empty:
    activas = df_req[df_req["ESTADO"] == "Activa"]
    en_cont = df_req[df_req["ESTADO"] == "Contratación"]
    urgentes = df_req[(df_req["ESTADO"].isin(["Activa", "Contratación"])) & (df_req["ORDEN_PRIO"] <= 3)]
    cupos_pend = df_req[df_req["ESTADO"].isin(["Activa", "Contratación"])]["PENDIENTES"].sum()
    sin_asignar = len(activas[activas["ANALISTA_GH"] == "Sin asignar"])
else:
    activas, en_cont, urgentes, cupos_pend, sin_asignar = [], [], [], 0, 0

with k1:
    st.markdown(f"""<div class="kpi-card"><div class="kpi-title">Urgentes / Vencidas</div><div class="kpi-value">{len(urgentes)}</div><div class="kpi-sub">Prioridad inmediata GH</div></div>""", unsafe_allow_html=True)
with k2:
    st.markdown(f"""<div class="kpi-card dark"><div class="kpi-title">Solicitudes Activas</div><div class="kpi-value">{len(activas)}</div><div class="kpi-sub">En reclutamiento</div></div>""", unsafe_allow_html=True)
with k3:
    st.markdown(f"""<div class="kpi-card amber"><div class="kpi-title">En Firma Contrato</div><div class="kpi-value">{len(en_cont)}</div><div class="kpi-sub">Bandeja Juan Camilo</div></div>""", unsafe_allow_html=True)
with k4:
    st.markdown(f"""<div class="kpi-card emerald"><div class="kpi-title">Cupos Pendientes</div><div class="kpi-value">{int(cupos_pend)}</div><div class="kpi-sub">Personas por ingresar</div></div>""", unsafe_allow_html=True)
with k5:
    st.markdown(f"""<div class="kpi-card dark"><div class="kpi-title">Sin Analista GH</div><div class="kpi-value">{sin_asignar}</div><div class="kpi-sub">Por asignar responsable</div></div>""", unsafe_allow_html=True)

st.write("")

# ==============================================================================
# PESTAÑAS PRINCIPALES
# ==============================================================================
tab1, tab2, tab3, tab4 = st.tabs([
    "📊 Tablero y Priorización",
    "➕ Nueva Solicitud",
    "👩‍💼 Gestión Humana y Candidatos",
    "✍️ Contratación (Firma)"
])

# ------------------------------------------------------------------------------
# TAB 1: TABLERO GENERAL CON PRIORIZACIÓN POR FECHA DE SOLICITUD E INGRESO
# ------------------------------------------------------------------------------
with tab1:
    st.subheader("Tablero de Control Ordenado por Prioridad de Ingreso")
    
    if df_req.empty:
        st.info("Aún no hay requerimientos registrados. Crea el primero en la pestaña 'Nueva Solicitud'.")
    else:
        col_f1, col_f2, col_f3, col_f4 = st.columns(4)
        filtro_estado = col_f1.multiselect(
            "Estado",
            options=ESTADOS_REQ,
            default=["Activa", "Contratación", "En pausa"]
        )
        filtro_jefe = col_f2.multiselect(
            "Jefe de Zona",
            options=sorted(df_req["SOLICITANTE"].astype(str).unique())
        )
        filtro_analista = col_f3.multiselect(
            "Analista GH",
            options=sorted(df_req["ANALISTA_GH"].astype(str).unique())
        )
        filtro_ciudad = col_f4.text_input("Buscar Ciudad o Cliente", placeholder="Ej: Cali, Éxito...")

        df_vista = df_req.copy()
        if filtro_estado:
            df_vista = df_vista[df_vista["ESTADO"].isin(filtro_estado)]
        if filtro_jefe:
            df_vista = df_vista[df_vista["SOLICITANTE"].isin(filtro_jefe)]
        if filtro_analista:
            df_vista = df_vista[df_vista["ANALISTA_GH"].isin(filtro_analista)]
        if filtro_ciudad:
            mask = (
                df_vista["CIUDAD"].astype(str).str.contains(filtro_ciudad, case=False, na=False) |
                df_vista["CLIENTE"].astype(str).str.contains(filtro_ciudad, case=False, na=False)
            )
            df_vista = df_vista[mask]

        # Ordenar por urgencia de ingreso y luego por fecha más antigua de solicitud
        df_vista = df_vista.sort_values(by=["ORDEN_PRIO", "DIAS_PARA_INGRESO", "FECHA_SOLICITUD"], ascending=[True, True, True])

        cols_mostrar = [
            "PRIORIDAD", "ID_REQ", "FECHA_SOLICITUD", "FECHA_OBJETIVO", "DIAS_ABIERTA",
            "ESTADO", "SOLICITANTE", "CIUDAD", "CLIENTE", "CARGO", "VEHICULO",
            "CANTIDAD", "CONTRATADOS", "EN_FIRMA", "PENDIENTES", "ANALISTA_GH", "OBSERVACIONES"
        ]
        
        st.dataframe(
            df_vista[cols_mostrar],
            use_container_width=True,
            hide_index=True,
            column_config={
                "PRIORIDAD": st.column_config.TextColumn("Prioridad", width="medium"),
                "ID_REQ": st.column_config.TextColumn("ID", width="small"),
                "FECHA_SOLICITUD": st.column_config.TextColumn("F. Solicitud"),
                "FECHA_OBJETIVO": st.column_config.TextColumn("F. Planeada Ingreso"),
                "DIAS_ABIERTA": st.column_config.NumberColumn("Antigüedad", format="%d d"),
                "CANTIDAD": st.column_config.NumberColumn("Solic."),
                "CONTRATADOS": st.column_config.NumberColumn("Contr."),
                "EN_FIRMA": st.column_config.NumberColumn("Firma"),
                "PENDIENTES": st.column_config.NumberColumn("Pend."),
            }
        )

# ------------------------------------------------------------------------------
# TAB 2: FORMULARIO DE NUEVA SOLICITUD
# ------------------------------------------------------------------------------
with tab2:
    st.subheader("Radicar Nueva Solicitud de Personal")
    st.caption("Indica claramente la fecha planeada de ingreso para que Gestión Humana priorice el reclutamiento.")
    
    col_z1, col_z2, col_z3 = st.columns(3)
    jefes_lista = list(ESTRUCTURA_ZONAS.keys())
    idx_jefe = jefes_lista.index(user["nombre"]) if user["nombre"] in jefes_lista else 0
    
    solicitante = col_z1.selectbox("Jefe de Zona Solicitante *", jefes_lista, index=idx_jefe)
    regionales_disp = list(ESTRUCTURA_ZONAS[solicitante].keys())
    regional = col_z2.selectbox("Regional *", regionales_disp)
    ciudades_disp = ESTRUCTURA_ZONAS[solicitante][regional] + ["Otra ciudad"]
    ciudad_sel = col_z3.selectbox("Ciudad *", ciudades_disp)
    
    ciudad_final = ciudad_sel
    if ciudad_sel == "Otra ciudad":
        ciudad_final = st.text_input("Especifique el nombre de la ciudad *").strip().title()

    with st.form("form_nueva_solicitud", clear_on_submit=True):
        c_a, c_b, c_c = st.columns(3)
        cliente = c_a.selectbox("Cliente / Operación *", CLIENTES_MAESTRO)
        cargo = c_b.selectbox("Cargo Requerido *", CARGOS_MAESTRO)
        vehiculo = c_c.selectbox("Vehículo Requerido *", VEHICULOS_MAESTRO)
        
        c_d, c_e, c_f, c_g = st.columns(4)
        cantidad = c_d.number_input("Cantidad de personas *", min_value=1, max_value=50, value=1)
        contrato = c_e.selectbox("Tipo de Contrato *", CONTRATOS_MAESTRO)
        motivo = c_f.selectbox("Motivo de la Solicitud *", MOTIVOS_MAESTRO)
        fecha_obj = c_g.date_input("📅 Fecha planeada de ingreso *", value=date.today())
        
        c_h, c_i, c_j = st.columns(3)
        salario = c_h.number_input("Salario Base ($)", min_value=0, value=1423500, step=50000)
        rodamiento = c_i.number_input("Rodamiento Mensual ($)", min_value=0, value=350000, step=10000)
        aux_datos = c_j.number_input("Auxilio de Datos ($)", min_value=0, value=0, step=5000)
        
        observaciones = st.text_area(
            "Observaciones y Requisitos Específicos (Horarios, dirección almacén, pico y placa, parrilla/canastillas) *",
            placeholder="Ej: Horario de lunes a sábado 8am a 5pm, almacén Éxito Country, debe tener parrilla metálica..."
        )
        
        enviado = st.form_submit_button("✅ Radicar Requerimiento", type="primary", use_container_width=True)
        
        if enviado:
            if not ciudad_final or not observaciones.strip():
                st.error("Por favor completa la ciudad y las observaciones/horarios del servicio.")
            else:
                try:
                    nuevo_id = generar_nuevo_id(df_req, "REQ", "ID_REQ")
                    ahora = datetime.now().strftime("%Y-%m-%d %H:%M")
                    hoy = date.today().strftime("%Y-%m-%d")
                    
                    fila = [
                        nuevo_id, hoy, fecha_obj.strftime("%Y-%m-%d"), solicitante, regional,
                        ciudad_final, cliente, cargo, vehiculo, int(cantidad), float(salario),
                        float(rodamiento), float(aux_datos), contrato, motivo, "Sin asignar",
                        "Activa", observaciones.strip(), ahora
                    ]
                    enviar_post_apps_script({"action": "add_requerimiento", "row": fila})
                    limpiar_cache()
                    st.success(f"🎉 Requerimiento **{nuevo_id}** radicado exitosamente para **{ciudad_final}** (Ingreso planeado: {fecha_obj}).")
                    time.sleep(1.5)
                    st.rerun()
                except Exception as e:
                    st.error(f"No se pudo guardar: {e}")

# ------------------------------------------------------------------------------
# TAB 3: GESTIÓN HUMANA (ASIGNACIÓN, FECHAS Y CANDIDATOS)
# ------------------------------------------------------------------------------
with tab3:
    st.subheader("Gestión de Reclutamiento y Seguimiento de Candidatos")
    
    if df_req.empty:
        st.info("No hay requerimientos registrados.")
    else:
        opciones_req = df_req[df_req["ESTADO"] != "Cerrada"].sort_values(by=["ORDEN_PRIO", "DIAS_PARA_INGRESO"]).copy()
        if opciones_req.empty:
            opciones_req = df_req.copy()
            
        lista_ids = opciones_req["ID_REQ"].tolist()
        req_sel_id = st.selectbox(
            "Seleccione el Requerimiento a gestionar (ordenados por urgencia):",
            options=lista_ids,
            format_func=lambda x: (
                f"{opciones_req.loc[opciones_req['ID_REQ']==x, 'PRIORIDAD'].values[0]} | "
                f"{x} | {opciones_req.loc[opciones_req['ID_REQ']==x, 'CIUDAD'].values[0]} - "
                f"{opciones_req.loc[opciones_req['ID_REQ']==x, 'CLIENTE'].values[0]} "
                f"({opciones_req.loc[opciones_req['ID_REQ']==x, 'CONTRATADOS'].values[0]}/"
                f"{opciones_req.loc[opciones_req['ID_REQ']==x, 'CANTIDAD'].values[0]} cubiertos) - "
                f"Jefe: {opciones_req.loc[opciones_req['ID_REQ']==x, 'SOLICITANTE'].values[0]}"
            )
        )
        
        datos_actuales = df_req[df_req["ID_REQ"] == req_sel_id].iloc[0]
        
        with st.expander("📄 Detalle Completo de la Vacante y Fechas Clave", expanded=True):
            d1, d2, d3, d4 = st.columns(4)
            d1.markdown(f"**📅 Fecha Solicitud:** `{datos_actuales['FECHA_SOLICITUD']}`")
            d2.markdown(f"**🎯 Planeado Ingreso:** `{datos_actuales['FECHA_OBJETIVO']}`")
            d3.markdown(f"**🚦 Prioridad:** {datos_actuales['PRIORIDAD']}")
            d4.markdown(f"**👤 Jefe Solicitante:** {datos_actuales['SOLICITANTE']}")

            d5, d6, d7, d8 = st.columns(4)
            d5.markdown(f"**Cargo:** {datos_actuales['CARGO']}")
            d6.markdown(f"**Vehículo:** {datos_actuales['VEHICULO']}")
            d7.markdown(f"**Contrato:** {datos_actuales['CONTRATO']}")
            d8.markdown(f"**Cupos:** {datos_actuales['CONTRATADOS']} / {datos_actuales['CANTIDAD']} (Pend: {datos_actuales['PENDIENTES']})")

            d9, d10, d11, d12 = st.columns(4)
            d9.markdown(f"**Salario:** ${datos_actuales['SALARIO']:,.0f}")
            d10.markdown(f"**Rodamiento:** ${datos_actuales['RODAMIENTO']:,.0f}")
            d11.markdown(f"**Motivo:** {datos_actuales['MOTIVO']}")
            d12.markdown(f"**Analista GH:** {datos_actuales['ANALISTA_GH']}")
            st.info(f"**Observaciones:** {datos_actuales['OBSERVACIONES']}")

        col_izq, col_der = st.columns([1, 2])
        
        with col_izq:
            st.markdown("#### 1. Control del Requerimiento")
            with st.form("form_estado_req"):
                idx_ana = ANALISTAS_GH.index(datos_actuales["ANALISTA_GH"]) if datos_actuales["ANALISTA_GH"] in ANALISTAS_GH else 0
                nueva_analista = st.selectbox("Analista Responsable", ANALISTAS_GH, index=idx_ana)
                
                idx_est = ESTADOS_REQ.index(datos_actuales["ESTADO"]) if datos_actuales["ESTADO"] in ESTADOS_REQ else 0
                nuevo_estado = st.selectbox("Estado del Requerimiento", ESTADOS_REQ, index=idx_est)
                
                f_obj_actual = pd.to_datetime(datos_actuales["FECHA_OBJETIVO"], errors="coerce")
                f_obj_default = f_obj_actual.date() if not pd.isna(f_obj_actual) else date.today()
                nueva_fecha_obj = st.date_input("Reprogramar Fecha Planeada Ingreso", value=f_obj_default)

                nota_add = st.text_input("Agregar nota a observaciones")
                
                if st.form_submit_button("💾 Guardar Cambios", type="primary", use_container_width=True):
                    try:
                        obs_final = str(datos_actuales["OBSERVACIONES"])
                        if nota_add.strip():
                            obs_final += f" | [{date.today()}] {nota_add.strip()}"
                        ahora = datetime.now().strftime("%Y-%m-%d %H:%M")
                        
                        enviar_post_apps_script({
                            "action": "update_requerimiento",
                            "id_req": req_sel_id,
                            "analista_gh": nueva_analista,
                            "estado": nuevo_estado,
                            "fecha_objetivo": nueva_fecha_obj.strftime("%Y-%m-%d"),
                            "observaciones": obs_final,
                            "ultima_actualizacion": ahora
                        })
                        limpiar_cache()
                        st.success("Requerimiento actualizado.")
                        time.sleep(1)
                        st.rerun()
                    except Exception as e:
                        st.error(f"Error actualizando: {e}")

        with col_der:
            st.markdown("#### 2. Candidatos Postulados / Enviados")
            
            cands_req = df_cand[df_cand["ID_REQ"] == req_sel_id] if not df_cand.empty else pd.DataFrame(columns=COLS_CAND)
            if not cands_req.empty:
                st.dataframe(
                    cands_req[["ID_CAND", "NOMBRE_CANDIDATO", "CEDULA", "TELEFONO", "PLACA_VEHICULO", "ESTADO_CANDIDATO", "FECHA_INGRESO", "NOTAS_SEGUIMIENTO"]],
                    use_container_width=True,
                    hide_index=True
                )

                with st.expander("✏️ Actualizar Estado de un Candidato Existente"):
                    with st.form("form_editar_cand"):
                        ec1, ec2 = st.columns(2)
                        cand_edit_id = ec1.selectbox(
                            "Seleccione Candidato",
                            options=cands_req["ID_CAND"].tolist(),
                            format_func=lambda cid: f"{cid} - {cands_req.loc[cands_req['ID_CAND']==cid, 'NOMBRE_CANDIDATO'].values[0]}"
                        )
                        nuevo_est_cand = ec2.selectbox("Nuevo Estado", ESTADOS_CANDIDATO)
                        ec3, ec4 = st.columns(2)
                        nueva_f_ing = ec3.date_input("Fecha de Ingreso", value=date.today())
                        nueva_nota_c = ec4.text_input("Nota de actualización")

                        if st.form_submit_button("Actualizar Candidato", use_container_width=True):
                            try:
                                pasar_cont = (nuevo_est_cand == "Aprobado - Pasa a Contratación (Juan Camilo)")
                                enviar_post_apps_script({
                                    "action": "update_candidato_estado",
                                    "id_cand": cand_edit_id,
                                    "id_req": req_sel_id,
                                    "estado_candidato": nuevo_est_cand,
                                    "fecha_ingreso": nueva_f_ing.strftime("%Y-%m-%d"),
                                    "notas_seguimiento": nueva_nota_c,
                                    "pasar_req_a_contratacion": pasar_cont
                                })
                                limpiar_cache()
                                st.success("Estado del candidato actualizado.")
                                time.sleep(1)
                                st.rerun()
                            except Exception as e:
                                st.error(f"Error: {e}")
            else:
                st.warning("Aún no hay candidatos registrados para este requerimiento.")
                
            with st.expander("➕ Agregar Nuevo Candidato a este Requerimiento", expanded=cands_req.empty):
                with st.form("form_nuevo_cand", clear_on_submit=True):
                    cc1, cc2, cc3 = st.columns(3)
                    nom_cand = cc1.text_input("Nombre Completo *").strip().upper()
                    ced_cand = cc2.text_input("Cédula *").strip()
                    tel_cand = cc3.text_input("Teléfono / WhatsApp").strip()
                    
                    cc4, cc5, cc6 = st.columns(3)
                    placa_cand = cc4.text_input("Placa Vehículo").strip().upper()
                    est_cand = cc5.selectbox("Estado del Candidato", ESTADOS_CANDIDATO)
                    fec_ing = cc6.date_input("Fecha estimada ingreso", value=date.today())
                    notas_c = st.text_input("Notas (Ej: Enviado a jefe de zona, pendiente exámenes)")
                    
                    if st.form_submit_button("Registrar Candidato", type="primary", use_container_width=True):
                        if not nom_cand:
                            st.error("El nombre del candidato es obligatorio.")
                        else:
                            try:
                                id_c = generar_nuevo_id(df_cand, "CAN", "ID_CAND")
                                analista_reg = user["nombre"] if rol == "Gestión Humana" else datos_actuales["ANALISTA_GH"]
                                pasar_cont = (est_cand == "Aprobado - Pasa a Contratación (Juan Camilo)" and datos_actuales["ESTADO"] == "Activa")
                                
                                enviar_post_apps_script({
                                    "action": "add_candidato",
                                    "id_req": req_sel_id,
                                    "pasar_req_a_contratacion": pasar_cont,
                                    "row": [
                                        id_c, req_sel_id, date.today().strftime("%Y-%m-%d"),
                                        nom_cand, ced_cand, tel_cand, placa_cand,
                                        est_cand, fec_ing.strftime("%Y-%m-%d"), analista_reg, notas_c
                                    ]
                                })
                                limpiar_cache()
                                st.success(f"Candidato {nom_cand} registrado.")
                                time.sleep(1)
                                st.rerun()
                            except Exception as e:
                                st.error(f"Error registrando candidato: {e}")

# ------------------------------------------------------------------------------
# TAB 4: BANDEJA DE CONTRATACIÓN (JUAN CAMILO BERRÍO)
# ------------------------------------------------------------------------------
with tab4:
    st.subheader("✍️ Personal Listo para Firma de Contrato (Juan Camilo Berrío)")
    st.caption("Aquí aparecen automáticamente los candidatos que Gestión Humana marcó como 'Aprobado - Pasa a Contratación'.")
    
    if df_cand.empty:
        st.info("No hay candidatos en proceso de contratación.")
    else:
        en_proceso_firma = df_cand[
            df_cand["ESTADO_CANDIDATO"] == "Aprobado - Pasa a Contratación (Juan Camilo)"
        ].copy()
        
        if en_proceso_firma.empty:
            st.success("🎉 ¡Al día! No hay candidatos pendientes por firma de contrato en este momento.")
        else:
            en_proceso_firma = en_proceso_firma.merge(
                df_req[["ID_REQ", "CIUDAD", "CLIENTE", "CARGO", "CONTRATO", "SALARIO", "RODAMIENTO", "SOLICITANTE"]],
                on="ID_REQ",
                how="left"
            )
            
            st.dataframe(
                en_proceso_firma[[
                    "ID_CAND", "ID_REQ", "NOMBRE_CANDIDATO", "CEDULA", "TELEFONO",
                    "CIUDAD", "CLIENTE", "CARGO", "CONTRATO", "SALARIO", "RODAMIENTO", "FECHA_INGRESO"
                ]],
                use_container_width=True,
                hide_index=True
            )
            
            st.divider()
            st.markdown("#### Confirmar Firma e Ingreso del Trabajador")
            col_f_a, col_f_b, col_f_c = st.columns([2, 1, 1])
            
            cand_firmar = col_f_a.selectbox(
                "Seleccione candidato que ya firmó contrato:",
                options=en_proceso_firma["ID_CAND"].tolist(),
                format_func=lambda x: f"{x} - {en_proceso_firma.loc[en_proceso_firma['ID_CAND']==x, 'NOMBRE_CANDIDATO'].values[0]} ({en_proceso_firma.loc[en_proceso_firma['ID_CAND']==x, 'CLIENTE'].values[0]})"
            )
            fecha_real_ing = col_f_b.date_input("Fecha real de ingreso", value=date.today())
            accion_firma = col_f_c.selectbox("Resultado", ["Contratado (Ingresó)", "Desiste / No contesta"])
            
            if st.button("✅ Confirmar Estado de Contratación", type="primary"):
                try:
                    id_req_asociado = en_proceso_firma.loc[en_proceso_firma["ID_CAND"] == cand_firmar, "ID_REQ"].values[0]
                    cant_pedida = int(df_req.loc[df_req["ID_REQ"] == id_req_asociado, "CANTIDAD"].values[0])
                    ya_contratados = len(df_cand[(df_cand["ID_REQ"] == id_req_asociado) & (df_cand["ESTADO_CANDIDATO"] == "Contratado (Ingresó)")])
                    cerrar_automatico = (accion_firma == "Contratado (Ingresó)" and (ya_contratados + 1) >= cant_pedida)
                    
                    enviar_post_apps_script({
                        "action": "update_candidato_estado",
                        "id_cand": cand_firmar,
                        "id_req": id_req_asociado,
                        "estado_candidato": accion_firma,
                        "fecha_ingreso": fecha_real_ing.strftime("%Y-%m-%d"),
                        "pasar_req_a_contratacion": False,
                        "cerrar_req": cerrar_automatico
                    })
                    
                    if cerrar_automatico:
                        st.toast(f"¡Todos los cupos de {id_req_asociado} fueron cubiertos! Solicitud marcada como CERRADA.")
                        
                    limpiar_cache()
                    st.success("Estado actualizado correctamente.")
                    time.sleep(1.5)
                    st.rerun()
                except Exception as e:
                    st.error(f"Error confirmando contratación: {e}")
