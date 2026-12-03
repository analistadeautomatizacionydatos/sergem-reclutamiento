import streamlit as st
import pandas as pd
import gspread
from google.oauth2.service_account import Credentials
from datetime import datetime, date
import time

# ==============================================================================
# CONFIGURACIÓN DE PÁGINA Y ESTILOS
# ==============================================================================
st.set_page_config(
    page_title="SERGEM | Gestión de Requerimientos y Selección",
    page_icon="🚚",
    layout="wide",
    initial_sidebar_state="expanded"
)

st.markdown("""
<style>
    .metric-card {
        background-color: #f8f9fa;
        border-left: 4px solid #0d6efd;
        padding: 12px 16px;
        border-radius: 6px;
        box-shadow: 0 1px 3px rgba(0,0,0,0.08);
    }
    .stTabs [data-baseweb="tab-list"] {
        gap: 8px;
    }
    .stTabs [data-baseweb="tab"] {
        padding: 10px 20px;
        font-weight: 600;
    }
</style>
""", unsafe_allow_html=True)

# ==============================================================================
# CATÁLOGOS MAESTROS (Basados en reglas de negocio de SERGEM)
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
    "Administrativo / Gerencia": {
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

# Usuarios básicos para control de vista (puedes mover esto a secrets.toml en producción)
USUARIOS = {
    "jefe_john": {"nombre": "John Pulido", "rol": "Jefe de Zona", "pin": "1001"},
    "jefe_julieth": {"nombre": "Julieth Hernández", "rol": "Jefe de Zona", "pin": "1002"},
    "jefe_lukas": {"nombre": "Jahn Lukas", "rol": "Jefe de Zona", "pin": "1003"},
    "gh_carolina": {"nombre": "Carolina", "rol": "Gestión Humana", "pin": "2001"},
    "gh_mariajose": {"nombre": "María José", "rol": "Gestión Humana", "pin": "2002"},
    "cont_juancamilo": {"nombre": "Juan Camilo Berrío", "rol": "Contratación", "pin": "3001"},
    "admin": {"nombre": "Administrador SERGEM", "rol": "Administrador", "pin": "9999"}
}

# ==============================================================================
# CONEXIÓN A GOOGLE SHEETS
# ==============================================================================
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

@st.cache_resource
def conectar_gsheets():
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive"
    ]
    creds_dict = dict(st.secrets["gcp_service_account"])
    creds = Credentials.from_service_account_info(creds_dict, scopes=scopes)
    client = gspread.authorize(creds)
    sheet_id = st.secrets["SPREADSHEET_ID"]
    spreadsheet = client.open_by_key(sheet_id)
    
    # Verificar o crear pestañas automáticamente
    hojas_existentes = [ws.title for ws in spreadsheet.worksheets()]
    
    if "Requerimientos" not in hojas_existentes:
        ws_req = spreadsheet.add_worksheet(title="Requerimientos", rows=1000, cols=len(COLS_REQ))
        ws_req.append_row(COLS_REQ)
    else:
        ws_req = spreadsheet.worksheet("Requerimientos")
        
    if "Candidatos" not in hojas_existentes:
        ws_cand = spreadsheet.add_worksheet(title="Candidatos", rows=2000, cols=len(COLS_CAND))
        ws_cand.append_row(COLS_CAND)
    else:
        ws_cand = spreadsheet.worksheet("Candidatos")
        
    return ws_req, ws_cand

@st.cache_data(ttl=15)
def cargar_datos():
    ws_req, ws_cand = conectar_gsheets()
    data_req = ws_req.get_all_records()
    data_cand = ws_cand.get_all_records()
    
    df_req = pd.DataFrame(data_req) if data_req else pd.DataFrame(columns=COLS_REQ)
    df_cand = pd.DataFrame(data_cand) if data_cand else pd.DataFrame(columns=COLS_CAND)
    
    if not df_req.empty:
        df_req["CANTIDAD"] = pd.to_numeric(df_req["CANTIDAD"], errors="coerce").fillna(1).astype(int)
        df_req["SALARIO"] = pd.to_numeric(df_req["SALARIO"], errors="coerce").fillna(0)
        df_req["RODAMIENTO"] = pd.to_numeric(df_req["RODAMIENTO"], errors="coerce").fillna(0)
        
    return df_req, df_cand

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

# ==============================================================================
# AUTENTICACIÓN EN BARRA LATERAL
# ==============================================================================
if "usuario_actual" not in st.session_state:
    st.session_state.usuario_actual = None

with st.sidebar:
    st.title("🏢 SERGEM S.A.S.")
    st.caption("Portal de Requerimientos y Selección")
    st.divider()
    
    if st.session_state.usuario_actual is None:
        st.subheader("Iniciar Sesión")
        user_key = st.selectbox(
            "Seleccione su usuario",
            options=list(USUARIOS.keys()),
            format_func=lambda k: f"{USUARIOS[k]['nombre']} ({USUARIOS[k]['rol']})"
        )
        pin_input = st.text_input("PIN de acceso", type="password", max_chars=4)
        if st.button("Ingresar", use_container_width=True, type="primary"):
            if pin_input == USUARIOS[user_key]["pin"]:
                st.session_state.usuario_actual = USUARIOS[user_key]
                st.rerun()
            else:
                st.error("PIN incorrecto.")
        st.info("💡 **PINs de prueba:**\n- Jefes: `1001` a `1003`\n- Gestión Humana: `2001` / `2002`\n- Contratación: `3001`\n- Admin: `9999`")
        st.stop()
    else:
        user = st.session_state.usuario_actual
        st.success(f"👤 **{user['nombre']}**\n\nRol: `{user['rol']}`")
        if st.button("🔄 Actualizar datos", use_container_width=True):
            limpiar_cache()
            st.rerun()
        if st.button("🚪 Cerrar sesión", use_container_width=True):
            st.session_state.usuario_actual = None
            st.rerun()

# ==============================================================================
# CARGA DE DATOS PRINCIPAL
# ==============================================================================
try:
    df_req, df_cand = cargar_datos()
except Exception as e:
    st.error(f"Error conectando con Google Sheets. Verifica tus secrets: {e}")
    st.stop()

user = st.session_state.usuario_actual
rol = user["rol"]

# Calcular avances por requerimiento cruzando con Candidatos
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

# ==============================================================================
# MÉTRICAS SUPERIORES (KPIs)
# ==============================================================================
st.title("📋 Control de Requerimientos de Personal")

c1, c2, c3, c4, c5 = st.columns(5)
if not df_req.empty:
    activas = df_req[df_req["ESTADO"] == "Activa"]
    en_cont = df_req[df_req["ESTADO"] == "Contratación"]
    cupos_pend = df_req[df_req["ESTADO"].isin(["Activa", "Contratación"])]["PENDIENTES"].sum()
    sin_asignar = len(activas[activas["ANALISTA_GH"] == "Sin asignar"])
    
    c1.metric("Solicitudes Activas", len(activas))
    c2.metric("En Contratación (Firma)", len(en_cont))
    c3.metric("Cupos Pendientes por Cubrir", int(cupos_pend))
    c4.metric("Sin Analista Asignada", sin_asignar)
    c5.metric("Total Histórico", len(df_req))
else:
    c1.metric("Solicitudes Activas", 0)
    c2.metric("En Contratación", 0)
    c3.metric("Cupos Pendientes", 0)
    c4.metric("Sin Analista", 0)
    c5.metric("Total Histórico", 0)

st.divider()

# ==============================================================================
# PESTAÑAS PRINCIPALES SEGÚN FLUJO DE TRABAJO
# ==============================================================================
tab1, tab2, tab3, tab4 = st.tabs([
    "📊 Tablero de Seguimiento",
    "➕ Nueva Solicitud (Jefes)",
    "👩‍💼 Gestión Humana y Candidatos",
    "✍️ Bandeja Contratación (Juan Camilo)"
])

# ------------------------------------------------------------------------------
# TAB 1: TABLERO GENERAL DE SEGUIMIENTO
# ------------------------------------------------------------------------------
with tab1:
    st.subheader("Estado de Requerimientos en Tiempo Real")
    
    if df_req.empty:
        st.info("Aún no hay requerimientos registrados. Crea el primero en la pestaña 'Nueva Solicitud'.")
    else:
        col_f1, col_f2, col_f3, col_f4 = st.columns(4)
        filtro_estado = col_f1.multiselect(
            "Filtrar por Estado",
            options=ESTADOS_REQ,
            default=["Activa", "Contratación", "En pausa"]
        )
        filtro_jefe = col_f2.multiselect(
            "Jefe de Zona",
            options=sorted(df_req["SOLICITANTE"].unique())
        )
        filtro_analista = col_f3.multiselect(
            "Analista GH",
            options=sorted(df_req["ANALISTA_GH"].unique())
        )
        filtro_ciudad = col_f4.text_input("Buscar Ciudad o Cliente")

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

        cols_mostrar = [
            "ID_REQ", "FECHA_SOLICITUD", "DIAS_ABIERTA", "ESTADO", "SOLICITANTE",
            "CIUDAD", "CLIENTE", "CARGO", "VEHICULO", "CANTIDAD", "CONTRATADOS",
            "EN_FIRMA", "PENDIENTES", "ANALISTA_GH", "SALARIO", "RODAMIENTO", "OBSERVACIONES"
        ]
        
        st.dataframe(
            df_vista[cols_mostrar],
            use_container_width=True,
            hide_index=True,
            column_config={
                "ID_REQ": st.column_config.TextColumn("ID", width="small"),
                "DIAS_ABIERTA": st.column_config.NumberColumn("Días", format="%d d"),
                "CANTIDAD": st.column_config.NumberColumn("Solic."),
                "CONTRATADOS": st.column_config.NumberColumn("Contr."),
                "EN_FIRMA": st.column_config.NumberColumn("Firma"),
                "PENDIENTES": st.column_config.NumberColumn("Pend."),
                "SALARIO": st.column_config.NumberColumn("Salario", format="$%,d"),
                "RODAMIENTO": st.column_config.NumberColumn("Rodamiento", format="$%,d"),
            }
        )

# ------------------------------------------------------------------------------
# TAB 2: FORMULARIO DE NUEVA SOLICITUD (ESTANDARIZADO)
# ------------------------------------------------------------------------------
with tab2:
    st.subheader("Radicar Nueva Solicitud de Personal")
    st.caption("Todos los campos clave están estandarizados para evitar demoras en reclutamiento.")
    
    col_z1, col_z2, col_z3 = st.columns(3)
    
    # Si es Jefe de Zona, preselecciona su nombre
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
        fecha_obj = c_g.date_input("Fecha esperada de ingreso", value=date.today())
        
        c_h, c_i, c_j = st.columns(3)
        salario = c_h.number_input("Salario Base ($)", min_value=0, value=1423500, step=50000)
        rodamiento = c_i.number_input("Rodamiento Mensual ($)", min_value=0, value=350000, step=10000)
        aux_datos = c_j.number_input("Auxilio de Datos ($)", min_value=0, value=0, step=5000)
        
        observaciones = st.text_area(
            "Observaciones y Requisitos Específicos (Horarios, zona exacta, pico y placa, parrilla/canastillas, etc.) *",
            placeholder="Ej: Horario de lunes a sábado 8am a 5pm, almacén Éxito Country, debe tener parrilla metálica..."
        )
        
        enviado = st.form_submit_button("✅ Radicar Requerimiento", type="primary", use_container_width=True)
        
        if enviado:
            if not ciudad_final or not observaciones.strip():
                st.error("Por favor completa la ciudad y las observaciones/horarios del servicio.")
            else:
                ws_req, _ = conectar_gsheets()
                nuevo_id = generar_nuevo_id(df_req, "REQ", "ID_REQ")
                ahora = datetime.now().strftime("%Y-%m-%d %H:%M")
                hoy = date.today().strftime("%Y-%m-%d")
                
                fila = [
                    nuevo_id, hoy, fecha_obj.strftime("%Y-%m-%d"), solicitante, regional,
                    ciudad_final, cliente, cargo, vehiculo, int(cantidad), float(salario),
                    float(rodamiento), float(aux_datos), contrato, motivo, "Sin asignar",
                    "Activa", observaciones.strip(), ahora
                ]
                ws_req.append_row(fila)
                limpiar_cache()
                st.success(f"🎉 Requerimiento **{nuevo_id}** radicado exitosamente para **{ciudad_final}** ({cantidad} cupos).")
                time.sleep(1.5)
                st.rerun()

# ------------------------------------------------------------------------------
# TAB 3: GESTIÓN HUMANA (ASIGNACIÓN, ESTADOS Y CANDIDATOS)
# ------------------------------------------------------------------------------
with tab3:
    st.subheader("Gestión de Reclutamiento (Carolina y María José)")
    
    if df_req.empty:
        st.info("No hay requerimientos registrados.")
    else:
        # Selector de requerimiento a gestionar
        opciones_req = df_req[df_req["ESTADO"] != "Cerrada"].copy()
        if opciones_req.empty:
            opciones_req = df_req.copy()
            
        lista_ids = opciones_req["ID_REQ"].tolist()
        req_sel_id = st.selectbox(
            "Seleccione el Requerimiento a gestionar:",
            options=lista_ids,
            format_func=lambda x: (
                f"{x} | {opciones_req.loc[opciones_req['ID_REQ']==x, 'ESTADO'].values[0]} | "
                f"{opciones_req.loc[opciones_req['ID_REQ']==x, 'CIUDAD'].values[0]} - "
                f"{opciones_req.loc[opciones_req['ID_REQ']==x, 'CLIENTE'].values[0]} "
                f"({opciones_req.loc[opciones_req['ID_REQ']==x, 'CONTRATADOS'].values[0]}/"
                f"{opciones_req.loc[opciones_req['ID_REQ']==x, 'CANTIDAD'].values[0]} cubiertos) - "
                f"Jefe: {opciones_req.loc[opciones_req['ID_REQ']==x, 'SOLICITANTE'].values[0]}"
            )
        )
        
        datos_actuales = df_req[df_req["ID_REQ"] == req_sel_id].iloc[0]
        
        with st.expander("📄 Ver Detalle Completo de la Solicitud", expanded=True):
            d1, d2, d3, d4 = st.columns(4)
            d1.markdown(f"**Cargo:** {datos_actuales['CARGO']}")
            d2.markdown(f"**Vehículo:** {datos_actuales['VEHICULO']}")
            d3.markdown(f"**Contrato:** {datos_actuales['CONTRATO']}")
            d4.markdown(f"**Motivo:** {datos_actuales['MOTIVO']}")
            
            d5, d6, d7, d8 = st.columns(4)
            d5.markdown(f"**Salario:** ${datos_actuales['SALARIO']:,.0f}")
            d6.markdown(f"**Rodamiento:** ${datos_actuales['RODAMIENTO']:,.0f}")
            d7.markdown(f"**Solicitados:** {datos_actuales['CANTIDAD']}")
            d8.markdown(f"**Contratados:** {datos_actuales['CONTRATADOS']} (Pend: {datos_actuales['PENDIENTES']})")
            st.info(f"**Observaciones del Jefe:** {datos_actuales['OBSERVACIONES']}")

        col_izq, col_der = st.columns([1, 2])
        
        # Panel Izquierdo: Actualizar estado y analista del Requerimiento
        with col_izq:
            st.markdown("#### 1. Control del Requerimiento")
            with st.form("form_estado_req"):
                idx_ana = ANALISTAS_GH.index(datos_actuales["ANALISTA_GH"]) if datos_actuales["ANALISTA_GH"] in ANALISTAS_GH else 0
                nueva_analista = st.selectbox("Analista Responsable", ANALISTAS_GH, index=idx_ana)
                
                idx_est = ESTADOS_REQ.index(datos_actuales["ESTADO"]) if datos_actuales["ESTADO"] in ESTADOS_REQ else 0
                nuevo_estado = st.selectbox("Estado del Requerimiento", ESTADOS_REQ, index=idx_est)
                
                nota_add = st.text_input("Agregar nota a observaciones (opcional)")
                
                if st.form_submit_button("💾 Guardar Cambios del Requerimiento", use_container_width=True):
                    ws_req, _ = conectar_gsheets()
                    celda = ws_req.find(req_sel_id)
                    if celda:
                        fila_num = celda.row
                        obs_final = datos_actuales["OBSERVACIONES"]
                        if nota_add.strip():
                            obs_final += f" | [{date.today()}] {nota_add.strip()}"
                        ahora = datetime.now().strftime("%Y-%m-%d %H:%M")
                        
                        ws_req.update_cell(fila_num, COLS_REQ.index("ANALISTA_GH") + 1, nueva_analista)
                        ws_req.update_cell(fila_num, COLS_REQ.index("ESTADO") + 1, nuevo_estado)
                        ws_req.update_cell(fila_num, COLS_REQ.index("OBSERVACIONES") + 1, obs_final)
                        ws_req.update_cell(fila_num, COLS_REQ.index("ULTIMA_ACTUALIZACION") + 1, ahora)
                        limpiar_cache()
                        st.success("Requerimiento actualizado.")
                        time.sleep(1)
                        st.rerun()

        # Panel Derecho: Registro individual de candidatos
        with col_der:
            st.markdown("#### 2. Candidatos Postulados / Enviados para esta Vacante")
            
            cands_req = df_cand[df_cand["ID_REQ"] == req_sel_id] if not df_cand.empty else pd.DataFrame(columns=COLS_CAND)
            if not cands_req.empty:
                st.dataframe(
                    cands_req[["ID_CAND", "NOMBRE_CANDIDATO", "CEDULA", "TELEFONO", "PLACA_VEHICULO", "ESTADO_CANDIDATO", "FECHA_INGRESO", "NOTAS_SEGUIMIENTO"]],
                    use_container_width=True,
                    hide_index=True
                )
            else:
                st.warning("Aún no hay candidatos registrados para este requerimiento.")
                
            with st.expander("➕ Agregar Nuevo Candidato a este Requerimiento"):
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
                    
                    if st.form_submit_button("Registrar Candidato", type="primary"):
                        if not nom_cand:
                            st.error("El nombre del candidato es obligatorio.")
                        else:
                            ws_req, ws_cand = conectar_gsheets()
                            id_c = generar_nuevo_id(df_cand, "CAN", "ID_CAND")
                            analista_reg = user["nombre"] if rol == "Gestión Humana" else datos_actuales["ANALISTA_GH"]
                            
                            ws_cand.append_row([
                                id_c, req_sel_id, date.today().strftime("%Y-%m-%d"),
                                nom_cand, ced_cand, tel_cand, placa_cand,
                                est_cand, fec_ing.strftime("%Y-%m-%d"), analista_reg, notas_c
                            ])
                            
                            # Si el candidato pasa a contratación, actualizar estado del requerimiento automáticamente
                            if est_cand == "Aprobado - Pasa a Contratación (Juan Camilo)" and datos_actuales["ESTADO"] == "Activa":
                                celda = ws_req.find(req_sel_id)
                                if celda:
                                    ws_req.update_cell(celda.row, COLS_REQ.index("ESTADO") + 1, "Contratación")
                                    
                            limpiar_cache()
                            st.success(f"Candidato {nom_cand} registrado.")
                            time.sleep(1)
                            st.rerun()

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
            # Cruzar con info del requerimiento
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
                ws_req, ws_cand = conectar_gsheets()
                celda_c = ws_cand.find(cand_firmar)
                if celda_c:
                    ws_cand.update_cell(celda_c.row, COLS_CAND.index("ESTADO_CANDIDATO") + 1, accion_firma)
                    ws_cand.update_cell(celda_c.row, COLS_CAND.index("FECHA_INGRESO") + 1, fecha_real_ing.strftime("%Y-%m-%d"))
                    
                    # Verificar si con este ingreso se completaron todos los cupos del requerimiento
                    id_req_asociado = en_proceso_firma.loc[en_proceso_firma["ID_CAND"] == cand_firmar, "ID_REQ"].values[0]
                    cant_pedida = int(df_req.loc[df_req["ID_REQ"] == id_req_asociado, "CANTIDAD"].values[0])
                    ya_contratados = len(df_cand[(df_cand["ID_REQ"] == id_req_asociado) & (df_cand["ESTADO_CANDIDATO"] == "Contratado (Ingresó)")])
                    
                    if accion_firma == "Contratado (Ingresó)" and (ya_contratados + 1) >= cant_pedida:
                        celda_r = ws_req.find(id_req_asociado)
                        if celda_r:
                            ws_req.update_cell(celda_r.row, COLS_REQ.index("ESTADO") + 1, "Cerrada")
                            st.toast(f"¡Todos los cupos de {id_req_asociado} fueron cubiertos! Solicitud marcada como CERRADA.")
                            
                    limpiar_cache()
                    st.success("Estado actualizado correctamente.")
                    time.sleep(1.5)
                    st.rerun()
