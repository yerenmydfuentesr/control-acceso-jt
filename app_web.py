import base64
from datetime import datetime
import hashlib
import io
import json
import math
import os
from zoneinfo import ZoneInfo
import gspread
import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import requests
import streamlit as st
import streamlit.components.v1 as components

st.set_page_config(page_title="Control de Acceso Aduana - DTEER", page_icon="logo.png", layout="wide")

NOMBRE_EMPRESA = "J&T EXPRESS PERÚ S.A.C."
SUBTITULO = "CONTROL DE ACCESO ADUANA - DTEER"
SEDE = "Almacén Central - Garita de Control"
COLOR_ROJO = "#D32F2F"
ZONA_PERU = ZoneInfo("America/Lima")

def ahora_peru():
    return datetime.now(ZONA_PERU)

st.markdown(f"""
    <style>
    .block-container {{ padding-top: 1.2rem !important; max-width: 100% !important; padding-left: 2rem !important; padding-right: 2rem !important; }}
    div.stButton > button:first-child {{ background-color: {COLOR_ROJO}; color: white; font-weight: bold; border-radius: 6px; border: none; }}
    .kpi-card {{ background-color: #1E293B; border-left: 5px solid {COLOR_ROJO}; padding: 12px 18px; border-radius: 8px; color: white; text-align: center; }}
    .kpi-num {{ font-size: 28px; font-weight: 900; color: #FFFFFF; margin: 0; }}
    .kpi-lbl {{ font-size: 12px; color: #CBD5E1; text-transform: uppercase; margin: 2px 0 0 0; }}
    table.tabla-jt {{ width: 100%; border-collapse: collapse; margin: 12px 0; font-size: 13px; background-color: #1E293B; color: #F8FAFC; border-radius: 8px; overflow: hidden; }}
    table.tabla-jt th {{ background-color: {COLOR_ROJO}; color: white; padding: 9px 6px; text-align: center; }}
    table.tabla-jt td {{ padding: 7px 6px; border-bottom: 1px solid #334155; text-align: center; }}
    table.tabla-jt a {{ color: #60A5FA; font-weight: bold; text-decoration: none; }}
    </style>
""", unsafe_allow_html=True)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

def hash_clave(clave):
    return hashlib.sha256(clave.encode("utf-8")).hexdigest()

@st.cache_resource
def conectar_google():
    json_str = base64.b64decode(st.secrets["JSON_BASE64"]).decode("utf-8")
    creds_dict = json.loads(json_str)
    gc = gspread.service_account_from_dict(creds_dict)
    return gc.open_by_key(st.secrets["SHEET_ID"])

sh = conectar_google()

def subir_a_drive(archivo_subido, prefijo):
    if archivo_subido is None:
        return ""
    if "SUPABASE_URL" not in st.secrets or "SUPABASE_KEY" not in st.secrets:
        st.error("⚠️ Faltan SUPABASE_URL o SUPABASE_KEY en los Secrets de Streamlit Cloud.")
        return ""
    ext = os.path.splitext(archivo_subido.name)[1].lower()
    nombre_archivo = f"{prefijo}_{ahora_peru().strftime('%Y%m%d_%H%M%S')}{ext}"
    base_url = st.secrets["SUPABASE_URL"].strip().rstrip("/")
    api_key = st.secrets["SUPABASE_KEY"].strip()
    headers = {
        "Authorization": f"Bearer {api_key}",
        "apikey": api_key
    }
    requests.post(f"{base_url}/storage/v1/bucket", headers={**headers, "Content-Type": "application/json"}, json={"id": "documentos", "name": "documentos", "public": True})
    url_subida = f"{base_url}/storage/v1/object/documentos/{nombre_archivo}"
    headers_upload = {
        **headers,
        "Content-Type": archivo_subido.type or "application/octet-stream",
        "x-upsert": "true"
    }
    resp = requests.post(url_subida, headers=headers_upload, data=archivo_subido.getvalue())
    if resp.status_code in (200, 201):
        return f"{base_url}/storage/v1/object/public/documentos/{nombre_archivo}"
    else:
        st.error(f"❌ Error Supabase ({resp.status_code}): {resp.text}")
        return ""

@st.cache_data(ttl=30)
def leer_hoja(nombre_hoja, columnas_defecto):
    try:
        ws = sh.worksheet(nombre_hoja)
    except gspread.exceptions.WorksheetNotFound:
        ws = sh.add_worksheet(title=nombre_hoja, rows=1000, cols=len(columnas_defecto))
    datos = ws.get_all_values()
    if not datos:
        ws.append_row(columnas_defecto, table_range="A1")
        return []
    return datos[1:]

def agregar_fila(nombre_hoja, fila):
    ws = sh.worksheet(nombre_hoja)
    ws.append_row([str(x) for x in fila], table_range="A1")
    leer_hoja.clear()

def actualizar_celda(nombre_hoja, num_fila_excel, col_idx, valor):
    ws = sh.worksheet(nombre_hoja)
    ws.update_cell(num_fila_excel, col_idx, str(valor))
    leer_hoja.clear()

def calcular_permanencia(ingreso_str, salida_str):
    try:
        t_in = datetime.strptime(ingreso_str, "%Y-%m-%d %H:%M:%S")
        t_out = datetime.strptime(salida_str, "%Y-%m-%d %H:%M:%S") if salida_str else ahora_peru().replace(tzinfo=None)
        mins = max(0, int((t_out - t_in).total_seconds() // 60))
        return f"{mins // 60}h {mins % 60}m"
    except Exception:
        return "-"

def generar_excel_corporativo(titulo_reporte, columnas, filas):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = titulo_reporte[:30]
    ultima_col = get_column_letter(len(columnas))

    fill_rojo = PatternFill(start_color="D32F2F", end_color="D32F2F", fill_type="solid")
    fill_sub = PatternFill(start_color="B71C1C", end_color="B71C1C", fill_type="solid")
    fill_zebra = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    borde = Border(left=Side(style="thin", color="CBD5E1"), right=Side(style="thin", color="CBD5E1"), top=Side(style="thin", color="CBD5E1"), bottom=Side(style="thin", color="CBD5E1"))

    ws.merge_cells(f"A1:{ultima_col}1")
    ws["A1"] = NOMBRE_EMPRESA
    ws["A1"].font = Font(name="Calibri", size=15, bold=True, color="FFFFFF")
    ws["A1"].fill = fill_rojo
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 32

    ws.merge_cells(f"A2:{ultima_col}2")
    ws["A2"] = f"{SUBTITULO}  |  {SEDE}  |  Emitido: {ahora_peru().strftime('%d/%m/%Y %H:%M')}"
    ws["A2"].font = Font(name="Calibri", size=10, bold=True, color="FFCDD2")
    ws["A2"].fill = fill_sub
    ws["A2"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 20

    ruta_logo = os.path.join(BASE_DIR, "logo.png")
    if os.path.exists(ruta_logo):
        try:
            img = XLImage(ruta_logo)
            img.width, img.height = 95, 42
            ws.add_image(img, "A1")
        except Exception:
            pass

    ws.row_dimensions[4].height = 24
    for idx, col_name in enumerate(columnas, 1):
        c = ws.cell(row=4, column=idx, value=col_name)
        c.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        c.fill = fill_rojo
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = borde

    for r_idx, fila in enumerate(filas, 5):
        ws.row_dimensions[r_idx].height = 20
        for c_idx, val in enumerate(fila, 1):
            c = ws.cell(row=r_idx, column=c_idx, value=val if val is not None else "")
            c.font = Font(name="Calibri", size=9, color="1E293B")
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = borde
            if r_idx % 2 == 0:
                c.fill = fill_zebra

    for c_idx in range(1, len(columnas) + 1):
        col_letra = get_column_letter(c_idx)
        anchos = [len(str(ws.cell(row=r, column=c_idx).value or "")) for r in range(4, len(filas) + 5)]
        ws.column_dimensions[col_letra].width = min(max(anchos) + 5, 45)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

def mostrar_tabla_paginada(columnas, filas, key_pag, col_link_idx=None, por_hoja=30):
    total_reg = len(filas)
    total_hojas = max(1, math.ceil(total_reg / por_hoja))
    cp1, cp2 = st.columns([3, 1.2])
    cp1.caption(f"Mostrando registros ordenados del más reciente al más antiguo | Total: **{total_reg}** registros (**{total_hojas}** hoja(s) de {por_hoja})")
    if total_hojas > 1:
        hoja_actual = cp2.number_input(f"📄 Hoja (1 a {total_hojas}):", min_value=1, max_value=total_hojas, value=1, step=1, key=key_pag)
    else:
        hoja_actual = 1

    inicio = (hoja_actual - 1) * por_hoja
    fin = inicio + por_hoja
    filas_pagina = filas[inicio:fin]

    encabezado = "".join([f"<th>{c}</th>" for c in columnas])
    cuerpo = ""
    for f in filas_pagina:
        celdas = []
        for idx, v in enumerate(f):
            txt = v if v is not None else ""
            if col_link_idx is not None and idx == col_link_idx and str(txt).startswith("http"):
                celdas.append(f"<td><a href='{txt}' target='_blank'>📎 Ver Doc</a></td>")
            elif col_link_idx is not None and idx == col_link_idx:
                celdas.append("<td>No</td>")
            else:
                celdas.append(f"<td>{txt}</td>")
        cuerpo += f"<tr>{''.join(celdas)}</tr>"
    st.markdown(f"<table class='tabla-jt'><thead><tr>{encabezado}</tr></thead><tbody>{cuerpo}</tbody></table>", unsafe_allow_html=True)

COLS_DB_U = ["ID", "Usuario", "Nombre", "Clave", "Rol", "Activo"]
COLS_DB_T = ["ID", "Turno", "Horario"]
COLS_DB_P = ["ID", "DNI", "Nombre", "Tipo", "Empresa", "Área", "Motivo", "SCTR", "Adjunto", "Obs", "Ingreso", "Salida", "Guardia", "Estado"]
COLS_DB_V = ["ID", "Placa", "Conductor", "DNI", "Licencia", "Empresa", "Guía", "Prec_In", "Prec_Out", "Rampa", "Docs", "Adjunto", "Motivo", "Obs", "Ingreso", "Salida", "Guardia", "Estado"]

usuarios_raw = leer_hoja("usuarios", COLS_DB_U)
if not any(len(u) > 1 and u[1] == "admin" for u in usuarios_raw):
    agregar_fila("usuarios", [1, "admin", "Administrador J&T", hash_clave("jt2026"), "Administrador", "Sí"])
    usuarios_raw = leer_hoja("usuarios", COLS_DB_U)

turnos_raw = leer_hoja("turnos", COLS_DB_T)
if not turnos_raw:
    agregar_fila("turnos", [1, "Turno Día", "09:00 - 18:00"])
    agregar_fila("turnos", [2, "Turno Tarde", "14:00 - 22:00"])
    agregar_fila("turnos", [3, "Turno Noche", "22:00 - 06:00"])
    turnos_raw = leer_hoja("turnos", COLS_DB_T)

personal_raw = leer_hoja("personal", COLS_DB_P)
vehiculos_raw = leer_hoja("vehiculos", COLS_DB_V)

if "usuario_logueado" not in st.session_state:
    ruta_logo_login = os.path.join(BASE_DIR, "logo.png")
    bg_logo_css = ""
    if os.path.exists(ruta_logo_login):
        with open(ruta_logo_login, "rb") as f_img:
            logo_b64 = base64.b64encode(f_img.read()).decode()
        bg_logo_css = f"""
        .stApp::before {{
            content: "";
            position: fixed;
            top: 0; left: 0; width: 100vw; height: 100vh;
            background-image: url("data:image/png;base64,{logo_b64}");
            background-repeat: no-repeat;
            background-position: center center;
            background-size: cover;
            opacity: 0.45;
            pointer-events: none;
            z-index: 0;
        }}
        """

    st.markdown(f"""
        <style>
        {bg_logo_css}
        .block-container {{
            display: flex;
            flex-direction: column;
            justify-content: center;
            min-height: 88vh;
            position: relative;
            z-index: 1;
        }}
        div[data-testid="stForm"] {{
            background-color: rgba(15, 23, 42, 0.90);
            border: 1px solid #334155;
            border-top: 5px solid {COLOR_ROJO};
            border-radius: 12px;
            padding: 28px 32px;
            box-shadow: 0 12px 32px rgba(0, 0, 0, 0.70);
            backdrop-filter: blur(6px);
        }}
        </style>
        <div style="max-width: 460px; margin: 0 auto 14px auto; background-color:{COLOR_ROJO}; padding:18px 22px; border-radius:10px; color:white; text-align:center; box-shadow: 0 6px 18px rgba(0,0,0,0.4);">
            <h1 style="margin:0; color:white; font-size:26px; font-weight:900; letter-spacing:0.5px;">{NOMBRE_EMPRESA}</h1>
            <p style="margin:4px 0 0 0; color:#FFCDD2; font-size:12px; font-weight:600;">{SUBTITULO} | INICIO DE SESIÓN</p>
        </div>
    """, unsafe_allow_html=True)

    _, col_login, _ = st.columns([1.3, 1.4, 1.3])
    with col_login.form("form_login"):
        st.subheader("🔐 Acceso al Sistema")
        u_in = st.text_input("Usuario:")
        c_in = st.text_input("Contraseña:", type="password")
        if st.form_submit_button("Ingresar al Sistema", use_container_width=True):
            encontrado = next((u for u in usuarios_raw if len(u) >= 6 and u[1] == u_in.strip().lower() and u[3] == hash_clave(c_in.strip())), None)
            if encontrado:
                if encontrado[5] == "Sí":
                    st.session_state["usuario_logueado"] = encontrado[1]
                    st.session_state["nombre_logueado"] = encontrado[2]
                    st.session_state["rol_logueado"] = encontrado[4]
                    st.rerun()
                else:
                    st.error("Este usuario está desactivado. Contacta al Administrador.")
            else:
                st.error("Usuario o contraseña incorrectos.")
    st.stop()

components.html(f"""
    <div style="background-color:{COLOR_ROJO}; padding:18px 30px; border-radius:10px; color:white; width:100%; display:flex; align-items:center; justify-content:space-between; box-sizing:border-box; font-family:'Segoe UI', sans-serif;">
        <div style="flex:1; text-align:left; font-size:22px; font-weight:800; line-height:1.15;">{SUBTITULO}</div>
        <div style="flex:2; text-align:center;">
            <h1 style="margin:0; color:white; font-size:36px; font-weight:900; letter-spacing:1px;">{NOMBRE_EMPRESA}</h1>
            <p style="margin:4px 0 0 0; color:#FFCDD2; font-size:14px;">{SEDE}</p>
        </div>
        <div style="flex:1; text-align:right;">
            <div id="reloj-hora" style="font-size:30px; font-weight:900; line-height:1.1;">--:--:--</div>
            <div id="reloj-fecha" style="font-size:14px; color:#FFCDD2; font-weight:600; margin-top:4px;">--/--/----</div>
        </div>
    </div>
    <script>
        function actualizarReloj() {{
            const ahora = new Date();
            document.getElementById('reloj-hora').textContent = ahora.toLocaleTimeString('es-PE', {{timeZone: 'America/Lima', hour12: false}});
            document.getElementById('reloj-fecha').textContent = ahora.toLocaleDateString('es-PE', {{timeZone: 'America/Lima', weekday:'long', year:'numeric', month:'2-digit', day:'2-digit'}}).toUpperCase();
        }}
        setInterval(actualizarReloj, 1000);
        actualizarReloj();
    </script>
""", height=118)

es_observador = st.session_state["rol_logueado"] == "Observador"
lista_turnos_opciones = [f"{t[1]} ({t[2]})" for t in turnos_raw if len(t) >= 3]

cg1, cg2, ck1, ck2, ck3, ck4, cg_out = st.columns([1.3, 1.4, 0.95, 0.95, 0.95, 0.95, 0.8])
cg1.info(f"👤 **{st.session_state['nombre_logueado']}**\n({st.session_state['rol_logueado']})")
if not es_observador:
    turno_sel = cg2.selectbox("Turno (8 horas):", lista_turnos_opciones, key="turno_guardia")
    guardia_actual = f"{st.session_state['nombre_logueado']} - {turno_sel}"
else:
    cg2.warning("👁️ Modo Consulta\n(Solo lectura y Excel)")
    guardia_actual = ""

if cg_out.button("🚪 Salir", key="btn_logout"):
    for k in ["usuario_logueado", "nombre_logueado", "rol_logueado"]: st.session_state.pop(k, None)
    st.rerun()

hoy = ahora_peru().strftime("%Y-%m-%d")
aforo_p = sum(1 for r in personal_raw if len(r) > 13 and r[13] == "EN ALMACÉN")
aforo_v = sum(1 for r in vehiculos_raw if len(r) > 17 and r[17] == "EN ALMACÉN")
hoy_p = sum(1 for r in personal_raw if len(r) > 10 and r[10].startswith(hoy))
hoy_v = sum(1 for r in vehiculos_raw if len(r) > 14 and r[14].startswith(hoy))

ck1.markdown(f"<div class='kpi-card'><p class='kpi-num'>{aforo_p}</p><p class='kpi-lbl'>👤 Personas Adentro</p></div>", unsafe_allow_html=True)
ck2.markdown(f"<div class='kpi-card'><p class='kpi-num'>{aforo_v}</p><p class='kpi-lbl'>🚛 Vehículos Adentro</p></div>", unsafe_allow_html=True)
ck3.markdown(f"<div class='kpi-card'><p class='kpi-num'>{hoy_p}</p><p class='kpi-lbl'>Ingresos Pers. Hoy</p></div>", unsafe_allow_html=True)
ck4.markdown(f"<div class='kpi-card'><p class='kpi-num'>{hoy_v}</p><p class='kpi-lbl'>Ingresos Veh. Hoy</p></div>", unsafe_allow_html=True)

st.write("")
if st.session_state["rol_logueado"] == "Administrador":
    tab1, tab2, tab3 = st.tabs(["👤 Personal y Visitas", "🚛 Control Vehicular", "🔐 Gestión de Usuarios y Turnos"])
else:
    tab1, tab2 = st.tabs(["👤 Personal y Visitas", "🚛 Control Vehicular"])
    tab3 = None

with tab1:
    if not es_observador:
        col_b1, col_b2 = st.columns([3, 1])
        dni_buscar = col_b1.text_input("DNI / CE * (Escribe el DNI y pulsa Buscar para autocompletar si ya vino antes)", key="p_dni_in")
        if col_b2.button("🔍 Autocompletar DNI", key="btn_auto_dni"):
            prev = next((r for r in reversed(personal_raw) if len(r) > 5 and r[1] == dni_buscar.strip()), None)
            if prev:
                st.session_state["p_nom"], st.session_state["p_tip"], st.session_state["p_emp"], st.session_state["p_are"] = prev[2], prev[3], prev[4], prev[5]
                st.success("Datos previos cargados.")
            else:
                st.info("DNI nuevo, completa los datos abajo.")

        p_file = st.file_uploader("📎 Adjuntar SCTR / DNI / Documento (PDF, JPG, PNG)", type=["pdf", "png", "jpg", "jpeg"], key="file_p")

        with st.form("form_personal", clear_on_submit=True):
            c1, c2, c3 = st.columns(3)
            p_nombre = c1.text_input("Nombre Completo *", value=st.session_state.get("p_nom", ""))
            tipos_p = ["Empleado", "Contratista", "Visita", "Inspector/Aduanas"]
            idx_tp = tipos_p.index(st.session_state["p_tip"]) if st.session_state.get("p_tip") in tipos_p else 0
            p_tipo = c2.selectbox("Tipo", tipos_p, index=idx_tp)
            p_empresa = c3.text_input("Empresa", value=st.session_state.get("p_emp", ""))
            c4, c5, c6, c7 = st.columns([2, 2, 2, 1])
            p_area = c4.text_input("Área", value=st.session_state.get("p_are", ""))
            p_motivo = c5.text_input("Motivo")
            p_obs = c6.text_input("Observaciones / Equipos")
            p_sctr = c7.checkbox("SCTR Vigente", value=True)
            if st.form_submit_button("Registrar Ingreso"):
                if dni_buscar.strip() and p_nombre.strip():
                    ahora = ahora_peru().strftime("%Y-%m-%d %H:%M:%S")
                    link_doc = subir_a_drive(p_file, f"SCTR_{dni_buscar.strip()}")
                    nuevo_id = len(personal_raw) + 1
                    agregar_fila("personal", [nuevo_id, dni_buscar.strip(), p_nombre.strip(), p_tipo, p_empresa.strip(), p_area.strip(), p_motivo.strip(), "Sí" if p_sctr else "No", link_doc, p_obs.strip(), ahora, "", guardia_actual, "EN ALMACÉN"])
                    for k in ["p_nom", "p_tip", "p_emp", "p_are"]: st.session_state.pop(k, None)
                    st.success(f"Ingreso registrado por {st.session_state['nombre_logueado']}")
                    st.rerun()
                else:
                    st.warning("DNI y Nombre son obligatorios.")

        en_almacen_p = [(idx + 2, r) for idx, r in enumerate(personal_raw) if len(r) > 13 and r[13] == "EN ALMACÉN"]
        if en_almacen_p:
            st.markdown("### ⏱ Registrar Salida Automática")
            opciones_p = {"-- Selecciona una persona para darle salida --": None}
            for fila_num, r in sorted(en_almacen_p, key=lambda x: x[1][10], reverse=True):
                opciones_p[f"ID {r[0]} | {r[1]} - {r[2]} (Ingresó: {r[10]})"] = (fila_num, r)
            cs1, cs2, cs3 = st.columns([3, 2, 1])
            sel_p = cs1.selectbox("Persona en almacén:", list(opciones_p.keys()), key="sel_p")
            obs_sal_p = cs2.text_input("Novedad de salida (opcional):", key="obs_sp")
            if cs3.button("Marcar Salida", key="btn_sp"):
                if opciones_p[sel_p] is None:
                    st.warning("⚠️ Primero debes seleccionar una persona de la lista para poder darle salida.")
                else:
                    fila_num, reg = opciones_p[sel_p]
                    hora_sal = ahora_peru().strftime("%Y-%m-%d %H:%M:%S")
                    nota = f"{reg[9]} [Sal por {st.session_state['usuario_logueado']}: {obs_sal_p}]".strip() if obs_sal_p else f"{reg[9]} [Sal por {st.session_state['usuario_logueado']}]".strip()
                    actualizar_celda("personal", fila_num, 10, nota)
                    actualizar_celda("personal", fila_num, 12, hora_sal)
                    actualizar_celda("personal", fila_num, 14, "RETIRADO")
                    st.rerun()

    st.markdown("### 🔎 Búsqueda y Filtro por Rango de Fechas")
    cf1, cf2, cf3, cf4, cf5, cf6 = st.columns([2, 1.1, 1.1, 0.8, 0.8, 1])
    filtro_p = cf1.text_input("Buscar (DNI, Nombre o Empresa):", key="fp")
    f_desde_p = cf2.date_input("📅 Desde:", value=ahora_peru().date(), key="fd_p")
    f_hasta_p = cf3.date_input("📅 Hasta:", value=ahora_peru().date(), key="fh_p")
    if cf4.button("✅ Aceptar", key="btn_fp_ok"):
        if f_desde_p > f_hasta_p:
            st.warning("La fecha 'Desde' no puede ser mayor que 'Hasta'.")
        else:
            st.session_state["rango_p_activo"] = (f_desde_p.strftime("%Y-%m-%d"), f_hasta_p.strftime("%Y-%m-%d"))
    if cf5.button("🔄 Ver Todo", key="btn_fp_all"):
        st.session_state.pop("rango_p_activo", None)
    solo_adentro_p = cf6.checkbox("Solo EN ALMACÉN", key="sap")

    rango_p = st.session_state.get("rango_p_activo")
    if rango_p:
        st.info(f"📅 Mostrando ingresos desde **{rango_p[0]}** hasta **{rango_p[1]}** (Pulsa **Ver Todo** para quitar el filtro).")

    filas_p = []
    personal_ordenado = sorted([r for r in personal_raw if len(r) >= 14], key=lambda x: x[10], reverse=True)
    for r in personal_ordenado:
        if solo_adentro_p and r[13] != "EN ALMACÉN": continue
        if rango_p:
            fecha_reg_p = r[10][:10]
            if not (rango_p[0] <= fecha_reg_p <= rango_p[1]): continue
        if filtro_p and filtro_p.lower() not in f"{r[1]} {r[2]} {r[4]}".lower(): continue
        perm = calcular_permanencia(r[10], r[11])
        link_val = r[8] if not es_observador else ("Sí" if r[8] else "No")
        filas_p.append((r[0], r[1], r[2], r[3], r[4], r[5], r[6], r[7], link_val, r[10], r[11], perm, r[9], r[12], r[13]))

    cols_p = ["ID", "DNI", "Nombre", "Tipo", "Empresa", "Área", "Motivo", "SCTR", "Adjunto", "Ingreso", "Salida", "Tiempo", "Obs.", "Autorizado por", "Estado"]
    if filas_p:
        mostrar_tabla_paginada(cols_p, filas_p, key_pag="pag_p", col_link_idx=8, por_hoja=30)
        sufijo_p = f"{rango_p[0]}_al_{rango_p[1]}" if rango_p else hoy
        st.download_button("📥 Descargar Reporte Excel Oficial (.xlsx)", generar_excel_corporativo("Control Personal", cols_p, filas_p), f"Reporte_Personal_JT_{sufijo_p}.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="dl_p")
    else:
        st.info("No hay registros que coincidan con los filtros seleccionados.")

with tab2:
    if not es_observador:
        cv1, cv2 = st.columns([3, 1])
        placa_buscar = cv1.text_input("Placa * (Escribe la placa y pulsa Buscar para autocompletar datos frecuentes)", key="v_placa_in")
        if cv2.button("🔍 Autocompletar Placa", key="btn_auto_placa"):
            prev_v = next((r for r in reversed(vehiculos_raw) if len(r) > 5 and r[1] == placa_buscar.strip().upper()), None)
            if prev_v:
                st.session_state["v_con"], st.session_state["v_dni"], st.session_state["v_lic"], st.session_state["v_emp"] = prev_v[2], prev_v[3], prev_v[4], prev_v[5]
                st.success("Datos previos de la unidad cargados.")
            else:
                st.info("Placa nueva, completa los datos abajo.")

        v_file = st.file_uploader("📎 Adjuntar SOAT / Rev. Técnica / Guía (PDF, JPG, PNG)", type=["pdf", "png", "jpg", "jpeg"], key="file_v")

        with st.form("form_vehiculos", clear_on_submit=True):
            c1, c2, c3, c4 = st.columns(4)
            v_conductor = c1.text_input("Conductor *", value=st.session_state.get("v_con", ""))
            v_dni = c2.text_input("DNI Conductor", value=st.session_state.get("v_dni", ""))
            v_licencia = c3.text_input("N° Licencia", value=st.session_state.get("v_lic", ""))
            v_empresa = c4.text_input("Emp. Transporte", value=st.session_state.get("v_emp", ""))
            c5, c6, c7, c8, c9 = st.columns([1.5, 1.5, 1.3, 1.5, 1.2])
            v_guia = c5.text_input("N° Guía")
            v_precinto = c6.text_input("N° Precinto Ingreso")
            v_rampa = c7.selectbox("Rampa / Bahía", ["Patio", "Rampa 1", "Rampa 2", "Rampa 3", "Rampa 4", "Aduanas"])
            v_motivo = c8.selectbox("Motivo", ["Carga", "Descarga", "Tránsito", "Particular"])
            v_docs = c9.checkbox("SOAT / Rev. Téc. OK", value=True)
            v_obs = st.text_input("Observaciones de Ingreso")
            if st.form_submit_button("Registrar Vehículo"):
                if placa_buscar.strip() and v_conductor.strip():
                    ahora = ahora_peru().strftime("%Y-%m-%d %H:%M:%S")
                    link_doc_v = subir_a_drive(v_file, f"SOAT_{placa_buscar.strip().upper()}")
                    nuevo_id_v = len(vehiculos_raw) + 1
                    agregar_fila("vehiculos", [nuevo_id_v, placa_buscar.strip().upper(), v_conductor.strip(), v_dni.strip(), v_licencia.strip().upper(), v_empresa.strip(), v_guia.strip(), v_precinto.strip(), "", v_rampa, "Sí" if v_docs else "No", link_doc_v, v_motivo, v_obs.strip(), ahora, "", guardia_actual, "EN ALMACÉN"])
                    for k in ["v_con", "v_dni", "v_lic", "v_emp"]: st.session_state.pop(k, None)
                    st.success(f"Vehículo registrado por {st.session_state['nombre_logueado']}")
                    st.rerun()
                else:
                    st.warning("Placa y Conductor son obligatorios.")

        en_almacen_v = [(idx + 2, r) for idx, r in enumerate(vehiculos_raw) if len(r) > 17 and r[17] == "EN ALMACÉN"]
        if en_almacen_v:
            st.markdown("### ⏱ Registrar Salida Automática Vehicular")
            opciones_v = {"-- Selecciona un vehículo para darle salida --": None}
            for fila_num, r in sorted(en_almacen_v, key=lambda x: x[1][14], reverse=True):
                opciones_v[f"ID {r[0]} | {r[1]} - {r[2]} (Ingresó: {r[14]})"] = (fila_num, r)
            vs1, vs2, vs3, vs4 = st.columns([2.5, 1.5, 1.5, 1])
            sel_v = vs1.selectbox("Vehículo en almacén:", list(opciones_v.keys()), key="sel_v")
            prec_sal = vs2.text_input("N° Precinto Salida:", key="prec_sv")
            obs_sal_v = vs3.text_input("Novedad salida:", key="obs_sv")
            if vs4.button("Marcar Salida", key="btn_sv"):
                if opciones_v[sel_v] is None:
                    st.warning("⚠️ Primero debes seleccionar un vehículo de la lista para poder darle salida.")
                else:
                    fila_num, reg = opciones_v[sel_v]
                    hora_sal = ahora_peru().strftime("%Y-%m-%d %H:%M:%S")
                    nota_v = f"{reg[13]} [Sal por {st.session_state['usuario_logueado']}: {obs_sal_v}]".strip() if obs_sal_v else f"{reg[13]} [Sal por {st.session_state['usuario_logueado']}]".strip()
                    actualizar_celda("vehiculos", fila_num, 9, prec_sal.strip())
                    actualizar_celda("vehiculos", fila_num, 14, nota_v)
                    actualizar_celda("vehiculos", fila_num, 16, hora_sal)
                    actualizar_celda("vehiculos", fila_num, 18, "RETIRADO")
                    st.rerun()

    st.markdown("### 🔎 Búsqueda y Filtro por Rango de Fechas")
    vf1, vf2, vf3, vf4, vf5, vf6 = st.columns([2, 1.1, 1.1, 0.8, 0.8, 1])
    filtro_v = vf1.text_input("Buscar (Placa, Conductor, Guía o Empresa):", key="fv")
    f_desde_v = vf2.date_input("📅 Desde:", value=ahora_peru().date(), key="fd_v")
    f_hasta_v = vf3.date_input("📅 Hasta:", value=ahora_peru().date(), key="fh_v")
    if vf4.button("✅ Aceptar", key="btn_fv_ok"):
        if f_desde_v > f_hasta_v:
            st.warning("La fecha 'Desde' no puede ser mayor que 'Hasta'.")
        else:
            st.session_state["rango_v_activo"] = (f_desde_v.strftime("%Y-%m-%d"), f_hasta_v.strftime("%Y-%m-%d"))
    if vf5.button("🔄 Ver Todo", key="btn_fv_all"):
        st.session_state.pop("rango_v_activo", None)
    solo_adentro_v = vf6.checkbox("Solo EN ALMACÉN", key="sav")

    rango_v = st.session_state.get("rango_v_activo")
    if rango_v:
        st.info(f"📅 Mostrando ingresos desde **{rango_v[0]}** hasta **{rango_v[1]}** (Pulsa **Ver Todo** para quitar el filtro).")

    filas_v = []
    vehiculos_ordenado = sorted([r for r in vehiculos_raw if len(r) >= 18], key=lambda x: x[14], reverse=True)
    for r in vehiculos_ordenado:
        if solo_adentro_v and r[17] != "EN ALMACÉN": continue
        if rango_v:
            fecha_reg_v = r[14][:10]
            if not (rango_v[0] <= fecha_reg_v <= rango_v[1]): continue
        if filtro_v and filtro_v.lower() not in f"{r[1]} {r[2]} {r[5]} {r[6]}".lower(): continue
        perm = calcular_permanencia(r[14], r[15])
        link_val_v = r[11] if not es_observador else ("Sí" if r[11] else "No")
        filas_v.append((r[0], r[1], r[2], r[3], r[4], r[5], r[6], r[7], r[8], r[9], r[10], link_val_v, r[12], r[14], r[15], perm, r[13], r[16], r[17]))

    cols_v = ["ID", "Placa", "Conductor", "DNI", "Licencia", "Empresa", "Guía", "Prec. Ing.", "Prec. Sal.", "Rampa", "Docs", "Adjunto", "Motivo", "Ingreso", "Salida", "Tiempo", "Obs.", "Autorizado por", "Estado"]
    if filas_v:
        mostrar_tabla_paginada(cols_v, filas_v, key_pag="pag_v", col_link_idx=11, por_hoja=30)
        sufijo_v = f"{rango_v[0]}_al_{rango_v[1]}" if rango_v else hoy
        st.download_button("📥 Descargar Reporte Excel Oficial (.xlsx)", generar_excel_corporativo("Control Vehicular", cols_v, filas_v), f"Reporte_Vehiculos_JT_{sufijo_v}.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="dl_v")
    else:
        st.info("No hay vehículos que coincidan con los filtros seleccionados.")

if tab3 is not None:
    with tab3:
        st.subheader("➕ Crear Nuevo Usuario (Autorizante, Observador o Administrador)")
        with st.form("form_nuevo_usuario", clear_on_submit=True):
            cu1, cu2, cu3, cu4 = st.columns(4)
            nu_user = cu1.text_input("Usuario (ej. jperez) *")
            nu_nom = cu2.text_input("Nombre Completo *")
            nu_clave = cu3.text_input("Contraseña *", type="password")
            nu_rol = cu4.selectbox("Rol", ["Persona Autorizante", "Observador", "Administrador"])
            if st.form_submit_button("Crear Usuario"):
                if nu_user.strip() and nu_nom.strip() and nu_clave.strip():
                    if any(len(u) > 1 and u[1] == nu_user.strip().lower() for u in usuarios_raw):
                        st.error("Ese nombre de usuario ya existe.")
                    else:
                        agregar_fila("usuarios", [len(usuarios_raw) + 1, nu_user.strip().lower(), nu_nom.strip(), hash_clave(nu_clave.strip()), nu_rol, "Sí"])
                        st.success(f"Usuario '{nu_user.strip().lower()}' creado como {nu_rol}.")
                        st.rerun()
                else:
                    st.warning("Completa todos los campos.")

        st.subheader("👥 Usuarios Registrados")
        mostrar_tabla_paginada(["ID", "Usuario", "Nombre Completo", "Rol", "Activo"], [(u[0], u[1], u[2], u[4], u[5]) for u in usuarios_raw if len(u) >= 6], key_pag="pag_u", por_hoja=30)

        st.markdown("### ⚙️ Activar / Desactivar o Cambiar Contraseña")
        opciones_u = {f"{u[1]} - {u[2]} [{u[4]}] (Activo: {u[5]})": (idx + 2, u) for idx, u in enumerate(usuarios_raw) if len(u) >= 6 and u[1] != "admin"}
        if opciones_u:
            au1, au2, au3, au4 = st.columns([2, 1.5, 1, 1])
            sel_u = au1.selectbox("Selecciona usuario:", list(opciones_u.keys()), key="sel_usr")
            nueva_cl = au2.text_input("Nueva contraseña (opcional):", type="password", key="ncl_usr")
            if au3.button("Cambiar Clave", key="btn_ccl") and nueva_cl.strip():
                fila_u, _ = opciones_u[sel_u]
                actualizar_celda("usuarios", fila_u, 4, hash_clave(nueva_cl.strip()))
                st.success("Contraseña actualizada.")
            if au4.button("Alternar Activo/Bloqueado", key="btn_tog"):
                fila_u, reg_u = opciones_u[sel_u]
                nuevo_est = "No" if reg_u[5] == "Sí" else "Sí"
                actualizar_celda("usuarios", fila_u, 6, nuevo_est)
                st.rerun()

        st.markdown("---")
        st.subheader("🕒 Configuración de Horarios de Turnos (Solo Administrador)")
        with st.form("form_horarios_turnos"):
            cols_t = st.columns(len(turnos_raw))
            nuevos_horarios = []
            for idx_t, t_row in enumerate(turnos_raw):
                val_h = cols_t[idx_t].text_input(f"Horario para {t_row[1]}:", value=t_row[2], key=f"hor_t_{idx_t}")
                nuevos_horarios.append((idx_t + 2, val_h))
            if st.form_submit_button("Guardar Nuevos Horarios"):
                for fila_t, h_txt in nuevos_horarios:
                    actualizar_celda("turnos", fila_t, 3, h_txt.strip())
                st.success("Horarios de turno actualizados correctamente.")
                st.rerun()
