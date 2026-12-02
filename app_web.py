from datetime import datetime
import hashlib
import io
import os
import sqlite3
import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import streamlit as st
import streamlit.components.v1 as components

st.set_page_config(page_title="J&T Express Perú - Control de Acceso", page_icon="🚚", layout="wide")

NOMBRE_EMPRESA = "J&T EXPRESS PERÚ S.A.C."
SUBTITULO = "SISTEMA DE CONTROL DE ACCESO"
SEDE = "Almacén Central - Garita de Control"
COLOR_ROJO = "#D32F2F"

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
    </style>
""", unsafe_allow_html=True)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DOCS_DIR = os.path.join(BASE_DIR, "documentos_adjuntos")
os.makedirs(DOCS_DIR, exist_ok=True)

def hash_clave(clave):
    return hashlib.sha256(clave.encode("utf-8")).hexdigest()

def guardar_adjunto(archivo_subido, prefijo):
    if archivo_subido is None:
        return ""
    ext = os.path.splitext(archivo_subido.name)[1].lower()
    nombre_limpio = f"{prefijo}_{datetime.now().strftime('%Y%m%d_%H%M%S')}{ext}"
    ruta_destino = os.path.join(DOCS_DIR, nombre_limpio)
    with open(ruta_destino, "wb") as f:
        f.write(archivo_subido.getbuffer())
    return nombre_limpio

def db_query(sql, params=(), fetch=False):
    ruta_db = os.path.join(BASE_DIR, "almacen.db")
    conn = sqlite3.connect(ruta_db)
    cur = conn.cursor()
    cur.execute(sql, params)
    res = cur.fetchall() if fetch else None
    conn.commit()
    conn.close()
    return res

def calcular_permanencia(ingreso_str, salida_str):
    try:
        t_in = datetime.strptime(ingreso_str, "%Y-%m-%d %H:%M:%S")
        t_out = datetime.strptime(salida_str, "%Y-%m-%d %H:%M:%S") if salida_str else datetime.now()
        mins = int((t_out - t_in).total_seconds() // 60)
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
    ws["A2"] = f"{SUBTITULO}  |  {SEDE}  |  Emitido: {datetime.now().strftime('%d/%m/%Y %H:%M')}"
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
        ws.column_dimensions[col_letra].width = max(anchos) + 5

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

def mostrar_tabla_html(columnas, filas):
    encabezado = "".join([f"<th>{c}</th>" for c in columnas])
    cuerpo = "".join([f"<tr>{''.join([f'<td>{v if v is not None else ''}</td>' for v in f])}</tr>" for f in filas])
    st.markdown(f"<table class='tabla-jt'><thead><tr>{encabezado}</tr></thead><tbody>{cuerpo}</tbody></table>", unsafe_allow_html=True)

db_query("CREATE TABLE IF NOT EXISTS usuarios (id INTEGER PRIMARY KEY AUTOINCREMENT, usuario TEXT UNIQUE, nombre TEXT, clave TEXT, rol TEXT, activo TEXT)")
db_query("CREATE TABLE IF NOT EXISTS personal (id INTEGER PRIMARY KEY AUTOINCREMENT, dni TEXT, nombre TEXT, tipo TEXT, empresa TEXT, area TEXT, motivo TEXT, sctr TEXT, archivo TEXT, obs TEXT, ingreso TEXT, salida TEXT, guardia TEXT, estado TEXT)")
db_query("CREATE TABLE IF NOT EXISTS vehiculos (id INTEGER PRIMARY KEY AUTOINCREMENT, placa TEXT, conductor TEXT, dni TEXT, licencia TEXT, empresa TEXT, guia TEXT, precinto_in TEXT, precinto_out TEXT, rampa TEXT, docs_ok TEXT, archivo TEXT, motivo TEXT, obs TEXT, ingreso TEXT, salida TEXT, guardia TEXT, estado TEXT)")

if not db_query("SELECT id FROM usuarios WHERE usuario='admin'", fetch=True):
    db_query("INSERT INTO usuarios (usuario, nombre, clave, rol, activo) VALUES (?,?,?,?,?)", ("admin", "Administrador J&T", hash_clave("jt2026"), "Administrador", "Sí"))

try:
    db_query("UPDATE usuarios SET rol='Persona Autorizante' WHERE rol='Agente / Vigilante'")
except Exception:
    pass

for sql_mig in [
    "ALTER TABLE personal ADD COLUMN sctr TEXT DEFAULT 'Sí'",
    "ALTER TABLE personal ADD COLUMN archivo TEXT DEFAULT ''",
    "ALTER TABLE personal ADD COLUMN obs TEXT DEFAULT ''",
    "ALTER TABLE personal ADD COLUMN guardia TEXT DEFAULT ''",
    "ALTER TABLE vehiculos ADD COLUMN precinto_in TEXT DEFAULT ''",
    "UPDATE vehiculos SET precinto_in = precinto WHERE precinto_in = '' OR precinto_in IS NULL",
    "ALTER TABLE vehiculos ADD COLUMN precinto_out TEXT DEFAULT ''",
    "ALTER TABLE vehiculos ADD COLUMN rampa TEXT DEFAULT ''",
    "ALTER TABLE vehiculos ADD COLUMN docs_ok TEXT DEFAULT 'Sí'",
    "ALTER TABLE vehiculos ADD COLUMN archivo TEXT DEFAULT ''",
    "ALTER TABLE vehiculos ADD COLUMN obs TEXT DEFAULT ''",
    "ALTER TABLE vehiculos ADD COLUMN guardia TEXT DEFAULT ''",
]:
    try: db_query(sql_mig)
    except Exception: pass

if "usuario_logueado" not in st.session_state:
    st.markdown(f"""
        <div style="background-color:{COLOR_ROJO}; padding:22px; border-radius:10px; color:white; text-align:center; margin-bottom:25px;">
            <h1 style="margin:0; color:white; font-size:32px; font-weight:900;">{NOMBRE_EMPRESA}</h1>
            <p style="margin:5px 0 0 0; color:#FFCDD2; font-size:14px;">{SUBTITULO} | INICIO DE SESIÓN AUTORIZADO</p>
        </div>
    """, unsafe_allow_html=True)
    _, col_login, _ = st.columns([1.2, 1.5, 1.2])
    with col_login.form("form_login"):
        st.subheader("🔐 Acceso al Sistema")
        u_in = st.text_input("Usuario:")
        c_in = st.text_input("Contraseña:", type="password")
        if st.form_submit_button("Ingresar al Sistema"):
            res_u = db_query("SELECT usuario, nombre, rol, activo FROM usuarios WHERE usuario=? AND clave=?", (u_in.strip().lower(), hash_clave(c_in.strip())), fetch=True)
            if res_u:
                if res_u[0][3] == "Sí":
                    st.session_state["usuario_logueado"] = res_u[0][0]
                    st.session_state["nombre_logueado"] = res_u[0][1]
                    st.session_state["rol_logueado"] = res_u[0][2]
                    st.rerun()
                else:
                    st.error("Este usuario está desactivado. Contacta al Administrador.")
            else:
                st.error("Usuario o contraseña incorrectos.")
    st.stop()

components.html(f"""
    <div style="background-color:{COLOR_ROJO}; padding:18px 30px; border-radius:10px; color:white; width:100%; display:flex; align-items:center; justify-content:space-between; box-sizing:border-box; font-family:'Segoe UI', sans-serif;">
        <div style="flex:1; text-align:left; font-size:24px; font-weight:800; line-height:1.15;">{SUBTITULO}</div>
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
            document.getElementById('reloj-hora').textContent = ahora.toLocaleTimeString('es-PE', {{hour12: false}});
            document.getElementById('reloj-fecha').textContent = ahora.toLocaleDateString('es-PE', {{weekday:'long', year:'numeric', month:'2-digit', day:'2-digit'}}).toUpperCase();
        }}
        setInterval(actualizarReloj, 1000);
        actualizarReloj();
    </script>
""", height=118)

es_observador = st.session_state["rol_logueado"] == "Observador"

cg1, cg2, ck1, ck2, ck3, ck4, cg_out = st.columns([1.4, 1.1, 1, 1, 1, 1, 0.9])
cg1.info(f"👤 **{st.session_state['nombre_logueado']}**\n({st.session_state['rol_logueado']})")
if not es_observador:
    turno = cg2.selectbox("Turno:", ["Día", "Noche"], key="turno_guardia")
    guardia_actual = f"{st.session_state['nombre_logueado']} ({turno})"
else:
    cg2.warning("👁️ Modo Consulta\n(Solo lectura y Excel)")
    guardia_actual = ""

if cg_out.button("🚪 Salir", key="btn_logout"):
    for k in ["usuario_logueado", "nombre_logueado", "rol_logueado"]: st.session_state.pop(k, None)
    st.rerun()

hoy = datetime.now().strftime("%Y-%m-%d")
aforo_p = db_query("SELECT COUNT(*) FROM personal WHERE estado='EN ALMACÉN'", fetch=True)[0][0]
aforo_v = db_query("SELECT COUNT(*) FROM vehiculos WHERE estado='EN ALMACÉN'", fetch=True)[0][0]
hoy_p = db_query("SELECT COUNT(*) FROM personal WHERE ingreso LIKE ?", (f"{hoy}%",), fetch=True)[0][0]
hoy_v = db_query("SELECT COUNT(*) FROM vehiculos WHERE ingreso LIKE ?", (f"{hoy}%",), fetch=True)[0][0]

ck1.markdown(f"<div class='kpi-card'><p class='kpi-num'>{aforo_p}</p><p class='kpi-lbl'>👤 Personas Adentro</p></div>", unsafe_allow_html=True)
ck2.markdown(f"<div class='kpi-card'><p class='kpi-num'>{aforo_v}</p><p class='kpi-lbl'>🚛 Vehículos Adentro</p></div>", unsafe_allow_html=True)
ck3.markdown(f"<div class='kpi-card'><p class='kpi-num'>{hoy_p}</p><p class='kpi-lbl'>Ingresos Pers. Hoy</p></div>", unsafe_allow_html=True)
ck4.markdown(f"<div class='kpi-card'><p class='kpi-num'>{hoy_v}</p><p class='kpi-lbl'>Ingresos Veh. Hoy</p></div>", unsafe_allow_html=True)

st.write("")
if st.session_state["rol_logueado"] == "Administrador":
    tab1, tab2, tab3 = st.tabs(["👤 Personal y Visitas", "🚛 Control Vehicular", "🔐 Gestión de Usuarios"])
else:
    tab1, tab2 = st.tabs(["👤 Personal y Visitas", "🚛 Control Vehicular"])
    tab3 = None

with tab1:
    if not es_observador:
        col_b1, col_b2 = st.columns([3, 1])
        dni_buscar = col_b1.text_input("DNI / CE * (Escribe el DNI y pulsa Buscar para autocompletar si ya vino antes)", key="p_dni_in")
        if col_b2.button("🔍 Autocompletar DNI", key="btn_auto_dni"):
            prev = db_query("SELECT nombre, tipo, empresa, area FROM personal WHERE dni=? ORDER BY id DESC LIMIT 1", (dni_buscar.strip(),), fetch=True)
            if prev:
                st.session_state["p_nom"], st.session_state["p_tip"], st.session_state["p_emp"], st.session_state["p_are"] = prev[0]
                st.success("Datos previos cargados.")
            else:
                st.info("DNI nuevo, completa los datos abajo.")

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
            p_file = st.file_uploader("📎 Adjuntar SCTR / DNI / Documento (PDF, JPG, PNG)", type=["pdf", "png", "jpg", "jpeg"], key="file_p")
            if st.form_submit_button("Registrar Ingreso"):
                if dni_buscar.strip() and p_nombre.strip():
                    ahora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    nom_arch = guardar_adjunto(p_file, f"SCTR_{dni_buscar.strip()}")
                    db_query("INSERT INTO personal (dni, nombre, tipo, empresa, area, motivo, sctr, archivo, obs, ingreso, salida, guardia, estado) VALUES (?,?,?,?,?,?,?,?,?,?,?,?, 'EN ALMACÉN')",
                             (dni_buscar.strip(), p_nombre.strip(), p_tipo, p_empresa.strip(), p_area.strip(), p_motivo.strip(), "Sí" if p_sctr else "No", nom_arch, p_obs.strip(), ahora, "", guardia_actual))
                    for k in ["p_nom", "p_tip", "p_emp", "p_are"]: st.session_state.pop(k, None)
                    st.success(f"Ingreso registrado por {st.session_state['nombre_logueado']}")
                    st.rerun()
                else:
                    st.warning("DNI y Nombre son obligatorios.")

        en_almacen_p = db_query("SELECT id, dni, nombre, ingreso FROM personal WHERE estado='EN ALMACÉN' ORDER BY id DESC", fetch=True)
        if en_almacen_p:
            st.markdown("### ⏱ Registrar Salida Automática")
            opciones_p = {f"ID {r[0]} | {r[1]} - {r[2]} (Ingresó: {r[3]})": r[0] for r in en_almacen_p}
            cs1, cs2, cs3 = st.columns([3, 2, 1])
            sel_p = cs1.selectbox("Persona en almacén:", list(opciones_p.keys()), key="sel_p")
            obs_sal_p = cs2.text_input("Novedad de salida (opcional):", key="obs_sp")
            if cs3.button("Marcar Salida", key="btn_sp"):
                hora_sal = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                nota_sal = f"[Sal por {st.session_state['usuario_logueado']}: {obs_sal_p}]" if obs_sal_p else f"[Sal por {st.session_state['usuario_logueado']}]"
                db_query("UPDATE personal SET salida=?, estado='RETIRADO', obs=TRIM(obs || ' ' || ?) WHERE id=?", (hora_sal, nota_sal, opciones_p[sel_p]))
                st.rerun()

    cf1, cf2 = st.columns([3, 1])
    filtro_p = cf1.text_input("🔎 Filtrar personal (por DNI, Nombre o Empresa):", key="fp")
    solo_adentro_p = cf2.checkbox("Ver solo EN ALMACÉN", key="sap")

    raw_p = db_query("SELECT id, dni, nombre, tipo, empresa, area, motivo, sctr, archivo, ingreso, salida, obs, guardia, estado FROM personal ORDER BY id DESC", fetch=True)
    filas_p, docs_p = [], {}
    for r in raw_p:
        if solo_adentro_p and r[13] != "EN ALMACÉN": continue
        if filtro_p and filtro_p.lower() not in f"{r[1]} {r[2]} {r[4]}".lower(): continue
        perm = calcular_permanencia(r[9], r[10])
        tiene_doc = "📎 Sí" if r[8] else "No"
        if r[8]: docs_p[f"ID {r[0]} | {r[1]} - {r[2]} ({r[8]})"] = r[8]
        filas_p.append((r[0], r[1], r[2], r[3], r[4], r[5], r[6], r[7], tiene_doc, r[9], r[10], perm, r[11], r[12], r[13]))

    cols_p = ["ID", "DNI", "Nombre", "Tipo", "Empresa", "Área", "Motivo", "SCTR", "Adjunto", "Ingreso", "Salida", "Tiempo", "Obs.", "Autorizado por", "Estado"]
    if filas_p:
        mostrar_tabla_html(cols_p, filas_p)
        cd1, cd2 = st.columns([2, 2])
        cd1.download_button("📥 Descargar Reporte Excel Oficial (.xlsx)", generar_excel_corporativo("Control Personal", cols_p, filas_p), f"Reporte_Personal_JT_{hoy}.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="dl_p")
        if docs_p and not es_observador:
            sel_doc_p = cd2.selectbox("📂 Ver / Descargar SCTR o Documento Adjunto:", list(docs_p.keys()), key="sdoc_p")
            ruta_dp = os.path.join(DOCS_DIR, docs_p[sel_doc_p])
            if os.path.exists(ruta_dp):
                with open(ruta_dp, "rb") as f_dp:
                    cd2.download_button("⬇️ Descargar Archivo Seleccionado", f_dp.read(), docs_p[sel_doc_p], key="btn_ddp")
    else:
        st.info("No hay registros que coincidan con la búsqueda.")

with tab2:
    if not es_observador:
        cv1, cv2 = st.columns([3, 1])
        placa_buscar = cv1.text_input("Placa * (Escribe la placa y pulsa Buscar para autocompletar datos frecuentes)", key="v_placa_in")
        if cv2.button("🔍 Autocompletar Placa", key="btn_auto_placa"):
            prev_v = db_query("SELECT conductor, dni, licencia, empresa FROM vehiculos WHERE placa=? ORDER BY id DESC LIMIT 1", (placa_buscar.strip().upper(),), fetch=True)
            if prev_v:
                st.session_state["v_con"], st.session_state["v_dni"], st.session_state["v_lic"], st.session_state["v_emp"] = prev_v[0]
                st.success("Datos previos de la unidad cargados.")
            else:
                st.info("Placa nueva, completa los datos abajo.")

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
            v_file = st.file_uploader("📎 Adjuntar SOAT / Rev. Técnica / Guía (PDF, JPG, PNG)", type=["pdf", "png", "jpg", "jpeg"], key="file_v")
            if st.form_submit_button("Registrar Vehículo"):
                if placa_buscar.strip() and v_conductor.strip():
                    ahora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    nom_arch_v = guardar_adjunto(v_file, f"SOAT_{placa_buscar.strip().upper()}")
                    db_query("INSERT INTO vehiculos (placa, conductor, dni, licencia, empresa, guia, precinto_in, precinto_out, rampa, docs_ok, archivo, motivo, obs, ingreso, salida, guardia, estado) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,'EN ALMACÉN')",
                             (placa_buscar.strip().upper(), v_conductor.strip(), v_dni.strip(), v_licencia.strip().upper(), v_empresa.strip(), v_guia.strip(), v_precinto.strip(), "", v_rampa, "Sí" if v_docs else "No", nom_arch_v, v_motivo, v_obs.strip(), ahora, "", guardia_actual))
                    for k in ["v_con", "v_dni", "v_lic", "v_emp"]: st.session_state.pop(k, None)
                    st.success(f"Vehículo registrado por {st.session_state['nombre_logueado']}")
                    st.rerun()
                else:
                    st.warning("Placa y Conductor son obligatorios.")

        en_almacen_v = db_query("SELECT id, placa, conductor, ingreso FROM vehiculos WHERE estado='EN ALMACÉN' ORDER BY id DESC", fetch=True)
        if en_almacen_v:
            st.markdown("### ⏱ Registrar Salida Automática Vehicular")
            opciones_v = {f"ID {r[0]} | {r[1]} - {r[2]} (Ingresó: {r[3]})": r[0] for r in en_almacen_v}
            vs1, vs2, vs3, vs4 = st.columns([2.5, 1.5, 1.5, 1])
            sel_v = vs1.selectbox("Vehículo en almacén:", list(opciones_v.keys()), key="sel_v")
            prec_sal = vs2.text_input("N° Precinto Salida:", key="prec_sv")
            obs_sal_v = vs3.text_input("Novedad salida:", key="obs_sv")
            if vs4.button("Marcar Salida", key="btn_sv"):
                hora_sal = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                nota_salv = f"[Sal por {st.session_state['usuario_logueado']}: {obs_sal_v}]" if obs_sal_v else f"[Sal por {st.session_state['usuario_logueado']}]"
                db_query("UPDATE vehiculos SET salida=?, precinto_out=?, estado='RETIRADO', obs=TRIM(obs || ' ' || ?) WHERE id=?",
                         (hora_sal, prec_sal.strip(), nota_salv, opciones_v[sel_v]))
                st.rerun()

    vf1, vf2 = st.columns([3, 1])
    filtro_v = vf1.text_input("🔎 Filtrar vehículos (por Placa, Conductor, Guía o Empresa):", key="fv")
    solo_adentro_v = vf2.checkbox("Ver solo EN ALMACÉN", key="sav")

    raw_v = db_query("SELECT id, placa, conductor, dni, licencia, empresa, guia, precinto_in, precinto_out, rampa, docs_ok, archivo, motivo, ingreso, salida, obs, guardia, estado FROM vehiculos ORDER BY id DESC", fetch=True)
    filas_v, docs_v = [], {}
    for r in raw_v:
        if solo_adentro_v and r[17] != "EN ALMACÉN": continue
        if filtro_v and filtro_v.lower() not in f"{r[1]} {r[2]} {r[5]} {r[6]}".lower(): continue
        perm = calcular_permanencia(r[13], r[14])
        tiene_doc_v = "📎 Sí" if r[11] else "No"
        if r[11]: docs_v[f"ID {r[0]} | {r[1]} - {r[2]} ({r[11]})"] = r[11]
        filas_v.append((r[0], r[1], r[2], r[3], r[4], r[5], r[6], r[7], r[8], r[9], r[10], tiene_doc_v, r[12], r[13], r[14], perm, r[15], r[16], r[17]))

    cols_v = ["ID", "Placa", "Conductor", "DNI", "Licencia", "Empresa", "Guía", "Prec. Ing.", "Prec. Sal.", "Rampa", "Docs", "Adjunto", "Motivo", "Ingreso", "Salida", "Tiempo", "Obs.", "Autorizado por", "Estado"]
    if filas_v:
        mostrar_tabla_html(cols_v, filas_v)
        cvd1, cvd2 = st.columns([2, 2])
        cvd1.download_button("📥 Descargar Reporte Excel Oficial (.xlsx)", generar_excel_corporativo("Control Vehicular", cols_v, filas_v), f"Reporte_Vehiculos_JT_{hoy}.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="dl_v")
        if docs_v and not es_observador:
            sel_doc_v = cvd2.selectbox("📂 Ver / Descargar SOAT o Documento Adjunto:", list(docs_v.keys()), key="sdoc_v")
            ruta_dv = os.path.join(DOCS_DIR, docs_v[sel_doc_v])
            if os.path.exists(ruta_dv):
                with open(ruta_dv, "rb") as f_dv:
                    cvd2.download_button("⬇️ Descargar Archivo Seleccionado", f_dv.read(), docs_v[sel_doc_v], key="btn_ddv")
    else:
        st.info("No hay vehículos que coincidan con la búsqueda.")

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
                    try:
                        db_query("INSERT INTO usuarios (usuario, nombre, clave, rol, activo) VALUES (?,?,?,?, 'Sí')",
                                 (nu_user.strip().lower(), nu_nom.strip(), hash_clave(nu_clave.strip()), nu_rol))
                        st.success(f"Usuario '{nu_user.strip().lower()}' creado como {nu_rol}.")
                        st.rerun()
                    except Exception:
                        st.error("Ese nombre de usuario ya existe.")
                else:
                    st.warning("Completa todos los campos.")

        st.subheader("👥 Usuarios Registrados")
        lista_u = db_query("SELECT id, usuario, nombre, rol, activo FROM usuarios ORDER BY id ASC", fetch=True)
        mostrar_tabla_html(["ID", "Usuario", "Nombre Completo", "Rol", "Activo"], lista_u)

        st.markdown("### ⚙️ Activar / Desactivar o Cambiar Contraseña")
        opciones_u = {f"{u[1]} - {u[2]} [{u[3]}] (Activo: {u[4]})": u[1] for u in lista_u if u[1] != "admin"}
        if opciones_u:
            au1, au2, au3, au4 = st.columns([2, 1.5, 1, 1])
            sel_u = au1.selectbox("Selecciona usuario:", list(opciones_u.keys()), key="sel_usr")
            nueva_cl = au2.text_input("Nueva contraseña (opcional):", type="password", key="ncl_usr")
            if au3.button("Cambiar Clave", key="btn_ccl") and nueva_cl.strip():
                db_query("UPDATE usuarios SET clave=? WHERE usuario=?", (hash_clave(nueva_cl.strip()), opciones_u[sel_u]))
                st.success("Contraseña actualizada.")
            if au4.button("Alternar Activo/Bloqueado", key="btn_tog"):
                est_act = db_query("SELECT activo FROM usuarios WHERE usuario=?", (opciones_u[sel_u],), fetch=True)[0][0]
                nuevo_est = "No" if est_act == "Sí" else "Sí"
                db_query("UPDATE usuarios SET activo=? WHERE usuario=?", (nuevo_est, opciones_u[sel_u]))
                st.rerun()
