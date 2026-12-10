from datetime import datetime, timedelta
import io
import os
import re
import gspread
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import pandas as pd
from PIL import Image
import pytesseract
import streamlit as st

# ==========================================
# CONFIGURACIÓN DE PÁGINA Y ESTILO ROJO
# ==========================================
st.set_page_config(
    page_title="Control de Guías Aéreas",
    page_icon="✈️",
    layout="centered",
)

st.markdown(
    """
    <style>
    .header-box {
        background-color: #D32F2F;
        padding: 16px;
        border-radius: 8px;
        text-align: center;
        color: white;
        font-size: 20px;
        font-weight: bold;
        margin-bottom: 18px;
    }
    div.stButton > button:first-child {
        background-color: #D32F2F;
        color: white;
        font-weight: bold;
        border-radius: 6px;
        border: none;
        width: 100%;
        padding: 10px;
    }
    div.stButton > button:first-child:hover {
        background-color: #B71C1C;
        color: white;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

# ==========================================
# CONFIGURACIÓN DE GOOGLE SHEETS Y OCR
# ==========================================
HOJA_GOOGLE = "base_datos"
PESTANA_DATOS = "data_temu"
PESTANA_CONTADORES = "contadores"
ARCHIVO_CREDENCIALES = "credenciales.json"

RUTA_TESSERACT = r"C:\Program Files\Tesseract-OCR\tesseract.exe"
if os.path.exists(RUTA_TESSERACT):
    pytesseract.pytesseract.tesseract_cmd = RUTA_TESSERACT

@st.cache_resource
def conectar_google():
    if os.path.exists(ARCHIVO_CREDENCIALES):
        return gspread.service_account(filename=ARCHIVO_CREDENCIALES)
    try:
        if "gcp_service_account" in st.secrets:
            creds_dict = dict(st.secrets["gcp_service_account"])
            return gspread.service_account_from_dict(creds_dict)
    except Exception:
        pass
    raise FileNotFoundError(
        "No se encontró 'credenciales.json' en la carpeta ni configuración en st.secrets."
    )

def obtener_contadores(documento):
    mes_actual = datetime.now().strftime("%Y-%m")
    defecto = {"J&T": 0, "PBA": 0, "BFE": 0, "TUKUY": 0}
    try:
        ws_cont = documento.worksheet(PESTANA_CONTADORES)
        filas = ws_cont.get_all_values()
        if not filas or len(filas) < 2:
            return mes_actual, defecto
        mes_guardado = filas[1][0].strip()
        if mes_guardado != mes_actual:
            return mes_actual, defecto
        for fila in filas[1:]:
            if len(fila) >= 3 and fila[1].strip() in defecto:
                defecto[fila[1].strip()] = int(fila[2])
        return mes_actual, defecto
    except Exception:
        return mes_actual, defecto

def guardar_contador(documento, operador, numero_usado):
    mes_actual, contadores = obtener_contadores(documento)
    contadores[operador] = int(numero_usado)
    try:
        ws_cont = documento.worksheet(PESTANA_CONTADORES)
        ws_cont.clear()
        datos_subir = [["MES", "OPERADOR", "ULTIMO_NUMERO"]]
        for op, num in contadores.items():
            datos_subir.append([mes_actual, op, num])
        ws_cont.update("A1", datos_subir)
    except Exception as e:
        st.warning(f"No se pudo actualizar el contador en Google Sheets: {e}")

def leer_guias_imagen(archivo_imagen):
    imagen_pil = Image.open(archivo_imagen)
    ancho, alto = imagen_pil.size
    img_grande = imagen_pil.convert("L").resize((ancho * 2, alto * 2))
    texto = pytesseract.image_to_string(img_grande, config="--psm 6")
    coincidencias = re.findall(r"\b\d{3}[-\s]?\d{8}\b", texto)
    guias = []
    for c in coincidencias:
        solo_num = re.sub(r"\D", "", c)
        if len(solo_num) == 11:
            guias.append(f"{solo_num[:3]}-{solo_num[3:]}")
    return list(dict.fromkeys(guias))

def generar_excel_bytes(codigo_vuelo, agrupado, fecha_dt):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Confirmacion"

    fill_amarillo = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    fill_rojo = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")

    font_titulo = Font(name="Arial", size=14, bold=True, color="000000")
    font_header_blanco = Font(name="Arial", size=10, bold=True, color="FFFFFF")
    font_datos = Font(name="Arial", size=10, bold=False, color="000000")
    font_total = Font(name="Arial", size=10, bold=True, color="000000")

    borde_fino = Border(
        left=Side(style="thin", color="000000"),
        right=Side(style="thin", color="000000"),
        top=Side(style="thin", color="000000"),
        bottom=Side(style="thin", color="000000"),
    )
    alineacion_centro = Alignment(horizontal="center", vertical="center", wrap_text=True)

    ws.merge_cells("A1:F1")
    ws["A1"] = "CONFIRMACION DE RECEPCION CON EVIDENCIAS"
    ws["A1"].font = font_titulo
    ws["A1"].fill = fill_amarillo
    ws["A1"].alignment = alineacion_centro
    ws.row_dimensions[1].height = 25

    fecha_es = fecha_dt.strftime("%d/%m/")
    fecha_cn = f"{fecha_dt.month:02d}月{fecha_dt.day:02d}日"

    ws.merge_cells("A2:C2")
    ws["A2"] = f"{codigo_vuelo}  {fecha_es}    {fecha_cn}"
    ws["A2"].font = font_header_blanco
    ws["A2"].fill = fill_rojo
    ws["A2"].alignment = alineacion_centro

    for col in ["D", "E", "F"]:
        ws[f"{col}2"].fill = fill_rojo
    ws.row_dimensions[2].height = 20

    headers = ["MAWB", "CAJAS /", "PAQUETES /\n包裹数", "CHECK\nS / N", "EVIDENCIA", "GR"]
    ws.row_dimensions[3].height = 30

    for idx, texto in enumerate(headers, start=1):
        celda = ws.cell(row=3, column=idx, value=texto)
        celda.font = font_header_blanco
        celda.fill = fill_rojo
        celda.alignment = alineacion_centro
        celda.border = borde_fino

    for r in range(1, 3):
        for c in range(1, 7):
            ws.cell(row=r, column=c).border = borde_fino

    fila_actual = 4
    for _, row in agrupado.iterrows():
        ws.cell(row=fila_actual, column=1, value=row["MAWB"])
        ws.cell(row=fila_actual, column=2, value=int(row["CAJAS"]))
        ws.cell(row=fila_actual, column=3, value=int(row["PAQUETES"]))
        for c in range(4, 7):
            ws.cell(row=fila_actual, column=c, value="")
        for c in range(1, 7):
            celda = ws.cell(row=fila_actual, column=c)
            celda.font = font_datos
            celda.alignment = alineacion_centro
            celda.border = borde_fino
        ws.row_dimensions[fila_actual].height = 18
        fila_actual += 1

    ws.cell(row=fila_actual, column=1, value=len(agrupado))
    ws.cell(row=fila_actual, column=2, value=int(agrupado["CAJAS"].sum()))
    ws.cell(row=fila_actual, column=3, value=int(agrupado["PAQUETES"].sum()))

    for c in range(1, 4):
        celda = ws.cell(row=fila_actual, column=c)
        celda.font = font_total
        celda.fill = fill_amarillo
        celda.alignment = alineacion_centro
        celda.border = borde_fino
    ws.row_dimensions[fila_actual].height = 20

    anchos = {"A": 18, "B": 14, "C": 16, "D": 12, "E": 16, "F": 14}
    for col, ancho in anchos.items():
        ws.column_dimensions[col].width = ancho

    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer

def generar_excel_programacion_bytes(df_prog):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Programacion_Entregas"

    fill_azul = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    fill_crema = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")

    font_header = Font(name="Arial", size=10, bold=True, color="FFFFFF")
    font_datos = Font(name="Arial", size=11, bold=False, color="000000")

    borde_fino = Border(
        left=Side(style="thin", color="000000"),
        right=Side(style="thin", color="000000"),
        top=Side(style="thin", color="000000"),
        bottom=Side(style="thin", color="000000"),
    )
    alineacion_centro = Alignment(horizontal="center", vertical="center", wrap_text=True)

    headers_bilingues = [
        "达到中心日期\nFecha de\nentrega",
        "派送时间\nHora de entrega",
        "清关公司\nEmpresa de\nAduanas",
        "提单数量\nCantidad de\nguías master",
        "箱数\nCantidad de\ncajas",
        "包裹总数\nTotal\npaquetes",
        "状态\nEstatus",
    ]
    ws.row_dimensions[1].height = 45

    for idx, texto in enumerate(headers_bilingues, start=1):
        celda = ws.cell(row=1, column=idx, value=texto)
        celda.font = font_header
        celda.fill = fill_azul
        celda.alignment = alineacion_centro
        celda.border = borde_fino

    fila_actual = 2
    for _, row in df_prog.iterrows():
        valores = [
            row["Fecha de entrega"],
            row["Hora de entrega"],
            row["Empresa de Aduanas"],
            int(row["Cantidad de guías master"]) if str(row["Cantidad de guías master"]).isdigit() else row["Cantidad de guías master"],
            int(row["Cantidad de cajas"]) if str(row["Cantidad de cajas"]).isdigit() else row["Cantidad de cajas"],
            int(row["Total paquetes"]) if str(row["Total paquetes"]).isdigit() else row["Total paquetes"],
            row["Estatus"],
        ]
        for idx, val in enumerate(valores, start=1):
            celda = ws.cell(row=fila_actual, column=idx, value=val)
            celda.font = font_datos
            celda.fill = fill_crema
            celda.alignment = alineacion_centro
            celda.border = borde_fino
        ws.row_dimensions[fila_actual].height = 22
        fila_actual += 1

    anchos = {"A": 18, "B": 22, "C": 16, "D": 18, "E": 16, "F": 16, "G": 28}
    for col, ancho in anchos.items():
        ws.column_dimensions[col].width = ancho

    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer

# ==========================================
# INTERFAZ VISUAL (PC Y TELÉFONO)
# ==========================================
st.markdown(
    '<div class="header-box">GENERADOR DE CONFIRMACIÓN DE RECEPCIÓN</div>',
    unsafe_allow_html=True,
)

# Inicializar la lista de resumen editable en memoria
if "tabla_resumen" not in st.session_state:
    st.session_state["tabla_resumen"] = pd.DataFrame(
        columns=[
            "Fecha de entrega",
            "Hora de entrega",
            "Empresa de Aduanas",
            "Cantidad de guías master",
            "Cantidad de cajas",
            "Total paquetes",
            "Estatus",
        ]
    )

try:
    gc = conectar_google()
    documento = gc.open(HOJA_GOOGLE)
    _, contadores_actuales = obtener_contadores(documento)
except Exception as e:
    st.error(f"Error al conectar con Google Sheets: {e}")
    st.stop()

col1, col2, col3 = st.columns([1.2, 1, 1.3])
with col1:
    operador = st.selectbox("Operador", ["J&T", "PBA", "BFE", "TUKUY"])

sugerido = contadores_actuales.get(operador, 0) + 1
with col2:
    numero_input = st.text_input("N° Auto / Edit", value=f"{sugerido:02d}")

with col3:
    manana = datetime.now() + timedelta(days=1)
    fecha_prog = st.date_input("Fecha Programada", value=manana, format="DD/MM/YYYY")

# --- OPCIÓN DE SUBIR CAPTURA ---
if "guias_texto" not in st.session_state:
    st.session_state["guias_texto"] = ""

archivo_img = st.file_uploader(
    "Subir captura o foto de guías (opcional)",
    type=["png", "jpg", "jpeg", "webp"],
)
if archivo_img is not None:
    if st.button("EXTRAER GUÍAS DE LA IMAGEN"):
        with st.spinner("Leyendo guías en la imagen..."):
            detectadas = leer_guias_imagen(archivo_img)
            if detectadas:
                actual = st.session_state["guias_texto"].strip()
                nuevo = "\n".join(detectadas)
                st.session_state["guias_texto"] = (actual + "\n" + nuevo).strip()
                st.success(f"Se detectaron {len(detectadas)} guías.")
            else:
                st.warning("No se encontraron guías con formato 000-00000000 en la imagen.")

guias_raw = st.text_area(
    "Guías MAWB (puedes pegar desde Excel, WhatsApp o editar aquí):",
    key="guias_texto",
    height=140,
    placeholder="Ejemplo:\n369-11804516\n006-57610545",
)

if st.button("BUSCAR, GENERAR EXCEL Y AGREGAR A LISTA"):
    if not numero_input.strip():
        st.warning("Ingresa un número válido.")
    elif not guias_raw.strip():
        st.warning("Ingresa o pega al menos una guía MAWB.")
    else:
        num_formateado = f"{int(numero_input):02d}" if numero_input.strip().isdigit() else numero_input.strip().upper()
        codigo_vuelo = f"{operador}{num_formateado}"

        texto_limpio = guias_raw.replace(",", " ").replace(";", " ").replace("/", " ")
        lista_buscar = list(dict.fromkeys([g.strip() for g in texto_limpio.split() if g.strip()]))

        with st.spinner("Consultando base_datos..."):
            hoja = documento.worksheet(PESTANA_DATOS)
            filas = hoja.get_all_values()
            filas_datos = [f for f in filas if any(c.strip() for c in f)]
            datos_vert = list(zip(*filas_datos))

            encabezados = [h.strip().upper() for h in datos_vert[0]]
            df = pd.DataFrame(datos_vert[1:], columns=encabezados)
            df["MAWB"] = df["MAWB"].astype(str).str.strip()
            df["CAJAS"] = pd.to_numeric(df["CAJAS"], errors="coerce").fillna(0).astype(int)
            df["PAQUETES"] = pd.to_numeric(df["PAQUETES"], errors="coerce").fillna(0).astype(int)

            def detectar_coincidencia(celda):
                partes = [p.strip() for p in re.split(r"[/\n\s]+", celda) if p.strip()]
                for g in lista_buscar:
                    if g in partes:
                        return g
                return None

            df["GUIA_MATCH"] = df["MAWB"].apply(detectar_coincidencia)
            filtrado = df[df["GUIA_MATCH"].notna()].copy()

            agrupado = filtrado.groupby("GUIA_MATCH", as_index=False)[["CAJAS", "PAQUETES"]].sum()
            agrupado.rename(columns={"GUIA_MATCH": "MAWB"}, inplace=True)
            agrupado["orden"] = agrupado["MAWB"].apply(lambda x: lista_buscar.index(x))
            agrupado = agrupado.sort_values("orden").drop(columns=["orden"]).reset_index(drop=True)

            if agrupado.empty:
                st.warning("Ninguna de las guías ingresadas se encontró en la hoja data_temu.")
            else:
                if num_formateado.isdigit():
                    guardar_contador(documento, operador, int(num_formateado))

                total_guias = len(agrupado)
                total_cajas = int(agrupado["CAJAS"].sum())
                total_paquetes = int(agrupado["PAQUETES"].sum())

                # Agregar automáticamente una fila a la lista de programación
                nueva_fila = pd.DataFrame(
                    [
                        {
                            "Fecha de entrega": fecha_prog.strftime("%d/%m/%Y"),
                            "Hora de entrega": "3:30 AM",
                            "Empresa de Aduanas": operador,
                            "Cantidad de guías master": total_guias,
                            "Cantidad de cajas": total_cajas,
                            "Total paquetes": total_paquetes,
                            "Estatus": "待派送 - Pendiente de entrega",
                        }
                    ]
                )
                st.session_state["tabla_resumen"] = pd.concat(
                    [st.session_state["tabla_resumen"], nueva_fila], ignore_index=True
                )

                st.subheader(f"Cuadro Individual: {codigo_vuelo} ({fecha_prog.strftime('%d/%m/%Y')})")
                st.dataframe(agrupado, use_container_width=True, hide_index=True)

                c1, c2, c3 = st.columns(3)
                c1.metric("Total Guías", total_guias)
                c2.metric("Total Cajas", total_cajas)
                c3.metric("Total Paquetes", total_paquetes)

                encontradas = set(agrupado["MAWB"])
                no_encontradas = [g for g in lista_buscar if g not in encontradas]
                if no_encontradas:
                    st.warning(f"Guías NO encontradas ({len(no_encontradas)}): {', '.join(no_encontradas)}")

                excel_file = generar_excel_bytes(codigo_vuelo, agrupado, fecha_prog)
                nombre_descarga = f"Confirmacion_{codigo_vuelo}_{fecha_prog.strftime('%d-%m-%Y')}.xlsx"

                st.download_button(
                    label="DESCARGAR CUADRO INDIVIDUAL (EXCEL)",
                    data=excel_file,
                    file_name=nombre_descarga,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )

# ==========================================
# SECCIÓN DE LISTA EDITABLE EN PANTALLA
# ==========================================
st.markdown("---")
st.subheader("Lista de Programación de Entregas (Editable)")
st.caption("Haz doble clic en cualquier celda (como la Hora de entrega o Estatus) para editarla antes de descargar.")

tabla_editada = st.data_editor(
    st.session_state["tabla_resumen"],
    num_rows="dynamic",
    use_container_width=True,
    hide_index=True,
)
st.session_state["tabla_resumen"] = tabla_editada

if not tabla_editada.empty:
    col_desc, col_limp = st.columns([2, 1])
    with col_desc:
        excel_prog = generar_excel_programacion_bytes(tabla_editada)
        st.download_button(
            label="DESCARGAR TABLA DE PROGRAMACIÓN (EXCEL)",
            data=excel_prog,
            file_name=f"Programacion_Entregas_{fecha_prog.strftime('%d-%m-%Y')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    with col_limp:
        if st.button("VACIAR LISTA"):
            st.session_state["tabla_resumen"] = st.session_state["tabla_resumen"].iloc[0:0]
            st.rerun()
