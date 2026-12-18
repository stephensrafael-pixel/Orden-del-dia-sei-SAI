import streamlit as st
import openpyxl
from openpyxl.drawing.image import Image as OpenpyxlImage
from openpyxl.utils import column_index_from_string
from PIL import Image
import io
import os
import subprocess
import tempfile
from datetime import datetime

st.set_page_config(
    page_title="ORDEN DEL DÍA – SEI_AEROCIVIL",
    page_icon="🚒",
    layout="wide"
)

st.markdown("""
    <style>
    .stApp {
        background-color: #0A192F;
        color: #FFFFFF;
    }
    h1, h2, h3, h4, .titulo-amarillo {
        color: #FFD700 !important;
        font-weight: bold;
    }
    label, p, .stMarkdown, .stRadio label, .stCheckbox label {
        color: #FFFFFF !important;
    }
    input, textarea, select {
        color: #000000 !important;
        background-color: #FFFFFF !important;
    }
    div[data-baseweb="select"] > div {
        background-color: #FFFFFF !important;
        color: #000000 !important;
    }
    div[data-baseweb="select"] span {
        color: #000000 !important;
    }
    div[data-baseweb="base-input"] > input,
    div[data-baseweb="base-input"] > textarea {
        color: #000000 !important;
        background-color: #FFFFFF !important;
        -webkit-text-fill-color: #000000 !important;
    }
    .stButton > button {
        background-color: #FFD700;
        color: #0A192F !important;
        font-weight: bold;
        border-radius: 8px;
        border: none;
        padding: 0.5rem 1.2rem;
    }
    .stButton > button:hover {
        background-color: #FFC107;
        color: #000000 !important;
    }
    </style>
""", unsafe_allow_html=True)

COMPANIAS = ["", "ALPHA", "BRAVO", "CHARLIE"]

OFICIALES_SERVICIO = [
    "",
    "VALERY HEREDIO HUDSON HERNANDEZ",
    "TONY HENRY DIAZ TERAN",
    "JOHN FREDY RUA OROZCO",
    "JOHN BRYRON GALLEGO RIOS",
    "LEONARD AUGUSTO FERNANDEZ FORBES",
    "TYRON LEMESIO POWELL CASTILLO",
    "Otros"
]

MAQUINISTAS = [
    "",
    "VALERY HEREDIO HUDSON HERNANDEZ",
    "PATRICK GOODFREY STEPHENS PETERSON",
    "ERICK LEONCIO FORBES HOOKER",
    "LUIS DAYVIS CARVAJAL ARRIETA",
    "JOSHUA ALEXANDER MYLES",
    "SALVANDO FRANCISCO LEVER SILVA",
    "REMO CANZIUS SMITH",
    "ERNESTO DONALD KINGSBERRY DOWNS",
    "JASON ELIEZER PEREZ LOPERA",
    "RAFAEL F. STEPHENS JOHNSON",
    "JOHN MARCK GARCIA DE LA OSSA",
    "LEONARD AUGUSTO FERNANDEZ FORBES",
    "Otros"
]

PERSONAL_GUARDIA_Y_TRIP = [
    "",
    "VALERY HEREDIO HUDSON HERNANDEZ",
    "PATRICK GOODFREY STEPHENS PETERSON",
    "ERICK LEONCIO FORBES HOOKER",
    "LUIS DAYVIS CARVAJAL ARRIETA",
    "JOSHUA ALEXANDER MYLES",
    "JOHN FREDY RUA OROZCO",
    "ARLIS HANK WILLIAM WALTER",
    "TONY HENRY DIAZ TERAN",
    "LEONARD AUGUSTO FERNANDEZ FORBES",
    "SALVANDO FRANCISCO LEVER SILVA",
    "ANDRES DAVID CUELLAR TORRES",
    "JORDAN LEE HOOKER HENRY",
    "JAIME LUIS OVIEDO VILLALBA",
    "REMO CANZIUS SMITH",
    "CARLOS ANDRES RIVERA GARCIA",
    "HAROLD ENRIQUE MITCHELL MANUEL",
    "JOHN BRYRON GALLEGO RIOS",
    "ERNESTO DONALD KINGSBERRY DOWNS",
    "JASON ELIEZER PEREZ LOPERA",
    "RAFAEL F. STEPHENS JOHNSON",
    "JOHN MARCK GARCIA DE LA OSSA",
    "JOHN MARK HENRY ACOSTA",
    "TYRON LEMESIO POWELL CASTILLO",
    "MARIA VOLODIA ESPITIA TOVAR",
    "Otros"
]

MAQUINAS = ["", "806", "706", "778", "Otros"]
DIAS = [""] + [f"{d:02d}" for d in range(1, 32)]
MESES = [""] + [f"{m:02d}" for m in range(1, 13)]


def selector_con_otros(label, opciones, key_prefix, default_idx=0):
    seleccion = st.selectbox(label, opciones, index=default_idx, key=f"{key_prefix}_sel")
    if seleccion == "Otros":
        valor_manual = st.text_input(f"Especifique ({label}):", key=f"{key_prefix}_otro")
        return valor_manual.strip()
    return seleccion


def escribir_en_celda_segura(ws, row, col, valor):
    if valor is None or str(valor).strip() == "":
        return
    if isinstance(col, str):
        col = column_index_from_string(col)
    cell = ws.cell(row=row, column=col)
    for merged_range in ws.merged_cells.ranges:
        if cell.coordinate in merged_range:
            ws.cell(row=merged_range.min_row, column=merged_range.min_col, value=valor)
            return
    cell.value = valor


def escribir_coord(ws, coord, valor):
    if valor is None or str(valor).strip() == "":
        return
    cell = ws[coord]
    escribir_en_celda_segura(ws, cell.row, cell.column, valor)


def encontrar_celdas_etiqueta(ws, texto_buscado):
    encontradas = []
    texto_buscado_norm = " ".join(texto_buscado.lower().split())
    for r in range(1, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            val = ws.cell(row=r, column=c).value
            if val is not None:
                val_norm = " ".join(str(val).lower().split())
                if texto_buscado_norm in val_norm:
                    encontradas.append((r, c))
    return encontradas


def siguiente_celda_editable(ws, row, col_inicio):
    rango_etiqueta = None
    for merged_range in ws.merged_cells.ranges:
        if ws.cell(row=row, column=col_inicio).coordinate in merged_range:
            rango_etiqueta = merged_range
            break
    c_target = (rango_etiqueta.max_col + 1) if rango_etiqueta else (col_inicio + 1)
    return row, c_target


def insertar_firma_en_excel(ws, image_bytes, row, col):
    if image_bytes is None:
        return
    pil_img = Image.open(io.BytesIO(image_bytes))
    pil_img.thumbnail((180, 65))
    img_byte_arr = io.BytesIO()
    pil_img.save(img_byte_arr, format="PNG")
    img_byte_arr.seek(0)
    xl_img = OpenpyxlImage(img_byte_arr)
    coord = ws.cell(row=row, column=col).coordinate
    ws.add_image(xl_img, coord)


def generar_excel(datos, plantilla_bytes):
    wb = openpyxl.load_workbook(io.BytesIO(plantilla_bytes))
    ws = wb.active

    # 1. Aeropuerto -> Celda I6
    escribir_coord(ws, "I6", datos["aeropuerto"])

    # 2. Orden del día No -> CELDA I7
    escribir_coord(ws, "I7", datos["orden_no"])

    # 3. Fecha: DÍA -> AB7, MES -> AE7, AÑO -> celda siguiente a AÑO
    escribir_coord(ws, "AB7", datos["dia"])
    escribir_coord(ws, "AE7", datos["mes"])
    pos_anio = encontrar_celdas_etiqueta(ws, "AÑO")
    if pos_anio:
        r_a, c_a = pos_anio[0]
        _, c_der = siguiente_celda_editable(ws, r_a, c_a)
        escribir_en_celda_segura(ws, r_a, c_der, datos["anio"])

    # 4. Compañía (Izquierda y Derecha)
    pos_comp = sorted(encontrar_celdas_etiqueta(ws, "Compañía:"), key=lambda x: x[1])
    if len(pos_comp) >= 1:
        r, c = siguiente_celda_editable(ws, pos_comp[0][0], pos_comp[0][1])
        escribir_en_celda_segura(ws, r, c, datos["compania_izq"])
    if len(pos_comp) >= 2:
        r, c = siguiente_celda_editable(ws, pos_comp[1][0], pos_comp[1][1])
        escribir_en_celda_segura(ws, r, c, datos["compania_der"])

    # 5. Hora de inicio (Izquierda y Derecha)
    pos_hi = sorted(encontrar_celdas_etiqueta(ws, "Hora de inicio:"), key=lambda x: x[1])
    if len(pos_hi) >= 1:
        r, c = siguiente_celda_editable(ws, pos_hi[0][0], pos_hi[0][1])
        escribir_en_celda_segura(ws, r, c, datos["hora_inicio_izq"])
    if len(pos_hi) >= 2:
        r, c = siguiente_celda_editable(ws, pos_hi[1][0], pos_hi[1][1])
        escribir_en_celda_segura(ws, r, c, datos["hora_inicio_der"])

    # 6. Hora Final (Izquierda y Derecha)
    pos_hf = sorted(encontrar_celdas_etiqueta(ws, "Hora Final:"), key=lambda x: x[1])
    if len(pos_hf) >= 1:
        r, c = siguiente_celda_editable(ws, pos_hf[0][0], pos_hf[0][1])
        escribir_en_celda_segura(ws, r, c, datos["hora_final_izq"])
    if len(pos_hf) >= 2:
        r, c = siguiente_celda_editable(ws, pos_hf[1][0], pos_hf[1][1])
        escribir_en_celda_segura(ws, r, c, datos["hora_final_der"])

    # 7. Oficial de Servicio (Izquierda y Derecha)
    pos_of = sorted(encontrar_celdas_etiqueta(ws, "Oficial de Servicio:"), key=lambda x: x[1])
    if len(pos_of) >= 1:
        r, c = siguiente_celda_editable(ws, pos_of[0][0], pos_of[0][1])
        escribir_en_celda_segura(ws, r, c, datos["oficial_izq"])
    if len(pos_of) >= 2:
        r, c = siguiente_celda_editable(ws, pos_of[1][0], pos_of[1][1])
        escribir_en_celda_segura(ws, r, c, datos["oficial_der"])

    # 8. Servicio de guardia (Izquierda: D18, D19, D20, D21 | Derecha: AB18, AB19, AB20, AB21)
    celdas_guardia_izq = ["D18", "D19", "D20", "D21"]
    celdas_guardia_der = ["AB18", "AB19", "AB20", "AB21"]
    for coord, nombre in zip(celdas_guardia_izq, datos["guardia_izq"]):
        escribir_coord(ws, coord, nombre)
    for coord, nombre in zip(celdas_guardia_der, datos["guardia_der"]):
        escribir_coord(ws, coord, nombre)

    # 9. Tripulaciones (#1, #2, #3 - Izquierda y Derecha con coordenadas exactas)
    mapa_trip_izq = [
        {"maq": "J24", "fila_maquinista": 25, "trips": ["E26", "E27", "E28", "E29"]},
        {"maq": "J31", "fila_maquinista": 32, "trips": ["E33", "E34", "E35", "E36"]},
        {"maq": "J38", "fila_maquinista": 39, "trips": ["E40", "E41", "E42", "E43"]},
    ]
    mapa_trip_der = [
        {"maq": "AH24", "fila_maquinista": 25, "trips": ["AC26", "AC27", "AC28", "AC29"]},
        {"maq": "AH31", "fila_maquinista": 32, "trips": ["AC33", "AC34", "AC35", "AC36"]},
        {"maq": "AH38", "fila_maquinista": 39, "trips": ["AC40", "AC41", "AC42", "AC43"]},
    ]

    for bloque, spec in zip(datos["tripulaciones_izq"], mapa_trip_izq):
        escribir_coord(ws, spec["maq"], bloque["maquina"])
        # Maquinista izquierda: columna siguiente a etiqueta MAQUINISTA: (col B -> col G)
        _, c_val_maq = siguiente_celda_editable(ws, spec["fila_maquinista"], 2)
        escribir_en_celda_segura(ws, spec["fila_maquinista"], c_val_maq, bloque["maquinista"])
        for coord_t, nombre_t in zip(spec["trips"], bloque["trips"]):
            escribir_coord(ws, coord_t, nombre_t)

    for bloque, spec in zip(datos["tripulaciones_der"], mapa_trip_der):
        escribir_coord(ws, spec["maq"], bloque["maquina"])
        # Maquinista derecha: buscar etiqueta MAQUINISTA en esa fila en la mitad derecha
        c_maq_der = 26
        for c_scan in range(20, 35):
            val_s = ws.cell(row=spec["fila_maquinista"], column=c_scan).value
            if val_s and "maquinista" in str(val_s).lower():
                c_maq_der = c_scan
                break
        _, c_val_maq = siguiente_celda_editable(ws, spec["fila_maquinista"], c_maq_der)
        escribir_en_celda_segura(ws, spec["fila_maquinista"], c_val_maq, bloque["maquinista"])
        for coord_t, nombre_t in zip(spec["trips"], bloque["trips"]):
            escribir_coord(ws, coord_t, nombre_t)

    # 10. Servicios Máquina No -> Izquierda: M45 | Derecha: AK45
    escribir_coord(ws, "M45", datos["serv_maq_izq"])
    escribir_coord(ws, "AK45", datos["serv_maq_der"])

    # 11. Refuerzos (debajo de la etiqueta Refuerzos: izquierda y derecha)
    pos_ref = sorted(encontrar_celdas_etiqueta(ws, "Refuerzos:"), key=lambda x: x[1])
    if len(pos_ref) >= 1:
        escribir_en_celda_segura(ws, pos_ref[0][0] + 1, pos_ref[0][1], datos["refuerzos_izq"])
    if len(pos_ref) >= 2:
        escribir_en_celda_segura(ws, pos_ref[1][0] + 1, pos_ref[1][1], datos["refuerzos_der"])

    # 12. Cambio de Turno
    pos_cambio = encontrar_celdas_etiqueta(ws, "CAMBIO DE TURNO")
    if pos_cambio:
        r_ct = pos_cambio[0][0]
        filas_ct = [r_ct + 1, r_ct + 3]
        for idx_fila, r_target in enumerate(filas_ct):
            escribir_en_celda_segura(ws, r_target, 2, datos["cambio_izq"][idx_fila]["sale"])
            escribir_en_celda_segura(ws, r_target, 15, datos["cambio_izq"][idx_fila]["entra"])
            escribir_en_celda_segura(ws, r_target, 26, datos["cambio_der"][idx_fila]["sale"])
            escribir_en_celda_segura(ws, r_target, 39, datos["cambio_der"][idx_fila]["entra"])

    # 13. Novedades
    pos_nov = encontrar_celdas_etiqueta(ws, "Novedades:")
    if pos_nov:
        r_n, c_n = pos_nov[0]
        escribir_en_celda_segura(ws, r_n + 1, c_n, datos["novedades"])

    # 14. Firmas (Elaboró y VoBo)
    pos_elab = encontrar_celdas_etiqueta(ws, "Elaboró:")
    if pos_elab and datos["firma_elaboro"]:
        r_e, c_e = pos_elab[0]
        insertar_firma_en_excel(ws, datos["firma_elaboro"], r_e, c_e + 4)

    pos_vobo = encontrar_celdas_etiqueta(ws, "VoBo:")
    if pos_vobo and datos["firma_vobo"]:
        r_v, c_v = pos_vobo[0]
        insertar_firma_en_excel(ws, datos["firma_vobo"], r_v, c_v + 3)

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output.getvalue()


def convertir_excel_a_pdf(excel_bytes):
    with tempfile.TemporaryDirectory() as tmpdir:
        xlsx_path = os.path.join(tmpdir, "orden_del_dia.xlsx")
        pdf_path = os.path.join(tmpdir, "orden_del_dia.pdf")
        with open(xlsx_path, "wb") as f:
            f.write(excel_bytes)
        try:
            subprocess.run(
                ["libreoffice", "--headless", "--convert-to", "pdf", "--outdir", tmpdir, xlsx_path],
                check=True,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                timeout=30
            )
            if os.path.exists(pdf_path):
                with open(pdf_path, "rb") as f_pdf:
                    return f_pdf.read()
        except Exception:
            return None
    return None


def mostrar_imagen_si_existe(rutas_posibles, **kwargs):
    for ruta in rutas_posibles:
        if os.path.exists(ruta):
            st.image(ruta, **kwargs)
            return


# ==========================================
# INTERFAZ DE USUARIO
# ==========================================
col_titulo, col_img_maq, col_img_logo = st.columns([3.5, 1.2, 0.8])

with col_titulo:
    st.title("ORDEN DEL DÍA – SEI_AEROCIVIL")
    st.markdown("Sistema digital para el diligenciamiento del formato **MSER-5.0-12-001** (Servicio de Extinción de Incendios).")

with col_img_maq:
    mostrar_imagen_si_existe(["Maq-Naffco.jpg", "Maq-Naffco.png"], width=210)

with col_img_logo:
    mostrar_imagen_si_existe(["aerologo.jpeg", "aerologo.jpg", "aerologo.png"], width=125)

plantilla_bytes = None
nombre_plantilla = "ORDENDELDIAVERSIN51 (4).xlsx"
if os.path.exists(nombre_plantilla):
    with open(nombre_plantilla, "rb") as f:
        plantilla_bytes = f.read()
else:
    st.warning(f"⚠️ No se encontró `{nombre_plantilla}` en la raíz del repositorio. Por favor súbelo aquí:")
    archivo_subido = st.file_uploader("Subir plantilla Excel (.xlsx)", type=["xlsx"])
    if archivo_subido:
        plantilla_bytes = archivo_subido.read()

st.divider()

# INFORMACIÓN GENERAL
st.subheader("📋 Información General")
c1, c2, c3, c4, c5 = st.columns([3, 2, 1, 1, 1])
with c1:
    aeropuerto = st.text_input("AEROPUERTO:", value="Gustavo Rojas Pinilla")
with c2:
    orden_no = st.text_input("Orden del día No:", value="")
with c3:
    dia = st.selectbox("DÍA:", DIAS, index=0)
with c4:
    mes = st.selectbox("MES:", MESES, index=0)
with c5:
    anio = st.text_input("AÑO:", value=str(datetime.now().year))

# TURNOS (IZQUIERDA, DERECHA E IMAGEN LATERAL)
col_listas_izq, col_listas_der, col_img_lateral = st.columns([5, 5, 2])

with col_listas_izq:
    st.subheader("⬅️ Turno Izquierda")
    compania_izq = st.selectbox("Compañía (Izquierda):", COMPANIAS, key="comp_izq")

    h_col1, h_col2 = st.columns(2)
    with h_col1:
        hora_inicio_izq = st.text_input("Hora de inicio (Izq):", value="8:00")
    with h_col2:
        hora_final_izq = st.text_input("Hora Final (Izq):", value="16:00")

    oficial_izq = selector_con_otros("Oficial de Servicio (Izquierda):", OFICIALES_SERVICIO, "of_izq")

    st.markdown("**Servicio de guardia (Izquierda):**")
    guardia_izq = []
    for i in range(1, 5):
        guardia_izq.append(selector_con_otros(f"Guardia {i} (Izq):", PERSONAL_GUARDIA_Y_TRIP, f"g_izq_{i}"))

    st.markdown("---")
    st.markdown("### 🚒 Tripulaciones (Izquierda)")
    tripulaciones_izq = []
    for b in range(1, 4):
        with st.expander(f"Tripulación Máquina #{b} (Izquierda)", expanded=(b == 1)):
            maq = selector_con_otros(f"Máquina No (Bloque {b} Izq):", MAQUINAS, f"maq_izq_{b}")
            maquinista = selector_con_otros(f"MAQUINISTA (Bloque {b} Izq):", MAQUINISTAS, f"maquinista_izq_{b}")
            trips = []
            for t in range(1, 5):
                trips.append(selector_con_otros(f"Trip {t} (Bloque {b} Izq):", PERSONAL_GUARDIA_Y_TRIP, f"trip_izq_{b}_{t}"))
            tripulaciones_izq.append({"maquina": maq, "maquinista": maquinista, "trips": trips})

    st.markdown("---")
    serv_maq_izq = selector_con_otros("Servicios Máquina No (Izquierda):", MAQUINAS, "serv_maq_izq")
    refuerzos_izq = st.text_area("Refuerzos (Izquierda):", height=70, placeholder="Digite los nombres de refuerzo...")

with col_listas_der:
    st.subheader("➡️ Turno Derecha")
    compania_der = st.selectbox("Compañía (Derecha):", COMPANIAS, key="comp_der")

    h_col3, h_col4 = st.columns(2)
    with h_col3:
        hora_inicio_der = st.text_input("Hora de inicio (Der):", value="16:00")
    with h_col4:
        hora_final_der = st.text_input("Hora Final (Der):", value="8:00")

    oficial_der = selector_con_otros("Oficial de Servicio (Derecha):", OFICIALES_SERVICIO, "of_der")

    st.markdown("**Servicio de guardia (Derecha):**")
    guardia_der = []
    for i in range(1, 5):
        guardia_der.append(selector_con_otros(f"Guardia {i} (Der):", PERSONAL_GUARDIA_Y_TRIP, f"g_der_{i}"))

    st.markdown("---")
    st.markdown("### 🚒 Tripulaciones (Derecha)")
    tripulaciones_der = []
    for b in range(1, 4):
        with st.expander(f"Tripulación Máquina #{b} (Derecha)", expanded=(b == 1)):
            maq = selector_con_otros(f"Máquina No (Bloque {b} Der):", MAQUINAS, f"maq_der_{b}")
            maquinista = selector_con_otros(f"MAQUINISTA (Bloque {b} Der):", MAQUINISTAS, f"maquinista_der_{b}")
            trips = []
            for t in range(1, 5):
                trips.append(selector_con_otros(f"Trip {t} (Bloque {b} Der):", PERSONAL_GUARDIA_Y_TRIP, f"trip_der_{b}_{t}"))
            tripulaciones_der.append({"maquina": maq, "maquinista": maquinista, "trips": trips})

    st.markdown("---")
    serv_maq_der = selector_con_otros("Servicios Máquina No (Derecha):", MAQUINAS, "serv_maq_der")
    refuerzos_der = st.text_area("Refuerzos (Derecha):", height=70, placeholder="Digite los nombres de refuerzo...")

with col_img_lateral:
    mostrar_imagen_si_existe(
        ["thMetapubInt_600X600_65464.jpg", "thMetapubInt_600X600_65464.png"],
        use_container_width=True
    )

# CAMBIO DE TURNO
st.subheader("🔄 CAMBIO DE TURNO (Hasta 3 personas por casilla)")
ct_izq_col, ct_der_col = st.columns(2)

cambio_izq = []
with ct_izq_col:
    st.markdown("**Cambios de Turno - Izquierda**")
    for fila in range(1, 3):
        c_sale, c_entra = st.columns(2)
        with c_sale:
            sale = st.text_area(f"Bombero Aeronáutico {fila} (Sale - Izq):", height=85, key=f"ct_izq_sale_{fila}", placeholder="Hasta 3 nombres...")
        with c_entra:
            entra = st.text_area(f"Con Bombero Aeronáutico {fila} (Reemplaza - Izq):", height=85, key=f"ct_izq_entra_{fila}", placeholder="Hasta 3 nombres...")
        cambio_izq.append({"sale": sale.strip(), "entra": entra.strip()})

cambio_der = []
with ct_der_col:
    st.markdown("**Cambios de Turno - Derecha**")
    for fila in range(1, 3):
        c_sale, c_entra = st.columns(2)
        with c_sale:
            sale = st.text_area(f"Bombero Aeronáutico {fila} (Sale - Der):", height=85, key=f"ct_der_sale_{fila}", placeholder="Hasta 3 nombres...")
        with c_entra:
            entra = st.text_area(f"Con Bombero Aeronáutico {fila} (Reemplaza - Der):", height=85, key=f"ct_der_entra_{fila}", placeholder="Hasta 3 nombres...")
        cambio_der.append({"sale": sale.strip(), "entra": entra.strip()})

# NOVEDADES
st.subheader("📝 Novedades")
novedades = st.text_area("Novedades del servicio:", height=110, placeholder="Registre aquí las novedades relevantes...")

# FIRMAS DIGITALES
st.subheader("✍️ Firmas Digitales")

if "mostrar_firma_elab" not in st.session_state:
    st.session_state.mostrar_firma_elab = False
if "mostrar_firma_vobo" not in st.session_state:
    st.session_state.mostrar_firma_vobo = False

f_col1, f_col2 = st.columns(2)
firma_elaboro_bytes = None
firma_vobo_bytes = None

with f_col1:
    st.markdown("**Elaboró:**")
    if st.button("Bombero Aeronáutico con rol de Oficial de Servicio", key="btn_firma_elab"):
        st.session_state.mostrar_firma_elab = not st.session_state.mostrar_firma_elab
    if st.session_state.mostrar_firma_elab:
        up_elab = st.file_uploader("Adjuntar firma digital (Oficial de Servicio):", type=["png", "jpg", "jpeg"], key="up_elab")
        if up_elab:
            firma_elaboro_bytes = up_elab.read()
            st.image(firma_elaboro_bytes, width=180, caption="Vista previa firma Elaboró")

with f_col2:
    st.markdown("**VoBo:**")
    if st.button("Bombero Aeronáutico con rol de Líder de Estación", key="btn_firma_vobo"):
        st.session_state.mostrar_firma_vobo = not st.session_state.mostrar_firma_vobo
    if st.session_state.mostrar_firma_vobo:
        up_vobo = st.file_uploader("Adjuntar firma digital (Líder de Estación):", type=["png", "jpg", "jpeg"], key="up_vobo")
        if up_vobo:
            firma_vobo_bytes = up_vobo.read()
            st.image(firma_vobo_bytes, width=180, caption="Vista previa firma VoBo")

st.divider()

# BOTÓN GENERAR Y DESCARGA
if "xlsx_generado" not in st.session_state:
    st.session_state.xlsx_generado = None
if "pdf_generado" not in st.session_state:
    st.session_state.pdf_generado = None

if st.button("generar xlsx", type="primary"):
    if plantilla_bytes is None:
        st.error("❌ Debes cargar primero la plantilla Excel `ORDENDELDIAVERSIN51 (4).xlsx`.")
    else:
        datos_recolectados = {
            "aeropuerto": aeropuerto,
            "orden_no": orden_no,
            "dia": dia,
            "mes": mes,
            "anio": anio,
            "compania_izq": compania_izq,
            "compania_der": compania_der,
            "hora_inicio_izq": hora_inicio_izq,
            "hora_final_izq": hora_final_izq,
            "hora_inicio_der": hora_inicio_der,
            "hora_final_der": hora_final_der,
            "oficial_izq": oficial_izq,
            "oficial_der": oficial_der,
            "guardia_izq": guardia_izq,
            "guardia_der": guardia_der,
            "tripulaciones_izq": tripulaciones_izq,
            "tripulaciones_der": tripulaciones_der,
            "serv_maq_izq": serv_maq_izq,
            "serv_maq_der": serv_maq_der,
            "refuerzos_izq": refuerzos_izq,
            "refuerzos_der": refuerzos_der,
            "cambio_izq": cambio_izq,
            "cambio_der": cambio_der,
            "novedades": novedades,
            "firma_elaboro": firma_elaboro_bytes,
            "firma_vobo": firma_vobo_bytes
        }
        with st.spinner("Generando documento con los datos diligenciados..."):
            st.session_state.xlsx_generado = generar_excel(datos_recolectados, plantilla_bytes)
            st.session_state.pdf_generado = convertir_excel_a_pdf(st.session_state.xlsx_generado)
        st.success("✅ ¡Archivo generado con éxito! Ya puedes descargarlo abajo.")

if st.session_state.xlsx_generado is not None:
    st.markdown("### 📥 Opciones de Descarga")
    formato_descarga = st.radio(
        "Seleccione el formato de descarga:",
        ["XLSX (Excel)", "PDF"],
        horizontal=True
    )
    nombre_base = f"ORDEN_DEL_DIA_SEI_AEROCIVIL_{dia or 'DD'}_{mes or 'MM'}_{anio or 'AAAA'}"

    if formato_descarga == "XLSX (Excel)":
        st.download_button(
            label="⬇️ Descargar archivo en XLSX",
            data=st.session_state.xlsx_generado,
            file_name=f"{nombre_base}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    else:
        if st.session_state.pdf_generado is not None:
            st.download_button(
                label="⬇️ Descargar archivo en PDF",
                data=st.session_state.pdf_generado,
                file_name=f"{nombre_base}.pdf",
                mime="application/pdf"
            )
        else:
            st.warning("⚠️ Para descargar en PDF asegúrate de tener LibreOffice instalado en el servidor (incluido automáticamente en Streamlit Cloud mediante `packages.txt`). Mientras tanto puedes descargar el archivo en XLSX.")
