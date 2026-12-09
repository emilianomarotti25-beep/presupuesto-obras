import os
import io
import base64
import urllib.request
from datetime import date
import streamlit as st
import pandas as pd
import openpyxl
from fpdf import FPDF

# --- CONFIGURACIÓN PRINCIPAL ---
ARCHIVO_EXCEL = "Planilla_Materiales_Construccion_Sunchales_Rafaela (1).xlsx"
GOOGLE_SHEET_ID = ""  # <-- Pegá acá el ID de tu Google Sheet (lo que está entre /d/ y /edit)
LOGO_PATH = "logo.png"
BANNER_PATH = "banner.jpg"

st.set_page_config(
    page_title="Presupuesto de Obra — Estudio",
    page_icon=LOGO_PATH if os.path.exists(LOGO_PATH) else "🏛️",
    layout="centered"
)


def poner_fondo(imagen_path):
    if not os.path.exists(imagen_path):
        return
    ext = os.path.splitext(imagen_path)[1].lower().replace(".", "")
    if ext == "jpg":
        ext = "jpeg"
    with open(imagen_path, "rb") as f:
        data = base64.b64encode(f.read()).decode()
    st.markdown(
        f"""
        <style>
        .stApp {{
            background-image: linear-gradient(rgba(255,255,255,0.90), rgba(255,255,255,0.90)),
                              url("data:image/{ext};base64,{data}");
            background-size: cover;
            background-attachment: fixed;
        }}
        </style>
        """,
        unsafe_allow_html=True
    )


poner_fondo(BANNER_PATH)

RUBROS = [
    ("Cimientos y Fundaciones", "Cimientos", "Obra Gruesa"),
    ("Caños de Desagüe (Cloacal y Pluvial)", "Desagues", "Instalaciones"),
    ("Plomería / Agua — Termofusión", "Plomeria_Termofusion", "Instalaciones"),
    ("Instalación de Gas", "Gas", "Instalaciones"),
    ("Contrapiso", "Contrapiso", "Obra Gruesa"),
    ("Losa (viguetas y ladrillos)", "Losa", "Obra Gruesa"),
    ("Paredes — Ladrillos Cerámicos y Comunes", "Paredes_Ladrillos", "Obra Gruesa"),
    ("Metales, Perfilería y Chapas", "Metales_Perfileria_Chapas", "Obra Gruesa"),
    ("Aberturas de Aluminio", "Aberturas_Aluminio", "Terminaciones"),
    ("Pisos — Porcellanato", "Pisos_Porcellanato", "Terminaciones"),
    ("Cielorrasos — PVC / Durlock", "Cielorrasos_PVC_Durlock", "Terminaciones"),
    ("Instalación Eléctrica", "Electricidad", "Instalaciones"),
    ("Galería / Porche Cubierto", "Galeria", "Obra Gruesa"),
    ("Mano de Obra por Rubro", "Mano_de_Obra", "Mano de Obra"),
]

ETAPA_POR_RUBRO = {r[0]: r[2] for r in RUBROS}
ETAPA_POR_RUBRO["Demolición y Retiro de Escombros"] = "Obra Gruesa"

ORDEN_ETAPAS = ["Obra Gruesa", "Instalaciones", "Terminaciones", "Mano de Obra"]

RUBROS_EXCLUIDOS_REFACCION = {
    "Cimientos y Fundaciones",
    "Contrapiso",
    "Losa (viguetas y ladrillos)",
    "Metales, Perfilería y Chapas",
    "Galería / Porche Cubierto",
}


@st.cache_data(ttl=300)
def cargar_datos_excel(sheet_id, ruta_local):
    fuente = "Excel local"
    wb_f = None
    wb_v = None

    if sheet_id and sheet_id.strip():
        try:
            url = f"https://docs.google.com/spreadsheets/d/{sheet_id.strip()}/export?format=xlsx"
            with urllib.request.urlopen(url, timeout=10) as resp:
                datos_bytes = resp.read()
            wb_f = openpyxl.load_workbook(io.BytesIO(datos_bytes), data_only=False)
            wb_v = openpyxl.load_workbook(io.BytesIO(datos_bytes), data_only=True)
            fuente = "Google Sheets (en vivo)"
        except Exception:
            fuente = "Excel local (respaldo — no se pudo leer Google Sheets)"

    if wb_f is None or wb_v is None:
        wb_f = openpyxl.load_workbook(ruta_local, data_only=False)
        wb_v = openpyxl.load_workbook(ruta_local, data_only=True)

    ws_dg = wb_v["Datos_Generales"]
    defaults = {
        "m2_casa": float(ws_dg["C6"].value or 136),
        "fecha_base": str(ws_dg["C7"].value or "15/08/2026"),
        "inflacion_pct": float(ws_dg["C10"].value or 0) * 100.0,
        "m2_galeria": float(ws_dg["C11"].value or 27),
    }

    datos_rubros = {}
    for nombre_rubro, hoja, _ in RUBROS:
        ws_f = wb_f[hoja]
        ws_v = wb_v[hoja]
        items = []

        for r in range(5, ws_f.max_row + 1):
            material = ws_v.cell(r, 2).value
            if not material or str(material).strip().upper().startswith("SUBTOTAL"):
                continue

            unidad = ws_v.cell(r, 4).value or ""
            consumo = ws_v.cell(r, 5).value
            formula_cant = ws_f.cell(r, 6).value
            cant_val = ws_v.cell(r, 6).value or 0
            precio_base = ws_v.cell(r, 7).value
            precio_act_val = ws_v.cell(r, 8).value or 0

            if isinstance(formula_cant, str) and "$C$11" in formula_cant:
                tipo_calculo = "galeria"
                factor = float(consumo) if isinstance(consumo, (int, float)) else 0.0
            elif isinstance(formula_cant, str) and "$C$6" in formula_cant:
                tipo_calculo = "casa"
                factor = float(consumo) if isinstance(consumo, (int, float)) else 0.0
            else:
                tipo_calculo = "fijo"
                factor = float(cant_val) if isinstance(cant_val, (int, float)) else 0.0

            if (precio_base is None or precio_base == 0) and precio_act_val > 0:
                precio_base_num = float(precio_act_val)
            else:
                precio_base_num = float(precio_base or 0)

            items.append({
                "Material": str(material),
                "Unidad": str(unidad),
                "Tipo": tipo_calculo,
                "Factor": factor,
                "Precio Base ($)": precio_base_num,
            })

        datos_rubros[nombre_rubro] = pd.DataFrame(items)

    return defaults, datos_rubros, fuente


def formato_ars(valor):
    return f"$ {valor:,.0f}".replace(",", ".")


def formato_usd(valor):
    return f"USD {valor:,.0f}".replace(",", ".")


def limpiar_pdf(texto):
    return str(texto).replace("—", "-").replace("–", "-").encode("latin-1", "replace").decode("latin-1")


def generar_pdf(
    nombre_proyecto, tipo_obra, m2_casa, m2_galeria, inflacion_pct,
    imprevistos_pct, tipo_cambio, sis_cielorraso, sis_aberturas,
    df_etapas, df_resumen, subtotal_rubros, monto_imprevistos,
    costo_obra, honorarios_pct, monto_honorarios, tramites_pct,
    monto_tramites, inversion_total
):
    pdf = FPDF()
    pdf.add_page()
    pdf.set_auto_page_break(auto=True, margin=15)

    # Logo en esquina superior derecha si existe
    if os.path.exists(LOGO_PATH):
        try:
            pdf.image(LOGO_PATH, x=175, y=10, w=22)
        except Exception:
            pass

    # Encabezado
    pdf.set_font("Helvetica", "B", 16)
    pdf.set_text_color(20, 45, 76)
    pdf.cell(160, 9, limpiar_pdf("Presupuesto Estimado de Obra"), ln=True)
    pdf.set_font("Helvetica", "", 10)
    pdf.set_text_color(90, 90, 90)
    pdf.cell(160, 5, limpiar_pdf(f"Proyecto / Cliente: {nombre_proyecto}  |  Modalidad: {tipo_obra}"), ln=True)
    pdf.cell(160, 5, limpiar_pdf(f"Fecha: {date.today().strftime('%d/%m/%Y')}  |  Zona: Sunchales / Rafaela, Santa Fe  |  TC: {formato_ars(tipo_cambio)}/USD"), ln=True)
    pdf.cell(160, 5, limpiar_pdf(f"Sistemas: Cielorraso {sis_cielorraso}  |  Aberturas {sis_aberturas}"), ln=True)
    pdf.ln(5)

    # Tarjeta de parámetros
    etiqueta_m2 = "Superficie:" if tipo_obra == "Casa desde 0" else "Sup. refacción:"
    pdf.set_text_color(0, 0, 0)
    pdf.set_fill_color(240, 244, 248)
    pdf.set_font("Helvetica", "B", 9)
    pdf.cell(48, 8, limpiar_pdf(f"{etiqueta_m2} {m2_casa:.0f} m²"), border=1, fill=True, align="C")
    pdf.cell(47, 8, limpiar_pdf(f"Galería: {m2_galeria:.0f} m²"), border=1, fill=True, align="C")
    pdf.cell(48, 8, limpiar_pdf(f"Inflación: {inflacion_pct:.1f}%"), border=1, fill=True, align="C")
    pdf.cell(47, 8, limpiar_pdf(f"Imprevistos: {imprevistos_pct:.1f}%"), border=1, fill=True, align="C", ln=True)
    pdf.ln(5)

    # Bloque 1: Resumen por Etapas de Obra
    pdf.set_font("Helvetica", "B", 11)
    pdf.set_text_color(20, 45, 76)
    pdf.cell(0, 7, limpiar_pdf("1. Distribución por Etapas de Obra"), ln=True)

    pdf.set_fill_color(30, 64, 100)
    pdf.set_text_color(255, 255, 255)
    pdf.set_font("Helvetica", "B", 9)
    pdf.cell(80, 7, "Etapa", border=1, fill=True)
    pdf.cell(25, 7, "% Obra", border=1, fill=True, align="C")
    pdf.cell(45, 7, "Subtotal ($)", border=1, fill=True, align="R")
    pdf.cell(40, 7, "Subtotal (USD)", border=1, fill=True, align="R", ln=True)

    pdf.set_text_color(0, 0, 0)
    pdf.set_font("Helvetica", "", 9)
    for _, row in df_etapas.iterrows():
        pdf.cell(80, 6.5, limpiar_pdf(row["Etapa"]), border=1)
        pdf.cell(25, 6.5, f"{row['Incidencia (%)']:.1f}%", border=1, align="C")
        pdf.cell(45, 6.5, formato_ars(row["Subtotal ($)"]), border=1, align="R")
        pdf.cell(40, 6.5, formato_usd(row["Subtotal (USD)"]), border=1, align="R", ln=True)

    pdf.ln(5)

    # Bloque 2: Detalle por Rubro
    pdf.set_font("Helvetica", "B", 11)
    pdf.set_text_color(20, 45, 76)
    pdf.cell(0, 7, limpiar_pdf("2. Detalle por Rubro"), ln=True)

    pdf.set_fill_color(30, 64, 100)
    pdf.set_text_color(255, 255, 255)
    pdf.set_font("Helvetica", "B", 9)
    pdf.cell(105, 7, "Rubro incluido", border=1, fill=True)
    pdf.cell(45, 7, "Subtotal ($)", border=1, fill=True, align="R")
    pdf.cell(40, 7, "Subtotal (USD)", border=1, fill=True, align="R", ln=True)

    pdf.set_text_color(0, 0, 0)
    pdf.set_font("Helvetica", "", 9)
    for _, row in df_resumen.iterrows():
        pdf.cell(105, 6.5, limpiar_pdf(row["Rubro"]), border=1)
        pdf.cell(45, 6.5, formato_ars(row["Subtotal ($)"]), border=1, align="R")
        pdf.cell(40, 6.5, formato_usd(row["Subtotal (USD)"]), border=1, align="R", ln=True)

    # Totales
    pdf.ln(3)
    if imprevistos_pct > 0:
        pdf.set_font("Helvetica", "", 9)
        pdf.cell(105, 6.5, "Subtotal rubros", border=1)
        pdf.cell(45, 6.5, formato_ars(subtotal_rubros), border=1, align="R")
        pdf.cell(40, 6.5, formato_usd(subtotal_rubros / tipo_cambio), border=1, align="R", ln=True)

        pdf.cell(105, 6.5, limpiar_pdf(f"Imprevistos ({imprevistos_pct:.1f}%)"), border=1)
        pdf.cell(45, 6.5, formato_ars(monto_imprevistos), border=1, align="R")
        pdf.cell(40, 6.5, formato_usd(monto_imprevistos / tipo_cambio), border=1, align="R", ln=True)

    pdf.set_font("Helvetica", "B", 10)
    pdf.set_fill_color(220, 242, 225)
    pdf.cell(105, 8, "COSTO ESTIMADO DE OBRA", border=1, fill=True)
    pdf.cell(45, 8, formato_ars(costo_obra), border=1, fill=True, align="R")
    pdf.cell(40, 8, formato_usd(costo_obra / tipo_cambio), border=1, fill=True, align="R", ln=True)

    pdf.set_font("Helvetica", "B", 9)
    pdf.cell(105, 7, limpiar_pdf("Costo de obra por m²"), border=1)
    pdf.cell(45, 7, formato_ars(costo_obra / m2_casa), border=1, align="R")
    pdf.cell(40, 7, formato_usd((costo_obra / m2_casa) / tipo_cambio), border=1, align="R", ln=True)

    # Honorarios y Trámites si fueron activados
    if honorarios_pct > 0 or tramites_pct > 0:
        pdf.ln(3)
        pdf.set_font("Helvetica", "", 9)
        if honorarios_pct > 0:
            pdf.cell(105, 6.5, limpiar_pdf(f"Honorarios Profesionales ({honorarios_pct:.1f}%)"), border=1)
            pdf.cell(45, 6.5, formato_ars(monto_honorarios), border=1, align="R")
            pdf.cell(40, 6.5, formato_usd(monto_honorarios / tipo_cambio), border=1, align="R", ln=True)
        if tramites_pct > 0:
            pdf.cell(105, 6.5, limpiar_pdf(f"Derechos Municipales y Aportes ({tramites_pct:.1f}%)"), border=1)
            pdf.cell(45, 6.5, formato_ars(monto_tramites), border=1, align="R")
            pdf.cell(40, 6.5, formato_usd(monto_tramites / tipo_cambio), border=1, align="R", ln=True)

        pdf.set_font("Helvetica", "B", 10)
        pdf.set_fill_color(215, 232, 247)
        pdf.cell(105, 8, limpiar_pdf("INVERSIÓN TOTAL ESTIMADA"), border=1, fill=True)
        pdf.cell(45, 8, formato_ars(inversion_total), border=1, fill=True, align="R")
        pdf.cell(40, 8, formato_usd(inversion_total / tipo_cambio), border=1, fill=True, align="R", ln=True)

    # Nota al pie
    pdf.ln(5)
    pdf.set_font("Helvetica", "I", 8)
    pdf.set_text_color(100, 100, 100)
    pdf.multi_cell(
        0, 4,
        limpiar_pdf(
            "Nota: Presupuesto orientativo estimado por índices de m² para evaluación preliminar. "
            "No incluye sanitarios, griferías, amoblamiento de cocina ni materiales de pintura final. "
            "Los valores en USD son referenciales al tipo de cambio indicado."
        )
    )

    return bytes(pdf.output())


def generar_excel_export(
    df_etapas, df_resumen, detalles_calculados, tipo_obra, m2_casa, m2_galeria,
    inflacion_pct, imprevistos_pct, tipo_cambio, costo_obra, inversion_total
):
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df_info = pd.DataFrame({
            "Dato": [
                "Tipo de obra", "Superficie (m²)", "Superficie galería (m²)",
                "Inflación aplicada (%)", "Imprevistos (%)", "Tipo de cambio ($/USD)",
                "Costo de Obra ($)", "Costo de Obra (USD)",
                "Inversión Total ($)", "Inversión Total (USD)"
            ],
            "Valor": [
                tipo_obra, m2_casa, m2_galeria, inflacion_pct, imprevistos_pct,
                tipo_cambio, costo_obra, round(costo_obra / tipo_cambio, 2),
                inversion_total, round(inversion_total / tipo_cambio, 2)
            ]
        })
        df_info.to_excel(writer, sheet_name="Resumen", index=False, startrow=0)
        df_etapas.to_excel(writer, sheet_name="Resumen", index=False, startrow=12)
        df_resumen.to_excel(writer, sheet_name="Resumen", index=False, startrow=19)

        for nombre_rubro, hoja, _ in RUBROS:
            if nombre_rubro in detalles_calculados:
                detalles_calculados[nombre_rubro].to_excel(writer, sheet_name=hoja[:31], index=False)

        if "Demolición y Retiro de Escombros" in detalles_calculados:
            detalles_calculados["Demolición y Retiro de Escombros"].to_excel(
                writer, sheet_name="Demolicion_Escombros", index=False
            )

    return buffer.getvalue()


# --- INICIALIZACIÓN ---
defaults, datos_originales, fuente_datos = cargar_datos_excel(GOOGLE_SHEET_ID, ARCHIVO_EXCEL)

if "datos_editados" not in st.session_state:
    st.session_state["datos_editados"] = {k: v.copy() for k, v in datos_originales.items()}

# --- ENCABEZADO CON BANNER Y LOGO ---
if os.path.exists(BANNER_PATH):
    st.image(BANNER_PATH, width="stretch")

if os.path.exists(LOGO_PATH):
    col_logo, col_titulo = st.columns([1, 4])
    with col_logo:
        st.image(LOGO_PATH, width=85)
    with col_titulo:
        st.title("Presupuesto de Obra")
        st.caption(f"Estudio de Arquitectura — Sunchales / Rafaela | Base: {fuente_datos}")
else:
    st.title("🏛️ Presupuesto de Obra")
    st.caption(f"Sunchales / Rafaela, Santa Fe | Base: {fuente_datos}")

# --- DATOS GENERALES ---
with st.container(border=True):
    tipo_obra = st.radio("Tipo de proyecto", ["Casa desde 0", "Refacción"], horizontal=True)
    nombre_proyecto = st.text_input(
        "Proyecto / Cliente",
        value="Vivienda Unifamiliar" if tipo_obra == "Casa desde 0" else "Refacción de Vivienda"
    )

    etiqueta_m2 = "Casa (m²)" if tipo_obra == "Casa desde 0" else "A refaccionar (m²)"
    c1, c2, c3 = st.columns(3)
    with c1:
        m2_casa = st.number_input(etiqueta_m2, min_value=1.0, value=defaults["m2_casa"], step=1.0)
    with c2:
        val_gal = defaults["m2_galeria"] if tipo_obra == "Casa desde 0" else 0.0
        m2_galeria = st.number_input("Galería (m²)", min_value=0.0, value=val_gal, step=1.0)
    with c3:
        tipo_cambio = st.number_input("Dólar ($/USD)", min_value=1.0, value=1200.0, step=10.0)

    c4, c5 = st.columns(2)
    with c4:
        inflacion_pct = st.number_input("Inflación (%)", min_value=0.0, max_value=500.0, value=defaults["inflacion_pct"], step=1.0)
    with c5:
        imp_default = 0.0 if tipo_obra == "Casa desde 0" else 10.0
        imprevistos_pct = st.number_input("Imprevistos (%)", min_value=0.0, max_value=50.0, value=imp_default, step=1.0)

# --- SISTEMAS CONSTRUCTIVOS Y HONORARIOS ---
with st.expander("⚙️ Sistemas constructivos y Honorarios", expanded=False):
    s1, s2 = st.columns(2)
    with s1:
        sis_cielorraso = st.selectbox("Sistema de Cielorraso", ["Durlock", "PVC", "Sin cielorraso"])
    with s2:
        sis_aberturas = st.selectbox("Calidad de Aberturas", ["Mixto (Excel)", "Línea media (DVH)", "Línea económica (Vidrio simple)"])

    st.divider()
    incluir_honorarios = st.checkbox("Incluir Honorarios y Derechos Municipales en el presupuesto", value=False)
    if incluir_honorarios:
        h1, h2 = st.columns(2)
        with h1:
            honorarios_pct = st.number_input("Honorarios Prof. (%)", min_value=0.0, max_value=30.0, value=10.0, step=0.5)
        with h2:
            tramites_pct = st.number_input("Trámites / Aportes (%)", min_value=0.0, max_value=15.0, value=3.0, step=0.5)
    else:
        honorarios_pct = 0.0
        tramites_pct = 0.0

# --- CONFIGURACIÓN DE RUBROS ---
todos_los_rubros = [r[0] for r in RUBROS]
todas_tareas_mo = list(st.session_state["datos_editados"]["Mano de Obra por Rubro"]["Material"])

incluir_demolicion = False
precio_demolicion_m2 = 0.0
cant_volquetes = 0
precio_volquete = 0.0

if tipo_obra == "Casa desde 0":
    rubros_activos = todos_los_rubros
    tareas_mo_activas = todas_tareas_mo
else:
    with st.expander("🛠️ Configurar rubros y demolición de la refacción", expanded=True):
        incluir_demolicion = st.checkbox("Incluir Demolición y Retiro de Escombros", value=True)
        if incluir_demolicion:
            d1, d2, d3 = st.columns(3)
            with d1:
                precio_demolicion_m2 = st.number_input("Demolición ($/m²)", min_value=0.0, value=15000.0, step=1000.0)
            with d2:
                cant_volquetes = st.number_input("Volquetes (cant.)", min_value=0, value=2, step=1)
            with d3:
                precio_volquete = st.number_input("Precio volquete ($)", min_value=0.0, value=85000.0, step=5000.0)
            st.divider()

        st.caption("Rubros incluidos:")
        rubros_activos = []
        c_izq, c_der = st.columns(2)
        for i, nombre_rubro in enumerate(todos_los_rubros):
            default_check = nombre_rubro not in RUBROS_EXCLUIDOS_REFACCION
            col_dest = c_izq if i % 2 == 0 else c_der
            if col_dest.checkbox(nombre_rubro, value=default_check, key=f"chk_rubro_{i}"):
                rubros_activos.append(nombre_rubro)

        if "Mano de Obra por Rubro" in rubros_activos:
            st.divider()
            tareas_default_ref = [
                t for t in todas_tareas_mo
                if not any(pal in t.lower() for pal in ["cimientos", "techo/losa", "galería"])
            ]
            tareas_mo_activas = st.multiselect("Tareas de Mano de Obra:", todas_tareas_mo, default=tareas_default_ref)
        else:
            tareas_mo_activas = []

# --- CÁLCULO DINÁMICO ---
factor_inflacion = 1.0 + (inflacion_pct / 100.0)
resumen_filas = []
detalles_calculados = {}

if incluir_demolicion:
    sub_demo_m2 = m2_casa * precio_demolicion_m2
    sub_volquetes = cant_volquetes * precio_volquete
    total_demo = sub_demo_m2 + sub_volquetes
    detalles_calculados["Demolición y Retiro de Escombros"] = pd.DataFrame([
        {"Material": "Demolición y picado", "Unidad": "m²", "Cantidad": m2_casa, "Precio Base ($)": precio_demolicion_m2, "Precio Act. ($)": precio_demolicion_m2, "Subtotal ($)": sub_demo_m2},
        {"Material": "Retiro de escombros (volquetes)", "Unidad": "unidad", "Cantidad": cant_volquetes, "Precio Base ($)": precio_volquete, "Precio Act. ($)": precio_volquete, "Subtotal ($)": sub_volquetes},
    ])
    resumen_filas.append({
        "Rubro": "Demolición y Retiro de Escombros",
        "Etapa": "Obra Gruesa",
        "Subtotal ($)": total_demo,
        "Subtotal (USD)": total_demo / tipo_cambio
    })

for nombre_rubro in rubros_activos:
    if nombre_rubro == "Cielorrasos — PVC / Durlock" and sis_cielorraso == "Sin cielorraso":
        continue

    df_base = st.session_state["datos_editados"][nombre_rubro].copy()

    if nombre_rubro == "Cielorrasos — PVC / Durlock":
        if sis_cielorraso == "PVC":
            df_base = df_base[df_base["Material"].str.contains("PVC", case=False)]
        elif sis_cielorraso == "Durlock":
            df_base = df_base[~df_base["Material"].str.contains("PVC", case=False)]

    elif nombre_rubro == "Aberturas de Aluminio":
        if sis_aberturas == "Línea media (DVH)":
            df_base = df_base[~df_base["Material"].str.contains("económica", case=False)]
        elif sis_aberturas == "Línea económica (Vidrio simple)":
            df_base = df_base[~df_base["Material"].str.contains("DVH", case=False)]

    elif nombre_rubro == "Mano de Obra por Rubro":
        df_base = df_base[df_base["Material"].isin(tareas_mo_activas)]

    filas_det = []
    subtotal_rubro = 0.0

    for _, item in df_base.iterrows():
        if item["Tipo"] == "casa":
            cantidad = round(item["Factor"] * m2_casa, 2)
        elif item["Tipo"] == "galeria":
            cantidad = round(item["Factor"] * m2_galeria, 2)
        else:
            cantidad = item["Factor"]

        precio_act = round(item["Precio Base ($)"] * factor_inflacion, 2)
        subtotal = cantidad * precio_act
        subtotal_rubro += subtotal

        filas_det.append({
            "Material": item["Material"],
            "Unidad": item["Unidad"],
            "Cantidad": cantidad,
            "Precio Base ($)": item["Precio Base ($)"],
            "Precio Act. ($)": precio_act,
            "Subtotal ($)": subtotal,
        })

    detalles_calculados[nombre_rubro] = pd.DataFrame(filas_det)
    resumen_filas.append({
        "Rubro": nombre_rubro,
        "Etapa": ETAPA_POR_RUBRO[nombre_rubro],
        "Subtotal ($)": subtotal_rubro,
        "Subtotal (USD)": subtotal_rubro / tipo_cambio
    })

df_resumen = pd.DataFrame(resumen_filas, columns=["Rubro", "Etapa", "Subtotal ($)", "Subtotal (USD)"])
subtotal_rubros = df_resumen["Subtotal ($)"].sum() if not df_resumen.empty else 0.0
monto_imprevistos = subtotal_rubros * (imprevistos_pct / 100.0)
costo_obra = subtotal_rubros + monto_imprevistos
monto_honorarios = costo_obra * (honorarios_pct / 100.0)
monto_tramites = costo_obra * (tramites_pct / 100.0)
inversion_total = costo_obra + monto_honorarios + monto_tramites

if not df_resumen.empty and subtotal_rubros > 0:
    df_etapas = df_resumen.groupby("Etapa", as_index=False)[["Subtotal ($)", "Subtotal (USD)"]].sum()
    df_etapas["Incidencia (%)"] = (df_etapas["Subtotal ($)"] / subtotal_rubros) * 100.0
    df_etapas["Orden"] = df_etapas["Etapa"].apply(lambda x: ORDEN_ETAPAS.index(x) if x in ORDEN_ETAPAS else 99)
    df_etapas = df_etapas.sort_values("Orden").drop(columns=["Orden"])
else:
    df_etapas = pd.DataFrame(columns=["Etapa", "Subtotal ($)", "Subtotal (USD)", "Incidencia (%)"])

# --- PESTAÑAS ---
tab_cliente, tab_editar = st.tabs(["🏛️ Presentación Cliente", "✏️ Editar Precios"])

with tab_cliente:
    if df_resumen.empty:
        st.warning("Seleccioná al menos un rubro para calcular el presupuesto.")
    else:
        m1, m2 = st.columns(2)
        m1.metric("Costo de Obra ($)", formato_ars(costo_obra), delta=f"{formato_ars(costo_obra / m2_casa)} / m²", delta_color="off")
        m2.metric("Costo de Obra (USD)", formato_usd(costo_obra / tipo_cambio), delta=f"{formato_usd((costo_obra / m2_casa) / tipo_cambio)} / m²", delta_color="off")

        if incluir_honorarios:
            st.info(
                f"**Inversión Total (c/ Honorarios y Trámites):** "
                f"{formato_ars(inversion_total)} ({formato_usd(inversion_total / tipo_cambio)})"
            )

        st.subheader("Distribución por Etapas de Obra")
        df_et_show = df_etapas.copy()
        df_et_show["% Obra"] = df_et_show["Incidencia (%)"].map(lambda x: f"{x:.1f}%")
        df_et_show["Subtotal ($)"] = df_et_show["Subtotal ($)"].apply(formato_ars)
        df_et_show["Subtotal (USD)"] = df_et_show["Subtotal (USD)"].apply(formato_usd)
        st.dataframe(df_et_show[["Etapa", "% Obra", "Subtotal ($)", "Subtotal (USD)"]], width="stretch", hide_index=True)

        st.bar_chart(df_etapas.set_index("Etapa")["Subtotal (USD)"], height=220)

        with st.expander("📋 Ver tabla completa por rubro", expanded=False):
            df_r_show = df_resumen.copy()
            df_r_show["Subtotal ($)"] = df_r_show["Subtotal ($)"].apply(formato_ars)
            df_r_show["Subtotal (USD)"] = df_r_show["Subtotal (USD)"].apply(formato_usd)
            st.dataframe(df_r_show[["Rubro", "Subtotal ($)", "Subtotal (USD)"]], width="stretch", hide_index=True)

        st.divider()
        st.subheader("Exportar presentación")

        prefijo = "ObraNueva" if tipo_obra == "Casa desde 0" else "Refaccion"
        nombre_limpio = nombre_proyecto.strip().replace(" ", "_") or "Proyecto"

        col_pdf, col_xls = st.columns(2)
        with col_pdf:
            pdf_bytes = generar_pdf(
                nombre_proyecto, tipo_obra, m2_casa, m2_galeria, inflacion_pct,
                imprevistos_pct, tipo_cambio, sis_cielorraso, sis_aberturas,
                df_etapas, df_resumen, subtotal_rubros, monto_imprevistos,
                costo_obra, honorarios_pct, monto_honorarios, tramites_pct,
                monto_tramites, inversion_total
            )
            st.download_button(
                label="📄 Descargar PDF Cliente",
                data=pdf_bytes,
                file_name=f"Presupuesto_{prefijo}_{nombre_limpio}_{int(m2_casa)}m2.pdf",
                mime="application/pdf",
                width="stretch"
            )

        with col_xls:
            excel_bytes = generar_excel_export(
                df_etapas, df_resumen, detalles_calculados, tipo_obra, m2_casa, m2_galeria,
                inflacion_pct, imprevistos_pct, tipo_cambio, costo_obra, inversion_total
            )
            st.download_button(
                label="📊 Descargar Excel",
                data=excel_bytes,
                file_name=f"Presupuesto_{prefijo}_{nombre_limpio}_{int(m2_casa)}m2.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                width="stretch"
            )

with tab_editar:
    if not rubros_activos:
        st.warning("No hay rubros activos seleccionados para editar.")
    else:
        st.info("Tocá cualquier valor en **Precio Base ($)** para simular cambios en esta sesión. Para guardar cambios definitivos, editalos en tu Google Sheet.")
        rubro_sel = st.selectbox("Seleccioná el rubro a editar:", rubros_activos)

        df_actual = st.session_state["datos_editados"][rubro_sel]

        df_editado = st.data_editor(
            df_actual[["Material", "Unidad", "Precio Base ($)"]],
            column_config={
                "Material": st.column_config.TextColumn(disabled=True),
                "Unidad": st.column_config.TextColumn(disabled=True, width="small"),
                "Precio Base ($)": st.column_config.NumberColumn(min_value=0.0, step=500.0, format="$ %.0f"),
            },
            hide_index=True,
            width="stretch",
            key=f"editor_{rubro_sel}"
        )

        if not df_editado["Precio Base ($)"].equals(df_actual["Precio Base ($)"]):
            st.session_state["datos_editados"][rubro_sel]["Precio Base ($)"] = df_editado["Precio Base ($)"].values
            st.rerun()

        col_sync, col_reset = st.columns(2)
        with col_sync:
            if st.button("🔄 Recargar desde Google Sheets", width="stretch"):
                st.cache_data.clear()
                st.session_state.pop("datos_editados", None)
                st.rerun()
        with col_reset:
            if st.button("↩️ Restaurar precios cargados", width="stretch"):
                st.session_state["datos_editados"] = {k: v.copy() for k, v in datos_originales.items()}
                st.rerun()
