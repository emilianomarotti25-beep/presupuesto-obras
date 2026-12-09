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
GOOGLE_SHEET_ID = "https://docs.google.com/spreadsheets/d/19Vc-46hxBRiKTq28J76ItoG1PSyDUA_u_7E8DC8AgvU/edit?usp=sharing"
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
    pdf.set_font("Helvetica", "B
