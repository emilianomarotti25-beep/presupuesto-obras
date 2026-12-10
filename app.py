import os
import io
import math
import base64
import tempfile
import urllib.request
from datetime import date
import streamlit as st
import pandas as pd
import openpyxl
import ezdxf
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
ETAPA_POR_RUBRO["Escalera (acceso a Planta Alta)"] = "Obra Gruesa"

ORDEN_ETAPAS = ["Obra Gruesa", "Instalaciones", "Terminaciones", "Mano de Obra"]

RUBROS_EXCLUIDOS_REFACCION = {
    "Cimientos y Fundaciones",
    "Contrapiso",
    "Losa (viguetas y ladrillos)",
    "Metales, Perfilería y Chapas",
    "Galería / Porche Cubierto",
}

RUBROS_INSTALACIONES_HUMEDAS = {
    "Caños de Desagüe (Cloacal y Pluvial)",
    "Plomería / Agua — Termofusión",
    "Instalación de Gas",
}

KEYWORDS_ABERTURAS = (
    "PUERTA", "VENTANA", "VENTANAL", "ABERTURA", "PORTON",
    "CARP", "PTA", "VTA", "P1", "P2", "P3", "V1", "V2", "V3"
)


def es_bloque_abertura(nombre):
    n = nombre.upper()
    return any(k in n for k in KEYWORDS_ABERTURAS)


def precio_sugerido_bloque(nombre):
    n = nombre.upper()
    if "PORTON" in n:
        return 1800000.0
    if "VENTANAL" in n or "BALCON" in n:
        return 950000.0
    if "PUERTA" in n or "PTA" in n or n.startswith("P"):
        return 450000.0
    return 380000.0


# --- FUNCIONES DE LECTURA DXF ---
def detectar_unidad_dxf(archivo_bytes):
    """Lee $INSUNITS del DXF y devuelve (etiqueta_unidad, fue_detectada)."""
    with tempfile.NamedTemporaryFile(delete=False, suffix=".dxf") as tmp:
        tmp.write(archivo_bytes)
        tmp_path = tmp.name
    try:
        doc = ezdxf.readfile(tmp_path)
        codigo = int(doc.header.get("$INSUNITS", 0))
    except Exception:
        codigo = 0
    finally:
        if os.path.exists(tmp_path):
            os.remove(tmp_path)

    mapa = {6: "Metros (m)", 5: "Centímetros (cm)", 4: "Milímetros (mm)"}
    if codigo in mapa:
        return mapa[codigo], True
    return "Metros (m)", False


def area_poligono_2d(puntos):
    n = len(puntos)
    if n < 3:
        return 0.0
    suma = 0.0
    for i in range(n):
        x1, y1 = puntos[i]
        x2, y2 = puntos[(i + 1) % n]
        suma += (x1 * y2) - (x2 * y1)
    return abs(suma) * 0.5


def longitud_polilinea_2d(puntos, cerrada=False):
    if len(puntos) < 2:
        return 0.0
    total = 0.0
    for i in range(len(puntos) - 1):
        total += math.hypot(puntos[i + 1][0] - puntos[i][0], puntos[i + 1][1] - puntos[i][1])
    if cerrada and len(puntos) > 2:
        total += math.hypot(puntos[0][0] - puntos[-1][0], puntos[0][1] - puntos[-1][1])
    return total


def analizar_dxf(archivo_bytes, factor_unidad):
    """Lee un archivo DXF y devuelve áreas/longitudes por capa y conteo de bloques INSERT."""
    with tempfile.NamedTemporaryFile(delete=False, suffix=".dxf") as tmp:
        tmp.write(archivo_bytes)
        tmp_path = tmp.name

    try:
        doc = ezdxf.readfile(tmp_path)
        msp = doc.modelspace()
    finally:
        if os.path.exists(tmp_path):
            os.remove(tmp_path)

    resumen_capas = {}
    conteo_bloques = {}

    def asegurar_capa(nombre):
        if nombre not in resumen_capas:
            resumen_capas[nombre] = {"area_m2": 0.0, "longitud_m": 0.0, "poligonos": 0}

    for ent in msp:
        tipo = ent.dxftype()

        if tipo == "INSERT":
            nombre_bloque = str(ent.dxf.name).strip()
            if nombre_bloque and not nombre_bloque.startswith("*"):
                conteo_bloques[nombre_bloque] = conteo_bloques.get(nombre_bloque, 0) + 1
            continue

        capa = ent.dxf.layer
        asegurar_capa(capa)

        if tipo == "LWPOLYLINE":
            pts = [(p[0], p[1]) for p in ent.get_points("xy")]
            if len(pts) >= 2:
                cerrada = bool(ent.closed) or (len(pts) >= 3 and math.hypot(pts[0][0] - pts[-1][0], pts[0][1] - pts[-1][1]) < 1e-3)
                resumen_capas[capa]["longitud_m"] += longitud_polilinea_2d(pts, cerrada) * factor_unidad
                if cerrada and len(pts) >= 3:
                    resumen_capas[capa]["area_m2"] += area_poligono_2d(pts) * (factor_unidad ** 2)
                    resumen_capas[capa]["poligonos"] += 1

        elif tipo == "POLYLINE":
            pts = [(v.dxf.location.x, v.dxf.location.y) for v in ent.vertices]
            if len(pts) >= 2:
                cerrada = bool(ent.is_closed) or (len(pts) >= 3 and math.hypot(pts[0][0] - pts[-1][0], pts[0][1] - pts[-1][1]) < 1e-3)
                resumen_capas[capa]["longitud_m"] += longitud_polilinea_2d(pts, cerrada) * factor_unidad
                if cerrada and len(pts) >= 3:
                    resumen_capas[capa]["area_m2"] += area_poligono_2d(pts) * (factor_unidad ** 2)
                    resumen_capas[capa]["poligonos"] += 1

        elif tipo == "LINE":
            p1 = ent.dxf.start
            p2 = ent.dxf.end
            dist = math.hypot(p2.x - p1.x, p2.y - p1.y) * factor_unidad
            resumen_capas[capa]["longitud_m"] += dist

    resumen_filtrado = {
        k: v for k, v in resumen_capas.items()
        if v["area_m2"] > 0.01 or v["longitud_m"] > 0.01
    }
    return resumen_filtrado, conteo_bloques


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
    nombre_proyecto, tipo_obra, niveles, m2_pb, m2_pa, m2_casa, m2_galeria,
    inflacion_pct, imprevistos_pct, tipo_cambio, sis_cielorraso, sis_aberturas,
    df_etapas, df_resumen, subtotal_rubros, monto_imprevistos,
    costo_obra, honorarios_pct, monto_honorarios, tramites_pct,
    monto_tramites, inversion_total, nota_dxf=""
):
    pdf = FPDF()
    pdf.add_page()
    pdf.set_auto_page_break(auto=True, margin=15)

    if os.path.exists(LOGO_PATH):
        try:
            pdf.image(LOGO_PATH, x=175, y=10, w=22)
        except Exception:
            pass

    pdf.set_font("Helvetica", "B", 16)
    pdf.set_text_color(20, 45, 76)
    pdf.cell(160, 9, limpiar_pdf("Presupuesto Estimado de Obra"), ln=True)
    pdf.set_font("Helvetica", "", 10)
    pdf.set_text_color(90, 90, 90)
    pdf.cell(160, 5, limpiar_pdf(f"Proyecto / Cliente: {nombre_proyecto}  |  {tipo_obra} ({niveles})"), ln=True)
    pdf.cell(160, 5, limpiar_pdf(f"Fecha: {date.today().strftime('%d/%m/%Y')}  |  Zona: Sunchales / Rafaela, Santa Fe  |  TC: {formato_ars(tipo_cambio)}/USD"), ln=True)
    pdf.cell(160, 5, limpiar_pdf(f"Sistemas: Cielorraso {sis_cielorraso}  |  Aberturas {sis_aberturas}"), ln=True)
    if nota_dxf:
        pdf.cell(160, 5, limpiar_pdf(nota_dxf), ln=True)
    pdf.ln(4)

    if niveles == "2 Plantas (PB + PA)":
        texto_sup = f"PB {m2_pb:.1f} + PA {m2_pa:.1f} = {m2_casa:.1f} m²"
    else:
        etiqueta_m2 = "Superficie:" if tipo_obra == "Casa desde 0" else "Refacción:"
        texto_sup = f"{etiqueta_m2} {m2_casa:.1f} m²"

    pdf.set_text_color(0, 0, 0)
    pdf.set_fill_color(240, 244, 248)
    pdf.set_font("Helvetica", "B", 8.5)
    pdf.cell(62, 8, limpiar_pdf(texto_sup), border=1, fill=True, align="C")
    pdf.cell(42, 8, limpiar_pdf(f"Galería: {m2_galeria:.1f} m²"), border=1, fill=True, align="C")
    pdf.cell(43, 8, limpiar_pdf(f"Inflación: {inflacion_pct:.1f}%"), border=1, fill=True, align="C")
    pdf.cell(43, 8, limpiar_pdf(f"Imprevistos: {imprevistos_pct:.1f}%"), border=1, fill=True, align="C", ln=True)
    pdf.ln(5)

    # Bloque 1: Etapas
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

    # Bloque 2: Rubros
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

    pdf.ln(5)
    pdf.set_font("Helvetica", "I", 8)
    pdf.set_text_color(100, 100, 100)
    pdf.multi_cell(
        0, 4,
        limpiar_pdf(
            "Nota: Presupuesto orientativo estimado por índices de m² y/o cómputo de plano DXF. "
            "No incluye sanitarios, griferías, amoblamiento de cocina ni materiales de pintura final. "
            "Los valores en USD son referenciales al tipo de cambio indicado."
        )
    )

    return bytes(pdf.output())


def generar_excel_export(
    df_etapas, df_resumen, detalles_calculados, tipo_obra, niveles, m2_pb, m2_pa,
    m2_casa, m2_galeria, inflacion_pct, imprevistos_pct, tipo_cambio,
    costo_obra, inversion_total
):
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df_info = pd.DataFrame({
            "Dato": [
                "Tipo de obra", "Niveles", "Superficie Planta Baja (m²)",
                "Superficie Planta Alta (m²)", "Superficie Cubierta Total (m²)",
                "Superficie galería (m²)", "Inflación aplicada (%)",
                "Imprevistos (%)", "Tipo de cambio ($/USD)",
                "Costo de Obra ($)", "Costo de Obra (USD)",
                "Inversión Total ($)", "Inversión Total (USD)"
            ],
            "Valor": [
                tipo_obra, niveles, m2_pb, m2_pa, m2_casa, m2_galeria,
                inflacion_pct, imprevistos_pct, tipo_cambio,
                costo_obra, round(costo_obra / tipo_cambio, 2),
                inversion_total, round(inversion_total / tipo_cambio, 2)
            ]
        })
        df_info.to_excel(writer, sheet_name="Resumen", index=False, startrow=0)
        df_etapas.to_excel(writer, sheet_name="Resumen", index=False, startrow=15)
        df_resumen.to_excel(writer, sheet_name="Resumen", index=False, startrow=22)

        for nombre_rubro, hoja, _ in RUBROS:
            if nombre_rubro in detalles_calculados:
                detalles_calculados[nombre_rubro].to_excel(writer, sheet_name=hoja[:31], index=False)

        if "Demolición y Retiro de Escombros" in detalles_calculados:
            detalles_calculados["Demolición y Retiro de Escombros"].to_excel(
                writer, sheet_name="Demolicion_Escombros", index=False
            )

        if "Escalera (acceso a Planta Alta)" in detalles_calculados:
            detalles_calculados["Escalera (acceso a Planta Alta)"].to_excel(
                writer, sheet_name="Escalera_PA", index=False
            )

    return buffer.getvalue()


# --- INICIALIZACIÓN ---
defaults, datos_originales, fuente_datos = cargar_datos_excel(GOOGLE_SHEET_ID, ARCHIVO_EXCEL)

if "datos_editados" not in st.session_state:
    st.session_state["datos_editados"] = {k: v.copy() for k, v in datos_originales.items()}

if "inp_niveles" not in st.session_state:
    st.session_state["inp_niveles"] = "1 Planta (PB)"
if "inp_m2_pb" not in st.session_state:
    st.session_state["inp_m2_pb"] = float(defaults["m2_casa"])
if "inp_m2_pa" not in st.session_state:
    st.session_state["inp_m2_pa"] = 0.0
if "inp_m2_gal" not in st.session_state:
    st.session_state["inp_m2_gal"] = float(defaults["m2_galeria"])
if "dxf_info" not in st.session_state:
    st.session_state["dxf_info"] = None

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

# --- IMPORTADOR DE PLANO AUTOCAD (.DXF) ---
with st.expander("📐 Importar cómputo desde AutoCAD (.DXF)", expanded=False):
    st.caption(
        "Subí un plano `.dxf` con polilíneas cerradas (`PRES_PB_SECO`, `PRES_PB_HUMEDO`, `PRES_PA_SECO`, "
        "`PRES_PA_HUMEDO`, `PRES_GALERIA`, `PRES_MUROS`) y **bloques de aberturas** (ej. `PUERTA_EXT`, `VENTANA_150`)."
    )
    archivo_dxf = st.file_uploader("Seleccionar archivo .DXF", type=["dxf"], label_visibility="collapsed")

    opciones_unidad = ["Metros (m)", "Centímetros (cm)", "Milímetros (mm)"]
    factores_unidad = {"Metros (m)": 1.0, "Centímetros (cm)": 0.01, "Milímetros (mm)": 0.001}

    if archivo_dxf is not None:
        if st.session_state.get("ultimo_dxf_nombre") != archivo_dxf.name:
            unidad_det, detectada = detectar_unidad_dxf(archivo_dxf.getvalue())
            st.session_state["ultimo_dxf_nombre"] = archivo_dxf.name
            st.session_state["unidad_dxf_sel"] = unidad_det
            st.session_state["unidad_dxf_auto"] = detectada

        u_col1, u_col2 = st.columns([2, 1])
        with u_col1:
            if st.session_state.get("unidad_dxf_auto"):
                st.caption(f"📏 Unidad detectada en el DXF: **{st.session_state['unidad_dxf_sel']}** (podés cambiarla si hace falta).")
            else:
                st.caption("📏 El DXF no declara unidad interna; se asumió **Metros (m)** (podés cambiarla si hace falta).")
        with u_col2:
            unidad_dxf = st.selectbox(
                "Unidad",
                opciones_unidad,
                key="unidad_dxf_sel",
                label_visibility="collapsed"
            )

        factor_u = factores_unidad[unidad_dxf]

        try:
            capas_dxf, bloques_dxf = analizar_dxf(archivo_dxf.getvalue(), factor_u)
            if not capas_dxf and not bloques_dxf:
                st.warning("No se encontraron polilíneas, líneas ni bloques medibles en este DXF.")
            else:
                lista_capas = sorted(capas_dxf.keys())

                def preseleccionar(objetivo):
                    return [c for c in lista_capas if c.strip().upper() == objetivo]

                st.markdown("**1. Superficies y muros por capas:**")
                mc1, mc2 = st.columns(2)
                with mc1:
                    cap_pb_seco = st.multiselect("PB — Ambientes secos", lista_capas, default=preseleccionar("PRES_PB_SECO"))
                    cap_pb_hum = st.multiselect("PB — Locales húmedos (baños/cocina)", lista_capas, default=preseleccionar("PRES_PB_HUMEDO"))
                    cap_gal = st.multiselect("Galería / Semicubierto", lista_capas, default=preseleccionar("PRES_GALERIA"))
                with mc2:
                    cap_pa_seco = st.multiselect("PA — Ambientes secos", lista_capas, default=preseleccionar("PRES_PA_SECO"))
                    cap_pa_hum = st.multiselect("PA — Locales húmedos", lista_capas, default=preseleccionar("PRES_PA_HUMEDO"))
                    cap_muros = st.multiselect("Ejes de muros (ml, opcional)", lista_capas, default=preseleccionar("PRES_MUROS"))

                area_pb_seco = sum(capas_dxf[c]["area_m2"] for c in cap_pb_seco)
                area_pb_hum = sum(capas_dxf[c]["area_m2"] for c in cap_pb_hum)
                area_pa_seco = sum(capas_dxf[c]["area_m2"] for c in cap_pa_seco)
                area_pa_hum = sum(capas_dxf[c]["area_m2"] for c in cap_pa_hum)
                area_gal_dxf = sum(capas_dxf[c]["area_m2"] for c in cap_gal)
                ml_muros_dxf = sum(capas_dxf[c]["longitud_m"] for c in cap_muros)

                pb_total_dxf = round(area_pb_seco + area_pb_hum, 2)
                pa_total_dxf = round(area_pa_seco + area_pa_hum, 2)
                hum_total_dxf = round(area_pb_hum + area_pa_hum, 2)
                gal_total_dxf = round(area_gal_dxf, 2)

                # --- 2. Bloques de Aberturas ---
                aberturas_para_guardar = []
                if bloques_dxf:
                    st.divider()
                    st.markdown("**2. Aberturas por Bloques de AutoCAD (opcional):**")
                    lista_bloques = sorted(bloques_dxf.keys())
                    bloques_def = [b for b in lista_bloques if es_bloque_abertura(b)]
                    bloques_sel = st.multiselect(
                        "Seleccioná los bloques que corresponden a puertas / ventanas:",
                        lista_bloques,
                        default=bloques_def,
                        format_func=lambda b: f"{b} ({bloques_dxf[b]} un.)"
                    )
                    if bloques_sel:
                        df_blq_init = pd.DataFrame([
                            {
                                "Bloque": b,
                                "Cantidad": int(bloques_dxf[b]),
                                "Precio Unit. Base ($)": precio_sugerido_bloque(b),
                            }
                            for b in bloques_sel
                        ])
                        df_blq_edit = st.data_editor(
                            df_blq_init,
                            column_config={
                                "Bloque": st.column_config.TextColumn(disabled=True),
                                "Cantidad": st.column_config.NumberColumn(disabled=True, format="%d"),
                                "Precio Unit. Base ($)": st.column_config.NumberColumn(min_value=0.0, step=10000.0, format="$ %.0f"),
                            },
                            hide_index=True,
                            width="stretch",
                            key="editor_bloques_dxf"
                        )
                        aberturas_para_guardar = df_blq_edit.to_dict("records")
                else:
                    st.caption("No se detectaron bloques con nombre en este DXF (las aberturas seguirán calculándose por índice de m²).")

                total_un_abert = sum(int(x["Cantidad"]) for x in aberturas_para_guardar)
                st.info(
                    f"**Detectado:** PB: **{pb_total_dxf:.1f} m²** · PA: **{pa_total_dxf:.1f} m²** · "
                    f"Húmedos: **{hum_total_dxf:.1f} m²** · Galería: **{gal_total_dxf:.1f} m²**"
                    + (f" · Muros: **{ml_muros_dxf:.1f} ml**" if ml_muros_dxf > 0 else "")
                    + (f" · Aberturas: **{total_un_abert} un.**" if total_un_abert > 0 else "")
                )

                if st.button("✅ Aplicar cómputo del plano al presupuesto", width="stretch", type="primary"):
                    if pb_total_dxf + pa_total_dxf <= 0 and not aberturas_para_guardar:
                        st.error("Asigná al menos una capa de superficie o bloques de aberturas antes de aplicar.")
                    else:
                        if pb_total_dxf + pa_total_dxf > 0:
                            st.session_state["inp_m2_pb"] = max(1.0, pb_total_dxf)
                            st.session_state["inp_m2_pa"] = pa_total_dxf
                            st.session_state["inp_m2_gal"] = gal_total_dxf
                            st.session_state["inp_niveles"] = "2 Plantas (PB + PA)" if pa_total_dxf > 0 else "1 Planta (PB)"
                        st.session_state["dxf_info"] = {
                            "archivo": archivo_dxf.name,
                            "area_humeda": hum_total_dxf,
                            "ml_muros": round(ml_muros_dxf, 1),
                            "aberturas_bloques": aberturas_para_guardar,
                        }
                        st.rerun()
        except Exception as e:
            st.error(f"No se pudo leer el archivo DXF: {e}")

    if st.session_state["dxf_info"]:
        info = st.session_state["dxf_info"]
        n_abert = sum(int(x["Cantidad"]) for x in info.get("aberturas_bloques", []))
        st.success(
            f"Plano activo: **{info['archivo']}** "
            f"(Húmedos: {info['area_humeda']:.1f} m²"
            + (f" · Muros: {info['ml_muros']:.1f} ml" if info["ml_muros"] > 0 else "")
            + (f" · Aberturas exactas: {n_abert} un." if n_abert > 0 else "")
            + ")"
        )
        if st.button("🗑️ Quitar ajustes del plano DXF", width="stretch"):
            st.session_state["dxf_info"] = None
            st.rerun()

# --- DATOS GENERALES ---
with st.container(border=True):
    col_tipo, col_niv = st.columns(2)
    with col_tipo:
        tipo_obra = st.radio("Tipo de proyecto", ["Casa desde 0", "Refacción"], horizontal=True)
    with col_niv:
        niveles = st.radio("Niveles", ["1 Planta (PB)", "2 Plantas (PB + PA)"], horizontal=True, key="inp_niveles")

    nombre_proyecto = st.text_input(
        "Proyecto / Cliente",
        value="Vivienda Unifamiliar" if tipo_obra == "Casa desde 0" else "Refacción de Vivienda"
    )

    if niveles == "2 Plantas (PB + PA)":
        if st.session_state["inp_m2_pa"] <= 0:
            st.session_state["inp_m2_pa"] = max(1.0, round(st.session_state["inp_m2_pb"] * 0.45, 0))
        sp1, sp2, sp3 = st.columns(3)
        with sp1:
            m2_pb = st.number_input("Planta Baja (m²)", min_value=1.0, step=1.0, key="inp_m2_pb")
        with sp2:
            m2_pa = st.number_input("Planta Alta (m²)", min_value=1.0, step=1.0, key="inp_m2_pa")
        with sp3:
            m2_galeria = st.number_input("Galería (m²)", min_value=0.0, step=1.0, key="inp_m2_gal")
        m2_casa = m2_pb + m2_pa
        st.caption(f"Superficie cubierta total: **{m2_casa:.1f} m²** (Cimientos sobre PB ×1,25 · Contrapiso solo PB · Cubierta sobre proyección máxima)")
    else:
        etiqueta_m2 = "Casa (m²)" if tipo_obra == "Casa desde 0" else "A refaccionar (m²)"
        sp1, sp2 = st.columns(2)
        with sp1:
            m2_pb = st.number_input(etiqueta_m2, min_value=1.0, step=1.0, key="inp_m2_pb")
        with sp2:
            m2_galeria = st.number_input("Galería (m²)", min_value=0.0, step=1.0, key="inp_m2_gal")
        m2_pa = 0.0
        m2_casa = m2_pb

    c3, c4, c5 = st.columns(3)
    with c3:
        tipo_cambio = st.number_input("Dólar ($/USD)", min_value=1.0, value=1200.0, step=10.0)
    with c4:
        inflacion_pct = st.number_input("Inflación (%)", min_value=0.0, max_value=500.0, value=defaults["inflacion_pct"], step=1.0)
    with c5:
        imp_default = 0.0 if tipo_obra == "Casa desde 0" else 10.0
        imprevistos_pct = st.number_input("Imprevistos (%)", min_value=0.0, max_value=50.0, value=imp_default, step=1.0)

# --- AJUSTES POR AMBIENTES / MUROS / BLOQUES (SI HAY DXF) ---
factor_humedo = 1.0
factor_muros = 1.0
nota_dxf_pdf = ""
aberturas_dxf_activas = []

if st.session_state["dxf_info"]:
    info_dxf = st.session_state["dxf_info"]
    area_hum = info_dxf["area_humeda"]
    ml_muros = info_dxf["ml_muros"]
    aberturas_dxf_activas = info_dxf.get("aberturas_bloques", [])

    if area_hum > 0 and m2_casa > 0:
        ratio_hum = area_hum / m2_casa
        factor_humedo = max(0.65, min(1.80, ratio_hum / 0.15))

    if ml_muros > 0 and m2_casa > 0:
        ratio_muros = ml_muros / m2_casa
        factor_muros = max(0.70, min(1.60, ratio_muros / 0.90))

    partes_nota = [f"Base DXF ({info_dxf['archivo']})"]
    if area_hum > 0:
        partes_nota.append(f"Húmedos x{factor_humedo:.2f}")
    if ml_muros > 0:
        partes_nota.append(f"Muros x{factor_muros:.2f}")
    if aberturas_dxf_activas:
        tot_ab = sum(int(x["Cantidad"]) for x in aberturas_dxf_activas)
        partes_nota.append(f"Aberturas exactas: {tot_ab} un.")

    nota_dxf_pdf = " | ".join(partes_nota)
    st.caption(f"📐 {nota_dxf_pdf}")

# --- SISTEMAS CONSTRUCTIVOS, ESCALERA Y HONORARIOS ---
with st.expander("⚙️ Sistemas constructivos, Escalera y Honorarios", expanded=(niveles == "2 Plantas (PB + PA)")):
    s1, s2 = st.columns(2)
    with s1:
        sis_cielorraso = st.selectbox("Sistema de Cielorraso", ["Durlock", "PVC", "Sin cielorraso"])
    with s2:
        if aberturas_dxf_activas:
            sis_aberturas = "Por bloques DXF (exacto)"
            st.text_input("Calidad de Aberturas", value=sis_aberturas, disabled=True)
        else:
            sis_aberturas = st.selectbox("Calidad de Aberturas", ["Mixto (Excel)", "Línea media (DVH)", "Línea económica (Vidrio simple)"])

    incluir_escalera = False
    tipo_escalera = "Horm
