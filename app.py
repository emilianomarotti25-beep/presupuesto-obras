import os
import io
import re
import math
import base64
import tempfile
import unicodedata
import urllib.request
from datetime import date
import streamlit as st
import pandas as pd
import openpyxl
import ezdxf
from fpdf import FPDF

# --- CONFIGURACIÓN PRINCIPAL ---
ARCHIVO_EXCEL = "Planilla_Materiales_Construccion_Sunchales_Rafaela (1).xlsx"
GOOGLE_SHEET_ID = "19Vc-46hxBRiKTq28J76ItoG1PSyDUA_u_7E8DC8AgvU"  # <-- Pegá acá el ID de tu Google Sheet (lo que está entre /d/ y /edit)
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

KW_HUMEDO = ("BANO", "TOILET", "COCINA", "LAVADERO", "ANTEBANO", "SUITE", "SANIT")
KW_GALERIA = ("GALERIA", "QUINCHO", "COCHERA", "PORCHE", "SEMICUB", "PERGOLA", "BALCON", "GARAGE")
KW_SECO = (
    "DORM", "ESTAR", "COMEDOR", "LIVING", "PASILLO", "PASO", "HALL",
    "ESTUDIO", "ESCRITORIO", "VESTIDOR", "DEPOSITO", "RECEPCION", "OFICINA", "LOCAL"
)
KW_TOTAL_PB = ("CUBIERTA PB", "CUB. PB", "PLANTA BAJA", "SUP. PB", "SUPERFICIE PB", "CUBIERTA PLANTA BAJA")
KW_TOTAL_PA = ("CUBIERTA PA", "CUB. PA", "PLANTA ALTA", "SUP. PA", "SUPERFICIE PA", "CUBIERTA PLANTA ALTA")
KW_TOTAL_GAL = ("SEMICUBIERTA", "SEMI CUBIERTA", "SUP. GALERIA", "SUPERFICIE GALERIA")


def normalizar_txt(s):
    s = unicodedata.normalize("NFD", str(s))
    s = "".join(c for c in s if unicodedata.category(c) != "Mn")
    return s.upper().strip()


def limpiar_mtext(texto):
    t = re.sub(r"\{\\[^;]+;", "", str(texto))
    t = re.sub(r"\\[A-Za-z0-9]+;?", " ", t)
    t = t.replace("\\P", " ").replace("{", "").replace("}", "")
    return re.sub(r"\s+", " ", t).strip()


def clasificar_ambiente(texto):
    t = normalizar_txt(texto)
    planta = "PA" if any(k in t for k in ("PLANTA ALTA", "P.A.", " PA ", "NIVEL 1", "1ER PISO")) else "PB"
    if any(k in t for k in KW_GALERIA):
        return "Galeria", planta
    if any(k in t for k in KW_HUMEDO):
        return "Humedo", planta
    if any(k in t for k in KW_SECO):
        return "Seco", planta
    return None, planta


def es_bloque_abertura(nombre):
    n = normalizar_txt(nombre)
    if "SIMBOL" in n or "NORTE" in n or "NIVEL" in n or "COTA" in n:
        return False
    return any(k in n for k in KEYWORDS_ABERTURAS)


def precio_sugerido_bloque(nombre):
    n = normalizar_txt(nombre)
    if "PORTON" in n:
        return 1800000.0
    if "VENTANAL" in n or "BALCON" in n:
        return 950000.0
    if "PUERTA" in n or "PTA" in n or n.startswith("P"):
        return 450000.0
    return 380000.0


# --- FUNCIONES GEOMÉTRICAS Y DE LECTURA INTELIGENTE DXF ---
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


def punto_en_poligono(x, y, poly):
    dentro = False
    n = len(poly)
    j = n - 1
    for i in range(n):
        xi, yi = poly[i]
        xj, yj = poly[j]
        intersecta = ((yi > y) != (yj > y)) and (x < (xj - xi) * (y - yi) / ((yj - yi) or 1e-12) + xi)
        if intersecta:
            dentro = not dentro
        j = i
    return dentro


def detectar_unidad_inteligente_dxf(archivo_bytes):
    """Combina $INSUNITS con análisis real de dimensiones del dibujo para evitar falsos milímetros."""
    with tempfile.NamedTemporaryFile(delete=False, suffix=".dxf") as tmp:
        tmp.write(archivo_bytes)
        tmp_path = tmp.name
    try:
        doc = ezdxf.readfile(tmp_path)
        msp = doc.modelspace()
        codigo = int(doc.header.get("$INSUNITS", 0))

        longitudes = []
        for ent in msp:
            t = ent.dxftype()
            if t == "LINE":
                p1, p2 = ent.dxf.start, ent.dxf.end
                d = math.hypot(p2.x - p1.x, p2.y - p1.y)
                if d > 0.05:
                    longitudes.append(d)
            elif t == "LWPOLYLINE":
                pts = [(p[0], p[1]) for p in ent.get_points("xy")]
                for i in range(len(pts) - 1):
                    d = math.hypot(pts[i + 1][0] - pts[i][0], pts[i + 1][1] - pts[i][1])
                    if d > 0.05:
                        longitudes.append(d)
            if len(longitudes) >= 400:
                break
    except Exception:
        return "Metros (m)", "Asumida por defecto"
    finally:
        if os.path.exists(tmp_path):
            os.remove(tmp_path)

    if longitudes:
        longitudes.sort()
        p75 = longitudes[int(len(longitudes) * 0.75)]
        # Heurística arquitectónica: muros/ambientes en metros suelen medir entre 0.5 y 35
        if p75 <= 60.0:
            if codigo in (4, 5):
                return "Metros (m)", "Auto-corregida a Metros por escala real del dibujo"
            return "Metros (m)", "Detectada por escala del dibujo"
        elif 60.0 < p75 <= 1800.0:
            return "Centímetros (cm)", "Detectada por escala del dibujo (cm)"
        else:
            return "Milímetros (mm)", "Detectada por escala del dibujo (mm)"

    mapa = {6: "Metros (m)", 5: "Centímetros (cm)", 4: "Milímetros (mm)"}
    return mapa.get(codigo, "Metros (m)"), "Leída de encabezado CAD"


def analizar_dxf(archivo_bytes, factor_unidad):
    """Extrae ambientes automáticos (por textos y polígonos), capas y bloques INSERT."""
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
    poligonos = []
    textos = []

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

        if tipo in ("TEXT", "MTEXT"):
            try:
                if tipo == "TEXT":
                    raw = ent.dxf.text
                    pos = ent.dxf.insert
                else:
                    raw = ent.text
                    pos = ent.dxf.insert
                limpio = limpiar_mtext(raw)
                if limpio and len(limpio) >= 2:
                    textos.append({
                        "texto": limpio,
                        "x": float(pos.x) * factor_unidad,
                        "y": float(pos.y) * factor_unidad,
                        "capa": ent.dxf.layer,
                    })
            except Exception:
                pass
            continue

        capa = ent.dxf.layer
        asegurar_capa(capa)

        if tipo == "LWPOLYLINE":
            pts_raw = [(p[0], p[1]) for p in ent.get_points("xy")]
            if len(pts_raw) >= 2:
                cerrada = bool(ent.closed) or (
                    len(pts_raw) >= 3 and math.hypot(pts_raw[0][0] - pts_raw[-1][0], pts_raw[0][1] - pts_raw[-1][1]) < 1e-2
                )
                resumen_capas[capa]["longitud_m"] += longitud_polilinea_2d(pts_raw, cerrada) * factor_unidad
                if cerrada and len(pts_raw) >= 3:
                    pts_m = [(x * factor_unidad, y * factor_unidad) for x, y in pts_raw]
                    area_m2 = area_poligono_2d(pts_m)
                    resumen_capas[capa]["area_m2"] += area_m2
                    resumen_capas[capa]["poligonos"] += 1
                    if 0.8 <= area_m2 <= 600.0:
                        poligonos.append({"pts": pts_m, "area_m2": area_m2, "capa": capa})

        elif tipo == "POLYLINE":
            pts_raw = [(v.dxf.location.x, v.dxf.location.y) for v in ent.vertices]
            if len(pts_raw) >= 2:
                cerrada = bool(ent.is_closed) or (
                    len(pts_raw) >= 3 and math.hypot(pts_raw[0][0] - pts_raw[-1][0], pts_raw[0][1] - pts_raw[-1][1]) < 1e-2
                )
                resumen_capas[capa]["longitud_m"] += longitud_polilinea_2d(pts_raw, cerrada) * factor_unidad
                if cerrada and len(pts_raw) >= 3:
                    pts_m = [(x * factor_unidad, y * factor_unidad) for x, y in pts_raw]
                    area_m2 = area_poligono_2d(pts_m)
                    resumen_capas[capa]["area_m2"] += area_m2
                    resumen_capas[capa]["poligonos"] += 1
                    if 0.8 <= area_m2 <= 600.0:
                        poligonos.append({"pts": pts_m, "area_m2": area_m2, "capa": capa})

        elif tipo == "HATCH":
            try:
                for path in ent.paths:
                    if hasattr(path, "vertices") and len(path.vertices) >= 3:
                        pts_m = [(v[0] * factor_unidad, v[1] * factor_unidad) for v in path.vertices]
                        area_m2 = area_poligono_2d(pts_m)
                        if 0.8 <= area_m2 <= 600.0:
                            resumen_capas[capa]["area_m2"] += area_m2
                            resumen_capas[capa]["poligonos"] += 1
                            poligonos.append({"pts": pts_m, "area_m2": area_m2, "capa": capa})
            except Exception:
                pass

        elif tipo == "LINE":
            p1, p2 = ent.dxf.start, ent.dxf.end
            dist = math.hypot(p2.x - p1.x, p2.y - p1.y) * factor_unidad
            resumen_capas[capa]["longitud_m"] += dist

    # --- DETECCIÓN AUTOMÁTICA DE AMBIENTES Y PLANILLA MUNICIPAL ---
    ambientes_detectados = []
    poligonos_usados = set()
    totales_planilla = {"pb": 0.0, "pa": 0.0, "gal": 0.0}

    patron_m2 = re.compile(r"(\d{1,4}(?:[.,]\d{1,2})?)\s*(?:M2|M²|MTS2)\b", re.IGNORECASE)
    patron_num = re.compile(r"\b(\d{1,3}[.,]\d{1,2})\b")

    for idx_t, item_t in enumerate(textos):
        txt = item_t["texto"]
        txt_norm = normalizar_txt(txt)

        # 1. Buscar totales de cuadro municipal de superficies
        m_sup = patron_m2.search(txt_norm)
        if m_sup:
            val_m2 = float(m_sup.group(1).replace(",", "."))
            if 15.0 <= val_m2 <= 1500.0:
                if any(k in txt_norm for k in KW_TOTAL_GAL):
                    totales_planilla["gal"] = max(totales_planilla["gal"], val_m2)
                    continue
                if any(k in txt_norm for k in KW_TOTAL_PA):
                    totales_planilla["pa"] = max(totales_planilla["pa"], val_m2)
                    continue
                if any(k in txt_norm for k in KW_TOTAL_PB):
                    totales_planilla["pb"] = max(totales_planilla["pb"], val_m2)
                    continue

        # 2. Clasificar si el texto nombra un ambiente (Dormitorio, Baño, Cocina, Galería, etc.)
        cat, planta_txt = clasificar_ambiente(txt_norm)
        if not cat:
            continue

        if "PA" in normalizar_txt(item_t["capa"]) or "ALTA" in normalizar_txt(item_t["capa"]):
            planta_txt = "PA"

        area_amb = 0.0
        metodo = ""

        # Caso A: El mismo texto incluye los m² (ej. "DORMITORIO 12.50 m2")
        if m_sup:
            val = float(m_sup.group(1).replace(",", "."))
            if 1.0 <= val <= 250.0:
                area_amb = val
                metodo = "Texto directo"

        # Caso B: Hay un texto vecino muy cercano (menos de 2.2 m) que dice "12.40 m2" o "S=12.40"
        if area_amb == 0.0:
            mejor_dist = 2.2
            for idx_v, vecino in enumerate(textos):
                if idx_v == idx_t:
                    continue
                d = math.hypot(vecino["x"] - item_t["x"], vecino["y"] - item_t["y"])
                if d <= mejor_dist:
                    v_norm = normalizar_txt(vecino["texto"])
                    mv = patron_m2.search(v_norm)
                    if not mv and ("SUP" in v_norm or "AREA" in v_norm or "S=" in v_norm or "A=" in v_norm):
                        mv = patron_num.search(v_norm)
                    if mv:
                        val = float(mv.group(1).replace(",", "."))
                        if 1.0 <= val <= 250.0:
                            area_amb = val
                            mejor_dist = d
                            metodo = "Etiqueta cercana"

        # Caso C: El texto está adentro de una polilínea cerrada o hatch (elegimos el polígono más ajustado)
        if area_amb == 0.0 and poligonos:
            candidatos = []
            for idx_p, poly in enumerate(poligonos):
                if idx_p in poligonos_usados:
                    continue
                if 1.2 <= poly["area_m2"] <= 220.0 and punto_en_poligono(item_t["x"], item_t["y"], poly["pts"]):
                    candidatos.append((poly["area_m2"], idx_p))
            if candidatos:
                candidatos.sort(key=lambda x: x[0])
                area_amb, idx_ganador = candidatos[0]
                poligonos_usados.add(idx_ganador)
                metodo = f"Polígono ({poligonos[idx_ganador]['capa']})"

        if area_amb > 0:
            nombre_limpio = re.sub(r"\d{1,3}[.,]\d{1,2}\s*(?:m2|m²|mts2)?", "", txt, flags=re.IGNORECASE).strip(" -:/")
            ambientes_detectados.append({
                "Incluir": True,
                "Ambiente": nombre_limpio[:35] or cat,
                "Planta": planta_txt,
                "Tipo": cat,
                "Superficie (m²)": round(area_amb, 2),
                "Origen": metodo,
            })

    resumen_filtrado = {
        k: v for k, v in resumen_capas.items()
        if v["area_m2"] > 0.01 or v["longitud_m"] > 0.01
    }
    return resumen_filtrado, conteo_bloques, ambientes_detectados, totales_planilla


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

# --- IMPORTADOR INTELIGENTE DE PLANO AUTOCAD (.DXF) ---
with st.expander("📐 Importar cómputo automático desde AutoCAD (.DXF)", expanded=False):
    st.caption(
        "Subí cualquier plano `.dxf`: la app detecta automáticamente la escala real, los ambientes por texto/polígonos, "
        "cuadros municipales de superficie y bloques de aberturas."
    )
    archivo_dxf = st.file_uploader("Seleccionar archivo .DXF", type=["dxf"], label_visibility="collapsed")

    opciones_unidad = ["Metros (m)", "Centímetros (cm)", "Milímetros (mm)"]
    factores_unidad = {"Metros (m)": 1.0, "Centímetros (cm)": 0.01, "Milímetros (mm)": 0.001}

    if archivo_dxf is not None:
        if st.session_state.get("ultimo_dxf_nombre") != archivo_dxf.name:
            unidad_det, motivo_u = detectar_unidad_inteligente_dxf(archivo_dxf.getvalue())
            st.session_state["ultimo_dxf_nombre"] = archivo_dxf.name
            st.session_state["unidad_dxf_sel"] = unidad_det
            st.session_state["unidad_dxf_motivo"] = motivo_u

        u_col1, u_col2 = st.columns([2,
