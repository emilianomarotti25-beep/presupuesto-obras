import io
import json
import os
import re
import unicodedata
import urllib.request
from datetime import date
import streamlit as st
import pandas as pd
import openpyxl
from fpdf import FPDF

st.set_page_config(
    page_title="Presupuesto de Obra — Estudio",
    page_icon="🏛️",
    layout="wide"
)

ARCHIVO_EXCEL_DEFAULT = "Planilla_Materiales_Construccion_Sunchales_Rafaela (1).xlsx"
GSHEET_ID_DEFAULT = "19Vc-46hxBRiKTq28J76ItoG1PSyDUA_u_7E8DC8AgvU"
HOJA_UNIFICADA = "Unificada"
HOJA_DATOS_GENERALES = "Datos_Generales"

COLS_ESPACIALES_BASE = {
    "M2 de Pb": 8,          # Col I
    "M2 de Pa": 9,          # Col J
    "M2 de Techo": 10,      # Col K
    "Baños": 11,            # Col L
    "Parrilla": 12,         # Col M
    "Aberturas": 13,        # Col N
    "M_Cerco": 14,          # Col O
    "M2_Pileta": 15,        # Col P
    "M2_Parquizado": 16,    # Col Q
    "M2_Cocina": 17,        # Col R
    "Hogar_leño": 18,       # Col S
    "M_Escalera": 19,       # Col T
}

TIPOLOGIAS_ABERTURAS_CONOCIDAS = {
    "puertaplaca",
    "puerta_placa",
    "puerta placa",
    "puerta_aluminio",
    "puerta aluminio",
    "porton",
    "panos_fijos",
    "panos fijos",
    "ventanas",
    "ventana",
    "mamparas",
    "mampara",
    "puertas_ventanas",
    "puertas ventanas",
    "puerta ventana",
}

ORDEN_ETAPAS = [
    "Obra Gruesa",
    "Instalaciones",
    "Terminaciones y Equipamiento",
    "Exteriores y Adicionales",
]


def limpiar_clave(texto) -> str:
    if texto is None:
        return ""
    s = unicodedata.normalize("NFKD", str(texto)).encode("ascii", "ignore").decode("ascii")
    return re.sub(r"\s+", " ", s.strip().lower())


def es_fila_de_aberturas(rubro: str, material: str, tiene_col_n_activa: bool) -> bool:
    """Filtra estrictamente carpinterías reales para no mezclar equipamiento ni otros rubros."""
    r_clean = limpiar_clave(rubro)
    m_clean = limpiar_clave(material)
    if "abertura" in r_clean or "carpinteria" in r_clean:
        return True
    if m_clean in TIPOLOGIAS_ABERTURAS_CONOCIDAS:
        return True
    if tiene_col_n_activa and not any(
        excl in r_clean for excl in ["cocina", "bano", "electr", "ilumin", "parrilla", "cerco", "calefac", "clima", "aire", "cortin"]
    ):
        return True
    return False


def clasificar_etapa(rubro: str) -> str:
    r = limpiar_clave(rubro)
    if any(k in r for k in [
        "preliminar", "cimiento", "estructura", "contrapiso", "entrepiso",
        "losa", "pared", "mampost", "techo", "escalera", "demolici", "derrumbe", "plano"
    ]):
        return "Obra Gruesa"
    if any(k in r for k in [
        "desague", "plomer", "termofus", "agua", "gas",
        "electr", "calefac", "refriger"
    ]):
        return "Instalaciones"
    if any(k in r for k in ["parrilla", "cerco", "pileta", "parquiz", "hogar", "galer"]):
        return "Exteriores y Adicionales"
    return "Terminaciones y Equipamiento"


def a_float(valor, default=0.0) -> float:
    """Convierte floats nativos de Excel o strings con formato US/AR sin confundir comas de miles."""
    if valor is None or isinstance(valor, bool):
        return default
    if isinstance(valor, (int, float)):
        return default if pd.isna(valor) else float(valor)
    s = str(valor).strip()
    if s in ("", "-", "—", "None", "nan", "#VALUE!", "#¡VALOR!", "#REF!", "#N/A", "#NAME?", "Loading..."):
        return default
    if re.match(r"^\d{1,2}/\d{1,2}/\d{2,4}$", s):
        return default
    es_porcentaje = "%" in s
    s = s.replace("$", "").replace("USD", "").replace("%", "").replace(" ", "")
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif s.count(",") > 1:
        s = s.replace(",", "")
    elif "," in s:
        partes = s.split(",")
        if len(partes) == 2 and len(partes[1]) == 3 and len(partes[0]) <= 3 and partes[0].lstrip("-").isdigit():
            s = s.replace(",", "")
        else:
            s = s.replace(",", ".")
    try:
        num = float(s)
        return num / 100.0 if es_porcentaje and abs(num) > 1.5 else num
    except ValueError:
        return default


def normalizar_texto(val, default="") -> str:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return default
    s = str(val).strip()
    return default if s in ("", "-", "—", "None", "nan", "#VALUE!", "#¡VALOR!", "#NAME?") else s


def es_si(val) -> bool:
    return limpiar_clave(val) in ("si", "yes", "1", "true")


def celda_variable_activa(val_evaluado, val_formula=None) -> bool:
    """Detecta si una columna espacial (I..T o W) está vinculada a la fila."""
    if isinstance(val_formula, str):
        f_str = val_formula.strip()
        if f_str.startswith("="):
            return True
        if f_str in ("", "-", "—") or limpiar_clave(f_str) in ("no", "si"):
            return False
    if val_evaluado is None or isinstance(val_evaluado, bool):
        return False
    if isinstance(val_evaluado, (int, float)):
        return not pd.isna(val_evaluado)
    s = str(val_evaluado).strip()
    if s in ("", "-", "—", "None", "nan") or limpiar_clave(s) in ("no", "si"):
        return False
    try:
        float(s.replace(",", "."))
        return True
    except ValueError:
        return False


def clasificar_regla_am(f_am_raw, val_al: float, val_am: float, val_u, val_v, rubro: str) -> str:
    """
    Interpreta la fórmula real de la columna AM (Subtotal_3) en Unificada:
      - 'anular_si': pone el ítem en $ 0 cuando Ampliación es 'Si' (ej. Entrepiso en Ampliación PA).
      - 'solo_si': solo cobra el ítem cuando Ampliación es 'Si' y lo pone en $ 0 cuando es 'No'.
      - 'anular_siempre': celda AM fijada manualmente en 0.
      - 'recargo': suma el % de ampliación (Datos_Generales!F3) cuando Ampliación es 'Si'.
      - 'ninguno': conserva el subtotal AL sin recargo ni anulación.
    """
    if f_am_raw is not None and str(f_am_raw).strip() == "0":
        return "anular_siempre"

    f_am = str(f_am_raw or "").upper().replace("$", "").replace(" ", "").replace('"', "'")
    r_clean = limpiar_clave(rubro)

    if "F3" in f_am:
        return "recargo"

    if ("IF(" in f_am or "SI(" in f_am) and (",0," in f_am or ",0)" in f_am or ";0;" in f_am or ";0)" in f_am):
        if "'NO'" in f_am and (f_am.endswith(",0)") or f_am.endswith(";0)")):
            return "anular_si"
        if ("'SI'" in f_am or "'SÍ'" in f_am) and (",0," in f_am or ";0;" in f_am):
            return "anular_si"
        if ("'SI'" in f_am or "'SÍ'" in f_am) and (f_am.endswith(",0)") or f_am.endswith(";0)")):
            return "solo_si"
        if val_al > 0 and val_am == 0 and (es_si(val_u) or es_si(val_v)):
            return "anular_si"
        if val_al > 0 and val_am == 0 and not (es_si(val_u) or es_si(val_v)):
            return "solo_si"
        return "anular_si"

    if val_al > 0 and val_am == 0 and (es_si(val_u) or es_si(val_v)):
        return "anular_si"
    if val_al > 0 and val_am > val_al * 1.001 and (es_si(val_u) or es_si(val_v)):
        return "recargo"
    if "entrepiso" in r_clean and (limpiar_clave(val_v) in ("si", "no") or "C4" in f_am):
        return "anular_si"

    return "ninguno"


def formato_ars(valor: float) -> str:
    return f"$ {valor:,.0f}".replace(",", ".")


def formato_usd(valor: float, decimales: int = 0) -> str:
    if decimales > 0:
        txt = f"{valor:,.{decimales}f}".replace(",", "X").replace(".", ",").replace("X", ".")
        return f"USD {txt}"
    return f"USD {valor:,.0f}".replace(",", ".")


def limpiar_pdf(texto: str) -> str:
    return (
        str(texto)
        .replace("—", "-")
        .replace("–", "-")
        .replace("²", "2")
        .encode("latin-1", "replace")
        .decode("latin-1")
    )


def exportar_bytes_pdf(pdf: FPDF) -> bytes:
    try:
        salida = pdf.output()
        if isinstance(salida, (bytes, bytearray)):
            return bytes(salida)
        if isinstance(salida, str):
            return salida.encode("latin-1")
    except TypeError:
        pass
    salida_s = pdf.output(dest="S")
    if isinstance(salida_s, (bytes, bytearray)):
        return bytes(salida_s)
    return str(salida_s).encode("latin-1")


@st.cache_data(ttl=900, show_spinner=False)
def obtener_dolar_blue_api() -> tuple[float, float, str]:
    try:
        req = urllib.request.Request(
            "https://dolarapi.com/v1/dolares/blue",
            headers={"User-Agent": "Mozilla/5.0"}
        )
        with urllib.request.urlopen(req, timeout=5) as resp:
            data = json.loads(resp.read().decode("utf-8"))
            venta = float(data.get("venta") or 0.0)
            compra = float(data.get("compra") or 0.0)
            if venta > 100:
                return venta, compra, "DolarApi.com (en vivo)"
    except Exception:
        pass

    try:
        req2 = urllib.request.Request(
            "https://api.bluelytics.com.ar/v2/latest",
            headers={"User-Agent": "Mozilla/5.0"}
        )
        with urllib.request.urlopen(req2, timeout=5) as resp2:
            data2 = json.loads(resp2.read().decode("utf-8"))
            blue = data2.get("blue", {})
            venta = float(blue.get("value_sell") or 0.0)
            compra = float(blue.get("value_buy") or 0.0)
            if venta > 100:
                return venta, compra, "Bluelytics (en vivo)"
    except Exception:
        pass

    return 0.0, 0.0, ""


def detectar_esquema_columnas(encabezados: list) -> dict:
    hdrs = [limpiar_clave(h) for h in encabezados]

    def buscar_col(terminos: list, default_idx: int, desde: int = 0) -> int:
        for i in range(desde, len(hdrs)):
            if all(t in hdrs[i] for t in terminos):
                return i
        return default_idx

    tiene_amp_pb = any("ampliacion" in h and "pb" in h for h in hdrs[18:26])
    tiene_amp_pa = any("ampliacion" in h and "pa" in h for h in hdrs[18:26])
    tiene_demol = any("demol" in h or "derrumbe" in h for h in hdrs[18:26])

    if tiene_amp_pb and tiene_amp_pa:
        col_al = buscar_col(["subtotal_2"], -1, 30)
        if col_al < 0:
            col_al = buscar_col(["incluye_factores"], 37, 30)
        col_am = buscar_col(["subtotal_3"], -1, 31)
        if col_am < 0:
            col_am = buscar_col(["incluye_ampliacion"], 38, 31)

        return {
            "amp_pb": buscar_col(["ampliacion", "pb"], 20, 18),
            "amp_pa": buscar_col(["ampliacion", "pa"], 21, 18),
            "demol": buscar_col(["demol"], 22, 18) if tiene_demol else -1,
            "unif_metros": buscar_col(["unificado", "metros"], 23, 20),
            "unif_cant": buscar_col(["unificado", "cantidad"], 24, 20),
            "abert_cant": 25,
            "abert_m2": 26,
            "incidencia": buscar_col(["incidencia"], 27, 22),
            "precio_base": buscar_col(["precio", "unitario"], 31, 25),
            "precio_act": buscar_col(["actualizado"], 32, 26),
            "tipo_const": buscar_col(["tipo", "construc"], 33, 27),
            "calidad": buscar_col(["calidad"], 34, 28),
            "factor_mo": buscar_col(["mano_de_obra"], 35, 29),
            "sub_factores": col_al,
            "sub_ampliacion": col_am,
        }

    if tiene_demol:
        return {
            "amp_pb": buscar_col(["ampliacion"], 20, 18),
            "amp_pa": -1,
            "demol": buscar_col(["demol"], 21, 18),
            "unif_metros": 22,
            "unif_cant": 23,
            "abert_cant": 24,
            "abert_m2": 25,
            "incidencia": 26,
            "precio_base": 30,
            "precio_act": 31,
            "tipo_const": 32,
            "calidad": 33,
            "factor_mo": 34,
            "sub_factores": 36,
            "sub_ampliacion": 37,
        }

    return {
        "amp_pb": -1,
        "amp_pa": -1,
        "demol": -1,
        "unif_metros": 20,
        "unif_cant": 21,
        "abert_cant": 22,
        "abert_m2": 23,
        "incidencia": 24,
        "precio_base": 28,
        "precio_act": 29,
        "tipo_const": 30,
        "calidad": 31,
        "factor_mo": 32,
        "sub_factores": 34,
        "sub_ampliacion": -1,
    }


def extraer_aberturas_datos_generales(matriz_dg: list) -> dict:
    """Extrae {tipologia_normalizada: (cant, m2)} desde Datos_Generales (B18:E24)."""
    mapa_dg = {}
    if not matriz_dg:
        return mapa_dg
    for fila in matriz_dg:
        fila_ext = list(fila) + [None] * max(0, 6 - len(fila))
        etiqueta = limpiar_clave(fila_ext[1])
        if etiqueta in TIPOLOGIAS_ABERTURAS_CONOCIDAS:
            cant = a_float(fila_ext[2], 0.0)
            m2 = a_float(fila_ext[4], 0.0)
            mapa_dg[etiqueta] = (cant, m2)
    return mapa_dg


def aplicar_datos_generales(defaults: dict, matriz_dg: list) -> dict:
    """Lee Datos_Generales buscando por etiqueta exacta en Columna B y encabezados auxiliares (F2/F3)."""
    if not matriz_dg:
        return defaults

    for r_idx, fila in enumerate(matriz_dg):
        for c_idx, val in enumerate(fila):
            lbl = limpiar_clave(val)
            if "% ampliacion" in lbl or "porcentaje ampliacion" in lbl:
                if r_idx + 1 < len(matriz_dg) and c_idx < len(matriz_dg[r_idx + 1]):
                    raw_pct = matriz_dg[r_idx + 1][c_idx]
                    vp = a_float(raw_pct, -1.0)
                    if vp >= 0:
                        defaults["ampliacion_pct"] = round(vp * 100.0 if 0 < vp <= 1.0 else vp, 2)

    for fila in matriz_dg:
        fila_ext = list(fila) + [None] * max(0, 8 - len(fila))
        etiqueta_raw = str(fila_ext[1] or "").strip().lower()
        etiqueta = limpiar_clave(fila_ext[1])
        if not etiqueta:
            continue

        val_c = fila_ext[2]
        val_d = fila_ext[3]
        val_e = fila_ext[4]

        if etiqueta == "ampliacion pb":
            defaults["amp_pb_activa"] = es_si(val_c)
        elif etiqueta == "ampliacion pa":
            defaults["amp_pa_activa"] = es_si(val_c)
        elif etiqueta == "ampliacion":
            defaults["amp_pb_activa"] = es_si(val_c) or (a_float(val_c, 0.0) > 0)
        elif etiqueta in ("demolicion", "derrumbe"):
            defaults["M2_Demolicion"] = a_float(val_c, 0.0)
        elif etiqueta in ("m2 pb", "m2 de pb"):
            defaults["M2 de Pb"] = a_float(val_c, 0.0)
        elif etiqueta in ("m2 pa", "m2 de pa"):
            defaults["M2 de Pa"] = a_float(val_c, 0.0)
        elif "m2 semicubierto" in etiqueta:
            defaults["M2_Semicubiertos"] = a_float(val_c, 0.0)
        elif "cac base" in etiqueta:
            v_base = a_float(val_c, 0.0)
            if v_base > 100:
                defaults["indice_cac_base"] = v_base
        elif "cac actual" in etiqueta:
            v_act = a_float(val_c, 0.0)
            if v_act > 100:
                defaults["indice_cac_actual"] = v_act
        elif "inflacion acumulada" in etiqueta:
            v_inf = a_float(val_c, -1.0)
            if v_inf >= 0:
                defaults["inflacion_pct"] = round(v_inf * 100.0 if v_inf < 1.5 else v_inf, 4)
        elif "tipo construccion" in etiqueta:
            tc = normalizar_texto(val_c)
            if tc:
                defaults["tipo_construccion"] = tc
        elif etiqueta == "calidad":
            cal = normalizar_texto(val_c)
            if cal:
                defaults["calidad"] = cal
        elif etiqueta_raw in ("baños", "baño") or etiqueta in ("banos", "bano", "cantidad de banos"):
            defaults["Baños"] = a_float(val_c, 0.0)
        elif etiqueta == "parrilla":
            defaults["Parrilla"] = a_float(val_c, 0.0)
        elif "parquizado" in etiqueta:
            defaults["M2_Parquizado"] = a_float(val_c, 0.0)
        elif "cerco" in etiqueta:
            defaults["M_Cerco"] = a_float(val_c, 0.0)
        elif "techo" in etiqueta:
            defaults["M2 de Techo"] = a_float(val_c, 0.0)
        elif "pileta" in etiqueta:
            defaults["M2_Pileta"] = a_float(val_c, 0.0)
        elif "hogar" in etiqueta:
            defaults["Hogar_leño"] = a_float(val_c, 0.0)
        elif "cocina" in etiqueta:
            defaults["M2_Cocina"] = a_float(val_c, 0.0)
        elif "escalera" in etiqueta:
            defaults["M_Escalera"] = a_float(val_c, 0.0)
        elif "desperdicio" in etiqueta:
            c_ars = a_float(val_c, 0.0)
            if c_ars > 0:
                defaults["desperdicio_ars"] = c_ars
            if val_e is not None and str(val_e).strip() not in ("", "-", "None"):
                ve = a_float(val_e, 0.0)
                defaults["desperdicio_pct"] = round(ve * 100.0 if 0 < ve <= 1.0 else ve, 2)
        elif "otros gastos" in etiqueta:
            c_ars = a_float(val_c, 0.0)
            if c_ars > 0:
                defaults["otros_gastos_ars"] = c_ars
            if val_e is not None and str(val_e).strip() not in ("", "-", "None"):
                ve = a_float(val_e, 0.0)
                defaults["otros_gastos_pct"] = round(ve * 100.0 if 0 < ve <= 1.0 else ve, 2)
        elif "dolar blue" in etiqueta or "usd blue" in etiqueta:
            v_usd = a_float(val_c, 0.0)
            if v_usd > 100:
                defaults["usd_blue_c34"] = v_usd
                defaults["usd_blue_fuente"] = normalizar_texto(val_d, "Datos_Generales!C34")

    if defaults.get("usd_blue_c34", 0.0) <= 100 and len(matriz_dg) >= 34 and len(matriz_dg[33]) >= 3:
        v_c34 = a_float(matriz_dg[33][2], 0.0)
        if v_c34 > 100:
            defaults["usd_blue_c34"] = v_c34
            nota_d34 = matriz_dg[33][3] if len(matriz_dg[33]) >= 4 else ""
            defaults["usd_blue_fuente"] = normalizar_texto(nota_d34, "Datos_Generales!C34")

    cac_b = defaults.get("indice_cac_base", 0.0)
    cac_a = defaults.get("indice_cac_actual", 0.0)
    if cac_a > 1000 and cac_b > 1000:
        inf_exacta = ((cac_a - cac_b) / cac_b) * 100.0
        if abs(defaults.get("inflacion_pct", 0.0) - inf_exacta) < 0.06:
            defaults["inflacion_pct"] = round(inf_exacta, 4)

    return defaults


def parsear_matriz_unificada(
    encabezados: list,
    filas_val: list,
    filas_form: list,
    aberturas_dg: dict
) -> tuple[dict, pd.DataFrame]:
    esquema = detectar_esquema_columnas(encabezados)
    registros = []
    defaults_detectados = {
        "M2 de Pb": 0.0,
        "M2 de Pa": 72.25,
        "M2 de Techo": 72.25,
        "M2_Demolicion": 0.0,
        "M2_Semicubiertos": 0.0,
        "Baños": 2.0,
        "Parrilla": 0.0,
        "M_Cerco": 0.0,
        "M2_Pileta": 0.0,
        "M2_Parquizado": 0.0,
        "M2_Cocina": 0.0,
        "Hogar_leño": 0.0,
        "M_Escalera": 0.0,
        "indice_cac_actual": 0.0,
        "indice_cac_base": 0.0,
        "amp_pb_activa": False,
        "amp_pa_activa": False,
        "ampliacion_pct": 15.0,
        "desperdicio_ars": 0.0,
        "desperdicio_pct": 4.0,
        "otros_gastos_ars": 0.0,
        "otros_gastos_pct": 2.0,
        "usd_blue_c34": 0.0,
        "usd_blue_fuente": "",
    }
    vars_vistas = set()

    for idx_offset, row in enumerate(filas_val):
        idx_fila = idx_offset + 2
        row_f = filas_form[idx_offset] if idx_offset < len(filas_form) else []

        row_ext = list(row) + [None] * max(0, 42 - len(row))
        row_f_ext = list(row_f) + [None] * max(0, 42 - len(row_f))

        rubro = normalizar_texto(row_ext[4])       # Col E
        material = normalizar_texto(row_ext[5])    # Col F
        espec = normalizar_texto(row_ext[6])       # Col G
        unidad = normalizar_texto(row_ext[7])      # Col H

        if not rubro or not material:
            continue
        if rubro.upper().startswith("SUBTOTAL") or material.upper().startswith("SUBTOTAL"):
            continue

        vars_activas = []
        tiene_col_n_activa = False
        for nombre_var, col_i in COLS_ESPACIALES_BASE.items():
            if nombre_var == "Aberturas":
                tiene_col_n_activa = celda_variable_activa(row_ext[col_i], row_f_ext[col_i])
                continue

            if celda_variable_activa(row_ext[col_i], row_f_ext[col_i]):
                vars_activas.append(nombre_var)
                val_v = a_float(row_ext[col_i], 0.0)
                if nombre_var not in vars_vistas and val_v > 0:
                    defaults_detectados[nombre_var] = val_v
                    vars_vistas.add(nombre_var)

        col_dem = esquema["demol"]
        if col_dem >= 0 and celda_variable_activa(row_ext[col_dem], row_f_ext[col_dem]):
            f_dem_str = str(row_f_ext[col_dem] or "").upper()
            val_dem = a_float(row_ext[col_dem], 0.0)
            if ("SI(" in f_dem_str or "IF(" in f_dem_str) or (unidad.lower() in ("global", "gl") and abs(val_dem - 1.0) < 1e-6):
                vars_activas.append("Flag_Demolicion_Global")
            else:
                vars_activas.append("M2_Demolicion")
                if "M2_Demolicion" not in vars_vistas and val_dem > 0:
                    defaults_detectados["M2_Demolicion"] = val_dem
                    vars_vistas.add("M2_Demolicion")

        f_amp_pb = str(row_f_ext[esquema["amp_pb"]] or "").upper().replace("$", "") if esquema["amp_pb"] >= 0 else ""
        f_amp_pa = str(row_f_ext[esquema["amp_pa"]] or "").upper().replace("$", "") if esquema["amp_pa"] >= 0 else ""
        val_amp_pb = row_ext[esquema["amp_pb"]] if esquema["amp_pb"] >= 0 else None
        val_amp_pa = row_ext[esquema["amp_pa"]] if esquema["amp_pa"] >= 0 else None

        col_al = esquema.get("sub_factores", 37)
        col_am = esquema.get("sub_ampliacion", 38)
        val_al = a_float(row_ext[col_al], 0.0) if col_al >= 0 else 0.0
        val_am = a_float(row_ext[col_am], 0.0) if col_am >= 0 else val_al
        f_am_raw = row_f_ext[col_am] if col_am >= 0 else None
        f_am_upper = str(f_am_raw or "").upper().replace("$", "")

        vinculo_amp_pb = ("C3" in f_amp_pb) or (limpiar_clave(val_amp_pb) in ("si", "no")) or ("!C3" in f_am_upper)
        vinculo_amp_pa = ("C4" in f_amp_pa) or (limpiar_clave(val_amp_pa) in ("si", "no")) or ("!C4" in f_am_upper)
        amp_pb_fijo_si = es_si(val_amp_pb) and ("C3" not in f_amp_pb)
        amp_pa_fijo_si = es_si(val_amp_pa) and ("C4" not in f_amp_pa)

        modo_ampliacion = clasificar_regla_am(f_am_raw, val_al, val_am, val_amp_pb, val_amp_pa, rubro)

        unif_metros = a_float(row_ext[esquema["unif_metros"]], 0.0)
        unif_cant = a_float(row_ext[esquema["unif_cant"]], 0.0)
        abert_cant = a_float(row_ext[esquema["abert_cant"]], 0.0)
        abert_m2 = a_float(row_ext[esquema["abert_m2"]], 0.0)
        incidencia = a_float(row_ext[esquema["incidencia"]], 0.0)
        precio_base = a_float(row_ext[esquema["precio_base"]], 0.0)
        precio_act_xls = a_float(row_ext[esquema["precio_act"]], 0.0)

        tipo_const = normalizar_texto(row_ext[esquema["tipo_const"]], "Tradicional")
        calidad = normalizar_texto(row_ext[esquema["calidad"]], "Media")
        aj_raw = limpiar_clave(row_ext[esquema["factor_mo"]])

        es_fila_mo_pura = "mano de obra" in limpiar_clave(material) or "mano_de_obra" in limpiar_clave(material)
        incluye_mo_flag = aj_raw in ("si", "yes", "1", "true")

        if es_fila_mo_pura:
            categoria_costo = "Mano de Obra"
        elif incluye_mo_flag:
            categoria_costo = "Material + M.O. (Llave en mano)"
        else:
            categoria_costo = "Materiales"

        clave_mat = limpiar_clave(material)
        if clave_mat in aberturas_dg:
            dg_cant, dg_m2 = aberturas_dg[clave_mat]
            if abert_cant == 0 and dg_cant > 0:
                abert_cant = dg_cant
            if abert_m2 == 0 and dg_m2 > 0:
                abert_m2 = dg_m2

        es_rubro_abertura = es_fila_de_aberturas(rubro, material, tiene_col_n_activa)

        if es_rubro_abertura:
            if es_fila_mo_pura or unidad.lower() in ("unidad", "un", "u", "global"):
                modo_calculo = "abertura_cant"
            elif unidad.lower() in ("m2", "m²") or abert_m2 > 0:
                modo_calculo = "abertura_m2"
            else:
                modo_calculo = "abertura_cant"
        elif vars_activas:
            modo_calculo = "variables"
        elif unif_cant > 0:
            modo_calculo = "fijo_cant"
        else:
            modo_calculo = "fijo_metros"

        registros.append({
            "Fila": idx_fila,
            "Rubro": rubro,
            "Etapa": clasificar_etapa(rubro),
            "Material": material,
            "Especificación": espec,
            "Unidad": unidad,
            "Vars_Activas": "|".join(vars_activas),
            "Modo_Calculo": modo_calculo,
            "Es_Abertura_Real": es_rubro_abertura and (not es_fila_mo_pura),
            "Unif_Metros_Xls": unif_metros,
            "Unif_Cant_Xls": unif_cant,
            "Abert_Cant_Xls": abert_cant,
            "Abert_M2_Xls": abert_m2,
            "Incidencia": incidencia,
            "Precio Base ($)": precio_base,
            "Precio_Act_Xls": precio_act_xls,
            "Tipo Construcción": tipo_const,
            "Calidad": calidad,
            "Categoría Costo": categoria_costo,
            "Es_Material_AJ_No": not incluye_mo_flag,
            "Es_MO_Pura": es_fila_mo_pura,
            "Vinculo_Amp_PB": vinculo_amp_pb,
            "Vinculo_Amp_PA": vinculo_amp_pa,
            "Amp_PB_Fijo_Si": amp_pb_fijo_si,
            "Amp_PA_Fijo_Si": amp_pa_fijo_si,
            "Modo_Ampliacion": modo_ampliacion,
        })

    df = pd.DataFrame(registros)

    inflacion_inferida = 5.7441
    if not df.empty:
        validos = df[(df["Precio Base ($)"] > 0) & (df["Precio_Act_Xls"] > 0)]
        if not validos.empty:
            ratio = (validos["Precio_Act_Xls"] / validos["Precio Base ($)"]).median()
            if 0.9 <= ratio <= 5.0:
                inflacion_inferida = round((ratio - 1.0) * 100.0, 4)

    defaults_detectados["inflacion_pct"] = inflacion_inferida
    defaults_detectados["tipo_construccion"] = "Tradicional"
    defaults_detectados["calidad"] = "Media"

    return defaults_detectados, df


def procesar_bytes_xlsx(raw_bytes: bytes) -> tuple[dict, pd.DataFrame]:
    wb_val = openpyxl.load_workbook(io.BytesIO(raw_bytes), data_only=True)
    wb_form = openpyxl.load_workbook(io.BytesIO(raw_bytes), data_only=False)

    matriz_dg = []
    aberturas_dg = {}
    if HOJA_DATOS_GENERALES in wb_val.sheetnames:
        ws_dg = wb_val[HOJA_DATOS_GENERALES]
        matriz_dg = list(ws_dg.iter_rows(min_row=1, max_row=50, max_col=12, values_only=True))
        aberturas_dg = extraer_aberturas_datos_generales(matriz_dg)

    ws_val = wb_val[HOJA_UNIFICADA]
    ws_form = wb_form[HOJA_UNIFICADA]

    todas_val = list(ws_val.iter_rows(min_row=1, values_only=True))
    todas_form = list(ws_form.iter_rows(min_row=1, values_only=True))

    encabezados = list(todas_val[0]) if todas_val else []
    filas_val = todas_val[1:] if len(todas_val) > 1 else []
    filas_form = todas_form[1:] if len(todas_form) > 1 else []

    defaults, df = parsear_matriz_unificada(encabezados, filas_val, filas_form, aberturas_dg)
    if matriz_dg:
        defaults = aplicar_datos_generales(defaults, matriz_dg)

    return defaults, df


@st.cache_data(show_spinner="Cargando planilla Excel...")
def cargar_desde_excel_local(ruta_o_archivo) -> tuple[dict, pd.DataFrame]:
    if isinstance(ruta_o_archivo, str):
        with open(ruta_o_archivo, "rb") as f:
            raw_bytes = f.read()
    else:
        raw_bytes = ruta_o_archivo.getvalue()
    return procesar_bytes_xlsx(raw_bytes)


@st.cache_data(ttl=300, show_spinner="Sincronizando libro completo desde Google Sheets...")
def cargar_desde_gsheet(sheet_id: str) -> tuple[dict, pd.DataFrame]:
    url_xlsx = f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=xlsx"
    req = urllib.request.Request(url_xlsx, headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(req, timeout=25) as resp:
        raw_bytes = resp.read()
    return procesar_bytes_xlsx(raw_bytes)


def generar_pdf(
    nombre_proyecto, tipo_obra, sistema_sel, calidad_sel, modo_alcance,
    m2_cubiertos, m2_techo, inflacion_pct, indice_cac,
    ampliacion_pct, monto_ampliacion, subtotal_unificada,
    desperdicio_pct, monto_desperdicio, otros_gastos_pct, monto_otros_gastos,
    imprevistos_pct, monto_imprevistos, tipo_cambio, fuente_usd,
    df_etapas, df_rubros, total_mat, total_mo, total_mixto,
    costo_obra, honorarios_pct, monto_honorarios,
    tramites_pct, monto_tramites, inversion_total
) -> bytes:
    pdf = FPDF()
    pdf.add_page()
    pdf.set_auto_page_break(auto=True, margin=15)

    y_header = 12
    if os.path.exists("logo.png"):
        pdf.image("logo.png", x=10, y=y_header, w=22)
        pdf.set_xy(35, y_header)
        pdf.set_font("Helvetica", "B", 15)
        pdf.set_text_color(20, 45, 76)
        pdf.cell(0, 6, limpiar_pdf("PRESUPUESTO ESTIMADO DE OBRA"), ln=True)
        pdf.set_xy(35, y_header + 6)
        pdf.set_font("Helvetica", "B", 8)
        pdf.set_text_color(100, 100, 100)
        pdf.cell(0, 4, limpiar_pdf("Estudio de Arquitectura e Ingeniería Civil"), ln=True)
        pdf.set_xy(35, y_header + 10)
        pdf.set_font("Helvetica", "", 7.5)
        pdf.cell(0, 4, limpiar_pdf("Sunchales - Rafaela - Santa Fe"), ln=True)
        pdf.ln(9)
    else:
        pdf.set_font("Helvetica", "B", 16)
        pdf.set_text_color(20, 45, 76)
        pdf.cell(0, 9, limpiar_pdf("Presupuesto Estimado de Obra"), ln=True)
        pdf.ln(2)

    pdf.set_font("Helvetica", "", 9)
    pdf.set_text_color(85, 85, 85)
    pdf.cell(0, 5, limpiar_pdf(f"Proyecto / Cliente: {nombre_proyecto}  |  Modalidad: {tipo_obra}"), ln=True)
    pdf.cell(0, 5, limpiar_pdf(f"Sistema: {sistema_sel}  |  Calidad: {calidad_sel}  |  Alcance: {modo_alcance}"), ln=True)
    ref_cac_txt = f"  |  CAC: {indice_cac:,.2f}".replace(",", ".") if indice_cac > 0 else ""
    pdf.cell(
        0, 5,
        limpiar_pdf(f"Fecha: {date.today().strftime('%d/%m/%Y')}  |  USD Blue: {formato_ars(tipo_cambio)} ({fuente_usd}){ref_cac_txt}"),
        ln=True
    )
    pdf.ln(3)

    m2_ref = max(m2_cubiertos, 1.0)
    costo_m2_ars = costo_obra / m2_ref
    costo_m2_usd = (costo_obra / tipo_cambio) / m2_ref

    pdf.set_text_color(0, 0, 0)
    pdf.set_fill_color(240, 244, 248)
    pdf.set_font("Helvetica", "B", 8)
    pdf.cell(42, 8, limpiar_pdf(f"Sup. Cub.: {m2_cubiertos:.2f} m2"), border=1, fill=True, align="C")
    pdf.cell(38, 8, limpiar_pdf(f"Techo: {m2_techo:.2f} m2"), border=1, fill=True, align="C")
    pdf.cell(38, 8, limpiar_pdf(f"CAC/Infl.: {inflacion_pct:.2f}%"), border=1, fill=True, align="C")
    pdf.cell(72, 8, limpiar_pdf(f"Costo/m2: {formato_ars(costo_m2_ars)} ({formato_usd(costo_m2_usd)})"), border=1, fill=True, align="C", ln=True)
    pdf.ln(4)

    pdf.set_font("Helvetica", "B", 11)
    pdf.set_text_color(20, 45, 76)
    pdf.cell(0, 7, limpiar_pdf("1. Composición General del Costo (ARS y USD Blue)"), ln=True)

    pdf.set_text_color(0, 0, 0)
    lineas_resumen = [
        ("Materiales puros (c/ ajuste CAC)", total_mat),
        ("Mano de Obra por gremios", total_mo),
        ("Rubros con provisión y colocación (Llave en mano)", total_mixto),
        (f"Recargo por Ampliación ({ampliacion_pct:.1f}%)", monto_ampliacion),
        ("SUBTOTAL CÓMPUTO UNIFICADA", subtotal_unificada),
        (f"Factor desperdicio de materiales ({desperdicio_pct:.1f}%)", monto_desperdicio),
        (f"Otros gastos de obra ({otros_gastos_pct:.1f}%)", monto_otros_gastos),
        (f"Imprevistos ({imprevistos_pct:.1f}%)", monto_imprevistos),
    ]

    for etiqueta, monto in lineas_resumen:
        if round(monto) > 0:
            es_sub = "SUBTOTAL" in etiqueta
            pdf.set_font("Helvetica", "B" if es_sub else "", 8.8)
            pdf.cell(105, 6, limpiar_pdf(etiqueta), border=1)
            pdf.cell(45, 6, formato_ars(monto), border=1, align="R")
            pdf.cell(40, 6, formato_usd(monto / tipo_cambio), border=1, align="R", ln=True)

    pdf.set_font("Helvetica", "B", 9.5)
    pdf.set_fill_color(220, 242, 225)
    pdf.cell(105, 7.5, "COSTO ESTIMADO DE OBRA", border=1, fill=True)
    pdf.cell(45, 7.5, formato_ars(costo_obra), border=1, fill=True, align="R")
    pdf.cell(40, 7.5, formato_usd(costo_obra / tipo_cambio), border=1, fill=True, align="R", ln=True)
    pdf.ln(4)

    pdf.set_font("Helvetica", "B", 11)
    pdf.set_text_color(20, 45, 76)
    pdf.cell(0, 7, limpiar_pdf("2. Distribución por Etapas de Obra"), ln=True)

    pdf.set_fill_color(30, 64, 100)
    pdf.set_text_color(255, 255, 255)
    pdf.set_font("Helvetica", "B", 8.2)
    pdf.cell(75, 6.5, "Etapa", border=1, fill=True)
    pdf.cell(18, 6.5, "% Obra", border=1, fill=True, align="C")
    pdf.cell(32, 6.5, "USD/m2", border=1, fill=True, align="R")
    pdf.cell(35, 6.5, "Subtotal ($)", border=1, fill=True, align="R")
    pdf.cell(30, 6.5, "USD Blue", border=1, fill=True, align="R", ln=True)

    pdf.set_text_color(0, 0, 0)
    pdf.set_font("Helvetica", "", 8.2)
    for _, row in df_etapas.iterrows():
        if round(row["Subtotal ($)"]) > 0:
            pdf.cell(75, 6, limpiar_pdf(row["Etapa"]), border=1)
            pdf.cell(18, 6, f"{row['Incidencia (%)']:.1f}%", border=1, align="C")
            pdf.cell(32, 6, formato_usd(row["Subtotal (USD Blue)"] / m2_ref, 2), border=1, align="R")
            pdf.cell(35, 6, formato_ars(row["Subtotal ($)"]), border=1, align="R")
            pdf.cell(30, 6, formato_usd(row["Subtotal (USD Blue)"]), border=1, align="R", ln=True)
    pdf.ln(4)

    pdf.set_font("Helvetica", "B", 11)
    pdf.set_text_color(20, 45, 76)
    pdf.cell(0, 7, limpiar_pdf("3. Desglose por Rubro ($ y USD Blue)"), ln=True)

    pdf.set_fill_color(30, 64, 100)
    pdf.set_text_color(255, 255, 255)
    pdf.set_font("Helvetica", "B", 8.2)
    pdf.cell(75, 6.5, "Rubro", border=1, fill=True)
    pdf.cell(18, 6.5, "%", border=1, fill=True, align="C")
    pdf.cell(32, 6.5, "USD/m2", border=1, fill=True, align="R")
    pdf.cell(35, 6.5, "Subtotal ($)", border=1, fill=True, align="R")
    pdf.cell(30, 6.5, "USD Blue", border=1, fill=True, align="R", ln=True)

    pdf.set_text_color(0, 0, 0)
    pdf.set_font("Helvetica", "", 8.2)
    for _, row in df_rubros.iterrows():
        if round(row["Subtotal ($)"]) > 0:
            pdf.cell(75, 5.8, limpiar_pdf(row["Rubro"]), border=1)
            pdf.cell(18, 5.8, f"{row['Incidencia (%)']:.1f}%", border=1, align="C")
            pdf.cell(32, 5.8, formato_usd(row["Subtotal (USD Blue)"] / m2_ref, 2), border=1, align="R")
            pdf.cell(35, 5.8, formato_ars(row["Subtotal ($)"]), border=1, align="R")
            pdf.cell(30, 5.8, formato_usd(row["Subtotal (USD Blue)"]), border=1, align="R", ln=True)

    if round(monto_honorarios) > 0 or round(monto_tramites) > 0:
        pdf.ln(3)
        pdf.set_font("Helvetica", "", 8.5)
        if round(monto_honorarios) > 0:
            pdf.cell(105, 6, limpiar_pdf(f"Honorarios Profesionales ({honorarios_pct:.1f}%)"), border=1)
            pdf.cell(45, 6, formato_ars(monto_honorarios), border=1, align="R")
            pdf.cell(40, 6, formato_usd(monto_honorarios / tipo_cambio), border=1, align="R", ln=True)
        if round(monto_tramites) > 0:
            pdf.cell(105, 6, limpiar_pdf(f"Derechos Municipales y Aportes ({tramites_pct:.1f}%)"), border=1)
            pdf.cell(45, 6, formato_ars(monto_tramites), border=1, align="R")
            pdf.cell(40, 6, formato_usd(monto_tramites / tipo_cambio), border=1, align="R", ln=True)

        pdf.set_font("Helvetica", "B", 9.5)
        pdf.set_fill_color(215, 232, 247)
        pdf.cell(105, 7.5, limpiar_pdf("INVERSIÓN TOTAL ESTIMADA"), border=1, fill=True)
        pdf.cell(45, 7.5, formato_ars(inversion_total), border=1, fill=True, align="R")
        pdf.cell(40, 7.5, formato_usd(inversion_total / tipo_cambio), border=1, fill=True, align="R", ln=True)

    pdf.ln(4)
    pdf.set_font("Helvetica", "I", 7.8)
    pdf.set_text_color(100, 100, 100)
    pdf.multi_cell(
        0, 3.8,
        limpiar_pdf(
            "Nota: Presupuesto técnico orientativo basado en cómputo paramétrico para Sunchales / Rafaela (Santa Fe), "
            f"expresado en Pesos y USD Blue del día ({formato_ars(tipo_cambio)}). Se incluyen únicamente rubros y factores activos."
        )
    )

    return exportar_bytes_pdf(pdf)


def generar_excel_export(df_etapas: pd.DataFrame, df_rubros: pd.DataFrame, df_detalle: pd.DataFrame, lista_resumen: list) -> bytes:
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df_info = pd.DataFrame(lista_resumen, columns=["Parámetro / Concepto Activo", "Valor"])
        df_info.to_excel(writer, sheet_name="Resumen_Ejecutivo", index=False, startrow=0)
        df_etapas.to_excel(writer, sheet_name="Resumen_Ejecutivo", index=False, startrow=len(df_info) + 2)
        df_rubros.to_excel(writer, sheet_name="Por_Rubro", index=False)
        df_detalle.to_excel(writer, sheet_name="Computo_Detallado", index=False)
    return buffer.getvalue()


# =====================================================================
# BANNER PRINCIPAL DE LA APP
# =====================================================================
if os.path.exists("banner.jpg"):
    st.image("banner.jpg", use_container_width=True)

# =====================================================================
# BARRA LATERAL
# =====================================================================
with st.sidebar:
    if os.path.exists("logo.png"):
        st.image("logo.png", width=160)
        st.divider()

    st.header("⚙️ Fuente de Datos")
    opciones_fuente = ["Google Sheets en vivo"]
    if os.path.exists(ARCHIVO_EXCEL_DEFAULT):
        opciones_fuente.append("Archivo Excel en Repositorio")
    opciones_fuente.append("Subir Excel (.xlsx)")

    fuente_datos = st.radio("Origen de la planilla:", opciones_fuente)

    defaults_cargados = None
    df_base_cargado = pd.DataFrame()

    try:
        if fuente_datos == "Google Sheets en vivo":
            sheet_id_in = st.text_input("ID de Google Sheet:", value=GSHEET_ID_DEFAULT)
            if st.button("🔄 Sincronizar Planilla y Cotizaciones", use_container_width=True):
                cargar_desde_gsheet.clear()
                obtener_dolar_blue_api.clear()
                st.session_state.pop("firma_origen", None)
                st.rerun()
            defaults_cargados, df_base_cargado = cargar_desde_gsheet(sheet_id_in.strip())
        elif fuente_datos == "Archivo Excel en Repositorio":
            defaults_cargados, df_base_cargado = cargar_desde_excel_local(ARCHIVO_EXCEL_DEFAULT)
        else:
            archivo_subido = st.file_uploader("Subí tu planilla .xlsx", type=["xlsx"])
            if archivo_subido is not None:
                defaults_cargados, df_base_cargado = cargar_desde_excel_local(archivo_subido)
    except Exception as e:
        st.error(f"Error al leer la planilla: {e}")
        st.stop()

    if df_base_cargado.empty:
        st.info("Conectá o subí una planilla con la pestaña 'Unificada' para comenzar.")
        st.stop()

    usd_c34 = defaults_cargados.get("usd_blue_c34", 0.0)
    usd_api_venta, usd_api_compra, fuente_api = obtener_dolar_blue_api()
    if usd_c34 > 100:
        usd_blue_default = usd_c34
        fuente_usd_activa = defaults_cargados.get("usd_blue_fuente") or "Datos_Generales!C34"
    elif usd_api_venta > 100:
        usd_blue_default = usd_api_venta
        fuente_usd_activa = fuente_api
    else:
        usd_blue_default = 1250.0
        fuente_usd_activa = "Valor manual de respaldo"

    st.success(f"💵 **Dólar Blue:** `{formato_ars(usd_blue_default)}`")
    st.caption(f"Origen: {fuente_usd_activa}")

    cac_leido = defaults_cargados.get("indice_cac_actual", 0.0)
    if cac_leido > 0:
        st.info(f"📈 **Índice CAC (C12):** `{cac_leido:,.2f}`".replace(",", "X").replace(".", ",").replace("X", "."))

    st.divider()
    st.subheader("🛠️ Ajustes de Cómputo")
    evitar_doble_mo_aberturas = st.checkbox(
        "Omitir M.O. extra en Aberturas",
        value=False,
        help="Dejalo destildado para coincidir exactamente con la suma de Unificada (Col AM)."
    )

    incluir_honorarios = st.checkbox("Sumar Honorarios y Derechos Municipales", value=False)
    if incluir_honorarios:
        honorarios_pct = st.number_input("Honorarios Profesionales (%)", 0.0, 30.0, 10.0, 0.5)
        tramites_pct = st.number_input("Derechos Municipales / Aportes (%)", 0.0, 15.0, 3.0, 0.5)
    else:
        honorarios_pct = 0.0
        tramites_pct = 0.0

firma_origen = (
    f"{fuente_datos}_{len(df_base_cargado)}_{defaults_cargados.get('indice_cac_actual', 0)}_"
    f"{defaults_cargados.get('Baños', 0)}_{defaults_cargados.get('M2 de Pb', 0)}_"
    f"{defaults_cargados.get('M2 de Pa', 0)}_{defaults_cargados.get('amp_pb_activa', False)}_"
    f"{defaults_cargados.get('amp_pa_activa', False)}"
)
if st.session_state.get("firma_origen") != firma_origen:
    st.session_state["firma_origen"] = firma_origen
    st.session_state["df_edit"] = df_base_cargado.copy()

df_work = st.session_state["df_edit"].copy()

# =====================================================================
# INTERFAZ PRINCIPAL
# =====================================================================
if not os.path.exists("banner.jpg"):
    st.title("🏛️ Presupuesto Estimado de Obra")
else:
    st.markdown("### Presupuesto Estimado de Obra")
st.caption("Sunchales / Rafaela, Santa Fe — Sincronizado 1:1 con Unificada (Col AM), Datos_Generales, CAC y Dólar Blue")

with st.container(border=True):
    hay_amp_dg = bool(defaults_cargados.get("amp_pb_activa") or defaults_cargados.get("amp_pa_activa"))
    col_t1, col_t2 = st.columns([1.3, 1.7])
    with col_t1:
        tipo_obra = st.radio(
            "Modalidad",
            ["Casa desde 0", "Ampliación", "Refacción"],
            index=1 if hay_amp_dg else 0,
            horizontal=True
        )
    with col_t2:
        nombre_sug = (
            "Vivienda Unifamiliar" if tipo_obra == "Casa desde 0"
            else ("Ampliación de Vivienda" if tipo_obra == "Ampliación" else "Refacción Integral")
        )
        nombre_proyecto = st.text_input("Proyecto / Cliente", value=nombre_sug)

    lista_sistemas = sorted(df_work["Tipo Construcción"].unique().tolist())
    lista_calidades = sorted(df_work["Calidad"].unique().tolist())

    f1, f2, f3, f4 = st.columns(4)
    with f1:
        idx_s = lista_sistemas.index(defaults_cargados["tipo_construccion"]) if defaults_cargados["tipo_construccion"] in lista_sistemas else 0
        sistema_sel = st.selectbox("Sistema Constructivo", lista_sistemas, index=idx_s)
    with f2:
        idx_c = lista_calidades.index(defaults_cargados["calidad"]) if defaults_cargados["calidad"] in lista_calidades else 0
        calidad_sel = st.selectbox("Nivel de Calidad", lista_calidades, index=idx_c)
    with f3:
        modo_alcance = st.selectbox(
            "Alcance del Presupuesto",
            ["Obra Completa (Mat. + M.O.)", "Solo Materiales", "Solo Mano de Obra"]
        )
    with f4:
        tipo_cambio = st.number_input(
            "Dólar Blue del Día ($/USD — C34)",
            min_value=1.0,
            value=float(usd_blue_default),
            step=5.0
        )

    m1, m2, m3, m4, m5 = st.columns(5)
    with m1:
        m2_pb = st.number_input("M² Planta Baja (C7)", min_value=0.0, value=float(defaults_cargados["M2 de Pb"]), step=1.0)
    with m2:
        m2_pa = st.number_input("M² Planta Alta (C8)", min_value=0.0, value=float(defaults_cargados["M2 de Pa"]), step=1.0)
    with m3:
        m2_techo = st.number_input("M² Techo (C27)", min_value=0.0, value=float(defaults_cargados["M2 de Techo"]), step=1.0)
    with m4:
        infl_init = min(max(float(defaults_cargados["inflacion_pct"]), 0.0), 5000.0)
        inflacion_pct = st.number_input(
            "Ajuste CAC / Inflación (% — C13)",
            min_value=0.0,
            max_value=5000.0,
            value=infl_init,
            step=0.05,
            format="%.4f"
        )
    with m5:
        imp_def = 10.0 if tipo_obra == "Refacción" else 0.0
        imprevistos_pct = st.number_input("Imprevistos (%)", min_value=0.0, max_value=50.0, value=imp_def, step=1.0)

    fa1, fa2, fa3, fa4, fa5 = st.columns([1, 1, 1.2, 1.2, 1.2])
    es_casa_nueva = (tipo_obra == "Casa desde 0")
    with fa1:
        def_amp_pb = False if es_casa_nueva else (
            bool(defaults_cargados.get("amp_pb_activa", False))
            or (tipo_obra == "Ampliación" and m2_pb > 0 and not hay_amp_dg)
        )
        amp_pb_ui = st.checkbox(
            "Ampliación PB (C3)",
            value=def_amp_pb,
            disabled=es_casa_nueva,
            key=f"chk_amp_pb_{tipo_obra}_{firma_origen}"
        )
    with fa2:
        def_amp_pa = False if es_casa_nueva else (
            bool(defaults_cargados.get("amp_pa_activa", False))
            or (tipo_obra == "Ampliación" and m2_pa > 0 and not hay_amp_dg)
        )
        amp_pa_ui = st.checkbox(
            "Ampliación PA (C4)",
            value=def_amp_pa,
            disabled=es_casa_nueva,
            key=f"chk_amp_pa_{tipo_obra}_{firma_origen}"
        )
    with fa3:
        ampliacion_pct = st.number_input(
            "% Ampliación (F3)",
            min_value=0.0,
            max_value=100.0,
            value=float(defaults_cargados.get("ampliacion_pct", 15.0)),
            step=0.5,
            disabled=es_casa_nueva
        )
    with fa4:
        desperdicio_pct = st.number_input(
            "Desperdicio Mat. (% — E32)",
            min_value=0.0,
            max_value=50.0,
            value=float(defaults_cargados.get("desperdicio_pct", 4.0)),
            step=0.5
        )
    with fa5:
        otros_gastos_pct = st.number_input(
            "Otros Gastos (% — E33)",
            min_value=0.0,
            max_value=50.0,
            value=float(defaults_cargados.get("otros_gastos_pct", 2.0)),
            step=0.5
        )

    if amp_pa_ui and not amp_pb_ui:
        st.caption(
            "ℹ️ **Ampliación en Planta Alta activa (`C4 = Sí`):** al existir ya la Planta Baja, "
            "el rubro **Entrepiso** se excluye automáticamente (`$ 0`), tal como en la columna `AM` de `Unificada`."
        )

# =====================================================================
# VARIABLES COMPLEMENTARIAS Y ABERTURAS
# =====================================================================
col_exp1, col_exp2 = st.columns(2)

with col_exp1:
    with st.expander("📐 Ambientes, Demolición, Exteriores y Adicionales", expanded=False):
        v1, v2 = st.columns(2)
        with v1:
            banos = st.number_input(
                "Baños (C16)",
                min_value=0,
                value=int(round(defaults_cargados["Baños"])),
                step=1,
                key=f"w_banos_{firma_origen}"
            )
            m2_cocina = st.number_input(
                "Metros Cocina (C30)",
                min_value=0.0,
                value=float(defaults_cargados["M2_Cocina"]),
                step=0.5,
                key=f"w_cocina_{firma_origen}"
            )
            m_escalera = st.number_input(
                "Escalera (C31)",
                min_value=0.0,
                value=float(defaults_cargados["M_Escalera"]),
                step=0.25,
                key=f"w_escalera_{firma_origen}"
            )
            parrilla = st.number_input(
                "Parrilla / Quincho (C17)",
                min_value=0,
                value=int(round(defaults_cargados["Parrilla"])),
                step=1,
                key=f"w_parrilla_{firma_origen}"
            )
            m2_demolicion = st.number_input(
                "Demolición (M² — C5)",
                min_value=0.0,
                value=float(defaults_cargados["M2_Demolicion"]),
                step=0.5,
                key=f"w_demol_{firma_origen}"
            )
        with v2:
            m_cerco = st.number_input(
                "Cerco Perimetral (ml — C26)",
                min_value=0.0,
                value=float(defaults_cargados["M_Cerco"]),
                step=1.0,
                key=f"w_cerco_{firma_origen}"
            )
            m2_pileta = st.number_input(
                "M² Pileta (C28)",
                min_value=0.0,
                value=float(defaults_cargados["M2_Pileta"]),
                step=1.0,
                key=f"w_pileta_{firma_origen}"
            )
            m2_parquizado = st.number_input(
                "M² Parquizado (C25)",
                min_value=0.0,
                value=float(defaults_cargados["M2_Parquizado"]),
                step=1.0,
                key=f"w_parq_{firma_origen}"
            )
            hogar_leno = st.number_input(
                "Hogar Leñero (C29)",
                min_value=0,
                value=int(round(defaults_cargados["Hogar_leño"])),
                step=1,
                key=f"w_hogar_{firma_origen}"
            )

with col_exp2:
    with st.expander("🪟 Cómputo de Aberturas (Cantidades y M² exactos)", expanded=False):
        ocultar_abert_cero = st.checkbox("Ocultar tipologías con cantidad 0", value=True)
        mask_abert = (
            df_work["Es_Abertura_Real"]
            & (df_work["Tipo Construcción"] == sistema_sel)
            & (df_work["Calidad"] == calidad_sel)
        )
        df_abert_all = df_work.loc[mask_abert, ["Fila", "Material", "Unidad", "Abert_Cant_Xls", "Abert_M2_Xls"]].copy()

        if df_abert_all.empty:
            st.caption("No hay aberturas parametrizadas para este sistema y calidad.")
            mapa_abert_cant, mapa_abert_m2 = {}, {}
        else:
            mapa_abert_cant = dict(zip(df_abert_all["Fila"], df_abert_all["Abert_Cant_Xls"]))
            mapa_abert_m2 = dict(zip(df_abert_all["Fila"], df_abert_all["Abert_M2_Xls"]))

            df_abert_vis = (
                df_abert_all[(df_abert_all["Abert_Cant_Xls"] > 0) | (df_abert_all["Abert_M2_Xls"] > 0)].copy()
                if ocultar_abert_cero
                else df_abert_all.copy()
            )

            if df_abert_vis.empty:
                st.caption("Todas las tipologías de aberturas están en 0. Destildá 'Ocultar tipologías con cantidad 0' para agregarlas.")
            else:
                df_abert_ed = st.data_editor(
                    df_abert_vis.rename(columns={"Abert_Cant_Xls": "Unidades", "Abert_M2_Xls": "M² Totales"}),
                    column_config={
                        "Fila": None,
                        "Material": st.column_config.TextColumn("Tipología", disabled=True),
                        "Unidad": st.column_config.TextColumn("Cotiza por", disabled=True, width="small"),
                        "Unidades": st.column_config.NumberColumn("Cant.", min_value=0, step=1),
                        "M² Totales": st.column_config.NumberColumn("M² Totales", min_value=0.0, step=0.1, format="%.2f"),
                    },
                    hide_index=True,
                    use_container_width=True,
                    key=f"ed_abert_{sistema_sel}_{calidad_sel}_{ocultar_abert_cero}_{firma_origen}"
                )
                for _, r_ab in df_abert_ed.iterrows():
                    mapa_abert_cant[r_ab["Fila"]] = r_ab["Unidades"]
                    mapa_abert_m2[r_ab["Fila"]] = r_ab["M² Totales"]

# =====================================================================
# FILTRO DE RUBROS EN MODO REFACCIÓN
# =====================================================================
todos_los_rubros = df_work["Rubro"].unique().tolist()
if tipo_obra in ("Casa desde 0", "Ampliación"):
    rubros_activos = todos_los_rubros
else:
    with st.expander("🔨 Selección de Rubros para Refacción", expanded=True):
        excluidos_sug = [r for r in todos_los_rubros if any(k in limpiar_clave(r) for k in ["cimiento", "estructura", "pileta", "parquiz", "cerco"])]
        default_ref = [r for r in todos_los_rubros if r not in excluidos_sug]
        rubros_activos = st.multiselect("Rubros que intervienen en la refacción:", todos_los_rubros, default=default_ref)

# =====================================================================
# MOTOR DE CÁLCULO (RESPETA REGLAS DE COLUMNA AM: ANULACIÓN vs RECARGO)
# =====================================================================
valores_espaciales = {
    "M2 de Pb": m2_pb,
    "M2 de Pa": m2_pa,
    "M2 de Techo": m2_techo,
    "M2_Demolicion": m2_demolicion,
    "Flag_Demolicion_Global": 1.0 if m2_demolicion > 0 else 0.0,
    "Baños": float(banos),
    "Parrilla": float(parrilla),
    "M_Cerco": m_cerco,
    "M2_Pileta": m2_pileta,
    "M2_Parquizado": m2_parquizado,
    "M2_Cocina": m2_cocina,
    "Hogar_leño": float(hogar_leno),
    "M_Escalera": m_escalera,
}

df_calc = df_work[
    (df_work["Tipo Construcción"] == sistema_sel)
    & (df_work["Calidad"] == calidad_sel)
    & (df_work["Rubro"].isin(rubros_activos))
].copy()

if evitar_doble_mo_aberturas:
    hay_abert_llave_en_mano = (
        df_calc["Es_Abertura_Real"]
        & (df_calc["Categoría Costo"] == "Material + M.O. (Llave en mano)")
    ).any()
    if hay_abert_llave_en_mano:
        df_calc = df_calc[~(df_calc["Rubro"].str.lower().str.contains("abertura") & df_calc["Es_MO_Pura"])]

if modo_alcance == "Solo Materiales":
    df_calc = df_calc[~df_calc["Es_MO_Pura"]]
elif modo_alcance == "Solo Mano de Obra":
    df_calc = df_calc[df_calc["Es_MO_Pura"]]

factor_infl = 1.0 + (inflacion_pct / 100.0)
total_unid_aberturas = sum(mapa_abert_cant.values()) if mapa_abert_cant else 0.0

(
    bases_aplicadas, cantidades_calc, precios_act, precios_act_usd,
    aplica_amp_col, subtotales_base_ars, recargos_amp_ars,
    subtotales_final_ars, subtotales_final_usd
) = [], [], [], [], [], [], [], [], []

hay_reglas_am_planilla = bool((df_calc["Modo_Ampliacion"] != "ninguno").any()) if not df_calc.empty else False

for _, row in df_calc.iterrows():
    modo = row["Modo_Calculo"]
    fila_id = row["Fila"]
    inc = row["Incidencia"]

    if modo == "abertura_m2":
        base = mapa_abert_m2.get(fila_id, row["Abert_M2_Xls"])
    elif modo == "abertura_cant":
        if row["Es_MO_Pura"]:
            base = total_unid_aberturas
        else:
            base = mapa_abert_cant.get(fila_id, row["Abert_Cant_Xls"])
    elif modo == "variables":
        lista_v = [v for v in row["Vars_Activas"].split("|") if v]
        base = sum(valores_espaciales.get(v, 0.0) for v in lista_v)
    elif modo == "fijo_cant":
        base = row["Unif_Cant_Xls"]
    else:
        base = row["Unif_Metros_Xls"]

    cond_amp_fila = bool(
        (not es_casa_nueva)
        and (
            row["Amp_PB_Fijo_Si"]
            or row["Amp_PA_Fijo_Si"]
            or (amp_pb_ui and row["Vinculo_Amp_PB"])
            or (amp_pa_ui and row["Vinculo_Amp_PA"])
        )
    )
    modo_amp = row["Modo_Ampliacion"]

    # Anulación exacta según Columna AM (ej. Entrepiso cuando Ampliación PA = Sí y PB ya existe)
    if ("entrepiso" in limpiar_clave(row["Rubro"])) and amp_pa_ui and (not amp_pb_ui):
        anular_fila = True
    elif modo_amp == "anular_si" and cond_amp_fila:
        anular_fila = True
    elif modo_amp == "solo_si" and (not cond_amp_fila):
        anular_fila = True
    elif modo_amp == "anular_siempre":
        anular_fila = True
    else:
        anular_fila = False

    p_act = row["Precio Base ($)"] * factor_infl
    p_usd = p_act / tipo_cambio

    if anular_fila:
        cant = 0.0
        sub_base = 0.0
        rec_amp = 0.0
        sub_tot = 0.0
        aplica_fila_amp = False
    else:
        cant = round(base * inc, 2)
        sub_base = cant * p_act

        aplica_fila_amp = False
        if ampliacion_pct > 0 and (not es_casa_nueva):
            if hay_reglas_am_planilla:
                aplica_fila_amp = (modo_amp == "recargo") and cond_amp_fila
            elif amp_pb_ui or amp_pa_ui:
                aplica_fila_amp = not row["Es_Material_AJ_No"]

        rec_amp = sub_base * (ampliacion_pct / 100.0) if aplica_fila_amp else 0.0
        sub_tot = sub_base + rec_amp

    bases_aplicadas.append(round(base, 2))
    cantidades_calc.append(cant)
    precios_act.append(round(p_act, 2))
    precios_act_usd.append(round(p_usd, 2))
    aplica_amp_col.append("Sí" if aplica_fila_amp else "No")
    subtotales_base_ars.append(sub_base)
    recargos_amp_ars.append(rec_amp)
    subtotales_final_ars.append(sub_tot)
    subtotales_final_usd.append(sub_tot / tipo_cambio)

df_calc["Base Aplicada"] = bases_aplicadas
df_calc["Cantidad Calc."] = cantidades_calc
df_calc["Unitario Act. ($)"] = precios_act
df_calc["Unitario (USD Blue)"] = precios_act_usd
df_calc["Aplica Ampliación"] = aplica_amp_col
df_calc["Subtotal Base ($)"] = subtotales_base_ars
df_calc["Recargo Amp. ($)"] = recargos_amp_ars
df_calc["Subtotal ($)"] = subtotales_final_ars
df_calc["Subtotal (USD Blue)"] = subtotales_final_usd

cols_export = [
    "Fila", "Rubro", "Etapa", "Material", "Especificación", "Unidad",
    "Base Aplicada", "Incidencia", "Cantidad Calc.", "Precio Base ($)",
    "Unitario Act. ($)", "Unitario (USD Blue)", "Categoría Costo",
    "Es_Material_AJ_No", "Aplica Ampliación", "Subtotal Base ($)",
    "Recargo Amp. ($)", "Subtotal ($)", "Subtotal (USD Blue)"
]

# Se excluyen de raíz todos los ítems con Subtotal <= $ 0
df_final = df_calc.loc[df_calc["Subtotal ($)"].round(0) > 0, cols_export].copy()

m2_cubiertos = m2_pb + m2_pa
m2_div = m2_cubiertos if m2_cubiertos > 0 else 1.0

total_mat_base = df_final.loc[df_final["Categoría Costo"] == "Materiales", "Subtotal Base ($)"].sum()
total_mo_base = df_final.loc[df_final["Categoría Costo"] == "Mano de Obra", "Subtotal Base ($)"].sum()
total_mixto_base = df_final.loc[df_final["Categoría Costo"] == "Material + M.O. (Llave en mano)", "Subtotal Base ($)"].sum()
monto_ampliacion = df_final["Recargo Amp. ($)"].sum()

subtotal_unificada_am = df_final["Subtotal ($)"].sum()

base_materiales_aj_no = df_final.loc[df_final["Es_Material_AJ_No"], "Subtotal ($)"].sum()
monto_desperdicio = base_materiales_aj_no * (desperdicio_pct / 100.0)
monto_otros_gastos = (base_materiales_aj_no + monto_desperdicio) * (otros_gastos_pct / 100.0)

subtotal_rubros = subtotal_unificada_am + monto_desperdicio + monto_otros_gastos
monto_imprevistos = subtotal_rubros * (imprevistos_pct / 100.0)
costo_obra = subtotal_rubros + monto_imprevistos
monto_honorarios = costo_obra * (honorarios_pct / 100.0)
monto_tramites = costo_obra * (tramites_pct / 100.0)
inversion_total = costo_obra + monto_honorarios + monto_tramites

base_porcentaje = subtotal_unificada_am if subtotal_unificada_am > 0 else 1.0

if not df_final.empty and subtotal_unificada_am > 0:
    df_etapas = df_final.groupby("Etapa", as_index=False)[["Subtotal ($)", "Subtotal (USD Blue)"]].sum()
    df_etapas = df_etapas[df_etapas["Subtotal ($)"].round(0) > 0].copy()
    df_etapas["Incidencia (%)"] = (df_etapas["Subtotal ($)"] / base_porcentaje) * 100.0
    df_etapas["Ord"] = df_etapas["Etapa"].apply(lambda x: ORDEN_ETAPAS.index(x) if x in ORDEN_ETAPAS else 99)
    df_etapas = df_etapas.sort_values("Ord").drop(columns=["Ord"])

    df_rubros = df_final.groupby(["Rubro", "Etapa"], as_index=False)[["Subtotal ($)", "Subtotal (USD Blue)"]].sum()
    df_rubros = df_rubros[df_rubros["Subtotal ($)"].round(0) > 0].copy()
    df_rubros["Incidencia (%)"] = (df_rubros["Subtotal ($)"] / base_porcentaje) * 100.0
    df_rubros = df_rubros.sort_values("Subtotal ($)", ascending=False)
else:
    df_etapas = pd.DataFrame(columns=["Etapa", "Subtotal ($)", "Subtotal (USD Blue)", "Incidencia (%)"])
    df_rubros = pd.DataFrame(columns=["Rubro", "Etapa", "Subtotal ($)", "Subtotal (USD Blue)", "Incidencia (%)"])

# =====================================================================
# PESTAÑAS
# =====================================================================
tab_resumen, tab_computo, tab_editor = st.tabs([
    "🏛️ Presentación Cliente ($ y USD Blue)",
    "📋 Cómputo Unitario Activo ($ y USD Blue)",
    "✏️ Editar Precios e Incidencias"
])

with tab_resumen:
    if round(costo_obra) <= 0:
        st.warning("No hay costos activos mayores a $ 0 con los parámetros seleccionados.")
    else:
        total_factores_extra = monto_desperdicio + monto_otros_gastos + monto_imprevistos
        if round(total_factores_extra) > 0:
            k1, k2, k3, k4 = st.columns(4)
            k1.metric(
                "Subtotal Hoja Unificada (Col AM)",
                formato_ars(subtotal_unificada_am),
                f"{formato_usd(subtotal_unificada_am / tipo_cambio)} (Blue)",
                delta_color="off"
            )
            detalles_extra = []
            if round(monto_desperdicio) > 0:
                detalles_extra.append(f"Desp.: {formato_ars(monto_desperdicio)}")
            if round(monto_otros_gastos) > 0:
                detalles_extra.append(f"Otros: {formato_ars(monto_otros_gastos)}")
            if round(monto_imprevistos) > 0:
                detalles_extra.append(f"Imp.: {formato_ars(monto_imprevistos)}")
            k2.metric(
                "Factores Activos Aplicados",
                formato_ars(total_factores_extra),
                " | ".join(detalles_extra),
                delta_color="off"
            )
            k3.metric(
                "Costo Estimado de Obra ($)",
                formato_ars(costo_obra),
                f"{formato_ars(costo_obra / m2_div)} / m²",
                delta_color="off"
            )
            k4.metric(
                "Costo Estimado (USD Blue)",
                formato_usd(costo_obra / tipo_cambio),
                f"{formato_usd((costo_obra / m2_div) / tipo_cambio)} / m²",
                delta_color="off"
            )
        else:
            k1, k2, k3 = st.columns(3)
            k1.metric("Costo Estimado de Obra ($)", formato_ars(costo_obra), f"{formato_ars(costo_obra / m2_div)} / m²", delta_color="off")
            k2.metric("Costo Estimado (USD Blue)", formato_usd(costo_obra / tipo_cambio), f"{formato_usd((costo_obra / m2_div) / tipo_cambio)} / m²", delta_color="off")
            k3.metric("Rubros Activos", f"{len(df_rubros)} rubros", f"{len(df_final)} ítems con costo > $ 0", delta_color="off")

        st.subheader("Composición de Subtotales y Factores Activos ($ y USD Blue)")
        filas_comp = [
            ("Materiales puros (AJ = No, c/ ajuste CAC)", total_mat_base),
            ("Mano de Obra por gremios", total_mo_base),
            ("Rubros Llave en Mano (Mat. + M.O., AJ = Sí)", total_mixto_base),
            (f"Recargo por Ampliación ({ampliacion_pct:.1f}%)", monto_ampliacion),
            ("SUBTOTAL HOJA UNIFICADA (Columna AM)", subtotal_unificada_am),
            (f"Desperdicio de Materiales ({desperdicio_pct:.1f}% — C32)", monto_desperdicio),
            (f"Otros Gastos de Obra ({otros_gastos_pct:.1f}% — C33)", monto_otros_gastos),
            (f"Imprevistos ({imprevistos_pct:.1f}%)", monto_imprevistos),
            ("COSTO ESTIMADO DE OBRA", costo_obra),
            (f"Honorarios Profesionales ({honorarios_pct:.1f}%)", monto_honorarios),
            (f"Derechos Municipales y Aportes ({tramites_pct:.1f}%)", monto_tramites),
        ]
        if round(monto_honorarios + monto_tramites) > 0:
            filas_comp.append(("INVERSIÓN TOTAL ESTIMADA", inversion_total))

        df_comp_vista = pd.DataFrame([
            {
                "Concepto / Subtotal Activo": nombre_c,
                "Monto ($)": formato_ars(val_c),
                "Monto (USD Blue)": formato_usd(val_c / tipo_cambio),
                "$/m² Cub.": formato_ars(val_c / m2_div),
                "USD Blue / m²": formato_usd((val_c / m2_div) / tipo_cambio, 2),
            }
            for nombre_c, val_c in filas_comp
            if round(val_c) > 0
        ])
        st.dataframe(df_comp_vista, use_container_width=True, hide_index=True)

        col_g1, col_g2 = st.columns([1.15, 1])
        with col_g1:
            st.subheader("Distribución por Etapas Activas")
            df_et_vista = df_etapas.copy()
            df_et_vista["%"] = df_et_vista["Incidencia (%)"].map(lambda x: f"{x:.1f}%")
            df_et_vista["USD/m²"] = (df_et_vista["Subtotal (USD Blue)"] / m2_div).apply(lambda x: formato_usd(x, 2))
            df_et_vista["Subtotal ($)"] = df_et_vista["Subtotal ($)"].apply(formato_ars)
            df_et_vista["Subtotal (USD Blue)"] = df_et_vista["Subtotal (USD Blue)"].apply(formato_usd)
            st.dataframe(
                df_et_vista[["Etapa", "%", "Subtotal ($)", "Subtotal (USD Blue)", "USD/m²"]],
                use_container_width=True,
                hide_index=True
            )

        with col_g2:
            st.subheader("Incidencia por Etapa (USD Blue)")
            st.bar_chart(df_etapas.set_index("Etapa")["Subtotal (USD Blue)"], height=235)

        st.subheader("Desglose por Rubro Activo ($ y USD Blue)")
        df_rub_vista = df_rubros.copy()
        df_rub_vista["% Obra"] = df_rub_vista["Incidencia (%)"].map(lambda x: f"{x:.1f}%")
        df_rub_vista["$/m² Cub."] = (df_rub_vista["Subtotal ($)"] / m2_div).apply(formato_ars)
        df_rub_vista["USD Blue/m²"] = (df_rub_vista["Subtotal (USD Blue)"] / m2_div).apply(lambda x: formato_usd(x, 2))
        df_rub_vista["Subtotal ($)"] = df_rub_vista["Subtotal ($)"].apply(formato_ars)
        df_rub_vista["Subtotal (USD Blue)"] = df_rub_vista["Subtotal (USD Blue)"].apply(formato_usd)
        st.dataframe(
            df_rub_vista[["Rubro", "Etapa", "% Obra", "$/m² Cub.", "USD Blue/m²", "Subtotal ($)", "Subtotal (USD Blue)"]],
            use_container_width=True,
            hide_index=True
        )

        st.divider()
        nombre_archivo = re.sub(r"[^a-zA-Z0-9_-]", "_", nombre_proyecto.strip()) or "Proyecto"
        b1, b2 = st.columns(2)
        with b1:
            pdf_bytes = generar_pdf(
                nombre_proyecto, tipo_obra, sistema_sel, calidad_sel, modo_alcance,
                m2_cubiertos, m2_techo, inflacion_pct, cac_leido,
                ampliacion_pct, monto_ampliacion, subtotal_unificada_am,
                desperdicio_pct, monto_desperdicio, otros_gastos_pct, monto_otros_gastos,
                imprevistos_pct, monto_imprevistos, tipo_cambio, fuente_usd_activa,
                df_etapas, df_rubros, total_mat_base, total_mo_base, total_mixto_base,
                costo_obra, honorarios_pct, monto_honorarios,
                tramites_pct, monto_tramites, inversion_total
            )
            st.download_button(
                "📄 Descargar Presupuesto PDF (Sin ítems en $ 0)",
                data=pdf_bytes,
                file_name=f"Presupuesto_{nombre_archivo}_{int(m2_div)}m2.pdf",
                mime="application/pdf",
                use_container_width=True
            )
        with b2:
            cols_det_xls = [
                c for c in df_final.columns
                if c not in ("Es_Material_AJ_No",)
                and not (c in ("Recargo Amp. ($)", "Aplica Ampliación") and round(monto_ampliacion) == 0)
            ]
            df_export_clean = df_final[cols_det_xls].copy()

            resumen_activo = [
                ("Proyecto / Cliente", nombre_proyecto),
                ("Modalidad", tipo_obra),
                ("Sistema Constructivo", sistema_sel),
                ("Calidad", calidad_sel),
                ("Alcance", modo_alcance),
                ("Dólar Blue Aplicado ($/USD — C34)", tipo_cambio),
                ("Fuente Dólar Blue", fuente_usd_activa),
            ]
            if cac_leido > 0:
                resumen_activo.append(("Índice CAC Leído (C12)", cac_leido))
            if inflacion_pct > 0:
                resumen_activo.append(("Ajuste CAC / Inflación (% — C13)", inflacion_pct))

            parametros_dim = [
                ("Superficie Planta Baja (m2)", m2_pb),
                ("Superficie Planta Alta (m2)", m2_pa),
                ("Superficie Cubierta Total (m2)", m2_cubiertos),
                ("Superficie Techo (m2)", m2_techo),
                ("Baños (cant.)", banos),
                ("Metros Cocina", m2_cocina),
                ("Escalera", m_escalera),
                ("Parrilla / Quincho (un.)", parrilla),
                ("Cerco Perimetral (ml)", m_cerco),
                ("Pileta (m2)", m2_pileta),
                ("Parquizado (m2)", m2_parquizado),
                ("Hogar Leñero (un.)", hogar_leno),
                ("Demolición (m2)", m2_demolicion),
            ]
            for etq_p, val_p in parametros_dim:
                if val_p > 0:
                    resumen_activo.append((etq_p, val_p))

            montos_xls = [
                ("Total Materiales Puros ($)", total_mat_base),
                ("Total Mano de Obra Gremios ($)", total_mo_base),
                ("Total Rubros Llave en Mano ($)", total_mixto_base),
                (f"Recargo Ampliación ({ampliacion_pct:.1f}%) ($)", monto_ampliacion),
                ("Subtotal Hoja Unificada Col AM ($)", subtotal_unificada_am),
                ("Subtotal Hoja Unificada Col AM (USD Blue)", subtotal_unificada_am / tipo_cambio),
                (f"Desperdicio Materiales ({desperdicio_pct:.1f}% — C32) ($)", monto_desperdicio),
                (f"Otros Gastos de Obra ({otros_gastos_pct:.1f}% — C33) ($)", monto_otros_gastos),
                (f"Imprevistos ({imprevistos_pct:.1f}%) ($)", monto_imprevistos),
                ("Costo Estimado de Obra ($)", costo_obra),
                ("Costo Estimado de Obra (USD Blue)", costo_obra / tipo_cambio),
                (f"Honorarios Profesionales ({honorarios_pct:.1f}%) ($)", monto_honorarios),
                (f"Derechos y Aportes ({tramites_pct:.1f}%) ($)", monto_tramites),
            ]
            for etq_m, val_m in montos_xls:
                if round(val_m) > 0:
                    resumen_activo.append((etq_m, round(val_m, 2)))
            if round(monto_honorarios + monto_tramites) > 0:
                resumen_activo.append(("Inversión Total c/ Honorarios ($)", round(inversion_total, 2)))
                resumen_activo.append(("Inversión Total c/ Honorarios (USD Blue)", round(inversion_total / tipo_cambio, 2)))

            xls_bytes = generar_excel_export(df_etapas, df_rubros, df_export_clean, resumen_activo)
            st.download_button(
                "📊 Descargar Cómputo Limpio en Excel (Sin filas en $ 0)",
                data=xls_bytes,
                file_name=f"Computo_{nombre_archivo}_{int(m2_div)}m2.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )

with tab_computo:
    rubros_con_costo = sorted(df_final["Rubro"].unique().tolist())
    f_c1, f_c2 = st.columns([2, 1])
    with f_c1:
        rubro_filtro = st.selectbox("Filtrar por Rubro Activo:", ["Todos los rubros activos"] + rubros_con_costo)
    with f_c2:
        cat_filtro = st.selectbox("Categoría:", ["Todas", "Materiales", "Mano de Obra", "Material + M.O. (Llave en mano)"])

    df_mostrar = df_final.copy()
    if rubro_filtro != "Todos los rubros activos":
        df_mostrar = df_mostrar[df_mostrar["Rubro"] == rubro_filtro]
    if cat_filtro != "Todas":
        df_mostrar = df_mostrar[df_mostrar["Categoría Costo"] == cat_filtro]

    cols_tabla_comp = [
        "Fila", "Rubro", "Material", "Especificación", "Unidad",
        "Cantidad Calc.", "Unitario Act. ($)", "Unitario (USD Blue)"
    ]
    if round(monto_ampliacion) > 0:
        cols_tabla_comp.append("Aplica Ampliación")
    cols_tabla_comp += ["Subtotal ($)", "Subtotal (USD Blue)"]

    st.dataframe(
        df_mostrar[cols_tabla_comp],
        column_config={
            "Fila": st.column_config.NumberColumn("Fila", width="small"),
            "Cantidad Calc.": st.column_config.NumberColumn("Cant.", format="%.2f"),
            "Unitario Act. ($)": st.column_config.NumberColumn("Unitario ($)", format="$ %.0f"),
            "Unitario (USD Blue)": st.column_config.NumberColumn("Unitario (USD Blue)", format="USD %.2f"),
            "Aplica Ampliación": st.column_config.TextColumn("Amp.", width="small"),
            "Subtotal ($)": st.column_config.NumberColumn("Subtotal ($)", format="$ %.0f"),
            "Subtotal (USD Blue)": st.column_config.NumberColumn("Subtotal (USD Blue)", format="USD %.2f"),
        },
        use_container_width=True,
        hide_index=True
    )

with tab_editor:
    st.info(
        f"Editá **Incidencia** o **Precio Base ($)** (a la derecha ves su equivalente unitario al Dólar Blue de hoy: "
        f"**{formato_ars(tipo_cambio)}**)."
    )
    solo_activos_ed = st.checkbox("Mostrar únicamente rubros e ítems con subtotal mayor a $ 0", value=True)
    lista_rubros_ed = sorted(df_final["Rubro"].unique().tolist()) if solo_activos_ed and not df_final.empty else todos_los_rubros
    rubro_ed = st.selectbox("Seleccioná el rubro a ajustar:", lista_rubros_ed)

    mask_ed = st.session_state["df_edit"]["Rubro"] == rubro_ed
    if solo_activos_ed and not df_final.empty:
        filas_activas_set = set(df_final["Fila"].tolist())
        mask_ed = mask_ed & st.session_state["df_edit"]["Fila"].isin(filas_activas_set)

    cols_ed = ["Fila", "Material", "Unidad", "Tipo Construcción", "Calidad", "Categoría Costo", "Incidencia", "Precio Base ($)"]
    df_sub_ed = st.session_state["df_edit"].loc[mask_ed, cols_ed].copy()
    df_sub_ed["Base (USD Blue)"] = (df_sub_ed["Precio Base ($)"] * factor_infl) / tipo_cambio

    df_editado = st.data_editor(
        df_sub_ed,
        column_config={
            "Fila": st.column_config.NumberColumn("Fila", disabled=True, width="small"),
            "Material": st.column_config.TextColumn(disabled=True),
            "Unidad": st.column_config.TextColumn(disabled=True, width="small"),
            "Tipo Construcción": st.column_config.TextColumn("Sistema", disabled=True),
            "Calidad": st.column_config.TextColumn(disabled=True, width="small"),
            "Categoría Costo": st.column_config.TextColumn("Tipo", disabled=True),
            "Incidencia": st.column_config.NumberColumn(min_value=0.0, step=0.01, format="%.4f"),
            "Precio Base ($)": st.column_config.NumberColumn(min_value=0.0, step=500.0, format="$ %.0f"),
            "Base (USD Blue)": st.column_config.NumberColumn("Unit. Act. (USD Blue)", disabled=True, format="USD %.2f"),
        },
        hide_index=True,
        use_container_width=True,
        key=f"editor_unif_{rubro_ed}_{solo_activos_ed}"
    )

    if not df_editado[["Incidencia", "Precio Base ($)"]].equals(df_sub_ed[["Incidencia", "Precio Base ($)"]]):
        st.session_state["df_edit"].loc[mask_ed, "Incidencia"] = df_editado["Incidencia"].values
        st.session_state["df_edit"].loc[mask_ed, "Precio Base ($)"] = df_editado["Precio Base ($)"].values
        st.rerun()

    if st.button("🔄 Restaurar todos los valores originales de la planilla", use_container_width=True):
        st.session_state["df_edit"] = df_base_cargado.copy()
        st.rerun()
