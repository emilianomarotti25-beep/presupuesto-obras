import hashlib
import hmac
import io
import json
import os
import re
import tempfile
import unicodedata
import urllib.request
from datetime import date, datetime
import streamlit as st
import pandas as pd
import openpyxl
from fpdf import FPDF

st.set_page_config(
    page_title="Presupuestador de Obra — Plataforma para Estudios",
    page_icon="🏛️",
    layout="wide"
)

ARCHIVO_EXCEL_DEFAULT = "Planilla_Materiales_Construccion_Sunchales_Rafaela (1).xlsx"
_FALLBACK_SHEET_ID = "19Vc-46hxBRiKTq28J76ItoG1PSyDUA_u_7E8DC8AgvU"
HOJA_UNIFICADA = "Unificada"
HOJA_DATOS_GENERALES = "Datos_Generales"


def obtener_gsheet_id_maestro() -> str:
    """Obtiene el ID de la base regional desde st.secrets sin exponerlo en la interfaz."""
    try:
        if "GSHEET_ID" in st.secrets and str(st.secrets["GSHEET_ID"]).strip():
            return str(st.secrets["GSHEET_ID"]).strip()
    except Exception:
        pass
    return os.environ.get("GSHEET_ID", _FALLBACK_SHEET_ID)


def obtener_contacto_soporte() -> str:
    try:
        if "CONTACTO_SOPORTE" in st.secrets and str(st.secrets["CONTACTO_SOPORTE"]).strip():
            return str(st.secrets["CONTACTO_SOPORTE"]).strip()
    except Exception:
        pass
    return "emilianomarotti25@gmail.com"


# =====================================================================
# MÓDULO DE AUTENTICACIÓN, LICENCIAS Y SUSCRIPCIONES POR ESTUDIO
# =====================================================================
def cargar_catalogo_usuarios() -> tuple[dict, bool]:
    """
    Lee el diccionario [usuarios.<username>] desde st.secrets.
    Retorna (catalogo, usa_fallback_inicial).
    """
    catalogo = {}
    try:
        if "usuarios" in st.secrets:
            raw_users = st.secrets["usuarios"]
            for u_key in raw_users:
                cfg = dict(raw_users[u_key])
                catalogo[str(u_key).strip().lower()] = {
                    "username": str(u_key).strip().lower(),
                    "clave": str(cfg.get("clave", "")),
                    "clave_sha256": str(cfg.get("clave_sha256", "")).strip().lower(),
                    "rol": str(cfg.get("rol", "estudio")).strip().lower(),
                    "plan": str(cfg.get("plan", "Pro")).strip(),
                    "activo": bool(cfg.get("activo", True)),
                    "vencimiento": str(cfg.get("vencimiento", "2099-12-31")).strip(),
                    "nombre_estudio": str(cfg.get("nombre_estudio", "Estudio de Arquitectura")).strip(),
                    "profesional": str(cfg.get("profesional", "")).strip(),
                    "localidad": str(cfg.get("localidad", "Sunchales / Rafaela, Santa Fe")).strip(),
                    "contacto": str(cfg.get("contacto", "")).strip(),
                    "validez": str(cfg.get("validez", "15 días — Sujeto a índice CAC")).strip(),
                }
    except Exception:
        pass

    if catalogo:
        return catalogo, False

    # Cuenta provisoria únicamente si aún no se cargó [usuarios] en st.secrets
    fallback = {
        "admin": {
            "username": "admin",
            "clave": os.environ.get("ADMIN_PASS_DEFAULT", "admin2026"),
            "clave_sha256": "",
            "rol": "admin",
            "plan": "Pro",
            "activo": True,
            "vencimiento": "2099-12-31",
            "nombre_estudio": "Estudio Administrador",
            "profesional": "Cuenta Principal",
            "localidad": "Sunchales / Rafaela, Santa Fe",
            "contacto": obtener_contacto_soporte(),
            "validez": "15 días — Sujeto a índice CAC",
        }
    }
    return fallback, True


def verificar_credenciales(usuario_in: str, clave_in: str, catalogo: dict) -> tuple[bool, str, dict]:
    u_norm = usuario_in.strip().lower()
    if not u_norm or not clave_in:
        return False, "Ingresá tu usuario y contraseña.", {}

    datos_u = catalogo.get(u_norm)
    if not datos_u:
        return False, "Usuario o contraseña incorrectos.", {}

    hash_in = hashlib.sha256(clave_in.encode("utf-8")).hexdigest().lower()
    clave_ok = False
    if datos_u.get("clave_sha256"):
        clave_ok = hmac.compare_digest(hash_in, datos_u["clave_sha256"])
    elif datos_u.get("clave"):
        clave_ok = hmac.compare_digest(clave_in, datos_u["clave"])

    if not clave_ok:
        return False, "Usuario o contraseña incorrectos.", {}

    if not datos_u.get("activo", True):
        return (
            False,
            f"Tu suscripción se encuentra pausada. Contactá a soporte ({obtener_contacto_soporte()}) para reactivarla.",
            {}
        )

    venc_str = datos_u.get("vencimiento", "2099-12-31")
    try:
        fecha_venc = datetime.strptime(venc_str, "%Y-%m-%d").date()
        if date.today() > fecha_venc:
            return (
                False,
                f"Tu licencia venció el {fecha_venc.strftime('%d/%m/%Y')}. Contactá a {obtener_contacto_soporte()} para renovarla.",
                {}
            )
    except ValueError:
        pass

    return True, "Acceso concedido.", datos_u


def dias_para_vencimiento(venc_str: str):
    try:
        f_v = datetime.strptime(venc_str, "%Y-%m-%d").date()
        if f_v.year >= 2090:
            return None
        return (f_v - date.today()).days
    except Exception:
        return None


def exigir_autenticacion() -> tuple[dict, dict, bool]:
    catalogo, usa_fallback = cargar_catalogo_usuarios()

    # Revalidar en cada corrida que el usuario autenticado siga activo y vigente
    usuario_sesion = st.session_state.get("auth_user")
    if usuario_sesion and usuario_sesion in catalogo:
        ficha = catalogo[usuario_sesion]
        dias_rest = dias_para_vencimiento(ficha.get("vencimiento", "2099-12-31"))
        sigue_vigente = ficha.get("activo", True) and (dias_rest is None or dias_rest >= 0)
        if sigue_vigente:
            return ficha, catalogo, usa_fallback
        st.session_state.pop("auth_user", None)

    # Pantalla de Login centrada
    col_izq, col_centro, col_der = st.columns([1, 1.35, 1])
    with col_centro:
        st.write("")
        if os.path.exists("logo.png"):
            c_l1, c_l2, c_l3 = st.columns([1, 1, 1])
            with c_l2:
                st.image("logo.png", width=130)

        with st.container(border=True):
            st.markdown("### 🏛️ Acceso para Estudios Profesionales")
            st.caption("Presupuestador Paramétrico de Obra — Región Sunchales / Rafaela (CAC + USD Blue en vivo)")

            with st.form("form_login_estudio", clear_on_submit=False):
                u_input = st.text_input("Usuario del Estudio", placeholder="Ej: estudio_rafaela")
                p_input = st.text_input("Contraseña", type="password")
                btn_login = st.form_submit_button("🔐 Ingresar a la Plataforma", use_container_width=True)

            if btn_login:
                ok, msg, ficha_u = verificar_credenciales(u_input, p_input, catalogo)
                if ok:
                    st.session_state["auth_user"] = ficha_u["username"]
                    # Al cambiar de cuenta, limpiamos proyectos previos de otra sesión
                    st.session_state.pop("proyecto_importado", None)
                    st.session_state.pop("ultimo_json_cargado", None)
                    st.rerun()
                else:
                    st.error(msg)

            st.caption(f"¿Querés suscribir tu estudio o renovar licencia? Escribinos a **{obtener_contacto_soporte()}**")
            if usa_fallback:
                st.info(
                    "⚙️ **Modo configuración inicial:** Aún no definiste `[usuarios]` en `Settings -> Secrets`. "
                    "Podés ingresar temporalmente con usuario **`admin`** y clave **`admin2026`**."
                )

    st.stop()


# =====================================================================
# CONSTANTES Y UTILIDADES DEL MOTOR DE COSTOS
# =====================================================================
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

VENTANAS_AVANCE_ETAPAS = {
    "Obra Gruesa": (0.00, 0.55),
    "Instalaciones": (0.25, 0.80),
    "Terminaciones y Equipamiento": (0.50, 1.00),
    "Exteriores y Adicionales": (0.65, 1.00),
}


def limpiar_clave(texto) -> str:
    if texto is None:
        return ""
    s = unicodedata.normalize("NFKD", str(texto)).encode("ascii", "ignore").decode("ascii")
    return re.sub(r"\s+", " ", s.strip().lower())


def es_fila_de_aberturas(rubro: str, material: str, tiene_col_n_activa: bool) -> bool:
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
    signo = "-" if valor < 0 else ""
    return f"{signo}$ {abs(valor):,.0f}".replace(",", ".")


def formato_usd(valor: float, decimales: int = 0) -> str:
    signo = "-" if valor < 0 else ""
    v_abs = abs(valor)
    if decimales > 0:
        txt = f"{v_abs:,.{decimales}f}".replace(",", "X").replace(".", ",").replace("X", ".")
        return f"{signo}USD {txt}"
    return f"{signo}USD {v_abs:,.0f}".replace(",", ".")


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
                return venta, compra, "Cotización en vivo"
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
                return venta, compra, "Cotización en vivo"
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
                defaults["usd_blue_fuente"] = normalizar_texto(val_d, "Base Regional Auditada")

    if defaults.get("usd_blue_c34", 0.0) <= 100 and len(matriz_dg) >= 34 and len(matriz_dg[33]) >= 3:
        v_c34 = a_float(matriz_dg[33][2], 0.0)
        if v_c34 > 100:
            defaults["usd_blue_c34"] = v_c34
            defaults["usd_blue_fuente"] = "Base Regional Auditada"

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

        mat_clean = limpiar_clave(material)
        es_fila_mo_pura = ("mano de obra" in mat_clean) or ("mano_de_obra" in mat_clean)
        incluye_mo_flag = aj_raw in ("si", "yes", "1", "true")

        if es_fila_mo_pura:
            categoria_costo = "Mano de Obra"
        elif incluye_mo_flag:
            categoria_costo = "Material + M.O. (Llave en mano)"
        else:
            categoria_costo = "Materiales"

        if mat_clean in aberturas_dg:
            dg_cant, dg_m2 = aberturas_dg[mat_clean]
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
            "Tipologia_Key": mat_clean,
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


@st.cache_data(show_spinner="Cargando base de costos...")
def cargar_desde_excel_local(ruta_o_archivo) -> tuple[dict, pd.DataFrame]:
    if isinstance(ruta_o_archivo, str):
        with open(ruta_o_archivo, "rb") as f:
            raw_bytes = f.read()
    else:
        raw_bytes = ruta_o_archivo.getvalue()
    return procesar_bytes_xlsx(raw_bytes)


@st.cache_data(ttl=300, show_spinner="Sincronizando Base Regional de Costos e Índices...")
def cargar_desde_gsheet(sheet_id: str) -> tuple[dict, pd.DataFrame]:
    url_xlsx = f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=xlsx"
    req = urllib.request.Request(url_xlsx, headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(req, timeout=25) as resp:
        raw_bytes = resp.read()
    return procesar_bytes_xlsx(raw_bytes)


def seleccionar_filas_con_fallback_calidad(
    df_source: pd.DataFrame,
    sistema: str,
    calidad: str,
    rubros_activos: list
) -> pd.DataFrame:
    """Herencia en 2 niveles: Sistema (En seco -> Tradicional en rubros comunes) + Calidad (Alta -> Media en rubros únicos)."""
    df_act = df_source[df_source["Rubro"].isin(rubros_activos)].copy()

    if df_act.empty:
        df_act["Heredado_Media"] = pd.Series(dtype=bool)
        df_act["Heredado_Sistema"] = pd.Series(dtype=bool)
        return df_act

    sis_norm = limpiar_clave(sistema)
    cal_norm = limpiar_clave(calidad)
    bloques = []

    for _, df_rub in df_act.groupby("Rubro", sort=False):
        sis_rub_norm = df_rub["Tipo Construcción"].map(limpiar_clave)
        mask_sis_exacto = (sis_rub_norm == sis_norm)

        if mask_sis_exacto.any():
            df_rub_sis = df_rub[mask_sis_exacto].copy()
            heredo_sis = False
        else:
            mask_trad = (sis_rub_norm == "tradicional")
            if mask_trad.any():
                df_rub_sis = df_rub[mask_trad].copy()
            else:
                primer_sis = df_rub["Tipo Construcción"].iloc[0]
                df_rub_sis = df_rub[df_rub["Tipo Construcción"] == primer_sis].copy()
            heredo_sis = True

        cals_norm_rub = df_rub_sis["Calidad"].map(limpiar_clave)
        mask_cal_exacta = (cals_norm_rub == cal_norm)

        if mask_cal_exacta.any():
            sub = df_rub_sis[mask_cal_exacta].copy()
            sub["Heredado_Media"] = False
            sub["Heredado_Sistema"] = heredo_sis

            if cal_norm != "media" and (not sub["Es_MO_Pura"].any()):
                mask_mo_media = (cals_norm_rub == "media") & df_rub_sis["Es_MO_Pura"]
                if mask_mo_media.any():
                    sub_mo = df_rub_sis[mask_mo_media].copy()
                    sub_mo["Heredado_Media"] = True
                    sub_mo["Heredado_Sistema"] = heredo_sis
                    sub = pd.concat([sub, sub_mo], ignore_index=True)

            bloques.append(sub)
        else:
            mask_media = (cals_norm_rub == "media")
            if mask_media.any():
                sub = df_rub_sis[mask_media].copy()
            else:
                primera_cal = df_rub_sis["Calidad"].iloc[0]
                sub = df_rub_sis[df_rub_sis["Calidad"] == primera_cal].copy()
            sub["Heredado_Media"] = True
            sub["Heredado_Sistema"] = heredo_sis
            bloques.append(sub)

    if not bloques:
        vacio = df_act.iloc[0:0].copy()
        vacio["Heredado_Media"] = pd.Series(dtype=bool)
        vacio["Heredado_Sistema"] = pd.Series(dtype=bool)
        return vacio

    return pd.concat(bloques, ignore_index=True).sort_values("Fila")


def ejecutar_motor_presupuesto(
    df_source: pd.DataFrame,
    sistema: str,
    calidad: str,
    rubros_activos: list,
    modo_alcance: str,
    evitar_doble_mo_aberturas: bool,
    valores_espaciales: dict,
    aberturas_por_clave: dict,
    inflacion_pct: float,
    ajuste_mat_pct: float,
    ajuste_mo_pct: float,
    plus_mo_alta_pct: float,
    tipo_cambio: float,
    es_casa_nueva: bool,
    amp_pb_ui: bool,
    amp_pa_ui: bool,
    ampliacion_pct: float,
    desperdicio_pct: float,
    otros_gastos_pct: float,
    imprevistos_pct: float,
    honorarios_pct: float,
    tramites_pct: float,
) -> dict:
    df_calc = seleccionar_filas_con_fallback_calidad(
        df_source=df_source,
        sistema=sistema,
        calidad=calidad,
        rubros_activos=rubros_activos
    )

    if evitar_doble_mo_aberturas and not df_calc.empty:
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

    es_calidad_alta = (limpiar_clave(calidad) == "alta")
    factor_plus_mo_alta = (1.0 + (plus_mo_alta_pct / 100.0)) if es_calidad_alta else 1.0

    factor_infl = 1.0 + (inflacion_pct / 100.0)
    factor_calib_mat = 1.0 + (ajuste_mat_pct / 100.0)
    factor_calib_mo = 1.0 + (ajuste_mo_pct / 100.0)
    factor_calib_mixto = 1.0 + (((ajuste_mat_pct + ajuste_mo_pct) / 2.0) / 100.0)

    if aberturas_por_clave:
        total_unid_aberturas = sum(v.get("cant", 0.0) for v in aberturas_por_clave.values())
    elif not df_calc.empty:
        total_unid_aberturas = df_calc.loc[df_calc["Es_Abertura_Real"], "Abert_Cant_Xls"].sum()
    else:
        total_unid_aberturas = 0.0

    (
        bases_aplicadas, cantidades_calc, precios_act, precios_act_usd,
        aplica_amp_col, origen_cal_col, subtotales_base_ars, recargos_amp_ars,
        subtotales_final_ars, subtotales_final_usd
    ) = [], [], [], [], [], [], [], [], [], []

    hay_reglas_am_planilla = bool((df_calc["Modo_Ampliacion"] != "ninguno").any()) if not df_calc.empty else False

    for _, row in df_calc.iterrows():
        modo = row["Modo_Calculo"]
        t_key = row["Tipologia_Key"]
        inc = row["Incidencia"]

        if modo == "abertura_m2":
            base = aberturas_por_clave[t_key]["m2"] if t_key in aberturas_por_clave else row["Abert_M2_Xls"]
        elif modo == "abertura_cant":
            if row["Es_MO_Pura"]:
                base = total_unid_aberturas
            else:
                base = aberturas_por_clave[t_key]["cant"] if t_key in aberturas_por_clave else row["Abert_Cant_Xls"]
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

        if row["Categoría Costo"] == "Materiales":
            f_calib = factor_calib_mat
        elif row["Categoría Costo"] == "Mano de Obra":
            f_calib = factor_calib_mo
        else:
            f_calib = factor_calib_mixto

        f_mo_calidad_alta = factor_plus_mo_alta if (es_calidad_alta and row["Es_MO_Pura"]) else 1.0

        p_act = row["Precio Base ($)"] * factor_infl * f_calib * f_mo_calidad_alta
        p_usd = p_act / tipo_cambio

        heredo_med = bool(row.get("Heredado_Media", False))
        heredo_sis = bool(row.get("Heredado_Sistema", False))

        if es_calidad_alta and row["Es_MO_Pura"] and plus_mo_alta_pct > 0:
            etiqueta_cal = f"M.O. Alta (+{plus_mo_alta_pct:.0f}%)"
        elif heredo_sis and heredo_med:
            etiqueta_cal = "Común (Media)"
        elif heredo_sis:
            etiqueta_cal = f"Común ({row['Calidad']})"
        elif heredo_med:
            etiqueta_cal = "Base Media"
        else:
            etiqueta_cal = row["Calidad"]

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
        origen_cal_col.append(etiqueta_cal)
        subtotales_base_ars.append(sub_base)
        recargos_amp_ars.append(rec_amp)
        subtotales_final_ars.append(sub_tot)
        subtotales_final_usd.append(sub_tot / tipo_cambio)

    df_calc["Base Aplicada"] = bases_aplicadas
    df_calc["Cantidad Calc."] = cantidades_calc
    df_calc["Unitario Act. ($)"] = precios_act
    df_calc["Unitario (USD Blue)"] = precios_act_usd
    df_calc["Origen Calidad"] = origen_cal_col
    df_calc["Aplica Ampliación"] = aplica_amp_col
    df_calc["Subtotal Base ($)"] = subtotales_base_ars
    df_calc["Recargo Amp. ($)"] = recargos_amp_ars
    df_calc["Subtotal ($)"] = subtotales_final_ars
    df_calc["Subtotal (USD Blue)"] = subtotales_final_usd

    cols_export = [
        "Fila", "Rubro", "Etapa", "Material", "Especificación", "Unidad",
        "Origen Calidad", "Base Aplicada", "Incidencia", "Cantidad Calc.", "Precio Base ($)",
        "Unitario Act. ($)", "Unitario (USD Blue)", "Categoría Costo",
        "Es_Material_AJ_No", "Heredado_Media", "Heredado_Sistema", "Aplica Ampliación",
        "Subtotal Base ($)", "Recargo Amp. ($)", "Subtotal ($)", "Subtotal (USD Blue)"
    ]

    if df_calc.empty:
        df_final = pd.DataFrame(columns=cols_export)
    else:
        df_final = df_calc.loc[df_calc["Subtotal ($)"].round(0) > 0, cols_export].copy()

    rubros_heredados_media = (
        sorted(df_final.loc[df_final["Heredado_Media"], "Rubro"].unique().tolist())
        if not df_final.empty
        else []
    )
    rubros_heredados_sistema = (
        sorted(df_final.loc[df_final["Heredado_Sistema"], "Rubro"].unique().tolist())
        if not df_final.empty
        else []
    )

    total_mat_base = df_final.loc[df_final["Categoría Costo"] == "Materiales", "Subtotal Base ($)"].sum() if not df_final.empty else 0.0
    total_mo_base = df_final.loc[df_final["Categoría Costo"] == "Mano de Obra", "Subtotal Base ($)"].sum() if not df_final.empty else 0.0
    total_mixto_base = df_final.loc[df_final["Categoría Costo"] == "Material + M.O. (Llave en mano)", "Subtotal Base ($)"].sum() if not df_final.empty else 0.0
    monto_ampliacion = df_final["Recargo Amp. ($)"].sum() if not df_final.empty else 0.0

    subtotal_directo_rubros = df_final["Subtotal ($)"].sum() if not df_final.empty else 0.0
    base_materiales_puros = df_final.loc[df_final["Es_Material_AJ_No"], "Subtotal ($)"].sum() if not df_final.empty else 0.0

    monto_desperdicio = base_materiales_puros * (desperdicio_pct / 100.0)
    monto_otros_gastos = (base_materiales_puros + monto_desperdicio) * (otros_gastos_pct / 100.0)

    subtotal_rubros = subtotal_directo_rubros + monto_desperdicio + monto_otros_gastos
    monto_imprevistos = subtotal_rubros * (imprevistos_pct / 100.0)
    costo_obra = subtotal_rubros + monto_imprevistos
    monto_honorarios = costo_obra * (honorarios_pct / 100.0)
    monto_tramites = costo_obra * (tramites_pct / 100.0)
    inversion_total = costo_obra + monto_honorarios + monto_tramites

    base_porcentaje = subtotal_directo_rubros if subtotal_directo_rubros > 0 else 1.0

    if not df_final.empty and subtotal_directo_rubros > 0:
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

    return {
        "df_final": df_final,
        "df_etapas": df_etapas,
        "df_rubros": df_rubros,
        "rubros_heredados_media": rubros_heredados_media,
        "rubros_heredados_sistema": rubros_heredados_sistema,
        "total_mat_base": total_mat_base,
        "total_mo_base": total_mo_base,
        "total_mixto_base": total_mixto_base,
        "monto_ampliacion": monto_ampliacion,
        "subtotal_directo": subtotal_directo_rubros,
        "monto_desperdicio": monto_desperdicio,
        "monto_otros_gastos": monto_otros_gastos,
        "monto_imprevistos": monto_imprevistos,
        "costo_obra": costo_obra,
        "monto_honorarios": monto_honorarios,
        "monto_tramites": monto_tramites,
        "inversion_total": inversion_total,
    }


def calcular_curva_inversion(
    df_etapas: pd.DataFrame,
    costo_total_distribuir: float,
    plazo_meses: int,
    anticipo_acopio_pct: float,
    tipo_cambio: float
) -> pd.DataFrame:
    if plazo_meses < 1 or round(costo_total_distribuir) <= 0 or df_etapas.empty:
        return pd.DataFrame()

    factor_escala = costo_total_distribuir / max(df_etapas["Subtotal ($)"].sum(), 1.0)
    monto_anticipo = costo_total_distribuir * (anticipo_acopio_pct / 100.0)
    remanente_ratio = 1.0 - (anticipo_acopio_pct / 100.0)

    pesos_etapa_mes = {et: [0.0] * plazo_meses for et in ORDEN_ETAPAS}

    for et in ORDEN_ETAPAS:
        w_ini, w_fin = VENTANAS_AVANCE_ETAPAS.get(et, (0.0, 1.0))
        crudos = []
        for m in range(plazo_meses):
            m_ini = m / plazo_meses
            m_fin = (m + 1) / plazo_meses
            solape = max(0.0, min(m_fin, w_fin) - max(m_ini, w_ini))
            centro_et = (w_ini + w_fin) / 2.0
            centro_m = (m_ini + m_fin) / 2.0
            radio = max((w_fin - w_ini) / 2.0, 0.01)
            peso_campana = max(0.35, 1.15 - 0.65 * abs(centro_m - centro_et) / radio)
            crudos.append(solape * peso_campana)

        suma_c = sum(crudos)
        if suma_c <= 0:
            crudos[0] = 1.0
            suma_c = 1.0
        pesos_etapa_mes[et] = [x / suma_c for x in crudos]

    mapa_montos_etapa = {
        r["Etapa"]: float(r["Subtotal ($)"]) * factor_escala * remanente_ratio
        for _, r in df_etapas.iterrows()
    }

    filas_flujo = []
    acum_ars = 0.0

    if round(monto_anticipo) > 0:
        acum_ars += monto_anticipo
        filas_flujo.append({
            "Período": "Mes 0 (Acopio Inicial)",
            "Orden": 0,
            "Obra Gruesa ($)": 0.0,
            "Instalaciones ($)": 0.0,
            "Terminaciones ($)": 0.0,
            "Exteriores ($)": 0.0,
            "Anticipo Acopio ($)": monto_anticipo,
            "Desembolso Mensual ($)": monto_anticipo,
            "Desembolso (USD)": monto_anticipo / tipo_cambio,
            "% Mes": (monto_anticipo / costo_total_distribuir) * 100.0,
            "Acumulado ($)": acum_ars,
            "Acumulado (USD)": acum_ars / tipo_cambio,
            "% Acumulado": (acum_ars / costo_total_distribuir) * 100.0,
        })

    for m in range(plazo_meses):
        m_og = mapa_montos_etapa.get("Obra Gruesa", 0.0) * pesos_etapa_mes["Obra Gruesa"][m]
        m_inst = mapa_montos_etapa.get("Instalaciones", 0.0) * pesos_etapa_mes["Instalaciones"][m]
        m_term = mapa_montos_etapa.get("Terminaciones y Equipamiento", 0.0) * pesos_etapa_mes["Terminaciones y Equipamiento"][m]
        m_ext = mapa_montos_etapa.get("Exteriores y Adicionales", 0.0) * pesos_etapa_mes["Exteriores y Adicionales"][m]

        tot_mes = m_og + m_inst + m_term + m_ext
        acum_ars += tot_mes

        filas_flujo.append({
            "Período": f"Mes {m + 1}",
            "Orden": m + 1,
            "Obra Gruesa ($)": m_og,
            "Instalaciones ($)": m_inst,
            "Terminaciones ($)": m_term,
            "Exteriores ($)": m_ext,
            "Anticipo Acopio ($)": 0.0,
            "Desembolso Mensual ($)": tot_mes,
            "Desembolso (USD)": tot_mes / tipo_cambio,
            "% Mes": (tot_mes / costo_total_distribuir) * 100.0,
            "Acumulado ($)": acum_ars,
            "Acumulado (USD)": acum_ars / tipo_cambio,
            "% Acumulado": min(100.0, (acum_ars / costo_total_distribuir) * 100.0),
        })

    return pd.DataFrame(filas_flujo)


def generar_pdf(
    perfil_estudio: dict, logo_bytes_custom, logo_ext_custom: str, es_admin: bool,
    nombre_proyecto, tipo_obra, sistema_sel, calidad_sel, modo_alcance,
    m2_cubiertos, m2_techo, inflacion_pct, indice_cac,
    ampliacion_pct, monto_ampliacion, subtotal_unificada,
    desperdicio_pct, monto_desperdicio, otros_gastos_pct, monto_otros_gastos,
    imprevistos_pct, monto_imprevistos, tipo_cambio,
    df_etapas, df_rubros, total_mat, total_mo, total_mixto,
    costo_obra, honorarios_pct, monto_honorarios,
    tramites_pct, monto_tramites, inversion_total,
    datos_comparativa_pdf=None, df_flujo_pdf=None
) -> bytes:
    pdf = FPDF()
    pdf.add_page()
    pdf.set_auto_page_break(auto=True, margin=15)

    ruta_logo_temp = None
    ruta_logo_usar = None
    if logo_bytes_custom:
        sufijo = f".{logo_ext_custom}" if logo_ext_custom else ".png"
        tmp = tempfile.NamedTemporaryFile(delete=False, suffix=sufijo)
        tmp.write(logo_bytes_custom)
        tmp.close()
        ruta_logo_temp = tmp.name
        ruta_logo_usar = ruta_logo_temp
    elif es_admin and os.path.exists("logo.png"):
        ruta_logo_usar = "logo.png"

    est_nombre = perfil_estudio.get("nombre_estudio") or "Estudio de Arquitectura e Ingeniería"
    est_prof = perfil_estudio.get("profesional") or ""
    est_loc = perfil_estudio.get("localidad") or "Sunchales / Rafaela, Santa Fe"
    est_cont = perfil_estudio.get("contacto") or ""
    est_validez = perfil_estudio.get("validez") or "15 días (sujeto a variación índice CAC)"

    y_header = 12
    try:
        if ruta_logo_usar:
            pdf.image(ruta_logo_usar, x=10, y=y_header, w=22)
            x_txt = 35
        else:
            x_txt = 10

        pdf.set_xy(x_txt, y_header)
        pdf.set_font("Helvetica", "B", 14.5)
        pdf.set_text_color(20, 45, 76)
        pdf.cell(0, 6, limpiar_pdf("PRESUPUESTO ESTIMADO DE OBRA"), ln=True)

        pdf.set_xy(x_txt, y_header + 6)
        pdf.set_font("Helvetica", "B", 9)
        pdf.set_text_color(60, 60, 60)
        linea_estudio = f"{est_nombre}" + (f"  |  {est_prof}" if est_prof else "")
        pdf.cell(0, 4.5, limpiar_pdf(linea_estudio), ln=True)

        pdf.set_xy(x_txt, y_header + 10.5)
        pdf.set_font("Helvetica", "", 8)
        pdf.set_text_color(100, 100, 100)
        linea_sub = f"{est_loc}" + (f"  |  {est_cont}" if est_cont else "")
        pdf.cell(0, 4, limpiar_pdf(linea_sub), ln=True)
        pdf.ln(7 if ruta_logo_usar else 3)
    finally:
        if ruta_logo_temp and os.path.exists(ruta_logo_temp):
            try:
                os.remove(ruta_logo_temp)
            except OSError:
                pass

    pdf.set_font("Helvetica", "", 9)
    pdf.set_text_color(80, 80, 80)
    pdf.cell(0, 5, limpiar_pdf(f"Comitente / Proyecto: {nombre_proyecto}  |  Modalidad: {tipo_obra}"), ln=True)
    pdf.cell(0, 5, limpiar_pdf(f"Sistema Constructivo: {sistema_sel}  |  Calidad: {calidad_sel}  |  Alcance: {modo_alcance}"), ln=True)
    ref_cac_txt = f"  |  Índice CAC Ref.: {indice_cac:,.2f}".replace(",", ".") if indice_cac > 0 else ""
    pdf.cell(
        0, 5,
        limpiar_pdf(f"Fecha: {date.today().strftime('%d/%m/%Y')}  |  Cotización USD Ref.: {formato_ars(tipo_cambio)}{ref_cac_txt}"),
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
    pdf.cell(38, 8, limpiar_pdf(f"Cubierta/Techo: {m2_techo:.2f} m2"), border=1, fill=True, align="C")
    pdf.cell(38, 8, limpiar_pdf(f"Validez: {est_validez[:16]}"), border=1, fill=True, align="C")
    pdf.cell(72, 8, limpiar_pdf(f"Costo/m2: {formato_ars(costo_m2_ars)} ({formato_usd(costo_m2_usd)})"), border=1, fill=True, align="C", ln=True)
    pdf.ln(4)

    pdf.set_font("Helvetica", "B", 11)
    pdf.set_text_color(20, 45, 76)
    pdf.cell(0, 7, limpiar_pdf("1. Composición General del Costo (ARS y USD)"), ln=True)

    pdf.set_text_color(0, 0, 0)
    lineas_resumen = [
        ("Materiales de obra", total_mat),
        ("Mano de Obra por gremios", total_mo),
        ("Rubros con provisión y colocación (Llave en mano)", total_mixto),
        (f"Adicional por Ampliación / Empalme ({ampliacion_pct:.1f}%)", monto_ampliacion),
        ("SUBTOTAL DIRECTO DE RUBROS", subtotal_unificada),
        (f"Desperdicio técnico de materiales ({desperdicio_pct:.1f}%)", monto_desperdicio),
        (f"Gastos generales y operativos de obra ({otros_gastos_pct:.1f}%)", monto_otros_gastos),
        (f"Previsión para imprevistos ({imprevistos_pct:.1f}%)", monto_imprevistos),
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
    pdf.cell(30, 6.5, "Equiv. USD", border=1, fill=True, align="R", ln=True)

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
    pdf.cell(0, 7, limpiar_pdf("3. Desglose por Rubro Activo ($ y USD)"), ln=True)

    pdf.set_fill_color(30, 64, 100)
    pdf.set_text_color(255, 255, 255)
    pdf.set_font("Helvetica", "B", 8.2)
    pdf.cell(75, 6.5, "Rubro", border=1, fill=True)
    pdf.cell(18, 6.5, "%", border=1, fill=True, align="C")
    pdf.cell(32, 6.5, "USD/m2", border=1, fill=True, align="R")
    pdf.cell(35, 6.5, "Subtotal ($)", border=1, fill=True, align="R")
    pdf.cell(30, 6.5, "Equiv. USD", border=1, fill=True, align="R", ln=True)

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
            pdf.cell(105, 6, limpiar_pdf(f"Derechos Municipales y Aportes Colegiales ({tramites_pct:.1f}%)"), border=1)
            pdf.cell(45, 6, formato_ars(monto_tramites), border=1, align="R")
            pdf.cell(40, 6, formato_usd(monto_tramites / tipo_cambio), border=1, align="R", ln=True)

        pdf.set_font("Helvetica", "B", 9.5)
        pdf.set_fill_color(215, 232, 247)
        pdf.cell(105, 7.5, limpiar_pdf("INVERSIÓN TOTAL ESTIMADA"), border=1, fill=True)
        pdf.cell(45, 7.5, formato_ars(inversion_total), border=1, fill=True, align="R")
        pdf.cell(40, 7.5, formato_usd(inversion_total / tipo_cambio), border=1, fill=True, align="R", ln=True)

    num_sec = 4

    if datos_comparativa_pdf is not None and not datos_comparativa_pdf["df_tabla"].empty:
        pdf.ln(5)
        pdf.set_font("Helvetica", "B", 11)
        pdf.set_text_color(20, 45, 76)
        pdf.cell(
            0, 7,
            limpiar_pdf(f"{num_sec}. Comparativa de Alternativa: {datos_comparativa_pdf['titulo_a']} vs. {datos_comparativa_pdf['titulo_b']}"),
            ln=True
        )
        num_sec += 1

        pdf.set_fill_color(30, 64, 100)
        pdf.set_text_color(255, 255, 255)
        pdf.set_font("Helvetica", "B", 8)
        pdf.cell(62, 6.5, "Concepto / Etapa", border=1, fill=True)
        pdf.cell(42, 6.5, limpiar_pdf(datos_comparativa_pdf["titulo_a"][:22]), border=1, fill=True, align="R")
        pdf.cell(42, 6.5, limpiar_pdf(datos_comparativa_pdf["titulo_b"][:22]), border=1, fill=True, align="R")
        pdf.cell(44, 6.5, "Diferencia (B - A)", border=1, fill=True, align="R", ln=True)

        pdf.set_text_color(0, 0, 0)
        for _, r_cmp in datos_comparativa_pdf["df_tabla"].iterrows():
            es_tot = "COSTO" in str(r_cmp["Concepto"]).upper()
            pdf.set_font("Helvetica", "B" if es_tot else "", 8)
            pdf.cell(62, 5.8, limpiar_pdf(str(r_cmp["Concepto"])[:34]), border=1)
            pdf.cell(42, 5.8, limpiar_pdf(str(r_cmp["Opción A (USD)"])), border=1, align="R")
            pdf.cell(42, 5.8, limpiar_pdf(str(r_cmp["Opción B (USD)"])), border=1, align="R")
            pdf.cell(44, 5.8, limpiar_pdf(str(r_cmp["Diferencia (USD)"])), border=1, align="R", ln=True)

    if df_flujo_pdf is not None and not df_flujo_pdf.empty:
        pdf.ln(5)
        pdf.set_font("Helvetica", "B", 11)
        pdf.set_text_color(20, 45, 76)
        pdf.cell(0, 7, limpiar_pdf(f"{num_sec}. Cronograma Tentativo de Desembolsos Mensuales"), ln=True)

        pdf.set_fill_color(30, 64, 100)
        pdf.set_text_color(255, 255, 255)
        pdf.set_font("Helvetica", "B", 8)
        pdf.cell(44, 6.5, "Periodo", border=1, fill=True)
        pdf.cell(22, 6.5, "% Mes", border=1, fill=True, align="C")
        pdf.cell(42, 6.5, "Cuota Mensual ($)", border=1, fill=True, align="R")
        pdf.cell(38, 6.5, "Cuota (USD)", border=1, fill=True, align="R")
        pdf.cell(44, 6.5, "Acumulado (USD)", border=1, fill=True, align="R", ln=True)

        pdf.set_text_color(0, 0, 0)
        pdf.set_font("Helvetica", "", 8)
        for _, r_fl in df_flujo_pdf.iterrows():
            pdf.cell(44, 5.6, limpiar_pdf(r_fl["Período"]), border=1)
            pdf.cell(22, 5.6, f"{r_fl['% Mes']:.1f}%", border=1, align="C")
            pdf.cell(42, 5.6, formato_ars(r_fl["Desembolso Mensual ($)"]), border=1, align="R")
            pdf.cell(38, 5.6, formato_usd(r_fl["Desembolso (USD)"]), border=1, align="R")
            pdf.cell(44, 5.6, f"{formato_usd(r_fl['Acumulado (USD)'])} ({r_fl['% Acumulado']:.0f}%)", border=1, align="R", ln=True)

    pdf.ln(4)
    pdf.set_font("Helvetica", "I", 7.8)
    pdf.set_text_color(100, 100, 100)
    nota_pie = (
        f"Validez de la estimación: {est_validez}. Presupuesto técnico orientativo elaborado por {est_nombre} "
        f"sobre cómputo paramétrico y precios de referencia para {est_loc} (TC Ref.: {formato_ars(tipo_cambio)})."
    )
    pdf.multi_cell(0, 3.8, limpiar_pdf(nota_pie))

    return exportar_bytes_pdf(pdf)


def generar_excel_export(
    df_etapas: pd.DataFrame,
    df_rubros: pd.DataFrame,
    df_detalle: pd.DataFrame,
    lista_resumen: list,
    df_comparativa: pd.DataFrame = None,
    df_flujo: pd.DataFrame = None
) -> bytes:
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df_info = pd.DataFrame(lista_resumen, columns=["Concepto / Parámetro", "Valor"])
        df_info.to_excel(writer, sheet_name="Resumen_Ejecutivo", index=False, startrow=0)
        df_etapas.to_excel(writer, sheet_name="Resumen_Ejecutivo", index=False, startrow=len(df_info) + 2)
        df_rubros.to_excel(writer, sheet_name="Por_Rubro", index=False)
        df_detalle.to_excel(writer, sheet_name="Computo_Detallado", index=False)
        if df_comparativa is not None and not df_comparativa.empty:
            df_comparativa.to_excel(writer, sheet_name="Comparativa_AB", index=False)
        if df_flujo is not None and not df_flujo.empty:
            df_flujo.drop(columns=["Orden"], errors="ignore").to_excel(writer, sheet_name="Flujo_Inversion", index=False)
    return buffer.getvalue()


# =====================================================================
# EJECUCIÓN DE LOGIN OBLIGATORIO POR ESTUDIO (ETAPA 3)
# =====================================================================
ficha_usuario, catalogo_usuarios, usa_auth_fallback = exigir_autenticacion()
es_admin = (ficha_usuario.get("rol") == "admin")
plan_usuario = ficha_usuario.get("plan", "Pro")
es_plan_pro = es_admin or (limpiar_clave(plan_usuario) in ("pro", "full", "empresa", "premium"))
dias_licencia = dias_para_vencimiento(ficha_usuario.get("vencimiento", "2099-12-31"))

sheet_id_maestro = obtener_gsheet_id_maestro()

# =====================================================================
# BARRA LATERAL: SESIÓN DEL ESTUDIO, MARCA BLANCA, CALIBRACIÓN Y ADMIN
# =====================================================================
with st.sidebar:
    # Bloque de Cuenta Activa y Suscripción
    st.caption(f"👤 Cuenta: **`{ficha_usuario['username']}`**  |  Plan: **`{plan_usuario}`**")
    if dias_licencia is not None:
        if dias_licencia <= 7:
            st.warning(f"⏳ Tu suscripción vence en **{dias_licencia} días** ({ficha_usuario['vencimiento']}).")
        else:
            st.caption(f"✅ Licencia activa hasta: `{ficha_usuario['vencimiento']}`")

    if st.button("🚪 Cerrar Sesión", use_container_width=True):
        st.session_state.pop("auth_user", None)
        st.session_state.pop("proyecto_importado", None)
        st.rerun()

    st.divider()

    # Identidad Marca Blanca precargada con los datos de la suscripción del Estudio
    logo_custom_bytes = None
    logo_custom_ext = "png"

    with st.expander("🏛️ Mi Estudio (Marca Blanca)", expanded=False):
        proj_cfg_prev = st.session_state.get("proyecto_importado", {}).get("estudio", {})
        est_nombre = st.text_input(
            "Nombre del Estudio",
            value=proj_cfg_prev.get("nombre_estudio", ficha_usuario["nombre_estudio"]),
            key=f"est_nom_{ficha_usuario['username']}"
        )
        est_prof = st.text_input(
            "Profesional / Matrícula",
            value=proj_cfg_prev.get("profesional", ficha_usuario["profesional"]),
            placeholder="Ej: Arq. Juan Pérez — Mat. CAPSF 12345",
            key=f"est_prof_{ficha_usuario['username']}"
        )
        est_loc = st.text_input(
            "Localidad / Región",
            value=proj_cfg_prev.get("localidad", ficha_usuario["localidad"]),
            key=f"est_loc_{ficha_usuario['username']}"
        )
        est_cont = st.text_input(
            "Teléfono / Email / Instagram",
            value=proj_cfg_prev.get("contacto", ficha_usuario["contacto"]),
            placeholder="Ej: @estudio.arq | 3493-000000",
            key=f"est_cont_{ficha_usuario['username']}"
        )
        est_validez = st.text_input(
            "Validez del Presupuesto",
            value=proj_cfg_prev.get("validez", ficha_usuario["validez"]),
            key=f"est_val_{ficha_usuario['username']}"
        )
        logo_subido = st.file_uploader("Logo del Estudio (PNG o JPG)", type=["png", "jpg", "jpeg"])
        ocultar_banner_default = st.checkbox(
            "Usar cabecera limpia del estudio",
            value=True if not es_admin else bool(logo_subido is not None)
        )

    if logo_subido is not None:
        logo_custom_bytes = logo_subido.getvalue()
        logo_custom_ext = logo_subido.name.rsplit(".", 1)[-1].lower()
        st.image(logo_custom_bytes, width=160)
    elif es_admin and os.path.exists("logo.png"):
        st.image("logo.png", width=155)

    perfil_estudio = {
        "nombre_estudio": est_nombre.strip(),
        "profesional": est_prof.strip(),
        "localidad": est_loc.strip(),
        "contacto": est_cont.strip(),
        "validez": est_validez.strip(),
    }

    # Panel exclusivo para el Administrador de la Plataforma
    if es_admin:
        with st.expander("🔐 Panel Administrador (Licencias)", expanded=False):
            st.caption(f"Estudios registrados en Secrets: **{len(catalogo_usuarios)}**")
            filas_adm = []
            for u_k, u_v in catalogo_usuarios.items():
                d_rest = dias_para_vencimiento(u_v["vencimiento"])
                estado_u = "Inactivo" if not u_v["activo"] else ("Vencido" if (d_rest is not None and d_rest < 0) else "Activo")
                filas_adm.append({
                    "Usuario": u_k,
                    "Estudio": u_v["nombre_estudio"],
                    "Plan": u_v["plan"],
                    "Estado": estado_u,
                    "Vence": u_v["vencimiento"],
                })
            st.dataframe(pd.DataFrame(filas_adm), use_container_width=True, hide_index=True)

            clave_para_hash = st.text_input("Generar hash SHA-256 para clave nueva:", type="password")
            if clave_para_hash:
                h_gen = hashlib.sha256(clave_para_hash.encode("utf-8")).hexdigest()
                st.code(f'clave_sha256 = "{h_gen}"', language="toml")

    st.divider()

    st.subheader("📊 Base de Precios")
    opciones_fuente = ["Base Regional Auditada (En vivo)", "Planilla Propia (.xlsx)"]
    fuente_datos = st.radio("Origen de costos:", opciones_fuente, label_visibility="collapsed")

    defaults_cargados = None
    df_base_cargado = pd.DataFrame()

    try:
        if fuente_datos == "Base Regional Auditada (En vivo)":
            if st.button("🔄 Actualizar Índices y Precios", use_container_width=True):
                cargar_desde_gsheet.clear()
                obtener_dolar_blue_api.clear()
                st.session_state.pop("firma_origen", None)
                st.rerun()
            defaults_cargados, df_base_cargado = cargar_desde_gsheet(sheet_id_maestro)
        else:
            archivo_subido = st.file_uploader("Subí tu planilla .xlsx compatible", type=["xlsx"])
            if archivo_subido is not None:
                defaults_cargados, df_base_cargado = cargar_desde_excel_local(archivo_subido)
            elif es_admin and os.path.exists(ARCHIVO_EXCEL_DEFAULT):
                defaults_cargados, df_base_cargado = cargar_desde_excel_local(ARCHIVO_EXCEL_DEFAULT)
    except Exception as e:
        st.error(f"No se pudo conectar con la base de costos: {e}")
        st.stop()

    if df_base_cargado.empty:
        st.info("Subí una planilla .xlsx compatible o conectá la Base Regional para comenzar.")
        st.stop()

    usd_c34 = defaults_cargados.get("usd_blue_c34", 0.0)
    usd_api_venta, _, fuente_api = obtener_dolar_blue_api()
    if usd_c34 > 100:
        usd_blue_default = usd_c34
        fuente_usd_activa = "Base Regional"
    elif usd_api_venta > 100:
        usd_blue_default = usd_api_venta
        fuente_usd_activa = fuente_api
    else:
        usd_blue_default = 1250.0
        fuente_usd_activa = "Referencia manual"

    st.success(f"💵 **USD Blue:** `{formato_ars(usd_blue_default)}`")
    cac_leido = defaults_cargados.get("indice_cac_actual", 0.0)
    if cac_leido > 0:
        cac_fmt = f"{cac_leido:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
        st.info(f"📈 **Índice CAC:** `{cac_fmt}`")

    with st.expander("🎚️ Calibración de Precios del Estudio", expanded=False):
        st.caption("Ajustá los precios regionales a tus propios corralones o cuadrillas:")
        calib_prev = st.session_state.get("proyecto_importado", {}).get("calibracion", {})
        ajuste_estudio_mat_pct = st.slider(
            "Ajuste Materiales (%)",
            min_value=-30.0,
            max_value=40.0,
            value=float(calib_prev.get("mat_pct", 0.0)),
            step=1.0
        )
        ajuste_estudio_mo_pct = st.slider(
            "Ajuste Mano de Obra (%)",
            min_value=-30.0,
            max_value=40.0,
            value=float(calib_prev.get("mo_pct", 0.0)),
            step=1.0
        )
        plus_mo_calidad_alta_pct = st.number_input(
            "Plus Mano de Obra en Calidad Alta (%)",
            min_value=0.0,
            max_value=100.0,
            value=float(calib_prev.get("plus_mo_alta_pct", 35.0)),
            step=5.0,
            help="En Calidad Alta, suma este porcentaje a todos los ítems cuyo Producto_servicio sea Mano de Obra."
        )
        evitar_doble_mo_aberturas = st.checkbox(
            "Omitir M.O. extra en Aberturas",
            value=bool(calib_prev.get("omitir_mo_abert", False)),
            help="Activalo solo si tus carpinterías ya están cotizadas todas colocadas."
        )

    with st.expander("📐 Honorarios y Aportes", expanded=False):
        hon_prev = st.session_state.get("proyecto_importado", {}).get("honorarios", {})
        incluir_honorarios = st.checkbox(
            "Incluir Honorarios y Derechos",
            value=bool(hon_prev.get("incluir", False))
        )
        if incluir_honorarios:
            honorarios_pct = st.number_input(
                "Honorarios Profesionales (%)",
                0.0, 30.0, float(hon_prev.get("hon_pct", 10.0)), 0.5
            )
            tramites_pct = st.number_input(
                "Derechos Municipales y Aportes (%)",
                0.0, 15.0, float(hon_prev.get("tram_pct", 3.0)), 0.5
            )
        else:
            honorarios_pct = 0.0
            tramites_pct = 0.0

    st.divider()
    st.subheader("💾 Gestión de Proyectos")
    archivo_json_cargado = st.file_uploader("Abrir proyecto guardado (.json)", type=["json"])
    if archivo_json_cargado is not None:
        firma_json = f"{archivo_json_cargado.name}_{archivo_json_cargado.size}"
        if st.session_state.get("ultimo_json_cargado") != firma_json:
            try:
                datos_proj = json.loads(archivo_json_cargado.getvalue().decode("utf-8"))
                st.session_state["proyecto_importado"] = datos_proj
                st.session_state["ultimo_json_cargado"] = firma_json
                st.session_state["version_proyecto"] = st.session_state.get("version_proyecto", 0) + 1
                st.session_state["ediciones_pendientes_json"] = datos_proj.get("ediciones_matriz", [])
                st.rerun()
            except Exception as err_j:
                st.error(f"Archivo de proyecto inválido: {err_j}")

    if "proyecto_importado" in st.session_state:
        if st.button("🧹 Nuevo Proyecto (Restaurar base)", use_container_width=True):
            st.session_state.pop("proyecto_importado", None)
            st.session_state.pop("ultimo_json_cargado", None)
            st.session_state["df_edit"] = df_base_cargado.copy()
            st.session_state["version_proyecto"] = st.session_state.get("version_proyecto", 0) + 1
            st.rerun()

ver_proj = st.session_state.get("version_proyecto", 0)
firma_origen = (
    f"{ficha_usuario['username']}_{fuente_datos}_{len(df_base_cargado)}_"
    f"{defaults_cargados.get('indice_cac_actual', 0)}_{defaults_cargados.get('Baños', 0)}_"
    f"{defaults_cargados.get('M2 de Pb', 0)}_{defaults_cargados.get('M2 de Pa', 0)}_v{ver_proj}"
)
if st.session_state.get("firma_origen") != firma_origen:
    st.session_state["firma_origen"] = firma_origen
    df_inicial = df_base_cargado.copy()
    ediciones_json = st.session_state.pop("ediciones_pendientes_json", [])
    if ediciones_json:
        for item_ed in ediciones_json:
            f_id = item_ed.get("Fila")
            if f_id in df_inicial["Fila"].values:
                if "Incidencia" in item_ed:
                    df_inicial.loc[df_inicial["Fila"] == f_id, "Incidencia"] = float(item_ed["Incidencia"])
                if "Precio Base ($)" in item_ed:
                    df_inicial.loc[df_inicial["Fila"] == f_id, "Precio Base ($)"] = float(item_ed["Precio Base ($)"])
    st.session_state["df_edit"] = df_inicial

df_work = st.session_state["df_edit"].copy()
proj_imp = st.session_state.get("proyecto_importado", {})
params_imp = proj_imp.get("parametros", {})
planif_imp = proj_imp.get("planificacion", {})

# =====================================================================
# CABECERA PRINCIPAL
# =====================================================================
if es_admin and os.path.exists("banner.jpg") and not ocultar_banner_default:
    st.image("banner.jpg", use_container_width=True)

titulo_cabecera = perfil_estudio["nombre_estudio"] or "Presupuesto Estimado de Obra"
sub_cabecera = [x for x in [perfil_estudio["profesional"], perfil_estudio["localidad"]] if x]
st.markdown(f"### 🏛️ {titulo_cabecera} — Presupuestador de Obra")
st.caption(
    "  |  ".join(sub_cabecera)
    + "  —  Base Regional Auditada (Índice CAC + Cotización USD Blue en tiempo real)"
)

# =====================================================================
# PARÁMETROS GENERALES DEL PROYECTO
# =====================================================================
with st.container(border=True):
    hay_amp_dg = bool(defaults_cargados.get("amp_pb_activa") or defaults_cargados.get("amp_pa_activa"))
    opciones_mod = ["Casa desde 0", "Ampliación", "Refacción"]
    mod_default = params_imp.get("tipo_obra", "Ampliación" if hay_amp_dg else "Casa desde 0")
    idx_mod = opciones_mod.index(mod_default) if mod_default in opciones_mod else 0

    col_t1, col_t2 = st.columns([1.3, 1.7])
    with col_t1:
        tipo_obra = st.radio(
            "Modalidad de Obra",
            opciones_mod,
            index=idx_mod,
            horizontal=True,
            key=f"rad_mod_{firma_origen}"
        )
    with col_t2:
        nombre_sug = params_imp.get("nombre_proyecto") or (
            "Vivienda Unifamiliar" if tipo_obra == "Casa desde 0"
            else ("Ampliación de Vivienda" if tipo_obra == "Ampliación" else "Refacción Integral")
        )
        nombre_proyecto = st.text_input("Comitente / Nombre del Proyecto", value=nombre_sug, key=f"txt_nom_{firma_origen}")

    lista_sistemas = sorted(df_work["Tipo Construcción"].unique().tolist())
    lista_calidades = sorted(df_work["Calidad"].unique().tolist())

    sis_target = params_imp.get("sistema_sel", defaults_cargados["tipo_construccion"])
    cal_target = params_imp.get("calidad_sel", defaults_cargados["calidad"])
    alc_opciones = ["Obra Completa (Mat. + M.O.)", "Solo Materiales", "Solo Mano de Obra"]
    alc_target = params_imp.get("modo_alcance", alc_opciones[0])

    f1, f2, f3, f4 = st.columns(4)
    with f1:
        idx_s = lista_sistemas.index(sis_target) if sis_target in lista_sistemas else 0
        sistema_sel = st.selectbox("Sistema Constructivo (Escenario A)", lista_sistemas, index=idx_s, key=f"sel_sis_{firma_origen}")
    with f2:
        idx_c = lista_calidades.index(cal_target) if cal_target in lista_calidades else 0
        calidad_sel = st.selectbox("Nivel de Terminación / Calidad (A)", lista_calidades, index=idx_c, key=f"sel_cal_{firma_origen}")
    with f3:
        idx_a = alc_opciones.index(alc_target) if alc_target in alc_opciones else 0
        modo_alcance = st.selectbox("Alcance a Cotizar", alc_opciones, index=idx_a, key=f"sel_alc_{firma_origen}")
    with f4:
        tipo_cambio = st.number_input(
            "Cotización USD Blue ($/USD)",
            min_value=1.0,
            value=float(usd_blue_default),
            step=5.0,
            help=f"Actualizado automáticamente ({fuente_usd_activa}). Podés ajustarlo para simular escenarios."
        )

    m1, m2, m3, m4, m5 = st.columns(5)
    with m1:
        m2_pb = st.number_input(
            "M² Planta Baja",
            min_value=0.0,
            value=float(params_imp.get("m2_pb", defaults_cargados["M2 de Pb"])),
            step=1.0,
            key=f"num_pb_{firma_origen}"
        )
    with m2:
        m2_pa = st.number_input(
            "M² Planta Alta",
            min_value=0.0,
            value=float(params_imp.get("m2_pa", defaults_cargados["M2 de Pa"])),
            step=1.0,
            key=f"num_pa_{firma_origen}"
        )
    with m3:
        m2_techo = st.number_input(
            "M² Cubierta / Techo",
            min_value=0.0,
            value=float(params_imp.get("m2_techo", defaults_cargados["M2 de Techo"])),
            step=1.0,
            key=f"num_techo_{firma_origen}"
        )
    with m4:
        infl_init = min(max(float(defaults_cargados["inflacion_pct"]), 0.0), 5000.0)
        inflacion_pct = st.number_input(
            "Variación CAC Acumulada (%)",
            min_value=0.0,
            max_value=5000.0,
            value=infl_init,
            step=0.05,
            format="%.2f",
            help="Variación automática entre el CAC base de la matriz y el último índice CAC publicado."
        )
    with m5:
        imp_def = float(params_imp.get("imprevistos_pct", 10.0 if tipo_obra == "Refacción" else 0.0))
        imprevistos_pct = st.number_input(
            "Imprevistos (%)",
            min_value=0.0,
            max_value=50.0,
            value=imp_def,
            step=1.0,
            key=f"num_imp_{tipo_obra}_{firma_origen}"
        )

    fa1, fa2, fa3, fa4, fa5 = st.columns([1, 1, 1.2, 1.2, 1.2])
    es_casa_nueva = (tipo_obra == "Casa desde 0")
    with fa1:
        def_amp_pb = False if es_casa_nueva else bool(
            params_imp.get(
                "amp_pb_ui",
                bool(defaults_cargados.get("amp_pb_activa", False))
                or (tipo_obra == "Ampliación" and m2_pb > 0 and not hay_amp_dg)
            )
        )
        amp_pb_ui = st.checkbox(
            "Ampliación en PB",
            value=def_amp_pb,
            disabled=es_casa_nueva,
            key=f"chk_amp_pb_{tipo_obra}_{firma_origen}"
        )
    with fa2:
        def_amp_pa = False if es_casa_nueva else bool(
            params_imp.get(
                "amp_pa_ui",
                bool(defaults_cargados.get("amp_pa_activa", False))
                or (tipo_obra == "Ampliación" and m2_pa > 0 and not hay_amp_dg)
            )
        )
        amp_pa_ui = st.checkbox(
            "Ampliación en PA",
            value=def_amp_pa,
            disabled=es_casa_nueva,
            key=f"chk_amp_pa_{tipo_obra}_{firma_origen}"
        )
    with fa3:
        ampliacion_pct = st.number_input(
            "Recargo Empalme Amp. (%)",
            min_value=0.0,
            max_value=100.0,
            value=float(params_imp.get("ampliacion_pct", defaults_cargados.get("ampliacion_pct", 15.0))),
            step=0.5,
            disabled=es_casa_nueva,
            key=f"num_amppct_{firma_origen}"
        )
    with fa4:
        desperdicio_pct = st.number_input(
            "Desperdicio Materiales (%)",
            min_value=0.0,
            max_value=50.0,
            value=float(params_imp.get("desperdicio_pct", defaults_cargados.get("desperdicio_pct", 4.0))),
            step=0.5,
            key=f"num_desp_{firma_origen}"
        )
    with fa5:
        otros_gastos_pct = st.number_input(
            "Gastos Generales Obra (%)",
            min_value=0.0,
            max_value=50.0,
            value=float(params_imp.get("otros_gastos_pct", defaults_cargados.get("otros_gastos_pct", 2.0))),
            step=0.5,
            key=f"num_otros_{firma_origen}"
        )

    if amp_pa_ui and not amp_pb_ui:
        st.caption(
            "ℹ️ **Ampliación sobre Planta Baja existente:** el rubro **Entrepiso** se excluye automáticamente del cómputo."
        )

# =====================================================================
# AMBIENTES, EXTERIORES Y ABERTURAS
# =====================================================================
col_exp1, col_exp2 = st.columns(2)

with col_exp1:
    with st.expander("📐 Ambientes, Demoliciones y Exteriores", expanded=False):
        v1, v2 = st.columns(2)
        with v1:
            banos = st.number_input(
                "Baños (cantidad)",
                min_value=0,
                value=int(round(params_imp.get("banos", defaults_cargados["Baños"]))),
                step=1,
                key=f"w_banos_{firma_origen}"
            )
            m2_cocina = st.number_input(
                "Amoblamiento / Mesada Cocina (ml)",
                min_value=0.0,
                value=float(params_imp.get("m2_cocina", defaults_cargados["M2_Cocina"])),
                step=0.5,
                key=f"w_cocina_{firma_origen}"
            )
            m_escalera = st.number_input(
                "Escalera (m² / desarrollo)",
                min_value=0.0,
                value=float(params_imp.get("m_escalera", defaults_cargados["M_Escalera"])),
                step=0.25,
                key=f"w_escalera_{firma_origen}"
            )
            parrilla = st.number_input(
                "Parrilla / Asador (unidades)",
                min_value=0,
                value=int(round(params_imp.get("parrilla", defaults_cargados["Parrilla"]))),
                step=1,
                key=f"w_parrilla_{firma_origen}"
            )
            m2_demolicion = st.number_input(
                "Demolición de Muros (m²)",
                min_value=0.0,
                value=float(params_imp.get("m2_demolicion", defaults_cargados["M2_Demolicion"])),
                step=0.5,
                key=f"w_demol_{firma_origen}"
            )
        with v2:
            m_cerco = st.number_input(
                "Cerco Perimetral (ml)",
                min_value=0.0,
                value=float(params_imp.get("m_cerco", defaults_cargados["M_Cerco"])),
                step=1.0,
                key=f"w_cerco_{firma_origen}"
            )
            m2_pileta = st.number_input(
                "Piscina / Pileta (m²)",
                min_value=0.0,
                value=float(params_imp.get("m2_pileta", defaults_cargados["M2_Pileta"])),
                step=1.0,
                key=f"w_pileta_{firma_origen}"
            )
            m2_parquizado = st.number_input(
                "Parquizado / Exterior (m²)",
                min_value=0.0,
                value=float(params_imp.get("m2_parquizado", defaults_cargados["M2_Parquizado"])),
                step=1.0,
                key=f"w_parq_{firma_origen}"
            )
            hogar_leno = st.number_input(
                "Hogar a Leña (unidades)",
                min_value=0,
                value=int(round(params_imp.get("hogar_leno", defaults_cargados["Hogar_leño"]))),
                step=1,
                key=f"w_hogar_{firma_origen}"
            )

with col_exp2:
    with st.expander("🪟 Planilla de Carpinterías / Aberturas", expanded=False):
        ocultar_abert_cero = st.checkbox("Ocultar tipologías en 0", value=True)
        df_base_abert_sel = seleccionar_filas_con_fallback_calidad(
            df_source=df_work[df_work["Es_Abertura_Real"]],
            sistema=sistema_sel,
            calidad=calidad_sel,
            rubros_activos=df_work["Rubro"].unique().tolist()
        )
        df_abert_all = df_base_abert_sel[["Fila", "Material", "Tipologia_Key", "Unidad", "Abert_Cant_Xls", "Abert_M2_Xls"]].copy()

        abert_guardadas = proj_imp.get("aberturas", {})
        if abert_guardadas and not df_abert_all.empty:
            for idx_ab, r_ab in df_abert_all.iterrows():
                mat_key = r_ab["Material"]
                t_key = r_ab["Tipologia_Key"]
                item_g = abert_guardadas.get(mat_key) or abert_guardadas.get(t_key)
                if item_g:
                    df_abert_all.at[idx_ab, "Abert_Cant_Xls"] = float(item_g.get("cant", r_ab["Abert_Cant_Xls"]))
                    df_abert_all.at[idx_ab, "Abert_M2_Xls"] = float(item_g.get("m2", r_ab["Abert_M2_Xls"]))

        if df_abert_all.empty:
            st.caption("No hay carpinterías parametrizadas para esta combinación.")
            aberturas_por_clave, estado_aberturas_export = {}, {}
        else:
            aberturas_por_clave = {
                r_ab["Tipologia_Key"]: {"cant": float(r_ab["Abert_Cant_Xls"]), "m2": float(r_ab["Abert_M2_Xls"])}
                for _, r_ab in df_abert_all.iterrows()
            }
            mapa_fila_a_tkey = dict(zip(df_abert_all["Fila"], df_abert_all["Tipologia_Key"]))
            mapa_fila_a_nombre = dict(zip(df_abert_all["Fila"], df_abert_all["Material"]))

            df_abert_vis = (
                df_abert_all[(df_abert_all["Abert_Cant_Xls"] > 0) | (df_abert_all["Abert_M2_Xls"] > 0)].copy()
                if ocultar_abert_cero
                else df_abert_all.copy()
            )

            if df_abert_vis.empty:
                st.caption("Todas las tipologías están en 0. Destildá 'Ocultar tipologías en 0' para incorporarlas.")
            else:
                df_abert_ed = st.data_editor(
                    df_abert_vis[["Fila", "Material", "Unidad", "Abert_Cant_Xls", "Abert_M2_Xls"]].rename(
                        columns={"Abert_Cant_Xls": "Unidades", "Abert_M2_Xls": "M² Totales"}
                    ),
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
                    tk = mapa_fila_a_tkey[r_ab["Fila"]]
                    aberturas_por_clave[tk] = {"cant": float(r_ab["Unidades"]), "m2": float(r_ab["M² Totales"])}

            estado_aberturas_export = {
                mapa_fila_a_nombre[f_id]: aberturas_por_clave[mapa_fila_a_tkey[f_id]]
                for f_id in mapa_fila_a_tkey
            }

# =====================================================================
# FILTRO DE RUBROS EN MODO REFACCIÓN
# =====================================================================
todos_los_rubros = df_work["Rubro"].unique().tolist()
if tipo_obra in ("Casa desde 0", "Ampliación"):
    rubros_activos = todos_los_rubros
else:
    with st.expander("🔨 Selección de Rubros para Refacción", expanded=True):
        excluidos_sug = [r for r in todos_los_rubros if any(k in limpiar_clave(r) for k in ["cimiento", "estructura", "pileta", "parquiz", "cerco"])]
        default_ref = params_imp.get("rubros_activos") or [r for r in todos_los_rubros if r not in excluidos_sug]
        default_ref = [r for r in default_ref if r in todos_los_rubros]
        rubros_activos = st.multiselect("Rubros que intervienen en la refacción:", todos_los_rubros, default=default_ref)

# =====================================================================
# CÁLCULO DEL ESCENARIO PRINCIPAL (ESCENARIO A)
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

res_a = ejecutar_motor_presupuesto(
    df_source=df_work,
    sistema=sistema_sel,
    calidad=calidad_sel,
    rubros_activos=rubros_activos,
    modo_alcance=modo_alcance,
    evitar_doble_mo_aberturas=evitar_doble_mo_aberturas,
    valores_espaciales=valores_espaciales,
    aberturas_por_clave=aberturas_por_clave,
    inflacion_pct=inflacion_pct,
    ajuste_mat_pct=ajuste_estudio_mat_pct,
    ajuste_mo_pct=ajuste_estudio_mo_pct,
    plus_mo_alta_pct=plus_mo_calidad_alta_pct,
    tipo_cambio=tipo_cambio,
    es_casa_nueva=es_casa_nueva,
    amp_pb_ui=amp_pb_ui,
    amp_pa_ui=amp_pa_ui,
    ampliacion_pct=ampliacion_pct,
    desperdicio_pct=desperdicio_pct,
    otros_gastos_pct=otros_gastos_pct,
    imprevistos_pct=imprevistos_pct,
    honorarios_pct=honorarios_pct,
    tramites_pct=tramites_pct,
)

df_final = res_a["df_final"]
df_etapas = res_a["df_etapas"]
df_rubros = res_a["df_rubros"]
rubros_heredados_media = res_a["rubros_heredados_media"]
rubros_heredados_sistema = res_a["rubros_heredados_sistema"]
total_mat_base = res_a["total_mat_base"]
total_mo_base = res_a["total_mo_base"]
total_mixto_base = res_a["total_mixto_base"]
monto_ampliacion = res_a["monto_ampliacion"]
subtotal_directo_rubros = res_a["subtotal_directo"]
monto_desperdicio = res_a["monto_desperdicio"]
monto_otros_gastos = res_a["monto_otros_gastos"]
monto_imprevistos = res_a["monto_imprevistos"]
costo_obra = res_a["costo_obra"]
monto_honorarios = res_a["monto_honorarios"]
monto_tramites = res_a["monto_tramites"]
inversion_total = res_a["inversion_total"]

m2_cubiertos = m2_pb + m2_pa
m2_div = m2_cubiertos if m2_cubiertos > 0 else 1.0
factor_infl = 1.0 + (inflacion_pct / 100.0)

notas_herencia = []
if limpiar_clave(calidad_sel) == "alta":
    notas_herencia.append(f"**+{plus_mo_calidad_alta_pct:.0f}%** en Mano de Obra por Calidad Alta")
    if rubros_heredados_media:
        notas_herencia.append(f"base de Calidad Media en {len(rubros_heredados_media)} rubros de calidad única")
if rubros_heredados_sistema:
    notas_herencia.append(f"{len(rubros_heredados_sistema)} rubros comunes compartidos con Tradicional")
if notas_herencia:
    st.caption("✨ **Criterio activo:** " + "  |  ".join(notas_herencia) + ".")

# =====================================================================
# PESTAÑAS DE TRABAJO
# =====================================================================
tab_resumen, tab_comparador, tab_flujo, tab_computo, tab_editor = st.tabs([
    "🏛️ Presentación Cliente",
    "⚖️ Comparador Escenarios A/B",
    "📅 Curva de Inversión Mensual",
    "📋 Cómputo Técnico Detallado",
    "✏️ Ajuste de Precios e Incidencias"
])

sistema_b = sistema_sel
calidad_b = calidad_sel
titulo_esc_a = f"{sistema_sel} ({calidad_sel})"
titulo_esc_b = f"{sistema_b} ({calidad_b})"
df_tabla_comp_ab = pd.DataFrame()
plazo_meses = int(planif_imp.get("plazo_meses", 8 if m2_cubiertos <= 100 else 10))
anticipo_acopio_pct = float(planif_imp.get("anticipo_acopio_pct", 15.0))
df_flujo_calc = pd.DataFrame()

with tab_comparador:
    if not es_plan_pro:
        st.info(
            f"🔒 El **Comparador de Escenarios A/B** está disponible en el **Plan Pro**. "
            f"Solicitá la actualización de tu suscripción a **{obtener_contacto_soporte()}**."
        )
    else:
        st.subheader("⚖️ Comparativa Técnica y Económica de Alternativas (Mismos m² y Ambientes)")
        st.caption(
            "Compará instantáneamente cuánto varía la obra al cambiar **Sistema Constructivo** o **Nivel de Calidad** "
            "(conservando instalaciones, terminaciones y exteriores comunes, herencia de Calidad Media y +35% en M.O. Alta)."
        )

        otras_cal = [c for c in lista_calidades if c != calidad_sel]
        def_sis_b = planif_imp.get("sistema_b") or sistema_sel
        def_cal_b = planif_imp.get("calidad_b") or (otras_cal[0] if otras_cal else calidad_sel)

        cb1, cb2, cb3 = st.columns([1.2, 1.2, 1.6])
        with cb1:
            idx_sb = lista_sistemas.index(def_sis_b) if def_sis_b in lista_sistemas else 0
            sistema_b = st.selectbox("Sistema Constructivo (Escenario B)", lista_sistemas, index=idx_sb, key=f"sb_{firma_origen}")
        with cb2:
            idx_cb = lista_calidades.index(def_cal_b) if def_cal_b in lista_calidades else 0
            calidad_b = st.selectbox("Nivel de Calidad (Escenario B)", lista_calidades, index=idx_cb, key=f"cb_{firma_origen}")
        with cb3:
            st.info(f"**Escenario A (Actual):** `{sistema_sel} — {calidad_sel}`\n\n**Escenario B (Alternativa):** `{sistema_b} — {calidad_b}`")

        res_b = ejecutar_motor_presupuesto(
            df_source=df_work,
            sistema=sistema_b,
            calidad=calidad_b,
            rubros_activos=rubros_activos,
            modo_alcance=modo_alcance,
            evitar_doble_mo_aberturas=evitar_doble_mo_aberturas,
            valores_espaciales=valores_espaciales,
            aberturas_por_clave=aberturas_por_clave,
            inflacion_pct=inflacion_pct,
            ajuste_mat_pct=ajuste_estudio_mat_pct,
            ajuste_mo_pct=ajuste_estudio_mo_pct,
            plus_mo_alta_pct=plus_mo_calidad_alta_pct,
            tipo_cambio=tipo_cambio,
            es_casa_nueva=es_casa_nueva,
            amp_pb_ui=amp_pb_ui,
            amp_pa_ui=amp_pa_ui,
            ampliacion_pct=ampliacion_pct,
            desperdicio_pct=desperdicio_pct,
            otros_gastos_pct=otros_gastos_pct,
            imprevistos_pct=imprevistos_pct,
            honorarios_pct=honorarios_pct,
            tramites_pct=tramites_pct,
        )

        costo_b = res_b["costo_obra"]
        dif_ars = costo_b - costo_obra
        dif_usd = dif_ars / tipo_cambio
        dif_pct = ((costo_b / costo_obra) - 1.0) * 100.0 if costo_obra > 0 else 0.0

        titulo_esc_a = f"{sistema_sel} ({calidad_sel})"
        titulo_esc_b = f"{sistema_b} ({calidad_b})"

        if round(costo_obra) <= 0 and round(costo_b) <= 0:
            st.warning("Ingresá superficies mayores a 0 para comparar escenarios.")
        else:
            kc1, kc2, kc3 = st.columns(3)
            kc1.metric(
                f"Opción A: {titulo_esc_a}",
                formato_usd(costo_obra / tipo_cambio),
                f"{formato_ars(costo_obra)}  |  {formato_usd((costo_obra / tipo_cambio) / m2_div)}/m²",
                delta_color="off"
            )
            kc2.metric(
                f"Opción B: {titulo_esc_b}",
                formato_usd(costo_b / tipo_cambio),
                f"{formato_ars(costo_b)}  |  {formato_usd((costo_b / tipo_cambio) / m2_div)}/m²",
                delta_color="off"
            )
            signo_pct = "+" if dif_pct > 0 else ""
            kc3.metric(
                "Diferencia (Escenario B vs. A)",
                f"{formato_usd(dif_usd)} ({signo_pct}{dif_pct:.1f}%)",
                f"{formato_ars(dif_ars)} en total",
                delta_color="off"
            )

            mapa_et_a = dict(zip(df_etapas["Etapa"], df_etapas["Subtotal ($)"]))
            mapa_et_b = dict(zip(res_b["df_etapas"]["Etapa"], res_b["df_etapas"]["Subtotal ($)"]))

            filas_cmp = []
            for et in ORDEN_ETAPAS:
                va = mapa_et_a.get(et, 0.0)
                vb = mapa_et_b.get(et, 0.0)
                if round(va) > 0 or round(vb) > 0:
                    d_et = vb - va
                    p_et = ((vb / va) - 1.0) * 100.0 if va > 0 else 0.0
                    filas_cmp.append({
                        "Concepto": f"Etapa: {et}",
                        "Opción A ($)": formato_ars(va),
                        "Opción B ($)": formato_ars(vb),
                        "Opción A (USD)": formato_usd(va / tipo_cambio),
                        "Opción B (USD)": formato_usd(vb / tipo_cambio),
                        "Diferencia (USD)": f"{formato_usd(d_et / tipo_cambio)} ({'+' if p_et > 0 else ''}{p_et:.1f}%)",
                        "USD_A_Num": round(va / tipo_cambio, 0),
                        "USD_B_Num": round(vb / tipo_cambio, 0),
                    })

            fact_a = monto_desperdicio + monto_otros_gastos + monto_imprevistos
            fact_b = res_b["monto_desperdicio"] + res_b["monto_otros_gastos"] + res_b["monto_imprevistos"]
            if round(fact_a) > 0 or round(fact_b) > 0:
                df_f = fact_b - fact_a
                filas_cmp.append({
                    "Concepto": "Desperdicio, Gastos Grales. e Imprevistos",
                    "Opción A ($)": formato_ars(fact_a),
                    "Opción B ($)": formato_ars(fact_b),
                    "Opción A (USD)": formato_usd(fact_a / tipo_cambio),
                    "Opción B (USD)": formato_usd(fact_b / tipo_cambio),
                    "Diferencia (USD)": formato_usd(df_f / tipo_cambio),
                    "USD_A_Num": round(fact_a / tipo_cambio, 0),
                    "USD_B_Num": round(fact_b / tipo_cambio, 0),
                })

            filas_cmp.append({
                "Concepto": "COSTO ESTIMADO DE OBRA",
                "Opción A ($)": formato_ars(costo_obra),
                "Opción B ($)": formato_ars(costo_b),
                "Opción A (USD)": formato_usd(costo_obra / tipo_cambio),
                "Opción B (USD)": formato_usd(costo_b / tipo_cambio),
                "Diferencia (USD)": f"{formato_usd(dif_usd)} ({signo_pct}{dif_pct:.1f}%)",
                "USD_A_Num": round(costo_obra / tipo_cambio, 0),
                "USD_B_Num": round(costo_b / tipo_cambio, 0),
            })

            df_tabla_comp_ab = pd.DataFrame(filas_cmp)
            st.dataframe(
                df_tabla_comp_ab[["Concepto", "Opción A ($)", "Opción B ($)", "Opción A (USD)", "Opción B (USD)", "Diferencia (USD)"]],
                use_container_width=True,
                hide_index=True
            )

            df_chart_ab = df_tabla_comp_ab[df_tabla_comp_ab["Concepto"].str.startswith("Etapa:")].copy()
            if not df_chart_ab.empty:
                df_chart_ab["Etapa"] = df_chart_ab["Concepto"].str.replace("Etapa: ", "", regex=False)
                df_chart_ab = df_chart_ab.set_index("Etapa")[["USD_A_Num", "USD_B_Num"]].rename(
                    columns={"USD_A_Num": f"A: {titulo_esc_a}", "USD_B_Num": f"B: {titulo_esc_b}"}
                )
                st.bar_chart(df_chart_ab, height=260)

            with st.expander("🔎 Ver Matriz Completa de Todos los Sistemas y Calidades Disponibles", expanded=True):
                filas_todas = []
                for s_it in lista_sistemas:
                    for c_it in lista_calidades:
                        r_it = ejecutar_motor_presupuesto(
                            df_source=df_work,
                            sistema=s_it,
                            calidad=c_it,
                            rubros_activos=rubros_activos,
                            modo_alcance=modo_alcance,
                            evitar_doble_mo_aberturas=evitar_doble_mo_aberturas,
                            valores_espaciales=valores_espaciales,
                            aberturas_por_clave=aberturas_por_clave,
                            inflacion_pct=inflacion_pct,
                            ajuste_mat_pct=ajuste_estudio_mat_pct,
                            ajuste_mo_pct=ajuste_estudio_mo_pct,
                            plus_mo_alta_pct=plus_mo_calidad_alta_pct,
                            tipo_cambio=tipo_cambio,
                            es_casa_nueva=es_casa_nueva,
                            amp_pb_ui=amp_pb_ui,
                            amp_pa_ui=amp_pa_ui,
                            ampliacion_pct=ampliacion_pct,
                            desperdicio_pct=desperdicio_pct,
                            otros_gastos_pct=otros_gastos_pct,
                            imprevistos_pct=imprevistos_pct,
                            honorarios_pct=honorarios_pct,
                            tramites_pct=tramites_pct,
                        )
                        if round(r_it["costo_obra"]) > 0:
                            d_vs_a = ((r_it["costo_obra"] / costo_obra) - 1.0) * 100.0 if costo_obra > 0 else 0.0
                            filas_todas.append({
                                "Sistema Constructivo": s_it,
                                "Nivel de Calidad": c_it,
                                "Costo Total ($)": formato_ars(r_it["costo_obra"]),
                                "Costo Total (USD)": formato_usd(r_it["costo_obra"] / tipo_cambio),
                                "Costo / m² (USD)": formato_usd((r_it["costo_obra"] / tipo_cambio) / m2_div, 2),
                                "Vs. Selección Actual": "Actual" if (s_it == sistema_sel and c_it == calidad_sel) else f"{'+' if d_vs_a > 0 else ''}{d_vs_a:.1f}%",
                            })
                if filas_todas:
                    st.dataframe(pd.DataFrame(filas_todas), use_container_width=True, hide_index=True)

with tab_flujo:
    if not es_plan_pro:
        st.info(
            f"🔒 La **Curva de Inversión y Cronograma Mensual** está disponible en el **Plan Pro**. "
            f"Solicitá la actualización de tu suscripción a **{obtener_contacto_soporte()}**."
        )
    else:
        st.subheader("📅 Curva de Inversión y Cronograma Mensual de Desembolsos")
        st.caption(
            "Planificación financiera orientativa a valores constantes de hoy ($ y USD Blue), "
            "distribuyendo cada etapa de obra según su ventana habitual de ejecución."
        )

        plazo_sug = 8 if m2_cubiertos <= 100 else (10 if m2_cubiertos <= 180 else 12)
        cf1, cf2, cf3 = st.columns(3)
        with cf1:
            plazo_meses = st.slider(
                "Plazo Estimado de Ejecución (Meses)",
                min_value=2,
                max_value=24,
                value=int(planif_imp.get("plazo_meses", plazo_sug)),
                step=1
            )
        with cf2:
            anticipo_acopio_pct = st.slider(
                "Anticipo Inicial / Acopio Materiales (%)",
                min_value=0.0,
                max_value=50.0,
                value=float(planif_imp.get("anticipo_acopio_pct", 15.0)),
                step=5.0,
                help="Porcentaje destinado antes del Mes 1 para congelar precios en corralón y aberturas."
            )
        with cf3:
            base_flujo_str = st.radio(
                "Monto a distribuir en el flujo:",
                ["Costo de Obra", "Inversión Total (c/ Honorarios)"] if incluir_honorarios else ["Costo de Obra"],
                horizontal=True
            )

        monto_flujo_total = inversion_total if (incluir_honorarios and "Inversión" in base_flujo_str) else costo_obra
        df_flujo_calc = calcular_curva_inversion(
            df_etapas=df_etapas,
            costo_total_distribuir=monto_flujo_total,
            plazo_meses=plazo_meses,
            anticipo_acopio_pct=anticipo_acopio_pct,
            tipo_cambio=tipo_cambio
        )

        if df_flujo_calc.empty:
            st.warning("No hay costos activos para proyectar el flujo mensual.")
        else:
            df_solo_meses = df_flujo_calc[df_flujo_calc["Orden"] > 0]
            cuota_prom_usd = df_solo_meses["Desembolso (USD)"].mean() if not df_solo_meses.empty else 0.0
            idx_pico = df_solo_meses["Desembolso (USD)"].idxmax() if not df_solo_meses.empty else 0
            mes_pico_lbl = df_flujo_calc.loc[idx_pico, "Período"]
            mes_pico_usd = df_flujo_calc.loc[idx_pico, "Desembolso (USD)"]
            anticipo_usd = (monto_flujo_total * (anticipo_acopio_pct / 100.0)) / tipo_cambio

            kf1, kf2, kf3, kf4 = st.columns(4)
            kf1.metric("Total Planificado", formato_usd(monto_flujo_total / tipo_cambio), formato_ars(monto_flujo_total), delta_color="off")
            kf2.metric("Acopio / Anticipo Inicial", formato_usd(anticipo_usd), f"{anticipo_acopio_pct:.0f}% del total", delta_color="off")
            kf3.metric("Cuota Mensual Promedio", formato_usd(cuota_prom_usd), f"Durante {plazo_meses} meses", delta_color="off")
            kf4.metric("Mes de Mayor Desembolso", formato_usd(mes_pico_usd), f"Pico en {mes_pico_lbl}", delta_color="off")

            g_fl1, g_fl2 = st.columns(2)
            with g_fl1:
                st.markdown("**Desembolso Mensual Estimado (USD Blue)**")
                df_bar_mes = df_flujo_calc.set_index("Período")[["Desembolso (USD)"]]
                st.bar_chart(df_bar_mes, height=250)
            with g_fl2:
                st.markdown("**Curva 'S' de Inversión Acumulada (USD Blue)**")
                df_linea_acum = df_flujo_calc.set_index("Período")[["Acumulado (USD)"]]
                st.line_chart(df_linea_acum, height=250)

            df_flujo_vista = pd.DataFrame({
                "Período": df_flujo_calc["Período"],
                "% del Total": df_flujo_calc["% Mes"].map(lambda x: f"{x:.1f}%"),
                "Obra Gruesa": df_flujo_calc["Obra Gruesa ($)"].apply(lambda x: formato_usd(x / tipo_cambio) if round(x) > 0 else "—"),
                "Instalaciones": df_flujo_calc["Instalaciones ($)"].apply(lambda x: formato_usd(x / tipo_cambio) if round(x) > 0 else "—"),
                "Terminaciones": df_flujo_calc["Terminaciones ($)"].apply(lambda x: formato_usd(x / tipo_cambio) if round(x) > 0 else "—"),
                "Cuota Mensual ($)": df_flujo_calc["Desembolso Mensual ($)"].apply(formato_ars),
                "Cuota Mensual (USD)": df_flujo_calc["Desembolso (USD)"].apply(formato_usd),
                "Acumulado (USD)": df_flujo_calc.apply(lambda r: f"{formato_usd(r['Acumulado (USD)'])} ({r['% Acumulado']:.0f}%)", axis=1),
            })
            st.dataframe(df_flujo_vista, use_container_width=True, hide_index=True)

# =====================================================================
# EMPAQUETADO DEL PROYECTO (.JSON) EN BARRA LATERAL
# =====================================================================
diferencias_edicion = []
if not df_base_cargado.empty:
    comp_ed = df_work[["Fila", "Incidencia", "Precio Base ($)"]].merge(
        df_base_cargado[["Fila", "Incidencia", "Precio Base ($)"]],
        on="Fila",
        suffixes=("_act", "_orig")
    )
    modificados = comp_ed[
        (comp_ed["Incidencia_act"].round(6) != comp_ed["Incidencia_orig"].round(6))
        | (comp_ed["Precio Base ($)_act"].round(2) != comp_ed["Precio Base ($)_orig"].round(2))
    ]
    for _, r_mod in modificados.iterrows():
        diferencias_edicion.append({
            "Fila": int(r_mod["Fila"]),
            "Incidencia": float(r_mod["Incidencia_act"]),
            "Precio Base ($)": float(r_mod["Precio Base ($)_act"]),
        })

paquete_proyecto_json = {
    "fecha_guardado": date.today().isoformat(),
    "usuario_autor": ficha_usuario["username"],
    "estudio": perfil_estudio,
    "calibracion": {
        "mat_pct": ajuste_estudio_mat_pct,
        "mo_pct": ajuste_estudio_mo_pct,
        "plus_mo_alta_pct": plus_mo_calidad_alta_pct,
        "omitir_mo_abert": evitar_doble_mo_aberturas,
    },
    "honorarios": {
        "incluir": incluir_honorarios,
        "hon_pct": honorarios_pct,
        "tram_pct": tramites_pct,
    },
    "planificacion": {
        "sistema_b": sistema_b,
        "calidad_b": calidad_b,
        "plazo_meses": plazo_meses,
        "anticipo_acopio_pct": anticipo_acopio_pct,
    },
    "parametros": {
        "tipo_obra": tipo_obra,
        "nombre_proyecto": nombre_proyecto,
        "sistema_sel": sistema_sel,
        "calidad_sel": calidad_sel,
        "modo_alcance": modo_alcance,
        "m2_pb": m2_pb,
        "m2_pa": m2_pa,
        "m2_techo": m2_techo,
        "imprevistos_pct": imprevistos_pct,
        "amp_pb_ui": amp_pb_ui,
        "amp_pa_ui": amp_pa_ui,
        "ampliacion_pct": ampliacion_pct,
        "desperdicio_pct": desperdicio_pct,
        "otros_gastos_pct": otros_gastos_pct,
        "banos": banos,
        "m2_cocina": m2_cocina,
        "m_escalera": m_escalera,
        "parrilla": parrilla,
        "m2_demolicion": m2_demolicion,
        "m_cerco": m_cerco,
        "m2_pileta": m2_pileta,
        "m2_parquizado": m2_parquizado,
        "hogar_leno": hogar_leno,
        "rubros_activos": rubros_activos,
    },
    "aberturas": estado_aberturas_export,
    "ediciones_matriz": diferencias_edicion,
}

nombre_archivo = re.sub(r"[^a-zA-Z0-9_-]", "_", nombre_proyecto.strip()) or "Proyecto"
with st.sidebar:
    st.download_button(
        "💾 Guardar Proyecto (.json)",
        data=json.dumps(paquete_proyecto_json, ensure_ascii=False, indent=2).encode("utf-8"),
        file_name=f"Proyecto_{nombre_archivo}.json",
        mime="application/json",
        use_container_width=True,
        help="Descargá este archivo para retomar o recalcular el proyecto del cliente más adelante."
    )

# =====================================================================
# PESTAÑA 1: PRESENTACIÓN AL CLIENTE + EXPORTACIÓN PDF / EXCEL
# =====================================================================
with tab_resumen:
    if round(costo_obra) <= 0:
        st.warning("No hay rubros activos mayores a $ 0 con las dimensiones ingresadas.")
    else:
        total_factores_extra = monto_desperdicio + monto_otros_gastos + monto_imprevistos
        if round(total_factores_extra) > 0:
            k1, k2, k3, k4 = st.columns(4)
            k1.metric(
                "Subtotal Directo de Rubros",
                formato_ars(subtotal_directo_rubros),
                f"{formato_usd(subtotal_directo_rubros / tipo_cambio)}",
                delta_color="off"
            )
            detalles_extra = []
            if round(monto_desperdicio) > 0:
                detalles_extra.append(f"Desp.: {formato_ars(monto_desperdicio)}")
            if round(monto_otros_gastos) > 0:
                detalles_extra.append(f"Gastos: {formato_ars(monto_otros_gastos)}")
            if round(monto_imprevistos) > 0:
                detalles_extra.append(f"Imp.: {formato_ars(monto_imprevistos)}")
            k2.metric(
                "Desperdicio y Gastos de Obra",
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
                "Equivalente en USD Blue",
                formato_usd(costo_obra / tipo_cambio),
                f"{formato_usd((costo_obra / m2_div) / tipo_cambio)} / m²",
                delta_color="off"
            )
        else:
            k1, k2, k3 = st.columns(3)
            k1.metric("Costo Estimado de Obra ($)", formato_ars(costo_obra), f"{formato_ars(costo_obra / m2_div)} / m²", delta_color="off")
            k2.metric("Equivalente en USD Blue", formato_usd(costo_obra / tipo_cambio), f"{formato_usd((costo_obra / m2_div) / tipo_cambio)} / m²", delta_color="off")
            k3.metric("Rubros Activos", f"{len(df_rubros)} rubros", f"{len(df_final)} insumos/ítems cotizados", delta_color="off")

        st.subheader("Resumen Ejecutivo de Costos ($ y USD)")
        etiqueta_mo_resumen = (
            f"Mano de Obra por gremios (incluye +{plus_mo_calidad_alta_pct:.0f}% Calidad Alta)"
            if (limpiar_clave(calidad_sel) == "alta" and plus_mo_calidad_alta_pct > 0)
            else "Mano de Obra por gremios"
        )
        filas_comp = [
            ("Materiales de obra", total_mat_base),
            (etiqueta_mo_resumen, total_mo_base),
            ("Rubros Llave en Mano (Provisión + Colocación)", total_mixto_base),
            (f"Adicional por Ampliación / Empalme ({ampliacion_pct:.1f}%)", monto_ampliacion),
            ("SUBTOTAL DIRECTO DE RUBROS", subtotal_directo_rubros),
            (f"Desperdicio técnico de materiales ({desperdicio_pct:.1f}%)", monto_desperdicio),
            (f"Gastos generales de obra ({otros_gastos_pct:.1f}%)", monto_otros_gastos),
            (f"Previsión para imprevistos ({imprevistos_pct:.1f}%)", monto_imprevistos),
            ("COSTO ESTIMADO DE OBRA", costo_obra),
            (f"Honorarios Profesionales ({honorarios_pct:.1f}%)", monto_honorarios),
            (f"Derechos Municipales y Aportes ({tramites_pct:.1f}%)", monto_tramites),
        ]
        if round(monto_honorarios + monto_tramites) > 0:
            filas_comp.append(("INVERSIÓN TOTAL ESTIMADA", inversion_total))

        df_comp_vista = pd.DataFrame([
            {
                "Concepto": nombre_c,
                "Monto ($)": formato_ars(val_c),
                "Equivalente (USD)": formato_usd(val_c / tipo_cambio),
                "$/m² Cub.": formato_ars(val_c / m2_div),
                "USD / m²": formato_usd((val_c / m2_div) / tipo_cambio, 2),
            }
            for nombre_c, val_c in filas_comp
            if round(val_c) > 0
        ])
        st.dataframe(df_comp_vista, use_container_width=True, hide_index=True)

        col_g1, col_g2 = st.columns([1.15, 1])
        with col_g1:
            st.subheader("Distribución por Etapas")
            df_et_vista = df_etapas.copy()
            df_et_vista["%"] = df_et_vista["Incidencia (%)"].map(lambda x: f"{x:.1f}%")
            df_et_vista["USD/m²"] = (df_et_vista["Subtotal (USD Blue)"] / m2_div).apply(lambda x: formato_usd(x, 2))
            df_et_vista["Subtotal ($)"] = df_et_vista["Subtotal ($)"].apply(formato_ars)
            df_et_vista["Equiv. (USD)"] = df_et_vista["Subtotal (USD Blue)"].apply(formato_usd)
            st.dataframe(
                df_et_vista[["Etapa", "%", "Subtotal ($)", "Equiv. (USD)", "USD/m²"]],
                use_container_width=True,
                hide_index=True
            )

        with col_g2:
            st.subheader("Incidencia por Etapa (USD)")
            st.bar_chart(df_etapas.set_index("Etapa")["Subtotal (USD Blue)"], height=235)

        st.subheader("Desglose por Rubro Activo ($ y USD)")
        df_rub_vista = df_rubros.copy()
        df_rub_vista["% Obra"] = df_rub_vista["Incidencia (%)"].map(lambda x: f"{x:.1f}%")
        df_rub_vista["$/m² Cub."] = (df_rub_vista["Subtotal ($)"] / m2_div).apply(formato_ars)
        df_rub_vista["USD/m²"] = (df_rub_vista["Subtotal (USD Blue)"] / m2_div).apply(lambda x: formato_usd(x, 2))
        df_rub_vista["Subtotal ($)"] = df_rub_vista["Subtotal ($)"].apply(formato_ars)
        df_rub_vista["Equiv. (USD)"] = df_rub_vista["Subtotal (USD Blue)"].apply(formato_usd)
        st.dataframe(
            df_rub_vista[["Rubro", "Etapa", "% Obra", "$/m² Cub.", "USD/m²", "Subtotal ($)", "Equiv. (USD)"]],
            use_container_width=True,
            hide_index=True
        )

        st.divider()
        if es_plan_pro:
            op_pdf1, op_pdf2 = st.columns(2)
            with op_pdf1:
                incluir_comp_en_pdf = st.checkbox(
                    f"Incluir Comparativa A/B ({titulo_esc_a} vs. {titulo_esc_b}) en el PDF",
                    value=(sistema_b != sistema_sel or calidad_b != calidad_sel)
                )
            with op_pdf2:
                incluir_flujo_en_pdf = st.checkbox(
                    f"Incluir Cronograma Mensual de Desembolsos ({plazo_meses} meses) en el PDF",
                    value=True
                )
        else:
            incluir_comp_en_pdf = False
            incluir_flujo_en_pdf = False

        datos_comp_arg = (
            {"titulo_a": titulo_esc_a, "titulo_b": titulo_esc_b, "df_tabla": df_tabla_comp_ab}
            if (incluir_comp_en_pdf and not df_tabla_comp_ab.empty)
            else None
        )
        df_flujo_arg = df_flujo_calc if (incluir_flujo_en_pdf and not df_flujo_calc.empty) else None

        b1, b2 = st.columns(2)
        with b1:
            pdf_bytes = generar_pdf(
                perfil_estudio, logo_custom_bytes, logo_custom_ext, es_admin,
                nombre_proyecto, tipo_obra, sistema_sel, calidad_sel, modo_alcance,
                m2_cubiertos, m2_techo, inflacion_pct, cac_leido,
                ampliacion_pct, monto_ampliacion, subtotal_directo_rubros,
                desperdicio_pct, monto_desperdicio, otros_gastos_pct, monto_otros_gastos,
                imprevistos_pct, monto_imprevistos, tipo_cambio,
                df_etapas, df_rubros, total_mat_base, total_mo_base, total_mixto_base,
                costo_obra, honorarios_pct, monto_honorarios,
                tramites_pct, monto_tramites, inversion_total,
                datos_comparativa_pdf=datos_comp_arg,
                df_flujo_pdf=df_flujo_arg
            )
            st.download_button(
                "📄 Descargar Presupuesto Formal PDF (Membrete del Estudio)",
                data=pdf_bytes,
                file_name=f"Presupuesto_{nombre_archivo}_{int(m2_div)}m2.pdf",
                mime="application/pdf",
                use_container_width=True
            )
        with b2:
            if es_plan_pro:
                cols_det_xls = [
                    c for c in df_final.columns
                    if c not in ("Fila", "Es_Material_AJ_No", "Heredado_Media", "Heredado_Sistema")
                    and not (c in ("Recargo Amp. ($)", "Aplica Ampliación") and round(monto_ampliacion) == 0)
                ]
                df_export_clean = df_final[cols_det_xls].copy()

                resumen_activo = [("Estudio Profesional", perfil_estudio["nombre_estudio"])]
                if perfil_estudio["profesional"]:
                    resumen_activo.append(("Profesional / Matrícula", perfil_estudio["profesional"]))
                if perfil_estudio["localidad"]:
                    resumen_activo.append(("Localidad", perfil_estudio["localidad"]))

                resumen_activo += [
                    ("Comitente / Proyecto", nombre_proyecto),
                    ("Modalidad", tipo_obra),
                    ("Sistema Constructivo", sistema_sel),
                    ("Nivel de Calidad", calidad_sel),
                    ("Alcance", modo_alcance),
                    ("Plazo Planificado (meses)", plazo_meses),
                    ("Cotización USD Aplicada ($/USD)", tipo_cambio),
                ]
                if limpiar_clave(calidad_sel) == "alta" and plus_mo_calidad_alta_pct > 0:
                    resumen_activo.append(("Plus Mano de Obra en Calidad Alta (%)", plus_mo_calidad_alta_pct))
                if cac_leido > 0:
                    resumen_activo.append(("Índice CAC de Referencia", cac_leido))

                parametros_dim = [
                    ("Superficie Planta Baja (m2)", m2_pb),
                    ("Superficie Planta Alta (m2)", m2_pa),
                    ("Superficie Cubierta Total (m2)", m2_cubiertos),
                    ("Superficie Cubierta / Techo (m2)", m2_techo),
                    ("Baños (cant.)", banos),
                    ("Amoblamiento Cocina (ml)", m2_cocina),
                    ("Escalera (m2)", m_escalera),
                    ("Parrilla / Asador (un.)", parrilla),
                    ("Cerco Perimetral (ml)", m_cerco),
                    ("Piscina (m2)", m2_pileta),
                    ("Parquizado (m2)", m2_parquizado),
                    ("Hogar a Leña (un.)", hogar_leno),
                    ("Demolición (m2)", m2_demolicion),
                ]
                for etq_p, val_p in parametros_dim:
                    if val_p > 0:
                        resumen_activo.append((etq_p, val_p))

                montos_xls = [
                    ("Materiales de Obra ($)", total_mat_base),
                    ("Mano de Obra Gremios ($)", total_mo_base),
                    ("Rubros Llave en Mano ($)", total_mixto_base),
                    (f"Adicional Ampliación ({ampliacion_pct:.1f}%) ($)", monto_ampliacion),
                    ("Subtotal Directo de Rubros ($)", subtotal_directo_rubros),
                    ("Subtotal Directo de Rubros (USD)", subtotal_directo_rubros / tipo_cambio),
                    (f"Desperdicio Materiales ({desperdicio_pct:.1f}%) ($)", monto_desperdicio),
                    (f"Gastos Generales de Obra ({otros_gastos_pct:.1f}%) ($)", monto_otros_gastos),
                    (f"Imprevistos ({imprevistos_pct:.1f}%) ($)", monto_imprevistos),
                    ("Costo Estimado de Obra ($)", costo_obra),
                    ("Costo Estimado de Obra (USD)", costo_obra / tipo_cambio),
                    (f"Honorarios Profesionales ({honorarios_pct:.1f}%) ($)", monto_honorarios),
                    (f"Derechos y Aportes ({tramites_pct:.1f}%) ($)", monto_tramites),
                ]
                for etq_m, val_m in montos_xls:
                    if round(val_m) > 0:
                        resumen_activo.append((etq_m, round(val_m, 2)))
                if round(monto_honorarios + monto_tramites) > 0:
                    resumen_activo.append(("Inversión Total Estimada ($)", round(inversion_total, 2)))
                    resumen_activo.append(("Inversión Total Estimada (USD)", round(inversion_total / tipo_cambio, 2)))

                df_comp_xls = (
                    df_tabla_comp_ab.drop(columns=["USD_A_Num", "USD_B_Num"], errors="ignore")
                    if not df_tabla_comp_ab.empty
                    else None
                )

                xls_bytes = generar_excel_export(
                    df_etapas,
                    df_rubros,
                    df_export_clean,
                    resumen_activo,
                    df_comparativa=df_comp_xls,
                    df_flujo=df_flujo_calc
                )
                st.download_button(
                    "📊 Exportar Cómputo + Comparativa + Flujo en Excel (.xlsx)",
                    data=xls_bytes,
                    file_name=f"Computo_{nombre_archivo}_{int(m2_div)}m2.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True
                )
            else:
                st.button(
                    "🔒 Exportación Excel disponible en Plan Pro",
                    disabled=True,
                    use_container_width=True
                )

# =====================================================================
# PESTAÑA 4: CÓMPUTO TÉCNICO DETALLADO
# =====================================================================
with tab_computo:
    rubros_con_costo = sorted(df_final["Rubro"].unique().tolist())
    f_c1, f_c2 = st.columns([2, 1])
    with f_c1:
        rubro_filtro = st.selectbox("Filtrar por Rubro:", ["Todos los rubros activos"] + rubros_con_costo)
    with f_c2:
        cat_filtro = st.selectbox("Categoría:", ["Todas", "Materiales", "Mano de Obra", "Material + M.O. (Llave en mano)"])

    df_mostrar = df_final.copy()
    if rubro_filtro != "Todos los rubros activos":
        df_mostrar = df_mostrar[df_mostrar["Rubro"] == rubro_filtro]
    if cat_filtro != "Todas":
        df_mostrar = df_mostrar[df_mostrar["Categoría Costo"] == cat_filtro]

    cols_tabla_comp = [
        "Rubro", "Material", "Especificación", "Unidad", "Origen Calidad",
        "Cantidad Calc.", "Unitario Act. ($)", "Unitario (USD Blue)"
    ]
    if round(monto_ampliacion) > 0:
        cols_tabla_comp.append("Aplica Ampliación")
    cols_tabla_comp += ["Subtotal ($)", "Subtotal (USD Blue)"]

    st.dataframe(
        df_mostrar[cols_tabla_comp],
        column_config={
            "Origen Calidad": st.column_config.TextColumn("Base / Ajuste", width="small"),
            "Cantidad Calc.": st.column_config.NumberColumn("Cantidad", format="%.2f"),
            "Unitario Act. ($)": st.column_config.NumberColumn("Unitario ($)", format="$ %.0f"),
            "Unitario (USD Blue)": st.column_config.NumberColumn("Unitario (USD)", format="USD %.2f"),
            "Aplica Ampliación": st.column_config.TextColumn("Empalme", width="small"),
            "Subtotal ($)": st.column_config.NumberColumn("Subtotal ($)", format="$ %.0f"),
            "Subtotal (USD Blue)": st.column_config.NumberColumn("Subtotal (USD)", format="USD %.2f"),
        },
        use_container_width=True,
        hide_index=True
    )

# =====================================================================
# PESTAÑA 5: EDITOR DE PRECIOS E INCIDENCIAS
# =====================================================================
with tab_editor:
    st.info(
        "Personalizá rendimientos (**Incidencia**) o valores unitarios base para este proyecto. "
        "Al guardar el proyecto (`.json`) en la barra lateral, estos ajustes quedan almacenados."
    )
    solo_activos_ed = st.checkbox("Mostrar únicamente ítems activos en este presupuesto", value=True)
    lista_rubros_ed = sorted(df_final["Rubro"].unique().tolist()) if solo_activos_ed and not df_final.empty else todos_los_rubros
    rubro_ed = st.selectbox("Seleccioná el rubro a ajustar:", lista_rubros_ed)

    mask_ed = st.session_state["df_edit"]["Rubro"] == rubro_ed
    if solo_activos_ed and not df_final.empty:
        filas_activas_set = set(df_final["Fila"].tolist())
        mask_ed = mask_ed & st.session_state["df_edit"]["Fila"].isin(filas_activas_set)

    cols_ed = ["Fila", "Material", "Unidad", "Tipo Construcción", "Calidad", "Categoría Costo", "Incidencia", "Precio Base ($)"]
    df_sub_ed = st.session_state["df_edit"].loc[mask_ed, cols_ed].copy()
    df_sub_ed["Unit. Final (USD)"] = (df_sub_ed["Precio Base ($)"] * factor_infl) / tipo_cambio

    df_editado = st.data_editor(
        df_sub_ed,
        column_config={
            "Fila": None,
            "Material": st.column_config.TextColumn("Insumo / Tarea", disabled=True),
            "Unidad": st.column_config.TextColumn(disabled=True, width="small"),
            "Tipo Construcción": st.column_config.TextColumn("Sistema", disabled=True),
            "Calidad": st.column_config.TextColumn(disabled=True, width="small"),
            "Categoría Costo": st.column_config.TextColumn("Categoría", disabled=True),
            "Incidencia": st.column_config.NumberColumn(min_value=0.0, step=0.01, format="%.4f"),
            "Precio Base ($)": st.column_config.NumberColumn("Precio Base Matriz ($)", min_value=0.0, step=500.0, format="$ %.0f"),
            "Unit. Final (USD)": st.column_config.NumberColumn("Unit. c/ CAC (USD)", disabled=True, format="USD %.2f"),
        },
        hide_index=True,
        use_container_width=True,
        key=f"editor_unif_{rubro_ed}_{solo_activos_ed}_{firma_origen}"
    )

    if not df_editado[["Incidencia", "Precio Base ($)"]].equals(df_sub_ed[["Incidencia", "Precio Base ($)"]]):
        st.session_state["df_edit"].loc[mask_ed, "Incidencia"] = df_editado["Incidencia"].values
        st.session_state["df_edit"].loc[mask_ed, "Precio Base ($)"] = df_editado["Precio Base ($)"].values
        st.rerun()

    if st.button("🔄 Restaurar valores originales de la Base Regional", use_container_width=True):
        st.session_state["df_edit"] = df_base_cargado.copy()
        st.rerun()
