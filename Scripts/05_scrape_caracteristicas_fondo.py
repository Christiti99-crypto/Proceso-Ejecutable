#!/usr/bin/env python3
###############################################################################
# 05_scrape_caracteristicas_fondo.py
# ───────────────────────────────────────────────────────────────────────────
# Extraer "CARACTERÍSTICAS DEL FONDO DE INVERSIÓN" de cada fondo VIGENTE
# Superintendencia de Compañías, Valores y Seguros del Ecuador (SCVS)
#
# ESTRATEGIA : Peticiones HTTP directas con requests (sin navegador)
#               → misma lógica que 01_scrape_resumen_diario.py
# MODULOS    : scvs_config  (constantes, URLs, IDs de formularios)
#              scvs_utils   (sesión HTTP, ViewState, AJAX, CAPTCHA, nav)
#
# FLUJO:
#   1. navegar_al_listado() → listado con todos los fondos
#   2. Filtrar VIGENTES
#   3. Por cada fondo:
#      a. Refrescar listado (refrescar_listado)
#      b. Localizar la fila del fondo por RUC
#      c. Click en el link de detalle → parámetro
#      d. GET página de detalle (Ficha de Registro)
#      e. Extraer texto de CARACTERÍSTICAS DEL FONDO
#      f. Parsear campos (permanencia mínima, montos, etc.)
#      g. Clasificar por permanencia → categoría de plazo
#
# SALIDA:
#   data/caracteristicas/caracteristicas_fondos.csv   → datos (pipeline)
#   data/caracteristicas/caracteristicas_fondos.xlsx  → reporte Excel
#       → Pestaña "RESUMEN" con estadísticas generales
#       → Una pestaña por administradora con sus fondos
#   clasificacion_fondos_plazo.csv                    → actualizado
#
# ROBUSTEZ:
#   - Checkpoint con escritura atómica (no pierde datos si se reinicia)
#   - Bloqueo de IP: se detiene (IPBlockedError de scvs_utils)
#   - MAX_SIN_DETALLE_SEGUIDOS: si varios fondos seguidos fallan,
#     indica que el listado no cargó bien → parar
#
# REQUISITOS:
#   pip install requests beautifulsoup4 pandas openpyxl
#
# USO:
#   python Scripts/05_scrape_caracteristicas_fondo.py
###############################################################################

import re
import sys
import json
import csv
from datetime import datetime
from pathlib import Path

import pandas as pd
from bs4 import BeautifulSoup

# ── Imports compartidos (mismos que 01_scrape_resumen_diario.py) ─────────
from scvs_config import (
    INFO_URL,
    HEADERS_AJAX,
    DEBUG_DIR,
    PAUSA_ENTRE_FONDOS, PAUSA_ENTRE_PASOS, PAUSA_REFRESCO,
    DESCANSO_CADA_N_FONDOS, PAUSA_DESCANSO,
    MAX_FONDOS_POR_SESION,
    LISTADO_FORM,
    MENU_FORM,
    PANEL_INFO, INFO_FORM,
    CAPTCHA_FORM, CAPTCHA_BTN_POPUP,
    CAPTCHA_PAYLOAD, CAPTCHA_PANEL,
)
from scvs_utils import (
    log, separador, esperar,
    IPBlockedError,
    crear_sesion, request_con_reintentos,
    extraer_viewstate_html, extraer_viewstate_ajax,
    extraer_args_ajax, extraer_update_cdata,
    resolver_altcha, extraer_form_action,
    navegar_al_listado, refrescar_listado,
    cargar_checkpoint, guardar_checkpoint,
    esperar_tras_error_listado, requests_realizados,
)

# ── Constantes locales ───────────────────────────────────────────────────
ESTADO_OBJETIVO = "VIGENTE"

DIR_CARACT = Path("data/caracteristicas")
FILE_OUTPUT = DIR_CARACT / "caracteristicas_fondos.csv"
FILE_OUTPUT_XLSX = DIR_CARACT / "caracteristicas_fondos.xlsx"
FILE_CLASIF = Path("clasificacion_fondos_plazo.csv")

DIR_CARACT.mkdir(parents=True, exist_ok=True)

# Si tantos fondos seguidos fallan al abrir el detalle, el listado
# probablemente está roto: parar antes de recorrer todo en vano.
MAX_SIN_DETALLE_SEGUIDOS = 3


# =========================================================================
# CHECKPOINT PROPIO
# =========================================================================
# Guardamos TANTO los RUCs procesados COMO los resultados parseados,
# para no perder datos si el script se reinicia a medio camino.

_CHECKPOINT_FILE = DIR_CARACT / ".checkpoint_caract.json"


def _cargar_checkpoint():
    """Retorna (set de RUCs procesados, lista de resultados)."""
    if _CHECKPOINT_FILE.exists():
        try:
            data = json.loads(_CHECKPOINT_FILE.read_text(encoding="utf-8"))
            return set(data.get("procesados", [])), data.get("resultados", [])
        except Exception:
            pass
    return set(), []


def _guardar_checkpoint(procesados: set, resultados: list):
    """Escritura atómica: temporal → rename."""
    data = {
        "procesados": sorted(procesados),
        "resultados": resultados,
        "timestamp": datetime.now().isoformat(),
    }
    tmp = _CHECKPOINT_FILE.with_suffix(".tmp")
    tmp.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    tmp.replace(_CHECKPOINT_FILE)


# =========================================================================
# UTILIDADES LOCALES
# =========================================================================

def _guardar_debug(nombre: str, contenido: str) -> None:
    try:
        (DEBUG_DIR / nombre).write_text(contenido, encoding="utf-8")
    except Exception:
        pass


def _requiere_captcha(args: dict, xml: str) -> bool:
    return (
        args.get("presentarPopupCaptcha") is True
        or "altcha-widget" in xml
        or "altcha-challenge" in xml
    )


# =========================================================================
# CLASIFICACIÓN POR PERMANENCIA MÍNIMA
# =========================================================================

_FACTOR_DIAS = {
    "DIA": 1, "DIAS": 1, "DÍA": 1, "DÍAS": 1,
    "SEMANA": 7, "SEMANAS": 7,
    "MES": 30, "MESES": 30,
    "AÑO": 365, "AÑOS": 365, "ANO": 365, "ANOS": 365,
}


def permanencia_a_dias(cantidad, unidad: str):
    """Convierte permanencia a días numéricos. Retorna None si no se puede.

    Si la unidad está vacía pero la cantidad es un número positivo,
    se asume que la cantidad ya está expresada en DÍAS (caso común
    en el portal SCVS donde Perm.(Cant.) = días de permanencia mínima).
    """
    try:
        cantidad = float(str(cantidad).replace(",", "."))
    except (ValueError, TypeError):
        return None
    if cantidad <= 0:
        return None
    unidad_norm = (unidad or "").upper().strip()
    factor = _FACTOR_DIAS.get(unidad_norm)
    if factor is not None:
        return cantidad * factor
    # Sin unidad reconocida pero con cantidad positiva → asumir DÍAS
    # (el portal SCVS reporta Perm.(Cant.) en días por defecto)
    if not unidad_norm or unidad_norm in ("", "N/A", "NA", "-"):
        return cantidad
    return None


def clasificar_permanencia(cantidad, unidad: str, tipo_fondo: str = "",
                           nombre_fondo: str = "") -> str:
    """Clasifica un fondo según su permanencia mínima.

    Jerarquía de clasificación:
      1. tipo_fondo_detectado contiene COLECTIVO/COTIZADO
      2. Nombre del fondo contiene COLECTIVO/COTIZADO
      3. Permanencia numérica (días) → rangos
      4. Si permanencia=0/INDEFINIDO (no calculable) → >361_DIAS

    Retorna uno de:
        <30_DIAS, 30_90, 90_180, 180_361, >361_DIAS,
        FONDO_COLECTIVO, FONDO_COTIZADO
    """
    # --- Paso 1: Clasificar por tipo_fondo_detectado ---
    tipo_up = (tipo_fondo or "").upper().strip()
    if "COLECTIVO" in tipo_up:
        return "FONDO_COLECTIVO"
    if "COTIZADO" in tipo_up:
        return "FONDO_COTIZADO"

    # --- Paso 2: Clasificar por nombre del fondo ---
    nombre_up = (nombre_fondo or "").upper().strip()
    if "COLECTIVO" in nombre_up:
        return "FONDO_COLECTIVO"
    if "COTIZADO" in nombre_up:
        return "FONDO_COTIZADO"

    # --- Paso 3: Clasificar por permanencia numérica ---
    dias = permanencia_a_dias(cantidad, unidad)
    if dias is None or dias == 0:
        # Permanencia no informada o INDEFINIDO → se asume largo plazo
        return ">361_DIAS"

    if dias < 30:
        return "<30_DIAS"
    elif dias < 90:
        return "30_90"
    elif dias < 180:
        return "90_180"
    elif dias < 360:
        return "180_361"
    else:
        return ">361_DIAS"


# =========================================================================
# PARSEO DEL TEXTO DE CARACTERÍSTICAS
# =========================================================================

def limpiar_numero_ec(x):
    """Parsea formato ecuatoriano: '1.000,50' → 1000.50 (float o None)."""
    if x is None:
        return None
    s = str(x).strip()
    if not s or s == "-" or s.upper() == "N/A":
        return None
    s = s.replace(".", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


_INPUTS_SIN_VALOR = {"hidden", "submit", "button", "image", "reset",
                     "checkbox", "radio", "file", "password"}


def _soup_con_valores(html: str) -> BeautifulSoup:
    """Parsear el HTML reemplazando cada <input> por su atributo value.

    El portal SCVS muestra los datos de la ficha (Cantidad, Unidad de
    tiempo, Saldo mínimo, ...) dentro de <input readonly value="...">.
    get_text() ignora los atributos, así que sin este paso solo se verían
    las etiquetas y los campos saldrían vacíos.
    """
    soup = BeautifulSoup(html, "html.parser")
    for tag in soup(["script", "style"]):
        tag.decompose()
    for inp in soup.find_all("input"):
        if (inp.get("type") or "text").lower() in _INPUTS_SIN_VALOR:
            inp.decompose()
        else:
            inp.replace_with((inp.get("value") or "").strip())
    return soup


def _extraer_texto_caracteristicas(html: str) -> str:
    """Localizar y extraer el texto de la sección de características
    dentro del HTML de la página de detalle del fondo.

    Estrategia 1: buscar el contenedor HTML más pequeño que contenga
                  Permanencia + Cantidad + Unidad de tiempo.
    Estrategia 2: recortar el texto completo entre marcadores conocidos.
    """
    soup = _soup_con_valores(html)

    full_text = soup.get_text("\n", strip=True)

    # ¿Hay datos de características?
    has_perm = "Permanencia" in full_text or "permanencia" in full_text
    has_cant = "Cantidad" in full_text or "cantidad" in full_text
    if not (has_perm and has_cant):
        return ""

    # Estrategia 1: contenedor HTML más pequeño que tenga TODAS las
    # secciones presentes en la página (Montos mínimos y Porcentaje de
    # inversión van en otro panel del acordeón que Permanencia).
    requeridos = ["Permanencia", "Cantidad", "Unidad de tiempo"]
    for extra in ("Saldo m", "Valor inicial", "En el exterior"):
        if extra in full_text:
            requeridos.append(extra)
    best = None
    for el in soup.find_all(["div", "fieldset", "table", "section"]):
        t = el.get_text("\n", strip=True)
        if all(r in t for r in requeridos) and len(t) < 5000:
            if best is None or len(t) < len(best):
                best = t
    if best and len(best) > 50:
        return best

    # Estrategia 2: recortar desde texto completo
    start_markers = [
        "CARACTERÍSTICAS DEL FONDO",
        "Características del fondo",
        "Montos mínimos",
        "Valor inicial de la unidad",
    ]
    start = -1
    for m in start_markers:
        idx = full_text.find(m)
        if idx != -1 and (start == -1 or idx < start):
            start = idx
    if start == -1:
        idx = full_text.find("Permanencia")
        if idx != -1:
            start = max(0, idx - 500)
        else:
            return ""

    end_markers = [
        "INFORMACIÓN PERIÓDICA",
        "Información periódica",
        "Estados financieros",
        "Resumen Diario",
        "Volver al listado",
    ]
    end = min(start + 3000, len(full_text))
    for m in end_markers:
        idx = full_text.find(m, start + 50)
        if idx != -1 and idx < end:
            end = idx

    return full_text[start:end]


def _es_cabecera_seccion(linea: str) -> bool:
    """Determinar si una línea es una cabecera de sección (no un valor).

    Cabeceras conocidas del portal SCVS:
      - Montos mínimos
      - Porcentaje de inversión
      - Información del rescate
      - Permanencia mínima
      - Cargos por rescate anticipado
      - Tiempo previo para solicitud de rescate
      - Políticas de endeudamiento
      - Descripción del proyecto
      - CARACTERÍSTICAS DEL FONDO
    """
    if ":" in linea:
        return False  # Tiene ':', es un label:valor
    if len(linea) > 80:
        return False  # Texto largo (p.ej. descripción del proyecto): es un valor

    low = linea.lower().strip()
    # Palabras clave que identifican cabeceras de sección
    cabeceras = [
        "montos", "mínimos", "minimos",
        "porcentaje de inversión", "porcentaje de inversion",
        "información del rescate", "informacion del rescate",
        "permanencia", "mínima", "minima",
        "cargos por rescate", "rescate anticipado",
        "tiempo previo", "solicitud de rescate",
        "políticas de endeudamiento", "politicas de endeudamiento",
        "descripción del proyecto", "descripcion del proyecto",
        "características del fondo", "caracteristicas del fondo",
    ]
    for c in cabeceras:
        if c in low:
            return True

    # También considerar líneas con 3+ palabras sin dígitos como cabeceras
    palabras = low.split()
    if len(palabras) >= 3 and not re.search(r'\d', low):
        return True

    return False


def parsear_texto_caracteristicas(texto_raw: str) -> dict:
    """Parsear el texto extraído de la sección de características.

    Usa contexto de sección para desambiguar campos repetidos como
    "Cantidad" y "Unidad de tiempo" que aparecen tanto bajo
    "Permanencia mínima" como bajo "Tiempo previo para rescate".

    Look-ahead inteligente: si un label tiene valor vacío, toma la
    siguiente línea SOLO si no es una cabecera de sección.

    Retorna dict con TODOS los campos de la ficha.
    """
    campos = {}
    lineas = [l.strip() for l in texto_raw.split("\n") if l.strip()]
    seccion_actual = ""

    i = 0
    while i < len(lineas):
        l = lineas[i]

        # Detectar cabecera de sección (línea sin ':')
        if _es_cabecera_seccion(l):
            seccion_actual = l.strip().lower()
            i += 1
            continue

        # Si la línea no tiene ':', puede ser un valor suelto → saltar
        if ":" not in l:
            i += 1
            continue

        # Extraer label: valor
        pos_colon = l.index(":")
        label = l[:pos_colon].strip()
        valor = l[pos_colon + 1:].strip()

        # Si valor vacío → tomar la siguiente línea como valor
        # PERO solo si NO es una cabecera de sección
        if not valor and i + 1 < len(lineas):
            next_l = lineas[i + 1].strip()
            if not _es_cabecera_seccion(next_l):
                is_value = (
                    ":" not in next_l
                    or bool(re.match(r'^[\d.,\- ]+$', next_l))
                )
                if is_value:
                    valor = next_l
                    i += 1

        label_low = label.lower()

        # === MAPEO CON CONTEXTO DE SECCIÓN ===

        # --- Montos mínimos ---
        if label_low in ("valor inicial de la unidad", "valor inicial"):
            campos["valor_inicial_unidad"] = valor

        elif label_low in ("saldo mínimo", "saldo minimo"):
            campos["saldo_minimo"] = valor

        elif label_low in ("incremento mínimo", "incremento minimo"):
            campos["incremento_minimo"] = valor

        # --- Porcentaje de inversión ---
        elif label_low in ("en el país", "en el pais"):
            campos["pct_inversion_pais"] = valor

        elif label_low == "en el exterior":
            campos["pct_inversion_exterior"] = valor

        # --- Permanencia mínima / Tiempo previo (Cantidad y Unidad) ---
        elif label_low == "cantidad":
            if "permanencia" in seccion_actual:
                campos["permanencia_cantidad"] = valor
            elif "tiempo previo" in seccion_actual or "solicitud" in seccion_actual:
                campos["tiempo_previo_cantidad"] = valor
            else:
                campos.setdefault("cantidad_otra", valor)

        elif label_low == "unidad de tiempo":
            if "permanencia" in seccion_actual:
                campos["permanencia_unidad"] = valor
            elif "tiempo previo" in seccion_actual or "solicitud" in seccion_actual:
                campos["tiempo_previo_unidad"] = valor
            else:
                campos.setdefault("unidad_otra", valor)

        # --- Cargos por rescate anticipado ---
        elif label_low == "porcentaje" and "rescate" in seccion_actual:
            campos["rescate_porcentaje"] = valor

        elif label_low == "monto" and "rescate" in seccion_actual:
            campos["rescate_monto"] = valor

        # --- Políticas de endeudamiento ---
        elif label_low == "porcentaje" and "endeudamiento" in seccion_actual:
            campos["endeudamiento_porcentaje"] = valor

        elif label_low == "plazo" and "endeudamiento" in seccion_actual:
            campos["endeudamiento_plazo"] = valor

        # --- Descripción del proyecto ---
        elif label_low in ("descripción", "descripcion") and "proyecto" in seccion_actual:
            campos["proyecto_descripcion"] = valor

        elif label_low == "valor total" and "proyecto" in seccion_actual:
            campos["proyecto_valor_total"] = valor

        elif label_low in ("monto mínimo de colocación", "monto minimo de colocacion"):
            campos["proyecto_monto_min_colocacion"] = valor

        elif label_low in ("plazo de colocación", "plazo de colocacion"):
            campos["proyecto_plazo_colocacion"] = valor

        # --- Porcentaje / Monto genéricos (fallback) ---
        elif label_low == "porcentaje":
            campos.setdefault("porcentaje_otro", valor)

        elif label_low == "monto":
            campos.setdefault("monto_otro", valor)

        elif label_low == "plazo":
            campos.setdefault("plazo_otro", valor)

        # --- Cualquier otro campo ---
        else:
            key = re.sub(r'[^a-z0-9]+', '_', label_low).strip('_')
            if key:
                campos.setdefault(key, valor)

        i += 1

    # === FALLBACK REGEX para campos críticos ===
    # Si el parser de líneas no encontró permanencia, intentar con regex
    # directamente sobre el texto crudo
    if "permanencia_cantidad" not in campos or "permanencia_unidad" not in campos:
        m = re.search(
            r'[Pp]ermanencia\s+m[ií]nima'
            r'.*?[Cc]antidad:\s*(\d+)'
            r'.*?[Uu]nidad\s+de\s+tiempo:\s*(\w+)',
            texto_raw, re.DOTALL
        )
        if m:
            campos.setdefault("permanencia_cantidad", m.group(1))
            campos.setdefault("permanencia_unidad", m.group(2))

    if "tiempo_previo_cantidad" not in campos or "tiempo_previo_unidad" not in campos:
        m = re.search(
            r'[Tt]iempo\s+previo'
            r'.*?[Cc]antidad:\s*(\d+)'
            r'.*?[Uu]nidad\s+de\s+tiempo:\s*(\w+)',
            texto_raw, re.DOTALL
        )
        if m:
            campos.setdefault("tiempo_previo_cantidad", m.group(1))
            campos.setdefault("tiempo_previo_unidad", m.group(2))

    # Montos — fallback regex
    for campo, patron in [
        ("valor_inicial_unidad",
         r'[Vv]alor\s+inicial\s+de\s+la\s+unidad:\s*([\d.,]+)'),
        ("saldo_minimo",
         r'[Ss]aldo\s+m[ií]nimo:\s*([\d.,]+)'),
        ("incremento_minimo",
         r'[Ii]ncremento\s+m[ií]nimo:\s*([\d.,]+)'),
        ("pct_inversion_pais",
         r'[Ee]n\s+el\s+pa[ií]s:\s*([\d.,]+)'),
        ("pct_inversion_exterior",
         r'[Ee]n\s+el\s+exterior:\s*([\d.,]+)'),
    ]:
        if campo not in campos:
            m = re.search(patron, texto_raw)
            if m:
                campos[campo] = m.group(1)

    return campos


def _detectar_tipo_fondo(html: str) -> str:
    """Detectar tipo de fondo (Colectivo / Cotizado / Administrado)."""
    soup = _soup_con_valores(html)
    text = soup.get_text(" ", strip=True).upper()

    for pattern, tipo in [
        (r"TIPO\s+DE\s+FONDO\s*[:\s]+\s*COLECTIVO", "COLECTIVO"),
        (r"TIPO\s+DE\s+FONDO\s*[:\s]+\s*COTIZADO", "COTIZADO"),
        (r"TIPO\s+DE\s+FONDO\s*[:\s]+\s*ADMINISTRADO", "ADMINISTRADO"),
        (r"FONDO\s+COLECTIVO", "COLECTIVO"),
        (r"FONDO\s+COTIZADO", "COTIZADO"),
        (r"FONDO\s+ADMINISTRADO", "ADMINISTRADO"),
    ]:
        if re.search(pattern, text):
            return tipo
    return ""


# =========================================================================
# CLICK DETALLE  (idéntico a 01_scrape_resumen_diario.py)
# =========================================================================

def _click_detalle(session, url_listado: str, vs_listado: str, link_id: str):
    """Click en el link de detalle de la fila del fondo.

    Returns:
        (args_ajax, xml, vs_listado_actualizado)
    """
    data = {
        "javax.faces.partial.ajax": "true",
        "javax.faces.source": link_id,
        "javax.faces.partial.execute": "@all",
        "javax.faces.partial.render": "@none",
        link_id: link_id,
        LISTADO_FORM: LISTADO_FORM,
        "javax.faces.ViewState": vs_listado,
    }
    for intento in (1, 2):
        resp = request_con_reintentos(
            session, "POST", url_listado, headers=HEADERS_AJAX, data=data
        )
        xml = resp.text
        args = extraer_args_ajax(xml)
        vs_listado = extraer_viewstate_ajax(xml) or vs_listado
        data["javax.faces.ViewState"] = vs_listado
        if args.get("parametro"):
            return args, xml, vs_listado
        if intento == 1:
            log.warning("No se obtuvo parametro de detalle. Reintentando...")
            esperar(2, 1)
    return args, xml, vs_listado


# =========================================================================
# MENU "FICHA DE REGISTRO" (fallback si características no están visibles)
# =========================================================================

def _click_menu_ajax(session, url_post: str, ficha_id: str,
                     form_name: str, vs: str) -> tuple:
    """Ejecutar un click de menú por AJAX POST.
    Returns: (xml_response, args, vs_actualizado)
    """
    resp = request_con_reintentos(
        session, "POST", url_post,
        headers=HEADERS_AJAX,
        data={
            "javax.faces.partial.ajax": "true",
            "javax.faces.source": ficha_id,
            "javax.faces.partial.execute": "@all",
            "javax.faces.partial.render": "@all",
            ficha_id: ficha_id,
            form_name: form_name,
            "javax.faces.ViewState": vs,
        },
    )
    xml = resp.text
    args = extraer_args_ajax(xml)
    vs = extraer_viewstate_ajax(xml) or vs
    return xml, args, vs


def _buscar_caract_en_xml(xml: str, label: str) -> str:
    """Buscar texto de características dentro de un AJAX XML response.

    Intenta:
      1. Cada <update> CDATA del XML
      2. El XML completo como texto plano

    Returns: texto de características o ''.
    """
    updates = re.findall(
        r'<update\s+id="([^"]+)">\s*<!\[CDATA\[(.*?)\]\]>',
        xml, re.DOTALL
    )
    for uid, content in updates:
        if uid == "javax.faces.ViewState" or len(content) < 100:
            continue
        texto = _extraer_texto_caracteristicas(content)
        if texto:
            log.info(f"  [{label}] Características en update '{uid}'")
            return texto
        log.info(f"  [{label}] Update '{uid}': {len(content)} chars (sin caract.)")

    texto = _extraer_texto_caracteristicas(xml)
    if texto:
        log.info(f"  [{label}] Características en XML directo")
        return texto

    return ""


def _intentar_menu_ficha(session, html_detalle: str, url_detalle: str) -> str:
    """Si las características no están en el HTML inicial, intenta clickear
    el menú 'Ficha de Registro' / 'Características' por AJAX.

    Flujo PrimeFaces típico:
      1. Click menú → respuesta con CAPTCHA (contenido bloqueado)
      2. Resolver CAPTCHA → se desbloquea la página (sin contenido aún)
      3. RE-CLICK menú → ahora sí carga el contenido

    Returns:
        texto de la sección de características, o '' si falla.
    """
    soup = BeautifulSoup(html_detalle, "html.parser")

    ficha_id = None
    for a in soup.find_all("a"):
        t = (a.get_text() or "").strip().lower()
        if "ficha" in t or ("caracter" in t and "fondo" in t):
            ficha_id = a.get("id")
            if ficha_id:
                break

    if not ficha_id:
        log.info("No se encontró menú 'Ficha de Registro' en el HTML.")
        return ""

    if ":" in ficha_id:
        form_name = ficha_id.rsplit(":", 1)[0]
    else:
        form_name = MENU_FORM

    log.info(f"Menú encontrado: id={ficha_id}  form={form_name}")

    vs = extraer_viewstate_html(html_detalle)
    if not vs:
        log.warning("No se pudo extraer ViewState del HTML de detalle.")
        return ""

    url_post = extraer_form_action(html_detalle, form_name) or url_detalle
    log.info(f"  URL POST: {url_post[:80]}...")

    # PASO 1: Click menú
    log.info("PASO 1: Click menú...")
    xml, args, vs = _click_menu_ajax(session, url_post, ficha_id, form_name, vs)
    _guardar_debug("ficha_paso1_menu.xml", xml[:80_000])
    log.info(f"  Respuesta: {len(xml)} chars | args keys: {list(args.keys())[:8]}")

    texto = _buscar_caract_en_xml(xml, "paso1")
    if texto:
        return texto

    # PASO 2: Resolver CAPTCHA si lo pide
    captcha_resuelto = False
    if _requiere_captcha(args, xml):
        log.info("PASO 2: CAPTCHA detectado — resolviendo ALTCHA...")
        solucion = resolver_altcha(session)
        if not solucion:
            log.warning("No se pudo resolver ALTCHA.")
            return ""

        resp = request_con_reintentos(
            session, "POST", url_post,
            headers=HEADERS_AJAX,
            data={
                "javax.faces.partial.ajax": "true",
                "javax.faces.source": CAPTCHA_BTN_POPUP,
                "javax.faces.partial.execute": "@all",
                "javax.faces.partial.render": "@all",
                CAPTCHA_BTN_POPUP: CAPTCHA_BTN_POPUP,
                CAPTCHA_FORM: CAPTCHA_FORM,
                CAPTCHA_PAYLOAD: solucion,
                "javax.faces.ViewState": vs,
            },
        )
        xml = resp.text
        args = extraer_args_ajax(xml)
        vs = extraer_viewstate_ajax(xml) or vs
        captcha_resuelto = True
        _guardar_debug("ficha_paso2_captcha.xml", xml[:80_000])
        log.info(f"  CAPTCHA OK. Respuesta: {len(xml)} chars | args: {list(args.keys())[:8]}")

        texto = _buscar_caract_en_xml(xml, "paso2")
        if texto:
            return texto

        if args.get("parametro"):
            log.info(f"  Redirect tras CAPTCHA: p={args['parametro'][:50]}...")
            url_ficha = f"{INFO_URL}?p={args['parametro']}"
            origen = args.get("origen", args.get("parametro2", ""))
            if origen:
                url_ficha += f"&o={origen}"
            html_redir = request_con_reintentos(session, "GET", url_ficha).text
            _guardar_debug("ficha_paso2_redirect.html", html_redir[:80_000])
            texto = _extraer_texto_caracteristicas(html_redir)
            if texto:
                log.info("  Características encontradas tras redirect GET")
                return texto
    else:
        log.info("  Sin CAPTCHA.")

    # PASO 3: RE-CLICK menú después del CAPTCHA
    if captcha_resuelto:
        log.info("PASO 3: Re-click menú post-CAPTCHA...")
        esperar(1, 0.5)
        xml, args, vs = _click_menu_ajax(session, url_post, ficha_id, form_name, vs)
        _guardar_debug("ficha_paso3_reclick.xml", xml[:80_000])
        log.info(f"  Respuesta: {len(xml)} chars | args: {list(args.keys())[:8]}")

        if _requiere_captcha(args, xml):
            log.info("  CAPTCHA de nuevo en re-click. Resolviendo...")
            solucion = resolver_altcha(session)
            if solucion:
                resp = request_con_reintentos(
                    session, "POST", url_post,
                    headers=HEADERS_AJAX,
                    data={
                        "javax.faces.partial.ajax": "true",
                        "javax.faces.source": CAPTCHA_BTN_POPUP,
                        "javax.faces.partial.execute": "@all",
                        "javax.faces.partial.render": "@all",
                        CAPTCHA_BTN_POPUP: CAPTCHA_BTN_POPUP,
                        CAPTCHA_FORM: CAPTCHA_FORM,
                        CAPTCHA_PAYLOAD: solucion,
                        "javax.faces.ViewState": vs,
                    },
                )
                xml = resp.text
                args = extraer_args_ajax(xml)
                vs = extraer_viewstate_ajax(xml) or vs

        texto = _buscar_caract_en_xml(xml, "paso3")
        if texto:
            return texto

        if args.get("parametro"):
            log.info(f"  Redirect paso 3: p={args['parametro'][:50]}...")
            url_ficha = f"{INFO_URL}?p={args['parametro']}"
            origen = args.get("origen", args.get("parametro2", ""))
            if origen:
                url_ficha += f"&o={origen}"
            html_redir = request_con_reintentos(session, "GET", url_ficha).text
            _guardar_debug("ficha_paso3_redirect.html", html_redir[:80_000])
            texto = _extraer_texto_caracteristicas(html_redir)
            if texto:
                log.info("  Características encontradas tras redirect paso 3")
                return texto

    # PASO 4: Recargar la URL de detalle completa
    log.info("PASO 4: Recargando URL de detalle...")
    html_recarga = request_con_reintentos(session, "GET", url_detalle).text
    _guardar_debug("ficha_paso4_recarga.html", html_recarga[:80_000])
    texto = _extraer_texto_caracteristicas(html_recarga)
    if texto:
        log.info("Características encontradas tras recargar detalle")
        return texto

    log.warning(
        f"Sin características tras 4 pasos. "
        f"XML último: {len(xml)} chars. "
        f"Revisar archivos debug en {DEBUG_DIR}"
    )
    return ""


# =========================================================================
# SCRAPE DE UN FONDO
# =========================================================================

def scrape_caract_fondo(session, url_listado: str, vs_listado: str,
                        fondo: dict) -> dict:
    """Extraer las características de un fondo.

    Returns:
        dict con: status ('ok' u otro motivo), campos, vs_listado
    """
    ruc = fondo["ruc"]

    # 1) Click detalle
    args_det, xml_det, vs_listado = _click_detalle(
        session, url_listado, vs_listado, fondo["link_id"]
    )
    if not args_det.get("parametro"):
        _guardar_debug(f"caract_sin_detalle_{ruc}.xml", xml_det)
        return {"status": "sin_detalle", "vs_listado": vs_listado}

    # 2) GET página de detalle
    url_detalle = f"{INFO_URL}?p={args_det['parametro']}"
    origen = args_det.get("origen", args_det.get("parametro2", ""))
    if origen:
        url_detalle += f"&o={origen}"

    html_detalle = request_con_reintentos(session, "GET", url_detalle).text
    esperar(PAUSA_ENTRE_PASOS["base"], PAUSA_ENTRE_PASOS["jitter"])

    _guardar_debug(f"detalle_inicial_{ruc}.html", html_detalle[:80_000])

    # 3) Extraer texto de características
    texto = _extraer_texto_caracteristicas(html_detalle)

    if not texto:
        log.info("Características no visibles en HTML inicial. Buscando menú Ficha...")
        texto = _intentar_menu_ficha(session, html_detalle, url_detalle)
        esperar(PAUSA_ENTRE_PASOS["base"], PAUSA_ENTRE_PASOS["jitter"])

    if not texto:
        _guardar_debug(f"caract_no_encontrada_{ruc}.html", html_detalle[:80_000])
        log.warning(f"HTML detalle: {len(html_detalle)} chars")
        return {"status": "sin_caracteristicas", "vs_listado": vs_listado}

    # 4) Parsear campos
    log.info(f"Texto crudo ({len(texto)} chars): {texto[:300]}...")
    campos = parsear_texto_caracteristicas(texto)
    campos["ruc"] = ruc
    campos["nombre"] = fondo.get("nombre", "")
    campos["administradora"] = fondo.get("administradora", "")
    campos["tipo_fondo_detectado"] = _detectar_tipo_fondo(html_detalle)

    campos_clave = {
        k: v for k, v in campos.items()
        if k in ("valor_inicial_unidad", "saldo_minimo", "incremento_minimo",
                 "pct_inversion_pais", "pct_inversion_exterior",
                 "permanencia_cantidad", "permanencia_unidad",
                 "rescate_porcentaje", "rescate_monto",
                 "tiempo_previo_cantidad", "tiempo_previo_unidad",
                 "endeudamiento_porcentaje")
        and v
    }
    log.info(f"Campos parseados: {campos_clave}")

    # 5) Clasificar por permanencia
    perm_c = campos.get("permanencia_cantidad")
    perm_u = campos.get("permanencia_unidad", "")
    tipo = campos.get("tipo_fondo_detectado", "")
    nombre = campos.get("nombre", "")
    dias = permanencia_a_dias(perm_c, perm_u)
    campos["permanencia_dias"] = dias
    campos["categoria_plazo"] = clasificar_permanencia(
        perm_c, perm_u, tipo, nombre_fondo=nombre
    )

    return {"status": "ok", "campos": campos, "vs_listado": vs_listado}


# =========================================================================
# FUNCIÓN PRINCIPAL
# =========================================================================

def scrape_caracteristicas() -> list:
    """Extraer las características de todos los fondos VIGENTE."""

    separador("CARACTERÍSTICAS DE FONDOS DE INVERSIÓN — SCVS")

    procesados, resultados = _cargar_checkpoint()

    session = crear_sesion()

    # ── Escalonar acceso al portal ────────────────────────────────────
    # Cuando este script corre EN PARALELO con 01_scrape_resumen_diario
    # (ambos sin `needs:`), los dos golpean CATASTRO_URL al mismo tiempo.
    # El portal devuelve una respuesta corta (~2124 chars) sin ViewState
    # a una de las dos sesiones simultáneas.  Una espera inicial de
    # 45-60 s garantiza que Job 01 ya obtuvo su ViewState antes de que
    # este script haga su primer GET.
    log.info("Espera inicial para escalonar con Job 01 (scrape resumen)...")
    esperar(45, 15)  # 45-60 segundos de delay aleatorio

    # --- Navegar al listado ---
    nav = navegar_al_listado(session)
    url_listado = nav["url_listado"]
    vs_listado  = nav["vs"]
    total_fondos = nav["total_fondos"]

    vigentes  = [f for f in nav["fondos"] if f.get("estado") == ESTADO_OBJETIVO]
    pendientes = [f for f in vigentes if f["ruc"] not in procesados]
    ya_hechos  = len(vigentes) - len(pendientes)
    if MAX_FONDOS_POR_SESION is not None:
        pendientes = pendientes[:MAX_FONDOS_POR_SESION]

    separador("EXTRACCIÓN POR FONDO")
    log.info(
        f"VIGENTES: {len(vigentes)} | ya procesados: {ya_hechos} | "
        f"a procesar ahora: {len(pendientes)}"
    )
    if not vigentes:
        log.error("No se encontraron fondos VIGENTE en el listado. Revisar el portal.")
        return resultados

    fallidos = []
    ip_bloqueada = False
    sin_detalle_seguidos = 0

    for n, fondo in enumerate(pendientes, start=1):
        ruc   = fondo["ruc"]
        nombre = fondo.get("nombre", "")

        if n > 1:
            if (n - 1) % DESCANSO_CADA_N_FONDOS == 0:
                log.info(f"Descanso tras {n - 1} fondos...")
                esperar(PAUSA_DESCANSO["base"], PAUSA_DESCANSO["jitter"])

            try:
                vs_listado, filas = refrescar_listado(
                    session, url_listado, total_fondos, devolver_filas=True
                )
            except IPBlockedError:
                ip_bloqueada = True
                log.error("IP BLOQUEADA al refrescar el listado. Deteniendo sesión.")
                break
            except Exception as e:
                log.warning(f"Error refrescando listado: {e}")
                esperar_tras_error_listado()
                try:
                    nav = navegar_al_listado(session)
                except IPBlockedError:
                    ip_bloqueada = True
                    log.error("IP BLOQUEADA al re-navegar. Deteniendo sesión.")
                    break
                except Exception as e2:
                    log.error(
                        f"Portal sigue sin responder ({e2}). "
                        "Deteniendo sesión; ejecuta de nuevo más tarde."
                    )
                    break
                url_listado, vs_listado = nav["url_listado"], nav["vs"]
                filas = nav["fondos"]

            fila_actual = next((f for f in filas if f["ruc"] == ruc), None)
            if fila_actual is None:
                log.warning(f"RUC {ruc} ya no aparece en el listado. Se omite.")
                fallidos.append((ruc, nombre, "no_en_listado"))
                esperar(PAUSA_ENTRE_FONDOS["base"], PAUSA_ENTRE_FONDOS["jitter"])
                continue
            fondo = fila_actual
            esperar(PAUSA_REFRESCO["base"], PAUSA_REFRESCO["jitter"])

        print()
        separador(f"FONDO {n}/{len(pendientes)} | RUC {ruc}")
        log.info(nombre)

        # --- Reintentos: hasta 3 intentos por fondo con espera progresiva ---
        MAX_REINTENTOS = 3
        fondo_ok = False
        ultimo_motivo = ""

        for intento in range(1, MAX_REINTENTOS + 1):
            if intento > 1:
                pausa_retry = 10 * intento  # 20s, 30s
                log.info(
                    f"  Reintento {intento}/{MAX_REINTENTOS} "
                    f"para {nombre[:50]}... (espera {pausa_retry}s)"
                )
                esperar(pausa_retry, 5)
                # Re-navegar al listado para limpiar estado
                try:
                    nav_retry = navegar_al_listado(session)
                    url_listado = nav_retry["url_listado"]
                    vs_listado = nav_retry["vs"]
                    filas_retry = nav_retry["fondos"]
                    fondo_retry = next(
                        (f for f in filas_retry if f["ruc"] == ruc), None
                    )
                    if fondo_retry is None:
                        log.warning(f"  RUC {ruc} no encontrado en reintento.")
                        ultimo_motivo = "no_en_listado_retry"
                        continue
                    fondo = fondo_retry
                except IPBlockedError:
                    ip_bloqueada = True
                    log.error("IP BLOQUEADA en reintento. Deteniendo sesión.")
                    break
                except Exception as e_nav:
                    log.warning(f"  Error re-navegando en reintento: {e_nav}")
                    ultimo_motivo = f"error_nav_retry: {str(e_nav)[:80]}"
                    continue

            try:
                res = scrape_caract_fondo(
                    session, url_listado, vs_listado, fondo
                )
            except IPBlockedError:
                ip_bloqueada = True
                log.error("IP BLOQUEADA. Deteniendo sesión.")
                break
            except Exception as e:
                log.error(f"Error inesperado (intento {intento}): {e}")
                ultimo_motivo = f"error: {str(e)[:120]}"
                continue

            vs_listado = res.get("vs_listado") or vs_listado

            if res["status"] == "ok":
                campos = res["campos"]
                resultados.append(campos)
                procesados.add(ruc)
                _guardar_checkpoint(procesados, resultados)

                perm_c = campos.get("permanencia_cantidad") or "NA"
                perm_u = campos.get("permanencia_unidad") or "NA"
                cat    = campos.get("categoria_plazo", "?")
                log.info(f"OK  Permanencia: {perm_c} {perm_u}  =>  {cat}")
                if intento > 1:
                    log.info(f"  => Exitoso en intento {intento}")
                sin_detalle_seguidos = 0
                fondo_ok = True
                break
            else:
                ultimo_motivo = res["status"]
                log.warning(
                    f"=> Fallo (intento {intento}): {res['status']}"
                )
                if res["status"] == "sin_detalle":
                    sin_detalle_seguidos += 1
                else:
                    sin_detalle_seguidos = 0

        if ip_bloqueada:
            break

        if not fondo_ok:
            fallidos.append((ruc, nombre, ultimo_motivo))
            if sin_detalle_seguidos >= MAX_SIN_DETALLE_SEGUIDOS:
                log.error(
                    f"{sin_detalle_seguidos} fondos seguidos sin detalle: "
                    "listado no responde bien. Deteniendo."
                )
                break

        esperar(PAUSA_ENTRE_FONDOS["base"], PAUSA_ENTRE_FONDOS["jitter"])

    # === Pase final: reintentar fondos que fallaron ========================
    if fallidos and not ip_bloqueada:
        separador("PASE FINAL — REINTENTOS DE FONDOS FALLIDOS")
        log.info(
            f"{len(fallidos)} fondo(s) fallaron. "
            "Re-navegando al portal para reintentar cada uno..."
        )
        fondos_a_reintentar = list(fallidos)
        fallidos.clear()

        for idx_retry, (ruc_r, nombre_r, motivo_prev) in enumerate(
            fondos_a_reintentar, 1
        ):
            pausa_base_retry = 15  # espera más larga entre reintentos finales
            log.info(
                f"\n  REINTENTO FINAL {idx_retry}/{len(fondos_a_reintentar)} "
                f"| RUC {ruc_r} | {nombre_r[:55]}"
            )
            log.info(f"  Motivo previo: {motivo_prev}")
            esperar(pausa_base_retry, 5)

            # Re-navegar para limpiar estado
            try:
                nav_r = navegar_al_listado(session)
                url_listado = nav_r["url_listado"]
                vs_listado  = nav_r["vs"]
                filas_r     = nav_r["fondos"]
            except IPBlockedError:
                ip_bloqueada = True
                log.error("IP BLOQUEADA en pase final. Deteniendo.")
                fallidos.append((ruc_r, nombre_r, "ip_bloqueada_retry_final"))
                break
            except Exception as e_nav:
                log.warning(f"  Error navegando en retry final: {e_nav}")
                fallidos.append((ruc_r, nombre_r, f"error_nav_final: {str(e_nav)[:80]}"))
                continue

            fondo_r = next(
                (f for f in filas_r if f["ruc"] == ruc_r), None
            )
            if fondo_r is None:
                log.warning(f"  RUC {ruc_r} no encontrado en listado.")
                fallidos.append((ruc_r, nombre_r, "no_en_listado_final"))
                continue

            try:
                res_r = scrape_caract_fondo(
                    session, url_listado, vs_listado, fondo_r
                )
            except IPBlockedError:
                ip_bloqueada = True
                log.error("IP BLOQUEADA en retry final. Deteniendo.")
                fallidos.append((ruc_r, nombre_r, "ip_bloqueada_retry_final"))
                break
            except Exception as e_r:
                log.error(f"  Error en retry final: {e_r}")
                fallidos.append((ruc_r, nombre_r, f"error_final: {str(e_r)[:120]}"))
                continue

            vs_listado = res_r.get("vs_listado") or vs_listado

            if res_r["status"] == "ok":
                campos_r = res_r["campos"]
                resultados.append(campos_r)
                procesados.add(ruc_r)
                _guardar_checkpoint(procesados, resultados)
                perm_c_r = campos_r.get("permanencia_cantidad") or "NA"
                perm_u_r = campos_r.get("permanencia_unidad") or "NA"
                cat_r    = campos_r.get("categoria_plazo", "?")
                log.info(
                    f"  => RECUPERADO  Permanencia: {perm_c_r} {perm_u_r}"
                    f"  =>  {cat_r}"
                )
            else:
                log.warning(f"  => Fallo definitivo: {res_r['status']}")
                fallidos.append((ruc_r, nombre_r, f"final:{res_r['status']}"))

        if not fallidos:
            log.info("Todos los fondos fallidos fueron RECUPERADOS exitosamente.")

    # === Resumen ===
    separador("RESUMEN EXTRACCIÓN")
    total_ok = len(procesados)
    nuevos   = total_ok - ya_hechos
    log.info(
        f"Procesados en esta sesión: {nuevos} nuevos | "
        f"Total acumulado: {total_ok}/{len(vigentes)} "
        f"({requests_realizados()} peticiones HTTP)"
    )

    if fallidos:
        log.warning(
            f"Fondos sin características ({len(fallidos)}) "
            "— fallaron incluso después de reintentos:"
        )
        for ruc_f, nombre_f, motivo in fallidos:
            log.warning(f"  - {ruc_f} | {motivo} | {nombre_f[:60]}")

    if ip_bloqueada:
        log.warning(
            "SESIÓN INTERRUMPIDA POR BLOQUEO DE IP. "
            "Espera 1-2 horas y vuelve a ejecutar."
        )
    elif total_ok < len(vigentes):
        log.info(f"Faltan {len(vigentes) - total_ok}. Ejecuta de nuevo para continuar.")
    else:
        log.info("Todos los fondos VIGENTES procesados.")

    # === Guardar resultados ===
    if resultados:
        _guardar_csv(resultados)
        try:
            _guardar_xlsx(resultados)
        except Exception as e:
            log.error(f"Error generando Excel: {e}")
        _actualizar_clasificacion(resultados)

    return resultados


# =========================================================================
# POST-PROCESAMIENTO
# =========================================================================

_COLS_CSV = [
    "ruc", "nombre", "administradora", "tipo_fondo_detectado",
    # Montos mínimos
    "valor_inicial_unidad", "saldo_minimo", "incremento_minimo",
    # Porcentaje de inversión
    "pct_inversion_pais", "pct_inversion_exterior",
    # Permanencia mínima
    "permanencia_cantidad", "permanencia_unidad", "permanencia_dias",
    # Cargos por rescate anticipado
    "rescate_porcentaje", "rescate_monto",
    # Tiempo previo para solicitud de rescate
    "tiempo_previo_cantidad", "tiempo_previo_unidad",
    # Políticas de endeudamiento
    "endeudamiento_porcentaje", "endeudamiento_plazo",
    # Descripción del proyecto
    "proyecto_descripcion", "proyecto_valor_total",
    "proyecto_monto_min_colocacion", "proyecto_plazo_colocacion",
    # Clasificación
    "categoria_plazo",
]


# ── Nombres de columnas legibles para el reporte Excel ───────────────────
_HEADER_EXCEL = {
    "nombre":                       "Fondo",
    "tipo_fondo_detectado":         "Tipo",
    "categoria_plazo":              "Categoría",
    "permanencia_dias":             "Perm.\n(Días)",
    "permanencia_cantidad":         "Perm.\n(Cant.)",
    "permanencia_unidad":           "Perm.\n(Unidad)",
    "valor_inicial_unidad":         "Val. Inicial\n($)",
    "saldo_minimo":                 "Saldo Mín.\n($)",
    "incremento_minimo":            "Increm. Mín.\n($)",
    "pct_inversion_pais":           "Inv. País\n(%)",
    "pct_inversion_exterior":       "Inv. Ext.\n(%)",
    "rescate_porcentaje":           "Rescate\n(%)",
    "rescate_monto":                "Rescate\n($)",
    "tiempo_previo_cantidad":       "Preaviso\n(Cant.)",
    "tiempo_previo_unidad":         "Preaviso\n(Unidad)",
    "endeudamiento_porcentaje":     "Endeud.\n(%)",
    "endeudamiento_plazo":          "Endeud.\n(Plazo)",
    "proyecto_descripcion":         "Proyecto",
    "proyecto_valor_total":         "Val. Proyecto\n($)",
    "proyecto_monto_min_colocacion": "Monto Mín.\nColoc. ($)",
    "proyecto_plazo_colocacion":    "Plazo\nColoc.",
    "ruc":                          "RUC",
}

# ── Orden de columnas en hojas de administradora (sin "administradora") ──
_COLS_XLSX = [
    "nombre", "tipo_fondo_detectado", "categoria_plazo",
    "permanencia_dias", "permanencia_cantidad", "permanencia_unidad",
    "valor_inicial_unidad", "saldo_minimo", "incremento_minimo",
    "pct_inversion_pais", "pct_inversion_exterior",
    "rescate_porcentaje", "rescate_monto",
    "tiempo_previo_cantidad", "tiempo_previo_unidad",
    "endeudamiento_porcentaje", "endeudamiento_plazo",
    "proyecto_descripcion", "proyecto_valor_total",
    "proyecto_monto_min_colocacion", "proyecto_plazo_colocacion",
    "ruc",
]

# ── Etiquetas legibles para categorías de plazo ────────────────────────
_CAT_LABEL = {
    "<30_DIAS":        "< 30 días",
    "30_90":           "30 – 90 días",
    "90_180":          "90 – 180 días",
    "180_361":         "180 – 361 días",
    ">361_DIAS":       "> 361 días",
    "FONDO_COLECTIVO": "Fondo Colectivo",
    "FONDO_COTIZADO":  "Fondo Cotizado",
}

_CAT_ORDEN = [
    "<30_DIAS", "30_90", "90_180", "180_361", ">361_DIAS",
    "FONDO_COLECTIVO", "FONDO_COTIZADO",
]

# ── Colores por categoría (para etiquetas en hojas de detalle) ─────────
_CAT_COLOR = {
    "<30_DIAS":        "C6EFCE",   # verde claro
    "30_90":           "BDD7EE",   # azul claro
    "90_180":          "FFF2CC",   # amarillo claro
    "180_361":         "F8CBAD",   # naranja claro
    ">361_DIAS":       "F4B6B6",   # rojo claro
    "FONDO_COLECTIVO": "D9D2E9",   # morado claro
    "FONDO_COTIZADO":  "D0E0E3",   # teal claro
}

# Headers del resumen con etiquetas cortas para categorías
_RES_HEADERS = [
    "Administradora", "Fondos",
    "< 30d", "30–90", "90–180", "180–361", "> 361d",
    "Colect.", "Cotiz.",
]


def _nombre_corto_admin(nombre_completo: str) -> str:
    """Extraer nombre comercial corto de la razón social completa.

    Ejemplo:
        'FIDEVAL S.A. ADMINISTRADORA DE FONDOS Y FIDEICOMISOS' → 'FIDEVAL'
        'AFP GENESIS ADMINISTRADORA DE FONDOS Y FIDEICOMISOS S.A.' → 'AFP GENESIS'
    """
    n = nombre_completo.upper().strip()

    # Quitar paréntesis y su contenido
    n = re.sub(r'\([^)]*\)', '', n).strip()

    # Quitar sufijos legales comunes (orden importa: más largo primero)
    for suf in (
        'ADMINISTRADORA DE FONDOS DE INVERSION Y FIDEICOMISOS',
        'ADMINISTRADORA DE FONDOS Y FIDEICOMISOS MERCANTILES',
        'ADMINISTRADORA DE FONDOS Y FIDEICOMISOS',
        'ADMINISTRADORA DE FONDOS',
        'FIDUCIARIA',
        'S.A.',
        'SOC. ANONIMA',
    ):
        n = n.replace(suf, ' ')

    # Colapsar espacios y quitar comas/puntos
    n = ' '.join(n.split()).strip(' ,.')

    # Si quedan dos palabras y la segunda contiene la primera (ej.
    # HOPE FIDUHOPE → FIDUHOPE; VANGUARDIA VANGUARDFONDOS → VANGUARDIA),
    # preferir el nombre más reconocible.
    partes = n.split()
    if len(partes) == 2:
        a, b = partes
        # Si una palabra contiene a la otra, quedarse con la más corta
        # (que suele ser el nombre comercial reconocible).
        if a in b:            # HOPE está en FIDUHOPE → FIDUHOPE
            n = b
        elif b in a:          # raro pero posible
            n = a
        elif len(n) > 22:     # Si es muy largo, quedarse con la primera
            n = a

    # Caso especial: "FUTURA, FUTURFID" → "FUTURFID"
    if ',' in n:
        partes_coma = [p.strip() for p in n.split(',') if p.strip()]
        if len(partes_coma) >= 2:
            n = partes_coma[-1]  # tomar la última parte (nombre comercial)

    return n or nombre_completo[:20]


def _limpiar_nombre_hoja(nombre: str) -> str:
    """Limpiar nombre para usar como pestaña de Excel (max 31 chars).

    Excel no permite: \\ / ? * [ ] :
    Usa nombre comercial corto para legibilidad.
    """
    nombre = _nombre_corto_admin(nombre)
    for ch in ('\\', '/', '?', '*', '[', ']', ':'):
        nombre = nombre.replace(ch, ' ')
    nombre = ' '.join(nombre.split())
    return nombre[:31].strip() or "HOJA"


def _val_limpio(valor, es_moneda=False, es_pct=False):
    """Limpiar valor para Excel: None→'', 0 no informativo→'-'.

    Para celdas numéricas se devuelve float cuando corresponde.
    """
    if valor is None or str(valor).strip().lower() in ('', 'none', 'nan'):
        return ""
    try:
        num = float(valor)
        if es_moneda or es_pct:
            if num == 0.0:
                return "–"
            return num
        return num
    except (ValueError, TypeError):
        return str(valor).strip()


def _guardar_csv(resultados: list):
    """Guardar todos los resultados en el CSV de características."""
    all_keys = set()
    for r in resultados:
        all_keys.update(r.keys())

    extras = sorted(all_keys - set(_COLS_CSV))
    cols = [c for c in _COLS_CSV if c in all_keys] + extras

    with open(FILE_OUTPUT, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=cols, extrasaction="ignore")
        writer.writeheader()
        for r in resultados:
            writer.writerow(r)

    log.info(f"CSV guardado: {FILE_OUTPUT} ({len(resultados)} fondos)")


def _guardar_xlsx(resultados: list):
    """Generar reporte Excel ejecutivo con una pestaña por administradora.

    Diseñado para presentación a gerencia:
      • Pestaña "RESUMEN" — dashboard con distribución por administradora
      • Una pestaña por administradora — fondos con formato profesional

    Mejoras de formato:
      - Nombres cortos de administradoras (legibles)
      - Categorías de plazo con texto legible y colores
      - Cabecera con identidad institucional por pestaña
      - Valores formateados (moneda, %, sin "None")
      - Columnas reordenadas por importancia
    """
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    wb = Workbook()

    # ── Paleta de colores ────────────────────────────────────────────
    AZUL_OSCURO   = "1F3864"
    AZUL_MEDIO    = "2F5496"
    AZUL_CLARO    = "D6E4F0"
    GRIS_CLARO    = "F2F2F2"
    GRIS_BORDE    = "B4B4B4"
    BLANCO        = "FFFFFF"
    GRIS_TEXTO    = "404040"
    GRIS_SUB      = "808080"

    # ── Estilos reutilizables ────────────────────────────────────────
    borde_fino = Border(
        left=Side("thin", color=GRIS_BORDE),
        right=Side("thin", color=GRIS_BORDE),
        top=Side("thin", color=GRIS_BORDE),
        bottom=Side("thin", color=GRIS_BORDE),
    )
    borde_grueso_abajo = Border(
        left=Side("thin", color=GRIS_BORDE),
        right=Side("thin", color=GRIS_BORDE),
        top=Side("thin", color=GRIS_BORDE),
        bottom=Side("medium", color=AZUL_OSCURO),
    )

    # Título principal
    stl_titulo = Font(bold=True, size=16, name="Calibri", color=AZUL_OSCURO)
    # Subtítulos de sección
    stl_seccion = Font(bold=True, size=12, name="Calibri", color=AZUL_MEDIO)
    # Headers de tabla
    stl_hdr_font = Font(bold=True, color=BLANCO, size=9, name="Calibri")
    stl_hdr_fill = PatternFill("solid", fgColor=AZUL_MEDIO)
    stl_hdr_align = Alignment(horizontal="center", vertical="center",
                              wrap_text=True)
    # Datos normales
    stl_dato = Font(size=9, name="Calibri", color=GRIS_TEXTO)
    stl_dato_negrita = Font(bold=True, size=9, name="Calibri", color=GRIS_TEXTO)
    # Fila alternada
    stl_alt_fill = PatternFill("solid", fgColor=GRIS_CLARO)
    # Total
    stl_total_fill = PatternFill("solid", fgColor=AZUL_OSCURO)
    stl_total_font = Font(bold=True, size=10, name="Calibri", color=BLANCO)
    # Cabecera de pestaña admin
    stl_admin_banner_fill = PatternFill("solid", fgColor=AZUL_OSCURO)
    stl_admin_banner_font = Font(bold=True, size=13, name="Calibri",
                                 color=BLANCO)
    stl_admin_sub_font = Font(size=10, name="Calibri", color=GRIS_SUB)

    # Columnas monetarias y porcentuales (para formateo)
    _COLS_MONEDA = {
        "valor_inicial_unidad", "saldo_minimo", "incremento_minimo",
        "rescate_monto", "proyecto_valor_total",
        "proyecto_monto_min_colocacion",
    }
    _COLS_PCT = {
        "pct_inversion_pais", "pct_inversion_exterior",
        "rescate_porcentaje", "endeudamiento_porcentaje",
    }

    # ── Agrupar por administradora ───────────────────────────────────
    por_admin = {}
    for r in resultados:
        admin = (r.get("administradora") or "SIN ADMINISTRADORA").strip()
        por_admin.setdefault(admin, []).append(r)

    fecha_ext = datetime.now().strftime('%d/%m/%Y %H:%M')

    # ==================================================================
    # HOJA  "RESUMEN"
    # ==================================================================
    ws = wb.active
    ws.title = "RESUMEN"
    ws.sheet_properties.tabColor = AZUL_OSCURO

    # ── Cabecera institucional ────────────────────────────────────────
    ws.merge_cells("A1:I1")
    c = ws["A1"]
    c.value = "CARACTERÍSTICAS DE FONDOS DE INVERSIÓN"
    c.font = stl_titulo
    c.alignment = Alignment(vertical="center")

    ws.merge_cells("A2:I2")
    ws["A2"].value = "Superintendencia de Compañías, Valores y Seguros del Ecuador (SCVS)"
    ws["A2"].font = Font(size=10, name="Calibri", color=GRIS_SUB)

    # Línea separadora (borde inferior grueso en fila 2)
    for ci in range(1, 10):
        ws.cell(row=2, column=ci).border = Border(
            bottom=Side("medium", color=AZUL_MEDIO))

    # Métricas resumen
    ws.merge_cells("A4:B4")
    ws["A4"].value = "Fecha de extracción:"
    ws["A4"].font = Font(size=10, name="Calibri", color=GRIS_SUB)
    ws["C4"] = fecha_ext
    ws["C4"].font = Font(bold=True, size=10, name="Calibri", color=GRIS_TEXTO)

    ws.merge_cells("A5:B5")
    ws["A5"].value = "Fondos procesados:"
    ws["A5"].font = Font(size=10, name="Calibri", color=GRIS_SUB)
    ws["C5"] = len(resultados)
    ws["C5"].font = Font(bold=True, size=14, name="Calibri", color=AZUL_OSCURO)

    ws.merge_cells("D5:E5")
    ws["D5"].value = "Administradoras:"
    ws["D5"].font = Font(size=10, name="Calibri", color=GRIS_SUB)
    ws["F5"] = len(por_admin)
    ws["F5"].font = Font(bold=True, size=14, name="Calibri", color=AZUL_OSCURO)

    # ── Tabla de distribución ─────────────────────────────────────────
    row = 7
    ws.cell(row=row, column=1,
            value="DISTRIBUCIÓN POR ADMINISTRADORA Y CATEGORÍA DE PLAZO"
            ).font = stl_seccion
    row += 1

    # Headers
    for ci, h in enumerate(_RES_HEADERS, 1):
        c = ws.cell(row=row, column=ci, value=h)
        c.font = stl_hdr_font
        c.fill = stl_hdr_fill
        c.alignment = stl_hdr_align
        c.border = borde_fino

    # Colores de header por categoría (cols 3-10)
    for ci, cat_key in enumerate(_CAT_ORDEN, 3):
        color = _CAT_COLOR.get(cat_key, GRIS_CLARO)
        # Sub-header con color de categoría debajo del header principal
        # (lo ponemos como fill del header para identificación visual)
        ws.cell(row=row, column=ci).fill = PatternFill("solid", fgColor=color)
        ws.cell(row=row, column=ci).font = Font(
            bold=True, size=9, name="Calibri", color=GRIS_TEXTO)

    total_por_cat = {cat: 0 for cat in _CAT_ORDEN}
    total_fondos = 0

    for idx, admin_name in enumerate(sorted(por_admin.keys())):
        row += 1
        fondos_admin = por_admin[admin_name]
        total_fondos += len(fondos_admin)
        cats = {}
        for f in fondos_admin:
            cat = f.get("categoria_plazo", ">361_DIAS")
            cats[cat] = cats.get(cat, 0) + 1

        # Nombre corto de administradora
        nombre_corto = _nombre_corto_admin(admin_name)
        c1 = ws.cell(row=row, column=1, value=nombre_corto)
        c1.font = stl_dato
        c1.border = borde_fino

        c2 = ws.cell(row=row, column=2, value=len(fondos_admin))
        c2.font = stl_dato_negrita
        c2.border = borde_fino
        c2.alignment = Alignment(horizontal="center")

        for ci, cat_key in enumerate(_CAT_ORDEN, 3):
            cnt = cats.get(cat_key, 0)
            total_por_cat[cat_key] += cnt
            c = ws.cell(row=row, column=ci,
                        value=cnt if cnt > 0 else "")
            c.border = borde_fino
            c.font = stl_dato
            c.alignment = Alignment(horizontal="center")

        # Fila alternada
        if idx % 2 == 1:
            for ci in range(1, 10):
                ws.cell(row=row, column=ci).fill = stl_alt_fill

    # ── Fila de TOTALES con estilo destacado ──────────────────────────
    row += 1
    c = ws.cell(row=row, column=1, value="TOTAL")
    c.font = stl_total_font
    c.fill = stl_total_fill
    c.border = borde_fino

    c = ws.cell(row=row, column=2, value=total_fondos)
    c.font = stl_total_font
    c.fill = stl_total_fill
    c.border = borde_fino
    c.alignment = Alignment(horizontal="center")

    for ci, cat_key in enumerate(_CAT_ORDEN, 3):
        c = ws.cell(row=row, column=ci, value=total_por_cat.get(cat_key, 0))
        c.font = stl_total_font
        c.fill = stl_total_fill
        c.border = borde_fino
        c.alignment = Alignment(horizontal="center")

    # ── Anchos del resumen ────────────────────────────────────────────
    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 9
    for ci in range(3, 10):
        ws.column_dimensions[get_column_letter(ci)].width = 10

    # Ocultar cuadrícula para aspecto más limpio
    ws.sheet_view.showGridLines = False

    # ==================================================================
    # PRE-CALCULAR NOMBRES DE PESTAÑA (para hipervínculos)
    # ==================================================================
    cols = _COLS_XLSX
    _tab_map = {}           # admin_name → sheet_name  (para links)
    _existing_tabs = {"RESUMEN"}
    for admin_name in sorted(por_admin.keys()):
        sn = _limpiar_nombre_hoja(admin_name)
        base = sn
        sufijo = 2
        while sn in _existing_tabs:
            sn = base[:28] + f"_{sufijo}"
            sufijo += 1
        _existing_tabs.add(sn)
        _tab_map[admin_name] = sn

    # ── Hipervínculos RESUMEN → pestañas de admin ────────────────────
    # Recorrer la tabla ya escrita y agregar links en columna A
    for admin_name in sorted(por_admin.keys()):
        sn = _tab_map[admin_name]
        # Buscar la fila donde está el nombre corto
        nombre_corto = _nombre_corto_admin(admin_name)
        for r_idx in range(9, ws.max_row + 1):
            cell = ws.cell(row=r_idx, column=1)
            if cell.value == nombre_corto:
                cell.hyperlink = f"#'{sn}'!A1"
                cell.font = Font(bold=False, size=9, name="Calibri",
                                 color="0563C1", underline="single")
                break

    # ==================================================================
    # HOJAS POR ADMINISTRADORA
    # ==================================================================
    for admin_name in sorted(por_admin.keys()):
        fondos_admin = por_admin[admin_name]
        nombre_corto = _nombre_corto_admin(admin_name)
        sheet_name = _tab_map[admin_name]

        ws_admin = wb.create_sheet(title=sheet_name)
        ws_admin.sheet_properties.tabColor = AZUL_MEDIO
        ws_admin.sheet_view.showGridLines = False

        # ── Banner con nombre de administradora ──────────────────────
        last_col_letter = get_column_letter(len(cols))
        # Banner: A-D para nombre, E para link "← RESUMEN",
        # F en adelante relleno azul
        ws_admin.merge_cells("A1:D1")
        c = ws_admin.cell(row=1, column=1)
        c.value = nombre_corto
        c.font = stl_admin_banner_font
        c.fill = stl_admin_banner_fill
        c.alignment = Alignment(vertical="center", horizontal="left",
                                indent=1)
        # Link "← RESUMEN" en columna E (cerca del nombre, visible)
        c_back = ws_admin.cell(row=1, column=5)
        c_back.value = "← RESUMEN"
        c_back.hyperlink = "#RESUMEN!A1"
        c_back.font = Font(bold=True, size=9, name="Calibri",
                           color=BLANCO, underline="single")
        c_back.fill = stl_admin_banner_fill
        c_back.alignment = Alignment(horizontal="center",
                                     vertical="center")
        # Rellenar resto del banner con azul oscuro
        for ci_banner in range(6, len(cols) + 1):
            c_fill = ws_admin.cell(row=1, column=ci_banner)
            c_fill.fill = stl_admin_banner_fill
        ws_admin.row_dimensions[1].height = 32

        # Fila 2: nombre completo + métricas
        ws_admin.merge_cells(f"A2:{last_col_letter}2")
        ws_admin["A2"].value = (
            f"{admin_name}  ·  {len(fondos_admin)} fondos  ·  {fecha_ext}"
        )
        ws_admin["A2"].font = stl_admin_sub_font
        ws_admin["A2"].alignment = Alignment(indent=1)

        # Fila 3: separador vacío
        ws_admin.row_dimensions[3].height = 6

        # ── Headers en fila 4 ────────────────────────────────────────
        hdr_row = 4
        ws_admin.row_dimensions[hdr_row].height = 36
        for ci, col_key in enumerate(cols, 1):
            c = ws_admin.cell(row=hdr_row, column=ci)
            c.value = _HEADER_EXCEL.get(col_key, col_key)
            c.font = stl_hdr_font
            c.fill = stl_hdr_fill
            c.alignment = stl_hdr_align
            c.border = borde_fino

        # ── Datos desde fila 5 ───────────────────────────────────────
        for ri, fondo in enumerate(fondos_admin):
            excel_row = hdr_row + 1 + ri

            for ci, col_key in enumerate(cols, 1):
                val = fondo.get(col_key, "")
                c = ws_admin.cell(row=excel_row, column=ci)

                # ── Formatear categoría de plazo ──
                if col_key == "categoria_plazo":
                    cat_raw = str(val).strip() if val else ">361_DIAS"
                    c.value = _CAT_LABEL.get(cat_raw, cat_raw)
                    color = _CAT_COLOR.get(cat_raw, "D9D9D9")
                    c.fill = PatternFill("solid", fgColor=color)
                    c.font = Font(bold=True, size=9, name="Calibri",
                                  color=GRIS_TEXTO)
                    c.alignment = Alignment(horizontal="center",
                                            vertical="center")
                    c.border = borde_fino
                    continue

                # ── RUC siempre como texto (evitar notación científica) ──
                if col_key == "ruc":
                    ruc_str = str(val).strip() if val else ""
                    # Quitar .0 si viene como float del JSON
                    if ruc_str.endswith('.0'):
                        ruc_str = ruc_str[:-2]
                    c.value = ruc_str
                    c.number_format = '@'   # formato texto
                    c.font = stl_dato
                    c.border = borde_fino
                    c.alignment = Alignment(horizontal="center",
                                            vertical="center")
                    if ri % 2 == 1:
                        c.fill = stl_alt_fill
                    continue

                # ── Formatear valores monetarios y porcentuales ──
                es_moneda = col_key in _COLS_MONEDA
                es_pct = col_key in _COLS_PCT
                val_limpio = _val_limpio(val, es_moneda, es_pct)

                c.value = val_limpio
                c.font = stl_dato
                c.border = borde_fino

                # Alineación según tipo
                if isinstance(val_limpio, (int, float)):
                    c.alignment = Alignment(horizontal="right",
                                            vertical="center")
                    if es_moneda:
                        c.number_format = '#,##0.00'
                    elif es_pct:
                        c.number_format = '0.00'
                elif col_key == "nombre":
                    c.alignment = Alignment(horizontal="left",
                                            vertical="center",
                                            wrap_text=True)
                    c.font = stl_dato_negrita
                else:
                    c.alignment = Alignment(horizontal="center",
                                            vertical="center")

                # ── Filas alternadas (solo si categoría no pintó) ──
                if ri % 2 == 1 and col_key != "categoria_plazo":
                    c.fill = stl_alt_fill

        # ── Autoajustar anchos ───────────────────────────────────────
        _ANCHOS_FIJOS = {
            "nombre": 42, "tipo_fondo_detectado": 15,
            "categoria_plazo": 16, "ruc": 16,
            "proyecto_descripcion": 30,
        }
        for ci, col_key in enumerate(cols, 1):
            if col_key in _ANCHOS_FIJOS:
                ancho = _ANCHOS_FIJOS[col_key]
            else:
                # Autoajustar: calcular ancho por contenido
                hdr_text = _HEADER_EXCEL.get(col_key, col_key)
                # Tomar la línea más larga del header (pueden tener \n)
                hdr_len = max(len(line) for line in hdr_text.split('\n'))
                max_len = hdr_len
                for row_cells in ws_admin.iter_rows(
                    min_row=hdr_row + 1, max_row=ws_admin.max_row,
                    min_col=ci, max_col=ci
                ):
                    for cell in row_cells:
                        if cell.value and cell.value != "–":
                            cell_len = len(str(cell.value))
                            max_len = max(max_len, min(cell_len, 25))
                ancho = min(max_len + 3, 20)
            ws_admin.column_dimensions[get_column_letter(ci)].width = ancho

        # ── Congelar debajo de headers ────────────────────────────────
        ws_admin.freeze_panes = f"A{hdr_row + 1}"

        # ── Autofiltro solo en headers ────────────────────────────────
        last_data_row = hdr_row + len(fondos_admin)
        ws_admin.auto_filter.ref = (
            f"A{hdr_row}:{last_col_letter}{last_data_row}"
        )

    # ==================================================================
    # GUARDAR
    # ==================================================================
    wb.save(FILE_OUTPUT_XLSX)
    log.info(
        f"Excel guardado: {FILE_OUTPUT_XLSX} "
        f"({len(resultados)} fondos, {len(por_admin)} pestañas)"
    )


def _actualizar_clasificacion(resultados: list):
    """Actualizar clasificacion_fondos_plazo.csv con las categorías extraídas.
    Solo sobreescribe fondos cuya categoría cambió."""
    if not FILE_CLASIF.exists():
        log.warning(f"{FILE_CLASIF} no encontrado. No se actualiza clasificación.")
        return

    try:
        df_clasif = pd.read_csv(FILE_CLASIF, dtype=str)
    except Exception as e:
        log.error(f"Error leyendo {FILE_CLASIF}: {e}")
        return

    if "RUC" not in df_clasif.columns:
        log.warning("Columna 'RUC' no encontrada en clasificación. Nada que actualizar.")
        return

    por_ruc = {r["ruc"]: r for r in resultados if r.get("ruc")}
    actualizados = 0

    for idx, row in df_clasif.iterrows():
        ruc = str(row.get("RUC", "")).strip()
        if ruc not in por_ruc:
            continue

        campos = por_ruc[ruc]
        nueva_cat = campos.get("categoria_plazo", "")
        if not nueva_cat:
            continue

        cat_actual = str(row.get("CATEGORIA_PLAZO", "")).strip()
        if cat_actual != nueva_cat:
            df_clasif.at[idx, "CATEGORIA_PLAZO"] = nueva_cat
            df_clasif.at[idx, "CONFIANZA"] = "AUTO_SCRAPE"
            perm_c = campos.get("permanencia_cantidad", "")
            perm_u = campos.get("permanencia_unidad", "")
            df_clasif.at[idx, "NOTA"] = f"Perm: {perm_c} {perm_u} (scrape)"
            actualizados += 1

    if actualizados > 0:
        df_clasif.to_csv(FILE_CLASIF, index=False)
        log.info(
            f"Clasificación actualizada: {actualizados} fondos en {FILE_CLASIF.name}"
        )

        if "CATEGORIA_PLAZO" in df_clasif.columns:
            conteo = df_clasif["CATEGORIA_PLAZO"].value_counts()
            log.info("Distribución de categorías:")
            for cat, cnt in conteo.items():
                log.info(f"  {cat}: {cnt}")
    else:
        log.info("Clasificación sin cambios nuevos.")


# =========================================================================
# EJECUTAR
# =========================================================================

if __name__ == "__main__":
    try:
        scrape_caracteristicas()
    except IPBlockedError as e:
        log.error(str(e))
        sys.exit(1)
    except KeyboardInterrupt:
        log.info("Interrumpido por el usuario")
        sys.exit(0)
    except Exception as e:
        log.error(f"Error fatal: {e}", exc_info=True)
        sys.exit(1)
