#!/usr/bin/env python3
# ============================================================
# 05_scrape_caracteristicas_fondo.py
# ============================================================
# Extrae "CARACTERÍSTICAS DEL FONDO DE INVERSIÓN" de cada fondo
# en el portal SCVS.  Los datos se leen directamente de la vista
# HTML (DOM renderizado), NO de un archivo Excel descargable.
#
# Campos extraídos por fondo:
#   - Montos mínimos (valor inicial, saldo mínimo, incremento)
#   - Porcentaje de inversión (país / exterior)
#   - Permanencia mínima (cantidad + unidad)
#   - Cargos por rescate anticipado (porcentaje + monto)
#   - Tiempo previo solicitud rescate (cantidad + unidad)
#   - Políticas de endeudamiento (porcentaje + plazo)
#   - Descripción del proyecto (valor total, monto colocación, plazo)
#
# Dependencias: selenium, webdriver-manager, pandas
# Salida:
#   data/caracteristicas/caracteristicas_fondos.csv  → datos completos
#   clasificacion_fondos_plazo.csv                    → actualizado
#
# Pipeline:  Se ejecuta EN PARALELO con Job 1 (scrape resumen)
#            y ANTES del reporte visual
#
# Uso:  python Scripts/05_scrape_caracteristicas_fondo.py
# ============================================================

import os
import re
import json
import time
import sys
import traceback
from datetime import datetime, date
from pathlib import Path

import pandas as pd
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import (
    TimeoutException, NoSuchElementException,
    StaleElementReferenceException, WebDriverException
)

try:
    from webdriver_manager.chrome import ChromeDriverManager
    USE_WDM = True
except ImportError:
    USE_WDM = False


# ═══════════════════════════════════════════════════════════════
# 1.  CONFIGURACIÓN
# ═══════════════════════════════════════════════════════════════
PORTAL_URL = (
    "https://appscvsgen.supercias.gob.ec/"
    "consultaCompanias/mercadoValores/catastroEntesMv.jsf"
)

DIR_DATA      = Path("data")
DIR_CARACT    = DIR_DATA / "caracteristicas"
FILE_OUTPUT   = DIR_CARACT / "caracteristicas_fondos.csv"
FILE_CLASIF   = Path("clasificacion_fondos_plazo.csv")
FILE_CKPT     = DIR_CARACT / ".checkpoint_caract.json"

# Tiempos de espera (segundos)
WAIT_PAGE     = 8        # Aumentado: GH Actions es más lento
WAIT_AJAX     = 4
WAIT_TAB      = 3
MAX_RETRY     = 3
WAIT_BETWEEN  = 1
WAIT_TILE_MAX = 30       # Máx espera para que tiles aparezcan
NAV_RETRIES   = 3        # Reintentos de navegación inicial

DIR_CARACT.mkdir(parents=True, exist_ok=True)
DIR_DEBUG = Path("BDD Final/debug")
DIR_DEBUG.mkdir(parents=True, exist_ok=True)


def ts():
    return datetime.now().strftime("%H:%M:%S")

def log(msg):
    print(f"[{ts()}] {msg}", flush=True)


log("=== 05_scrape_caracteristicas_fondo.py ===")
log(f"Inicio: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")


# ═══════════════════════════════════════════════════════════════
# 2.  HELPERS DE PARSEO
# ═══════════════════════════════════════════════════════════════

def limpiar_numero_ec(x: str) -> float:
    """Limpiar número formato EC: '1.000,50' → 1000.50"""
    if not x or not isinstance(x, str) or x.strip() == "":
        return None
    x = x.strip()
    x = x.replace(".", "").replace(",", ".")
    try:
        return float(x)
    except ValueError:
        return None


def clasificar_permanencia(cantidad: str, unidad: str) -> str:
    """
    Clasificar fondo por permanencia mínima → código categoría.
    Retorna: <30_DIAS, 30_90, 90_180, 180_361, >361_DIAS, REVISAR
    """
    try:
        cant = float(str(cantidad).replace(",", "."))
    except (ValueError, TypeError):
        return "REVISAR"

    if cant < 0:
        return "REVISAR"

    unidad_up = (unidad or "").strip().upper()

    factores = {
        "DIA": 1, "DIAS": 1, "DÍA": 1, "DÍAS": 1,
        "MES": 30, "MESES": 30,
        "SEMANA": 7, "SEMANAS": 7,
        "AÑO": 365, "AÑOS": 365, "ANO": 365, "ANOS": 365,
    }

    factor = factores.get(unidad_up)
    if factor is None:
        return "REVISAR"

    total_dias = cant * factor

    if total_dias < 30:
        return "<30_DIAS"
    elif total_dias <= 90:
        return "30_90"
    elif total_dias <= 180:
        return "90_180"
    elif total_dias <= 361:
        return "180_361"
    else:
        return ">361_DIAS"


def permanencia_a_dias(cantidad: str, unidad: str) -> float:
    """Convertir permanencia a días numéricos."""
    try:
        cant = float(str(cantidad).replace(",", "."))
    except (ValueError, TypeError):
        return None

    unidad_up = (unidad or "").strip().upper()
    factores = {
        "DIA": 1, "DIAS": 1, "DÍA": 1, "DÍAS": 1,
        "MES": 30, "MESES": 30,
        "SEMANA": 7, "SEMANAS": 7,
        "AÑO": 365, "AÑOS": 365, "ANO": 365, "ANOS": 365,
    }
    factor = factores.get(unidad_up)
    if factor is None:
        return None
    return cant * factor


def parsear_texto_caracteristicas(texto_raw: str) -> dict:
    """
    Parsear texto de características extraído del DOM.
    Campos ambiguos como 'Cantidad' y 'Unidad de tiempo' aparecen
    varias veces; se desambiguan por la sección activa.
    """
    res = {
        "valor_inicial_unidad": None,
        "saldo_minimo": None,
        "incremento_minimo": None,
        "pct_inversion_pais": None,
        "pct_inversion_exterior": None,
        "permanencia_cantidad": None,
        "permanencia_unidad": None,
        "rescate_pct": None,
        "rescate_monto": None,
        "tiempo_previo_cantidad": None,
        "tiempo_previo_unidad": None,
        "endeudamiento_pct": None,
        "endeudamiento_plazo": None,
        "descripcion": None,
        "valor_total": None,
        "monto_min_colocacion": None,
        "plazo_colocacion": None,
    }

    if not texto_raw or len(texto_raw) < 10:
        return res

    lineas = [l.strip() for l in texto_raw.split("\n") if l.strip()]
    if not lineas:
        return res

    seccion = "inicio"
    i = 0

    while i < len(lineas):
        l = lineas[i]
        l_low = l.lower()

        # --- Detectar encabezados de sección (líneas SIN ":") ---
        if ":" not in l:
            if re.search(r"montos m[ií]n", l_low):
                seccion = "montos"
            elif "porcentaje de inv" in l_low:
                seccion = "inversion"
            elif re.search(r"permanencia m[ií]n", l_low):
                seccion = "permanencia"
            elif "cargos por rescate" in l_low:
                seccion = "rescate"
            elif "tiempo previo" in l_low:
                seccion = "tiempo_previo"
            elif re.search(r"pol[ií]ticas.*endeudamiento", l_low):
                seccion = "endeudamiento"
            elif re.search(r"descripci[oó]n.*proyecto", l_low):
                seccion = "proyecto"
            elif re.search(r"informaci[oó]n.*rescate", l_low):
                seccion = "info_rescate"
            i += 1
            continue

        # --- Extraer label: valor ---
        pos_colon = l.index(":")
        label = l[:pos_colon].strip().lower()
        valor = l[pos_colon + 1:].strip()

        # Si valor vacío → tomar la siguiente línea
        if not valor and i + 1 < len(lineas):
            next_l = lineas[i + 1].strip()
            is_value = ":" not in next_l or bool(re.match(r'^[\d.,\- ]+$', next_l))
            if is_value:
                valor = next_l
                i += 1

        # --- Mapear al campo correcto (label + sección) ---

        # Montos mínimos
        if "valor inicial" in label:
            res["valor_inicial_unidad"] = valor
        elif "saldo m" in label:
            res["saldo_minimo"] = valor
        elif "incremento" in label:
            res["incremento_minimo"] = valor

        # Porcentaje inversión
        elif re.search(r"en el pa[ií]s", label):
            res["pct_inversion_pais"] = valor
        elif "en el exterior" in label:
            res["pct_inversion_exterior"] = valor

        # Campos ambiguos: usar sección para desambiguar
        elif label == "cantidad":
            if seccion == "permanencia":
                res["permanencia_cantidad"] = valor
            elif seccion == "tiempo_previo":
                res["tiempo_previo_cantidad"] = valor

        elif "unidad de tiempo" in label:
            if seccion == "permanencia":
                res["permanencia_unidad"] = valor
            elif seccion == "tiempo_previo":
                res["tiempo_previo_unidad"] = valor

        elif label == "porcentaje":
            if seccion == "rescate":
                res["rescate_pct"] = valor
            elif seccion == "endeudamiento":
                res["endeudamiento_pct"] = valor

        elif label == "monto" and seccion == "rescate":
            res["rescate_monto"] = valor

        elif label == "plazo" and seccion == "endeudamiento":
            res["endeudamiento_plazo"] = valor

        # Descripción proyecto
        elif label.startswith("descripci") and seccion == "proyecto":
            res["descripcion"] = valor
        elif "valor total" in label:
            res["valor_total"] = valor
        elif re.search(r"monto m[ií]n.*colocaci", label):
            res["monto_min_colocacion"] = valor
        elif "plazo de colocaci" in label:
            res["plazo_colocacion"] = valor

        i += 1

    return res


# ═══════════════════════════════════════════════════════════════
# 3.  CADENAS JAVASCRIPT PARA INTERACCIÓN CON EL DOM
# ═══════════════════════════════════════════════════════════════

JS_CLICK_FONDOS_INV = """
(function() {
  var imgs = document.querySelectorAll("img");
  for (var i = 0; i < imgs.length; i++) {
    if (imgs[i].src && imgs[i].src.indexOf("fondos_inversion") !== -1) {
      var link = imgs[i].closest("a") || imgs[i].parentElement;
      if (link) { link.click(); return "TILE_CLICKED"; }
    }
  }
  var links = document.querySelectorAll("a");
  for (var i = 0; i < links.length; i++) {
    if (links[i].textContent.toLowerCase().indexOf("fondos de invers") !== -1) {
      links[i].click(); return "TEXT_CLICKED";
    }
  }
  return "NOT_FOUND";
})()
"""

JS_PAGINACION = """
(function() {
  var info = { total_filas: 0, total_paginas: 1, pagina_actual: 1, paginator_text: "" };
  var tbodies = document.querySelectorAll("tbody.ui-datatable-data, tbody");
  for (var t = 0; t < tbodies.length; t++) {
    var rows = tbodies[t].querySelectorAll("tr");
    if (rows.length > 0) { info.total_filas = rows.length; break; }
  }
  var pages = document.querySelectorAll(".ui-paginator-page");
  if (pages.length > 0) {
    info.total_paginas = pages.length;
    for (var p = 0; p < pages.length; p++) {
      if (pages[p].classList.contains("ui-state-active"))
        info.pagina_actual = p + 1;
    }
  }
  var curEl = document.querySelector(".ui-paginator-current");
  info.paginator_text = curEl ? curEl.textContent.trim() : "";
  return JSON.stringify(info);
})()
"""

JS_EXTRAER_TABLA = """
(function() {
  var result = [];
  var tbodies = document.querySelectorAll("tbody.ui-datatable-data, tbody");
  var tbody = null;
  for (var t = 0; t < tbodies.length; t++) {
    if (tbodies[t].querySelectorAll("tr").length > 1) {
      tbody = tbodies[t]; break;
    }
  }
  if (!tbody) return JSON.stringify(result);
  var rows = tbody.querySelectorAll("tr");
  for (var r = 0; r < rows.length; r++) {
    var cells = rows[r].querySelectorAll("td");
    var cellTexts = [];
    for (var c = 0; c < cells.length; c++)
      cellTexts.push(cells[c].innerText.trim());
    var btns = rows[r].querySelectorAll(
      "a[onclick], button[onclick], .ui-commandlink, a.ui-commandlink"
    );
    result.push({ idx: r, cells: cellTexts, has_button: btns.length > 0 });
  }
  return JSON.stringify(result);
})()
"""

JS_CLICK_DETALLE_TPL = """
(function() {{
  var rowIdx = {row_idx};
  var tbodies = document.querySelectorAll("tbody.ui-datatable-data, tbody");
  var tbody = null;
  for (var t = 0; t < tbodies.length; t++) {{
    if (tbodies[t].querySelectorAll("tr").length > 1) {{
      tbody = tbodies[t]; break;
    }}
  }}
  if (!tbody) return "NO_TABLE";
  var rows = tbody.querySelectorAll("tr");
  if (rowIdx >= rows.length) return "ROW_OUT_OF_RANGE";
  var row = rows[rowIdx];
  var btns = row.querySelectorAll(
    "a[onclick], button[onclick], .ui-commandlink, a.ui-commandlink, a, button"
  );
  for (var i = 0; i < btns.length; i++) {{
    var txt = (btns[i].textContent || "").toLowerCase().trim();
    if (txt.indexOf("consultar") !== -1 || txt.indexOf("detalle") !== -1 ||
        txt.indexOf("ver") !== -1) {{
      btns[i].click();
      return "CLICKED:" + btns[i].textContent.trim();
    }}
  }}
  for (var i = 0; i < btns.length; i++) {{
    if (btns[i].hasAttribute("onclick")) {{
      btns[i].click();
      return "CLICKED_FALLBACK:" + (btns[i].textContent || "").trim();
    }}
  }}
  if (btns.length > 0) {{
    btns[0].click();
    return "CLICKED_FIRST:" + (btns[0].textContent || "").trim();
  }}
  return "NO_BUTTON";
}})()
"""

JS_CLICK_TAB_CARACT = """
(function() {
  var tabs = document.querySelectorAll(
    ".ui-tabs-nav li a, .ui-tabmenu-nav li a, a[role=tab], .ui-tabs-header a"
  );
  for (var i = 0; i < tabs.length; i++) {
    var txt = (tabs[i].textContent || "").toLowerCase();
    if (txt.indexOf("caracter") !== -1) {
      tabs[i].click();
      return "TAB_CLICKED:" + tabs[i].textContent.trim();
    }
    if (txt.indexOf("informaci") !== -1 && txt.indexOf("general") !== -1) {
      tabs[i].click();
      return "TAB_INFO_CLICKED:" + tabs[i].textContent.trim();
    }
  }
  var headers = document.querySelectorAll(
    ".ui-accordion-header a, .ui-fieldset-toggler, .ui-panel-titlebar"
  );
  for (var i = 0; i < headers.length; i++) {
    var txt = (headers[i].textContent || "").toLowerCase();
    if (txt.indexOf("caracter") !== -1) {
      headers[i].click();
      return "ACCORDION_CLICKED:" + headers[i].textContent.trim();
    }
  }
  var body = document.body.innerText || "";
  if (body.indexOf("Permanencia") !== -1 && body.indexOf("Cantidad") !== -1)
    return "ALREADY_VISIBLE";
  return "TAB_NOT_FOUND";
})()
"""

JS_EXTRAER_CARACT = r"""
(function() {
  var body = document.body.innerText || "";
  var containers = document.querySelectorAll(
    ".ui-panel-content, .ui-fieldset-content, .ui-tabs-panel, " +
    ".ui-outputpanel, div[id*=panel], div[id*=caract], " +
    "div[id*=Caract], div[id*=info]"
  );
  for (var c = 0; c < containers.length; c++) {
    var el = containers[c];
    if (el.offsetParent === null && el.style.display === "none") continue;
    var txt = el.innerText || "";
    if (txt.indexOf("Permanencia") !== -1 && txt.indexOf("Cantidad") !== -1 &&
        txt.length < 5000)
      return txt;
  }
  var searchTerms = ["CARACTERÍSTICAS", "CARACTERISTICAS",
                     "Características", "Permanencia m"];
  var idx = -1;
  for (var s = 0; s < searchTerms.length; s++) {
    idx = body.indexOf(searchTerms[s]);
    if (idx !== -1) break;
  }
  if (idx !== -1) {
    var end = idx + 3000;
    var nextSections = ["INFORMACIÓN PERIÓDICA", "Estados financieros",
                        "Resumen Diario", "Información periódica",
                        "CATÁLOGO", "Volver"];
    for (var n = 0; n < nextSections.length; n++) {
      var ns = body.indexOf(nextSections[n], idx + 50);
      if (ns !== -1 && ns < end) end = ns;
    }
    return body.substring(idx, end);
  }
  idx = body.indexOf("Permanencia");
  if (idx !== -1) {
    var start = Math.max(0, idx - 500);
    return body.substring(start, Math.min(start + 3000, body.length));
  }
  return "NO_DATA_FOUND";
})()
"""

JS_INFO_FONDO_DETALLE = r"""
(function() {
  var info = { nombre: "", ruc: "", admin: "", tipo: "", estado: "" };
  var body = document.body.innerText || "";
  var headers = document.querySelectorAll(
    "h1, h2, h3, .ui-panel-title, span.titulo, div.titulo, td.titulo, .ui-outputlabel"
  );
  for (var h = 0; h < headers.length; h++) {
    var txt = headers[h].innerText.trim();
    if (txt.length > 3 && txt.length < 200 &&
        txt.indexOf("PORTAL") === -1 && txt.indexOf("CATASTRO") === -1 &&
        txt.indexOf("CONSULTA") === -1) {
      info.nombre = txt; break;
    }
  }
  var rucMatch = body.match(/(\d{10,13})/);
  if (rucMatch) info.ruc = rucMatch[1];
  if (body.indexOf("VIGENTE") !== -1)    info.estado = "VIGENTE";
  else if (body.indexOf("LIQUIDADO") !== -1) info.estado = "LIQUIDADO";
  else if (body.indexOf("INACTIVO") !== -1)  info.estado = "INACTIVO";
  if (body.indexOf("Colectivo") !== -1 || body.indexOf("COLECTIVO") !== -1)
    info.tipo = "FONDO_COLECTIVO";
  else if (body.indexOf("Cotizado") !== -1 || body.indexOf("COTIZADO") !== -1)
    info.tipo = "FONDO_COTIZADO";
  else if (body.indexOf("Administrado") !== -1 || body.indexOf("ADMINISTRADO") !== -1)
    info.tipo = "ADMINISTRADO";
  return JSON.stringify(info);
})()
"""

JS_IR_A_PAGINA_TPL = """
(function() {{
  var pageNum = {page_num};
  var pages = document.querySelectorAll(".ui-paginator-page");
  for (var i = 0; i < pages.length; i++) {{
    if (pages[i].textContent.trim() === String(pageNum)) {{
      pages[i].click();
      return "PAGE_CLICKED:" + pageNum;
    }}
  }}
  var nextBtn = document.querySelector(
    ".ui-paginator-next:not(.ui-state-disabled)"
  );
  if (nextBtn) {{ nextBtn.click(); return "NEXT_CLICKED"; }}
  return "PAGE_NOT_FOUND";
}})()
"""


# ═══════════════════════════════════════════════════════════════
# 4.  FUNCIONES DE NAVEGACIÓN CON SELENIUM
# ═══════════════════════════════════════════════════════════════

def iniciar_chrome() -> webdriver.Chrome:
    """Iniciar sesión de Chrome headless."""
    log("Iniciando Chrome headless...")
    options = Options()
    options.add_argument("--headless=new")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--disable-gpu")
    options.add_argument("--window-size=1366,900")
    options.add_argument("--disable-extensions")
    options.add_argument("--disable-infobars")
    options.add_argument(
        "--user-agent=Mozilla/5.0 (X11; Linux x86_64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/120.0.0.0 Safari/537.36"
    )

    # Buscar Chrome binario
    chrome_bin = os.environ.get("CHROMOTE_CHROME") or os.environ.get("CHROME_BIN")
    if chrome_bin:
        options.binary_location = chrome_bin

    try:
        if USE_WDM:
            service = Service(ChromeDriverManager().install())
            driver = webdriver.Chrome(service=service, options=options)
        else:
            driver = webdriver.Chrome(options=options)
    except Exception as e:
        log(f"Error con webdriver-manager, intentando directo: {e}")
        driver = webdriver.Chrome(options=options)

    driver.set_page_load_timeout(60)
    driver.implicitly_wait(5)
    log("Chrome listo")
    return driver


def js_eval(driver: webdriver.Chrome, js_code: str) -> str:
    """Evaluar JavaScript de forma segura."""
    try:
        result = driver.execute_script(f"return {js_code}")
        return result
    except Exception as e:
        log(f"  JS error: {e}")
        return None


def _guardar_screenshot_debug(driver: webdriver.Chrome, nombre: str):
    """Guardar screenshot en carpeta de debug para diagnóstico en GH Actions."""
    try:
        path = DIR_DEBUG / f"{nombre}_{datetime.now().strftime('%H%M%S')}.png"
        driver.save_screenshot(str(path))
        log(f"  📸 Screenshot guardado: {path}")
    except Exception as e:
        log(f"  ⚠ No se pudo guardar screenshot: {e}")


def _debug_estado_pagina(driver: webdriver.Chrome, contexto: str):
    """Imprimir información de diagnóstico sobre el estado actual de la página."""
    try:
        titulo = driver.title or "(sin título)"
        url    = driver.current_url or "(sin URL)"
        body_len = driver.execute_script(
            "return (document.body && document.body.innerText) "
            "? document.body.innerText.length : 0"
        ) or 0
        n_imgs = driver.execute_script(
            "return document.querySelectorAll('img').length"
        ) or 0
        n_links = driver.execute_script(
            "return document.querySelectorAll('a').length"
        ) or 0
        log(f"  [{contexto}] Título: {titulo[:80]}")
        log(f"  [{contexto}] URL: {url[:100]}")
        log(f"  [{contexto}] Body: {body_len} chars | "
            f"Imágenes: {n_imgs} | Links: {n_links}")
    except Exception as e:
        log(f"  [{contexto}] Error obteniendo estado: {e}")


def _esperar_tiles_fondos(driver: webdriver.Chrome) -> bool:
    """
    Esperar a que la página del portal cargue completamente y los tiles
    estén visibles.  Usa WebDriverWait con múltiples estrategias.
    Retorna True si los tiles se detectaron, False si no.
    """
    # Estrategia 1: esperar img con src que contenga "fondos_inversion"
    try:
        log("  Esperando tiles (img 'fondos_inversion')...")
        WebDriverWait(driver, WAIT_TILE_MAX).until(
            lambda d: d.execute_script("""
                var imgs = document.querySelectorAll('img');
                for (var i = 0; i < imgs.length; i++) {
                    if (imgs[i].src && imgs[i].src.indexOf('fondos_inversion') !== -1)
                        return true;
                }
                return false;
            """)
        )
        log("  ✓ Tile img detectado")
        return True
    except TimeoutException:
        log("  ⚠ Timeout esperando img 'fondos_inversion'")

    # Estrategia 2: esperar enlaces con texto "Fondos de invers"
    try:
        log("  Esperando tiles (link con texto 'Fondos')...")
        WebDriverWait(driver, 10).until(
            lambda d: d.execute_script("""
                var links = document.querySelectorAll('a');
                for (var i = 0; i < links.length; i++) {
                    if (links[i].textContent.toLowerCase().indexOf('fondos de invers') !== -1)
                        return true;
                }
                return false;
            """)
        )
        log("  ✓ Tile link por texto detectado")
        return True
    except TimeoutException:
        log("  ⚠ Timeout esperando link con texto 'Fondos'")

    # Estrategia 3: esperar que la página tenga al menos N imágenes
    #   (el portal tiene múltiples tiles con imágenes)
    try:
        log("  Esperando renderizado general (≥3 imágenes)...")
        WebDriverWait(driver, 10).until(
            lambda d: d.execute_script(
                "return document.querySelectorAll('img').length >= 3"
            )
        )
        log("  ✓ Página con imágenes cargada")
        return True
    except TimeoutException:
        log("  ⚠ Timeout esperando imágenes generales")

    return False


def navegar_a_lista_fondos(driver: webdriver.Chrome) -> dict:
    """
    Navegar al portal y llegar a la lista de fondos.
    Con reintentos y waits explícitos para ambientes CI/CD.
    """
    ultimo_error = None

    for intento in range(1, NAV_RETRIES + 1):
        try:
            if intento > 1:
                log(f"\n  ⟳ Reintento de navegación {intento}/{NAV_RETRIES}...")
                time.sleep(WAIT_PAGE * intento)  # Wait creciente

            log("Navegando al portal SCVS...")
            driver.get(PORTAL_URL)

            # Esperar carga inicial de la página
            try:
                WebDriverWait(driver, 20).until(
                    lambda d: d.execute_script(
                        "return document.readyState === 'complete'"
                    )
                )
                log("  Página cargada (readyState=complete)")
            except TimeoutException:
                log("  ⚠ Timeout en readyState, continuando...")

            # Pausa base + espera explícita de tiles
            time.sleep(WAIT_PAGE)
            _debug_estado_pagina(driver, f"pre-tile intento {intento}")

            tiles_ok = _esperar_tiles_fondos(driver)

            if not tiles_ok:
                _guardar_screenshot_debug(driver, f"tiles_no_encontrados_intento{intento}")
                _debug_estado_pagina(driver, f"post-wait intento {intento}")
                log(f"  ✗ Tiles no detectados en intento {intento}")
                ultimo_error = RuntimeError(
                    f"Tiles no encontrados tras espera (intento {intento})"
                )
                # Reiniciar navegador si es el penúltimo intento
                if intento == NAV_RETRIES - 1:
                    log("  ⟳ Refrescando página completa...")
                    driver.refresh()
                    time.sleep(WAIT_PAGE)
                continue

            # Click en tile "Fondos de inversión"
            log("Clickeando tile 'Fondos de inversión'...")
            status = js_eval(driver, JS_CLICK_FONDOS_INV)

            if not status or "NOT_FOUND" in str(status):
                _guardar_screenshot_debug(driver, f"tile_click_fail_intento{intento}")
                log(f"  ✗ JS devolvió: {status}")
                ultimo_error = RuntimeError(
                    f"Tile detectado pero click falló: {status} (intento {intento})"
                )
                continue

            log(f"  Tile: {status}")

            # Esperar navegación post-click (JSF AJAX)
            time.sleep(WAIT_AJAX)

            # Esperar a que la URL cambie (redirección JSF)
            try:
                WebDriverWait(driver, 20).until(
                    lambda d: "listado" in d.current_url.lower()
                    or "preliminar" in d.current_url.lower()
                    or d.current_url != PORTAL_URL
                )
                log("  ✓ Redirección detectada")
            except TimeoutException:
                log("  ⚠ Timeout esperando redirección, verificando...")

            time.sleep(WAIT_PAGE)

            # Esperar que la tabla de fondos aparezca
            try:
                WebDriverWait(driver, 15).until(
                    lambda d: d.execute_script("""
                        var tbodies = document.querySelectorAll(
                            'tbody.ui-datatable-data, tbody'
                        );
                        for (var t = 0; t < tbodies.length; t++) {
                            if (tbodies[t].querySelectorAll('tr').length > 1)
                                return true;
                        }
                        return false;
                    """)
                )
                log("  ✓ Tabla de fondos visible")
            except TimeoutException:
                log("  ⚠ Timeout esperando tabla, continuando con lo que hay")

            # Capturar URL de la lista
            list_url = driver.current_url
            log(f"  URL lista: {list_url[:90]}")

            # Info de paginación
            pag_json = js_eval(driver, JS_PAGINACION)
            pag_info = json.loads(pag_json) if pag_json else {
                "total_filas": 0, "total_paginas": 1, "pagina_actual": 1
            }
            log(f"  Fondos en esta página: {pag_info['total_filas']} | "
                f"Páginas: {pag_info['total_paginas']} | "
                f"Actual: {pag_info['pagina_actual']}")
            if pag_info.get("paginator_text"):
                log(f"  Paginador: {pag_info['paginator_text']}")

            # Verificar que realmente hay filas
            if pag_info["total_filas"] == 0:
                _guardar_screenshot_debug(driver, f"tabla_vacia_intento{intento}")
                log("  ⚠ Tabla sin filas, reintentando...")
                ultimo_error = RuntimeError(
                    f"Tabla sin filas (intento {intento})"
                )
                continue

            # ¡Éxito!
            return {"url": list_url, "pag_info": pag_info}

        except WebDriverException as e:
            log(f"  ✗ WebDriver error: {e}")
            _guardar_screenshot_debug(driver, f"webdriver_error_intento{intento}")
            ultimo_error = e
            continue

    # Agotados los reintentos
    _guardar_screenshot_debug(driver, "nav_fallida_final")
    raise RuntimeError(
        f"No se pudo navegar a la lista de fondos tras {NAV_RETRIES} intentos. "
        f"Último error: {ultimo_error}"
    )


def extraer_filas_tabla(driver: webdriver.Chrome) -> list:
    """Extraer datos de todas las filas de la tabla actual."""
    json_str = js_eval(driver, JS_EXTRAER_TABLA)
    if not json_str:
        return []
    return json.loads(json_str)


def click_detalle_fondo(driver: webdriver.Chrome, row_idx: int) -> bool:
    """Click en 'Consultar detalle' de una fila."""
    js_code = JS_CLICK_DETALLE_TPL.format(row_idx=row_idx)
    status = js_eval(driver, js_code)

    if not status or any(x in str(status) for x in ["NO_TABLE", "NO_BUTTON", "OUT_OF_RANGE"]):
        log(f"    ✗ No se pudo hacer click: {status}")
        return False

    log(f"    → {status}")
    time.sleep(WAIT_PAGE + WAIT_AJAX)
    return True


def extraer_caracteristicas_pagina(driver: webdriver.Chrome) -> dict:
    """
    Extraer características desde la página de detalle del fondo.
    Retorna dict con todos los campos parseados, o None si falla.
    """
    # Paso 1: Click en tab de Características
    tab_status = js_eval(driver, JS_CLICK_TAB_CARACT)
    if tab_status:
        log(f"    Tab: {tab_status}")
        if "CLICKED" in str(tab_status):
            time.sleep(WAIT_TAB)

    # Paso 2: Extraer texto de la sección
    texto_raw = js_eval(driver, JS_EXTRAER_CARACT)

    if not texto_raw or texto_raw == "NO_DATA_FOUND":
        log("    ⚠ No se encontró sección de características")
        return None

    # Paso 3: Info del fondo (nombre, RUC, tipo)
    info_json = js_eval(driver, JS_INFO_FONDO_DETALLE)
    info_fondo = json.loads(info_json) if info_json else {}

    # Paso 4: Parsear texto → campos estructurados
    campos = parsear_texto_caracteristicas(texto_raw)
    campos["info_nombre"] = info_fondo.get("nombre", "")
    campos["info_ruc"]    = info_fondo.get("ruc", "")
    campos["info_tipo"]   = info_fondo.get("tipo", "")
    campos["info_estado"] = info_fondo.get("estado", "")

    return campos


def volver_a_lista(driver: webdriver.Chrome, list_url: str) -> bool:
    """Volver a la lista de fondos después de ver un detalle."""
    driver.get(list_url)
    time.sleep(WAIT_PAGE)

    # Esperar a que la tabla reaparezca
    try:
        WebDriverWait(driver, 15).until(
            lambda d: d.execute_script("""
                var tbodies = document.querySelectorAll(
                    'tbody.ui-datatable-data, tbody'
                );
                for (var t = 0; t < tbodies.length; t++) {
                    if (tbodies[t].querySelectorAll('tr').length > 1)
                        return true;
                }
                return false;
            """)
        )
        return True
    except TimeoutException:
        pass

    current_url = driver.current_url
    if "listado" in current_url.lower() or "preliminar" in current_url.lower():
        return True

    # Fallback: history.back()
    log("    Fallback: history.back()")
    driver.back()
    time.sleep(WAIT_PAGE)

    current_url = driver.current_url
    return "listado" in current_url.lower() or "preliminar" in current_url.lower()


def ir_a_pagina(driver: webdriver.Chrome, page_num: int) -> bool:
    """Navegar a una página específica del paginador."""
    if page_num <= 1:
        return True
    js_code = JS_IR_A_PAGINA_TPL.format(page_num=page_num)
    status = js_eval(driver, js_code)
    log(f"  Paginación → página {page_num}: {status}")
    time.sleep(WAIT_AJAX)

    if not status or "CLICKED" not in str(status):
        return False

    # Esperar que la tabla se recargue con nuevas filas
    try:
        WebDriverWait(driver, 10).until(
            lambda d: d.execute_script("""
                var tbodies = document.querySelectorAll(
                    'tbody.ui-datatable-data, tbody'
                );
                for (var t = 0; t < tbodies.length; t++) {
                    if (tbodies[t].querySelectorAll('tr').length > 1)
                        return true;
                }
                return false;
            """)
        )
    except TimeoutException:
        log(f"  ⚠ Timeout esperando tabla en página {page_num}")

    return True


# ═══════════════════════════════════════════════════════════════
# 5.  CHECKPOINT (persistencia para reanudación)
# ═══════════════════════════════════════════════════════════════

def cargar_checkpoint() -> tuple:
    """Cargar checkpoint si existe. Retorna (resultados, fondos_procesados)."""
    if FILE_CKPT.exists():
        try:
            with open(FILE_CKPT, "r", encoding="utf-8") as f:
                ckpt = json.load(f)
            resultados = ckpt.get("resultados", [])
            fondos_procesados = set(ckpt.get("fondos_procesados", []))
            log(f"Checkpoint cargado: {len(fondos_procesados)} fondos procesados")
            return resultados, fondos_procesados
        except Exception as e:
            log(f"Error leyendo checkpoint: {e}")
    return [], set()


def guardar_checkpoint(resultados: list, fondos_procesados: set):
    """Guardar checkpoint a disco."""
    ckpt = {
        "resultados": resultados,
        "fondos_procesados": list(fondos_procesados),
        "timestamp": datetime.now().isoformat(),
    }
    with open(FILE_CKPT, "w", encoding="utf-8") as f:
        json.dump(ckpt, f, ensure_ascii=False, indent=2)


# ═══════════════════════════════════════════════════════════════
# 6.  BUCLE PRINCIPAL DE SCRAPING
# ═══════════════════════════════════════════════════════════════

log("─── INICIO DEL SCRAPING ───")

resultados, fondos_procesados = cargar_checkpoint()
driver = iniciar_chrome()
errores = 0

try:
    lista_info = navegar_a_lista_fondos(driver)
    list_url   = lista_info["url"]
    pag_info   = lista_info["pag_info"]
    total_pags = pag_info["total_paginas"]

    contador_global = len(fondos_procesados)

    for pag in range(1, total_pags + 1):
        log(f"\n═══ PÁGINA {pag} / {total_pags} ═══")

        # Navegar a la página correcta
        if pag > 1:
            ok = ir_a_pagina(driver, pag)
            if not ok:
                log(f"  ⚠ No se pudo ir a página {pag} – reintentando")
                lista_info = navegar_a_lista_fondos(driver)
                list_url = lista_info["url"]
                ir_a_pagina(driver, pag)
            time.sleep(WAIT_AJAX)

        # Extraer filas de la tabla
        filas = extraer_filas_tabla(driver)
        n_filas = len(filas)
        log(f"  Filas en esta página: {n_filas}")

        if n_filas == 0:
            log("  ⚠ Tabla vacía, saltando página")
            continue

        for fi, fila in enumerate(filas):
            row_idx = fila["idx"]
            celdas  = fila["cells"]
            fila_id = "|".join(celdas)

            # Descripción corta
            fila_desc = " | ".join(celdas[:4])
            log(f"\n  [{contador_global + 1}] Fila {row_idx}: {fila_desc}")

            # ¿Ya procesado?
            if fila_id in fondos_procesados:
                log("    ⏭ Ya procesado (checkpoint)")
                continue

            # ¿Tiene botón?
            if not fila.get("has_button"):
                log("    ⏭ Sin botón de detalle")
                continue

            # Intentar con reintentos
            campos = None
            for intento in range(1, MAX_RETRY + 1):
                if intento > 1:
                    log(f"    Reintento {intento}/{MAX_RETRY}...")
                    volver_a_lista(driver, list_url)
                    if pag > 1:
                        ir_a_pagina(driver, pag)
                    time.sleep(WAIT_AJAX)

                # Click en detalle
                ok = click_detalle_fondo(driver, row_idx)
                if not ok:
                    continue

                # Extraer características
                try:
                    campos = extraer_caracteristicas_pagina(driver)
                except Exception as e:
                    log(f"    ✗ Error extrayendo: {e}")
                    campos = None

                # Volver a la lista
                volver_ok = volver_a_lista(driver, list_url)
                if not volver_ok:
                    log("    ⚠ No se pudo volver a la lista – re-navegando")
                    lista_info = navegar_a_lista_fondos(driver)
                    list_url = lista_info["url"]
                    if pag > 1:
                        ir_a_pagina(driver, pag)

                if campos is not None:
                    break

            if campos is None:
                log(f"    ✗ FALLO tras {MAX_RETRY} intentos")
                errores += 1
                campos = {
                    "permanencia_cantidad": None,
                    "permanencia_unidad": None,
                    "info_nombre": fila_desc,
                    "error": True,
                }
            else:
                campos["error"] = False
                perm_c = campos.get("permanencia_cantidad") or "NA"
                perm_u = campos.get("permanencia_unidad") or "NA"
                log(f"    ✓ Permanencia: {perm_c} {perm_u}")

            # Info de fila del listado
            campos["fila_celdas"]  = celdas
            campos["fila_pagina"]  = pag
            campos["fila_idx"]     = row_idx

            # Guardar resultado
            resultados.append(campos)
            fondos_procesados.add(fila_id)
            contador_global += 1

            # Checkpoint cada 5 fondos
            if contador_global % 5 == 0:
                guardar_checkpoint(resultados, fondos_procesados)
                log(f"  💾 Checkpoint guardado ({contador_global} fondos)")

            time.sleep(WAIT_BETWEEN)

except Exception as e:
    log(f"✗ ERROR FATAL: {e}")
    traceback.print_exc()
    # Screenshot de diagnóstico en error fatal
    try:
        _guardar_screenshot_debug(driver, "error_fatal")
    except Exception:
        pass
    if resultados:
        guardar_checkpoint(resultados, fondos_procesados)
        log("💾 Checkpoint de emergencia guardado")

finally:
    try:
        driver.quit()
    except Exception:
        pass
    log("Chrome cerrado")


# ═══════════════════════════════════════════════════════════════
# 7.  POST-PROCESAMIENTO → DataFrame
# ═══════════════════════════════════════════════════════════════
log("\n─── POST-PROCESAMIENTO ───")
log(f"Fondos recopilados: {len(resultados)}")

if not resultados:
    log("⚠ Sin resultados. Terminando.")
    sys.exit(1)

# Construir DataFrame
registros = []
for r in resultados:
    celdas = r.get("fila_celdas", [])
    registros.append({
        # Identificación (listado)
        "CELDA_1": celdas[0] if len(celdas) > 0 else None,
        "CELDA_2": celdas[1] if len(celdas) > 1 else None,
        "CELDA_3": celdas[2] if len(celdas) > 2 else None,
        "CELDA_4": celdas[3] if len(celdas) > 3 else None,
        "CELDA_5": celdas[4] if len(celdas) > 4 else None,
        # Identificación (detalle)
        "NOMBRE_DETALLE":     r.get("info_nombre"),
        "RUC_DETALLE":        r.get("info_ruc"),
        "TIPO_FONDO_DETALLE": r.get("info_tipo"),
        "ESTADO_DETALLE":     r.get("info_estado"),
        # Montos mínimos
        "VALOR_INICIAL_UNIDAD": r.get("valor_inicial_unidad"),
        "SALDO_MINIMO":         r.get("saldo_minimo"),
        "INCREMENTO_MINIMO":    r.get("incremento_minimo"),
        # Inversión
        "PCT_INVERSION_PAIS":     r.get("pct_inversion_pais"),
        "PCT_INVERSION_EXTERIOR": r.get("pct_inversion_exterior"),
        # Permanencia mínima
        "PERMANENCIA_CANTIDAD": r.get("permanencia_cantidad"),
        "PERMANENCIA_UNIDAD":   r.get("permanencia_unidad"),
        # Rescate
        "RESCATE_PCT":   r.get("rescate_pct"),
        "RESCATE_MONTO": r.get("rescate_monto"),
        # Tiempo previo
        "TIEMPO_PREVIO_CANTIDAD": r.get("tiempo_previo_cantidad"),
        "TIEMPO_PREVIO_UNIDAD":   r.get("tiempo_previo_unidad"),
        # Endeudamiento
        "ENDEUDAMIENTO_PCT":   r.get("endeudamiento_pct"),
        "ENDEUDAMIENTO_PLAZO": r.get("endeudamiento_plazo"),
        # Proyecto
        "DESCRIPCION":          r.get("descripcion"),
        "VALOR_TOTAL":          r.get("valor_total"),
        "MONTO_MIN_COLOCACION": r.get("monto_min_colocacion"),
        "PLAZO_COLOCACION":     r.get("plazo_colocacion"),
        # Meta
        "ERROR":        r.get("error", False),
        "PAGINA_LISTA": r.get("fila_pagina"),
    })

df = pd.DataFrame(registros)

# Derivar campos calculados
df["PERMANENCIA_DIAS"] = df.apply(
    lambda row: permanencia_a_dias(row["PERMANENCIA_CANTIDAD"],
                                    row["PERMANENCIA_UNIDAD"]),
    axis=1
)
df["TIEMPO_PREVIO_DIAS"] = df.apply(
    lambda row: permanencia_a_dias(row["TIEMPO_PREVIO_CANTIDAD"],
                                    row["TIEMPO_PREVIO_UNIDAD"]),
    axis=1
)
df["CATEGORIA_PLAZO_SCRAPING"] = df.apply(
    lambda row: clasificar_permanencia(row["PERMANENCIA_CANTIDAD"],
                                        row["PERMANENCIA_UNIDAD"]),
    axis=1
)
df["FECHA_SCRAPING"] = date.today().isoformat()

# Guardar CSV completo
df.to_csv(FILE_OUTPUT, index=False, encoding="utf-8-sig")
log(f"✓ Guardado: {FILE_OUTPUT}")
log(f"  Registros: {len(df)} | Errores: {df['ERROR'].sum()}")
log(f"  Con permanencia: {df['PERMANENCIA_DIAS'].notna().sum()} | "
    f"Sin permanencia: {df['PERMANENCIA_DIAS'].isna().sum()}")

# Resumen de categorías
print("\nDistribución de categorías (scraping):")
print(df["CATEGORIA_PLAZO_SCRAPING"].value_counts().to_string())


# ═══════════════════════════════════════════════════════════════
# 8.  ACTUALIZAR clasificacion_fondos_plazo.csv
# ═══════════════════════════════════════════════════════════════
log("\n─── ACTUALIZACIÓN DE CLASIFICACIÓN ───")

if FILE_CLASIF.exists():
    df_clasif = pd.read_csv(FILE_CLASIF, encoding="utf-8-sig")
    log(f"Clasificación existente: {len(df_clasif)} fondos")
else:
    log(f"⚠ No se encontró {FILE_CLASIF} – creando nuevo")
    df_clasif = pd.DataFrame(columns=[
        "ADMINISTRADORA", "FONDO", "RUC", "TIPO_FONDO",
        "CATEGORIA_PLAZO", "CONFIANZA", "NOTA"
    ])

actualizados = 0
agregados    = 0

for _, row in df.iterrows():
    ruc_match = row.get("RUC_DETALLE")
    if not ruc_match or not isinstance(ruc_match, str) or len(ruc_match) < 5:
        continue

    # Buscar en la clasificación existente
    idx_list = df_clasif.index[df_clasif["RUC"] == ruc_match].tolist()

    # Determinar categoría
    categoria_nueva = row["CATEGORIA_PLAZO_SCRAPING"]

    # Si es fondo colectivo/cotizado → mantener clasificación por tipo
    tipo_det = row.get("TIPO_FONDO_DETALLE")
    if tipo_det == "FONDO_COLECTIVO":
        categoria_nueva = "FONDO_COLECTIVO"
    elif tipo_det == "FONDO_COTIZADO":
        categoria_nueva = "FONDO_COTIZADO"

    if idx_list:
        idx = idx_list[0]
        cat_actual = df_clasif.at[idx, "CATEGORIA_PLAZO"]
        confianza  = df_clasif.at[idx, "CONFIANZA"]

        # Solo actualizar si REVISAR, PROBABLE o MANUAL con dato de scraping
        if (cat_actual == "REVISAR" or
            (confianza == "PROBABLE" and categoria_nueva != "REVISAR") or
            (confianza == "MANUAL" and categoria_nueva != "REVISAR")):

            perm_c = row.get("PERMANENCIA_CANTIDAD") or "?"
            perm_u = row.get("PERMANENCIA_UNIDAD") or "?"
            perm_d = row.get("PERMANENCIA_DIAS")
            perm_d_str = f"{perm_d:.0f}" if perm_d and pd.notna(perm_d) else "?"

            df_clasif.at[idx, "CATEGORIA_PLAZO"] = categoria_nueva
            df_clasif.at[idx, "CONFIANZA"]       = "SCRAPING"
            df_clasif.at[idx, "NOTA"] = (
                f"Permanencia: {perm_c} {perm_u} ({perm_d_str} días)"
            )
            actualizados += 1
            fondo_name = df_clasif.at[idx, "FONDO"]
            log(f"  ↻ {fondo_name} [{ruc_match}]: "
                f"{cat_actual} → {categoria_nueva}")

    else:
        # Fondo nuevo → agregar
        nueva_fila = {
            "ADMINISTRADORA": None,
            "FONDO": row.get("info_nombre") or row.get("NOMBRE_DETALLE"),
            "RUC": ruc_match,
            "TIPO_FONDO": tipo_det or "ADMINISTRADO",
            "CATEGORIA_PLAZO": categoria_nueva,
            "CONFIANZA": "SCRAPING",
            "NOTA": f"Nuevo fondo. Permanencia: "
                    f"{row.get('PERMANENCIA_CANTIDAD') or '?'} "
                    f"{row.get('PERMANENCIA_UNIDAD') or '?'}",
        }
        df_clasif = pd.concat(
            [df_clasif, pd.DataFrame([nueva_fila])],
            ignore_index=True
        )
        agregados += 1
        log(f"  + Nuevo: {nueva_fila['FONDO']} [{ruc_match}] → {categoria_nueva}")

# Guardar clasificación actualizada
df_clasif.to_csv(FILE_CLASIF, index=False, encoding="utf-8-sig")

log(f"\n✓ Clasificación actualizada: {FILE_CLASIF}")
log(f"  Actualizados: {actualizados} | Nuevos: {agregados} | "
    f"Total: {len(df_clasif)}")

# Resumen final
print("\nDistribución final de clasificación:")
resumen = df_clasif.groupby(
    ["CATEGORIA_PLAZO", "CONFIANZA"]
).size().reset_index(name="N")
print(resumen.to_string(index=False))

# Fondos aún sin clasificar
pendientes = df_clasif[df_clasif["CATEGORIA_PLAZO"] == "REVISAR"]
if len(pendientes) > 0:
    print(f"\n⚠ Fondos aún sin clasificar: {len(pendientes)}")
    print(pendientes[["ADMINISTRADORA", "FONDO", "RUC"]].to_string(index=False))


# ═══════════════════════════════════════════════════════════════
# 9.  LIMPIEZA
# ═══════════════════════════════════════════════════════════════

# Eliminar checkpoint si todo fue bien
if FILE_CKPT.exists() and errores == 0:
    FILE_CKPT.unlink()
    log("Checkpoint eliminado (scraping completo)")

log(f"\n═══ SCRAPING COMPLETADO ═══")
log(f"Total fondos: {len(df)} | Éxitos: {(~df['ERROR']).sum()} | "
    f"Errores: {df['ERROR'].sum()}")
log(f"Fin: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
