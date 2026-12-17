###############################################################################
# scvs_utils.py
# Utilidades compartidas para scraping del portal SCVS (Ecuador)
#
# Incluye:
#   - Solver ALTCHA (proof-of-work SHA-256)
#   - Extraccion de ViewState (HTML y AJAX/XML)
#   - Extraccion de args AJAX (PrimeFaces extensions)
#   - Extraccion de CDATA de updates
#   - Deteccion de bloqueo IP
#   - Sistema de checkpoint (JSON)
#   - Manejo de sesion HTTP con requests.Session
#   - Navegacion JSF: catastro -> listado (pasos 1-5)
#   - Refresco de listado con re-paginacion
###############################################################################

import hashlib
import json
import re
import time
import random
import logging
import base64
from pathlib import Path
from typing import Optional

import requests
from bs4 import BeautifulSoup

from scvs_config import (
    BASE_URL, CATASTRO_URL, LISTADO_PRELIM_URL, INFO_URL, ALTCHA_URL,
    USER_AGENT, HEADERS_HTML, HEADERS_AJAX,
    TEXTO_BLOQUEO_IP, MAX_REINTENTOS, TIMEOUT_HTTP,
    PAUSA_ENTRE_REQUESTS, PAUSA_TRAS_ERROR_LISTADO,
    CATASTRO_FORM, CATASTRO_BTN_FONDOS,
    PRELIM_FORM, PRELIM_CMD,
    LISTADO_TABLE, LISTADO_FORM,
    DEBUG_DIR, FONDOS_CSV,
)

# ===========================================================================
# LOGGING
# ===========================================================================

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
log = logging.getLogger("scvs")


# ===========================================================================
# UTILIDADES GENERALES
# ===========================================================================

def esperar(base: float, jitter: float = 0) -> None:
    """Pausa con jitter aleatorio."""
    t = base + random.uniform(0, jitter)
    time.sleep(t)


def separador(msg: str) -> None:
    """Log un separador visual."""
    log.info("=" * 60)
    log.info(msg)
    log.info("=" * 60)


# ===========================================================================
# DETECCION DE BLOQUEO IP
# ===========================================================================

class IPBlockedError(Exception):
    """Excepcion cuando el portal bloquea por IP."""
    pass


def detectar_bloqueo_ip(text: str) -> bool:
    """Detectar si la respuesta indica bloqueo IP."""
    return TEXTO_BLOQUEO_IP in text


def verificar_bloqueo(text: str, contexto: str = "") -> None:
    """Lanzar IPBlockedError si se detecta bloqueo."""
    if detectar_bloqueo_ip(text):
        msg = f"IP BLOQUEADA por el portal SCVS"
        if contexto:
            msg += f" ({contexto})"
        msg += ". Espera 1-2 horas e intenta de nuevo."
        raise IPBlockedError(msg)


# ===========================================================================
# EXTRACCION DE VIEWSTATE
# ===========================================================================

def extraer_viewstate_html(html: str) -> str:
    """Extraer javax.faces.ViewState de una pagina HTML.

    Busca en el atributo value= de un input con name="javax.faces.ViewState".
    """
    # Metodo 1: name="javax.faces.ViewState" ... value="..."
    m = re.search(
        r'name="javax\.faces\.ViewState"[^>]*value="([^"]+)"', html
    )
    if m:
        return m.group(1)

    # Metodo 2: id="j_id1:javax.faces.ViewState:0" ... value="..."
    m = re.search(
        r'id="j_id1:javax\.faces\.ViewState:0"[^>]*value="([^"]+)"', html
    )
    if m:
        return m.group(1)

    raise ValueError("No se encontro ViewState en HTML")


def extraer_viewstate_ajax(xml_text: str) -> Optional[str]:
    """Extraer ViewState de una respuesta AJAX XML (CDATA)."""
    m = re.search(
        r'javax\.faces\.ViewState[^<]*<!\[CDATA\[([^\]]+)\]\]>', xml_text
    )
    if m:
        return m.group(1)
    return None


# ===========================================================================
# EXTRACCION DE ARGS AJAX (PrimeFaces extensions)
# ===========================================================================

def extraer_args_ajax(xml_text: str) -> dict:
    """Extraer args JSON de <extension type="args"> en respuesta AJAX."""
    m = re.search(
        r'<extension[^>]*type="args">(.+?)</extension>', xml_text, re.DOTALL
    )
    if not m:
        m = re.search(
            r'type="args">\{.+?\}</extension>', xml_text, re.DOTALL
        )
        if not m:
            return {}

    # Extraer solo el JSON
    json_match = re.search(r'(\{.+\})', m.group(0), re.DOTALL)
    if not json_match:
        return {}

    try:
        return json.loads(json_match.group(1))
    except json.JSONDecodeError:
        return {}


# ===========================================================================
# EXTRACCION DE CDATA DE UPDATES
# ===========================================================================

def extraer_update_cdata(xml_text: str, update_id: str) -> Optional[str]:
    """Extraer contenido CDATA de un <update id="..."> especifico."""
    # Escapar caracteres especiales en el ID para regex
    uid_esc = re.escape(update_id)
    pattern = (
        r'<update id="' + uid_esc +
        r'">\s*<!\[CDATA\[([\s\S]*?)\]\]>\s*</update>'
    )
    m = re.search(pattern, xml_text)
    if m:
        return m.group(1)
    return None


def extraer_total_filas(html_fragment: str) -> Optional[int]:
    """Extraer rowCount de un widget PrimeFaces datatable."""
    m = re.search(r'rowCount:(\d+)', html_fragment)
    if m:
        return int(m.group(1))
    return None


# ===========================================================================
# ALTCHA CAPTCHA — Proof-of-Work (SHA-256)
# ===========================================================================

def resolver_altcha(session: Optional[requests.Session] = None) -> Optional[str]:
    """Obtener y resolver el challenge ALTCHA.

    Flujo:
      1. GET /consultaCompanias/altcha-challenge -> JSON
      2. Brute-force: SHA-256(salt + n) == challenge
      3. Retornar payload Base64

    Args:
        session: requests.Session con cookies de la sesion JSF.

    Returns:
        String Base64 con la solucion, o None si falla.
    """
    log.info("Solicitando challenge ALTCHA...")

    try:
        _limitar_ritmo()
        if session is not None:
            resp = session.get(
                ALTCHA_URL,
                headers={"User-Agent": USER_AGENT, "Accept": "application/json"},
                timeout=TIMEOUT_HTTP,
            )
        else:
            resp = requests.get(
                ALTCHA_URL,
                headers={"User-Agent": USER_AGENT, "Accept": "application/json"},
                timeout=TIMEOUT_HTTP,
                verify=True,
            )
        resp.raise_for_status()
    except Exception as e:
        log.error(f"Error obteniendo challenge ALTCHA: {e}")
        return None

    data = resp.json()
    algorithm = data.get("algorithm", "SHA-256")
    challenge = data["challenge"]
    salt = data["salt"]
    max_number = data.get("maxnumber", 1_000_000)
    signature = data.get("signature", "")

    log.info(f"Challenge recibido. Algoritmo: {algorithm}, maxnumber: {max_number}")

    # Brute-force SHA-256
    solucion = None
    for n in range(max_number + 1):
        h = hashlib.sha256(f"{salt}{n}".encode()).hexdigest()
        if h == challenge:
            solucion = n
            break

    if solucion is None:
        log.error(f"No se pudo resolver ALTCHA en {max_number} iteraciones")
        return None

    log.info(f"ALTCHA resuelto! number = {solucion}")

    # Construir payload
    payload = {
        "algorithm": algorithm,
        "challenge": challenge,
        "number": solucion,
        "salt": salt,
        "signature": signature,
    }

    payload_json = json.dumps(payload, separators=(",", ":"))
    payload_b64 = base64.b64encode(payload_json.encode()).decode()

    return payload_b64


# ===========================================================================
# CHECKPOINT (JSON)
# ===========================================================================

def cargar_checkpoint(filepath: Path) -> list:
    """Cargar lista de RUCs completados desde archivo JSON."""
    if filepath.exists():
        try:
            data = json.loads(filepath.read_text(encoding="utf-8"))
            completados = data.get("completados", [])
            log.info(f"Checkpoint cargado: {len(completados)} fondos ya procesados")
            return completados
        except Exception as e:
            log.warning(f"Error leyendo checkpoint: {e}")
    return []


def guardar_checkpoint(filepath: Path, completados: list) -> None:
    """Guardar lista de RUCs completados a archivo JSON."""
    filepath.write_text(
        json.dumps({"completados": completados}, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


# ===========================================================================
# SESION HTTP
# ===========================================================================

def crear_sesion() -> requests.Session:
    """Crear requests.Session con configuracion base."""
    s = requests.Session()
    s.headers.update({"User-Agent": USER_AGENT})
    s.verify = True
    return s


_ultimo_request = 0.0
_contador_requests = 0


def _limitar_ritmo() -> None:
    """Limitador central: garantiza una separacion minima (con jitter)
    entre cualquier par de peticiones HTTP, venga de donde venga."""
    global _ultimo_request, _contador_requests
    intervalo = PAUSA_ENTRE_REQUESTS["base"] + random.uniform(
        0, PAUSA_ENTRE_REQUESTS["jitter"]
    )
    faltante = _ultimo_request + intervalo - time.monotonic()
    if faltante > 0:
        time.sleep(faltante)
    _ultimo_request = time.monotonic()
    _contador_requests += 1


def requests_realizados() -> int:
    """Numero de peticiones HTTP hechas en esta ejecucion."""
    return _contador_requests


def request_con_reintentos(
    session: requests.Session,
    method: str,
    url: str,
    max_intentos: int = MAX_REINTENTOS,
    **kwargs,
) -> requests.Response:
    """Hacer request HTTP con reintentos y backoff exponencial.

    Si la respuesta indica bloqueo de IP (texto de bloqueo o HTTP 403/429)
    lanza IPBlockedError SIN reintentar: insistir solo alarga el bloqueo.
    """
    kwargs.setdefault("timeout", TIMEOUT_HTTP)

    for intento in range(1, max_intentos + 1):
        try:
            _limitar_ritmo()
            resp = session.request(method, url, **kwargs)

            # Revisar bloqueo antes de raise_for_status (la pagina de
            # bloqueo puede venir con 200 o con codigo de error)
            ctype = resp.headers.get("Content-Type", "")
            if "text" in ctype or "xml" in ctype or "html" in ctype:
                verificar_bloqueo(resp.text, f"{method} {url[:80]}")
            if resp.status_code in (403, 429):
                raise IPBlockedError(
                    f"IP posiblemente bloqueada: HTTP {resp.status_code} "
                    f"en {method} {url[:80]}"
                )

            resp.raise_for_status()
            return resp
        except IPBlockedError:
            raise
        except Exception as e:
            if intento == max_intentos:
                raise
            wait = 5 * (2 ** (intento - 1))
            log.warning(
                f"Intento {intento}/{max_intentos} fallo: {e}. "
                f"Reintentando en {wait}s..."
            )
            time.sleep(wait)

    # No deberia llegar aqui
    raise RuntimeError("Reintentos agotados")


# ===========================================================================
# PARSEO DE TABLAS HTML
# ===========================================================================

def parsear_datatable(html_fragment: str) -> list[dict]:
    """Parsear un PrimeFaces datatable descubriendo columnas del thead.

    Returns:
        Lista de dicts, cada dict es una fila con las claves del thead.
    """
    soup = BeautifulSoup(html_fragment, "html.parser")

    # Extraer headers
    headers = []
    for th in soup.select("thead th"):
        text = th.get_text(strip=True)
        if text:
            headers.append(text)

    # Extraer filas del tbody
    tbody = soup.select_one("tbody.ui-datatable-data")
    if not tbody:
        tbody = soup.select_one("tbody[id]")

    filas = []
    if tbody:
        rows = tbody.select("tr")
    else:
        rows = soup.select("tr[data-ri]")

    for tr in rows:
        celdas = tr.select("td")
        valores = []
        for td in celdas:
            lbl = td.select_one("label")
            if lbl:
                valores.append(lbl.get_text(strip=True))
            else:
                valores.append(td.get_text(strip=True))
        if valores:
            if headers and len(headers) == len(valores):
                filas.append(dict(zip(headers, valores)))
            else:
                filas.append({f"col_{i}": v for i, v in enumerate(valores)})

    return filas


def parsear_tabla_fechas(html_fragment: str) -> list[dict]:
    """Parsear tabla de fechas EEFF incluyendo data-ri."""
    soup = BeautifulSoup(html_fragment, "html.parser")

    tbody = soup.select_one("tbody.ui-datatable-data")
    if not tbody:
        tbody = soup.select_one("tbody[id]")

    filas = []
    rows = []
    if tbody:
        rows = tbody.select("tr")
    else:
        rows = soup.select("tr[data-ri]")

    for tr in rows:
        celdas = tr.select("td")
        vals = []
        for td in celdas:
            lbl = td.select_one("label")
            if lbl:
                vals.append(lbl.get_text(strip=True))
            else:
                vals.append(td.get_text(strip=True))

        ri = tr.get("data-ri", "")
        fila = {
            "fecha_corte": vals[0] if len(vals) > 0 else "",
            "periodicidad": vals[1] if len(vals) > 1 else "",
            "consultar": vals[2] if len(vals) > 2 else "",
            "data_ri": ri,
        }
        filas.append(fila)

    return filas


# ===========================================================================
# NAVEGACION JSF: catastro -> listado (PASOS 1-5)
# ===========================================================================

class ListadoSinTablaError(RuntimeError):
    """El portal devolvio el listado sin tabla o incompleto.

    Suele ser la senal previa a un bloqueo de IP: hay que FRENAR.
    """


def esperar_tras_error_listado(intento: int = 1) -> None:
    """Espera larga (y creciente) tras una senal de saturacion del portal."""
    base = PAUSA_TRAS_ERROR_LISTADO["base"] * intento
    log.warning(f"El portal pide frenar. Esperando ~{base // 60:.0f}-"
                f"{(base + PAUSA_TRAS_ERROR_LISTADO['jitter']) // 60:.0f} min...")
    esperar(base, PAUSA_TRAS_ERROR_LISTADO["jitter"])


def navegar_al_listado(
    session: requests.Session,
    max_intentos: int = 3,
) -> dict:
    """Navegar al listado, reintentando toda la secuencia (con esperas
    largas) si el portal devuelve la pagina sin tabla o incompleta."""
    for intento in range(1, max_intentos + 1):
        try:
            return _navegar_al_listado_una_vez(session)
        except ListadoSinTablaError as e:
            if intento == max_intentos:
                raise
            log.warning(f"Intento {intento}/{max_intentos}: {e}")
            session.cookies.clear()
            esperar_tras_error_listado(intento)


def _navegar_al_listado_una_vez(session: requests.Session) -> dict:
    """Navegar desde catastro hasta el listado de fondos.

    Pasos 1-5 del flujo JSF:
      1. GET catastro
      2. POST AJAX "Fondos de inversion"
      3. GET listado preliminar
      4. POST AJAX redireccion
      5. GET listado final + paginar

    Returns:
        dict con keys: url_listado, vs (ViewState), total_fondos
    """
    separador("NAVEGACION: catastro -> listado")

    # --- PASO 1: GET catastro ---
    log.info("PASO 1: GET catastro...")
    vs = None
    max_vs_intentos = 5
    for intento in range(1, max_vs_intentos + 1):
        try:
            resp_cat = request_con_reintentos(
                session, "GET", CATASTRO_URL, headers=HEADERS_HTML
            )
        except IPBlockedError:
            raise
        except Exception as e:
            log.warning(f"Intento {intento}: Error HTTP en GET catastro: {e}")
            if intento == max_vs_intentos:
                raise RuntimeError("No se pudo conectar al portal SCVS")
            esperar(5, 2)
            continue

        html_cat = resp_cat.text
        log.info(
            f"PASO 1: Respuesta recibida ({len(html_cat)} chars, "
            f"status={resp_cat.status_code})"
        )

        verificar_bloqueo(html_cat, "GET catastro")

        try:
            vs = extraer_viewstate_html(html_cat)
            break
        except ValueError:
            debug_file = DEBUG_DIR / f"debug_catastro_intento{intento}.html"
            debug_file.write_text(html_cat, encoding="utf-8")
            # Mostrar preview del HTML para diagnosticar que devuelve
            preview = html_cat[:300].replace("\n", " ").strip()
            log.warning(
                f"Intento {intento}/{max_vs_intentos}: ViewState no encontrado. "
                f"HTML ({len(html_cat)} chars) guardado en {debug_file.name}. "
                f"Preview: {preview}"
            )
            if intento < max_vs_intentos:
                # Limpiar cookies para forzar sesion fresca
                session.cookies.clear()
                # Espera creciente: 20s, 40s, 60s, 80s
                wait_base = 20 * intento
                log.info(
                    f"Cookies limpiadas. Esperando ~{wait_base}s "
                    f"antes de reintentar..."
                )
                esperar(wait_base, 10)

    if vs is None:
        raise RuntimeError(
            f"No se encontro ViewState en catastro tras "
            f"{max_vs_intentos} intentos"
        )

    log.info(f"ViewState obtenido: {vs[:40]}...")

    # --- PASO 2: POST AJAX fondos de inversion ---
    log.info("PASO 2: POST AJAX fondos de inversion...")
    resp_a1 = request_con_reintentos(
        session, "POST", CATASTRO_URL,
        headers=HEADERS_AJAX,
        data={
            "javax.faces.partial.ajax": "true",
            "javax.faces.source": CATASTRO_BTN_FONDOS,
            "javax.faces.partial.execute": "@all",
            "javax.faces.partial.render": "@none",
            CATASTRO_BTN_FONDOS: CATASTRO_BTN_FONDOS,
            CATASTRO_FORM: CATASTRO_FORM,
            "javax.faces.ViewState": vs,
        },
    )
    xml_a1 = resp_a1.text
    args_1 = extraer_args_ajax(xml_a1)
    parametro = args_1.get("parametro", "")
    log.info(f"Parametro: {parametro[:40]}...")

    # --- PASO 3: GET preliminar ---
    log.info("PASO 3: GET preliminar...")
    url_prelim = f"{LISTADO_PRELIM_URL}?p={parametro}"
    resp_prelim = request_con_reintentos(session, "GET", url_prelim)
    html_prelim = resp_prelim.text
    vs = extraer_viewstate_html(html_prelim)

    # --- PASO 4: POST AJAX redireccion ---
    log.info("PASO 4: POST AJAX redireccion...")
    resp_a2 = request_con_reintentos(
        session, "POST", LISTADO_PRELIM_URL,
        headers=HEADERS_AJAX,
        data={
            "javax.faces.partial.ajax": "true",
            "javax.faces.source": PRELIM_CMD,
            "javax.faces.partial.execute": "@all",
            PRELIM_CMD: PRELIM_CMD,
            PRELIM_FORM: PRELIM_FORM,
            f"{PRELIM_FORM}:browser": "Chrome",
            f"{PRELIM_FORM}:altoBrowser": "1080",
            f"{PRELIM_FORM}:anchoBrowser": "1920",
            f"{PRELIM_FORM}:menuDispositivoMovil": "hidden",
            "javax.faces.ViewState": vs,
        },
    )
    xml_a2 = resp_a2.text
    args_2 = extraer_args_ajax(xml_a2)
    query_param = args_2.get("parametro", "").replace(" ", "+")
    log.info(f"Parametro redireccion: {query_param[:60] or '(vacio)'}")

    # --- PASO 5: GET listado ---
    log.info("PASO 5: GET listado...")
    url_listado = f"{BASE_URL}/consultaCompanias/mercadoValores/listadoEntesMv.jsf{query_param}"
    resp_list = request_con_reintentos(session, "GET", url_listado)
    html_listado = resp_list.text
    verificar_bloqueo(html_listado, "GET listado")
    _validar_listado(html_listado, "PASO 5")
    vs = extraer_viewstate_html(html_listado)

    # Paginar para mostrar TODOS los fondos y leerlos del propio portal
    # (fuente de verdad: orden, RUC, estado y link de detalle de cada fila)
    filas_pagina1 = parsear_filas_listado(html_listado)
    total_portal = extraer_total_filas(html_listado)
    filas_pedir = total_portal or 1000
    log.info(
        f"Listado: {total_portal if total_portal else '?'} fondos en el portal. "
        "Paginando para mostrar todos..."
    )
    vs, fondos = _paginar_listado(session, url_listado, vs, filas_pedir)
    if not fondos:
        fondos = filas_pagina1
    _validar_completo(fondos, total_portal, "PASO 5")

    if not fondos:
        # Ultimo recurso: CSV generado por el script R
        fondos = _leer_csv_fondos()
        log.warning(
            f"No se pudieron leer filas del portal; usando CSV ({len(fondos)} fondos). "
            "OJO: el orden del CSV podria no coincidir con el portal."
        )

    total_fondos = len(fondos)
    total_vigentes = sum(1 for f in fondos if f.get("estado") == "VIGENTE")
    log.info(f"Fondos en listado: {total_fondos} (VIGENTE: {total_vigentes})")

    return {
        "url_listado": url_listado,
        "vs": vs,
        "fondos": fondos,
        "total_fondos": total_fondos,
        "total_vigentes": total_vigentes,
    }


def _validar_listado(html: str, contexto: str) -> None:
    """Verificar que el listado contenga la tabla de fondos.

    El portal a veces devuelve la pagina sin tabla y con el mensaje
    "Se ha producido un error al preparar la informacion solicitada".
    En ese caso los clicks de detalle no devuelven 'parametro'.
    """
    if f'id="{LISTADO_TABLE}' in html:
        return

    debug_file = DEBUG_DIR / f"listado_sin_tabla_{time.strftime('%Y%m%d_%H%M%S')}.html"
    debug_file.write_text(html, encoding="utf-8")

    m = re.search(r'ui-messages-error-summary">([^<]+)<', html)
    msg = m.group(1).strip() if m else "tabla no encontrada"
    raise ListadoSinTablaError(
        f"Listado sin tabla de fondos ({contexto}): {msg}. "
        f"HTML guardado en {debug_file.name}"
    )


def _validar_completo(filas: list, total_portal: Optional[int], contexto: str) -> None:
    """Si el portal dice tener N fondos pero la paginacion trajo menos,
    el listado esta incompleto: no se puede confiar en el."""
    if total_portal and filas and len(filas) < total_portal:
        raise ListadoSinTablaError(
            f"Listado incompleto ({contexto}): {len(filas)} de {total_portal} filas"
        )


def _leer_csv_fondos() -> list:
    """Leer el CSV maestro de fondos (respaldo si falla el parseo del portal)."""
    import csv
    if not FONDOS_CSV.exists():
        return []
    with open(FONDOS_CSV, "r", encoding="utf-8") as f:
        return list(csv.DictReader(f))


def parsear_filas_listado(html: str) -> list:
    """Parsear las filas del datatable del listado de fondos.

    Cada fila del portal trae (en este orden): RUC, nombre, administradora,
    expediente, fecha, estado, ciudad, tipo y el link de detalle.

    Returns:
        lista de dicts con: ri, ruc, nombre, administradora, expediente,
        fecha, estado, ciudad, tipo, link_id
    """
    # Si viene una respuesta AJAX, juntar el contenido de los CDATA
    if "<partial-response" in html:
        html = "\n".join(re.findall(r'<!\[CDATA\[([\s\S]*?)\]\]>', html))

    soup = BeautifulSoup(f"<table>{html}</table>", "html.parser")
    campos = ["ruc", "nombre", "administradora", "expediente",
              "fecha", "estado", "ciudad", "tipo"]
    filas = []
    for tr in soup.find_all("tr", attrs={"data-ri": True}):
        link = tr.find("a", class_="ui-commandlink")
        link_id = link.get("id", "") if link else ""
        if not link_id.startswith(f"{LISTADO_TABLE}:"):
            continue  # fila de otra tabla
        labels = [lb.get_text(strip=True) for lb in tr.find_all("label")]
        if len(labels) < 6:
            continue
        fila = dict(zip(campos, labels))
        fila["ri"] = int(tr["data-ri"])
        fila["link_id"] = link_id
        filas.append(fila)

    filas.sort(key=lambda f: f["ri"])
    return filas


def _paginar_listado(
    session: requests.Session,
    url_listado: str,
    vs: str,
    total_filas: int,
) -> tuple:
    """Paginar el datatable del listado para mostrar todas las filas.

    Returns:
        (nuevo_viewstate, filas_parseadas)
    """
    resp_pag = request_con_reintentos(
        session, "POST", url_listado,
        headers=HEADERS_AJAX,
        data={
            "javax.faces.partial.ajax": "true",
            "javax.faces.source": LISTADO_TABLE,
            "javax.faces.partial.execute": LISTADO_TABLE,
            "javax.faces.partial.render": LISTADO_TABLE,
            f"{LISTADO_TABLE}_pagination": "true",
            f"{LISTADO_TABLE}_first": "0",
            f"{LISTADO_TABLE}_rows": str(total_filas),
            f"{LISTADO_TABLE}_encodeFeature": "true",
            LISTADO_FORM: LISTADO_FORM,
            "javax.faces.ViewState": vs,
        },
    )
    xml_pag = resp_pag.text
    vs_new = extraer_viewstate_ajax(xml_pag)
    filas = parsear_filas_listado(xml_pag)
    return (vs_new if vs_new else vs), filas


def refrescar_listado(
    session: requests.Session,
    url_listado: str,
    total_fondos: int,
    devolver_filas: bool = False,
):
    """Re-navegar al listado para refrescar ViewState (necesario entre fondos).

    Returns:
        Nuevo ViewState, o (ViewState, filas) si devolver_filas=True.
    """
    log.info("Re-navegando al listado para refrescar ViewState...")
    resp = request_con_reintentos(session, "GET", url_listado)
    html = resp.text

    verificar_bloqueo(html, "refresco de listado")
    _validar_listado(html, "refresco")
    vs = extraer_viewstate_html(html)

    # Re-paginar para tener todas las filas
    total_portal = extraer_total_filas(html)
    vs, filas = _paginar_listado(
        session, url_listado, vs, total_portal or total_fondos or 1000
    )
    if not filas:
        filas = parsear_filas_listado(html)
    _validar_completo(filas, total_portal, "refresco")

    log.info("ViewState refrescado OK")
    return (vs, filas) if devolver_filas else vs


# ===========================================================================
# EXTRAER BOTON EXCEL (para Resumen Diario)
# ===========================================================================

def extraer_excel_button_id(html_text: str) -> Optional[str]:
    """Extraer ID del boton 'Exportar a Excel' del panel RD.

    Busca con 3 metodos (regex sobre <button>, onclick PrimeFaces.ab, BeautifulSoup).
    """
    # Metodo 1: regex sobre <button id="..." ... title="...exportar...Excel...">
    m = re.search(
        r'<button\s+id="(frmInformacionEntesMv:[^"]+)"[^>]*'
        r'title="[^"]*[Ee]xportar[^"]*[Ee]xcel[^"]*"',
        html_text,
    )
    if m:
        return m.group(1)

    # Metodo 2: onclick PrimeFaces.ab source
    m2 = re.search(
        r's:&quot;(frmInformacionEntesMv:[^&]+)&quot;'
        r'[^>]{0,500}[Ee]xportar[^"]*[Ee]xcel',
        html_text,
    )
    if m2:
        return m2.group(1)

    # Metodo 3: BeautifulSoup
    try:
        soup = BeautifulSoup(f"<div>{html_text}</div>", "html.parser")
        for btn in soup.select("button[title], a[title]"):
            titulo = btn.get("title", "")
            if "exportar" in titulo.lower() and "excel" in titulo.lower():
                btn_id = btn.get("id", "")
                if btn_id:
                    return btn_id
                # Fallback: del onclick
                onclick = btn.get("onclick", "")
                m3 = re.search(r's:"([^"]+)"', onclick)
                if m3:
                    return m3.group(1)
    except Exception:
        pass

    return None


# ===========================================================================
# EXTRAER ACTION URL DE FORMULARIO
# ===========================================================================

def extraer_form_action(html: str, form_id: str = "frmMenu") -> str:
    """Extraer la action URL de un formulario especifico."""
    soup = BeautifulSoup(html, "html.parser")
    form = soup.select_one(f"form#{form_id}")
    if form:
        action = form.get("action", "")
        if action and not action.startswith("#"):
            if not action.startswith("http"):
                return f"{BASE_URL}{action}"
            return action
    return INFO_URL
