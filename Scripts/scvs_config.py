###############################################################################
# scvs_config.py
# Configuracion centralizada para el scraping del portal SCVS (Ecuador)
# Superintendencia de Companias, Valores y Seguros
###############################################################################

import os
from pathlib import Path

# ===========================================================================
# RUTAS BASE
# ===========================================================================
# Se detectan automaticamente basandose en la ubicacion de este script
SCRIPT_DIR = Path(__file__).resolve().parent
PROJECT_DIR = SCRIPT_DIR.parent

# Directorios de datos
BDD_DIR = PROJECT_DIR / "BDD Final"
OUTPUT_DIR_RD = BDD_DIR / "resumen_diario"
OUTPUT_DIR_EEFF = BDD_DIR / "estados_financieros"
DEBUG_DIR = BDD_DIR / "debug"

# Crear directorios si no existen
for d in [OUTPUT_DIR_RD, OUTPUT_DIR_EEFF, DEBUG_DIR]:
    d.mkdir(parents=True, exist_ok=True)

# CSV maestro de fondos
FONDOS_CSV = BDD_DIR / "fondos_inversion_lista.csv"

# ===========================================================================
# URLs DEL PORTAL
# ===========================================================================
BASE_URL = "https://appscvsgen.supercias.gob.ec"
CATASTRO_URL = f"{BASE_URL}/consultaCompanias/mercadoValores/catastroEntesMv.jsf"
LISTADO_PRELIM_URL = f"{BASE_URL}/consultaCompanias/mercadoValores/listadoEntesMvPreliminar.jsf"
INFO_URL = f"{BASE_URL}/consultaCompanias/mercadoValores/informacionEntesMv.jsf"
ALTCHA_URL = f"{BASE_URL}/consultaCompanias/altcha-challenge"

# ===========================================================================
# USER AGENT
# ===========================================================================
USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/120.0.0.0 Safari/537.36"
)

# ===========================================================================
# HEADERS COMUNES
# ===========================================================================
HEADERS_HTML = {
    "User-Agent": USER_AGENT,
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
}

HEADERS_AJAX = {
    "User-Agent": USER_AGENT,
    "Faces-Request": "partial/ajax",
    "X-Requested-With": "XMLHttpRequest",
    "Content-Type": "application/x-www-form-urlencoded; charset=UTF-8",
}

# ===========================================================================
# ANTI-BLOQUEO IP
# ===========================================================================
# Texto que indica bloqueo IP del portal
TEXTO_BLOQUEO_IP = "Acceso Temporalmente"

# Separacion minima entre CUALQUIER peticion HTTP (limitador central en
# scvs_utils.request_con_reintentos). Ningun camino del codigo puede
# hacer rafagas: todas las peticiones pasan por aqui.
PAUSA_ENTRE_REQUESTS = {"base": 1.5, "jitter": 1.5}  # 1.5-3 seg

# Descanso largo cada N fondos procesados (imitar a una persona)
DESCANSO_CADA_N_FONDOS = 8
PAUSA_DESCANSO = {"base": 90, "jitter": 30}          # 1.5-2 min

# Senal de "frena": el portal devuelve el listado sin tabla o incompleto.
# Antes de volver a intentarlo se espera bastante.
PAUSA_TRAS_ERROR_LISTADO = {"base": 120, "jitter": 60}  # 2-3 min

# Pausas entre operaciones (segundos)
PAUSA_ENTRE_FONDOS = {"base": 6, "jitter": 4}      # 6-10 seg entre fondos
PAUSA_ENTRE_PASOS = {"base": 0.8, "jitter": 0.4}   # 0.8-1.2 seg entre pasos
PAUSA_REFRESCO = {"base": 3, "jitter": 1}           # 3-4 seg post-refresco
PAUSA_ENTRE_FECHAS = {"base": 1.5, "jitter": 0.8}   # 1.5-2.3 seg entre fechas EEFF

# Limite de fondos por sesion (None = sin limite)
MAX_FONDOS_POR_SESION = None

# Maximo de fechas EEFF a procesar por fondo (None = todas)
MAX_FECHAS_POR_FONDO = None

# Reintentos HTTP
MAX_REINTENTOS = 3
TIMEOUT_HTTP = 30  # segundos

# ===========================================================================
# IDs JSF / PRIMEFACES
# ===========================================================================

# Formulario catastro
CATASTRO_FORM = "frmCatastroEntesMv"
CATASTRO_BTN_FONDOS = "frmCatastroEntesMv:j_idt70"

# Formulario listado preliminar
PRELIM_FORM = "frmListadoEntesMvPreliminar"
PRELIM_CMD = "frmListadoEntesMvPreliminar:cmdlnkListadoEntesMvPreliminar"

# Tabla del listado de fondos
LISTADO_TABLE = "frmListadoEntesMv:tblEntesMv"
LISTADO_FORM = "frmListadoEntesMv"
DETALLE_SUFFIX = "j_idt78"  # suffix para commandLink de detalle

# Menu accordion
MENU_RESUMEN_DIARIO = "acordionMenuMv:menuResumenDiario"
MENU_ESTADOS_FIN = "acordionMenuMv:menuEstadosFinancieros"
MENU_FORM = "frmMenu"

# Panel de informacion
PANEL_INFO = "frmInformacionEntesMv:panelGroupInformacionEntesMv"
PANEL_EEFF = "frmInformacionEntesMv:panelGroupEstadosFinancierosMv"
INFO_FORM = "frmInformacionEntesMv"

# CAPTCHA
CAPTCHA_FORM = "frmCaptcha"
CAPTCHA_BTN_POPUP = "frmCaptcha:btnVerificarCaptchaPopup"
CAPTCHA_BTN_CONTENIDO = "frmCaptcha:btnPresentarContenido"
CAPTCHA_PAYLOAD = "frmCaptcha:payloadOcultoPopup"
CAPTCHA_PANEL = "frmCaptcha:panelCaptcha"

# IDs de las 4 tablas financieras (EEFF)
TABLAS_EEFF = {
    "situacion": "frmInformacionEntesMv:tabViewEstadosFinancieros:tblEstadoSituacion",
    "resultados": "frmInformacionEntesMv:tabViewEstadosFinancieros:tblEstadoResultados",
    "cuentas_orden": "frmInformacionEntesMv:tabViewEstadosFinancieros:tblCuentasOrden",
    "flujo_efectivo": "frmInformacionEntesMv:tabViewEstadosFinancieros:tblFlujoEfectivo",
}

# Tabla de fechas EEFF
TABLE_FECHAS_EEFF = "frmInformacionEntesMv:tblEstadosFinancierosEntregados"
CLICK_FECHA_SUFFIX = "j_idt4430"
