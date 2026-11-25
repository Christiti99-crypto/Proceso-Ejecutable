###############################################################################
# sri_config.py
# Configuracion centralizada - Base historica de empresas (SRI Ecuador)
###############################################################################

from pathlib import Path

# ===========================================================================
# RUTAS
# ===========================================================================
SCRIPT_DIR = Path(__file__).resolve().parent
PROJECT_DIR = SCRIPT_DIR.parent
BDD_SRI = PROJECT_DIR / "BDD Final" / "SRI"

DIR_SNAPSHOTS = BDD_SRI / "catastro" / "snapshots"   # una foto por fecha
DIR_DESCARGAS = BDD_SRI / "catastro" / "_descargas"   # zips temporales
DIR_IR = BDD_SRI / "impuesto_renta"
DIR_IR_RAW = DIR_IR / "raw"                            # respuesta cruda por RUC
DIR_BASE = BDD_SRI / "base_historica"
DIR_DEBUG = BDD_SRI / "debug"

for _d in (DIR_SNAPSHOTS, DIR_DESCARGAS, DIR_IR_RAW, DIR_BASE, DIR_DEBUG):
    _d.mkdir(parents=True, exist_ok=True)

# Archivos principales
CATASTRO_ACTUAL = BDD_SRI / "catastro" / "catastro_empresas_actual.csv"
HISTORICO_CAMBIOS = BDD_SRI / "catastro" / "historico_cambios.csv"
RUCS_OBJETIVO = DIR_IR / "rucs_objetivo.csv"      # entrada del script 02
IR_PANEL = DIR_IR / "ir_causado_panel.csv"        # salida del script 02
IR_REQUEST_PLANTILLA = SCRIPT_DIR / "sri_ir_request.json"

# Superintendencia (otro proyecto): si existen, el 03 los une por RUC
DIR_SUPERCIAS_EEFF = PROJECT_DIR / "BDD Final" / "estados_financieros"

# ===========================================================================
# FUENTE: DATOS ABIERTOS SRI (catastro RUC por provincia)
# https://www.sri.gob.ec/datasets
# ===========================================================================
URL_DATOS_ABIERTOS = "https://descargas.sri.gob.ec/download/datosAbiertos"

PROVINCIAS = [
    "Azuay", "Bolivar", "Cañar", "Carchi", "Cotopaxi", "Chimborazo",
    "El_Oro", "Esmeraldas", "Galapagos", "Guayas", "Imbabura", "Loja",
    "Los_Rios", "Manabi", "Morona_Santiago", "Napo", "Orellana", "Pastaza",
    "Pichincha", "Santa_Elena", "Santo_Domingo", "Sucumbios", "Tungurahua",
    "Zamora_Chinchipe",
]

# Formato del CSV (verificado 2026-11-19): separador "|", UTF-8,
# una fila por ESTABLECIMIENTO (un RUC puede tener varias filas)
CSV_SEPARADOR = "|"
CSV_ENCODING = "utf-8"

# ===========================================================================
# FILTRO: que contribuyentes entran en la base
# ===========================================================================
# "SOCIEDAD" = empresas. Agregar "PERSONA NATURAL" si se quieren tambien.
TIPOS_CONTRIBUYENTE = {"SOCIEDAD"}

# Campos que se siguen en el tiempo (un cambio genera fila en el historico)
CAMPOS_SEGUIMIENTO = [
    "RAZON_SOCIAL", "ESTADO_CONTRIBUYENTE", "CLASE_CONTRIBUYENTE",
    "OBLIGADO", "CODIGO_CIIU", "PROVINCIA", "AGENTE_RETENCION", "ESPECIAL",
    "FECHA_SUSPENSION_DEFINITIVA", "FECHA_REINICIO_ACTIVIDADES",
    "N_ESTABLECIMIENTOS", "N_ESTABLECIMIENTOS_ABIERTOS",
]

# Borrar los zips descargados una vez procesados (ocupan mucho espacio)
BORRAR_ZIPS = True

# ===========================================================================
# ANTI-BLOQUEO (mismo esquema que el proyecto Supercias)
# ===========================================================================
PAUSA_ENTRE_REQUESTS = {"base": 2.0, "jitter": 2.0}   # 2-4 seg entre peticiones
PAUSA_ENTRE_DESCARGAS = {"base": 5, "jitter": 5}      # entre zips grandes
DESCANSO_CADA_N = 25                                  # consultas IR
PAUSA_DESCANSO = {"base": 120, "jitter": 60}
MAX_REINTENTOS = 3
TIMEOUT_HTTP = 60
TIMEOUT_DESCARGA = 600

# Cuantas consultas IR por ejecucion (None = sin limite)
MAX_CONSULTAS_IR_POR_SESION = 200

# Señales de bloqueo / CAPTCHA en respuestas del SRI
TEXTOS_BLOQUEO = ["Acceso Temporalmente", "Too Many Requests", "Access Denied"]
TEXTOS_CAPTCHA = ["captcha", "recaptcha", "g-recaptcha", "hcaptcha"]

USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/130.0.0.0 Safari/537.36"
)
