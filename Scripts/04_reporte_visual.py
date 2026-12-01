#!/usr/bin/env python3
###############################################################################
# 04_reporte_visual.py
# Reporte visual — Desglose por Administradora y Categoría de Plazo
# CON variaciones + Market Share + Resumen Ejecutivo con gráficos
###############################################################################
#
# ENTRADA:
#   - BDD Final/resumen_diario/CONSOLIDADO_resumen_diario_*.xlsx
#   - BDD Final/resumen_diario/fondos_vigentes.csv
#   - BDD Final/resumen_diario/clasificacion_fondos_plazo.csv (opcional)
#
# SALIDA:
#   - REPORTE_VISUAL_resumen_diario_YYYYMMDD_HHMM.xlsx con hojas:
#     1) "Patrimonio Total"    — patrimonio neto por admin + categoría + fecha
#     2) "Num Participes"      — total de partícipes por admin + categoría
#     3) "Resumen Ejecutivo"   — gráficos competitivos de barras horizontales
#     4) "INFO"                — metadatos y clasificación de fondos
#
#     Filas (por hoja de datos):
#       FIDEVAL         + sub-filas por categoría de plazo
#       [Admin 2]       + sub-filas (ordenadas por patrimonio desc)
#       [Admin 3]       + sub-filas
#       ...
#       TOTAL FONDOS    (suma de TODAS las administradoras)
#
#     Categorías de plazo (7 categorías estándar):
#       Menos de 30 días | 30 a 90 días | 90 a 180 días |
#       180 a 361 días | Más de 361 días | Fondo Cotizado | Fondo Colectivo
#
#     Columnas adicionales:
#       Var Día (abs + %) | Var Mes (abs + %) | Var Año (abs + %) | % Part.
#
# USO:
#   python Scripts/04_reporte_visual.py
#
# REQUISITOS:
#   pip install pandas openpyxl xlsxwriter numpy
###############################################################################

import sys
import re
import logging
import calendar
from datetime import datetime
from pathlib import Path

import pandas as pd
import numpy as np

# ---------------------------------------------------------------------------
# CONFIGURACION
# ---------------------------------------------------------------------------
BASE_DIR = Path(__file__).resolve().parent.parent
OUTPUT_DIR = BASE_DIR / "BDD Final" / "resumen_diario"

# Hojas de metadatos en el consolidado (NO contienen datos de fondos)
HOJAS_EXCLUIR = {"RESUMEN", "RESUMEN_GRUPOS", "RESUMEN_ARCHIVOS"}

# Administradora principal — siempre aparece primera en el reporte
ADMIN_PRINCIPAL = "FIDEVAL"

# Lista de administradoras conocidas (para word-boundary matching)
ADMIN_CONOCIDAS = [
    "FIDEVAL", "FIDUCIA", "ANEFI", "GENESIS", "VANGUARDIA",
    "ADMUNIFONDOS", "AFPV", "CAPITALIUM", "FIDUHOPE", "FIDUTLAN",
    "FINNOVARE", "FUTURFID", "GENERATRUST", "MAXFONDOS",
    "PLUSFONDOS", "SMARTFONDOS", "ZION",
]

# Palabras clave para detectar columnas automaticamente
KW_PATRIMONIO = ["patrimonio"]
KW_PARTICIPES = ["participe", "partícipe"]
KW_PARTICIPES_EXCLUIR = ["nuevo", "retirad", "retiro"]

# ---------------------------------------------------------------------------
# CLASIFICACION POR DIAS — 7 categorías estándar
# ---------------------------------------------------------------------------
CATEGORIAS_PLAZO = [
    "Menos de 30 días",
    "30 a 90 días",
    "90 a 180 días",
    "180 a 361 días",
    "Más de 361 días",
    "Fondo Cotizado",
    "Fondo Colectivo",
]
CATEGORIA_SIN_CLASIFICAR = "Sin Clasificar"

# Archivo CSV con la clasificación manual/verificada de cada fondo
CLASIFICACION_CSV = "clasificacion_fondos_plazo.csv"

# Mapeo de códigos cortos del CSV → nombre completo de categoría
MAPEO_CODIGO_CATEGORIA = {
    "<30_DIAS":         "Menos de 30 días",
    "30_90":            "30 a 90 días",
    "90_180":           "90 a 180 días",
    "180_361":          "180 a 361 días",
    ">361_DIAS":        "Más de 361 días",
    "FONDO_COTIZADO":   "Fondo Cotizado",
    "FONDO_COLECTIVO":  "Fondo Colectivo",
    "REVISAR":          CATEGORIA_SIN_CLASIFICAR,
    "SIN_CLASIFICAR":   CATEGORIA_SIN_CLASIFICAR,
    # Aceptar también nombres completos
    "Menos de 30 días": "Menos de 30 días",
    "30 a 90 días":     "30 a 90 días",
    "90 a 180 días":    "90 a 180 días",
    "180 a 361 días":   "180 a 361 días",
    "Más de 361 días":  "Más de 361 días",
    "Fondo Cotizado":   "Fondo Cotizado",
    "Fondo Colectivo":  "Fondo Colectivo",
    "Sin Clasificar":   CATEGORIA_SIN_CLASIFICAR,
}

# Encabezado institucional Fideval
ENCABEZADO_FILAS = 4   # filas 0-3: logo + título + subtítulo + separador
LOGO_FILENAME = "logo_fideval.png"

# Colores corporativos
AZUL_FIDEVAL = "#1F3864"
AZUL_MEDIO = "#2E75B6"

# Posibles nombres de columna para denominación del fondo en el catálogo
COL_NOMBRE_FONDO_CANDIDATOS = [
    "denominacion", "denominación", "nombre", "nombre_fondo",
    "razon_social", "razón_social", "fondo", "descripcion",
]

# Logging
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger("reporte_visual")


# ---------------------------------------------------------------------------
# FUNCIONES DE CLASIFICACION
# ---------------------------------------------------------------------------

def cargar_clasificacion_csv(directorio: Path) -> dict:
    """Cargar archivo CSV de clasificación por RUC.

    Returns:
        dict: {RUC: categoria_plazo}
    """
    ruta = directorio / CLASIFICACION_CSV
    if not ruta.exists():
        log.info(f"CSV de clasificación no encontrado: {ruta}")
        log.info("  Se usará auto-detección para clasificar fondos")
        return {}

    try:
        df = pd.read_csv(ruta, dtype=str)
        log.info(f"CSV de clasificación cargado: {len(df)} fondos")
    except Exception as e:
        log.warning(f"Error leyendo CSV de clasificación: {e}")
        return {}

    # Buscar columna RUC
    col_ruc = None
    for c in df.columns:
        if c.upper().strip() in ("RUC", "RUC_FONDO"):
            col_ruc = c
            break
    if col_ruc is None:
        log.warning("CSV de clasificación sin columna RUC")
        return {}

    # Buscar columna de categoría
    col_cat = None
    for c in df.columns:
        cl = c.upper().strip()
        if cl in ("CATEGORIA_PLAZO", "CATEGORIA", "PLAZO", "CLASIFICACION"):
            col_cat = c
            break
    if col_cat is None:
        log.warning("CSV de clasificación sin columna de categoría")
        return {}

    mapeo = {}
    n_ok, n_sin = 0, 0
    for _, row in df.iterrows():
        ruc = str(row[col_ruc]).strip()
        cat_raw = str(row[col_cat]).strip()
        cat = MAPEO_CODIGO_CATEGORIA.get(cat_raw, cat_raw)
        if cat in CATEGORIAS_PLAZO:
            mapeo[ruc] = cat
            n_ok += 1
        else:
            mapeo[ruc] = CATEGORIA_SIN_CLASIFICAR
            n_sin += 1

    log.info(f"  Clasificados: {n_ok} | Sin clasificar: {n_sin}")
    return mapeo


def _dias_a_categoria(dias: int) -> str:
    """Convertir número de días a categoría de plazo."""
    if dias < 30:
        return "Menos de 30 días"
    elif dias <= 90:
        return "30 a 90 días"
    elif dias <= 180:
        return "90 a 180 días"
    elif dias <= 361:
        return "180 a 361 días"
    else:
        return "Más de 361 días"


def clasificar_por_dias_auto(nombre_fondo: str) -> str:
    """Clasificar un fondo automáticamente desde su nombre completo.

    Solo clasifica cuando hay evidencia clara:
    - COTIZADO/COLECTIVO en el tipo o nombre
    - Patrones de liquidez: A LA VISTA, CASH, REPO, LÍQUIDO
    - Patrones de días explícitos: "N DÍAS", "FLEXIBLE N", "FIXED N", etc.
    """
    n = str(nombre_fondo).upper().strip()
    if not n or n == "NAN":
        return CATEGORIA_SIN_CLASIFICAR

    # 1. Tipo: COTIZADO / COLECTIVO (desde el nombre completo del fondo)
    if "COTIZADO" in n:
        return "Fondo Cotizado"
    if "COLECTIVO" in n:
        return "Fondo Colectivo"

    # 2. Liquidez inmediata
    if re.search(r'\bA\s+LA\s+VISTA\b', n):
        return "Menos de 30 días"
    if re.search(r'\bCASH\b', n):
        return "Menos de 30 días"
    if re.search(r'\bREPO\b', n):
        return "Menos de 30 días"
    if re.search(r'\bL[IÍ]QUID[OAE]?Z?\b', n):
        return "Menos de 30 días"

    # 3. Patrón "N DÍAS" / "N DIA" (el más explícito)
    m = re.search(r'(\d+)\s*D[IÍ]AS?\b', n)
    if m:
        return _dias_a_categoria(int(m.group(1)))

    # 4. Prefijos conocidos + número = días
    for prefix in ["FLEXIBLE", "FIXED", "IDEAL"]:
        m = re.search(prefix + r'\s+(\d+)', n)
        if m:
            return _dias_a_categoria(int(m.group(1)))

    # 5. Patrón PLUS (PLUS 180, 30 PLUS, 90 PLUS, PLUS 360)
    m = re.search(r'\bPLUS\s+(\d+)', n)
    if m:
        return _dias_a_categoria(int(m.group(1)))
    m = re.search(r'(\d+)\s+PLUS\b', n)
    if m:
        return _dias_a_categoria(int(m.group(1)))

    # 6. Patrón GENERA xxx N (GENERA ACCION 30, GENERA VALOR 365)
    m = re.search(r'GENERA\s+\w+\s+(\d+)', n)
    if m:
        return _dias_a_categoria(int(m.group(1)))

    return CATEGORIA_SIN_CLASIFICAR


def clasificar_fondo(ruc: str, nombre_fondo: str,
                     mapeo_csv: dict) -> str:
    """Clasificar un fondo en su categoría de plazo.

    Prioridad:
      1. Mapeo CSV (clasificación manual/verificada)
      2. Auto-detección desde el nombre del fondo
      3. Fallback: 'Sin Clasificar'
    """
    ruc_str = str(ruc).strip()
    if ruc_str in mapeo_csv:
        return mapeo_csv[ruc_str]
    return clasificar_por_dias_auto(nombre_fondo)


# ---------------------------------------------------------------------------
# FUNCIONES AUXILIARES
# ---------------------------------------------------------------------------

def encontrar_consolidado(directorio: Path) -> Path | None:
    """Buscar el CONSOLIDADO mas reciente."""
    archivos = sorted(
        directorio.glob("CONSOLIDADO_resumen_diario_*.xlsx"), reverse=True
    )
    return archivos[0] if archivos else None


def cargar_catalogo(directorio: Path) -> pd.DataFrame | None:
    """Cargar fondos_vigentes.csv con RUC, administradora y nombre fondo."""
    ruta = directorio / "fondos_vigentes.csv"
    if not ruta.exists():
        log.warning(f"No se encontro catalogo: {ruta}")
        return None
    df = pd.read_csv(ruta, dtype=str)
    log.info(f"Catalogo cargado: {len(df)} fondos desde {ruta.name}")
    log.info(f"Columnas del catalogo: {list(df.columns)}")
    return df


def encontrar_col_nombre_fondo(catalogo: pd.DataFrame) -> str | None:
    """Buscar la columna de denominacion/nombre del fondo en el catalogo."""
    cols_lower = {c.lower().strip(): c for c in catalogo.columns}
    for candidato in COL_NOMBRE_FONDO_CANDIDATOS:
        if candidato in cols_lower:
            col_real = cols_lower[candidato]
            log.info(f"Columna de nombre de fondo encontrada: '{col_real}'")
            return col_real
    log.warning(
        f"No se encontro columna de nombre de fondo. "
        f"Candidatos: {COL_NOMBRE_FONDO_CANDIDATOS}. "
        f"Columnas disponibles: {list(catalogo.columns)}"
    )
    return None


def extraer_ruc_de_archivo(nombre_archivo: str) -> str:
    """rd_0190345678001.xlsx -> 0190345678001"""
    return str(nombre_archivo).replace("rd_", "").replace(".xlsx", "").strip()


def clasificar_administradora(nombre_admin: str) -> str:
    """Clasificar administradora: extraer nombre corto limpio.

    Usa verificación de límite de palabra para evitar que 'FIDUCIA'
    coincida con 'FIDUCIARIA' (falso positivo por substring).
    """
    nombre_upper = str(nombre_admin).upper().strip()
    for admin in ADMIN_CONOCIDAS:
        admin_up = admin.upper()
        idx = nombre_upper.find(admin_up)
        if idx != -1:
            end_pos = idx + len(admin_up)
            if end_pos >= len(nombre_upper) or not nombre_upper[end_pos].isalpha():
                return admin_up
    nombre_corto = _limpiar_nombre_admin(nombre_upper)
    return nombre_corto if nombre_corto and nombre_corto != "NAN" else "SIN INFO"


def _limpiar_nombre_admin(nombre_upper: str) -> str:
    """Extraer nombre corto de administradora quitando sufijos genéricos."""
    MAPEO_NOMBRES = {
        "ADMINISTRADORA DE FONDOS ADMUNIFONDOS": "ADMUNIFONDOS",
        "FIDUCIARIA ATLÁNTIDA FIDUTLAN": "FIDUTLAN",
        "FIDUCIARIA ATLANTIDA FIDUTLAN": "FIDUTLAN",
        "ADMINISTRADORA DE FONDOS DE INVERSION Y FIDEICOMISOS FUTURA, FUTURFID": "FUTURFID",
        "ADMINISTRADORA DE FONDOS DE INVERSION Y FIDEICOMISOS FUTURA FUTURFID": "FUTURFID",
        "HOPE ADMINISTRADORA DE FONDOS Y FIDEICOMISOS FIDUHOPE": "FIDUHOPE",
        "MAXIMIZA ADMINISTRADORA DE FONDOS Y FIDEICOMISOS MAXFONDOS": "MAXFONDOS",
        "PLUSFONDOS FIDUCIARIA": "PLUSFONDOS",
        "VANGUARDIA ADMINISTRADORA DE FONDOS Y FIDEICOMISOS VANGUARDFONDOS": "VANGUARDFONDOS",
    }
    for patron, corto in MAPEO_NOMBRES.items():
        if patron in nombre_upper:
            return corto
    nombre = nombre_upper
    nombre = re.split(r"\s+ADMINISTRADORA\s+DE\s+FONDOS", nombre)[0]
    nombre = re.sub(r"\s+S\.?\s*A\.?\s*$", "", nombre)
    nombre = nombre.strip()
    return nombre if nombre else nombre_upper


def fecha_mas_cercana_antes(fechas, objetivo):
    """Encontrar la fecha disponible mas cercana <= objetivo."""
    candidatas = [f for f in fechas if f <= objetivo]
    return max(candidatas) if candidatas else None


def determinar_fechas_referencia(fechas_sorted):
    """Determinar fechas de referencia para variaciones.

    Returns:
        tuple: (fecha_ref, fecha_prev, fecha_mes_ant, fecha_anio_ant)
    """
    if len(fechas_sorted) < 2:
        fr = fechas_sorted[-1] if fechas_sorted else None
        return fr, None, None, None

    fecha_ref = fechas_sorted[-2]
    fecha_prev = fechas_sorted[-3] if len(fechas_sorted) >= 3 else None

    yr, mn = fecha_ref.year, fecha_ref.month
    if mn == 1:
        target_mes = pd.Timestamp(yr - 1, 12, 31)
    else:
        ultimo_dia = calendar.monthrange(yr, mn - 1)[1]
        target_mes = pd.Timestamp(yr, mn - 1, ultimo_dia)
    fecha_mes_ant = fecha_mas_cercana_antes(fechas_sorted, target_mes)

    target_anio = pd.Timestamp(yr - 1, 12, 31)
    fecha_anio_ant = fecha_mas_cercana_antes(fechas_sorted, target_anio)

    log.info("  Fechas referencia para variaciones:")
    log.info(f"    fecha_ref       = {fecha_ref.strftime('%d/%m/%Y')}")
    log.info(
        f"    fecha_prev (dia)= "
        f"{fecha_prev.strftime('%d/%m/%Y') if fecha_prev else 'N/D'}"
    )
    log.info(
        f"    fecha_mes_ant   = "
        f"{fecha_mes_ant.strftime('%d/%m/%Y') if fecha_mes_ant else 'N/D'}"
    )
    log.info(
        f"    fecha_anio_ant  = "
        f"{fecha_anio_ant.strftime('%d/%m/%Y') if fecha_anio_ant else 'N/D'}"
    )

    return fecha_ref, fecha_prev, fecha_mes_ant, fecha_anio_ant


# ---------------------------------------------------------------------------
# LECTURA DE DATOS DEL CONSOLIDADO
# ---------------------------------------------------------------------------

def leer_hoja_consolidado(ruta: Path, nombre_hoja: str) -> pd.DataFrame | None:
    """Leer hoja del consolidado detectando encabezados reales.

    Los Excel del SCVS tienen filas de titulo antes de las columnas reales.
    La consolidacion preserva esas filas como datos. Este metodo:
      1) Lee con header=None
      2) Busca la fila que contiene "Fecha" (encabezados reales)
      3) Filtra filas de titulo/encabezado repetidos via pd.to_datetime
    """
    df_raw = pd.read_excel(
        ruta, sheet_name=nombre_hoja, header=None, engine="openpyxl"
    )
    if df_raw.empty or len(df_raw) < 3:
        log.warning(f"Hoja '{nombre_hoja}' vacia o muy pequena")
        return None

    log.info(f"Lectura cruda: {len(df_raw)} filas x {len(df_raw.columns)} cols")

    # Buscar fila de encabezados reales
    header_idx = None
    for idx in range(min(100, len(df_raw))):
        fila = df_raw.iloc[idx]
        textos = [str(v).strip().lower() for v in fila if pd.notna(v)]
        if any("fecha" in t for t in textos):
            celdas = sum(
                1 for v in fila
                if pd.notna(v) and str(v).strip() != ""
                and str(v).strip().lower() != "nan"
            )
            if celdas >= 5:
                header_idx = idx
                break

    if header_idx is None:
        log.warning(f"No se encontro fila de encabezados en '{nombre_hoja}'")
        return None

    log.info(f"Encabezados reales en fila {header_idx}")

    # Construir nombres de columna
    encabezados = []
    for i, v in enumerate(df_raw.iloc[header_idx]):
        if pd.notna(v) and str(v).strip() and str(v).strip().lower() != "nan":
            encabezados.append(str(v).strip())
        else:
            encabezados.append(f"col_{i}")
    encabezados[0] = "ARCHIVO_ORIGEN"

    log.info(f"Columnas: {encabezados}")

    # Datos despues de la fila de encabezados
    df = df_raw.iloc[header_idx + 1:].copy()
    df.columns = encabezados
    df = df.reset_index(drop=True)

    # Columna de fecha
    col_fecha = None
    for c in encabezados:
        if "fecha" in c.lower():
            col_fecha = c
            break
    if col_fecha is None:
        return None

    # Filtrar filas de titulo/encabezado repetidos
    filas_antes = len(df)
    df[col_fecha] = pd.to_datetime(df[col_fecha], errors="coerce", dayfirst=True)
    df = df.dropna(subset=[col_fecha]).reset_index(drop=True)
    log.info(
        f"Datos validos: {len(df)} filas "
        f"(eliminadas {filas_antes - len(df)} no-dato)"
    )

    return df


def buscar_columna_metrica(columnas: list, keywords: list,
                           excluir: list | None = None) -> str | None:
    """Buscar columna por keywords, opcionalmente excluyendo otras."""
    candidatas = []
    for col in columnas:
        cl = col.lower()
        if any(kw.lower() in cl for kw in keywords):
            if excluir and any(ex.lower() in cl for ex in excluir):
                continue
            candidatas.append(col)

    if not candidatas:
        return None

    for pref in ["total", "neto", "num"]:
        for c in candidatas:
            if pref in c.lower():
                return c

    return candidatas[0]


def limpiar_nombre_hoja(nombre: str) -> str:
    """Limpiar nombre para hoja Excel (max 31 chars, sin chars invalidos)."""
    for c in ["\\", "/", "*", "?", ":", "[", "]"]:
        nombre = nombre.replace(c, "_")
    return nombre[:31]


# ---------------------------------------------------------------------------
# FORMATO EXCEL
# ---------------------------------------------------------------------------

def escribir_encabezado(workbook, ws, total_cols: int,
                        fecha_ref_str: str, titulo_hoja: str,
                        logo_path: Path | None = None) -> None:
    """Escribir encabezado institucional Fideval en las primeras filas.

    Estructura:
      Fila 0: [LOGO]  FIDEVAL S.A.
      Fila 1: [LOGO]  Administradora de Fondos y Fideicomisos
      Fila 2: [LOGO]  Informe — {titulo_hoja} | Fecha | Fuente: SCVS
      Fila 3: ───── separador ─────
    """
    last_col = total_cols

    fmt_empresa = workbook.add_format({
        "bold": True, "font_size": 16, "font_color": AZUL_FIDEVAL,
        "valign": "vcenter", "align": "left",
    })
    fmt_subtitulo = workbook.add_format({
        "font_size": 11, "font_color": AZUL_FIDEVAL,
        "valign": "vcenter", "align": "left", "italic": True,
    })
    fmt_info = workbook.add_format({
        "font_size": 10, "font_color": "#404040",
        "valign": "vcenter", "align": "left",
    })
    fmt_separador = workbook.add_format({
        "bottom": 2, "bottom_color": AZUL_FIDEVAL,
    })

    ws.set_row(0, 30)
    ws.set_row(1, 20)
    ws.set_row(2, 18)
    ws.set_row(3, 6)

    if logo_path and logo_path.exists():
        ws.insert_image(0, 0, str(logo_path), {
            "x_scale": 0.28, "y_scale": 0.28,
            "x_offset": 5, "y_offset": 2,
            "object_position": 1,
        })
        log.info(f"  Logo insertado: {logo_path.name}")
    else:
        ws.write(0, 0, "", fmt_empresa)
        if logo_path:
            log.warning(f"  Logo no encontrado: {logo_path}")

    if last_col >= 2:
        ws.merge_range(0, 1, 0, last_col, "FIDEVAL S.A.", fmt_empresa)
        ws.merge_range(
            1, 1, 1, last_col,
            "Administradora de Fondos y Fideicomisos", fmt_subtitulo,
        )
        info_line = (
            f"Informe de Administradoras — {titulo_hoja}"
            f"  |  Fecha: {fecha_ref_str}"
            f"  |  Fuente: SCVS"
        )
        ws.merge_range(2, 1, 2, last_col, info_line, fmt_info)
    else:
        ws.write(0, 1, "FIDEVAL S.A.", fmt_empresa)
        ws.write(1, 1, "Administradora de Fondos y Fideicomisos", fmt_subtitulo)
        ws.write(
            2, 1,
            f"Informe — {titulo_hoja} | {fecha_ref_str} | SCVS",
            fmt_info,
        )

    for c in range(last_col + 1):
        ws.write(3, c, "", fmt_separador)


def formatear_hoja_admin(writer, nombre_hoja: str,
                         df_final: pd.DataFrame, es_patrimonio: bool,
                         row_types: list, n_fechas: int,
                         extra_headers: list,
                         parent_admin_idx_map: dict,
                         header_offset: int = 0) -> None:
    """Formato visual: fechas + variaciones + MS%.

    Args:
        writer: ExcelWriter
        nombre_hoja: nombre de la hoja
        df_final: DataFrame con fechas + columnas extra
        es_patrimonio: True para formato decimal, False para entero
        row_types: lista de tipos ("admin", "categoria", "total")
        n_fechas: cantidad de columnas de fecha
        extra_headers: nombres de las columnas extra (variaciones + MS%)
        parent_admin_idx_map: dict {idx_subfila: idx_admin_padre}
        header_offset: filas de encabezado antes de los datos
    """
    workbook = writer.book
    ws = writer.sheets[nombre_hoja]

    n_filas = df_final.shape[0]
    num_fmt_data = "#,##0.00" if es_patrimonio else "#,##0"

    # === FORMATOS DE ENCABEZADO ===
    fmt_header = workbook.add_format({
        "bold": True, "font_color": "#FFFFFF", "bg_color": AZUL_FIDEVAL,
        "border": 1, "text_wrap": True, "align": "center",
        "valign": "vcenter", "font_size": 10,
    })
    fmt_header_var = workbook.add_format({
        "bold": True, "font_color": "#FFFFFF", "bg_color": AZUL_MEDIO,
        "border": 1, "text_wrap": True, "align": "center",
        "valign": "vcenter", "font_size": 9,
    })
    fmt_header_ms = workbook.add_format({
        "bold": True, "font_color": "#FFFFFF", "bg_color": "#548235",
        "border": 1, "text_wrap": True, "align": "center",
        "valign": "vcenter", "font_size": 9,
    })

    # === FORMATOS DE ETIQUETA (columna 0) ===
    fmt_admin_lbl = workbook.add_format({
        "bold": True, "bg_color": "#D6DCE4", "border": 1,
        "valign": "vcenter", "font_size": 10,
    })
    fmt_cat_lbl = workbook.add_format({
        "italic": True, "bg_color": "#F2F2F2", "border": 1,
        "valign": "vcenter", "font_size": 9, "indent": 1,
        "font_color": "#404040",
    })
    fmt_total_lbl = workbook.add_format({
        "bold": True, "bg_color": AZUL_FIDEVAL, "font_color": "#FFFFFF",
        "border": 2, "valign": "vcenter", "font_size": 11,
    })

    # === FORMATOS DE DATOS (columnas de fecha) ===
    fmt_admin_num = workbook.add_format({
        "num_format": num_fmt_data, "border": 1, "align": "center",
        "valign": "vcenter", "font_size": 9,
    })
    fmt_cat_num = workbook.add_format({
        "num_format": num_fmt_data, "border": 1, "align": "center",
        "valign": "vcenter", "font_size": 8, "bg_color": "#FAFAFA",
        "font_color": "#505050",
    })
    fmt_total_num = workbook.add_format({
        "num_format": num_fmt_data, "border": 2, "align": "center",
        "valign": "vcenter", "font_size": 10, "bold": True,
        "bg_color": AZUL_MEDIO, "font_color": "#FFFFFF",
    })

    # === FORMATOS DE VARIACION (flechas ▲/▼) ===
    def _make_var_fmt(bg, font_c, bold=False, pct=False):
        if pct:
            nf = '"▲ "0.00%;"▼ "0.00%;"— "0.00%'
        else:
            nf = (
                f'"▲ "{num_fmt_data};'
                f'"▼ "{num_fmt_data};'
                f'"— "{num_fmt_data}'
            )
        return workbook.add_format({
            "num_format": nf, "border": 1, "align": "center",
            "valign": "vcenter", "font_size": 8, "bold": bold,
            "bg_color": bg, "font_color": font_c,
        })

    fmt_var_pos = _make_var_fmt("#E2EFDA", "#375623")
    fmt_var_neg = _make_var_fmt("#FCE4EC", "#C62828")
    fmt_var_neu = _make_var_fmt("#F5F5F5", "#9E9E9E")
    fmt_var_pos_b = _make_var_fmt("#C6E0B4", "#375623", bold=True)
    fmt_var_neg_b = _make_var_fmt("#F8BBD0", "#C62828", bold=True)
    fmt_var_neu_b = _make_var_fmt("#EEEEEE", "#757575", bold=True)
    fmt_var_pos_p = _make_var_fmt("#E2EFDA", "#375623", pct=True)
    fmt_var_neg_p = _make_var_fmt("#FCE4EC", "#C62828", pct=True)
    fmt_var_neu_p = _make_var_fmt("#F5F5F5", "#9E9E9E", pct=True)
    fmt_var_pos_pb = _make_var_fmt("#C6E0B4", "#375623", bold=True, pct=True)
    fmt_var_neg_pb = _make_var_fmt("#F8BBD0", "#C62828", bold=True, pct=True)
    fmt_var_neu_pb = _make_var_fmt("#EEEEEE", "#757575", bold=True, pct=True)

    # === FORMATOS MARKET SHARE ===
    fmt_ms = workbook.add_format({
        "num_format": "0.00%", "border": 1, "align": "center",
        "valign": "vcenter", "font_size": 9, "bg_color": "#E2EFDA",
        "font_color": "#375623",
    })
    fmt_ms_bold = workbook.add_format({
        "num_format": "0.00%", "border": 2, "align": "center",
        "valign": "vcenter", "font_size": 10, "bold": True,
        "bg_color": "#A9D18E", "font_color": AZUL_FIDEVAL,
    })
    fmt_ms_cat = workbook.add_format({
        "num_format": "0.00%", "border": 1, "align": "center",
        "valign": "vcenter", "font_size": 8, "italic": True,
        "bg_color": "#F0F7ED", "font_color": "#548235",
    })

    # === HELPERS ===
    def _get_label_fmt(tipo):
        if tipo == "total":
            return fmt_total_lbl
        elif tipo == "categoria":
            return fmt_cat_lbl
        else:
            return fmt_admin_lbl

    def _get_data_fmt(tipo):
        if tipo == "total":
            return fmt_total_num
        elif tipo == "categoria":
            return fmt_cat_num
        else:
            return fmt_admin_num

    def _is_bold_row(tipo):
        return tipo == "total"

    def _write_var_cell(row_xl, col_xl, val, bold, is_pct):
        """Escribir celda de variación con formato verde/rojo."""
        if pd.isna(val):
            ws.write(row_xl, col_xl, "",
                     fmt_var_neu_b if bold else fmt_var_neu)
            return
        if is_pct:
            if val > 0:
                f = fmt_var_pos_pb if bold else fmt_var_pos_p
            elif val < 0:
                f = fmt_var_neg_pb if bold else fmt_var_neg_p
            else:
                f = fmt_var_neu_pb if bold else fmt_var_neu_p
        else:
            if val > 0:
                f = fmt_var_pos_b if bold else fmt_var_pos
            elif val < 0:
                f = fmt_var_neg_b if bold else fmt_var_neg
            else:
                f = fmt_var_neu_b if bold else fmt_var_neu
        ws.write_number(row_xl, col_xl, val, f)

    # === ESCRIBIR ENCABEZADOS ===
    hdr_row = header_offset
    ws.write(hdr_row, 0, "Administradora", fmt_header)

    for j in range(n_fechas):
        col_val = df_final.columns[j]
        col_str = (
            col_val.strftime("%d/%m/%Y")
            if hasattr(col_val, "strftime") else str(col_val)
        )
        ws.write(hdr_row, j + 1, col_str, fmt_header)

    for k, hdr in enumerate(extra_headers):
        col_xl = n_fechas + k + 1
        is_ms = (k == len(extra_headers) - 1)
        ws.write(hdr_row, col_xl, hdr, fmt_header_ms if is_ms else fmt_header_var)

    # === ESCRIBIR DATOS ===
    for i in range(n_filas):
        nombre = str(df_final.index[i])
        tipo = row_types[i] if i < len(row_types) else "admin"
        bold = _is_bold_row(tipo)
        row_xl = i + 1 + header_offset

        ws.write(row_xl, 0, nombre, _get_label_fmt(tipo))

        data_fmt = _get_data_fmt(tipo)
        for j in range(n_fechas):
            val = df_final.iloc[i, j]
            if pd.isna(val):
                ws.write(row_xl, j + 1, "", data_fmt)
            else:
                ws.write_number(row_xl, j + 1, val, data_fmt)

        for k in range(len(extra_headers)):
            col_df_idx = n_fechas + k
            col_xl = n_fechas + k + 1
            val = df_final.iloc[i, col_df_idx]
            is_last = (k == len(extra_headers) - 1)

            if is_last:
                # Columna MS%
                if tipo == "categoria":
                    mf = fmt_ms_cat
                elif tipo == "total":
                    mf = fmt_ms_bold
                else:
                    mf = fmt_ms
                if pd.isna(val):
                    ws.write(row_xl, col_xl, "", mf)
                else:
                    ws.write_number(row_xl, col_xl, val, mf)
            else:
                # Columna de variación
                is_pct = (k % 2 == 1)
                _write_var_cell(row_xl, col_xl, val, bold, is_pct)

    # === ANCHOS Y PANELES ===
    ws.set_column(0, 0, 50)
    ws.set_column(1, n_fechas, 14)
    for k in range(len(extra_headers)):
        is_last = (k == len(extra_headers) - 1)
        ws.set_column(
            n_fechas + k + 1, n_fechas + k + 1,
            12 if is_last else 15,
        )
    ws.freeze_panes(header_offset + 1, 1)
    ws.set_row(header_offset, 42)


# ---------------------------------------------------------------------------
# RESUMEN EJECUTIVO — GRAFICOS COMPETITIVOS
# ---------------------------------------------------------------------------

def generar_hoja_resumen(writer, df_all: pd.DataFrame,
                         mapeo_csv: dict,
                         fecha_ref, fecha_prev,
                         todas_fechas: list,
                         logo_path: Path | None = None) -> None:
    """Crear hoja Resumen Ejecutivo con gráficos de barras horizontales.

    Gráficos:
      1. Market Share por administradora (patrimonio total)
      2. Patrimonio por categoría de plazo — comparación competitiva
      3. Variación diaria por administradora
    """
    if "PATRIMONIO" not in df_all.columns or fecha_ref is None:
        log.warning("  Sin datos suficientes para Resumen Ejecutivo")
        return

    workbook = writer.book
    ws_name = "Resumen Ejecutivo"
    ws = workbook.add_worksheet(ws_name)
    writer.sheets[ws_name] = ws

    # --- Encabezado institucional ---
    fecha_ref_str = fecha_ref.strftime("%d/%m/%Y") if fecha_ref else "N/D"

    # --- Preparar datos ---
    df_ref = df_all[df_all["FECHA"] == fecha_ref].copy()
    if df_ref.empty:
        log.warning("  Sin datos en fecha_ref para Resumen Ejecutivo")
        return

    # Patrimonio total por admin
    pat_admin = (
        df_ref.dropna(subset=["PATRIMONIO"])
        .groupby("GRUPO_ADMIN")["PATRIMONIO"].sum()
        .sort_values(ascending=False)
    )
    if pat_admin.empty:
        return

    # Patrimonio por admin + categoría
    pat_admin_cat = (
        df_ref.dropna(subset=["PATRIMONIO"])
        .groupby(["GRUPO_ADMIN", "CATEGORIA"])["PATRIMONIO"].sum()
        .reset_index()
    )

    # Variación diaria por admin
    var_diaria = None
    if fecha_prev is not None:
        df_prev = df_all[df_all["FECHA"] == fecha_prev].copy()
        if not df_prev.empty:
            pat_prev = (
                df_prev.dropna(subset=["PATRIMONIO"])
                .groupby("GRUPO_ADMIN")["PATRIMONIO"].sum()
            )
            var_diaria = pat_admin.subtract(pat_prev, fill_value=0)

    # --- Formatos ---
    fmt_titulo_sec = workbook.add_format({
        "bold": True, "font_size": 14, "font_color": AZUL_FIDEVAL,
        "bottom": 2, "bottom_color": AZUL_FIDEVAL,
    })
    fmt_header_tbl = workbook.add_format({
        "bold": True, "font_color": "#FFFFFF", "bg_color": AZUL_FIDEVAL,
        "border": 1, "align": "center", "font_size": 10,
    })
    fmt_data = workbook.add_format({
        "num_format": "#,##0.00", "border": 1, "align": "center",
        "font_size": 9,
    })
    fmt_pct = workbook.add_format({
        "num_format": "0.00%", "border": 1, "align": "center",
        "font_size": 9,
    })
    fmt_lbl = workbook.add_format({
        "border": 1, "font_size": 9, "bold": True,
    })
    fmt_lbl_fideval = workbook.add_format({
        "border": 1, "font_size": 9, "bold": True,
        "bg_color": "#D6E4F0", "font_color": AZUL_FIDEVAL,
    })

    # Encabezado institucional
    total_cols_resumen = 10
    escribir_encabezado(
        workbook, ws, total_cols_resumen,
        fecha_ref_str, "Resumen Ejecutivo",
        logo_path=logo_path,
    )

    # ================================================================
    # TABLA 1: Market Share (patrimonio total por admin)
    # ================================================================
    row = ENCABEZADO_FILAS + 1
    ws.write(row, 0, "MARKET SHARE — Patrimonio Total", fmt_titulo_sec)
    ws.merge_range(row, 0, row, 3, "MARKET SHARE — Patrimonio Total",
                   fmt_titulo_sec)
    row += 1

    ws.write(row, 0, "Administradora", fmt_header_tbl)
    ws.write(row, 1, "Patrimonio", fmt_header_tbl)
    ws.write(row, 2, "% Participación", fmt_header_tbl)
    row += 1

    total_mercado = pat_admin.sum()
    tbl1_start = row
    admins_orden = pat_admin.index.tolist()

    for admin in admins_orden:
        val = pat_admin[admin]
        pct = val / total_mercado if total_mercado != 0 else 0
        lbl_fmt = fmt_lbl_fideval if admin == ADMIN_PRINCIPAL else fmt_lbl
        ws.write(row, 0, admin, lbl_fmt)
        ws.write_number(row, 1, val, fmt_data)
        ws.write_number(row, 2, pct, fmt_pct)
        row += 1
    tbl1_end = row - 1

    # --- Gráfico 1: Barras horizontales Market Share ---
    chart1 = workbook.add_chart({"type": "bar"})
    chart1.add_series({
        "name":       "Patrimonio",
        "categories": [ws_name, tbl1_start, 0, tbl1_end, 0],
        "values":     [ws_name, tbl1_start, 1, tbl1_end, 1],
        "fill":       {"color": AZUL_MEDIO},
        "border":     {"color": AZUL_FIDEVAL},
    })
    chart1.set_title({"name": f"Patrimonio por Administradora ({fecha_ref_str})"})
    chart1.set_x_axis({"num_format": "#,##0", "name": "Patrimonio (USD)"})
    chart1.set_y_axis({"reverse": True})
    chart1.set_legend({"none": True})
    chart1.set_size({"width": 700, "height": 400})
    chart1.set_style(10)

    # Insertar gráfico a la derecha de la tabla
    ws.insert_chart(tbl1_start, 4, chart1)

    # ================================================================
    # TABLA 2: Patrimonio por categoría (competitivo)
    # ================================================================
    row = max(row, tbl1_start + 22) + 2
    ws.write(row, 0, "DESGLOSE POR CATEGORÍA DE PLAZO", fmt_titulo_sec)
    ws.merge_range(row, 0, row, 3 + len(CATEGORIAS_PLAZO),
                   "DESGLOSE POR CATEGORÍA DE PLAZO", fmt_titulo_sec)
    row += 1

    # Encabezados: Admin | Cat1 | Cat2 | ... | Cat7
    ws.write(row, 0, "Administradora", fmt_header_tbl)
    for ci, cat in enumerate(CATEGORIAS_PLAZO):
        ws.write(row, ci + 1, cat, fmt_header_tbl)
    row += 1

    tbl2_start = row
    # Tabla pivotada: admin × categoría
    pivot_cat = pat_admin_cat.pivot_table(
        values="PATRIMONIO", index="GRUPO_ADMIN",
        columns="CATEGORIA", aggfunc="sum", fill_value=0,
    )
    # Reindexar con orden de admins y categorías
    for cat in CATEGORIAS_PLAZO:
        if cat not in pivot_cat.columns:
            pivot_cat[cat] = 0.0
    pivot_cat = pivot_cat.reindex(columns=CATEGORIAS_PLAZO, fill_value=0)
    # Si hay "Sin Clasificar", agregar al final
    if CATEGORIA_SIN_CLASIFICAR in pat_admin_cat["CATEGORIA"].values:
        sc = pat_admin_cat[
            pat_admin_cat["CATEGORIA"] == CATEGORIA_SIN_CLASIFICAR
        ].groupby("GRUPO_ADMIN")["PATRIMONIO"].sum()
        pivot_cat[CATEGORIA_SIN_CLASIFICAR] = sc.reindex(
            pivot_cat.index, fill_value=0
        )

    pivot_cat = pivot_cat.reindex(admins_orden, fill_value=0)

    for admin in admins_orden:
        lbl_fmt = fmt_lbl_fideval if admin == ADMIN_PRINCIPAL else fmt_lbl
        ws.write(row, 0, admin, lbl_fmt)
        for ci, cat in enumerate(CATEGORIAS_PLAZO):
            val = pivot_cat.loc[admin, cat] if admin in pivot_cat.index else 0
            ws.write_number(row, ci + 1, val, fmt_data)
        row += 1
    tbl2_end = row - 1

    # --- Gráficos por categoría (barras horizontales) ---
    # Uno por cada categoría con datos significativos
    chart_col_start = len(CATEGORIAS_PLAZO) + 2
    charts_created = 0
    for ci, cat in enumerate(CATEGORIAS_PLAZO):
        col_data = ci + 1
        # Verificar que hay datos en esta categoría
        tiene_datos = any(
            pivot_cat.loc[a, cat] > 0 for a in admins_orden
            if a in pivot_cat.index
        )
        if not tiene_datos:
            continue

        chart_cat = workbook.add_chart({"type": "bar"})
        chart_cat.add_series({
            "name":       cat,
            "categories": [ws_name, tbl2_start, 0, tbl2_end, 0],
            "values":     [ws_name, tbl2_start, col_data, tbl2_end, col_data],
            "fill":       {"color": AZUL_MEDIO},
            "border":     {"color": AZUL_FIDEVAL},
        })
        chart_cat.set_title({"name": f"{cat} ({fecha_ref_str})"})
        chart_cat.set_x_axis({"num_format": "#,##0"})
        chart_cat.set_y_axis({"reverse": True})
        chart_cat.set_legend({"none": True})
        chart_cat.set_size({"width": 550, "height": 350})
        chart_cat.set_style(10)

        # Posicionar gráficos en dos columnas debajo de la tabla
        chart_row = tbl2_end + 2 + (charts_created // 2) * 20
        chart_col = chart_col_start if charts_created % 2 == 0 else (
            chart_col_start + 8
        )
        ws.insert_chart(chart_row, chart_col - len(CATEGORIAS_PLAZO), chart_cat)
        charts_created += 1

    # ================================================================
    # TABLA 3: Variación diaria (competitivo)
    # ================================================================
    if var_diaria is not None and not var_diaria.empty:
        row = tbl2_end + 2 + ((charts_created + 1) // 2) * 20 + 2
        ws.write(row, 0, "VARIACIÓN DIARIA — Competitiva", fmt_titulo_sec)
        ws.merge_range(row, 0, row, 3,
                       "VARIACIÓN DIARIA — Competitiva", fmt_titulo_sec)
        row += 1

        ws.write(row, 0, "Administradora", fmt_header_tbl)
        ws.write(row, 1, "Var Abs", fmt_header_tbl)
        ws.write(row, 2, "Var %", fmt_header_tbl)
        row += 1

        tbl3_start = row
        var_sorted = var_diaria.reindex(admins_orden)

        for admin in admins_orden:
            val = var_sorted.get(admin, 0)
            prev_val = pat_admin.get(admin, 0) - val
            pct = val / abs(prev_val) if prev_val != 0 else 0
            lbl_fmt = fmt_lbl_fideval if admin == ADMIN_PRINCIPAL else fmt_lbl
            ws.write(row, 0, admin, lbl_fmt)
            ws.write_number(row, 1, val, fmt_data)
            ws.write_number(row, 2, pct, fmt_pct)
            row += 1
        tbl3_end = row - 1

        chart3 = workbook.add_chart({"type": "bar"})
        chart3.add_series({
            "name":       "Variación Diaria",
            "categories": [ws_name, tbl3_start, 0, tbl3_end, 0],
            "values":     [ws_name, tbl3_start, 1, tbl3_end, 1],
            "fill":       {"color": "#2E75B6"},
            "border":     {"color": AZUL_FIDEVAL},
        })
        chart3.set_title({
            "name": (
                f"Variación Diaria Patrimonio "
                f"({fecha_ref.strftime('%d/%m')} vs "
                f"{fecha_prev.strftime('%d/%m')})"
            )
        })
        chart3.set_x_axis({"num_format": "#,##0"})
        chart3.set_y_axis({"reverse": True})
        chart3.set_legend({"none": True})
        chart3.set_size({"width": 700, "height": 400})
        chart3.set_style(10)
        ws.insert_chart(tbl3_start, 4, chart3)

    # Anchos de columna
    ws.set_column(0, 0, 30)
    ws.set_column(1, 1 + len(CATEGORIAS_PLAZO), 16)

    log.info("  Hoja Resumen Ejecutivo creada con gráficos")


# ---------------------------------------------------------------------------
# FUNCION PRINCIPAL
# ---------------------------------------------------------------------------

def generar_reporte_visual() -> str | None:
    """Generar reporte por administradora + categoría + variaciones + MS%."""
    log.info("=" * 70)
    log.info("REPORTE VISUAL — Administradora + Categoría de Plazo")
    log.info(f"Admin principal: {ADMIN_PRINCIPAL}")
    log.info(f"Categorías: {CATEGORIAS_PLAZO}")
    log.info("=" * 70)

    # --- Buscar consolidado ---
    consolidado_path = encontrar_consolidado(OUTPUT_DIR)
    if consolidado_path is None:
        log.error(
            f"No se encontro CONSOLIDADO_resumen_diario_*.xlsx en {OUTPUT_DIR}"
        )
        return None
    log.info(f"Consolidado: {consolidado_path.name}")

    # --- Cargar catálogo ---
    catalogo = cargar_catalogo(OUTPUT_DIR)
    col_nombre_fondo = None
    if catalogo is not None:
        col_nombre_fondo = encontrar_col_nombre_fondo(catalogo)

    # --- Cargar clasificación CSV ---
    mapeo_csv = cargar_clasificacion_csv(OUTPUT_DIR)

    # --- Leer hojas de datos ---
    xls = pd.ExcelFile(consolidado_path, engine="openpyxl")
    hojas_datos = [h for h in xls.sheet_names if h.upper() not in HOJAS_EXCLUIR]
    log.info(f"Hojas en archivo: {xls.sheet_names}")
    log.info(f"Hojas de datos: {hojas_datos}")

    if not hojas_datos:
        log.error("El consolidado no tiene hojas de datos")
        return None

    # --- Leer cada hoja, estandarizar y acumular ---
    frames = []

    for hoja in hojas_datos:
        log.info(f"\n{'─' * 50}")
        log.info(f"Procesando hoja: {hoja}")
        log.info(f"{'─' * 50}")

        df = leer_hoja_consolidado(consolidado_path, hoja)
        if df is None:
            log.warning(f"Saltando hoja '{hoja}'")
            continue

        # Detectar columna de fecha
        col_fecha = None
        for c in df.columns:
            if "fecha" in c.lower():
                col_fecha = c
                break
        if col_fecha is None:
            log.warning(f"Sin columna de fecha en '{hoja}'")
            continue

        # Detectar columna de PATRIMONIO
        col_pat = buscar_columna_metrica(list(df.columns), KW_PATRIMONIO)
        if col_pat:
            log.info(f"  Columna patrimonio: '{col_pat}'")
        else:
            log.warning(f"  No se encontro columna de patrimonio en '{hoja}'")

        # Detectar columna de PARTICIPES
        col_par = buscar_columna_metrica(
            list(df.columns), KW_PARTICIPES, excluir=KW_PARTICIPES_EXCLUIR
        )
        if col_par:
            log.info(f"  Columna participes: '{col_par}'")
        else:
            col_par = buscar_columna_metrica(
                list(df.columns), KW_PARTICIPES
            )
            if col_par:
                log.info(f"  Columna participes (fallback): '{col_par}'")
            else:
                log.warning(
                    f"  No se encontro columna de participes en '{hoja}'"
                )

        if col_pat is None and col_par is None:
            log.warning(f"Sin metricas utiles en '{hoja}'. Saltando.")
            continue

        # Extraer RUC del nombre de archivo
        df["RUC"] = df["ARCHIVO_ORIGEN"].apply(extraer_ruc_de_archivo)

        # Cruzar con catálogo para obtener administradora y nombre del fondo
        if catalogo is not None and "ruc" in catalogo.columns:
            cols_cat = ["ruc"]
            rename_map = {"ruc": "RUC"}

            if "administradora" in catalogo.columns:
                cols_cat.append("administradora")
                rename_map["administradora"] = "ADMIN_ORIG"

            if col_nombre_fondo and col_nombre_fondo in catalogo.columns:
                cols_cat.append(col_nombre_fondo)
                rename_map[col_nombre_fondo] = "NOMBRE_FONDO"

            cat = catalogo[cols_cat].copy()
            cat = cat.rename(columns=rename_map)
            cat = cat.drop_duplicates(subset=["RUC"])
            df = df.merge(cat, on="RUC", how="left")

            if "ADMIN_ORIG" not in df.columns:
                df["ADMIN_ORIG"] = "Sin info"
            else:
                df["ADMIN_ORIG"] = df["ADMIN_ORIG"].fillna("Sin info")

            if "NOMBRE_FONDO" not in df.columns:
                df["NOMBRE_FONDO"] = ""
            else:
                df["NOMBRE_FONDO"] = df["NOMBRE_FONDO"].fillna("")
        else:
            df["ADMIN_ORIG"] = "Sin catalogo"
            df["NOMBRE_FONDO"] = ""

        # Clasificar administradora
        df["GRUPO_ADMIN"] = df["ADMIN_ORIG"].apply(clasificar_administradora)

        # Clasificar categoría de plazo (NUEVO SISTEMA)
        df["CATEGORIA"] = df.apply(
            lambda row: clasificar_fondo(
                row.get("RUC", ""),
                row.get("NOMBRE_FONDO", ""),
                mapeo_csv,
            ),
            axis=1,
        )

        # Estadísticas de clasificación
        fondos_unicos = df["RUC"].nunique()
        distribucion = (
            df.drop_duplicates("RUC")["GRUPO_ADMIN"]
            .value_counts().to_dict()
        )
        log.info(f"  Fondos unicos: {fondos_unicos}")
        log.info(f"  Distribución por grupo: {distribucion}")

        # Log detallado de clasificación
        for admin in df["GRUPO_ADMIN"].unique():
            fondos_admin = df[df["GRUPO_ADMIN"] == admin].drop_duplicates("RUC")
            if len(fondos_admin) > 0:
                dist_cat = fondos_admin["CATEGORIA"].value_counts().to_dict()
                log.info(f"    {admin} categorías: {dist_cat}")
                for _, fondo in fondos_admin.iterrows():
                    log.info(
                        f"      {str(fondo.get('NOMBRE_FONDO', ''))[:50]:50s} "
                        f"-> {fondo['CATEGORIA']}"
                    )

        # Construir DataFrame estandarizado
        resultado = pd.DataFrame()
        resultado["FECHA"] = df[col_fecha]
        resultado["GRUPO_ADMIN"] = df["GRUPO_ADMIN"]
        resultado["RUC"] = df["RUC"]
        resultado["CATEGORIA"] = df["CATEGORIA"]

        if col_pat:
            resultado["PATRIMONIO"] = pd.to_numeric(
                df[col_pat], errors="coerce"
            )
        if col_par:
            resultado["PARTICIPES"] = pd.to_numeric(
                df[col_par], errors="coerce"
            )

        frames.append(resultado)

    if not frames:
        log.error("No se obtuvieron datos de ninguna hoja")
        return None

    # --- Combinar todos los datos ---
    df_all = pd.concat(frames, ignore_index=True)
    total_fondos = df_all["RUC"].nunique()
    total_fechas = df_all["FECHA"].nunique()
    log.info(f"\n{'=' * 50}")
    log.info("DATOS COMBINADOS")
    log.info(f"  Filas totales: {len(df_all):,}")
    log.info(f"  Fondos unicos: {total_fondos}")
    log.info(f"  Fechas unicas: {total_fechas}")
    log.info(
        f"  Distribución fondos por grupo: "
        f"{df_all.drop_duplicates('RUC')['GRUPO_ADMIN'].value_counts().to_dict()}"
    )
    log.info(
        f"  Distribución por categoría: "
        f"{df_all.drop_duplicates('RUC')['CATEGORIA'].value_counts().to_dict()}"
    )
    log.info(f"{'=' * 50}")

    # --- Métricas a generar ---
    metricas_config = []
    if "PATRIMONIO" in df_all.columns and df_all["PATRIMONIO"].notna().any():
        metricas_config.append(("PATRIMONIO", "Patrimonio Total", True))
    if "PARTICIPES" in df_all.columns and df_all["PARTICIPES"].notna().any():
        metricas_config.append(("PARTICIPES", "Num Participes", False))

    if not metricas_config:
        log.error("No se encontraron datos de patrimonio ni participes")
        return None

    log.info(f"Metricas a generar: {[m[1] for m in metricas_config]}")

    # --- Generar reporte ---
    ahora = datetime.now().strftime("%Y%m%d_%H%M")
    salida_path = OUTPUT_DIR / f"REPORTE_VISUAL_resumen_diario_{ahora}.xlsx"
    hojas_creadas = 0
    fecha_ref_global = None
    fecha_prev_global = None
    todas_fechas_global = []

    with pd.ExcelWriter(salida_path, engine="xlsxwriter") as writer:

        for col_metrica, nombre_hoja, es_patrimonio in metricas_config:
            log.info(f"\n--- Generando hoja: {nombre_hoja} ---")

            # == PIVOT POR ADMINISTRADORA (totales) ==
            agrupado_admin = (
                df_all
                .dropna(subset=[col_metrica])
                .groupby(["GRUPO_ADMIN", "FECHA"])[col_metrica]
                .sum()
                .reset_index()
            )
            pivot_admin = agrupado_admin.pivot_table(
                values=col_metrica,
                index="GRUPO_ADMIN",
                columns="FECHA",
                aggfunc="sum",
            )
            pivot_admin = pivot_admin.sort_index(axis=1)

            log.info(
                f"  Pivot admin: {pivot_admin.shape[0]} admins x "
                f"{pivot_admin.shape[1]} fechas"
            )

            # == PIVOT POR ADMINISTRADORA + CATEGORIA (sub-filas) ==
            agrupado_cat = (
                df_all
                .dropna(subset=[col_metrica])
                .groupby(["GRUPO_ADMIN", "CATEGORIA", "FECHA"])[col_metrica]
                .sum()
                .reset_index()
            )
            pivot_cat = agrupado_cat.pivot_table(
                values=col_metrica,
                index=["GRUPO_ADMIN", "CATEGORIA"],
                columns="FECHA",
                aggfunc="sum",
            )
            if not pivot_cat.empty:
                pivot_cat = pivot_cat.sort_index(axis=1)

            # Mismas fechas en ambos pivots
            todas_fechas = pivot_admin.columns.tolist()
            if not pivot_cat.empty:
                pivot_cat = pivot_cat.reindex(columns=todas_fechas)

            # Fechas de referencia
            fechas_sorted = sorted(todas_fechas)
            fecha_ref, fecha_prev, fecha_mes_ant, fecha_anio_ant = \
                determinar_fechas_referencia(fechas_sorted)

            # Guardar para Resumen Ejecutivo (usar de patrimonio)
            if es_patrimonio:
                fecha_ref_global = fecha_ref
                fecha_prev_global = fecha_prev
                todas_fechas_global = todas_fechas

            # --- Construir filas de la tabla ---
            # TODAS las admins: FIDEVAL primero, luego por patrimonio desc
            todas_admins = pivot_admin.index.tolist()
            ultima_fecha = todas_fechas[-1] if todas_fechas else None

            if ultima_fecha is not None:
                admins_sorted = (
                    pivot_admin.loc[:, ultima_fecha]
                    .sort_values(ascending=False)
                    .index.tolist()
                )
            else:
                admins_sorted = sorted(todas_admins)

            # Fideval primero
            if ADMIN_PRINCIPAL in admins_sorted:
                admins_sorted.remove(ADMIN_PRINCIPAL)
                admins_sorted.insert(0, ADMIN_PRINCIPAL)

            log.info(f"  Orden de admins: {admins_sorted}")

            rows_list = []
            row_names = []
            row_types = []
            parent_admin_idx_map = {}

            for admin in admins_sorted:
                # Fila principal de la administradora (TOTAL admin)
                admin_row_idx = len(rows_list)
                rows_list.append(pivot_admin.loc[admin].values)
                row_names.append(admin)
                row_types.append("admin")

                # Sub-filas por categoría de plazo
                for cat in CATEGORIAS_PLAZO:
                    if (
                        not pivot_cat.empty
                        and (admin, cat) in pivot_cat.index
                    ):
                        parent_admin_idx_map[len(rows_list)] = admin_row_idx
                        rows_list.append(
                            pivot_cat.loc[(admin, cat)].values
                        )
                        row_names.append(f"  {cat}")
                        row_types.append("categoria")

                # Sub-fila "Sin Clasificar"
                if (
                    not pivot_cat.empty
                    and (admin, CATEGORIA_SIN_CLASIFICAR) in pivot_cat.index
                ):
                    parent_admin_idx_map[len(rows_list)] = admin_row_idx
                    rows_list.append(
                        pivot_cat.loc[
                            (admin, CATEGORIA_SIN_CLASIFICAR)
                        ].values
                    )
                    row_names.append(f"  {CATEGORIA_SIN_CLASIFICAR}")
                    row_types.append("categoria")

            # TOTAL FONDOS
            total_values = pivot_admin.sum(axis=0).values
            rows_list.append(total_values)
            row_names.append("TOTAL FONDOS")
            row_types.append("total")

            if not rows_list:
                log.warning(f"  Sin datos para '{nombre_hoja}'")
                continue

            # DataFrame con columnas de fecha
            df_final = pd.DataFrame(
                rows_list,
                columns=todas_fechas,
                index=row_names,
            )
            n_fechas = len(todas_fechas)

            log.info(
                f"  Tabla base: {df_final.shape[0]} filas x "
                f"{n_fechas} fechas"
            )

            # ========================================================
            # COLUMNAS EXTRA: VARIACIONES + MARKET SHARE
            # ========================================================
            extra_headers = []

            def _add_variation(fr, fp, label_short):
                """Agregar variación absoluta + porcentual."""
                if fr is None or fp is None:
                    return
                if fr not in df_final.columns or fp not in df_final.columns:
                    return

                ref_vals = df_final[fr].copy()
                prev_vals = df_final[fp].copy()

                var_abs = ref_vals - prev_vals
                hdr_abs = (
                    f"Var {label_short}\n"
                    f"({fr.strftime('%d/%m')} vs "
                    f"{fp.strftime('%d/%m')})"
                )
                df_final[hdr_abs] = var_abs
                extra_headers.append(hdr_abs)

                prev_safe = prev_vals.replace(0, np.nan)
                var_pct = (ref_vals - prev_vals) / prev_safe.abs()
                hdr_pct = f"Var {label_short} %"
                df_final[hdr_pct] = var_pct
                extra_headers.append(hdr_pct)

            _add_variation(fecha_ref, fecha_prev, "Día")
            _add_variation(fecha_ref, fecha_mes_ant, "Mes")
            _add_variation(fecha_ref, fecha_anio_ant, "Año")

            # --- Columna MS% / Concentración ---
            ms_header = (
                f"% Part.\n({fecha_ref.strftime('%d/%m/%Y')})"
                if fecha_ref else "% Part."
            )

            total_row_idx = row_names.index("TOTAL FONDOS")
            total_ref_val = (
                df_final.iloc[total_row_idx][fecha_ref]
                if fecha_ref and fecha_ref in todas_fechas
                else np.nan
            )

            ms_values = []
            for i, tipo in enumerate(row_types):
                if fecha_ref is None or fecha_ref not in todas_fechas:
                    ms_values.append(np.nan)
                    continue

                ref_val = df_final.iloc[i][fecha_ref]

                if tipo == "total":
                    ms_values.append(1.0)
                elif tipo == "categoria":
                    # Concentración: categoría / total admin padre
                    admin_idx = parent_admin_idx_map.get(i)
                    if admin_idx is not None:
                        admin_val = df_final.iloc[admin_idx][fecha_ref]
                        if pd.notna(admin_val) and admin_val != 0:
                            ms_values.append(ref_val / admin_val)
                        else:
                            ms_values.append(np.nan)
                    else:
                        ms_values.append(np.nan)
                else:
                    # Market share: admin / total mercado
                    if pd.notna(total_ref_val) and total_ref_val != 0:
                        ms_values.append(ref_val / total_ref_val)
                    else:
                        ms_values.append(np.nan)

            df_final[ms_header] = ms_values
            extra_headers.append(ms_header)

            log.info(
                f"  Columnas extra: {len(extra_headers)} "
                f"({', '.join(h.split(chr(10))[0] for h in extra_headers)})"
            )
            log.info(f"  Tabla final: {df_final.shape}")

            # --- Escribir a Excel ---
            nombre_hoja_limpio = limpiar_nombre_hoja(nombre_hoja)
            df_final.to_excel(
                writer,
                sheet_name=nombre_hoja_limpio,
                startrow=ENCABEZADO_FILAS,
                startcol=0,
                merge_cells=False,
                header=False,
                index=False,
            )

            # Formato visual
            formatear_hoja_admin(
                writer, nombre_hoja_limpio, df_final, es_patrimonio,
                row_types, n_fechas, extra_headers, parent_admin_idx_map,
                header_offset=ENCABEZADO_FILAS,
            )

            # Encabezado institucional
            fecha_ref_str = (
                fecha_ref.strftime("%d/%m/%Y") if fecha_ref else "N/D"
            )
            total_cols = n_fechas + len(extra_headers)
            logo_path = BASE_DIR / "assets" / LOGO_FILENAME
            escribir_encabezado(
                writer.book, writer.sheets[nombre_hoja_limpio],
                total_cols, fecha_ref_str, nombre_hoja,
                logo_path=logo_path,
            )
            hojas_creadas += 1

        # --- Hoja Resumen Ejecutivo ---
        if hojas_creadas > 0 and fecha_ref_global is not None:
            logo_path = BASE_DIR / "assets" / LOGO_FILENAME
            generar_hoja_resumen(
                writer, df_all, mapeo_csv,
                fecha_ref_global, fecha_prev_global,
                todas_fechas_global,
                logo_path=logo_path,
            )

        # --- Hoja INFO ---
        if hojas_creadas > 0:
            cat_dist = (
                df_all.drop_duplicates("RUC")["CATEGORIA"]
                .value_counts().to_dict()
            )
            fondos_clasificados = sum(
                v for k, v in cat_dist.items()
                if k in CATEGORIAS_PLAZO
            )
            fondos_sin_clasificar = cat_dist.get(
                CATEGORIA_SIN_CLASIFICAR, 0
            )

            info_data = {
                "Parametro": [
                    "Fecha de generación",
                    "Archivo consolidado",
                    "Catálogo de fondos",
                    "CSV de clasificación",
                    "Total fondos en datos",
                    "Total fechas en datos",
                    "Administradoras encontradas",
                    "Fondos clasificados",
                    "Fondos sin clasificar",
                    "Fecha referencia variaciones",
                    "Hojas generadas",
                ],
                "Valor": [
                    datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    consolidado_path.name,
                    "Sí" if catalogo is not None else "No disponible",
                    "Sí" if mapeo_csv else "No (auto-detección)",
                    total_fondos,
                    total_fechas,
                    len(df_all["GRUPO_ADMIN"].unique()),
                    fondos_clasificados,
                    fondos_sin_clasificar,
                    (
                        fecha_ref_global.strftime("%d/%m/%Y")
                        if fecha_ref_global else "N/D"
                    ),
                    hojas_creadas,
                ],
            }
            df_info = pd.DataFrame(info_data)
            df_info.to_excel(
                writer, sheet_name="INFO", index=False, startrow=1
            )
            ws_info = writer.sheets["INFO"]
            fmt_titulo = writer.book.add_format({
                "bold": True, "font_size": 14, "font_color": "#1F4E79"
            })
            ws_info.write(
                0, 0,
                "REPORTE VISUAL — Administradora + Categoría + Variaciones",
                fmt_titulo,
            )
            ws_info.set_column(0, 0, 40)
            ws_info.set_column(1, 1, 60)

            # --- Distribución por categoría ---
            row_start = len(info_data["Parametro"]) + 4
            fmt_seccion = writer.book.add_format({
                "bold": True, "font_size": 12, "font_color": "#1F4E79",
                "bottom": 2, "bottom_color": "#1F4E79",
            })
            ws_info.write(
                row_start, 0,
                "Distribución por categoría de plazo", fmt_seccion,
            )
            ws_info.write(row_start, 1, "", fmt_seccion)
            row_curr = row_start + 1

            fmt_cat_info = writer.book.add_format({
                "bold": True, "border": 1,
            })
            fmt_val_info = writer.book.add_format({
                "border": 1, "align": "center",
            })

            for cat in CATEGORIAS_PLAZO + [CATEGORIA_SIN_CLASIFICAR]:
                n = cat_dist.get(cat, 0)
                if n > 0:
                    ws_info.write(row_curr, 0, cat, fmt_cat_info)
                    ws_info.write(row_curr, 1, n, fmt_val_info)
                    row_curr += 1

            # --- Clasificación detallada por admin ---
            row_curr += 2
            ws_info.write(
                row_curr, 0,
                "Clasificación detallada por administradora", fmt_seccion,
            )
            ws_info.write(row_curr, 1, "", fmt_seccion)
            row_curr += 1

            fmt_admin_info = writer.book.add_format({
                "bold": True, "bg_color": "#D6E4F0", "border": 1,
            })
            fmt_cat_det = writer.book.add_format({
                "italic": True, "border": 1,
            })
            fmt_fondos_info = writer.book.add_format({
                "border": 1, "text_wrap": True,
            })

            for admin in sorted(df_all["GRUPO_ADMIN"].unique()):
                fondos_admin = df_all[
                    df_all["GRUPO_ADMIN"] == admin
                ].drop_duplicates("RUC")
                ws_info.write(
                    row_curr, 0,
                    f"{admin} ({len(fondos_admin)} fondos)",
                    fmt_admin_info,
                )
                ws_info.write(row_curr, 1, "", fmt_admin_info)
                row_curr += 1

                for cat in CATEGORIAS_PLAZO + [CATEGORIA_SIN_CLASIFICAR]:
                    fondos_cat = fondos_admin[
                        fondos_admin["CATEGORIA"] == cat
                    ]
                    if len(fondos_cat) > 0:
                        ws_info.write(
                            row_curr, 0, f"  {cat}", fmt_cat_det,
                        )
                        ws_info.write(
                            row_curr, 1,
                            f"{len(fondos_cat)} fondos",
                            fmt_fondos_info,
                        )
                        row_curr += 1

            # --- Notas ---
            row_curr += 2
            fmt_nota_titulo = writer.book.add_format({
                "bold": True, "font_size": 12, "font_color": "#1F4E79",
                "bottom": 2, "bottom_color": "#1F4E79",
            })
            ws_info.write(
                row_curr, 0, "Notas sobre el reporte", fmt_nota_titulo,
            )
            ws_info.write(row_curr, 1, "", fmt_nota_titulo)
            row_curr += 1

            notas = [
                (
                    "Categorías de plazo",
                    "Clasificación estandarizada por días: <30, 30-90, "
                    "90-180, 180-361, >361, Cotizado, Colectivo. "
                    "Aplica a TODAS las administradoras.",
                ),
                (
                    "Var Día / Var Día %",
                    "Variación diaria: penúltima fecha vs la anterior.",
                ),
                (
                    "Var Mes / Var Mes %",
                    "Variación mensual: fecha referencia vs último día "
                    "hábil del mes anterior.",
                ),
                (
                    "Var Año / Var Año %",
                    "Variación anual: fecha referencia vs último día "
                    "hábil de diciembre del año anterior.",
                ),
                (
                    "% Part. (Administradora)",
                    "Market Share: patrimonio admin / total mercado.",
                ),
                (
                    "% Part. (Sub-fila categoría)",
                    "Concentración: patrimonio categoría / total admin.",
                ),
                (
                    "TOTAL FONDOS",
                    "Suma de TODOS los fondos del mercado.",
                ),
                (
                    "Resumen Ejecutivo",
                    "Gráficos de barras horizontales para comparación "
                    "competitiva por categoría de fondos.",
                ),
                (
                    "Sin Clasificar",
                    "Fondos que no pudieron ser clasificados "
                    "automáticamente. Editar clasificacion_fondos_plazo.csv "
                    "para asignar su categoría.",
                ),
            ]
            fmt_nota_lbl = writer.book.add_format({
                "bold": True, "border": 1,
            })
            fmt_nota_txt = writer.book.add_format({
                "border": 1, "text_wrap": True,
            })
            for lbl, txt in notas:
                ws_info.write(row_curr, 0, lbl, fmt_nota_lbl)
                ws_info.write(row_curr, 1, txt, fmt_nota_txt)
                row_curr += 1

    if hojas_creadas == 0:
        log.error("No se genero ninguna hoja de reporte")
        salida_path.unlink(missing_ok=True)
        return None

    log.info(f"\n{'=' * 70}")
    log.info(f"REPORTE GENERADO: {salida_path.name}")
    log.info(f"Hojas: {hojas_creadas} + Resumen Ejecutivo + INFO")
    log.info(f"Ubicacion: {salida_path}")
    log.info(f"{'=' * 70}")

    return str(salida_path)


# ---------------------------------------------------------------------------
# EJECUTAR
# ---------------------------------------------------------------------------

if __name__ == "__main__":
    try:
        resultado = generar_reporte_visual()
        if resultado is None:
            log.error("No se pudo generar el reporte visual.")
            sys.exit(1)
    except Exception as e:
        log.error(f"Error fatal: {e}", exc_info=True)
        sys.exit(1)
