#!/usr/bin/env python3
###############################################################################
# 04_reporte_visual.py
# Reporte visual agrupado por Administradora — Resumen Diario SCVS
# CON sub-filas por plazo + variaciones + Market Share
###############################################################################
#
# ENTRADA:
#   - BDD Final/resumen_diario/CONSOLIDADO_resumen_diario_*.xlsx
#   - BDD Final/resumen_diario/fondos_vigentes.csv
#
# SALIDA:
#   - REPORTE_VISUAL_resumen_diario_YYYYMMDD_HHMM.xlsx con 2 hojas:
#     1) "Patrimonio Total"  — patrimonio neto por administradora y fecha
#     2) "Num Participes"    — total de participes por administradora y fecha
#
#     Filas:
#       FIDEVAL  + sub-filas (Corto/Mediano/Largo Plazo)
#       FIDUCIA  + sub-filas
#       ANEFI    + sub-filas
#       GENESIS  + sub-filas
#       VANGUARDIA + sub-filas
#       Otras admins (individuales, ordenadas por patrimonio) | TOTAL FONDOS
#
#     Columnas adicionales:
#       Var Dia (abs + %) | Var Mes (abs + %) | Var Año (abs + %) | % Part.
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

# Administradoras objetivo — coincidencia parcial, case-insensitive
ADMIN_OBJETIVO = ["FIDEVAL", "FIDUCIA", "ANEFI", "GENESIS", "VANGUARDIA"]

# Palabras clave para detectar columnas automaticamente
KW_PATRIMONIO = ["patrimonio"]
KW_PARTICIPES = ["participe", "partícipe"]
# Palabras a EXCLUIR en la columna de participes (queremos el total,
# no "nuevos" ni "retirados")
KW_PARTICIPES_EXCLUIR = ["nuevo", "retirad", "retiro"]

# Orden de plazos para sub-filas
ORDEN_PLAZOS = ["Corto Plazo", "Mediano Plazo", "Largo Plazo"]

# Encabezado institucional Fideval
ENCABEZADO_FILAS = 4   # filas 0-3: logo + título + subtítulo + separador
LOGO_FILENAME = "logo_fideval.png"

# ---------------------------------------------------------------------------
# CLASIFICACION DE FONDOS POR PLAZO
# ---------------------------------------------------------------------------
# Estructura:  ADMIN -> PLAZO -> { keywords: [...], detalle: "..." }
# El matching es substring case-insensitive sobre el nombre/denominacion
# del fondo en el catalogo fondos_vigentes.csv.
#
# Fuentes de investigacion:
#   FIDEVAL    — proporcionado por el usuario
#   FIDUCIA    — fiducia.com.ec, El Telegrafo, kchcomunicacion.com
#   ANEFI      — anefi.com.ec, LinkedIn ANEFI, Global Ratings PDFs
#   GENESIS    — administradoradefondos.com, Global Ratings PDFs
#   VANGUARDIA — fondosvanguardia.com, Global Ratings PDFs
# ---------------------------------------------------------------------------

CLASIFICACION_FONDOS = {
    "FIDEVAL": {
        "Corto Plazo": {
            "keywords": ["FLEXIBLE", "FIXED"],
            "detalle": "Flexible, Fixed 90",
        },
        "Mediano Plazo": {
            "keywords": ["IDEAL"],
            "detalle": "Ideal",
        },
        "Largo Plazo": {
            "keywords": ["FUTURO", "ALIADO", "VIVO", "OBJETIVO", "PROSPERA"],
            "detalle": "Futuro, Aliado, Vivo, Objetivo, Prospera",
        },
    },
    "FIDUCIA": {
        "Corto Plazo": {
            "keywords": [
                "CASH", "REPO", "OPORTUNIDAD", "PRESTIGE", "RENTA",
            ],
            "detalle": "Cash, Repo, Oportunidad, Prestige, Renta",
        },
        "Mediano Plazo": {
            "keywords": ["PRODUCTIVO"],
            "detalle": "Productivo",
        },
        "Largo Plazo": {
            "keywords": [
                "ACUMULACION", "ACUMULACIÓN", "MI RETIRO", "COTIZADO",
            ],
            "detalle": "Acumulación, Mi Retiro, Cotizado",
        },
    },
    "ANEFI": {
        "Corto Plazo": {
            "keywords": [
                "CORTO PLAZO", "CP-1", "CP1", "SEGURO",
                "OPTIMO", "ÓPTIMO",
            ],
            "detalle": "CP-1, Seguro, Óptimo",
        },
        "Mediano Plazo": {
            "keywords": ["META"],
            "detalle": "Meta",
        },
        "Largo Plazo": {
            "keywords": ["SEMILLA"],
            "detalle": "Semilla",
        },
    },
    "GENESIS": {
        "Corto Plazo": {
            "keywords": ["MASTER"],
            "detalle": "Master",
        },
        "Mediano Plazo": {
            "keywords": [
                "ESTRATEGICO", "ESTRATÉGICO", "SUPERIOR", "EFICAZ",
            ],
            "detalle": "Estratégico, Superior, Eficaz",
        },
        "Largo Plazo": {
            "keywords": ["RENTAPLUS", "RENTA PLUS", "HORIZONTE"],
            "detalle": "Rentaplus, Horizonte",
        },
    },
    "VANGUARDIA": {
        "Corto Plazo": {
            "keywords": ["VANGUARDIA 4"],
            "detalle": "Vanguardia 4",
        },
        "Mediano Plazo": {
            "keywords": ["VANGUARDIA 90"],
            "detalle": "Vanguardia 90",
        },
        "Largo Plazo": {
            "keywords": ["PREVISION", "PREVISIÓN"],
            "detalle": "Previsión, Previsión Más",
        },
    },
}

# Posibles nombres de columna para denominacion del fondo en el catalogo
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
    """Clasificar administradora: una de las 5 objetivo o su nombre real.

    Usa verificación de límite de palabra para evitar que 'FIDUCIA'
    coincida con 'FIDUCIARIA' (falso positivo por substring).
    """
    nombre_upper = str(nombre_admin).upper().strip()
    for admin in ADMIN_OBJETIVO:
        admin_up = admin.upper()
        idx = nombre_upper.find(admin_up)
        if idx != -1:
            # Verificar que NO es parte de una palabra más larga
            end_pos = idx + len(admin_up)
            if end_pos >= len(nombre_upper) or not nombre_upper[end_pos].isalpha():
                return admin_up
    # Devolver nombre CORTO limpio para mantener cada admin separada
    nombre_corto = _limpiar_nombre_admin(nombre_upper)
    return nombre_corto if nombre_corto and nombre_corto != "NAN" else "SIN INFO"


def _limpiar_nombre_admin(nombre_upper: str) -> str:
    """Extraer nombre corto de administradora quitando sufijos genéricos.

    Ejemplo:
      'ZION ADMINISTRADORA DE FONDOS Y FIDEICOMISOS S.A.' -> 'ZION'
      'ADMINISTRADORA DE FONDOS ADMUNIFONDOS S.A. (...)' -> 'ADMUNIFONDOS'
      'FIDUCIARIA ATLÁNTIDA FIDUTLAN ADMIN...' -> 'FIDUTLAN'
    """
    # Mapeo manual para nombres difíciles de acortar automáticamente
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
    # Revisar mapeo primero
    for patron, corto in MAPEO_NOMBRES.items():
        if patron in nombre_upper:
            return corto
    # Limpieza genérica: quitar " ADMINISTRADORA DE FONDOS..." y " S.A."
    nombre = nombre_upper
    # Quitar desde "ADMINISTRADORA DE FONDOS" en adelante
    nombre = re.split(r"\s+ADMINISTRADORA\s+DE\s+FONDOS", nombre)[0]
    # Quitar sufijos legales
    nombre = re.sub(r"\s+S\.?\s*A\.?\s*$", "", nombre)
    nombre = nombre.strip()
    return nombre if nombre else nombre_upper


def clasificar_plazo(nombre_fondo: str, grupo_admin: str) -> str:
    """Clasificar un fondo en Corto/Mediano/Largo Plazo segun su nombre.

    Usa el diccionario CLASIFICACION_FONDOS para buscar keywords
    en el nombre del fondo. Si no encuentra match, retorna 'Otros'.
    """
    if grupo_admin not in CLASIFICACION_FONDOS:
        return "Otros"

    nombre_upper = str(nombre_fondo).upper().strip()
    if not nombre_upper or nombre_upper == "NAN":
        return "Otros"

    clasificacion = CLASIFICACION_FONDOS[grupo_admin]
    for plazo in ORDEN_PLAZOS:
        if plazo in clasificacion:
            for kw in clasificacion[plazo]["keywords"]:
                if kw.upper() in nombre_upper:
                    return plazo

    return "Otros"


def fecha_mas_cercana_antes(fechas, objetivo):
    """Encontrar la fecha disponible mas cercana <= objetivo.

    Util para encontrar el ultimo dia habil del mes/ano anterior,
    ya que el ultimo dia calendario puede caer en fin de semana
    y no tener datos reportados.
    """
    candidatas = [f for f in fechas if f <= objetivo]
    return max(candidatas) if candidatas else None


def determinar_fechas_referencia(fechas_sorted):
    """Determinar fechas de referencia para variaciones.

    - fecha_ref: penultima fecha (la ultima puede estar incompleta
      porque no todos los fondos han reportado)
    - fecha_prev: la fecha anterior a fecha_ref (variacion diaria)
    - fecha_mes_ant: ultimo dia disponible del mes anterior
    - fecha_anio_ant: ultimo dia disponible de diciembre del ano anterior

    Returns:
        tuple: (fecha_ref, fecha_prev, fecha_mes_ant, fecha_anio_ant)
    """
    if len(fechas_sorted) < 2:
        fr = fechas_sorted[-1] if fechas_sorted else None
        return fr, None, None, None

    # Penultima fecha como referencia
    fecha_ref = fechas_sorted[-2]

    # Fecha anterior para variacion diaria
    fecha_prev = fechas_sorted[-3] if len(fechas_sorted) >= 3 else None

    # Fin de mes anterior a fecha_ref
    yr, mn = fecha_ref.year, fecha_ref.month
    if mn == 1:
        target_mes = pd.Timestamp(yr - 1, 12, 31)
    else:
        ultimo_dia = calendar.monthrange(yr, mn - 1)[1]
        target_mes = pd.Timestamp(yr, mn - 1, ultimo_dia)
    fecha_mes_ant = fecha_mas_cercana_antes(fechas_sorted, target_mes)

    # Fin de ano anterior (31/12)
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

    # Filtrar filas de titulo/encabezado repetidos (no parsean como fecha)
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

    # Preferir la que tenga "total", "neto" o "num" (es el agregado)
    for pref in ["total", "neto", "num"]:
        for c in candidatas:
            if pref in c.lower():
                return c

    return candidatas[0]


def limpiar_nombre_hoja(nombre: str) -> str:
    """Limpiar nombre para hoja Excel (max 31 chars, sin caracteres invalidos)."""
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
      Fila 2: [LOGO]  Informe — {titulo_hoja} | Fecha: DD/MM/YYYY | Fuente: SCVS
      Fila 3: ───── separador ─────

    Args:
        workbook: xlsxwriter Workbook
        ws: xlsxwriter Worksheet
        total_cols: numero total de columnas de datos (sin contar col 0)
        fecha_ref_str: fecha de referencia formateada
        titulo_hoja: nombre descriptivo de la hoja (ej: "Patrimonio Total")
        logo_path: ruta al PNG del logo (opcional)
    """
    azul_fideval = "#1F3864"
    last_col = total_cols  # ultima columna (0-indexed)

    # --- Formatos ---
    fmt_empresa = workbook.add_format({
        "bold": True, "font_size": 16, "font_color": azul_fideval,
        "valign": "vcenter", "align": "left",
    })
    fmt_subtitulo = workbook.add_format({
        "font_size": 11, "font_color": azul_fideval,
        "valign": "vcenter", "align": "left", "italic": True,
    })
    fmt_info = workbook.add_format({
        "font_size": 10, "font_color": "#404040",
        "valign": "vcenter", "align": "left",
    })
    fmt_separador = workbook.add_format({
        "bottom": 2, "bottom_color": azul_fideval,
    })

    # --- Alturas de fila ---
    ws.set_row(0, 30)   # FIDEVAL S.A.
    ws.set_row(1, 20)   # Subtitulo
    ws.set_row(2, 18)   # Info informe
    ws.set_row(3, 6)    # Separador (linea delgada)

    # --- Logo ---
    if logo_path and logo_path.exists():
        ws.insert_image(0, 0, str(logo_path), {
            "x_scale": 0.28,
            "y_scale": 0.28,
            "x_offset": 5,
            "y_offset": 2,
            "object_position": 1,
        })
        log.info(f"  Logo insertado: {logo_path.name}")
    else:
        # Sin logo: escribir texto en A1
        ws.write(0, 0, "", fmt_empresa)
        if logo_path:
            log.warning(
                f"  Logo no encontrado: {logo_path} — "
                f"encabezado sin logo"
            )

    # --- Textos (columnas B en adelante) ---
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
        # Pocas columnas: escribir sin merge
        ws.write(0, 1, "FIDEVAL S.A.", fmt_empresa)
        ws.write(1, 1, "Administradora de Fondos y Fideicomisos", fmt_subtitulo)
        ws.write(
            2, 1,
            f"Informe — {titulo_hoja} | {fecha_ref_str} | SCVS",
            fmt_info,
        )

    # --- Separador (fila 3) ---
    for c in range(last_col + 1):
        ws.write(3, c, "", fmt_separador)


def formatear_hoja_admin(writer, nombre_hoja: str,
                         df_final: pd.DataFrame, es_patrimonio: bool,
                         row_types: list, n_fechas: int,
                         extra_headers: list,
                         parent_admin_idx_map: dict,
                         header_offset: int = 0) -> None:
    """Formato visual completo: fechas + variaciones + MS%.

    Args:
        writer: ExcelWriter
        nombre_hoja: nombre de la hoja
        df_final: DataFrame con fechas + columnas extra
        es_patrimonio: True para formato decimal, False para entero
        row_types: lista de tipos ("admin", "plazo", "top5", "otras", "total")
        n_fechas: cantidad de columnas de fecha (las primeras n_fechas cols)
        extra_headers: nombres de las columnas extra (variaciones + MS%)
        parent_admin_idx_map: dict {idx_subfila: idx_admin_padre}
    """
    workbook = writer.book
    ws = writer.sheets[nombre_hoja]

    n_filas = df_final.shape[0]
    num_fmt_data = "#,##0.00" if es_patrimonio else "#,##0"

    # === FORMATOS DE ENCABEZADO ===
    fmt_header = workbook.add_format({
        "bold": True, "font_color": "#FFFFFF", "bg_color": "#1F3864",
        "border": 1, "text_wrap": True, "align": "center",
        "valign": "vcenter", "font_size": 10,
    })
    fmt_header_var = workbook.add_format({
        "bold": True, "font_color": "#FFFFFF", "bg_color": "#2E75B6",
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
    fmt_plazo_lbl = workbook.add_format({
        "italic": True, "bg_color": "#F2F2F2", "border": 1,
        "valign": "vcenter", "font_size": 9, "indent": 1,
        "font_color": "#404040",
    })
    fmt_top5_lbl = workbook.add_format({
        "bold": True, "bg_color": "#2E75B6", "font_color": "#FFFFFF",
        "border": 2, "valign": "vcenter", "font_size": 11,
    })
    fmt_otras_lbl = workbook.add_format({
        "bold": True, "bg_color": "#9DC3E6", "font_color": "#1F3864",
        "border": 1, "valign": "vcenter", "font_size": 10,
    })
    fmt_total_lbl = workbook.add_format({
        "bold": True, "bg_color": "#1F3864", "font_color": "#FFFFFF",
        "border": 2, "valign": "vcenter", "font_size": 11,
    })

    # === FORMATOS DE DATOS (columnas de fecha) ===
    fmt_admin_num = workbook.add_format({
        "num_format": num_fmt_data, "border": 1, "align": "center",
        "valign": "vcenter", "font_size": 9,
    })
    fmt_plazo_num = workbook.add_format({
        "num_format": num_fmt_data, "border": 1, "align": "center",
        "valign": "vcenter", "font_size": 8, "bg_color": "#FAFAFA",
        "font_color": "#505050",
    })
    fmt_top5_num = workbook.add_format({
        "num_format": num_fmt_data, "border": 2, "align": "center",
        "valign": "vcenter", "font_size": 10, "bold": True,
        "bg_color": "#D6E4F0",
    })
    fmt_otras_num = workbook.add_format({
        "num_format": num_fmt_data, "border": 1, "align": "center",
        "valign": "vcenter", "font_size": 9, "bg_color": "#DEEBF7",
    })
    fmt_total_num = workbook.add_format({
        "num_format": num_fmt_data, "border": 2, "align": "center",
        "valign": "vcenter", "font_size": 10, "bold": True,
        "bg_color": "#2E75B6", "font_color": "#FFFFFF",
    })

    # === FORMATOS DE VARIACION (verde positivo / rojo negativo + flechas) ===
    def _make_var_fmt(bg, font_c, bold=False, pct=False):
        # Formato con flechas: ▲ para positivo, ▼ para negativo, — para cero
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

    # Normal (abs)
    fmt_var_pos = _make_var_fmt("#E2EFDA", "#375623")
    fmt_var_neg = _make_var_fmt("#FCE4EC", "#C62828")
    fmt_var_neu = _make_var_fmt("#F5F5F5", "#9E9E9E")
    # Bold abs (para TOP5 / TOTAL)
    fmt_var_pos_b = _make_var_fmt("#C6E0B4", "#375623", bold=True)
    fmt_var_neg_b = _make_var_fmt("#F8BBD0", "#C62828", bold=True)
    fmt_var_neu_b = _make_var_fmt("#EEEEEE", "#757575", bold=True)
    # Porcentual normal
    fmt_var_pos_p = _make_var_fmt("#E2EFDA", "#375623", pct=True)
    fmt_var_neg_p = _make_var_fmt("#FCE4EC", "#C62828", pct=True)
    fmt_var_neu_p = _make_var_fmt("#F5F5F5", "#9E9E9E", pct=True)
    # Porcentual bold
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
        "bg_color": "#A9D18E", "font_color": "#1F3864",
    })
    fmt_ms_plazo = workbook.add_format({
        "num_format": "0.00%", "border": 1, "align": "center",
        "valign": "vcenter", "font_size": 8, "italic": True,
        "bg_color": "#F0F7ED", "font_color": "#548235",
    })

    # === HELPERS ===
    def _get_label_fmt(tipo):
        if tipo == "top5":
            return fmt_top5_lbl
        elif tipo == "otras":
            return fmt_otras_lbl
        elif tipo == "total":
            return fmt_total_lbl
        elif tipo == "plazo":
            return fmt_plazo_lbl
        else:
            return fmt_admin_lbl

    def _get_data_fmt(tipo):
        if tipo == "top5":
            return fmt_top5_num
        elif tipo == "otras":
            return fmt_otras_num
        elif tipo == "total":
            return fmt_total_num
        elif tipo == "plazo":
            return fmt_plazo_num
        else:
            return fmt_admin_num

    def _is_bold_row(tipo):
        return tipo in ("top5", "total")

    def _write_var_cell(row_xl, col_xl, val, bold, is_pct):
        """Escribir celda de variacion con formato verde/rojo."""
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

    # === ESCRIBIR ENCABEZADOS (fila header_offset) ===
    hdr_row = header_offset
    ws.write(hdr_row, 0, "Administradora", fmt_header)

    # Columnas de fecha
    for j in range(n_fechas):
        col_val = df_final.columns[j]
        col_str = (
            col_val.strftime("%d/%m/%Y")
            if hasattr(col_val, "strftime") else str(col_val)
        )
        ws.write(hdr_row, j + 1, col_str, fmt_header)

    # Columnas extra (variaciones + MS%)
    for k, hdr in enumerate(extra_headers):
        col_xl = n_fechas + k + 1
        is_ms = (k == len(extra_headers) - 1)  # ultima col es MS%
        ws.write(hdr_row, col_xl, hdr, fmt_header_ms if is_ms else fmt_header_var)

    # === ESCRIBIR DATOS ===
    for i in range(n_filas):
        nombre = str(df_final.index[i])
        tipo = row_types[i] if i < len(row_types) else "admin"
        bold = _is_bold_row(tipo)
        row_xl = i + 1 + header_offset

        # Columna 0: etiqueta
        ws.write(row_xl, 0, nombre, _get_label_fmt(tipo))

        # Columnas de FECHA (1..n_fechas)
        data_fmt = _get_data_fmt(tipo)
        for j in range(n_fechas):
            val = df_final.iloc[i, j]
            if pd.isna(val):
                ws.write(row_xl, j + 1, "", data_fmt)
            else:
                ws.write_number(row_xl, j + 1, val, data_fmt)

        # Columnas EXTRA (variaciones + MS%)
        for k in range(len(extra_headers)):
            col_df_idx = n_fechas + k
            col_xl = n_fechas + k + 1
            val = df_final.iloc[i, col_df_idx]
            is_last = (k == len(extra_headers) - 1)

            if is_last:
                # === Columna MS% ===
                if tipo == "plazo":
                    mf = fmt_ms_plazo
                elif tipo in ("top5", "total"):
                    mf = fmt_ms_bold
                else:
                    mf = fmt_ms
                if pd.isna(val):
                    ws.write(row_xl, col_xl, "", mf)
                else:
                    ws.write_number(row_xl, col_xl, val, mf)
            else:
                # === Columna de variacion ===
                # Patron: abs, %, abs, %, abs, % (pares)
                is_pct = (k % 2 == 1)
                _write_var_cell(row_xl, col_xl, val, bold, is_pct)

    # === ANCHOS DE COLUMNA Y PANELES ===
    ws.set_column(0, 0, 50)             # Administradora
    ws.set_column(1, n_fechas, 14)      # Fechas
    for k in range(len(extra_headers)):
        is_last = (k == len(extra_headers) - 1)
        ws.set_column(
            n_fechas + k + 1, n_fechas + k + 1,
            12 if is_last else 15,
        )
    ws.freeze_panes(header_offset + 1, 1)
    ws.set_row(header_offset, 42)


# ---------------------------------------------------------------------------
# FUNCION PRINCIPAL
# ---------------------------------------------------------------------------

def generar_reporte_visual() -> str | None:
    """Generar reporte por administradora + plazo + variaciones + MS%."""
    log.info("=" * 70)
    log.info("REPORTE VISUAL — Administradora + Plazo + Variaciones + MS%")
    log.info(f"Administradoras objetivo: {ADMIN_OBJETIVO}")
    log.info("=" * 70)

    # --- Buscar consolidado ---
    consolidado_path = encontrar_consolidado(OUTPUT_DIR)
    if consolidado_path is None:
        log.error(
            f"No se encontro CONSOLIDADO_resumen_diario_*.xlsx en {OUTPUT_DIR}"
        )
        return None
    log.info(f"Consolidado: {consolidado_path.name}")

    # --- Cargar catalogo ---
    catalogo = cargar_catalogo(OUTPUT_DIR)
    col_nombre_fondo = None
    if catalogo is not None:
        col_nombre_fondo = encontrar_col_nombre_fondo(catalogo)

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
        col_pat = buscar_columna_metrica(
            list(df.columns), KW_PATRIMONIO
        )
        if col_pat:
            log.info(f"  Columna patrimonio: '{col_pat}'")
        else:
            log.warning(f"  No se encontro columna de patrimonio en '{hoja}'")

        # Detectar columna de PARTICIPES (total, no nuevos/retirados)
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

        # Cruzar con catalogo para obtener administradora Y nombre del fondo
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

        # Clasificar en grupo (FIDEVAL / FIDUCIA / … / OTRAS)
        df["GRUPO_ADMIN"] = df["ADMIN_ORIG"].apply(clasificar_administradora)

        # Clasificar plazo (Corto / Mediano / Largo / Otros)
        df["PLAZO"] = df.apply(
            lambda row: clasificar_plazo(
                row.get("NOMBRE_FONDO", ""), row["GRUPO_ADMIN"]
            ),
            axis=1,
        )

        # Estadisticas de clasificacion
        fondos_unicos = df["RUC"].nunique()
        distribucion = (
            df.drop_duplicates("RUC")["GRUPO_ADMIN"]
            .value_counts().to_dict()
        )
        log.info(f"  Fondos unicos: {fondos_unicos}")
        log.info(f"  Distribucion por grupo: {distribucion}")

        for admin in ADMIN_OBJETIVO:
            fondos_admin = df[df["GRUPO_ADMIN"] == admin].drop_duplicates("RUC")
            if len(fondos_admin) > 0:
                dist_plazo = fondos_admin["PLAZO"].value_counts().to_dict()
                log.info(f"    {admin} plazos: {dist_plazo}")
                for _, fondo in fondos_admin.iterrows():
                    log.info(
                        f"      {fondo['NOMBRE_FONDO'][:50]:50s} "
                        f"-> {fondo['PLAZO']}"
                    )

        # Construir DataFrame estandarizado
        resultado = pd.DataFrame()
        resultado["FECHA"] = df[col_fecha]
        resultado["GRUPO_ADMIN"] = df["GRUPO_ADMIN"]
        resultado["RUC"] = df["RUC"]
        resultado["PLAZO"] = df["PLAZO"]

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
        f"  Distribucion fondos por grupo: "
        f"{df_all.drop_duplicates('RUC')['GRUPO_ADMIN'].value_counts().to_dict()}"
    )
    log.info(f"{'=' * 50}")

    # --- Definir metricas a generar ---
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

            # == PIVOT POR ADMINISTRADORA + PLAZO (sub-filas) ==
            agrupado_plazo = (
                df_all
                .dropna(subset=[col_metrica])
                .groupby(["GRUPO_ADMIN", "PLAZO", "FECHA"])[col_metrica]
                .sum()
                .reset_index()
            )
            pivot_plazo = agrupado_plazo.pivot_table(
                values=col_metrica,
                index=["GRUPO_ADMIN", "PLAZO"],
                columns="FECHA",
                aggfunc="sum",
            )
            if not pivot_plazo.empty:
                pivot_plazo = pivot_plazo.sort_index(axis=1)

            # Asegurar mismas columnas (fechas) en ambos pivots
            todas_fechas = pivot_admin.columns.tolist()
            if not pivot_plazo.empty:
                pivot_plazo = pivot_plazo.reindex(columns=todas_fechas)

            # --- Fechas de referencia para variaciones ---
            fechas_sorted = sorted(todas_fechas)
            fecha_ref, fecha_prev, fecha_mes_ant, fecha_anio_ant = \
                determinar_fechas_referencia(fechas_sorted)

            # --- Construir filas de la tabla ---
            orden_objetivo = [a.upper() for a in ADMIN_OBJETIVO]
            filas_encontradas = [
                a for a in orden_objetivo if a in pivot_admin.index
            ]
            filas_no_encontradas = [
                a for a in orden_objetivo if a not in pivot_admin.index
            ]

            if filas_no_encontradas:
                log.warning(
                    f"  Administradoras no encontradas: "
                    f"{filas_no_encontradas}"
                )

            rows_list = []
            row_names = []
            row_types = []
            parent_admin_idx_map = {}  # idx subfila -> idx admin padre

            for admin in filas_encontradas:
                # Fila principal de la administradora (TOTAL)
                admin_row_idx = len(rows_list)
                rows_list.append(pivot_admin.loc[admin].values)
                row_names.append(admin)
                row_types.append("admin")

                # Sub-filas por plazo
                clasificacion = CLASIFICACION_FONDOS.get(admin, {})
                for plazo in ORDEN_PLAZOS:
                    if (
                        not pivot_plazo.empty
                        and (admin, plazo) in pivot_plazo.index
                    ):
                        parent_admin_idx_map[len(rows_list)] = admin_row_idx
                        rows_list.append(
                            pivot_plazo.loc[(admin, plazo)].values
                        )
                        detalle = clasificacion.get(
                            plazo, {}
                        ).get("detalle", "")
                        if detalle:
                            label = f"  {plazo} ({detalle})"
                        else:
                            label = f"  {plazo}"
                        row_names.append(label)
                        row_types.append("plazo")

                # Sub-fila "Otros fondos" (fondos no clasificados)
                if (
                    not pivot_plazo.empty
                    and (admin, "Otros") in pivot_plazo.index
                ):
                    parent_admin_idx_map[len(rows_list)] = admin_row_idx
                    rows_list.append(
                        pivot_plazo.loc[(admin, "Otros")].values
                    )
                    row_names.append("  Otros fondos")
                    row_types.append("plazo")

            # ---------------------------------------------------------
            # OTRAS ADMINISTRADORAS (no-objetivo) — listadas individual
            # ---------------------------------------------------------
            otras_admins_all = [
                a for a in pivot_admin.index if a not in orden_objetivo
            ]

            if otras_admins_all:
                # Ordenar por patrimonio/participes de la ULTIMA fecha
                # disponible (descendente)
                ultima_fecha = todas_fechas[-1] if todas_fechas else None
                if ultima_fecha is not None:
                    otras_sorted = (
                        pivot_admin.loc[otras_admins_all, ultima_fecha]
                        .sort_values(ascending=False)
                        .index.tolist()
                    )
                else:
                    otras_sorted = otras_admins_all

                log.info(
                    f"  Otras administradoras ({len(otras_sorted)}): "
                    f"{otras_sorted}"
                )

                # Cada administradora no-objetivo como fila individual
                for otra_admin in otras_sorted:
                    rows_list.append(
                        pivot_admin.loc[otra_admin].values
                    )
                    row_names.append(otra_admin)
                    row_types.append("otras")
            else:
                log.info("  No hay administradoras fuera del objetivo")

            # TOTAL FONDOS (suma de TODOS)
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

            # ============================================================
            # COLUMNAS EXTRA: VARIACIONES + MARKET SHARE
            # ============================================================
            extra_headers = []

            def _add_variation(fr, fp, label_short):
                """Agregar variacion absoluta + porcentual al df_final."""
                if fr is None or fp is None:
                    return
                if fr not in df_final.columns or fp not in df_final.columns:
                    return

                ref_vals = df_final[fr].copy()
                prev_vals = df_final[fp].copy()

                # Variacion absoluta
                var_abs = ref_vals - prev_vals
                hdr_abs = (
                    f"Var {label_short}\n"
                    f"({fr.strftime('%d/%m')} vs "
                    f"{fp.strftime('%d/%m')})"
                )
                df_final[hdr_abs] = var_abs
                extra_headers.append(hdr_abs)

                # Variacion porcentual
                prev_safe = prev_vals.replace(0, np.nan)
                var_pct = (ref_vals - prev_vals) / prev_safe.abs()
                hdr_pct = f"Var {label_short} %"
                df_final[hdr_pct] = var_pct
                extra_headers.append(hdr_pct)

            _add_variation(fecha_ref, fecha_prev, "Día")
            _add_variation(fecha_ref, fecha_mes_ant, "Mes")
            _add_variation(fecha_ref, fecha_anio_ant, "Año")

            # --- Columna MS% / Concentracion ---
            ms_header = (
                f"% Part.\n({fecha_ref.strftime('%d/%m/%Y')})"
                if fecha_ref else "% Part."
            )

            # Encontrar el indice de la fila TOTAL FONDOS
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
                    # TOTAL FONDOS = 100%
                    ms_values.append(1.0)
                elif tipo == "plazo":
                    # Concentracion: plazo / total admin padre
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
                    # Market share: admin (o top5/otras) / total mercado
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
            log.info(f"  Filas: {list(df_final.index)}")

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

            # Formato visual completo (con offset por encabezado)
            formatear_hoja_admin(
                writer, nombre_hoja_limpio, df_final, es_patrimonio,
                row_types, n_fechas, extra_headers, parent_admin_idx_map,
                header_offset=ENCABEZADO_FILAS,
            )

            # Encabezado institucional Fideval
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

        # --- Hoja INFO ---
        if hojas_creadas > 0:
            fondos_clasificados = df_all[
                df_all["PLAZO"].isin(ORDEN_PLAZOS)
            ]["RUC"].nunique()
            fondos_no_clasificados = df_all[
                ~df_all["PLAZO"].isin(ORDEN_PLAZOS)
                & df_all["GRUPO_ADMIN"].isin(
                    [a.upper() for a in ADMIN_OBJETIVO]
                )
            ]["RUC"].nunique()

            info_data = {
                "Parametro": [
                    "Fecha de generacion",
                    "Archivo consolidado",
                    "Catalogo de fondos",
                    "Columna nombre fondo",
                    "Total fondos en datos",
                    "Total fechas en datos",
                    "Administradoras objetivo",
                    "Fondos clasificados por plazo",
                    "Fondos sin clasificar (en objetivo)",
                    "Fecha referencia variaciones",
                    "Hojas generadas",
                ],
                "Valor": [
                    datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    consolidado_path.name,
                    "Si" if catalogo is not None else "No disponible",
                    (
                        col_nombre_fondo
                        if col_nombre_fondo
                        else "No encontrada"
                    ),
                    total_fondos,
                    total_fechas,
                    ", ".join(ADMIN_OBJETIVO),
                    fondos_clasificados,
                    fondos_no_clasificados,
                    (
                        fecha_ref.strftime("%d/%m/%Y")
                        if fecha_ref else "N/D"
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
                "REPORTE VISUAL — Administradora + Plazo + Variaciones + MS%",
                fmt_titulo,
            )
            ws_info.set_column(0, 0, 40)
            ws_info.set_column(1, 1, 60)

            # --- Tabla de clasificacion de fondos por plazo ---
            row_start = len(info_data["Parametro"]) + 4
            fmt_seccion = writer.book.add_format({
                "bold": True, "font_size": 12, "font_color": "#1F4E79",
                "bottom": 2, "bottom_color": "#1F4E79",
            })
            ws_info.write(
                row_start, 0,
                "Clasificación de fondos por plazo", fmt_seccion,
            )
            ws_info.write(row_start, 1, "", fmt_seccion)

            fmt_admin_info = writer.book.add_format({
                "bold": True, "bg_color": "#D6E4F0", "border": 1,
            })
            fmt_plazo_info = writer.book.add_format({
                "italic": True, "border": 1,
            })
            fmt_fondos_info = writer.book.add_format({
                "border": 1, "text_wrap": True,
            })

            row_curr = row_start + 1
            for admin in ADMIN_OBJETIVO:
                if admin in CLASIFICACION_FONDOS:
                    ws_info.write(row_curr, 0, admin, fmt_admin_info)
                    ws_info.write(row_curr, 1, "", fmt_admin_info)
                    row_curr += 1
                    for plazo in ORDEN_PLAZOS:
                        if plazo in CLASIFICACION_FONDOS[admin]:
                            detalle = (
                                CLASIFICACION_FONDOS[admin][plazo]["detalle"]
                            )
                            ws_info.write(
                                row_curr, 0, f"  {plazo}", fmt_plazo_info
                            )
                            ws_info.write(
                                row_curr, 1, detalle, fmt_fondos_info
                            )
                            row_curr += 1

            # --- Notas sobre columnas nuevas ---
            row_curr += 2
            fmt_nota_titulo = writer.book.add_format({
                "bold": True, "font_size": 12, "font_color": "#1F4E79",
                "bottom": 2, "bottom_color": "#1F4E79",
            })
            ws_info.write(
                row_curr, 0, "Notas sobre columnas", fmt_nota_titulo,
            )
            ws_info.write(row_curr, 1, "", fmt_nota_titulo)
            row_curr += 1

            notas = [
                (
                    "Var Día / Var Día %",
                    "Variación diaria: penúltima fecha vs la anterior. "
                    "Se usa la penúltima porque la última fecha puede "
                    "estar incompleta (no todos los fondos reportaron).",
                ),
                (
                    "Var Mes / Var Mes %",
                    "Variación mensual: fecha referencia vs último día "
                    "hábil disponible del mes anterior.",
                ),
                (
                    "Var Año / Var Año %",
                    "Variación anual: fecha referencia vs último día "
                    "hábil disponible de diciembre del año anterior.",
                ),
                (
                    "% Part. (Administradora)",
                    "Market Share: patrimonio de la administradora / "
                    "total del mercado × 100.",
                ),
                (
                    "% Part. (Sub-fila plazo)",
                    "Concentración: patrimonio del plazo / "
                    "total de la administradora × 100.",
                ),
                (
                    "Otras administradoras",
                    "Las demás administradoras del mercado (no-objetivo), "
                    "listadas individualmente y ordenadas por patrimonio "
                    "descendente.",
                ),
                (
                    "TOTAL FONDOS",
                    "Suma de TODOS los fondos del mercado "
                    "(5 objetivo + otras administradoras).",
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
    log.info(f"Hojas: {hojas_creadas} + INFO")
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
