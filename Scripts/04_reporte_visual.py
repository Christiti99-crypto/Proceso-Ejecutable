#!/usr/bin/env python3
"""04_reporte_visual.py — Reporte Visual de Patrimonio / Partícipes
desagregado por Administradora → Categoría de Plazo → Fondo Individual.

ENTRADA:
  - BDD Final/resumen_diario/CONSOLIDADO_resumen_diario_*.xlsx
  - BDD Final/resumen_diario/fondos_vigentes.csv  (catálogo)
  - BDD Final/resumen_diario/clasificacion_fondos_plazo.csv (opcional)
  - BDD Final/resumen_diario/caracteristicas_fondos.csv (productos)

SALIDA:
  - BDD Final/resumen_diario/REPORTE_VISUAL_resumen_diario_YYYYMMDD_HHMM.xlsx
    * Hoja "Patrimonio Total" — Admin → Categoría → Fondo
    * Hoja "Num Participes"  — ídem
    * Hoja "Resumen Ejecutivo" — KPI + Market Share + Composición + Variación
    * Hoja "INFO"
"""

from __future__ import annotations

import logging
import sys
from datetime import datetime
from pathlib import Path

import numpy as np
import pandas as pd

# ===========================================================================
# CONFIGURACIÓN
# ===========================================================================

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger("reporte_visual")

BASE_DIR = Path(__file__).resolve().parent
OUTPUT_DIR = BASE_DIR / "BDD Final" / "resumen_diario"
LOGO_FILENAME = "logo_fideval.png"

ADMIN_PRINCIPAL = "FIDEVAL"

HOJAS_EXCLUIR = {
    "PORTADA", "INFO", "RESUMEN", "METADATA", "CONFIG", "NOTAS",
    "TEMPLATE", "INSTRUCCIONES",
}

# --- Categorías de plazo estandarizadas (orden fijo) ---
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

# Mapeo de código corto → etiqueta de categoría
MAPEO_CODIGO_CATEGORIA = {
    "<30_DIAS":        "Menos de 30 días",
    "30_90":           "30 a 90 días",
    "90_180":          "90 a 180 días",
    "180_361":         "180 a 361 días",
    ">361_DIAS":       "Más de 361 días",
    "FONDO_COTIZADO":  "Fondo Cotizado",
    "FONDO_COLECTIVO": "Fondo Colectivo",
    "REVISAR":         CATEGORIA_SIN_CLASIFICAR,
}

CLASIFICACION_CSV = "clasificacion_fondos_plazo.csv"
CARACTERISTICAS_CSV = "caracteristicas_fondos.csv"

# Administradoras conocidas (para normalización)
ADMIN_CONOCIDAS = [
    "FIDEVAL", "FIDUCIA", "AFP GENESIS", "GENESIS", "AFPV",
    "CAPITALIUM", "SMARTFONDOS", "PLUSFONDOS", "MAXIMIZA",
    "MAXFONDOS", "ANEFI", "VANGUARDIA", "VANGUARDFONDOS",
    "ADMUNIFONDOS", "GENERATRUST", "HOPE", "FIDUHOPE",
    "FIDUTLAN", "ATLÁNTIDA", "ATLANTIDA", "ZION", "FUTURA",
    "FINNOVARE",
]

# Keywords para detectar métricas
KW_PATRIMONIO = ["patrimonio", "valor_total", "total_patrimonio", "monto"]
KW_PARTICIPES = ["participe", "partícipe", "aportante", "num_participes",
                  "numero_participes"]
KW_PARTICIPES_EXCLUIR = ["vari", "diferencia", "%", "pct"]

# Encabezado institucional (filas reservadas arriba)
ENCABEZADO_FILAS = 4

# Branding
AZUL_FIDEVAL = "#1F3864"
AZUL_MEDIO = "#2E75B6"


# ===========================================================================
# FUNCIONES DE CLASIFICACIÓN
# ===========================================================================

def cargar_clasificacion_csv(directorio: Path) -> dict:
    """Cargar mapeo RUC → categoría desde clasificacion_fondos_plazo.csv."""
    ruta = directorio / CLASIFICACION_CSV
    if not ruta.exists():
        log.info(f"  CSV de clasificación no encontrado: {ruta.name}")
        return {}

    try:
        df = pd.read_csv(ruta, dtype=str)
        col_ruc = None
        col_cat = None
        for c in df.columns:
            cl = c.lower().strip()
            if "ruc" in cl:
                col_ruc = c
            if "categ" in cl or "plazo" in cl or "clasif" in cl:
                col_cat = c
        if col_ruc is None or col_cat is None:
            log.warning("  CSV de clasificación sin columnas ruc/categoría")
            return {}

        mapeo = {}
        for _, row in df.iterrows():
            ruc = str(row[col_ruc]).strip()
            cat_raw = str(row[col_cat]).strip()
            cat = MAPEO_CODIGO_CATEGORIA.get(cat_raw, cat_raw)
            if cat in CATEGORIAS_PLAZO:
                mapeo[ruc] = cat
            elif cat_raw.upper() in ("REVISAR", "SIN CLASIFICAR", ""):
                pass  # dejar sin clasificar
            else:
                mapeo[ruc] = cat
        log.info(f"  CSV clasificación: {len(mapeo)} fondos mapeados")
        return mapeo
    except Exception as e:
        log.warning(f"  Error leyendo CSV clasificación: {e}")
        return {}


def cargar_caracteristicas_csv(directorio: Path) -> pd.DataFrame | None:
    """Cargar caracteristicas_fondos.csv completo para nombres y categorías."""
    ruta = directorio / CARACTERISTICAS_CSV
    if not ruta.exists():
        log.info(f"  CSV de características no encontrado: {ruta.name}")
        return None
    try:
        df = pd.read_csv(ruta, dtype=str)
        log.info(f"  CSV características: {len(df)} fondos cargados")
        return df
    except Exception as e:
        log.warning(f"  Error leyendo CSV características: {e}")
        return None


def _dias_a_categoria(dias: int) -> str:
    """Convertir días de permanencia a categoría."""
    if dias < 30:
        return "Menos de 30 días"
    elif dias < 91:
        return "30 a 90 días"
    elif dias < 181:
        return "90 a 180 días"
    elif dias < 362:
        return "180 a 361 días"
    else:
        return "Más de 361 días"


def clasificar_por_dias_auto(nombre_fondo: str) -> str:
    """Intentar clasificar por nombre del fondo (heurístico)."""
    if not nombre_fondo:
        return CATEGORIA_SIN_CLASIFICAR
    nombre = nombre_fondo.upper()

    if "COLECTIVO" in nombre:
        return "Fondo Colectivo"
    if "COTIZADO" in nombre:
        return "Fondo Cotizado"

    # Detectar días en el nombre
    import re
    # Patrón: número seguido de "DÍAS" o "DIA"
    m = re.search(r'(\d+)\s*(?:DÍAS|DIAS|DIA)', nombre)
    if m:
        dias = int(m.group(1))
        return _dias_a_categoria(dias)

    # Patrón: "CORTO PLAZO"
    if "CORTO PLAZO" in nombre or "CP " in nombre:
        return "Menos de 30 días"
    if "LARGO PLAZO" in nombre or "LP " in nombre:
        return "Más de 361 días"
    if "MEDIANO PLAZO" in nombre or "MP " in nombre:
        return "90 a 180 días"

    return CATEGORIA_SIN_CLASIFICAR


def clasificar_fondo(ruc: str, nombre_fondo: str,
                     mapeo_csv: dict) -> str:
    """Clasificar fondo: prioridad CSV → auto-detección."""
    ruc_str = str(ruc).strip()
    if ruc_str in mapeo_csv:
        return mapeo_csv[ruc_str]
    # Strip .0 from RUC
    if ruc_str.endswith(".0"):
        ruc_str = ruc_str[:-2]
    if ruc_str in mapeo_csv:
        return mapeo_csv[ruc_str]
    return clasificar_por_dias_auto(nombre_fondo)


# ===========================================================================
# FUNCIONES AUXILIARES
# ===========================================================================

def encontrar_consolidado(directorio: Path) -> Path | None:
    """Buscar archivo CONSOLIDADO_resumen_diario_*.xlsx más reciente."""
    candidatos = sorted(
        directorio.glob("CONSOLIDADO_resumen_diario_*.xlsx"),
        key=lambda p: p.stat().st_mtime,
        reverse=True,
    )
    return candidatos[0] if candidatos else None


def cargar_catalogo(directorio: Path) -> pd.DataFrame | None:
    """Cargar fondos_vigentes.csv como catálogo."""
    ruta = directorio / "fondos_vigentes.csv"
    if not ruta.exists():
        return None
    df = pd.read_csv(ruta, dtype=str)
    log.info(f"  Catálogo cargado: {len(df)} registros, cols: {list(df.columns)}")
    return df


def encontrar_col_nombre_fondo(catalogo: pd.DataFrame) -> str | None:
    """Encontrar columna con nombre del fondo en el catálogo."""
    for c in catalogo.columns:
        cl = c.lower()
        if "nombre" in cl and "fondo" in cl:
            return c
        if cl in ("nombre_fondo", "fondo", "nombre"):
            return c
    # Fallback: columna con más texto largo
    for c in catalogo.columns:
        if catalogo[c].dtype == object:
            avg_len = catalogo[c].astype(str).str.len().mean()
            if avg_len > 30:
                return c
    return None


def extraer_ruc_de_archivo(nombre_archivo: str) -> str:
    """Extraer RUC del nombre de archivo (ej: '1791298349001_*.xlsx' → '1791298349001')."""
    if not isinstance(nombre_archivo, str):
        return ""
    return nombre_archivo.split("_")[0].strip()


def clasificar_administradora(nombre_admin: str) -> str:
    """Normalizar nombre de administradora a nombre corto."""
    if not isinstance(nombre_admin, str):
        return "OTROS"
    nombre = nombre_admin.upper().strip()
    return _limpiar_nombre_admin(nombre)


def _limpiar_nombre_admin(nombre_upper: str) -> str:
    """Reglas de normalización de nombre de administradora."""
    if "FIDEVAL" in nombre_upper:
        return "FIDEVAL"
    if "FIDUCIA " in nombre_upper and "ATLANT" not in nombre_upper:
        return "FIDUCIA"
    if "GENESIS" in nombre_upper:
        return "AFP GENESIS"
    if "AFPV" in nombre_upper:
        return "AFPV"
    if "CAPITALIUM" in nombre_upper:
        return "CAPITALIUM"
    if "SMARTFONDOS" in nombre_upper:
        return "SMARTFONDOS"
    if "PLUSFONDOS" in nombre_upper:
        return "PLUSFONDOS"
    if "MAXIMIZA" in nombre_upper or "MAXFONDOS" in nombre_upper:
        return "MAXIMIZA"
    if "ANEFI" in nombre_upper:
        return "ANEFI"
    if "VANGUARD" in nombre_upper:
        return "VANGUARDIA"
    if "ADMUNIFONDOS" in nombre_upper:
        return "ADMUNIFONDOS"
    if "GENERATRUST" in nombre_upper:
        return "GENERATRUST"
    if "HOPE" in nombre_upper or "FIDUHOPE" in nombre_upper:
        return "HOPE"
    if "ATLANT" in nombre_upper or "FIDUTLAN" in nombre_upper:
        return "FIDUTLAN"
    if "ZION" in nombre_upper:
        return "ZION"
    if "FUTURA" in nombre_upper:
        return "FUTURA"
    if "FINNOVARE" in nombre_upper:
        return "FINNOVARE"
    return nombre_upper[:30]


def _nombre_corto_fondo(nombre_fondo: str) -> str:
    """Nombre corto del fondo para display en filas de detalle."""
    if not isinstance(nombre_fondo, str) or not nombre_fondo.strip():
        return "(sin nombre)"
    n = nombre_fondo.strip()
    # Quitar prefijo largo "FONDO DE INVERSION ADMINISTRADO"
    for prefijo in [
        "FONDO ADMINISTRADO DE INVERSION",
        "FONDO ADMINISTRADO DE INVERSIÓN",
        "FONDO DE INVERSION ADMINISTRADO",
        "FONDO DE INVERSIÓN ADMINISTRADO",
        "FONDO DE INVERSION COLECTIVO",
        "FONDO DE INVERSIÓN COLECTIVO",
        "FONDO COLECTIVO DE INVERSION",
        "FONDO COLECTIVO DE INVERSIÓN",
        "FONDO DE INVERSION",
        "FONDO DE INVERSIÓN",
    ]:
        if n.upper().startswith(prefijo):
            n = n[len(prefijo):].strip()
            # Quitar comillas simples/dobles al inicio
            if n.startswith("'") or n.startswith('"'):
                n = n[1:]
            if n.endswith("'") or n.endswith('"'):
                n = n[:-1]
            break
    # Capitalizar
    if n.isupper():
        n = n.title()
    return n.strip() if n.strip() else "(sin nombre)"


# ===========================================================================
# FUNCIONES DE FECHAS
# ===========================================================================

def fecha_mas_cercana_antes(fechas, objetivo):
    """Encontrar la fecha más cercana anterior a 'objetivo'."""
    anteriores = [f for f in fechas if f < objetivo]
    return max(anteriores) if anteriores else None


def determinar_fechas_referencia(fechas_sorted):
    """Determinar fechas de referencia para variaciones."""
    if not fechas_sorted:
        return None, None, None, None

    fecha_ref = fechas_sorted[-1]
    fecha_prev = fechas_sorted[-2] if len(fechas_sorted) >= 2 else None

    # Mes anterior: último día del mes anterior
    mes_ref = fecha_ref.month
    anio_ref = fecha_ref.year
    if mes_ref == 1:
        mes_ant, anio_ant_m = 12, anio_ref - 1
    else:
        mes_ant, anio_ant_m = mes_ref - 1, anio_ref

    fechas_mes_ant = [
        f for f in fechas_sorted
        if f.month == mes_ant and f.year == anio_ant_m
    ]
    fecha_mes_ant = max(fechas_mes_ant) if fechas_mes_ant else None

    # Año anterior: último día de diciembre del año anterior
    fechas_dic_ant = [
        f for f in fechas_sorted
        if f.month == 12 and f.year == anio_ref - 1
    ]
    fecha_anio_ant = max(fechas_dic_ant) if fechas_dic_ant else None

    return fecha_ref, fecha_prev, fecha_mes_ant, fecha_anio_ant


# ===========================================================================
# FUNCIONES DE LECTURA DE DATOS
# ===========================================================================

def leer_hoja_consolidado(ruta: Path, nombre_hoja: str) -> pd.DataFrame | None:
    """Leer una hoja del consolidado con detección inteligente de headers."""
    try:
        df_raw = pd.read_excel(ruta, sheet_name=nombre_hoja, header=None,
                               engine="openpyxl")
    except Exception as e:
        log.warning(f"  Error leyendo hoja '{nombre_hoja}': {e}")
        return None

    if df_raw.empty:
        return None

    # Buscar fila de encabezado (primera fila con "fecha" en alguna columna)
    header_row = None
    for i in range(min(20, len(df_raw))):
        for j in range(min(10, df_raw.shape[1])):
            val = str(df_raw.iloc[i, j]).lower().strip()
            if "fecha" in val:
                header_row = i
                break
        if header_row is not None:
            break

    if header_row is None:
        log.warning(f"  No se encontró fila de encabezado en '{nombre_hoja}'")
        return None

    df = pd.read_excel(ruta, sheet_name=nombre_hoja, header=header_row,
                       engine="openpyxl")
    df.columns = [str(c).strip() for c in df.columns]

    # Eliminar filas vacías
    df = df.dropna(how="all")

    # Detectar columna de archivo origen
    col_archivo = None
    for c in df.columns:
        if "archivo" in c.lower() or "origin" in c.lower() or "file" in c.lower():
            col_archivo = c
            break
    if col_archivo is None:
        for c in df.columns:
            if df[c].dtype == object:
                sample = df[c].dropna().head(5).tolist()
                if any(".xlsx" in str(s) or ".csv" in str(s) for s in sample):
                    col_archivo = c
                    break
    if col_archivo:
        df = df.rename(columns={col_archivo: "ARCHIVO_ORIGEN"})
    else:
        df["ARCHIVO_ORIGEN"] = ""

    # Columna fecha: parsear
    for c in df.columns:
        if "fecha" in c.lower():
            df[c] = pd.to_datetime(df[c], errors="coerce")
            break

    return df


def buscar_columna_metrica(columnas: list, keywords: list,
                           excluir: list | None = None) -> str | None:
    """Buscar columna por keywords con exclusiones opcionales."""
    excluir = excluir or []
    for c in columnas:
        cl = c.lower()
        if any(kw in cl for kw in keywords):
            if not any(ex in cl for ex in excluir):
                return c
    return None


def limpiar_nombre_hoja(nombre: str) -> str:
    """Limpiar nombre de hoja Excel (máx 31 chars)."""
    nombre = nombre.replace("/", "-").replace("\\", "-")
    nombre = nombre.replace("[", "(").replace("]", ")")
    nombre = nombre.replace("*", "").replace("?", "")
    nombre = nombre.replace(":", "-")
    return nombre[:31]


# ===========================================================================
# FUNCIONES DE FORMATO EXCEL
# ===========================================================================

def escribir_encabezado(workbook, ws, total_cols: int,
                        fecha_ref_str: str, titulo_hoja: str,
                        logo_path: Path | None = None) -> None:
    """Escribir encabezado institucional (3 filas + separador)."""
    # Formatos
    fmt_empresa = workbook.add_format({
        "bold": True, "font_size": 16, "font_color": AZUL_FIDEVAL,
        "valign": "vcenter",
    })
    fmt_subtitulo = workbook.add_format({
        "bold": True, "font_size": 10, "font_color": AZUL_MEDIO,
        "valign": "vcenter",
    })
    fmt_info = workbook.add_format({
        "font_size": 9, "font_color": "#667085", "valign": "vcenter",
    })
    fmt_separador = workbook.add_format({
        "bottom": 3, "bottom_color": AZUL_MEDIO,
    })
    fmt_bg_info = workbook.add_format({
        "bg_color": "#FFFFFF",
    })

    last_col = total_cols
    ws.set_row(0, 36)
    ws.set_row(1, 18)
    ws.set_row(2, 16)

    for c in range(last_col + 1):
        ws.write(0, c, "", fmt_bg_info)
        ws.write(1, c, "", fmt_bg_info)
        ws.write(2, c, "", fmt_bg_info)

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

    merge_end = min(last_col, 12)

    if merge_end >= 2:
        ws.merge_range(0, 1, 0, merge_end, "FIDEVAL S.A.", fmt_empresa)
        ws.merge_range(
            1, 1, 1, merge_end,
            "Administradora de Fondos y Fideicomisos", fmt_subtitulo,
        )
        ahora_str = datetime.now().strftime("%d/%m/%Y %H:%M")
        info_line = (
            f"{titulo_hoja}  ·  Datos al {fecha_ref_str}"
            f"  ·  Generado {ahora_str}  ·  Fuente: SCVS"
        )
        ws.merge_range(2, 1, 2, merge_end, info_line, fmt_info)
    else:
        ws.write(0, 1, "FIDEVAL S.A.", fmt_empresa)
        ws.write(1, 1, "Administradora de Fondos y Fideicomisos", fmt_subtitulo)
        ws.write(2, 1, f"{titulo_hoja} · {fecha_ref_str} · SCVS", fmt_info)

    for c in range(last_col + 1):
        ws.write(3, c, "", fmt_separador)


def formatear_hoja_admin(writer, nombre_hoja: str,
                         df_final: pd.DataFrame, es_patrimonio: bool,
                         row_types: list, n_fechas: int,
                         extra_headers: list,
                         parent_admin_idx_map: dict,
                         header_offset: int = 0) -> None:
    """Formato visual moderno: fechas + variaciones + MS%.

    Tipos de fila: admin, categoria, fondo, total
    - admin: fondo gris azulado, bold
    - categoria: agrupada (outline level 1), indent, fondo alterno
    - fondo: agrupada (outline level 2), indent mayor, fuente pequeña
    - total: azul oscuro sólido
    """
    workbook = writer.book
    ws = writer.sheets[nombre_hoja]

    n_filas = df_final.shape[0]
    num_fmt_data = "#,##0.00" if es_patrimonio else "#,##0"

    # === PALETA ===
    _AO = AZUL_FIDEVAL
    _AM = AZUL_MEDIO
    _BG1 = "#FFFFFF"
    _BG2 = "#F5F7FA"
    _BG_ADMIN = "#E8EDF3"
    _BG_CAT = "#F9FAFB"
    _BG_FONDO = "#FFFFFF"
    _BORDE = "#E4E7EC"
    _GRIS_T = "#344054"
    _GRIS_S = "#667085"
    _GRIS_F = "#98A2B3"  # para fondos individuales
    _VERDE = "#12B76A"
    _ROJO = "#F04438"
    _VERDE_BG = "#ECFDF3"
    _ROJO_BG = "#FEF3F2"
    _VERDE_MS = "#E8F5E9"

    # === FORMATOS DE ENCABEZADO ===
    def _hdr(bg, fs=9):
        return workbook.add_format({
            "bold": True, "font_color": "#FFFFFF", "bg_color": bg,
            "text_wrap": True, "align": "center", "valign": "vcenter",
            "font_size": fs,
            "bottom": 1, "bottom_color": bg,
        })

    fmt_header = _hdr(_AO, 9)
    fmt_header_lbl = workbook.add_format({
        "bold": True, "font_color": "#FFFFFF", "bg_color": _AO,
        "align": "left", "valign": "vcenter", "font_size": 10,
        "bottom": 1, "bottom_color": _AO,
    })
    fmt_header_var = _hdr(_AM, 8)
    fmt_header_ms = _hdr("#2D6A4F", 8)

    # === FORMATOS DE FILA ===
    def _cell(bg, font_c=_GRIS_T, bold=False, fs=9, nf=num_fmt_data,
              align="center", indent=0):
        props = {
            "num_format": nf, "align": align, "valign": "vcenter",
            "font_size": fs, "bold": bold, "font_color": font_c,
            "bg_color": bg,
            "bottom": 1, "bottom_color": _BORDE,
        }
        if indent:
            props["indent"] = indent
        return workbook.add_format(props)

    # --- Fila ADMIN ---
    fmt_admin_lbl = _cell(_BG_ADMIN, _AO, bold=True, fs=10, nf="@",
                          align="left")
    fmt_admin_num = _cell(_BG_ADMIN, _GRIS_T, bold=True, fs=9)

    # --- Fila CATEGORÍA ---
    fmt_cat_lbl = _cell(_BG_CAT, _GRIS_S, fs=9, nf="@", align="left",
                        indent=2)
    fmt_cat_num = _cell(_BG_CAT, _GRIS_S, fs=8)

    # --- Fila FONDO INDIVIDUAL ---
    fmt_fondo_lbl = _cell(_BG_FONDO, _GRIS_F, fs=8, nf="@", align="left",
                          indent=4)
    fmt_fondo_num = _cell(_BG_FONDO, _GRIS_F, fs=7)

    # --- Fila TOTAL ---
    fmt_total_lbl = workbook.add_format({
        "bold": True, "bg_color": _AO, "font_color": "#FFFFFF",
        "valign": "vcenter", "font_size": 10, "align": "left",
        "top": 2, "top_color": _AO, "bottom": 2, "bottom_color": _AO,
    })
    fmt_total_num = workbook.add_format({
        "num_format": num_fmt_data, "align": "center", "valign": "vcenter",
        "font_size": 10, "bold": True,
        "bg_color": _AO, "font_color": "#FFFFFF",
        "top": 2, "top_color": _AO, "bottom": 2, "bottom_color": _AO,
    })

    # === FORMATOS DE VARIACIÓN ===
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
            "num_format": nf, "align": "center", "valign": "vcenter",
            "font_size": 8, "bold": bold,
            "bg_color": bg, "font_color": font_c,
            "bottom": 1, "bottom_color": _BORDE,
        })

    fmt_var_pos = _make_var_fmt(_VERDE_BG, _VERDE)
    fmt_var_neg = _make_var_fmt(_ROJO_BG, _ROJO)
    fmt_var_neu = _make_var_fmt(_BG1, "#9E9E9E")
    fmt_var_pos_b = _make_var_fmt(_VERDE_BG, _VERDE, bold=True)
    fmt_var_neg_b = _make_var_fmt(_ROJO_BG, _ROJO, bold=True)
    fmt_var_neu_b = _make_var_fmt(_BG_ADMIN, "#667085", bold=True)
    fmt_var_pos_p = _make_var_fmt(_VERDE_BG, _VERDE, pct=True)
    fmt_var_neg_p = _make_var_fmt(_ROJO_BG, _ROJO, pct=True)
    fmt_var_neu_p = _make_var_fmt(_BG1, "#9E9E9E", pct=True)
    fmt_var_pos_pb = _make_var_fmt(_VERDE_BG, _VERDE, bold=True, pct=True)
    fmt_var_neg_pb = _make_var_fmt(_ROJO_BG, _ROJO, bold=True, pct=True)
    fmt_var_neu_pb = _make_var_fmt(_BG_ADMIN, "#667085", bold=True, pct=True)

    fmt_var_total = workbook.add_format({
        "num_format": f'"▲ "{num_fmt_data};"▼ "{num_fmt_data};"— "{num_fmt_data}',
        "align": "center", "valign": "vcenter",
        "font_size": 10, "bold": True,
        "bg_color": _AO, "font_color": "#FFFFFF",
        "top": 2, "top_color": _AO, "bottom": 2, "bottom_color": _AO,
    })
    fmt_var_total_p = workbook.add_format({
        "num_format": '"▲ "0.00%;"▼ "0.00%;"— "0.00%',
        "align": "center", "valign": "vcenter",
        "font_size": 10, "bold": True,
        "bg_color": _AO, "font_color": "#FFFFFF",
        "top": 2, "top_color": _AO, "bottom": 2, "bottom_color": _AO,
    })

    # Categoría variation formats
    fmt_var_cat_pos = _make_var_fmt(_BG_CAT, "#52B788")
    fmt_var_cat_neg = _make_var_fmt(_BG_CAT, "#E76F51")
    fmt_var_cat_neu = _make_var_fmt(_BG_CAT, "#9E9E9E")
    fmt_var_cat_pos_p = _make_var_fmt(_BG_CAT, "#52B788", pct=True)
    fmt_var_cat_neg_p = _make_var_fmt(_BG_CAT, "#E76F51", pct=True)
    fmt_var_cat_neu_p = _make_var_fmt(_BG_CAT, "#9E9E9E", pct=True)

    # Fondo variation formats (subtle)
    fmt_var_fondo_pos = _make_var_fmt(_BG_FONDO, "#52B788")
    fmt_var_fondo_neg = _make_var_fmt(_BG_FONDO, "#E76F51")
    fmt_var_fondo_neu = _make_var_fmt(_BG_FONDO, "#D0D5DD")
    fmt_var_fondo_pos_p = _make_var_fmt(_BG_FONDO, "#52B788", pct=True)
    fmt_var_fondo_neg_p = _make_var_fmt(_BG_FONDO, "#E76F51", pct=True)
    fmt_var_fondo_neu_p = _make_var_fmt(_BG_FONDO, "#D0D5DD", pct=True)

    # === FORMATOS MARKET SHARE ===
    fmt_ms = _cell(_VERDE_MS, "#2D6A4F", fs=9, nf="0.00%")
    fmt_ms_bold = workbook.add_format({
        "num_format": "0.00%", "align": "center", "valign": "vcenter",
        "font_size": 10, "bold": True,
        "bg_color": _AO, "font_color": "#FFFFFF",
        "top": 2, "top_color": _AO, "bottom": 2, "bottom_color": _AO,
    })
    fmt_ms_cat = _cell(_BG_CAT, "#52B788", fs=8, nf="0.00%")
    fmt_ms_admin = _cell(_BG_ADMIN, "#2D6A4F", bold=True, fs=9, nf="0.00%")
    fmt_ms_fondo = _cell(_BG_FONDO, "#98A2B3", fs=7, nf="0.00%")

    # === HELPERS ===
    def _get_label_fmt(tipo):
        if tipo == "total":
            return fmt_total_lbl
        elif tipo == "categoria":
            return fmt_cat_lbl
        elif tipo == "fondo":
            return fmt_fondo_lbl
        else:
            return fmt_admin_lbl

    def _get_data_fmt(tipo):
        if tipo == "total":
            return fmt_total_num
        elif tipo == "categoria":
            return fmt_cat_num
        elif tipo == "fondo":
            return fmt_fondo_num
        else:
            return fmt_admin_num

    def _write_var_cell(row_xl, col_xl, val, tipo, is_pct):
        """Escribir celda de variación con formato por tipo de fila."""
        if tipo == "total":
            f = fmt_var_total_p if is_pct else fmt_var_total
            if pd.isna(val):
                ws.write(row_xl, col_xl, "", f)
            else:
                ws.write_number(row_xl, col_xl, val, f)
            return
        if tipo == "categoria":
            if pd.isna(val):
                f = fmt_var_cat_neu_p if is_pct else fmt_var_cat_neu
            elif is_pct:
                f = fmt_var_cat_pos_p if val > 0 else (
                    fmt_var_cat_neg_p if val < 0 else fmt_var_cat_neu_p
                )
            else:
                f = fmt_var_cat_pos if val > 0 else (
                    fmt_var_cat_neg if val < 0 else fmt_var_cat_neu
                )
        elif tipo == "fondo":
            if pd.isna(val):
                f = fmt_var_fondo_neu_p if is_pct else fmt_var_fondo_neu
            elif is_pct:
                f = fmt_var_fondo_pos_p if val > 0 else (
                    fmt_var_fondo_neg_p if val < 0 else fmt_var_fondo_neu_p
                )
            else:
                f = fmt_var_fondo_pos if val > 0 else (
                    fmt_var_fondo_neg if val < 0 else fmt_var_fondo_neu
                )
        else:  # admin
            if pd.isna(val):
                f = fmt_var_neu_b
            elif is_pct:
                f = fmt_var_pos_pb if val > 0 else (
                    fmt_var_neg_pb if val < 0 else fmt_var_neu_pb
                )
            else:
                f = fmt_var_pos_b if val > 0 else (
                    fmt_var_neg_b if val < 0 else fmt_var_neu_b
                )

        if pd.isna(val):
            ws.write(row_xl, col_xl, "", f)
        else:
            ws.write_number(row_xl, col_xl, val, f)

    # === ESCRIBIR ENCABEZADOS ===
    hdr_row = header_offset
    ws.write(hdr_row, 0, "Administradora / Producto", fmt_header_lbl)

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
        ws.write(hdr_row, col_xl, hdr,
                 fmt_header_ms if is_ms else fmt_header_var)

    # === ESCRIBIR DATOS ===
    for i in range(n_filas):
        nombre = str(df_final.index[i])
        tipo = row_types[i] if i < len(row_types) else "admin"
        row_xl = i + 1 + header_offset

        # Altura de fila
        if tipo == "admin":
            ws.set_row(row_xl, 22)
        elif tipo == "total":
            ws.set_row(row_xl, 24)
        elif tipo == "fondo":
            ws.set_row(row_xl, 15)
        else:
            ws.set_row(row_xl, 17)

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
                if tipo == "total":
                    mf = fmt_ms_bold
                elif tipo == "categoria":
                    mf = fmt_ms_cat
                elif tipo == "fondo":
                    mf = fmt_ms_fondo
                elif tipo == "admin":
                    mf = fmt_ms_admin
                else:
                    mf = fmt_ms
                if pd.isna(val):
                    ws.write(row_xl, col_xl, "", mf)
                else:
                    ws.write_number(row_xl, col_xl, val, mf)
            else:
                # Columna de variación
                is_pct = (k % 2 == 1)
                _write_var_cell(row_xl, col_xl, val, tipo, is_pct)

    # === OUTLINE / AGRUPACIÓN ===
    ws.outline_settings(True, False, False, False)
    for i in range(n_filas):
        row_xl = i + 1 + header_offset
        if row_types[i] == "categoria":
            ws.set_row(row_xl, 17, None, {"level": 1, "hidden": False})
        elif row_types[i] == "fondo":
            ws.set_row(row_xl, 15, None, {"level": 2, "hidden": True})

    # === ANCHOS DE COLUMNA ===
    ws.set_column(0, 0, 40)
    ws.set_column(1, n_fechas, 12)
    for k in range(len(extra_headers)):
        is_last = (k == len(extra_headers) - 1)
        ws.set_column(
            n_fechas + k + 1, n_fechas + k + 1,
            10 if is_last else 14,
        )

    # === FREEZE PANES ===
    ws.freeze_panes(header_offset + 1, 1)
    ws.set_row(header_offset, 38)
    ws.hide_gridlines(2)
    ws.set_landscape()
    ws.set_paper(9)
    ws.fit_to_pages(1, 0)


# ---------------------------------------------------------------------------
# RESUMEN EJECUTIVO
# ---------------------------------------------------------------------------

def generar_hoja_resumen(writer, df_all: pd.DataFrame,
                         mapeo_csv: dict,
                         fecha_ref, fecha_prev,
                         todas_fechas: list,
                         logo_path: Path | None = None) -> None:
    """Crear hoja Resumen Ejecutivo con diseño profesional."""
    if "PATRIMONIO" not in df_all.columns or fecha_ref is None:
        log.warning("  Sin datos suficientes para Resumen Ejecutivo")
        return

    workbook = writer.book
    ws_name = "Resumen Ejecutivo"
    ws = workbook.add_worksheet(ws_name)
    writer.sheets[ws_name] = ws

    # Hoja auxiliar oculta para datos de pie charts
    _AUX_SHEET = "_aux_charts"
    ws_aux = workbook.add_worksheet(_AUX_SHEET)
    ws_aux.hide()
    _aux_row = 0

    fecha_ref_str = fecha_ref.strftime("%d/%m/%Y") if fecha_ref else "N/D"

    # --- Preparar datos ---
    df_ref = df_all[df_all["FECHA"] == fecha_ref].copy()
    if df_ref.empty:
        log.warning("  Sin datos en fecha_ref para Resumen Ejecutivo")
        return

    pat_admin = (
        df_ref.dropna(subset=["PATRIMONIO"])
        .groupby("GRUPO_ADMIN")["PATRIMONIO"].sum()
        .sort_values(ascending=False)
    )
    if pat_admin.empty:
        return

    pat_admin_cat = (
        df_ref.dropna(subset=["PATRIMONIO"])
        .groupby(["GRUPO_ADMIN", "CATEGORIA"])["PATRIMONIO"].sum()
        .reset_index()
    )

    n_fondos = df_ref["RUC"].nunique() if "RUC" in df_ref.columns else len(df_ref)
    n_admins = len(pat_admin)
    total_mercado = pat_admin.sum()

    var_diaria = None
    var_total_dia = 0.0
    if fecha_prev is not None:
        df_prev = df_all[df_all["FECHA"] == fecha_prev].copy()
        if not df_prev.empty:
            pat_prev = (
                df_prev.dropna(subset=["PATRIMONIO"])
                .groupby("GRUPO_ADMIN")["PATRIMONIO"].sum()
            )
            var_diaria = pat_admin.subtract(pat_prev, fill_value=0)
            var_total_dia = var_diaria.sum()

    admins_orden = pat_admin.index.tolist()

    # === PALETA ===
    AZUL_OSCURO   = "#1F3864"
    AZUL_CORP     = "#2E75B6"
    AZUL_CLARO    = "#D6E4F0"
    AZUL_SUAVE    = "#E8F0F8"
    GRIS_FONDO    = "#F5F7FA"
    GRIS_BORDE    = "#D0D5DD"
    GRIS_TEXTO    = "#344054"
    VERDE_KPI     = "#12B76A"
    ROJO_KPI      = "#F04438"
    BLANCO        = "#FFFFFF"

    COLORES_CAT = [
        "#2E75B6", "#4CAF50", "#FF9800", "#9C27B0", "#E91E63",
        "#00BCD4", "#795548", "#9E9E9E",
    ]

    COLORES_DOUGHNUT = [
        "#1F3864", "#2E75B6", "#4CAF50", "#FF9800", "#E91E63",
        "#00BCD4", "#9C27B0", "#795548", "#607D8B", "#F44336",
        "#3F51B5", "#009688", "#CDDC39", "#FF5722", "#8BC34A",
        "#03A9F4", "#FFC107",
    ]

    # === FORMATOS ===
    fmt_kpi_titulo = workbook.add_format({
        "font_size": 9, "font_color": "#667085",
        "align": "center", "valign": "vcenter",
    })
    fmt_kpi_valor = workbook.add_format({
        "font_size": 20, "bold": True, "font_color": AZUL_OSCURO,
        "align": "center", "valign": "vcenter", "num_format": "#,##0",
    })
    fmt_kpi_valor_usd = workbook.add_format({
        "font_size": 18, "bold": True, "font_color": AZUL_OSCURO,
        "align": "center", "valign": "vcenter",
        "num_format": '$#,##0,, "MM"',
    })
    fmt_kpi_borde = workbook.add_format({
        "bottom": 2, "bottom_color": AZUL_CORP,
    })
    fmt_sec_titulo = workbook.add_format({
        "bold": True, "font_size": 13, "font_color": AZUL_OSCURO,
        "valign": "vcenter",
    })
    fmt_sec_linea = workbook.add_format({
        "bottom": 3, "bottom_color": AZUL_CORP,
    })
    fmt_th = workbook.add_format({
        "bold": True, "font_size": 9, "font_color": BLANCO,
        "bg_color": AZUL_OSCURO, "align": "center", "valign": "vcenter",
        "top": 1, "bottom": 1, "top_color": AZUL_OSCURO,
        "bottom_color": AZUL_OSCURO,
    })
    fmt_th_left = workbook.add_format({
        "bold": True, "font_size": 9, "font_color": BLANCO,
        "bg_color": AZUL_OSCURO, "align": "left", "valign": "vcenter",
        "top": 1, "bottom": 1, "top_color": AZUL_OSCURO,
        "bottom_color": AZUL_OSCURO,
    })

    NUM_MM = '#,##0,, "MM"'
    NUM_MM_VAR = '+#,##0.00,, "MM";-#,##0.00,, "MM";0.00 "MM"'

    def _fmt_row(bg: str, bold: bool = False, num: str = NUM_MM,
                 color: str = GRIS_TEXTO, align: str = "center"):
        return workbook.add_format({
            "font_size": 9, "font_color": color, "bg_color": bg,
            "align": align, "valign": "vcenter", "bold": bold,
            "num_format": num,
            "bottom": 1, "bottom_color": "#E4E7EC",
        })

    fmt_d1_lbl = _fmt_row(BLANCO, bold=True, align="left")
    fmt_d1_num = _fmt_row(BLANCO, num=NUM_MM)
    fmt_d1_pct = _fmt_row(BLANCO, num="0.0%")
    fmt_d2_lbl = _fmt_row(GRIS_FONDO, bold=True, align="left")
    fmt_d2_num = _fmt_row(GRIS_FONDO, num=NUM_MM)
    fmt_d2_pct = _fmt_row(GRIS_FONDO, num="0.0%")

    fmt_fv_lbl = _fmt_row(AZUL_CLARO, bold=True, color=AZUL_OSCURO,
                          align="left")
    fmt_fv_num = _fmt_row(AZUL_CLARO, bold=True, color=AZUL_OSCURO,
                          num=NUM_MM)
    fmt_fv_pct = _fmt_row(AZUL_CLARO, bold=True, color=AZUL_OSCURO,
                          num="0.0%")

    fmt_rank = _fmt_row(BLANCO, bold=True, color="#667085", align="center")
    fmt_rank_alt = _fmt_row(GRIS_FONDO, bold=True, color="#667085",
                            align="center")
    fmt_rank_fv = _fmt_row(AZUL_CLARO, bold=True, color=AZUL_OSCURO,
                           align="center")

    fmt_var_pos = workbook.add_format({
        "font_size": 9, "font_color": VERDE_KPI, "bg_color": BLANCO,
        "align": "center", "valign": "vcenter", "bold": True,
        "num_format": NUM_MM_VAR,
        "bottom": 1, "bottom_color": "#E4E7EC",
    })
    fmt_var_neg = workbook.add_format({
        "font_size": 9, "font_color": ROJO_KPI, "bg_color": BLANCO,
        "align": "center", "valign": "vcenter", "bold": True,
        "num_format": NUM_MM_VAR,
        "bottom": 1, "bottom_color": "#E4E7EC",
    })
    fmt_var_pos_alt = workbook.add_format({
        "font_size": 9, "font_color": VERDE_KPI, "bg_color": GRIS_FONDO,
        "align": "center", "valign": "vcenter", "bold": True,
        "num_format": NUM_MM_VAR,
        "bottom": 1, "bottom_color": "#E4E7EC",
    })
    fmt_var_neg_alt = workbook.add_format({
        "font_size": 9, "font_color": ROJO_KPI, "bg_color": GRIS_FONDO,
        "align": "center", "valign": "vcenter", "bold": True,
        "num_format": NUM_MM_VAR,
        "bottom": 1, "bottom_color": "#E4E7EC",
    })
    fmt_pct_pos = workbook.add_format({
        "font_size": 9, "font_color": VERDE_KPI, "bg_color": BLANCO,
        "align": "center", "valign": "vcenter", "bold": True,
        "num_format": "+0.00%;-0.00%",
        "bottom": 1, "bottom_color": "#E4E7EC",
    })
    fmt_pct_neg = workbook.add_format({
        "font_size": 9, "font_color": ROJO_KPI, "bg_color": BLANCO,
        "align": "center", "valign": "vcenter", "bold": True,
        "num_format": "+0.00%;-0.00%",
        "bottom": 1, "bottom_color": "#E4E7EC",
    })
    fmt_pct_pos_alt = workbook.add_format({
        "font_size": 9, "font_color": VERDE_KPI, "bg_color": GRIS_FONDO,
        "align": "center", "valign": "vcenter", "bold": True,
        "num_format": "+0.00%;-0.00%",
        "bottom": 1, "bottom_color": "#E4E7EC",
    })
    fmt_pct_neg_alt = workbook.add_format({
        "font_size": 9, "font_color": ROJO_KPI, "bg_color": GRIS_FONDO,
        "align": "center", "valign": "vcenter", "bold": True,
        "num_format": "+0.00%;-0.00%",
        "bottom": 1, "bottom_color": "#E4E7EC",
    })
    fmt_var_fv = workbook.add_format({
        "font_size": 9, "font_color": AZUL_OSCURO, "bg_color": AZUL_CLARO,
        "align": "center", "valign": "vcenter", "bold": True,
        "num_format": NUM_MM_VAR,
        "bottom": 1, "bottom_color": "#E4E7EC",
    })
    fmt_pct_fv = workbook.add_format({
        "font_size": 9, "font_color": AZUL_OSCURO, "bg_color": AZUL_CLARO,
        "align": "center", "valign": "vcenter", "bold": True,
        "num_format": "+0.00%;-0.00%",
        "bottom": 1, "bottom_color": "#E4E7EC",
    })

    fmt_total_lbl = workbook.add_format({
        "font_size": 10, "bold": True, "font_color": BLANCO,
        "bg_color": AZUL_OSCURO, "align": "left", "valign": "vcenter",
        "top": 2, "top_color": AZUL_OSCURO,
        "bottom": 2, "bottom_color": AZUL_OSCURO,
    })
    fmt_total_num = workbook.add_format({
        "font_size": 10, "bold": True, "font_color": BLANCO,
        "bg_color": AZUL_OSCURO, "align": "center", "valign": "vcenter",
        "num_format": NUM_MM,
        "top": 2, "top_color": AZUL_OSCURO,
        "bottom": 2, "bottom_color": AZUL_OSCURO,
    })
    fmt_total_pct = workbook.add_format({
        "font_size": 10, "bold": True, "font_color": BLANCO,
        "bg_color": AZUL_OSCURO, "align": "center", "valign": "vcenter",
        "num_format": "0.0%",
        "top": 2, "top_color": AZUL_OSCURO,
        "bottom": 2, "bottom_color": AZUL_OSCURO,
    })

    def _fmt_cat_header(color_bg: str):
        return workbook.add_format({
            "bold": True, "font_size": 8, "font_color": BLANCO,
            "bg_color": color_bg, "align": "center", "valign": "vcenter",
            "text_wrap": True,
            "top": 1, "bottom": 1,
            "top_color": color_bg, "bottom_color": color_bg,
        })

    # ================================================================
    # ENCABEZADO INSTITUCIONAL
    # ================================================================
    total_cols_resumen = 12
    escribir_encabezado(
        workbook, ws, total_cols_resumen,
        fecha_ref_str, "Resumen Ejecutivo",
        logo_path=logo_path,
    )

    # ================================================================
    # SECCION 1: KPI CARDS
    # ================================================================
    row = ENCABEZADO_FILAS + 1

    kpi_cols = [0, 3, 6, 9]
    kpi_titulos = ["TOTAL MERCADO", "ADMINISTRADORAS", "FONDOS ACTIVOS",
                   "VARIACIÓN DÍA"]

    ws.set_row(row, 14)
    for i, (col, titulo) in enumerate(zip(kpi_cols, kpi_titulos)):
        ws.merge_range(row, col, row, col + 2, titulo, fmt_kpi_titulo)

    row += 1
    ws.set_row(row, 36)
    ws.merge_range(row, 0, row, 2, total_mercado, fmt_kpi_valor_usd)
    ws.merge_range(row, 3, row, 5, n_admins, fmt_kpi_valor)
    ws.merge_range(row, 6, row, 8, n_fondos, fmt_kpi_valor)
    fmt_kpi_var = workbook.add_format({
        "font_size": 18, "bold": True,
        "font_color": VERDE_KPI if var_total_dia >= 0 else ROJO_KPI,
        "align": "center", "valign": "vcenter",
        "num_format": '+$#,##0,, "MM";-$#,##0,, "MM"',
    })
    ws.merge_range(row, 9, row, 11, var_total_dia, fmt_kpi_var)

    row += 1
    for c in range(total_cols_resumen + 1):
        ws.write(row, c, "", fmt_kpi_borde)
    row += 2

    # ================================================================
    # SECCION 2: MARKET SHARE
    # ================================================================
    sec2_row = row
    ws.merge_range(row, 0, row, 5, "PARTICIPACIÓN DE MERCADO", fmt_sec_titulo)
    for c in range(6):
        ws.write(row + 1, c, "", fmt_sec_linea)
    row += 2

    ws.write(row, 0, "#", fmt_th)
    ws.merge_range(row, 1, row, 2, "Administradora", fmt_th_left)
    ws.write(row, 3, "Patrimonio (MM)", fmt_th)
    ws.write(row, 4, "% Part.", fmt_th)
    ws.write(row, 5, "% Acum.", fmt_th)
    row += 1

    tbl1_start = row
    pct_acum = 0.0
    ws.set_row(row - 1, 22)

    for i, admin in enumerate(admins_orden):
        val = pat_admin[admin]
        pct = val / total_mercado if total_mercado != 0 else 0
        pct_acum += pct
        is_fv = admin == ADMIN_PRINCIPAL
        is_alt = i % 2 == 1

        ws.set_row(row, 20)

        if is_fv:
            ws.write_number(row, 0, i + 1, fmt_rank_fv)
            ws.merge_range(row, 1, row, 2, admin, fmt_fv_lbl)
            ws.write_number(row, 3, val, fmt_fv_num)
            ws.write_number(row, 4, pct, fmt_fv_pct)
            ws.write_number(row, 5, pct_acum, fmt_fv_pct)
        else:
            r_fmt = fmt_rank_alt if is_alt else fmt_rank
            l_fmt = fmt_d2_lbl if is_alt else fmt_d1_lbl
            n_fmt = fmt_d2_num if is_alt else fmt_d1_num
            p_fmt = fmt_d2_pct if is_alt else fmt_d1_pct
            ws.write_number(row, 0, i + 1, r_fmt)
            ws.merge_range(row, 1, row, 2, admin, l_fmt)
            ws.write_number(row, 3, val, n_fmt)
            ws.write_number(row, 4, pct, p_fmt)
            ws.write_number(row, 5, pct_acum, p_fmt)
        row += 1

    ws.set_row(row, 22)
    ws.write(row, 0, "", fmt_total_lbl)
    ws.merge_range(row, 1, row, 2, "TOTAL MERCADO", fmt_total_lbl)
    ws.write_number(row, 3, total_mercado, fmt_total_num)
    ws.write_number(row, 4, 1.0, fmt_total_pct)
    ws.write(row, 5, "", fmt_total_pct)
    tbl1_end = row - 1
    row += 1

    # --- Pie Chart Market Share ---
    chart_pie = workbook.add_chart({"type": "pie"})
    chart_pie.add_series({
        "name":       "Market Share",
        "categories": [ws_name, tbl1_start, 1, tbl1_end, 1],
        "values":     [ws_name, tbl1_start, 3, tbl1_end, 3],
        "points": [
            {"fill": {"color": COLORES_DOUGHNUT[i % len(COLORES_DOUGHNUT)]}}
            for i in range(len(admins_orden))
        ],
        "data_labels": {
            "percentage": True, "category": False, "value": False,
            "separator": "\n",
            "font": {"size": 7, "color": "#FFFFFF", "bold": True},
        },
    })
    chart_pie.set_title({"name": "Participación de Mercado",
                          "name_font": {"size": 11, "bold": True,
                                        "color": AZUL_OSCURO}})
    chart_pie.set_legend({
        "position": "right",
        "font": {"size": 8, "color": GRIS_TEXTO},
    })
    chart_pie.set_size({"width": 460, "height": 360})
    chart_pie.set_style(26)
    chart_pie.set_chartarea({"border": {"none": True}, "fill": {"none": True}})
    chart_pie.set_plotarea({"border": {"none": True}, "fill": {"none": True}})
    ws.insert_chart(sec2_row + 2, 7, chart_pie, {"x_offset": 10})

    row += 1

    # ================================================================
    # SECCION 3: COMPOSICIÓN POR CATEGORÍA
    # ================================================================
    row = max(row, sec2_row + 24) + 1
    sec3_row = row
    ws.merge_range(row, 0, row, 5, "COMPOSICIÓN POR CATEGORÍA DE PLAZO",
                   fmt_sec_titulo)
    for c in range(total_cols_resumen + 1):
        ws.write(row + 1, c, "", fmt_sec_linea)
    row += 2

    pivot_cat = pat_admin_cat.pivot_table(
        values="PATRIMONIO", index="GRUPO_ADMIN",
        columns="CATEGORIA", aggfunc="sum", fill_value=0,
    )
    all_cats = list(CATEGORIAS_PLAZO)
    if CATEGORIA_SIN_CLASIFICAR in pat_admin_cat["CATEGORIA"].values:
        all_cats.append(CATEGORIA_SIN_CLASIFICAR)

    for cat in all_cats:
        if cat not in pivot_cat.columns:
            pivot_cat[cat] = 0.0
    pivot_cat = pivot_cat.reindex(columns=all_cats, fill_value=0)
    pivot_cat = pivot_cat.reindex(admins_orden, fill_value=0)

    ws.write(row, 0, "Administradora", fmt_th_left)
    for ci, cat in enumerate(all_cats):
        col_i = ci + 1
        color_i = COLORES_CAT[ci] if ci < len(COLORES_CAT) else "#9E9E9E"
        ws.write(row, col_i, cat, _fmt_cat_header(color_i))
    ws.write(row, len(all_cats) + 1, "Total", fmt_th)
    ws.set_row(row, 30)
    row += 1

    tbl2_start = row
    for i, admin in enumerate(admins_orden):
        is_fv = admin == ADMIN_PRINCIPAL
        is_alt = i % 2 == 1
        ws.set_row(row, 18)

        if is_fv:
            ws.write(row, 0, admin, fmt_fv_lbl)
            for ci, cat in enumerate(all_cats):
                val = pivot_cat.loc[admin, cat] if admin in pivot_cat.index else 0
                ws.write_number(row, ci + 1, val, fmt_fv_num)
            ws.write_number(row, len(all_cats) + 1, pat_admin[admin], fmt_fv_num)
        else:
            l_fmt = fmt_d2_lbl if is_alt else fmt_d1_lbl
            n_fmt = fmt_d2_num if is_alt else fmt_d1_num
            ws.write(row, 0, admin, l_fmt)
            for ci, cat in enumerate(all_cats):
                val = pivot_cat.loc[admin, cat] if admin in pivot_cat.index else 0
                ws.write_number(row, ci + 1, val, n_fmt)
            ws.write_number(row, len(all_cats) + 1, pat_admin[admin], n_fmt)
        row += 1
    tbl2_end = row - 1

    ws.set_row(row, 22)
    ws.write(row, 0, "TOTAL MERCADO", fmt_total_lbl)
    for ci, cat in enumerate(all_cats):
        total_cat = pivot_cat[cat].sum()
        ws.write_number(row, ci + 1, total_cat, fmt_total_num)
    ws.write_number(row, len(all_cats) + 1, total_mercado, fmt_total_num)
    row += 1

    # --- Pie Chart por Categoría ---
    cats_con_datos = []
    for ci, cat in enumerate(all_cats):
        total_cat = pivot_cat[cat].sum()
        if total_cat > 0:
            cats_con_datos.append((cat, total_cat, ci))

    pie_cat_aux_start = _aux_row
    for idx, (cat, total_cat, ci) in enumerate(cats_con_datos):
        ws_aux.write(pie_cat_aux_start + idx, 0, cat)
        ws_aux.write_number(pie_cat_aux_start + idx, 1, total_cat)
    pie_cat_aux_end = pie_cat_aux_start + len(cats_con_datos) - 1
    _aux_row = pie_cat_aux_end + 2

    chart_pie_cat = workbook.add_chart({"type": "pie"})
    chart_pie_cat.add_series({
        "name":       "Composición por Categoría",
        "categories": [_AUX_SHEET, pie_cat_aux_start, 0,
                        pie_cat_aux_end, 0],
        "values":     [_AUX_SHEET, pie_cat_aux_start, 1,
                        pie_cat_aux_end, 1],
        "points": [
            {"fill": {"color": COLORES_CAT[item[2]] if item[2] < len(COLORES_CAT)
                       else "#9E9E9E"}}
            for item in cats_con_datos
        ],
        "data_labels": {
            "percentage": True, "category": True, "separator": "\n",
            "font": {"size": 8, "color": GRIS_TEXTO},
        },
    })
    chart_pie_cat.set_title({
        "name": "Composición por Categoría de Plazo",
        "name_font": {"size": 11, "bold": True, "color": AZUL_OSCURO},
    })
    chart_pie_cat.set_legend({
        "position": "bottom",
        "font": {"size": 7, "color": GRIS_TEXTO},
    })
    chart_pie_cat.set_size({"width": 580, "height": 420})
    chart_pie_cat.set_chartarea({"border": {"none": True}, "fill": {"none": True}})
    chart_pie_cat.set_plotarea({"border": {"none": True}, "fill": {"none": True}})
    chart_pie_cat.set_style(26)
    ws.insert_chart(row + 1, 0, chart_pie_cat, {"x_offset": 15})

    row += 25

    # ================================================================
    # SECCION 4: VARIACIÓN DIARIA POR PLAZO Y ADMINISTRADORA
    # ================================================================
    if var_diaria is not None and not var_diaria.empty:
        row += 2
        ws.merge_range(
            row, 0, row, 5,
            "VARIACIÓN DIARIA POR PLAZO Y ADMINISTRADORA",
            fmt_sec_titulo,
        )
        for c in range(6):
            ws.write(row + 1, c, "", fmt_sec_linea)
        row += 2

        df_prev = df_all[df_all["FECHA"] == fecha_prev].copy()
        pat_prev_cat = None
        if not df_prev.empty:
            pat_prev_cat = (
                df_prev.dropna(subset=["PATRIMONIO"])
                .groupby(["GRUPO_ADMIN", "CATEGORIA"])["PATRIMONIO"].sum()
            )

        fmt_cat_lbl_res = workbook.add_format({
            "font_size": 8, "font_color": "#667085", "bg_color": BLANCO,
            "align": "left", "valign": "vcenter", "italic": True,
            "indent": 2,
            "bottom": 1, "bottom_color": "#E4E7EC",
        })
        fmt_cat_lbl_alt = workbook.add_format({
            "font_size": 8, "font_color": "#667085", "bg_color": GRIS_FONDO,
            "align": "left", "valign": "vcenter", "italic": True,
            "indent": 2,
            "bottom": 1, "bottom_color": "#E4E7EC",
        })
        fmt_cat_num_res = workbook.add_format({
            "font_size": 8, "font_color": "#667085", "bg_color": BLANCO,
            "align": "center", "valign": "vcenter",
            "num_format": NUM_MM,
            "bottom": 1, "bottom_color": "#E4E7EC",
        })
        fmt_cat_num_alt = workbook.add_format({
            "font_size": 8, "font_color": "#667085", "bg_color": GRIS_FONDO,
            "align": "center", "valign": "vcenter",
            "num_format": NUM_MM,
            "bottom": 1, "bottom_color": "#E4E7EC",
        })

        def _cat_var_fmt(is_alt, positive):
            color = VERDE_KPI if positive else ROJO_KPI
            bg = GRIS_FONDO if is_alt else BLANCO
            return workbook.add_format({
                "font_size": 8, "font_color": color, "bg_color": bg,
                "align": "center", "valign": "vcenter",
                "num_format": NUM_MM_VAR,
                "bottom": 1, "bottom_color": "#E4E7EC",
            })

        def _cat_pct_fmt(is_alt, positive):
            color = VERDE_KPI if positive else ROJO_KPI
            bg = GRIS_FONDO if is_alt else BLANCO
            return workbook.add_format({
                "font_size": 8, "font_color": color, "bg_color": bg,
                "align": "center", "valign": "vcenter",
                "num_format": "+0.00%;-0.00%",
                "bottom": 1, "bottom_color": "#E4E7EC",
            })

        ws.write(row, 0, "#", fmt_th)
        ws.merge_range(row, 1, row, 2, "Administradora / Plazo", fmt_th_left)
        ws.write(row, 3, "Pat. Actual\n(MM)", fmt_th)
        ws.write(row, 4,
                 f"Var Abs\n({fecha_ref.strftime('%d/%m')} vs "
                 f"{fecha_prev.strftime('%d/%m')})", fmt_th)
        ws.write(row, 5, "Var %", fmt_th)
        ws.set_row(row, 28)
        row += 1

        tbl3_start = row
        var_sorted = var_diaria.reindex(admins_orden)
        all_cats_list = list(CATEGORIAS_PLAZO) + [CATEGORIA_SIN_CLASIFICAR]

        _pat_ref_idx = pat_admin_cat.set_index(["GRUPO_ADMIN", "CATEGORIA"])

        for i, admin in enumerate(admins_orden):
            val_var = var_sorted.get(admin, 0)
            val_pat = pat_admin.get(admin, 0)
            prev_val = val_pat - val_var
            pct = val_var / abs(prev_val) if prev_val != 0 else 0
            is_fv = admin == ADMIN_PRINCIPAL
            is_alt = i % 2 == 1
            ws.set_row(row, 20)

            if is_fv:
                ws.write_number(row, 0, i + 1, fmt_rank_fv)
                ws.merge_range(row, 1, row, 2, admin, fmt_fv_lbl)
                ws.write_number(row, 3, val_pat, fmt_fv_num)
                ws.write_number(row, 4, val_var, fmt_var_fv)
                ws.write_number(row, 5, pct, fmt_pct_fv)
            else:
                r_fmt = fmt_rank_alt if is_alt else fmt_rank
                l_fmt = fmt_d2_lbl if is_alt else fmt_d1_lbl
                n_fmt = fmt_d2_num if is_alt else fmt_d1_num
                v_fmt = (fmt_var_pos_alt if is_alt else fmt_var_pos) \
                    if val_var >= 0 else \
                    (fmt_var_neg_alt if is_alt else fmt_var_neg)
                p_fmt = (fmt_pct_pos_alt if is_alt else fmt_pct_pos) \
                    if val_var >= 0 else \
                    (fmt_pct_neg_alt if is_alt else fmt_pct_neg)
                ws.write_number(row, 0, i + 1, r_fmt)
                ws.merge_range(row, 1, row, 2, admin, l_fmt)
                ws.write_number(row, 3, val_pat, n_fmt)
                ws.write_number(row, 4, val_var, v_fmt)
                ws.write_number(row, 5, pct, p_fmt)
            row += 1

            for cat in all_cats_list:
                cat_ref_val = 0.0
                if (admin, cat) in _pat_ref_idx.index:
                    cat_ref_val = _pat_ref_idx.loc[(admin, cat), "PATRIMONIO"]
                    if hasattr(cat_ref_val, "__iter__"):
                        cat_ref_val = float(cat_ref_val.sum())

                cat_prev_val = 0.0
                if pat_prev_cat is not None and (admin, cat) in pat_prev_cat.index:
                    cat_prev_val = float(pat_prev_cat.loc[(admin, cat)])

                cat_var = cat_ref_val - cat_prev_val

                if cat_ref_val == 0 and cat_prev_val == 0:
                    continue

                cat_pct = cat_var / abs(cat_prev_val) if cat_prev_val != 0 else 0

                ws.set_row(row, 16, None, {"level": 1, "hidden": False})

                cl = fmt_cat_lbl_alt if is_alt else fmt_cat_lbl_res
                cn = fmt_cat_num_alt if is_alt else fmt_cat_num_res
                cv = _cat_var_fmt(is_alt, cat_var >= 0)
                cp = _cat_pct_fmt(is_alt, cat_var >= 0)

                ws.write(row, 0, "", cl)
                ws.merge_range(row, 1, row, 2, f"  {cat}", cl)
                ws.write_number(row, 3, cat_ref_val, cn)
                ws.write_number(row, 4, cat_var, cv)
                ws.write_number(row, 5, cat_pct, cp)
                row += 1

        tbl3_end = row - 1

        ws.set_row(row, 22)
        ws.write(row, 0, "", fmt_total_lbl)
        ws.merge_range(row, 1, row, 2, "TOTAL MERCADO", fmt_total_lbl)
        ws.write_number(row, 3, total_mercado, fmt_total_num)
        ws.write_number(row, 4, var_total_dia, fmt_total_num)
        pct_total = (var_total_dia / abs(total_mercado - var_total_dia)
                     if (total_mercado - var_total_dia) != 0 else 0)
        ws.write_number(row, 5, pct_total, fmt_total_pct)
        row += 1

        # --- Pie Chart Patrimonio por Admin ---
        admins_con_pat = [(adm, pat_admin.get(adm, 0)) for adm in admins_orden
                          if pat_admin.get(adm, 0) > 0]
        pie_var_aux_start = _aux_row
        for idx, (adm, pat_val) in enumerate(admins_con_pat):
            ws_aux.write(pie_var_aux_start + idx, 0, adm)
            ws_aux.write_number(pie_var_aux_start + idx, 1, pat_val)
        pie_var_aux_end = pie_var_aux_start + len(admins_con_pat) - 1
        _aux_row = pie_var_aux_end + 2

        chart_pie_var = workbook.add_chart({"type": "pie"})
        chart_pie_var.add_series({
            "name":       "Patrimonio por Administradora",
            "categories": [_AUX_SHEET, pie_var_aux_start, 0,
                            pie_var_aux_end, 0],
            "values":     [_AUX_SHEET, pie_var_aux_start, 1,
                            pie_var_aux_end, 1],
            "points": [
                {"fill": {"color": COLORES_DOUGHNUT[
                    idx % len(COLORES_DOUGHNUT)
                ]}}
                for idx in range(len(admins_con_pat))
            ],
            "data_labels": {
                "percentage": True, "category": True, "separator": "\n",
                "font": {"size": 7, "color": GRIS_TEXTO},
            },
        })
        chart_pie_var.set_title({
            "name": (
                f"Patrimonio por Administradora "
                f"({fecha_ref.strftime('%d/%m/%Y')})"
            ),
            "name_font": {"size": 11, "bold": True, "color": AZUL_OSCURO},
        })
        chart_pie_var.set_legend({
            "position": "right",
            "font": {"size": 7, "color": GRIS_TEXTO},
        })
        chart_pie_var.set_size({"width": 580, "height": 420})
        chart_pie_var.set_chartarea({"border": {"none": True}, "fill": {"none": True}})
        chart_pie_var.set_plotarea({"border": {"none": True}, "fill": {"none": True}})
        chart_pie_var.set_style(26)
        ws.insert_chart(tbl3_start, 7, chart_pie_var, {"x_offset": 10})

        ws.outline_settings(True, False, False, False)

    # ================================================================
    # CONFIGURACIÓN DE COLUMNAS
    # ================================================================
    ws.set_column(0, 0, 5)
    ws.set_column(1, 2, 16)
    ws.set_column(3, 3, 18)
    ws.set_column(4, 5, 14)
    ws.set_column(6, 6, 2)
    ws.set_column(7, 12, 14)

    ws.hide_gridlines(2)
    ws.set_landscape()
    ws.set_paper(9)
    ws.fit_to_pages(1, 0)

    log.info("  Hoja Resumen Ejecutivo creada con diseño profesional")


# ---------------------------------------------------------------------------
# FUNCIÓN PRINCIPAL
# ---------------------------------------------------------------------------

def generar_reporte_visual() -> str | None:
    """Generar reporte por administradora + categoría + fondo + variaciones."""
    log.info("=" * 70)
    log.info("REPORTE VISUAL — Admin → Categoría → Fondo Individual")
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

    # --- Cargar características CSV (nuevo: nombres completos + datos) ---
    df_caract = cargar_caracteristicas_csv(OUTPUT_DIR)
    mapeo_nombre_fondo = {}   # RUC → nombre corto del fondo
    mapeo_permanencia = {}    # RUC → permanencia en días
    if df_caract is not None:
        for _, row_c in df_caract.iterrows():
            ruc = str(row_c.get("ruc", "")).strip()
            if not ruc:
                continue
            # Mapear categoría desde características si no está en CSV
            cat_raw = str(row_c.get("categoria_plazo", "")).strip()
            cat_mapped = MAPEO_CODIGO_CATEGORIA.get(cat_raw, cat_raw)
            if ruc not in mapeo_csv and cat_mapped in CATEGORIAS_PLAZO:
                mapeo_csv[ruc] = cat_mapped

            # Nombre del fondo
            nombre = str(row_c.get("nombre", "")).strip()
            if nombre:
                mapeo_nombre_fondo[ruc] = _nombre_corto_fondo(nombre)

            # Permanencia
            perm = row_c.get("permanencia_dias", "")
            try:
                mapeo_permanencia[ruc] = float(perm)
            except (ValueError, TypeError):
                pass

        log.info(
            f"  Características: {len(mapeo_nombre_fondo)} nombres, "
            f"{len(mapeo_permanencia)} permanencias, "
            f"{len(mapeo_csv)} categorías totales"
        )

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

        col_fecha = None
        for c in df.columns:
            if "fecha" in c.lower():
                col_fecha = c
                break
        if col_fecha is None:
            log.warning(f"Sin columna de fecha en '{hoja}'")
            continue

        col_pat = buscar_columna_metrica(list(df.columns), KW_PATRIMONIO)
        if col_pat:
            log.info(f"  Columna patrimonio: '{col_pat}'")
        else:
            log.warning(f"  No se encontro columna de patrimonio en '{hoja}'")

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

        if col_pat is None and col_par is None:
            log.warning(f"Sin metricas utiles en '{hoja}'. Saltando.")
            continue

        df["RUC"] = df["ARCHIVO_ORIGEN"].apply(extraer_ruc_de_archivo)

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

        df["GRUPO_ADMIN"] = df["ADMIN_ORIG"].apply(clasificar_administradora)

        df["CATEGORIA"] = df.apply(
            lambda row: clasificar_fondo(
                row.get("RUC", ""),
                row.get("NOMBRE_FONDO", ""),
                mapeo_csv,
            ),
            axis=1,
        )

        # Nombre corto del fondo (prioridad: características CSV > catálogo)
        df["NOMBRE_CORTO"] = df.apply(
            lambda row: mapeo_nombre_fondo.get(
                str(row.get("RUC", "")).strip(),
                _nombre_corto_fondo(str(row.get("NOMBRE_FONDO", "")))
            ),
            axis=1,
        )

        # Log
        fondos_unicos = df["RUC"].nunique()
        log.info(f"  Fondos unicos: {fondos_unicos}")

        resultado = pd.DataFrame()
        resultado["FECHA"] = df[col_fecha]
        resultado["GRUPO_ADMIN"] = df["GRUPO_ADMIN"]
        resultado["RUC"] = df["RUC"]
        resultado["CATEGORIA"] = df["CATEGORIA"]
        resultado["NOMBRE_CORTO"] = df["NOMBRE_CORTO"]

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

    df_all = pd.concat(frames, ignore_index=True)
    total_fondos = df_all["RUC"].nunique()
    total_fechas = df_all["FECHA"].nunique()
    log.info(f"\n{'=' * 50}")
    log.info("DATOS COMBINADOS")
    log.info(f"  Filas totales: {len(df_all):,}")
    log.info(f"  Fondos unicos: {total_fondos}")
    log.info(f"  Fechas unicas: {total_fechas}")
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

            # == PIVOT POR ADMIN + CATEGORIA ==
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

            # == PIVOT POR ADMIN + CATEGORIA + FONDO INDIVIDUAL ==
            agrupado_fondo = (
                df_all
                .dropna(subset=[col_metrica])
                .groupby(["GRUPO_ADMIN", "CATEGORIA", "RUC",
                          "NOMBRE_CORTO", "FECHA"])[col_metrica]
                .sum()
                .reset_index()
            )
            pivot_fondo = agrupado_fondo.pivot_table(
                values=col_metrica,
                index=["GRUPO_ADMIN", "CATEGORIA", "RUC", "NOMBRE_CORTO"],
                columns="FECHA",
                aggfunc="sum",
            )
            if not pivot_fondo.empty:
                pivot_fondo = pivot_fondo.sort_index(axis=1)

            # Mismas fechas
            todas_fechas = pivot_admin.columns.tolist()
            if not pivot_cat.empty:
                pivot_cat = pivot_cat.reindex(columns=todas_fechas)
            if not pivot_fondo.empty:
                pivot_fondo = pivot_fondo.reindex(columns=todas_fechas)

            fechas_sorted = sorted(todas_fechas)
            fecha_ref, fecha_prev, fecha_mes_ant, fecha_anio_ant = \
                determinar_fechas_referencia(fechas_sorted)

            if es_patrimonio:
                fecha_ref_global = fecha_ref
                fecha_prev_global = fecha_prev
                todas_fechas_global = todas_fechas

            # --- Construir filas de la tabla (3 niveles) ---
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

            if ADMIN_PRINCIPAL in admins_sorted:
                admins_sorted.remove(ADMIN_PRINCIPAL)
                admins_sorted.insert(0, ADMIN_PRINCIPAL)

            log.info(f"  Orden de admins: {admins_sorted}")

            rows_list = []
            row_names = []
            row_types = []
            parent_admin_idx_map = {}  # cat/fondo_idx → admin_idx
            parent_cat_idx_map = {}    # fondo_idx → cat_idx

            for admin in admins_sorted:
                admin_row_idx = len(rows_list)
                rows_list.append(pivot_admin.loc[admin].values)
                row_names.append(admin)
                row_types.append("admin")

                # Sub-filas por categoría
                cats_to_show = list(CATEGORIAS_PLAZO)
                if (
                    not pivot_cat.empty
                    and (admin, CATEGORIA_SIN_CLASIFICAR) in pivot_cat.index
                ):
                    cats_to_show.append(CATEGORIA_SIN_CLASIFICAR)

                for cat in cats_to_show:
                    if (
                        pivot_cat.empty
                        or (admin, cat) not in pivot_cat.index
                    ):
                        continue

                    cat_row_idx = len(rows_list)
                    parent_admin_idx_map[cat_row_idx] = admin_row_idx
                    rows_list.append(
                        pivot_cat.loc[(admin, cat)].values
                    )
                    row_names.append(f"  {cat}")
                    row_types.append("categoria")

                    # Sub-sub-filas por fondo individual
                    if not pivot_fondo.empty:
                        # Fondos de esta admin + categoría
                        try:
                            fondos_en_cat = pivot_fondo.loc[admin, cat]
                        except KeyError:
                            fondos_en_cat = pd.DataFrame()

                        if isinstance(fondos_en_cat, pd.Series):
                            # Solo un fondo
                            fondos_en_cat = fondos_en_cat.to_frame().T

                        if not fondos_en_cat.empty and len(fondos_en_cat) > 0:
                            # Ordenar por valor en última fecha (desc)
                            if ultima_fecha in fondos_en_cat.columns:
                                fondos_en_cat = fondos_en_cat.sort_values(
                                    by=ultima_fecha, ascending=False
                                )

                            for idx_tuple in fondos_en_cat.index:
                                if isinstance(idx_tuple, tuple):
                                    ruc_f, nombre_f = idx_tuple
                                else:
                                    ruc_f = idx_tuple
                                    nombre_f = mapeo_nombre_fondo.get(
                                        str(ruc_f), str(ruc_f)
                                    )

                                fondo_row_idx = len(rows_list)
                                parent_admin_idx_map[fondo_row_idx] = admin_row_idx
                                parent_cat_idx_map[fondo_row_idx] = cat_row_idx

                                fondo_vals = fondos_en_cat.loc[idx_tuple].values
                                rows_list.append(fondo_vals)

                                # Nombre con permanencia
                                perm = mapeo_permanencia.get(str(ruc_f).strip(), None)
                                perm_str = ""
                                if perm is not None:
                                    if perm < 30:
                                        perm_str = f" ({int(perm)}d)"
                                    elif perm < 365:
                                        perm_str = f" ({int(perm)}d)"
                                    else:
                                        anios = perm / 365
                                        if anios == int(anios):
                                            perm_str = f" ({int(anios)}a)"
                                        else:
                                            perm_str = f" ({anios:.1f}a)"

                                label = f"    · {nombre_f}{perm_str}"
                                row_names.append(label)
                                row_types.append("fondo")

            # TOTAL FONDOS
            total_values = pivot_admin.sum(axis=0).values
            rows_list.append(total_values)
            row_names.append("TOTAL FONDOS")
            row_types.append("total")

            if not rows_list:
                log.warning(f"  Sin datos para '{nombre_hoja}'")
                continue

            df_final = pd.DataFrame(
                rows_list,
                columns=todas_fechas,
                index=row_names,
            )
            n_fechas = len(todas_fechas)

            log.info(
                f"  Tabla base: {df_final.shape[0]} filas x "
                f"{n_fechas} fechas "
                f"(admin: {sum(1 for t in row_types if t == 'admin')}, "
                f"cat: {sum(1 for t in row_types if t == 'categoria')}, "
                f"fondo: {sum(1 for t in row_types if t == 'fondo')}, "
                f"total: {sum(1 for t in row_types if t == 'total')})"
            )

            # ========================================================
            # COLUMNAS EXTRA: VARIACIONES + MARKET SHARE
            # ========================================================
            extra_headers = []

            def _add_variation(fr, fp, label_short):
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
                elif tipo == "fondo":
                    # % del fondo dentro de su categoría padre
                    cat_idx = parent_cat_idx_map.get(i)
                    if cat_idx is not None:
                        cat_val = df_final.iloc[cat_idx][fecha_ref]
                        if pd.notna(cat_val) and cat_val != 0:
                            ms_values.append(ref_val / cat_val)
                        else:
                            ms_values.append(np.nan)
                    else:
                        ms_values.append(np.nan)
                elif tipo == "categoria":
                    # % de la categoría dentro de su admin padre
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
                    # admin: market share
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

            formatear_hoja_admin(
                writer, nombre_hoja_limpio, df_final, es_patrimonio,
                row_types, n_fechas, extra_headers, parent_admin_idx_map,
                header_offset=ENCABEZADO_FILAS,
            )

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
                    "CSV de características",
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
                    "Sí" if df_caract is not None else "No disponible",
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
                "REPORTE VISUAL — Admin → Categoría → Fondo Individual",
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
                        # Listar nombres de fondos
                        nombres = []
                        for _, fondo_row in fondos_cat.iterrows():
                            nc = fondo_row.get("NOMBRE_CORTO", "")
                            if nc:
                                nombres.append(nc)
                        nombres_str = ", ".join(nombres) if nombres else ""
                        ws_info.write(
                            row_curr, 0, f"  {cat}", fmt_cat_det,
                        )
                        ws_info.write(
                            row_curr, 1,
                            f"{len(fondos_cat)} fondos: {nombres_str}",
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
                    "Clasificación por días de permanencia del fondo: <30, "
                    "30-90, 90-180, 180-361, >361, Cotizado, Colectivo. "
                    "Fuente: caracteristicas_fondos.csv (scraping SCVS).",
                ),
                (
                    "Desagregación por fondo",
                    "Cada administradora muestra sus categorías de plazo, "
                    "y dentro de cada categoría los fondos individuales "
                    "(colapsados por defecto — expandir con +). "
                    "El nombre muestra la permanencia en días/años.",
                ),
                (
                    "Var Día / Var Día %",
                    "Variación diaria: fecha referencia vs día anterior.",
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
                    "% Part. (Categoría)",
                    "Concentración: patrimonio categoría / total admin.",
                ),
                (
                    "% Part. (Fondo)",
                    "Peso del fondo dentro de su categoría.",
                ),
                (
                    "TOTAL FONDOS",
                    "Suma de TODOS los fondos del mercado.",
                ),
                (
                    "Resumen Ejecutivo",
                    "KPI Cards + Market Share + Composición por Categoría "
                    "+ Variación Diaria con gráficos.",
                ),
                (
                    "Sin Clasificar",
                    "Fondos sin permanencia detectada. Verificar en SCVS.",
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
