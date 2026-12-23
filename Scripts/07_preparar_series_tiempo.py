#!/usr/bin/env python3
"""07_preparar_series_tiempo.py — Preparación de datos para Series de Tiempo.

Lee el CONSOLIDADO_resumen_diario_*.xlsx y genera un dataset limpio
en formato long (panel data) listo para modelado de series de tiempo.

ENTRADA:
  - BDD Final/resumen_diario/CONSOLIDADO_resumen_diario_*.xlsx
  - BDD Final/resumen_diario/fondos_vigentes.csv  (catálogo)
  - data/caracteristicas/caracteristicas_fondos.xlsx (clasificación)

SALIDA:
  - BDD Final/resumen_diario/series_tiempo_fondos.parquet
  - BDD Final/resumen_diario/series_tiempo_fondos.csv  (fallback)
  - BDD Final/resumen_diario/metadata_fondos.csv  (catálogo estático)

ESTRUCTURA DEL DATASET:
  Cada fila = un fondo en un día (panel data / long format).
  Columnas:
    FECHA            datetime64  — fecha de observación
    ADMINISTRADORA   str         — nombre normalizado de la administradora
    RUC              str         — identificador único del fondo
    NOMBRE_FONDO     str         — nombre corto del fondo
    CATEGORIA        str         — categoría de plazo (7 estándar)
    PATRIMONIO       float64     — valor del patrimonio en USD
    PARTICIPES       float64     — número de partícipes
    DIA_SEMANA       int8        — 0=Lun ... 4=Vie (SCVS no opera fines de semana)
    MES              int8        — 1-12
    ANIO             int16       — año
    DIA_ANIO         int16       — día del año (1-366)

USO EN R:
  library(arrow); library(data.table)
  dt <- as.data.table(read_parquet("series_tiempo_fondos.parquet"))
  dt[ADMINISTRADORA == "FIDEVAL", .(pat = sum(PATRIMONIO)), by = FECHA]

USO EN PYTHON:
  import pandas as pd
  df = pd.read_parquet("series_tiempo_fondos.parquet")
  df.groupby(["FECHA", "ADMINISTRADORA"])["PATRIMONIO"].sum()
"""

from __future__ import annotations

import logging
import re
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
log = logging.getLogger("series_tiempo")

SCRIPT_DIR = Path(__file__).resolve().parent
BASE_DIR   = SCRIPT_DIR.parent
OUTPUT_DIR = BASE_DIR / "BDD Final" / "resumen_diario"

HOJAS_EXCLUIR = {
    "PORTADA", "INFO", "RESUMEN", "METADATA", "CONFIG", "NOTAS",
    "TEMPLATE", "INSTRUCCIONES",
}

# --- Categorías de plazo estandarizadas ---
CATEGORIAS_PLAZO = [
    "Menos de 30 días",
    "30 a 90 días",
    "90 a 180 días",
    "180 a 361 días",
    "Más de 361 días",
    "Fondo Cotizado",
    "Fondo Colectivo",
]
CATEGORIA_DEFAULT = "Más de 361 días"

MAPEO_CODIGO_CATEGORIA = {
    "<30_DIAS":        "Menos de 30 días",
    "30_90":           "30 a 90 días",
    "90_180":          "90 a 180 días",
    "180_361":         "180 a 361 días",
    ">361_DIAS":       "Más de 361 días",
    "FONDO_COTIZADO":  "Fondo Cotizado",
    "FONDO_COLECTIVO": "Fondo Colectivo",
}

# Palabras clave para detectar columnas
KW_PATRIMONIO = ["patrimonio", "valor_total", "total_patrimonio", "monto"]
KW_PARTICIPES = ["participe", "partícipe", "aportante", "num_participes",
                 "numero_participes", "participes"]
KW_PARTICIPES_EXCLUIR = ["vari", "diferencia", "%", "pct", "nuevos",
                         "anteriores", "retiro"]

# Factor de conversión de unidad de permanencia a días
_FACTOR_DIAS = {
    "DIA": 1, "DIAS": 1, "DÍA": 1, "DÍAS": 1,
    "SEMANA": 7, "SEMANAS": 7,
    "MES": 1, "MESES": 1,     # Portal SCVS almacena Cant. ya en días para MES
    "AÑO": 365, "AÑOS": 365, "ANO": 365, "ANOS": 365,
}


# ===========================================================================
# FUNCIONES DE LECTURA (reutilizadas de 04_reporte_visual.py)
# ===========================================================================

def encontrar_consolidado(directorio: Path) -> Path | None:
    candidatos = sorted(
        directorio.glob("CONSOLIDADO_resumen_diario_*.xlsx"),
        key=lambda p: p.stat().st_mtime, reverse=True,
    )
    return candidatos[0] if candidatos else None


def cargar_catalogo(directorio: Path) -> pd.DataFrame | None:
    ruta = directorio / "fondos_vigentes.csv"
    if not ruta.exists():
        return None
    df = pd.read_csv(ruta, dtype=str)
    log.info(f"  Catálogo cargado: {len(df)} registros")
    return df


def encontrar_col_nombre_fondo(catalogo: pd.DataFrame) -> str | None:
    for c in catalogo.columns:
        cl = c.lower()
        if "nombre" in cl and "fondo" in cl:
            return c
        if cl in ("nombre_fondo", "fondo", "nombre"):
            return c
    for c in catalogo.columns:
        if catalogo[c].dtype == object:
            if catalogo[c].astype(str).str.len().mean() > 30:
                return c
    return None


def extraer_ruc_de_archivo(nombre_archivo: str) -> str:
    if not isinstance(nombre_archivo, str) or not nombre_archivo.strip():
        return ""
    name = nombre_archivo.strip()
    if name.lower() in ("nan", "none", ""):
        return ""
    for ext in (".xlsx", ".csv", ".xls"):
        if name.lower().endswith(ext):
            name = name[: -len(ext)]
            break
    if name.lower().startswith("rd_"):
        return name[3:]
    parts = name.split("_")
    for p in parts:
        if len(p) >= 10 and p.isdigit():
            return p
    return name


def buscar_columna_metrica(columnas, keywords, excluir=None):
    for c in columnas:
        cl = c.lower().strip()
        if excluir and any(e in cl for e in excluir):
            continue
        if any(k in cl for k in keywords):
            return c
    return None


def _limpiar_nombre_admin(nombre_upper: str) -> str:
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
    if ("ATLANT" in nombre_upper or "ATLÁNTIDA" in nombre_upper
            or "FIDUTLAN" in nombre_upper):
        return "FIDUTLAN"
    if "ZION" in nombre_upper:
        return "ZION"
    if "FUTURA" in nombre_upper or "FUTURFID" in nombre_upper:
        return "FUTURA"
    if "FINNOVARE" in nombre_upper:
        return "FINNOVARE"
    return nombre_upper[:30]


def clasificar_administradora(nombre_admin: str) -> str:
    if not isinstance(nombre_admin, str):
        return "OTROS"
    return _limpiar_nombre_admin(nombre_admin.upper().strip())


def _nombre_corto_fondo(nombre_fondo: str) -> str:
    if not isinstance(nombre_fondo, str) or not nombre_fondo.strip():
        return "(sin nombre)"
    n = nombre_fondo.strip()
    for prefijo in [
        "FONDO ADMINISTRADO DE INVERSION",
        "FONDO ADMINISTRADO DE INVERSIÓN",
        "FONDO DE INVERSION ADMINISTRADO",
        "FONDO DE INVERSIÓN ADMINISTRADO",
        "FONDO DE INVERSION COLECTIVO",
        "FONDO DE INVERSIÓN COLECTIVO",
        "FONDO COLECTIVO DE INVERSION",
        "FONDO COLECTIVO DE INVERSIÓN",
        "FONDOS DE INVERSION COLECTIVO",
        "FONDO DE INVERSION COTIZADO",
        "FONDO DE INVERSIÓN COTIZADO",
        "FONDO DE INVERSION",
        "FONDO DE INVERSIÓN",
    ]:
        if n.upper().startswith(prefijo):
            n = n[len(prefijo):].strip()
            if n and n[0] in ("'", '"'):
                n = n[1:]
            if n and n[-1] in ("'", '"'):
                n = n[:-1]
            break
    if n.isupper():
        n = n.title()
    return n.strip() if n.strip() else "(sin nombre)"


# ===========================================================================
# LECTURA DEL CONSOLIDADO
# ===========================================================================

def _es_fila_header(df_raw, fila_idx):
    ncols = df_raw.shape[1]
    vals = []
    for j in range(ncols):
        v = str(df_raw.iloc[fila_idx, j]).strip()
        if v.lower() in ("nan", "none", ""):
            vals.append("")
        else:
            vals.append(v)
    non_empty = [v for v in vals if v]
    if len(non_empty) < 3:
        return False
    if any(len(v) > 50 for v in non_empty):
        return False
    if not any("fecha" in v.lower() for v in non_empty):
        return False
    return True


def leer_hoja_consolidado(ruta: Path, nombre_hoja: str) -> pd.DataFrame | None:
    try:
        df_raw = pd.read_excel(ruta, sheet_name=nombre_hoja, header=None,
                               engine="openpyxl")
    except Exception as e:
        log.warning(f"  Error leyendo hoja '{nombre_hoja}': {e}")
        return None
    if df_raw.empty:
        return None

    header_row = None
    max_check = min(15, len(df_raw))
    for i in range(max_check):
        if _es_fila_header(df_raw, i):
            header_row = i
            break

    if header_row is None:
        log.info(f"  Hoja '{nombre_hoja}': sin fila header detectada")
        return None

    log.info(f"  Hoja '{nombre_hoja}': header en fila {header_row}")
    df = pd.read_excel(ruta, sheet_name=nombre_hoja, header=header_row,
                       engine="openpyxl")
    df.columns = [str(c).strip() for c in df.columns]
    df = df.dropna(how="all")
    return df if len(df) > 0 else None


# ===========================================================================
# CLASIFICACIÓN DE FONDOS
# ===========================================================================

def cargar_caracteristicas_xlsx() -> tuple:
    """Cargar clasificación desde el XLSX de características (script 05/06).

    El XLSX tiene una pestaña por administradora. Cada pestaña tiene
    header en fila ~4 con columnas: Fondo, Tipo, Categoría, ..., RUC.

    Usa openpyxl directo (igual que script 04) porque el header no está
    en fila 0 y pandas no lo detecta bien.

    Retorna (mapeo_ruc_cat, mapeo_ruc_nombre, mapeo_ruc_perm).
    """
    mapeo_cat = {}
    mapeo_nombre = {}
    mapeo_perm = {}

    # Buscar XLSX de características
    xlsx_paths = [
        BASE_DIR / "data" / "caracteristicas" / "caracteristicas_fondos.xlsx",
        OUTPUT_DIR / "caracteristicas_fondos.xlsx",
    ]
    xlsx_path = None
    for p in xlsx_paths:
        if p.exists():
            xlsx_path = p
            break

    if xlsx_path is None:
        log.info("  No se encontró XLSX de características")
        return mapeo_cat, mapeo_nombre, mapeo_perm

    log.info(f"  Leyendo características: {xlsx_path.name}")
    try:
        import openpyxl
        wb = openpyxl.load_workbook(xlsx_path, data_only=True, read_only=True)
    except Exception as e:
        log.warning(f"  Error abriendo XLSX características: {e}")
        return mapeo_cat, mapeo_nombre, mapeo_perm

    hojas_skip = {"RESUMEN", "TEMPLATE", "INSTRUCCIONES", "INFO", "METADATA"}
    n_fondos = 0

    for sheet_name in wb.sheetnames:
        if sheet_name.upper() in hojas_skip:
            continue

        ws = wb[sheet_name]
        # Buscar fila de header (contiene "Fondo" en columna A)
        header_row = None
        for r in range(1, min(10, ws.max_row + 1)):
            val = ws.cell(row=r, column=1).value
            if val and str(val).strip().lower() == "fondo":
                header_row = r
                break
        if header_row is None:
            continue

        # Mapear columnas por nombre
        col_map = {}
        for c in range(1, ws.max_column + 1):
            val = ws.cell(row=header_row, column=c).value
            if val:
                col_map[str(val).strip().lower().replace("\n", " ")] = c

        col_fondo = col_map.get("fondo")
        col_ruc = col_map.get("ruc")
        col_tipo = col_map.get("tipo")

        # Buscar columnas de permanencia
        col_perm_dias = None
        col_perm_cant = None
        col_perm_unidad = None
        for k, v in col_map.items():
            kl = k.lower()
            if "perm" in kl and ("día" in kl or "dia" in kl):
                col_perm_dias = v
            elif "perm" in kl and "cant" in kl:
                col_perm_cant = v
            elif "perm" in kl and "unidad" in kl:
                col_perm_unidad = v

        if col_ruc is None:
            continue

        # Leer cada fondo
        for r in range(header_row + 1, ws.max_row + 1):
            ruc_val = ws.cell(row=r, column=col_ruc).value
            if not ruc_val:
                continue
            ruc = str(ruc_val).strip()
            if ruc.endswith(".0"):
                ruc = ruc[:-2]
            if not ruc or ruc.lower() in ("none", "nan", "ruc"):
                continue

            n_fondos += 1

            # Nombre
            if col_fondo:
                v = ws.cell(row=r, column=col_fondo).value
                if v:
                    mapeo_nombre[ruc] = _nombre_corto_fondo(str(v).strip())

            # Tipo de fondo
            tipo_val = ""
            if col_tipo:
                v = ws.cell(row=r, column=col_tipo).value
                if v:
                    tipo_val = str(v).upper().strip()

            if "COTIZADO" in tipo_val:
                mapeo_cat[ruc] = "Fondo Cotizado"
                continue
            if "COLECTIVO" in tipo_val:
                mapeo_cat[ruc] = "Fondo Colectivo"
                continue

            # Permanencia → días
            perm_dias = None

            # Prioridad 1: Perm.(Días) directo
            if col_perm_dias:
                try:
                    pd_val = float(
                        ws.cell(row=r, column=col_perm_dias).value or 0)
                    if pd_val > 0:
                        perm_dias = pd_val
                except (ValueError, TypeError):
                    pass

            # Prioridad 2: Perm.(Cant.) × factor
            if perm_dias is None and col_perm_cant:
                try:
                    cant = float(
                        ws.cell(row=r, column=col_perm_cant).value or 0)
                    unidad = ""
                    if col_perm_unidad:
                        unidad = str(
                            ws.cell(row=r, column=col_perm_unidad).value or ""
                        ).strip().upper()
                    if cant > 0:
                        if "AÑO" in unidad or "ANO" in unidad:
                            perm_dias = cant * 365
                        elif "SEMANA" in unidad:
                            perm_dias = cant * 7
                        else:
                            # MES y DIA: Cant. ya es días en el portal
                            perm_dias = cant
                except (ValueError, TypeError):
                    pass

            if perm_dias is not None and perm_dias > 0:
                mapeo_perm[ruc] = perm_dias
                mapeo_cat[ruc] = _clasificar_por_dias(perm_dias)
            else:
                mapeo_cat[ruc] = CATEGORIA_DEFAULT

    try:
        wb.close()
    except Exception:
        pass

    log.info(f"  Características: {n_fondos} fondos leídos, "
             f"{len(mapeo_cat)} clasificados")
    return mapeo_cat, mapeo_nombre, mapeo_perm


def _clasificar_por_dias(dias: float) -> str:
    """Clasificar por permanencia en días (fronteras estrictas <)."""
    if dias < 30:
        return "Menos de 30 días"
    elif dias < 90:
        return "30 a 90 días"
    elif dias < 180:
        return "90 a 180 días"
    elif dias < 360:
        return "180 a 361 días"
    else:
        return "Más de 361 días"


def clasificar_fondo(ruc, nombre_fondo, mapeo_caract, mapeo_csv=None):
    """Clasificar un fondo por categoría de plazo.

    Prioridad: mapeo_caract (permanencia) → mapeo_csv → nombre → default.
    """
    ruc_s = str(ruc).strip()

    # 1. Características (permanencia_dias)
    if mapeo_caract and ruc_s in mapeo_caract:
        return mapeo_caract[ruc_s]

    # 2. CSV de clasificación
    if mapeo_csv and ruc_s in mapeo_csv:
        return mapeo_csv[ruc_s]

    # 3. Por nombre
    nombre_up = str(nombre_fondo).upper() if nombre_fondo else ""
    if "COTIZADO" in nombre_up or "ETF" in nombre_up:
        return "Fondo Cotizado"
    if "COLECTIVO" in nombre_up:
        return "Fondo Colectivo"

    return CATEGORIA_DEFAULT


def cargar_clasificacion_csv(directorio: Path | None) -> dict:
    """Cargar clasificación desde CSV (fallback)."""
    mapeo = {}
    csv_path = OUTPUT_DIR / "clasificacion_fondos_plazo.csv"
    if not csv_path.exists():
        return mapeo
    try:
        df = pd.read_csv(csv_path, dtype=str)
        col_ruc = None
        col_cat = None
        for c in df.columns:
            cl = c.lower().strip()
            if cl == "ruc":
                col_ruc = c
            elif "categ" in cl or "clasif" in cl:
                col_cat = c
        if col_ruc and col_cat:
            for _, row in df.iterrows():
                ruc = str(row[col_ruc]).strip()
                cat_code = str(row[col_cat]).strip()
                cat = MAPEO_CODIGO_CATEGORIA.get(cat_code, cat_code)
                if cat in CATEGORIAS_PLAZO:
                    mapeo[ruc] = cat
            log.info(f"  CSV clasificación: {len(mapeo)} fondos")
    except Exception as e:
        log.warning(f"  Error leyendo CSV clasificación: {e}")
    return mapeo


# ===========================================================================
# CONSTRUCCIÓN DEL DATASET DE SERIES DE TIEMPO
# ===========================================================================

def construir_panel_data() -> pd.DataFrame | None:
    """Leer consolidado y generar panel data en formato long."""
    log.info("=" * 70)
    log.info("PREPARACIÓN DE SERIES DE TIEMPO")
    log.info("=" * 70)

    # --- Localizar consolidado ---
    consolidado_path = encontrar_consolidado(OUTPUT_DIR)
    if consolidado_path is None:
        log.error(f"No se encontró CONSOLIDADO en {OUTPUT_DIR}")
        return None
    log.info(f"Consolidado: {consolidado_path.name}")

    # --- Catálogo de fondos ---
    catalogo = cargar_catalogo(OUTPUT_DIR)
    col_nombre_fondo = encontrar_col_nombre_fondo(catalogo) if catalogo is not None else None

    # --- Clasificación ---
    mapeo_csv_clasif = cargar_clasificacion_csv(None)
    mapeo_caract, mapeo_nombre_xlsx, mapeo_perm = cargar_caracteristicas_xlsx()

    # --- Leer hojas del consolidado ---
    xls = pd.ExcelFile(consolidado_path, engine="openpyxl")
    hojas_datos = [h for h in xls.sheet_names if h.upper() not in HOJAS_EXCLUIR]
    log.info(f"Hojas datos: {hojas_datos}")

    if not hojas_datos:
        log.error("Sin hojas de datos")
        return None

    frames = []
    for hoja in hojas_datos:
        df = leer_hoja_consolidado(consolidado_path, hoja)
        if df is None:
            log.info(f"  Hoja '{hoja}': omitida")
            continue

        # Columna de fecha
        col_fecha = None
        for c in df.columns:
            if "fecha" in c.lower():
                col_fecha = c
                break
        if col_fecha is None:
            continue

        # Columnas de métricas
        col_pat = buscar_columna_metrica(list(df.columns), KW_PATRIMONIO)
        col_par = buscar_columna_metrica(list(df.columns), KW_PARTICIPES,
                                         excluir=KW_PARTICIPES_EXCLUIR)
        if col_par is None:
            col_par = buscar_columna_metrica(list(df.columns), KW_PARTICIPES)
        if col_pat is None and col_par is None:
            continue

        log.info(f"  Hoja '{hoja}': {len(df)} filas, "
                 f"patrimonio='{col_pat}', participes='{col_par}', "
                 f"cols: {list(df.columns)}")

        # RUC — búsqueda dinámica de la columna
        # El consolidado NO tiene columna "ARCHIVO_ORIGEN": la primera
        # columna se nombra con el primer archivo (ej: rd_0993373009001.xlsx)
        # y sus valores son los nombres de archivo de cada fondo.
        import re as _re
        col_archivo = None
        col_ruc_directo = None
        _pat_rd = _re.compile(r"^rd_\d+\.xlsx$", _re.IGNORECASE)

        for c in df.columns:
            cl = c.lower().strip()
            # 1. Columna explícita ARCHIVO_ORIGEN
            if "archivo" in cl and "origen" in cl:
                col_archivo = c
                break
            if cl == "archivo_origen":
                col_archivo = c
                break
            # 2. Columna cuyo NOMBRE es un archivo rd_*.xlsx
            #    (el consolidado nombra la columna con el 1er archivo)
            if _pat_rd.match(c.strip()):
                col_archivo = c
                break
        # 3. Si no encontró archivo, buscar RUC directo
        if col_archivo is None:
            for c in df.columns:
                cl = c.lower().strip()
                if cl in ("ruc", "ruc_fondo"):
                    col_ruc_directo = c
                    break

        # 4. Si ninguna por nombre, buscar por VALORES rd_*.xlsx
        if col_archivo is None and col_ruc_directo is None:
            for c in df.columns:
                sample = df[c].dropna().head(10).astype(str)
                if sample.str.match(r"^rd_\d+\.xlsx$",
                                    case=False).sum() >= 3:
                    col_archivo = c
                    break

        if col_archivo:
            df["RUC"] = (df[col_archivo].astype(str)
                         .apply(extraer_ruc_de_archivo))
            log.info(f"  Hoja '{hoja}': RUC extraído de col "
                     f"'{col_archivo}'")
        elif col_ruc_directo:
            df["RUC"] = df[col_ruc_directo].astype(str).str.strip()
            log.info(f"  Hoja '{hoja}': RUC directo de "
                     f"'{col_ruc_directo}'")
        else:
            # 5. Fallback: columna con valores tipo RUC (13 dígitos)
            col_ruc_guess = None
            for c in df.columns:
                sample = df[c].dropna().head(10).astype(str)
                if sample.str.match(r"^\d{10,13}$").sum() >= 3:
                    col_ruc_guess = c
                    break
            if col_ruc_guess:
                df["RUC"] = (df[col_ruc_guess].astype(str)
                             .str.strip())
                log.info(f"  Hoja '{hoja}': RUC inferido de "
                         f"'{col_ruc_guess}'")
            else:
                log.warning(f"  Hoja '{hoja}': SIN columna de archivo "
                            f"ni RUC → omitida")
                continue

        # Merge con catálogo
        if catalogo is not None and "ruc" in catalogo.columns:
            cols_cat = ["ruc"]
            rename = {"ruc": "RUC"}
            if "administradora" in catalogo.columns:
                cols_cat.append("administradora")
                rename["administradora"] = "ADMIN_ORIG"
            if col_nombre_fondo and col_nombre_fondo in catalogo.columns:
                cols_cat.append(col_nombre_fondo)
                rename[col_nombre_fondo] = "NOMBRE_FONDO_ORIG"
            cat = (catalogo[cols_cat].copy()
                   .rename(columns=rename)
                   .drop_duplicates("RUC"))
            df = df.merge(cat, on="RUC", how="left")
            df["ADMIN_ORIG"] = df.get("ADMIN_ORIG",
                                       pd.Series("Sin info")).fillna("Sin info")
            df["NOMBRE_FONDO_ORIG"] = df.get("NOMBRE_FONDO_ORIG",
                                              pd.Series("")).fillna("")
        else:
            df["ADMIN_ORIG"] = "Sin catalogo"
            df["NOMBRE_FONDO_ORIG"] = ""

        # Normalizar administradora
        df["ADMINISTRADORA"] = df["ADMIN_ORIG"].apply(clasificar_administradora)

        # Clasificar fondo
        df["CATEGORIA"] = df.apply(
            lambda r: clasificar_fondo(
                r.get("RUC", ""), r.get("NOMBRE_FONDO_ORIG", ""),
                mapeo_caract, mapeo_csv_clasif),
            axis=1)

        # Nombre corto
        df["NOMBRE_FONDO"] = df.apply(
            lambda r: mapeo_nombre_xlsx.get(
                str(r.get("RUC", "")).strip(),
                _nombre_corto_fondo(str(r.get("NOMBRE_FONDO_ORIG", "")))),
            axis=1)

        # Construir resultado
        resultado = pd.DataFrame()
        resultado["FECHA"] = pd.to_datetime(df[col_fecha], errors="coerce")
        resultado["ADMINISTRADORA"] = df["ADMINISTRADORA"]
        resultado["RUC"] = df["RUC"]
        resultado["NOMBRE_FONDO"] = df["NOMBRE_FONDO"]
        resultado["CATEGORIA"] = df["CATEGORIA"]
        if col_pat:
            resultado["PATRIMONIO"] = pd.to_numeric(df[col_pat], errors="coerce")
        if col_par:
            resultado["PARTICIPES"] = pd.to_numeric(df[col_par], errors="coerce")

        frames.append(resultado)

    if not frames:
        log.error("Sin datos")
        return None

    # --- Consolidar ---
    df_all = pd.concat(frames, ignore_index=True)

    # Eliminar filas sin fecha
    df_all = df_all.dropna(subset=["FECHA"])

    # Filtrar SIN INFO
    df_all = df_all[df_all["ADMINISTRADORA"].str.upper() != "SIN INFO"].copy()

    # Asegurar columnas existen
    if "PATRIMONIO" not in df_all.columns:
        df_all["PATRIMONIO"] = np.nan
    if "PARTICIPES" not in df_all.columns:
        df_all["PARTICIPES"] = np.nan

    # --- Agregar campos temporales para análisis ---
    df_all["DIA_SEMANA"] = df_all["FECHA"].dt.dayofweek.astype("int8")
    df_all["MES"] = df_all["FECHA"].dt.month.astype("int8")
    df_all["ANIO"] = df_all["FECHA"].dt.year.astype("int16")
    df_all["DIA_ANIO"] = df_all["FECHA"].dt.dayofyear.astype("int16")

    # --- Ordenar: por fecha, luego administradora, luego fondo ---
    df_all = df_all.sort_values(
        ["FECHA", "ADMINISTRADORA", "RUC"]
    ).reset_index(drop=True)

    # --- Validaciones y limpieza ---
    # Eliminar duplicados exactos (misma fecha + RUC)
    n_antes = len(df_all)
    df_all = df_all.drop_duplicates(subset=["FECHA", "RUC"], keep="last")
    n_dupes = n_antes - len(df_all)
    if n_dupes > 0:
        log.info(f"  Eliminados {n_dupes} duplicados (FECHA + RUC)")

    # Eliminar patrimonio negativo o cero (datos erróneos)
    mask_valid = (df_all["PATRIMONIO"] > 0) | df_all["PATRIMONIO"].isna()
    n_invalid = (~mask_valid).sum()
    if n_invalid > 0:
        log.warning(f"  {n_invalid} filas con patrimonio <= 0 eliminadas")
        df_all = df_all[mask_valid].copy()

    return df_all


def generar_metadata(df: pd.DataFrame) -> pd.DataFrame:
    """Generar catálogo estático de fondos (una fila por fondo)."""
    # Tomar la información más reciente de cada fondo
    ultima_fecha = df.groupby("RUC")["FECHA"].max().reset_index()
    ultima_fecha.columns = ["RUC", "ULTIMA_FECHA"]

    primera_fecha = df.groupby("RUC")["FECHA"].min().reset_index()
    primera_fecha.columns = ["RUC", "PRIMERA_FECHA"]

    n_obs = df.groupby("RUC")["FECHA"].count().reset_index()
    n_obs.columns = ["RUC", "N_OBSERVACIONES"]

    # Info base del fondo (última observación)
    df_ult = df.merge(ultima_fecha, left_on=["RUC", "FECHA"],
                      right_on=["RUC", "ULTIMA_FECHA"])

    meta = df_ult[["RUC", "ADMINISTRADORA", "NOMBRE_FONDO", "CATEGORIA"]
                  ].drop_duplicates("RUC")
    meta = meta.merge(primera_fecha, on="RUC", how="left")
    meta = meta.merge(ultima_fecha, on="RUC", how="left")
    meta = meta.merge(n_obs, on="RUC", how="left")

    # Patrimonio promedio
    pat_avg = (df.groupby("RUC")["PATRIMONIO"]
               .mean().reset_index()
               .rename(columns={"PATRIMONIO": "PATRIMONIO_PROMEDIO"}))
    meta = meta.merge(pat_avg, on="RUC", how="left")

    # Patrimonio último
    pat_ult = df_ult[["RUC", "PATRIMONIO"]].rename(
        columns={"PATRIMONIO": "PATRIMONIO_ULTIMO"})
    meta = meta.merge(pat_ult, on="RUC", how="left")

    meta = meta.sort_values(["ADMINISTRADORA", "PATRIMONIO_ULTIMO"],
                            ascending=[True, False])
    return meta.reset_index(drop=True)


# ===========================================================================
# EXPORTACIÓN
# ===========================================================================

def exportar_datos(df: pd.DataFrame, metadata: pd.DataFrame):
    """Exportar panel data y metadata."""
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    # --- 1. Parquet (preferido: compacto, tipado, rápido) ---
    parquet_path = OUTPUT_DIR / "series_tiempo_fondos.parquet"
    try:
        df.to_parquet(parquet_path, index=False, engine="pyarrow")
        size_mb = parquet_path.stat().st_size / (1024 * 1024)
        log.info(f"  ✓ Parquet: {parquet_path.name} ({size_mb:.1f} MB)")
    except ImportError:
        log.warning("  pyarrow no disponible, usando fastparquet...")
        try:
            df.to_parquet(parquet_path, index=False, engine="fastparquet")
            size_mb = parquet_path.stat().st_size / (1024 * 1024)
            log.info(f"  ✓ Parquet (fastparquet): {parquet_path.name} "
                     f"({size_mb:.1f} MB)")
        except ImportError:
            log.warning("  Sin motor parquet, exportando solo CSV")
            parquet_path = None

    # --- 2. CSV (fallback universal) ---
    csv_path = OUTPUT_DIR / "series_tiempo_fondos.csv"
    df.to_csv(csv_path, index=False, encoding="utf-8-sig")
    size_mb = csv_path.stat().st_size / (1024 * 1024)
    log.info(f"  ✓ CSV: {csv_path.name} ({size_mb:.1f} MB)")

    # --- 3. Metadata ---
    meta_path = OUTPUT_DIR / "metadata_fondos.csv"
    metadata.to_csv(meta_path, index=False, encoding="utf-8-sig")
    log.info(f"  ✓ Metadata: {meta_path.name} ({len(metadata)} fondos)")

    return parquet_path or csv_path


# ===========================================================================
# RESUMEN ESTADÍSTICO
# ===========================================================================

def imprimir_resumen(df: pd.DataFrame):
    """Imprimir resumen del dataset generado."""
    log.info("")
    log.info("=" * 70)
    log.info("RESUMEN DEL DATASET")
    log.info("=" * 70)

    n_filas = len(df)
    n_fondos = df["RUC"].nunique()
    n_admins = df["ADMINISTRADORA"].nunique()
    n_fechas = df["FECHA"].nunique()
    fecha_min = df["FECHA"].min()
    fecha_max = df["FECHA"].max()

    log.info(f"  Filas totales:     {n_filas:>10,}")
    log.info(f"  Fondos únicos:     {n_fondos:>10}")
    log.info(f"  Administradoras:   {n_admins:>10}")
    log.info(f"  Fechas únicas:     {n_fechas:>10}")
    log.info(f"  Rango temporal:    {fecha_min.strftime('%d/%m/%Y')} → "
             f"{fecha_max.strftime('%d/%m/%Y')}")

    # Patrimonio total último día
    ult_fecha = df["FECHA"].max()
    pat_total = df[df["FECHA"] == ult_fecha]["PATRIMONIO"].sum()
    log.info(f"  Patrimonio total:  ${pat_total:>14,.0f} "
             f"({ult_fecha.strftime('%d/%m/%Y')})")

    # Por administradora
    log.info("")
    log.info("  POR ADMINISTRADORA:")
    admin_stats = (df.groupby("ADMINISTRADORA")
                   .agg(FONDOS=("RUC", "nunique"),
                        OBSERVACIONES=("FECHA", "count"),
                        PAT_PROMEDIO=("PATRIMONIO", "mean"))
                   .sort_values("PAT_PROMEDIO", ascending=False))
    for adm, row in admin_stats.iterrows():
        log.info(f"    {adm:20s}  {int(row['FONDOS']):3d} fondos  "
                 f"{int(row['OBSERVACIONES']):6,} obs  "
                 f"${row['PAT_PROMEDIO']:>12,.0f} prom")

    # Por categoría
    log.info("")
    log.info("  POR CATEGORÍA:")
    cat_stats = (df.groupby("CATEGORIA")
                 .agg(FONDOS=("RUC", "nunique"),
                      OBSERVACIONES=("FECHA", "count"))
                 .reindex(CATEGORIAS_PLAZO, fill_value=0))
    for cat, row in cat_stats.iterrows():
        log.info(f"    {cat:22s}  {int(row['FONDOS']):3d} fondos  "
                 f"{int(row['OBSERVACIONES']):6,} obs")

    # Completitud del panel
    completitud = n_filas / (n_fondos * n_fechas) * 100 if n_fondos * n_fechas > 0 else 0
    log.info("")
    log.info(f"  Completitud panel: {completitud:.1f}% "
             f"({n_filas:,} / {n_fondos * n_fechas:,} teórico)")
    if completitud < 80:
        log.info("  ⚠ Panel desbalanceado: algunos fondos no tienen datos "
                 "todos los días")
    else:
        log.info("  ✓ Panel razonablemente completo")


# ===========================================================================
# MAIN
# ===========================================================================

def main():
    log.info("Iniciando preparación de series de tiempo...")

    # 1. Construir panel data
    df = construir_panel_data()
    if df is None or df.empty:
        log.error("No se pudo construir el dataset")
        sys.exit(1)

    # 2. Resumen estadístico
    imprimir_resumen(df)

    # 3. Metadata
    metadata = generar_metadata(df)

    # 4. Exportar
    log.info("")
    log.info("EXPORTANDO...")
    salida = exportar_datos(df, metadata)
    log.info("")
    log.info(f"✓ Dataset listo: {salida}")
    log.info("  Usar en R:  dt <- as.data.table("
             "arrow::read_parquet('series_tiempo_fondos.parquet'))")
    log.info("  Usar en Py: df = pd.read_parquet("
             "'series_tiempo_fondos.parquet')")


if __name__ == "__main__":
    main()
