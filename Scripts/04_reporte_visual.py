#!/usr/bin/env python3
"""04_reporte_visual.py — Reporte Visual de Patrimonio / Partícipes
desagregado por Administradora → Categoría de Plazo → Fondo Individual.

ENTRADA:
  - BDD Final/resumen_diario/CONSOLIDADO_resumen_diario_*.xlsx
  - BDD Final/resumen_diario/fondos_vigentes.csv  (catálogo)
  - BDD Final/resumen_diario/clasificacion_fondos_plazo.csv (opcional)
  - data/caracteristicas/caracteristicas_fondos.xlsx (productos, pestañas x admin)
  - BDD Final/resumen_diario/caracteristicas_fondos.csv (fallback productos)

SALIDA:
  - BDD Final/resumen_diario/REPORTE_VISUAL_resumen_diario_YYYYMMDD_HHMM.xlsx
    * Hoja "Patrimonio Total" — Admin → 7 Categorías → Fondos
    * Hoja "Num Participes"  — ídem
    * Hoja "Resumen Ejecutivo" — KPIs + Market Share + Composición +
      Variación Día/Mes/Año + Matriz Categoría × Admin + Market Share Matrix
    * Hoja "INFO"

CLASIFICACIÓN:
  Prioridad: permanencia_dias → nombre fondo → categoria_plazo → auto
  Las 7 categorías SIEMPRE se muestran por cada administradora.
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
log = logging.getLogger("reporte_visual")

SCRIPT_DIR = Path(__file__).resolve().parent
BASE_DIR   = SCRIPT_DIR.parent          # raíz del repositorio
OUTPUT_DIR = BASE_DIR / "BDD Final" / "resumen_diario"
LOGO_FILENAME = "logo_fideval.png"

ADMIN_PRINCIPAL = "FIDEVAL"

HOJAS_EXCLUIR = {
    "PORTADA", "INFO", "RESUMEN", "METADATA", "CONFIG", "NOTAS",
    "TEMPLATE", "INSTRUCCIONES",
}

# --- Categorías de plazo estandarizadas (orden fijo, SIEMPRE se muestran) ---
CATEGORIAS_PLAZO = [
    "Menos de 30 días",
    "30 a 90 días",
    "90 a 180 días",
    "180 a 361 días",
    "Más de 361 días",
    "Fondo Cotizado",
    "Fondo Colectivo",
]
# Categoría por defecto cuando no se puede determinar → asume largo plazo
CATEGORIA_DEFAULT = "Más de 361 días"

# Mapeo de código corto → etiqueta larga
MAPEO_CODIGO_CATEGORIA = {
    "<30_DIAS":        "Menos de 30 días",
    "30_90":           "30 a 90 días",
    "90_180":          "90 a 180 días",
    "180_361":         "180 a 361 días",
    ">361_DIAS":       "Más de 361 días",
    "FONDO_COTIZADO":  "Fondo Cotizado",
    "FONDO_COLECTIVO": "Fondo Colectivo",
}

CLASIFICACION_CSV = "clasificacion_fondos_plazo.csv"
CARACTERISTICAS_XLSX = "caracteristicas_fondos.xlsx"
CARACTERISTICAS_CSV = "caracteristicas_fondos.csv"

# Mapeo de categoría SCVS portal → etiqueta estándar del reporte
MAPEO_CAT_SCVS = {
    "< 30 días":       "Menos de 30 días",
    "< 30 dias":       "Menos de 30 días",
    "30 – 90 días":    "30 a 90 días",
    "30 - 90 días":    "30 a 90 días",
    "30 – 90 dias":    "30 a 90 días",
    "30 - 90 dias":    "30 a 90 días",
    "90 – 180 días":   "90 a 180 días",
    "90 - 180 días":   "90 a 180 días",
    "90 – 180 dias":   "90 a 180 días",
    "90 - 180 dias":   "90 a 180 días",
    "180 – 361 días":  "180 a 361 días",
    "180 - 361 días":  "180 a 361 días",
    "180 – 361 dias":  "180 a 361 días",
    "180 - 361 dias":  "180 a 361 días",
    "> 361 días":      "Más de 361 días",
    "> 361 dias":      "Más de 361 días",
    # Etiquetas que ya están en formato estándar
    "Menos de 30 días":  "Menos de 30 días",
    "30 a 90 días":      "30 a 90 días",
    "90 a 180 días":     "90 a 180 días",
    "180 a 361 días":    "180 a 361 días",
    "Más de 361 días":   "Más de 361 días",
    "Fondo Cotizado":    "Fondo Cotizado",
    "Fondo Colectivo":   "Fondo Colectivo",
}

ADMIN_CONOCIDAS = [
    "FIDEVAL", "FIDUCIA", "AFP GENESIS", "GENESIS", "AFPV",
    "CAPITALIUM", "SMARTFONDOS", "PLUSFONDOS", "MAXIMIZA",
    "MAXFONDOS", "ANEFI", "VANGUARDIA", "VANGUARDFONDOS",
    "ADMUNIFONDOS", "GENERATRUST", "HOPE", "FIDUHOPE",
    "FIDUTLAN", "ATLÁNTIDA", "ATLANTIDA", "ZION", "FUTURA",
    "FINNOVARE",
]

KW_PATRIMONIO = ["patrimonio", "valor_total", "total_patrimonio", "monto"]
KW_PARTICIPES = ["participe", "partícipe", "aportante", "num_participes",
                  "numero_participes", "cuotahabiente", "total de partícipes",
                  "total de cuotahabientes"]
KW_PARTICIPES_EXCLUIR = ["vari", "diferencia", "%", "pct", "nuevos",
                          "retirados", "incremento", "rescate",
                          "nuevos_participes", "nuevos participes"]

ENCABEZADO_FILAS = 4

# Branding institucional Fideval
AZUL_FIDEVAL = "#031F40"   # Azul marino institucional
AZUL_MEDIO   = "#11479C"   # Azul medio institucional
VERDE_INST   = "#2FE0A1"   # Verde turquesa institucional
AZUL_INST    = "#001D86"   # Azul institucional
FONT_INST    = "Montserrat" # Tipografía institucional


# ===========================================================================
# BÚSQUEDA DE ARCHIVOS EN MÚLTIPLES RUTAS
# ===========================================================================

def _buscar_archivo(nombre_archivo: str) -> Path | None:
    """Buscar un archivo en múltiples rutas posibles (pipeline produce
    archivos en distintos directorios según el script que los genera)."""
    rutas_posibles = [
        OUTPUT_DIR / nombre_archivo,                       # BDD Final/resumen_diario/
        BASE_DIR / "data" / "caracteristicas" / nombre_archivo,  # data/caracteristicas/ (script 05)
        BASE_DIR / nombre_archivo,                         # raíz del repo
    ]
    for ruta in rutas_posibles:
        if ruta.exists():
            log.info(f"  Archivo encontrado: {ruta}")
            return ruta
    log.info(
        f"  Archivo '{nombre_archivo}' no encontrado en rutas: "
        f"{[str(r) for r in rutas_posibles]}"
    )
    return None


def _buscar_csv(nombre_archivo: str) -> Path | None:
    return _buscar_archivo(nombre_archivo)


# ===========================================================================
# CARGA DE CARACTERÍSTICAS DESDE XLSX (fuente de verdad: script 05)
# ===========================================================================

def cargar_caracteristicas_xlsx() -> tuple:
    """Cargar clasificación directamente del XLSX de características
    producido por 05_scrape_caracteristicas_fondo.py.

    El XLSX tiene una pestaña por administradora. Cada pestaña tiene
    header en fila 4 con columnas: Fondo, Tipo, Categoría, ..., RUC.
    La columna 'Categoría' contiene la clasificación directa del portal
    SCVS (ej: '< 30 días', '180 – 361 días').

    Retorna (mapeo_ruc_cat, mapeo_nombre, mapeo_permanencia)
    """
    ruta = _buscar_archivo(CARACTERISTICAS_XLSX)
    mapeo_cat = {}
    mapeo_nombre = {}
    mapeo_permanencia = {}

    if ruta is None:
        return mapeo_cat, mapeo_nombre, mapeo_permanencia

    try:
        import openpyxl
        wb = openpyxl.load_workbook(ruta, data_only=True, read_only=True)
    except Exception as e:
        log.warning(f"  Error abriendo XLSX características: {e}")
        return mapeo_cat, mapeo_nombre, mapeo_permanencia

    hojas_skip = {"RESUMEN", "TEMPLATE", "INSTRUCCIONES"}
    n_fondos = 0
    n_clasificados = 0
    n_fallback = 0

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

        # Encontrar índices de columnas clave
        col_fondo = col_map.get("fondo")
        col_ruc = col_map.get("ruc")
        col_cat = None
        for k, v in col_map.items():
            if "categ" in k:
                col_cat = v
                break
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
            nombre = ""
            if col_fondo:
                v = ws.cell(row=r, column=col_fondo).value
                if v:
                    nombre = str(v).strip()
                    mapeo_nombre[ruc] = _nombre_corto_fondo(nombre)

            # Permanencia
            perm_dias = None
            if col_perm_dias:
                try:
                    pd_val = float(ws.cell(row=r, column=col_perm_dias).value or 0)
                    if pd_val > 0:
                        perm_dias = pd_val
                except (ValueError, TypeError):
                    pass
            if perm_dias is None and col_perm_cant:
                try:
                    cant = float(ws.cell(row=r, column=col_perm_cant).value or 0)
                    unidad = ""
                    if col_perm_unidad:
                        unidad = str(
                            ws.cell(row=r, column=col_perm_unidad).value or ""
                        ).strip().upper()
                    if cant > 0:
                        if "AÑO" in unidad or "ANO" in unidad:
                            perm_dias = cant * 365
                        elif "MES" in unidad:
                            perm_dias = cant * 30
                        else:
                            # Sin unidad o unidad DIAS → cantidad = días
                            perm_dias = cant
                except (ValueError, TypeError):
                    pass
            if perm_dias is not None:
                mapeo_permanencia[ruc] = perm_dias

            # Tipo fondo (COLECTIVO / COTIZADO)
            tipo_fondo = ""
            if col_tipo:
                v = ws.cell(row=r, column=col_tipo).value
                if v:
                    tipo_fondo = str(v).strip().upper()

            # === CLASIFICACIÓN ===
            # 1. Tipo fondo explícito (COLECTIVO / COTIZADO)
            if "COLECTIVO" in tipo_fondo:
                mapeo_cat[ruc] = "Fondo Colectivo"
                n_clasificados += 1
                continue
            if "COTIZADO" in tipo_fondo:
                mapeo_cat[ruc] = "Fondo Cotizado"
                n_clasificados += 1
                continue

            # 2. Permanencia en días (fuente de verdad — la columna
            #    "Categoría" del portal SCVS es INCORRECTA para
            #    algunos fondos, e.g. ALIADO/VIVO 360d clasificados
            #    como "> 361 días").
            if perm_dias is not None and perm_dias > 0:
                mapeo_cat[ruc] = _dias_a_categoria(perm_dias)
                n_clasificados += 1
                continue

            # 3. Fallback: Categoría del portal SCVS (solo si no hay
            #    dato numérico de permanencia)
            if col_cat:
                cat_raw = str(
                    ws.cell(row=r, column=col_cat).value or ""
                ).strip()
                cat_std = MAPEO_CAT_SCVS.get(cat_raw)
                if cat_std and cat_std in CATEGORIAS_PLAZO:
                    mapeo_cat[ruc] = cat_std
                    n_fallback += 1
                    continue

            # 4. Fallback: nombre del fondo
            cat_nombre = _clasificar_por_nombre(nombre)
            if cat_nombre:
                mapeo_cat[ruc] = cat_nombre
                n_fallback += 1
                continue

            # 5. Permanencia 0/INDEFINIDO → Más de 361 días
            mapeo_cat[ruc] = CATEGORIA_DEFAULT
            n_fallback += 1

    try:
        wb.close()
    except Exception:
        pass

    log.info(
        f"  XLSX características: {n_fondos} fondos leídos, "
        f"{n_clasificados} por permanencia/tipo, "
        f"{n_fallback} por fallback (portal/nombre/default)"
    )
    log.info(f"  Nombres: {len(mapeo_nombre)}, "
             f"Permanencias: {len(mapeo_permanencia)}")

    return mapeo_cat, mapeo_nombre, mapeo_permanencia


# ===========================================================================
# FUNCIONES DE CLASIFICACIÓN
# ===========================================================================

def _dias_a_categoria(dias) -> str:
    """Convertir días de permanencia a categoría estándar."""
    try:
        dias = int(float(dias))
    except (ValueError, TypeError):
        return CATEGORIA_DEFAULT
    if dias <= 0:
        return CATEGORIA_DEFAULT  # permanencia 0 / INDEFINIDO → largo plazo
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


def _clasificar_por_nombre(nombre_fondo: str) -> str | None:
    """Detectar categoría por palabras clave en el nombre del fondo."""
    if not nombre_fondo:
        return None
    nombre = nombre_fondo.upper()

    if "COLECTIVO" in nombre:
        return "Fondo Colectivo"
    if "COTIZADO" in nombre:
        return "Fondo Cotizado"

    m = re.search(r'(\d+)\s*(?:DÍAS|DIAS|DIA)', nombre)
    if m:
        return _dias_a_categoria(int(m.group(1)))
    if "CORTO PLAZO" in nombre or "CP " in nombre:
        return "Menos de 30 días"
    if "LARGO PLAZO" in nombre or "LP " in nombre:
        return "Más de 361 días"
    if "MEDIANO PLAZO" in nombre or "MP " in nombre:
        return "90 a 180 días"
    return None


def cargar_clasificacion_csv(directorio: Path) -> dict:
    """Cargar mapeo RUC → categoría desde clasificacion_fondos_plazo.csv."""
    ruta = _buscar_csv(CLASIFICACION_CSV)
    if ruta is None:
        return {}
    try:
        df = pd.read_csv(ruta, dtype=str)
        col_ruc, col_cat = None, None
        for c in df.columns:
            cl = c.lower().strip()
            if "ruc" in cl:
                col_ruc = c
            if "categ" in cl or "plazo" in cl or "clasif" in cl:
                col_cat = c
        if col_ruc is None or col_cat is None:
            return {}
        mapeo = {}
        for _, row in df.iterrows():
            ruc = str(row[col_ruc]).strip()
            cat_raw = str(row[col_cat]).strip()
            cat = MAPEO_CODIGO_CATEGORIA.get(cat_raw, cat_raw)
            if cat in CATEGORIAS_PLAZO:
                mapeo[ruc] = cat
        log.info(f"  CSV clasificación: {len(mapeo)} fondos mapeados")
        return mapeo
    except Exception as e:
        log.warning(f"  Error leyendo CSV clasificación: {e}")
        return {}


def cargar_caracteristicas_csv(directorio: Path) -> tuple:
    """Cargar caracteristicas_fondos.csv.

    Retorna (df_caract, mapeo_ruc_cat, mapeo_nombre, mapeo_permanencia)
    donde mapeo_ruc_cat usa la lógica alineada con 05_scrape:
      1. tipo_fondo_detectado == COLECTIVO/COTIZADO
      2. permanencia_dias > 0 → _dias_a_categoria()
      3. nombre contiene COLECTIVO/COTIZADO
      4. permanencia_cantidad + unidad → compute days
      5. categoria_plazo del CSV
      6. clasificar por nombre
      7. Default: Más de 361 días (nunca Sin Clasificar)
    """
    ruta = _buscar_csv(CARACTERISTICAS_CSV)
    mapeo_cat = {}
    mapeo_nombre = {}
    mapeo_permanencia = {}

    if ruta is None:
        return None, mapeo_cat, mapeo_nombre, mapeo_permanencia

    try:
        df = pd.read_csv(ruta, dtype=str)
    except Exception as e:
        log.warning(f"  Error leyendo CSV características: {e}")
        return None, mapeo_cat, mapeo_nombre, mapeo_permanencia

    log.info(f"  CSV características: {len(df)} fondos cargados")
    n_por_perm = 0
    n_por_nombre = 0
    n_por_catplazo = 0
    n_sin = 0

    for _, row_c in df.iterrows():
        ruc = str(row_c.get("ruc", "")).strip()
        if not ruc:
            continue
        nombre = str(row_c.get("nombre", "")).strip()
        tipo_fondo = str(row_c.get("tipo_fondo_detectado", "")).strip().upper()

        # --- Nombre corto ---
        if nombre:
            mapeo_nombre[ruc] = _nombre_corto_fondo(nombre)

        # --- Permanencia ---
        perm_dias_raw = row_c.get("permanencia_dias", "")
        perm_cant_raw = row_c.get("permanencia_cantidad", "")
        perm_unidad_raw = str(row_c.get("permanencia_unidad", "")).strip().upper()

        perm_dias = None
        try:
            pd_val = float(perm_dias_raw)
            if not np.isnan(pd_val) and pd_val > 0:
                perm_dias = pd_val
        except (ValueError, TypeError):
            pass

        # Si no hay permanencia_dias, calcular desde cantidad + unidad
        if perm_dias is None:
            try:
                cant = float(perm_cant_raw)
                if not np.isnan(cant) and cant > 0:
                    if "MES" in perm_unidad_raw:
                        perm_dias = cant * 30
                    elif "AÑO" in perm_unidad_raw or "ANO" in perm_unidad_raw:
                        perm_dias = cant * 365
                    elif "DIA" in perm_unidad_raw:
                        perm_dias = cant
                    elif "HORA" in perm_unidad_raw:
                        perm_dias = cant / 24.0
                    elif perm_unidad_raw not in ("INDEFINIDO", "NAN", ""):
                        perm_dias = cant  # asumir días
            except (ValueError, TypeError):
                pass

        if perm_dias is not None:
            mapeo_permanencia[ruc] = perm_dias

        # === CLASIFICACIÓN (alineada con 05_scrape) ===
        # Paso 1: tipo_fondo_detectado == COLECTIVO / COTIZADO
        if "COLECTIVO" in tipo_fondo:
            mapeo_cat[ruc] = "Fondo Colectivo"
            n_por_perm += 1
            continue
        if "COTIZADO" in tipo_fondo:
            mapeo_cat[ruc] = "Fondo Cotizado"
            n_por_perm += 1
            continue

        # Paso 2: permanencia_dias válida → _dias_a_categoria()
        if perm_dias is not None and perm_dias > 0:
            mapeo_cat[ruc] = _dias_a_categoria(perm_dias)
            n_por_perm += 1
            continue

        # Paso 3: nombre contiene COLECTIVO / COTIZADO / patrón de días
        cat_nombre = _clasificar_por_nombre(nombre)
        if cat_nombre is not None:
            mapeo_cat[ruc] = cat_nombre
            n_por_nombre += 1
            continue

        # Paso 4: categoria_plazo del CSV
        cat_raw = str(row_c.get("categoria_plazo", "")).strip()
        cat_mapped = MAPEO_CODIGO_CATEGORIA.get(cat_raw, cat_raw)
        if cat_mapped in CATEGORIAS_PLAZO:
            mapeo_cat[ruc] = cat_mapped
            n_por_catplazo += 1
            continue

        # Paso 5: Default → Más de 361 días (nunca Sin Clasificar)
        mapeo_cat[ruc] = CATEGORIA_DEFAULT
        n_sin += 1

    log.info(
        f"  Clasificación: {n_por_perm} por permanencia/tipo, "
        f"{n_por_nombre} por nombre, {n_por_catplazo} por cat_plazo, "
        f"{n_sin} sin clasificar"
    )
    log.info(f"  Nombres: {len(mapeo_nombre)}, Permanencias: {len(mapeo_permanencia)}")

    return df, mapeo_cat, mapeo_nombre, mapeo_permanencia


def clasificar_fondo(ruc: str, nombre_fondo: str, mapeo_caract: dict,
                     mapeo_csv: dict) -> str:
    """Clasificar fondo: prioridad características → CSV → auto."""
    ruc_str = str(ruc).strip()
    if ruc_str.endswith(".0"):
        ruc_str = ruc_str[:-2]

    # 1. Mapeo de características (ya usa permanencia)
    if ruc_str in mapeo_caract:
        return mapeo_caract[ruc_str]

    # 2. Mapeo del CSV de clasificación
    if ruc_str in mapeo_csv:
        return mapeo_csv[ruc_str]

    # 3. Auto por nombre
    cat = _clasificar_por_nombre(nombre_fondo)
    return cat if cat else CATEGORIA_DEFAULT


# ===========================================================================
# FUNCIONES AUXILIARES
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
    """Extrae el RUC de un nombre de archivo tipo rd_0992346124001.xlsx.

    Formato esperado: rd_<RUC>.xlsx  →  retorna <RUC>.
    Fallback: busca la parte numérica más larga (≥10 dígitos).
    """
    if not isinstance(nombre_archivo, str) or not nombre_archivo.strip():
        return ""
    name = nombre_archivo.strip()
    # Quitar extensión
    for ext in (".xlsx", ".csv", ".xls"):
        if name.lower().endswith(ext):
            name = name[: -len(ext)]
            break
    # Quitar prefijo "rd_"
    if name.lower().startswith("rd_"):
        return name[3:]
    # Fallback: buscar cadena numérica larga entre '_'
    parts = name.split("_")
    for p in parts:
        if len(p) >= 10 and p.isdigit():
            return p
    # Último fallback: retornar nombre limpio
    return name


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
# FUNCIONES DE FECHAS
# ===========================================================================

def determinar_fechas_referencia(fechas_sorted):
    """Determina fechas de referencia para comparación.

    La SCVS carga los datos del día N durante el día N+1, por lo que
    la fecha más reciente en el dataset suele estar INCOMPLETA.
    Se descarta la última fecha y se toman las dos anteriores como
    fecha_ref y fecha_prev respectivamente.
    Los fines de semana la SCVS no sube datos, así que naturalmente
    no aparecen en el dataset.
    """
    if not fechas_sorted:
        return None, None, None, None

    # Descartar la última fecha (datos probablemente incompletos)
    if len(fechas_sorted) >= 3:
        fecha_descartada = fechas_sorted[-1]
        fecha_ref = fechas_sorted[-2]
        fecha_prev = fechas_sorted[-3]
        log.info(
            f"  Fechas: descartando {fecha_descartada.strftime('%d/%m/%Y')}"
            f" (incompleta), ref={fecha_ref.strftime('%d/%m/%Y')},"
            f" prev={fecha_prev.strftime('%d/%m/%Y')}"
        )
    elif len(fechas_sorted) == 2:
        fecha_ref = fechas_sorted[-2]
        fecha_prev = None
        log.info(
            f"  Fechas: descartando {fechas_sorted[-1].strftime('%d/%m/%Y')}"
            f" (incompleta), ref={fecha_ref.strftime('%d/%m/%Y')}"
        )
    else:
        fecha_ref = fechas_sorted[-1]
        fecha_prev = None
        log.info(
            f"  Fechas: solo 1 fecha disponible,"
            f" ref={fecha_ref.strftime('%d/%m/%Y')}"
        )

    mes_ref = fecha_ref.month
    anio_ref = fecha_ref.year
    if mes_ref == 1:
        mes_ant, anio_ant_m = 12, anio_ref - 1
    else:
        mes_ant, anio_ant_m = mes_ref - 1, anio_ref
    fechas_mes_ant = [f for f in fechas_sorted
                      if f.month == mes_ant and f.year == anio_ant_m]
    fecha_mes_ant = max(fechas_mes_ant) if fechas_mes_ant else None

    fechas_dic_ant = [f for f in fechas_sorted
                      if f.month == 12 and f.year == anio_ref - 1]
    fecha_anio_ant = max(fechas_dic_ant) if fechas_dic_ant else None

    return fecha_ref, fecha_prev, fecha_mes_ant, fecha_anio_ant


# ===========================================================================
# LECTURA DE DATOS
# ===========================================================================

def _es_fila_header(df_raw, fila_idx):
    """Verifica si una fila parece ser un encabezado real (no metadata/datos).

    Criterios:
      1. Tiene al menos 3 celdas no vacías (un header real nombra varias cols).
      2. Las celdas son texto corto (< 50 chars), no valores largos.
      3. Contiene "fecha" en alguna celda.
    """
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
    # Si hay celdas muy largas (> 50 chars), no es header
    if any(len(v) > 50 for v in non_empty):
        return False
    # Debe contener "fecha"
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

    # --- Detección robusta del encabezado ---
    # Paso 1: buscar fila que parezca header real (corta, múltiples celdas)
    header_row = None
    for i in range(min(30, len(df_raw))):
        if _es_fila_header(df_raw, i):
            header_row = i
            break

    # Paso 2 (fallback): buscar cualquier fila con "fecha" en celda corta
    if header_row is None:
        for i in range(min(30, len(df_raw))):
            for j in range(min(15, df_raw.shape[1])):
                cell = str(df_raw.iloc[i, j]).strip()
                if "fecha" in cell.lower() and len(cell) < 40:
                    header_row = i
                    break
            if header_row is not None:
                break

    if header_row is None:
        log.info(f"  Hoja '{nombre_hoja}': sin fila de encabezado detectada")
        # Diagnóstico: mostrar primeras filas para debug
        for dbg_i in range(min(5, len(df_raw))):
            vals_dbg = [
                str(df_raw.iloc[dbg_i, j])[:30]
                for j in range(min(6, df_raw.shape[1]))
            ]
            log.info(f"    fila {dbg_i}: {vals_dbg}")
        return None

    log.info(f"  Hoja '{nombre_hoja}': header detectado en fila {header_row}")

    df = pd.read_excel(ruta, sheet_name=nombre_hoja, header=header_row,
                       engine="openpyxl")
    df.columns = [str(c).strip() for c in df.columns]
    df = df.dropna(how="all")

    log.info(
        f"  Hoja '{nombre_hoja}': columnas reales: "
        f"{[c for c in df.columns if not c.startswith('Unnamed')]}"
    )

    col_archivo = None
    # (1) Buscar por keyword en nombre de columna
    for c in df.columns:
        if any(kw in c.lower() for kw in ("archivo", "origin", "file")):
            col_archivo = c
            break
    # (2) Buscar si el NOMBRE de columna parece un archivo (rd_XXXX.xlsx)
    if col_archivo is None:
        for c in df.columns:
            cn = str(c).strip()
            if cn.lower().endswith((".xlsx", ".csv", ".xls")):
                col_archivo = c
                break
    # (3) Buscar si los VALORES de la columna son nombres de archivo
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

    for c in df.columns:
        if "fecha" in c.lower():
            df[c] = pd.to_datetime(df[c], errors="coerce")
            break
    return df


def buscar_columna_metrica(columnas, keywords, excluir=None):
    """Busca la mejor columna que coincida con keywords, excluyendo las de excluir.

    Prioriza columnas que contienen "total" sobre las demás.
    """
    excluir = excluir or []
    candidatas = []
    for c in columnas:
        cl = c.lower()
        if any(kw in cl for kw in keywords):
            if not any(ex in cl for ex in excluir):
                candidatas.append(c)
    if not candidatas:
        return None
    # Priorizar las que contienen "total"
    for c in candidatas:
        if "total" in c.lower():
            return c
    return candidatas[0]


def limpiar_nombre_hoja(nombre: str) -> str:
    for ch in "/\\[]*?:":
        nombre = nombre.replace(ch, "-")
    return nombre[:31]


# ===========================================================================
# FORMATO EXCEL — ENCABEZADO
# ===========================================================================

def escribir_encabezado(workbook, ws, total_cols, fecha_ref_str,
                        titulo_hoja, logo_path=None):
    _FN = FONT_INST
    fmt_empresa = workbook.add_format({
        "bold": True, "font_size": 16, "font_color": AZUL_FIDEVAL,
        "valign": "vcenter", "font_name": _FN,
    })
    fmt_sub = workbook.add_format({
        "bold": True, "font_size": 10, "font_color": AZUL_MEDIO,
        "valign": "vcenter", "font_name": _FN,
    })
    fmt_info = workbook.add_format({
        "font_size": 9, "font_color": "#667085", "valign": "vcenter",
        "font_name": _FN,
    })
    fmt_sep = workbook.add_format({"bottom": 3, "bottom_color": AZUL_MEDIO})
    fmt_bg = workbook.add_format({"bg_color": "#FFFFFF"})

    for r in range(3):
        ws.set_row(r, [36, 18, 16][r])
        for c in range(total_cols + 1):
            ws.write(r, c, "", fmt_bg)

    if logo_path and logo_path.exists():
        ws.insert_image(0, 0, str(logo_path),
                        {"x_scale": .28, "y_scale": .28,
                         "x_offset": 5, "y_offset": 2, "object_position": 1})

    me = min(total_cols, 12)
    if me >= 2:
        ws.merge_range(0, 1, 0, me, "FIDEVAL S.A.", fmt_empresa)
        ws.merge_range(1, 1, 1, me,
                       "Administradora de Fondos y Fideicomisos", fmt_sub)
        ahora = datetime.now().strftime("%d/%m/%Y %H:%M")
        ws.merge_range(2, 1, 2, me,
                       f"{titulo_hoja}  ·  Datos al {fecha_ref_str}"
                       f"  ·  Generado {ahora}  ·  Fuente: SCVS", fmt_info)

    for c in range(total_cols + 1):
        ws.write(3, c, "", fmt_sep)


# ===========================================================================
# FORMATO EXCEL — HOJA PRINCIPAL (3 niveles)
# ===========================================================================

def formatear_hoja_admin(writer, nombre_hoja, df_final, es_patrimonio,
                         row_types, n_fechas, extra_headers,
                         parent_admin_idx_map, parent_cat_idx_map,
                         header_offset=0):
    """Formato visual: admin → categoría (level 1) → fondo (level 2)."""
    workbook = writer.book
    ws = writer.sheets[nombre_hoja]
    n_filas = df_final.shape[0]
    num_fmt = "#,##0.00" if es_patrimonio else "#,##0"

    _AO = AZUL_FIDEVAL; _AM = AZUL_MEDIO
    _BG_ADMIN = "#FFFFFF"; _BG_CAT = "#FFFFFF"; _BG_FONDO = "#FFFFFF"
    _BORDE = "#E4E7EC"
    _GRIS_T = "#344054"; _GRIS_S = "#667085"; _GRIS_F = "#98A2B3"
    _VERDE = "#12B76A"; _ROJO = "#F04438"
    _VERDE_BG = "#FFFFFF"; _ROJO_BG = "#FFFFFF"; _VERDE_MS = "#E8F5E9"

    # --- helpers para formatos ---
    _FN = FONT_INST

    def _hdr(bg, fs=9):
        return workbook.add_format({
            "bold": True, "font_color": "#FFFFFF", "bg_color": bg,
            "text_wrap": True, "align": "center", "valign": "vcenter",
            "font_size": fs, "bottom": 1, "bottom_color": bg,
            "font_name": _FN})

    def _cell(bg, fc=_GRIS_T, bold=False, fs=9, nf=num_fmt,
              align="center", indent=0):
        p = {"num_format": nf, "align": align, "valign": "vcenter",
             "font_size": fs, "bold": bold, "font_color": fc,
             "bg_color": bg, "bottom": 1, "bottom_color": _BORDE,
             "font_name": _FN}
        if indent:
            p["indent"] = indent
        return workbook.add_format(p)

    _HDR_BG = _AO                       # encabezados: azul marino institucional
    fmt_header     = _hdr(_HDR_BG, 9)
    fmt_header_lbl = workbook.add_format({
        "bold": True, "font_color": "#FFFFFF", "bg_color": _HDR_BG,
        "align": "left", "valign": "vcenter", "font_size": 10,
        "bottom": 1, "bottom_color": _HDR_BG, "font_name": _FN})
    fmt_header_var = _hdr(_AM, 8)
    fmt_header_ms  = _hdr("#2D6A4F", 8)

    # Admin: fondo BLANCO, texto azul marino institucional
    fmt_admin_lbl = _cell(_BG_ADMIN, _AO, True, 10, "@", "left")
    fmt_admin_num = _cell(_BG_ADMIN, _AO, True, 9)
    fmt_cat_lbl   = _cell(_BG_CAT, _GRIS_S, False, 9, "@", "left", 2)
    fmt_cat_num   = _cell(_BG_CAT, _GRIS_S, False, 8)
    fmt_fondo_lbl = _cell(_BG_FONDO, _GRIS_F, False, 8, "@", "left", 4)
    fmt_fondo_num = _cell(_BG_FONDO, _GRIS_F, False, 7)
    _TOT_BG = _AO                       # totales: azul marino institucional
    fmt_total_lbl = workbook.add_format({
        "bold": True, "bg_color": _TOT_BG, "font_color": "#FFFFFF",
        "valign": "vcenter", "font_size": 10, "align": "left",
        "top": 2, "top_color": _TOT_BG, "bottom": 2, "bottom_color": _TOT_BG,
        "font_name": _FN})
    fmt_total_num = workbook.add_format({
        "num_format": num_fmt, "align": "center", "valign": "vcenter",
        "font_size": 10, "bold": True, "bg_color": _TOT_BG, "font_color": "#FFFFFF",
        "top": 2, "top_color": _TOT_BG, "bottom": 2, "bottom_color": _TOT_BG,
        "font_name": _FN})

    # variación helpers
    def _vfmt(bg, fc, bold=False, pct=False):
        nf = ('"▲ "0.00%;"▼ "0.00%;"— "0.00%' if pct
              else f'"▲ "{num_fmt};"▼ "{num_fmt};"— "{num_fmt}')
        return workbook.add_format({
            "num_format": nf, "align": "center", "valign": "vcenter",
            "font_size": 8, "bold": bold, "bg_color": bg, "font_color": fc,
            "bottom": 1, "bottom_color": _BORDE, "font_name": _FN})

    vp  = _vfmt(_VERDE_BG, _VERDE); vn  = _vfmt(_ROJO_BG, _ROJO)
    vu  = _vfmt("#FFFFFF", "#9E9E9E")
    vpb = _vfmt(_VERDE_BG, _VERDE, True); vnb = _vfmt(_ROJO_BG, _ROJO, True)
    vub = _vfmt(_BG_ADMIN, "#667085", True)
    vpp = _vfmt(_VERDE_BG, _VERDE, pct=True)
    vnp = _vfmt(_ROJO_BG, _ROJO, pct=True)
    vup = _vfmt("#FFFFFF", "#9E9E9E", pct=True)
    vppb = _vfmt(_VERDE_BG, _VERDE, True, True)
    vnpb = _vfmt(_ROJO_BG, _ROJO, True, True)
    vupb = _vfmt(_BG_ADMIN, "#667085", True, True)

    vt  = workbook.add_format({
        "num_format": f'"▲ "{num_fmt};"▼ "{num_fmt};"— "{num_fmt}',
        "align": "center", "valign": "vcenter", "font_size": 10,
        "bold": True, "bg_color": _TOT_BG, "font_color": "#FFFFFF",
        "top": 2, "top_color": _TOT_BG, "bottom": 2, "bottom_color": _TOT_BG,
        "font_name": _FN})
    vtp = workbook.add_format({
        "num_format": '"▲ "0.00%;"▼ "0.00%;"— "0.00%',
        "align": "center", "valign": "vcenter", "font_size": 10,
        "bold": True, "bg_color": _TOT_BG, "font_color": "#FFFFFF",
        "top": 2, "top_color": _TOT_BG, "bottom": 2, "bottom_color": _TOT_BG,
        "font_name": _FN})

    # cat / fondo variation fmts
    vc_p = _vfmt(_BG_CAT, "#52B788"); vc_n = _vfmt(_BG_CAT, "#E76F51")
    vc_u = _vfmt(_BG_CAT, "#9E9E9E")
    vc_pp = _vfmt(_BG_CAT, "#52B788", pct=True)
    vc_np = _vfmt(_BG_CAT, "#E76F51", pct=True)
    vc_up = _vfmt(_BG_CAT, "#9E9E9E", pct=True)
    vf_p = _vfmt("#FFFFFF", "#52B788"); vf_n = _vfmt("#FFFFFF", "#E76F51")
    vf_u = _vfmt("#FFFFFF", "#D0D5DD")
    vf_pp = _vfmt("#FFFFFF", "#52B788", pct=True)
    vf_np = _vfmt("#FFFFFF", "#E76F51", pct=True)
    vf_up = _vfmt("#FFFFFF", "#D0D5DD", pct=True)

    # MS
    fmt_ms       = _cell(_VERDE_MS, "#2D6A4F", False, 9, "0.00%")
    fmt_ms_bold  = workbook.add_format({
        "num_format": "0.00%", "align": "center", "valign": "vcenter",
        "font_size": 10, "bold": True, "bg_color": _TOT_BG, "font_color": "#FFFFFF",
        "top": 2, "top_color": _TOT_BG, "bottom": 2, "bottom_color": _TOT_BG,
        "font_name": _FN})
    fmt_ms_cat   = _cell(_BG_CAT, "#52B788", False, 8, "0.00%")
    fmt_ms_admin = _cell(_BG_ADMIN, "#2D6A4F", True, 9, "0.00%")
    fmt_ms_fondo = _cell("#FFFFFF", "#98A2B3", False, 7, "0.00%")

    _lbl = {"admin": fmt_admin_lbl, "categoria": fmt_cat_lbl,
            "fondo": fmt_fondo_lbl, "total": fmt_total_lbl}
    _dat = {"admin": fmt_admin_num, "categoria": fmt_cat_num,
            "fondo": fmt_fondo_num, "total": fmt_total_num}

    def _write_var(r, c, val, tipo, is_pct):
        if tipo == "total":
            f = vtp if is_pct else vt
        elif tipo == "categoria":
            if pd.isna(val): f = vc_up if is_pct else vc_u
            elif is_pct: f = vc_pp if val > 0 else (vc_np if val < 0 else vc_up)
            else: f = vc_p if val > 0 else (vc_n if val < 0 else vc_u)
        elif tipo == "fondo":
            if pd.isna(val): f = vf_up if is_pct else vf_u
            elif is_pct: f = vf_pp if val > 0 else (vf_np if val < 0 else vf_up)
            else: f = vf_p if val > 0 else (vf_n if val < 0 else vf_u)
        else:  # admin
            if pd.isna(val): f = vupb if is_pct else vub
            elif is_pct: f = vppb if val > 0 else (vnpb if val < 0 else vupb)
            else: f = vpb if val > 0 else (vnb if val < 0 else vub)
        ws.write(r, c, "" if pd.isna(val) else val, f)

    # === ENCABEZADOS ===
    hr = header_offset
    ws.write(hr, 0, "Administradora / Producto", fmt_header_lbl)
    for j in range(n_fechas):
        cv = df_final.columns[j]
        cs = cv.strftime("%d/%m/%Y") if hasattr(cv, "strftime") else str(cv)
        ws.write(hr, j+1, cs, fmt_header)
    for k, h in enumerate(extra_headers):
        is_ms = (k == len(extra_headers)-1)
        ws.write(hr, n_fechas+k+1, h, fmt_header_ms if is_ms else fmt_header_var)

    # === DATOS ===
    for i in range(n_filas):
        nombre = str(df_final.index[i])
        tipo = row_types[i] if i < len(row_types) else "admin"
        rx = i + 1 + hr
        ws.set_row(rx, {"admin": 22, "total": 24, "fondo": 15}.get(tipo, 17))
        ws.write(rx, 0, nombre, _lbl.get(tipo, fmt_admin_lbl))
        df = _dat.get(tipo, fmt_admin_num)
        for j in range(n_fechas):
            v = df_final.iloc[i, j]
            if pd.isna(v): ws.write(rx, j+1, "", df)
            else: ws.write_number(rx, j+1, v, df)
        for k in range(len(extra_headers)):
            cx = n_fechas + k + 1
            v = df_final.iloc[i, n_fechas + k]
            is_last = (k == len(extra_headers)-1)
            if is_last:
                mf = {"total": fmt_ms_bold, "categoria": fmt_ms_cat,
                      "fondo": fmt_ms_fondo, "admin": fmt_ms_admin}.get(tipo, fmt_ms)
                ws.write(rx, cx, "" if pd.isna(v) else v, mf)
            else:
                _write_var(rx, cx, v, tipo, k % 2 == 1)

    # === OUTLINE ===
    ws.outline_settings(True, False, False, False)
    for i in range(n_filas):
        rx = i + 1 + hr
        if row_types[i] == "categoria":
            ws.set_row(rx, 17, None, {"level": 1, "hidden": False})
        elif row_types[i] == "fondo":
            ws.set_row(rx, 15, None, {"level": 2, "hidden": True})

    # === ANCHOS ===
    ws.set_column(0, 0, 40)
    ws.set_column(1, n_fechas, 12)
    for k in range(len(extra_headers)):
        ws.set_column(n_fechas+k+1, n_fechas+k+1,
                      10 if k == len(extra_headers)-1 else 14)

    ws.freeze_panes(hr + 1, 1)
    ws.set_row(hr, 38)
    ws.hide_gridlines(2)
    ws.set_landscape(); ws.set_paper(9); ws.fit_to_pages(1, 0)


# ===========================================================================
# RESUMEN EJECUTIVO
# ===========================================================================

def generar_hoja_resumen(writer, df_all, mapeo_caract,
                         fecha_ref, fecha_prev, fecha_mes_ant,
                         fecha_anio_ant, todas_fechas,
                         logo_path=None):
    """Resumen con KPIs + Market Share + Composición + Variación completa
    + Matriz Categoría × Administradora (Día/Mes/Año)."""
    if "PATRIMONIO" not in df_all.columns or fecha_ref is None:
        return

    workbook = writer.book
    ws_name = "Resumen Ejecutivo"
    ws = workbook.add_worksheet(ws_name)
    writer.sheets[ws_name] = ws

    ws_aux = workbook.add_worksheet("_aux_charts")
    ws_aux.hide()
    _aux_row = [0]

    frs = fecha_ref.strftime("%d/%m/%Y")

    # --- datos base (incluir TODAS las administradoras) ---
    df_ref_base = df_all[df_all["FECHA"] == fecha_ref].copy()

    # Obtener TODAS las administradoras del dataset completo
    todas_admins_set = set(df_all["GRUPO_ADMIN"].unique())

    # Admins con datos en fecha_ref
    admins_en_ref = set()
    if not df_ref_base.empty:
        admins_en_ref = set(df_ref_base["GRUPO_ADMIN"].unique())

    # Para admins SIN datos en fecha_ref, agregar su última fecha disponible
    admins_sin_ref = todas_admins_set - admins_en_ref
    frames_ref = [df_ref_base] if not df_ref_base.empty else []

    for adm in sorted(admins_sin_ref):
        df_adm = df_all[(df_all["GRUPO_ADMIN"] == adm) &
                        df_all["PATRIMONIO"].notna()]
        if not df_adm.empty:
            ultima_fecha = df_adm["FECHA"].max()
            df_adm_uf = df_adm[df_adm["FECHA"] == ultima_fecha]
            frames_ref.append(df_adm_uf)
            log.info(
                f"  Resumen: {adm} sin datos al "
                f"{fecha_ref.strftime('%d/%m')}, "
                f"usando última fecha {ultima_fecha.strftime('%d/%m/%Y')}"
            )

    if not frames_ref:
        return
    df_ref = pd.concat(frames_ref, ignore_index=True)

    pat_admin = (df_ref.dropna(subset=["PATRIMONIO"])
                 .groupby("GRUPO_ADMIN")["PATRIMONIO"].sum()
                 .sort_values(ascending=False))
    if pat_admin.empty:
        return

    pat_admin_cat = (df_ref.dropna(subset=["PATRIMONIO"])
                     .groupby(["GRUPO_ADMIN", "CATEGORIA"])["PATRIMONIO"]
                     .sum().reset_index())

    n_fondos = df_ref["RUC"].nunique() if "RUC" in df_ref.columns else len(df_ref)

    # Filtrar "SIN INFO" del ranking (fondos no matcheados con catálogo)
    admins_reales = [a for a in pat_admin.index if a.upper() not in ("SIN INFO", "OTROS")]
    pat_admin = pat_admin.reindex(admins_reales)

    n_admins = len(pat_admin)
    total_mercado = pat_admin.sum()
    admins_orden = pat_admin.index.tolist()

    # --- Funciones auxiliares para datos previos ---
    def _pat_prev_admin(f_prev):
        if f_prev is None:
            return None
        d = df_all[df_all["FECHA"] == f_prev]
        if d.empty:
            return None
        return d.dropna(subset=["PATRIMONIO"]).groupby("GRUPO_ADMIN")["PATRIMONIO"].sum()

    def _pat_prev_cat(f_prev):
        if f_prev is None:
            return None
        d = df_all[df_all["FECHA"] == f_prev]
        if d.empty:
            return None
        return (d.dropna(subset=["PATRIMONIO"])
                .groupby(["GRUPO_ADMIN", "CATEGORIA"])["PATRIMONIO"].sum())

    pat_prev_a = _pat_prev_admin(fecha_prev)
    var_dia_a = pat_admin.subtract(pat_prev_a, fill_value=0) if pat_prev_a is not None else None
    var_total_dia = var_dia_a.sum() if var_dia_a is not None else 0.0

    pat_mes_a = _pat_prev_admin(fecha_mes_ant)
    var_mes_a = pat_admin.subtract(pat_mes_a, fill_value=0) if pat_mes_a is not None else None

    pat_anio_a = _pat_prev_admin(fecha_anio_ant)
    var_anio_a = pat_admin.subtract(pat_anio_a, fill_value=0) if pat_anio_a is not None else None

    pat_prev_c = _pat_prev_cat(fecha_prev)
    pat_mes_c  = _pat_prev_cat(fecha_mes_ant)
    pat_anio_c = _pat_prev_cat(fecha_anio_ant)

    # === PALETA INSTITUCIONAL ===
    _FN = FONT_INST
    AO = AZUL_FIDEVAL       # "#031F40" azul marino
    AC = AZUL_MEDIO         # "#11479C" azul medio
    ACL = "#D6E4F0"; AS = "#F5F5F5"  # ACL solo bordes, AS gris neutro
    GF = "#F5F5F5"; GB = "#D0D5DD"; GT = "#344054"
    VK = "#12B76A"; RK = "#F04438"; BL = "#FFFFFF"

    COLORES_CAT = [AC, "#4CAF50", "#FF9800", "#9C27B0",
                   "#E91E63", "#00BCD4", "#795548", "#9E9E9E"]
    COLORES_DON = [AO, AC, "#4CAF50", "#FF9800",
                   "#E91E63", "#00BCD4", "#9C27B0", "#795548",
                   "#607D8B", "#F44336", "#3F51B5", "#009688",
                   "#CDDC39", "#FF5722", "#8BC34A", "#03A9F4", "#FFC107"]

    # === FORMATOS ===
    fmt_kpi_tit = workbook.add_format({"font_size": 9, "font_color": "#667085",
        "align": "center", "valign": "vcenter", "font_name": _FN})
    _HBG = AO                            # headers/totales resumen: azul marino inst.
    fmt_kpi_val = workbook.add_format({"font_size": 20, "bold": True,
        "font_color": AO, "align": "center", "valign": "vcenter",
        "num_format": "#,##0", "font_name": _FN})
    fmt_kpi_usd = workbook.add_format({"font_size": 18, "bold": True,
        "font_color": AO, "align": "center", "valign": "vcenter",
        "num_format": '$#,##0,, "MM"', "font_name": _FN})
    fmt_kpi_brd = workbook.add_format({"bottom": 2, "bottom_color": GB})
    fmt_sec = workbook.add_format({"bold": True, "font_size": 13,
        "font_color": AO, "valign": "vcenter", "font_name": _FN})
    fmt_sec_ln = workbook.add_format({"bottom": 3, "bottom_color": GB})
    fmt_th = workbook.add_format({"bold": True, "font_size": 9,
        "font_color": "#FFFFFF", "bg_color": _HBG, "align": "center",
        "valign": "vcenter", "top": 1, "bottom": 1,
        "top_color": _HBG, "bottom_color": _HBG, "font_name": _FN})
    fmt_th_l = workbook.add_format({"bold": True, "font_size": 9,
        "font_color": "#FFFFFF", "bg_color": _HBG, "align": "left",
        "valign": "vcenter", "top": 1, "bottom": 1,
        "top_color": _HBG, "bottom_color": _HBG, "font_name": _FN})

    NMM = '#,##0,, "MM"'
    NMV = '+#,##0.00,, "MM";-#,##0.00,, "MM";0.00 "MM"'

    def _fr(bg, bold=False, num=NMM, color=GT, align="center"):
        return workbook.add_format({"font_size": 9, "font_color": color,
            "bg_color": bg, "align": align, "valign": "vcenter", "bold": bold,
            "num_format": num, "bottom": 1, "bottom_color": "#E4E7EC",
            "font_name": _FN})

    d1l = _fr(BL, True, align="left"); d1n = _fr(BL); d1p = _fr(BL, num="0.0%")
    d2l = _fr(GF, True, align="left"); d2n = _fr(GF); d2p = _fr(GF, num="0.0%")
    _FV_BG = "#E8F5E9"                   # FIDEVAL highlight: verde claro
    _FV_FC = "#1B5E20"                    # FIDEVAL texto: verde oscuro
    fvl = _fr(_FV_BG, True, color=_FV_FC, align="left")
    fvn = _fr(_FV_BG, True, color=_FV_FC)
    fvp = _fr(_FV_BG, True, color=_FV_FC, num="0.0%")

    rk  = _fr(BL, True, color="#667085")
    rka = _fr(GF, True, color="#667085")
    rkf = _fr(_FV_BG, True, color=_FV_FC)

    def _var_f(bg, positive):
        return workbook.add_format({"font_size": 9,
            "font_color": VK if positive else RK, "bg_color": bg,
            "align": "center", "valign": "vcenter", "bold": True,
            "num_format": NMV, "bottom": 1, "bottom_color": "#E4E7EC",
            "font_name": _FN})

    def _pct_f(bg, positive):
        return workbook.add_format({"font_size": 9,
            "font_color": VK if positive else RK, "bg_color": bg,
            "align": "center", "valign": "vcenter", "bold": True,
            "num_format": "+0.00%;-0.00%",
            "bottom": 1, "bottom_color": "#E4E7EC", "font_name": _FN})

    ftl = workbook.add_format({"font_size": 10, "bold": True, "font_color": "#FFFFFF",
        "bg_color": _HBG, "align": "left", "valign": "vcenter",
        "top": 2, "top_color": _HBG, "bottom": 2, "bottom_color": _HBG,
        "font_name": _FN})
    ftn = workbook.add_format({"font_size": 10, "bold": True, "font_color": "#FFFFFF",
        "bg_color": _HBG, "align": "center", "valign": "vcenter",
        "num_format": NMM, "top": 2, "top_color": _HBG, "bottom": 2, "bottom_color": _HBG,
        "font_name": _FN})
    ftp = workbook.add_format({"font_size": 10, "bold": True, "font_color": "#FFFFFF",
        "bg_color": _HBG, "align": "center", "valign": "vcenter",
        "num_format": "0.0%", "top": 2, "top_color": _HBG, "bottom": 2, "bottom_color": _HBG,
        "font_name": _FN})

    fvv = workbook.add_format({"font_size": 9, "font_color": _FV_FC, "bg_color": _FV_BG,
        "align": "center", "valign": "vcenter", "bold": True,
        "num_format": NMV, "bottom": 1, "bottom_color": "#E4E7EC",
        "font_name": _FN})
    fvpc = workbook.add_format({"font_size": 9, "font_color": _FV_FC, "bg_color": _FV_BG,
        "align": "center", "valign": "vcenter", "bold": True,
        "num_format": "+0.00%;-0.00%", "bottom": 1, "bottom_color": "#E4E7EC",
        "font_name": _FN})

    # ==== ENCABEZADO ====
    tc = max(12, len(admins_orden) + 2)
    escribir_encabezado(workbook, ws, tc, frs, "Resumen Ejecutivo", logo_path)

    # ==== SECCIÓN 1: KPI Cards ====
    row = ENCABEZADO_FILAS + 1
    kpi_cols = [0, 3, 6, 9]
    kpi_tits = ["TOTAL MERCADO", "ADMINISTRADORAS", "FONDOS ACTIVOS", "VARIACIÓN DÍA"]
    ws.set_row(row, 14)
    for i, (c, t) in enumerate(zip(kpi_cols, kpi_tits)):
        ws.merge_range(row, c, row, c+2, t, fmt_kpi_tit)
    row += 1; ws.set_row(row, 36)
    ws.merge_range(row, 0, row, 2, total_mercado, fmt_kpi_usd)
    ws.merge_range(row, 3, row, 5, n_admins, fmt_kpi_val)
    ws.merge_range(row, 6, row, 8, n_fondos, fmt_kpi_val)
    kv_f = workbook.add_format({"font_size": 18, "bold": True,
        "font_color": VK if var_total_dia >= 0 else RK,
        "align": "center", "valign": "vcenter",
        "num_format": '+$#,##0,, "MM";-$#,##0,, "MM"'})
    ws.merge_range(row, 9, row, 11, var_total_dia, kv_f)
    row += 1
    for c in range(tc+1):
        ws.write(row, c, "", fmt_kpi_brd)
    row += 2

    # ==== ANCHOS COLUMNAS MARKET SHARE ====
    ws.set_column(0, 0, 6)     # #
    ws.set_column(1, 2, 12)    # Administradora (merge)
    ws.set_column(3, 3, 16)    # Patrimonio (MM)
    ws.set_column(4, 5, 11)    # % Part. / % Acum.

    # ==== SECCIÓN 2: MARKET SHARE ====
    sec2 = row
    ws.merge_range(row, 0, row, 5, "PARTICIPACIÓN DE MERCADO", fmt_sec)
    for c in range(6): ws.write(row+1, c, "", fmt_sec_ln)
    row += 2
    ws.write(row, 0, "#", fmt_th)
    ws.merge_range(row, 1, row, 2, "Administradora", fmt_th_l)
    ws.write(row, 3, "Patrimonio (MM)", fmt_th)
    ws.write(row, 4, "% Part.", fmt_th)
    ws.write(row, 5, "% Acum.", fmt_th)
    ws.set_row(row, 22); row += 1
    t1s = row; pct_a = 0.0
    for i, adm in enumerate(admins_orden):
        v = pat_admin[adm]; pct = v/total_mercado if total_mercado else 0
        pct_a += pct; fv = adm == ADMIN_PRINCIPAL; alt = i%2==1
        ws.set_row(row, 20)
        if fv:
            ws.write_number(row, 0, i+1, rkf)
            ws.merge_range(row, 1, row, 2, adm, fvl)
            ws.write_number(row, 3, v, fvn)
            ws.write_number(row, 4, pct, fvp)
            ws.write_number(row, 5, pct_a, fvp)
        else:
            ws.write_number(row, 0, i+1, rka if alt else rk)
            ws.merge_range(row, 1, row, 2, adm, d2l if alt else d1l)
            ws.write_number(row, 3, v, d2n if alt else d1n)
            ws.write_number(row, 4, pct, d2p if alt else d1p)
            ws.write_number(row, 5, pct_a, d2p if alt else d1p)
        row += 1
    t1e = row - 1
    ws.set_row(row, 22)
    ws.write(row, 0, "", ftl)
    ws.merge_range(row, 1, row, 2, "TOTAL MERCADO", ftl)
    ws.write_number(row, 3, total_mercado, ftn)
    ws.write_number(row, 4, 1.0, ftp)
    ws.write(row, 5, "", ftp)
    row += 1

    # Bar chart MS (horizontal)
    ch1 = workbook.add_chart({"type": "bar"})
    _bar_points = []
    for _bi in range(len(admins_orden)):
        if admins_orden[_bi] == ADMIN_PRINCIPAL:
            _bar_points.append({"fill": {"color": AO}})
        else:
            _bar_points.append({"fill": {"color": AC}})
    ch1.add_series({"name": "Patrimonio",
        "categories": [ws_name, t1s, 1, t1e, 1],
        "values": [ws_name, t1s, 3, t1e, 3],
        "points": _bar_points,
        "gap": 60,
        "data_labels": {"value": True, "num_format": '$#,##0,, "MM"',
                        "font": {"size": 7, "color": GT},
                        "position": "outside_end"}})
    ch1.set_title({"name": "Participación de Mercado",
        "name_font": {"size": 11, "bold": True, "color": AO}})
    ch1.set_legend({"none": True})
    ch1.set_size({"width": 500, "height": max(360, 24 * len(admins_orden))})
    ch1.set_style(26)
    ch1.set_chartarea({"border": {"none": True}, "fill": {"none": True}})
    ch1.set_plotarea({"border": {"none": True}, "fill": {"none": True}})
    ch1.set_y_axis({"reverse": True, "major_gridlines": {"visible": False},
        "num_font": {"size": 7, "color": GT}})
    ch1.set_x_axis({"num_format": '$#,##0,, "MM"',
        "num_font": {"size": 7, "color": GT},
        "major_gridlines": {"visible": True,
                            "line": {"color": "#E4E7EC", "dash_type": "dash"}}})
    ws.insert_chart(sec2+2, 7, ch1, {"x_offset": 10})
    row += 1

    # ==== SECCIÓN 3: COMPOSICIÓN POR CATEGORÍA ====
    row = max(row, sec2+24) + 1
    sec3 = row
    ws.merge_range(row, 0, row, 5, "COMPOSICIÓN POR CATEGORÍA DE PLAZO", fmt_sec)
    for c in range(tc+1): ws.write(row+1, c, "", fmt_sec_ln)
    row += 2

    piv_c = pat_admin_cat.pivot_table(values="PATRIMONIO", index="GRUPO_ADMIN",
                                      columns="CATEGORIA", aggfunc="sum", fill_value=0)
    all_cats = list(CATEGORIAS_PLAZO)
    for cat in all_cats:
        if cat not in piv_c.columns:
            piv_c[cat] = 0.0
    piv_c = piv_c.reindex(columns=all_cats, fill_value=0)
    piv_c = piv_c.reindex(admins_orden, fill_value=0)

    def _ch(bg_c):
        return workbook.add_format({"bold": True, "font_size": 8,
            "font_color": "#FFFFFF", "bg_color": bg_c, "align": "center",
            "valign": "vcenter", "text_wrap": True,
            "top": 1, "bottom": 1, "top_color": bg_c, "bottom_color": bg_c})

    ws.write(row, 0, "Administradora", fmt_th_l)
    for ci, cat in enumerate(all_cats):
        ws.write(row, ci+1, cat,
                 _ch(COLORES_CAT[ci] if ci < len(COLORES_CAT) else "#9E9E9E"))
    ws.write(row, len(all_cats)+1, "Total", fmt_th)
    ws.set_row(row, 30); row += 1
    t2s = row
    for i, adm in enumerate(admins_orden):
        fv = adm == ADMIN_PRINCIPAL; alt = i%2==1; ws.set_row(row, 18)
        if fv:
            ws.write(row, 0, adm, fvl)
            for ci, cat in enumerate(all_cats):
                ws.write_number(row, ci+1,
                                piv_c.loc[adm, cat] if adm in piv_c.index else 0, fvn)
            ws.write_number(row, len(all_cats)+1, pat_admin[adm], fvn)
        else:
            ws.write(row, 0, adm, d2l if alt else d1l)
            for ci, cat in enumerate(all_cats):
                ws.write_number(row, ci+1,
                                piv_c.loc[adm, cat] if adm in piv_c.index else 0,
                                d2n if alt else d1n)
            ws.write_number(row, len(all_cats)+1, pat_admin[adm], d2n if alt else d1n)
        row += 1
    t2e = row - 1
    ws.set_row(row, 22)
    ws.write(row, 0, "TOTAL MERCADO", ftl)
    for ci, cat in enumerate(all_cats):
        ws.write_number(row, ci+1, piv_c[cat].sum(), ftn)
    ws.write_number(row, len(all_cats)+1, total_mercado, ftn)
    row += 1

    # Pie chart categoría
    ccd = [(cat, piv_c[cat].sum(), ci)
           for ci, cat in enumerate(all_cats) if piv_c[cat].sum() > 0]
    if ccd:
        pa_s = _aux_row[0]
        for idx, (cat, tv, ci) in enumerate(ccd):
            ws_aux.write(pa_s+idx, 0, cat)
            ws_aux.write_number(pa_s+idx, 1, tv)
        pa_e = pa_s + len(ccd) - 1
        _aux_row[0] = pa_e + 2
        ch2 = workbook.add_chart({"type": "pie"})
        ch2.add_series({"name": "Composición",
            "categories": ["_aux_charts", pa_s, 0, pa_e, 0],
            "values": ["_aux_charts", pa_s, 1, pa_e, 1],
            "points": [{"fill": {"color": COLORES_CAT[it[2]]
                        if it[2] < len(COLORES_CAT) else "#9E9E9E"}} for it in ccd],
            "data_labels": {"percentage": True, "leader_lines": True,
                            "position": "outside_end",
                            "font": {"size": 8, "color": GT}}})
        ch2.set_title({"name": "Composición por Categoría de Plazo",
            "name_font": {"size": 11, "bold": True, "color": AO}})
        ch2.set_legend({"position": "right", "font": {"size": 8, "color": GT}})
        ch2.set_size({"width": 640, "height": 400})
        ch2.set_chartarea({"border": {"none": True}, "fill": {"none": True}})
        ch2.set_plotarea({"layout": {"x": 0.08, "y": 0.15,
                                     "width": 0.50, "height": 0.70}})
        ch2.set_style(26)
        ws.insert_chart(row+1, 0, ch2, {"x_offset": 15})
        row += 25

    # ==================================================================
    # SECCIÓN 4: VARIACIÓN POR PLAZO Y ADMIN (con categorías desplegadas)
    # ==================================================================
    if var_dia_a is not None:
        row += 2
        ws.merge_range(row, 0, row, 8,
                       "VARIACIÓN POR PLAZO Y ADMINISTRADORA", fmt_sec)
        for c in range(9): ws.write(row+1, c, "", fmt_sec_ln)
        row += 2

        fmt_cl = workbook.add_format({"font_size": 8, "font_color": "#667085",
            "bg_color": BL, "align": "left", "valign": "vcenter",
            "italic": True, "indent": 2,
            "bottom": 1, "bottom_color": "#E4E7EC"})
        fmt_cn = workbook.add_format({"font_size": 8, "font_color": "#667085",
            "bg_color": BL, "align": "center", "valign": "vcenter",
            "num_format": NMM, "bottom": 1, "bottom_color": "#E4E7EC"})

        # Headers
        ws.write(row, 0, "#", fmt_th)
        ws.merge_range(row, 1, row, 2, "Administradora / Plazo", fmt_th_l)
        ws.write(row, 3, "Pat. Actual\n(MM)", fmt_th)
        col_hdr = 4
        var_labels = []
        if fecha_prev:
            ws.write(row, col_hdr, "Var Día", fmt_th)
            ws.write(row, col_hdr+1, "Var Día %", fmt_th)
            var_labels.append(("dia", col_hdr, col_hdr+1))
            col_hdr += 2
        if fecha_mes_ant:
            ws.write(row, col_hdr, "Var Mes", fmt_th)
            ws.write(row, col_hdr+1, "Var Mes %", fmt_th)
            var_labels.append(("mes", col_hdr, col_hdr+1))
            col_hdr += 2
        if fecha_anio_ant:
            ws.write(row, col_hdr, "Var Año", fmt_th)
            ws.write(row, col_hdr+1, "Var Año %", fmt_th)
            var_labels.append(("anio", col_hdr, col_hdr+1))
            col_hdr += 2
        ws.set_row(row, 28)
        row += 1

        _pac_ref = pat_admin_cat.set_index(["GRUPO_ADMIN", "CATEGORIA"])

        for i, adm in enumerate(admins_orden):
            fv = adm == ADMIN_PRINCIPAL; alt = i%2==1
            ws.set_row(row, 20)
            vp_a = pat_admin.get(adm, 0)

            if fv:
                ws.write_number(row, 0, i+1, rkf)
                ws.merge_range(row, 1, row, 2, adm, fvl)
                ws.write_number(row, 3, vp_a, fvn)
            else:
                ws.write_number(row, 0, i+1, rka if alt else rk)
                ws.merge_range(row, 1, row, 2, adm, d2l if alt else d1l)
                ws.write_number(row, 3, vp_a, d2n if alt else d1n)

            # Variaciones admin
            for vtype, c_abs, c_pct in var_labels:
                if vtype == "dia":
                    va = var_dia_a.get(adm, 0) if var_dia_a is not None else 0
                    prev = pat_prev_a.get(adm, 0) if pat_prev_a is not None else 0
                elif vtype == "mes":
                    va = var_mes_a.get(adm, 0) if var_mes_a is not None else 0
                    prev = pat_mes_a.get(adm, 0) if pat_mes_a is not None else 0
                else:
                    va = var_anio_a.get(adm, 0) if var_anio_a is not None else 0
                    prev = pat_anio_a.get(adm, 0) if pat_anio_a is not None else 0
                pct_v = va / abs(prev) if prev != 0 else 0
                if fv:
                    ws.write_number(row, c_abs, va, fvv)
                    ws.write_number(row, c_pct, pct_v, fvpc)
                else:
                    vf1 = _var_f(GF if alt else BL, va >= 0)
                    pf1 = _pct_f(GF if alt else BL, va >= 0)
                    ws.write_number(row, c_abs, va, vf1)
                    ws.write_number(row, c_pct, pct_v, pf1)
            row += 1

            # Sub-filas categoría (TODAS las 7)
            for cat in CATEGORIAS_PLAZO:
                cr = 0.0
                if (adm, cat) in _pac_ref.index:
                    cv = _pac_ref.loc[(adm, cat), "PATRIMONIO"]
                    cr = float(cv.sum()) if hasattr(cv, "__iter__") else float(cv)

                ws.set_row(row, 16, None, {"level": 1, "hidden": False})
                ws.write(row, 0, "", fmt_cl)
                ws.merge_range(row, 1, row, 2, f"  {cat}", fmt_cl)
                ws.write_number(row, 3, cr, fmt_cn)

                for vtype, c_abs, c_pct in var_labels:
                    if vtype == "dia": prev_s = pat_prev_c
                    elif vtype == "mes": prev_s = pat_mes_c
                    else: prev_s = pat_anio_c
                    cp = 0.0
                    if prev_s is not None and (adm, cat) in prev_s.index:
                        cp = float(prev_s.loc[(adm, cat)])
                    cv_val = cr - cp
                    pv = cv_val / abs(cp) if cp != 0 else 0
                    cf = workbook.add_format({"font_size": 8,
                        "font_color": VK if cv_val >= 0 else RK, "bg_color": BL,
                        "align": "center", "valign": "vcenter",
                        "num_format": NMV, "bottom": 1, "bottom_color": "#E4E7EC"})
                    pf = workbook.add_format({"font_size": 8,
                        "font_color": VK if cv_val >= 0 else RK, "bg_color": BL,
                        "align": "center", "valign": "vcenter",
                        "num_format": "+0.00%;-0.00%",
                        "bottom": 1, "bottom_color": "#E4E7EC"})
                    ws.write_number(row, c_abs, cv_val, cf)
                    ws.write_number(row, c_pct, pv, pf)
                row += 1

        # TOTAL
        ws.set_row(row, 22)
        ws.write(row, 0, "", ftl)
        ws.merge_range(row, 1, row, 2, "TOTAL MERCADO", ftl)
        ws.write_number(row, 3, total_mercado, ftn)
        for vtype, c_abs, c_pct in var_labels:
            if vtype == "dia":
                vt_val = var_dia_a.sum() if var_dia_a is not None else 0
                prev_t = pat_prev_a.sum() if pat_prev_a is not None else 0
            elif vtype == "mes":
                vt_val = var_mes_a.sum() if var_mes_a is not None else 0
                prev_t = pat_mes_a.sum() if pat_mes_a is not None else 0
            else:
                vt_val = var_anio_a.sum() if var_anio_a is not None else 0
                prev_t = pat_anio_a.sum() if pat_anio_a is not None else 0
            pct_t = vt_val / abs(prev_t) if prev_t != 0 else 0
            ws.write_number(row, c_abs, vt_val, ftn)
            ws.write_number(row, c_pct, pct_t, ftp)
        row += 2

    # ==================================================================
    # SECCIÓN 5: MATRIZ CATEGORÍA × ADMINISTRADORA
    # ==================================================================
    row += 1
    ws.merge_range(row, 0, row, 8,
                   "MATRIZ DE VARIACIÓN: CATEGORÍA × ADMINISTRADORA", fmt_sec)
    for c in range(9): ws.write(row+1, c, "", fmt_sec_ln)
    row += 2

    # Datos indexados
    _pac_ref_idx = pat_admin_cat.set_index(["GRUPO_ADMIN", "CATEGORIA"])
    n_adm = len(admins_orden)

    def _get_cat_val(idx_data, adm, cat):
        """Obtener valor de patrimonio de un índice (admin, cat)."""
        if idx_data is None:
            return 0.0
        try:
            if (adm, cat) in idx_data.index:
                v = idx_data.loc[(adm, cat)]
                return float(v.sum()) if hasattr(v, "__iter__") else float(v)
        except Exception:
            pass
        return 0.0

    def _write_matrix(row_start, titulo, prev_cat_data, is_variation):
        """Escribir una sub-matriz Categoría×Admin."""
        r = row_start
        # Sub-título
        fmt_sub_t = workbook.add_format({"bold": True, "font_size": 11,
            "font_color": AO, "valign": "vcenter", "font_name": _FN})
        ws.merge_range(r, 0, r, n_adm+1, titulo, fmt_sub_t)
        r += 1

        # Header: Categoría | Admin1 | Admin2 | ... | TOTAL
        _MH = AO                          # matrix headers: azul marino inst.
        fmt_mth = workbook.add_format({"bold": True, "font_size": 7,
            "font_color": "#FFFFFF", "bg_color": _MH, "align": "center",
            "valign": "vcenter", "text_wrap": True, "rotation": 90,
            "bottom": 1, "bottom_color": _MH, "font_name": _FN})
        fmt_mth_l = workbook.add_format({"bold": True, "font_size": 8,
            "font_color": "#FFFFFF", "bg_color": _MH, "align": "left",
            "valign": "vcenter", "bottom": 1, "bottom_color": _MH,
            "font_name": _FN})
        fmt_mth_t = workbook.add_format({"bold": True, "font_size": 8,
            "font_color": "#FFFFFF", "bg_color": _MH, "align": "center",
            "valign": "vcenter", "bottom": 1, "bottom_color": _MH,
            "font_name": _FN})

        ws.write(r, 0, "Categoría", fmt_mth_l)
        for j, adm in enumerate(admins_orden):
            ws.write(r, j+1, adm, fmt_mth)
        ws.write(r, n_adm+1, "TOTAL", fmt_mth_t)
        ws.set_row(r, 60)
        r += 1

        # Rows: cada categoría
        fmt_cat_m = workbook.add_format({"font_size": 8, "bold": True,
            "font_color": AO, "bg_color": BL, "align": "left",
            "valign": "vcenter", "bottom": 1, "bottom_color": "#E4E7EC",
            "font_name": _FN})

        for ci, cat in enumerate(CATEGORIAS_PLAZO):
            alt_bg = "#F5F5F5" if ci % 2 == 1 else BL
            ws.set_row(r, 18)
            ws.write(r, 0, cat, fmt_cat_m)
            total_cat = 0.0

            for j, adm in enumerate(admins_orden):
                ref_v = _get_cat_val(_pac_ref_idx, adm, cat)

                if is_variation:
                    prev_v = _get_cat_val(prev_cat_data, adm, cat)
                    val = ref_v - prev_v
                else:
                    val = ref_v

                total_cat += val

                if is_variation:
                    fc_clr = VK if val > 0 else (RK if val < 0 else "#9E9E9E")
                    nf = NMV if abs(val) >= 1e3 else "+#,##0.00;-#,##0.00;0"
                else:
                    fc_clr = GT
                    nf = NMM

                cf = workbook.add_format({"font_size": 7,
                    "font_color": fc_clr, "bg_color": alt_bg,
                    "align": "center", "valign": "vcenter",
                    "num_format": nf,
                    "bottom": 1, "bottom_color": "#E4E7EC"})
                ws.write_number(r, j+1, val, cf)

            # Total fila
            if is_variation:
                fc_t = VK if total_cat > 0 else (RK if total_cat < 0 else GT)
                ft_c = workbook.add_format({"font_size": 8, "bold": True,
                    "font_name": _FN, "font_color": fc_t, "bg_color": "#F5F5F5",
                    "align": "center", "valign": "vcenter",
                    "num_format": NMV, "bottom": 1, "bottom_color": "#E4E7EC"})
            else:
                ft_c = workbook.add_format({"font_size": 8, "bold": True,
                    "font_name": _FN, "font_color": AO, "bg_color": "#F5F5F5",
                    "align": "center", "valign": "vcenter",
                    "num_format": NMM, "bottom": 1, "bottom_color": "#E4E7EC"})
            ws.write_number(r, n_adm+1, total_cat, ft_c)
            r += 1

        # TOTAL row
        ws.set_row(r, 20)
        ws.write(r, 0, "TOTAL", ftl)
        for j, adm in enumerate(admins_orden):
            total_adm = 0.0
            for cat in CATEGORIAS_PLAZO:
                ref_v = _get_cat_val(_pac_ref_idx, adm, cat)
                if is_variation:
                    prev_v = _get_cat_val(prev_cat_data, adm, cat)
                    total_adm += (ref_v - prev_v)
                else:
                    total_adm += ref_v
            ws.write_number(r, j+1, total_adm, ftn)
        # Gran total
        grand = 0.0
        for cat in CATEGORIAS_PLAZO:
            for adm in admins_orden:
                rv = _get_cat_val(_pac_ref_idx, adm, cat)
                if is_variation:
                    pv = _get_cat_val(prev_cat_data, adm, cat)
                    grand += (rv - pv)
                else:
                    grand += rv
        ws.write_number(r, n_adm+1, grand, ftn)
        r += 1
        return r

    # --- Matriz 1: Patrimonio Actual ---
    row = _write_matrix(row, f"Patrimonio Actual ({frs})", None, False)
    row += 1

    # --- Matriz 2: Variación Diaria ---
    if pat_prev_c is not None:
        pfr = fecha_prev.strftime('%d/%m') if fecha_prev else ""
        row = _write_matrix(row,
            f"Variación Diaria ({frs} vs {pfr})", pat_prev_c, True)
        row += 1

    # --- Matriz 3: Variación Mensual ---
    if pat_mes_c is not None:
        mfr = fecha_mes_ant.strftime('%d/%m') if fecha_mes_ant else ""
        row = _write_matrix(row,
            f"Variación Mensual ({frs} vs {mfr})", pat_mes_c, True)
        row += 1

    # --- Matriz 4: Variación Anual ---
    if pat_anio_c is not None:
        afr = fecha_anio_ant.strftime('%d/%m/%Y') if fecha_anio_ant else ""
        row = _write_matrix(row,
            f"Variación Anual ({frs} vs {afr})", pat_anio_c, True)
        row += 1

    # --- Matriz 5: Market Share (% Participación por Categoría) ---
    def _write_market_share_matrix(row_start):
        """Escribir matriz de Market Share: % que cada admin tiene en cada categoría."""
        r = row_start
        # Sub-título
        fmt_ms_t = workbook.add_format({"bold": True, "font_size": 11,
            "font_color": AO, "valign": "vcenter", "font_name": _FN})
        ws.merge_range(r, 0, r, n_adm+1,
                       f"Market Share por Categoría ({frs})", fmt_ms_t)
        r += 1

        # Header: Categoría | Admin1 | Admin2 | ... | TOTAL
        _MH = AO
        fmt_msh = workbook.add_format({"bold": True, "font_size": 7,
            "font_color": "#FFFFFF", "bg_color": _MH, "align": "center",
            "valign": "vcenter", "text_wrap": True, "rotation": 90,
            "bottom": 1, "bottom_color": _MH, "font_name": _FN})
        fmt_msh_l = workbook.add_format({"bold": True, "font_size": 8,
            "font_color": "#FFFFFF", "bg_color": _MH, "align": "left",
            "valign": "vcenter", "bottom": 1, "bottom_color": _MH,
            "font_name": _FN})
        fmt_msh_t = workbook.add_format({"bold": True, "font_size": 8,
            "font_color": "#FFFFFF", "bg_color": _MH, "align": "center",
            "valign": "vcenter", "bottom": 1, "bottom_color": _MH,
            "font_name": _FN})

        ws.write(r, 0, "Categoría", fmt_msh_l)
        for j, adm in enumerate(admins_orden):
            ws.write(r, j+1, adm, fmt_msh)
        ws.write(r, n_adm+1, "TOTAL", fmt_msh_t)
        ws.set_row(r, 60)
        r += 1

        # Formato de categoría (label izquierdo)
        fmt_ms_cat = workbook.add_format({"font_size": 8, "bold": True,
            "font_color": AO, "bg_color": BL, "align": "left",
            "valign": "vcenter", "bottom": 1, "bottom_color": "#E4E7EC",
            "font_name": _FN})

        # Rows: cada categoría → % que cada admin tiene del total de esa categoría
        for ci, cat in enumerate(CATEGORIAS_PLAZO):
            alt_bg = "#F5F5F5" if ci % 2 == 1 else BL
            ws.set_row(r, 18)
            ws.write(r, 0, cat, fmt_ms_cat)

            # Total de patrimonio en esta categoría (suma todas las admins)
            total_cat = 0.0
            vals_adm = []
            for adm in admins_orden:
                v = _get_cat_val(_pac_ref_idx, adm, cat)
                vals_adm.append(v)
                total_cat += v

            for j, (adm, val) in enumerate(zip(admins_orden, vals_adm)):
                pct = val / total_cat if total_cat > 0 else 0.0
                is_fv = adm == ADMIN_PRINCIPAL

                if is_fv:
                    cf = workbook.add_format({"font_size": 7, "bold": True,
                        "font_color": _FV_FC, "bg_color": _FV_BG,
                        "align": "center", "valign": "vcenter",
                        "num_format": "0.0%",
                        "bottom": 1, "bottom_color": "#E4E7EC",
                        "font_name": _FN})
                else:
                    cf = workbook.add_format({"font_size": 7,
                        "font_color": GT, "bg_color": alt_bg,
                        "align": "center", "valign": "vcenter",
                        "num_format": "0.0%",
                        "bottom": 1, "bottom_color": "#E4E7EC",
                        "font_name": _FN})
                ws.write_number(r, j+1, pct, cf)

            # Total fila = 100% (si hay datos)
            fmt_ms_tot_r = workbook.add_format({"font_size": 8, "bold": True,
                "font_name": _FN, "font_color": AO, "bg_color": "#F5F5F5",
                "align": "center", "valign": "vcenter",
                "num_format": "0.0%", "bottom": 1, "bottom_color": "#E4E7EC"})
            ws.write_number(r, n_adm+1, 1.0 if total_cat > 0 else 0.0,
                            fmt_ms_tot_r)
            r += 1

        # TOTAL row: % de cada admin sobre el total del mercado
        ws.set_row(r, 20)
        ws.write(r, 0, "TOTAL", ftl)
        for j, adm in enumerate(admins_orden):
            total_adm = 0.0
            for cat in CATEGORIAS_PLAZO:
                total_adm += _get_cat_val(_pac_ref_idx, adm, cat)
            pct_adm = total_adm / total_mercado if total_mercado > 0 else 0.0
            ws.write_number(r, j+1, pct_adm, ftp)
        ws.write_number(r, n_adm+1, 1.0, ftp)
        r += 1
        return r

    row = _write_market_share_matrix(row)
    row += 1

    # --- Matriz 6: Variación Diaria del Market Share ---
    def _write_ms_variation_matrix(row_start):
        """Escribir variación diaria del Market Share (pp = puntos porcentuales).
        Compara el % de participación actual vs el día anterior."""
        if pat_prev_c is None:
            return row_start
        r = row_start

        pfr = fecha_prev.strftime('%d/%m/%Y') if fecha_prev else ""

        # Calcular market share del día anterior
        # Total mercado día anterior
        total_prev = 0.0
        for adm in admins_orden:
            for cat in CATEGORIAS_PLAZO:
                total_prev += _get_cat_val(pat_prev_c, adm, cat)

        # Sub-título
        fmt_msv_t = workbook.add_format({"bold": True, "font_size": 11,
            "font_color": AO, "valign": "vcenter", "font_name": _FN})
        ws.merge_range(r, 0, r, n_adm+1,
                       f"Variación Diaria Market Share ({frs} vs {pfr})",
                       fmt_msv_t)
        r += 1

        # Header
        _MH = AO
        fmt_mvh = workbook.add_format({"bold": True, "font_size": 7,
            "font_color": "#FFFFFF", "bg_color": _MH, "align": "center",
            "valign": "vcenter", "text_wrap": True, "rotation": 90,
            "bottom": 1, "bottom_color": _MH, "font_name": _FN})
        fmt_mvh_l = workbook.add_format({"bold": True, "font_size": 8,
            "font_color": "#FFFFFF", "bg_color": _MH, "align": "left",
            "valign": "vcenter", "bottom": 1, "bottom_color": _MH,
            "font_name": _FN})
        fmt_mvh_t = workbook.add_format({"bold": True, "font_size": 8,
            "font_color": "#FFFFFF", "bg_color": _MH, "align": "center",
            "valign": "vcenter", "bottom": 1, "bottom_color": _MH,
            "font_name": _FN})

        ws.write(r, 0, "Categoría", fmt_mvh_l)
        for j, adm in enumerate(admins_orden):
            ws.write(r, j+1, adm, fmt_mvh)
        ws.write(r, n_adm+1, "TOTAL", fmt_mvh_t)
        ws.set_row(r, 60)
        r += 1

        # Formato de categoría
        fmt_mvcat = workbook.add_format({"font_size": 8, "bold": True,
            "font_color": AO, "bg_color": BL, "align": "left",
            "valign": "vcenter", "bottom": 1, "bottom_color": "#E4E7EC",
            "font_name": _FN})

        # pp = puntos porcentuales: formato "+0.00 pp;-0.00 pp;0.00 pp"
        _PP_FMT = '+0.00"pp";-0.00"pp";0.00"pp"'

        for ci, cat in enumerate(CATEGORIAS_PLAZO):
            alt_bg = "#F5F5F5" if ci % 2 == 1 else BL
            ws.set_row(r, 18)
            ws.write(r, 0, cat, fmt_mvcat)

            # Total categoría actual y previa
            total_cat_ref = 0.0
            total_cat_prev = 0.0
            vals_ref = []
            vals_prev = []
            for adm in admins_orden:
                vr = _get_cat_val(_pac_ref_idx, adm, cat)
                vp = _get_cat_val(pat_prev_c, adm, cat)
                vals_ref.append(vr)
                vals_prev.append(vp)
                total_cat_ref += vr
                total_cat_prev += vp

            total_var_cat = 0.0
            for j, (adm, vr, vp) in enumerate(
                    zip(admins_orden, vals_ref, vals_prev)):
                pct_ref = vr / total_cat_ref if total_cat_ref > 0 else 0.0
                pct_prev = vp / total_cat_prev if total_cat_prev > 0 else 0.0
                # Variación en puntos porcentuales (×100 para display)
                delta_pp = (pct_ref - pct_prev) * 100
                total_var_cat += delta_pp

                is_fv = adm == ADMIN_PRINCIPAL
                fc = VK if delta_pp > 0 else (RK if delta_pp < 0 else "#9E9E9E")

                if is_fv:
                    cf = workbook.add_format({"font_size": 7, "bold": True,
                        "font_color": _FV_FC if delta_pp == 0 else
                                      ("#1B5E20" if delta_pp > 0 else "#B71C1C"),
                        "bg_color": _FV_BG,
                        "align": "center", "valign": "vcenter",
                        "num_format": _PP_FMT,
                        "bottom": 1, "bottom_color": "#E4E7EC",
                        "font_name": _FN})
                else:
                    cf = workbook.add_format({"font_size": 7,
                        "font_color": fc, "bg_color": alt_bg,
                        "align": "center", "valign": "vcenter",
                        "num_format": _PP_FMT,
                        "bottom": 1, "bottom_color": "#E4E7EC",
                        "font_name": _FN})
                ws.write_number(r, j+1, delta_pp, cf)

            # Total fila (debe sumar ~0 pp)
            fmt_mvt_r = workbook.add_format({"font_size": 8, "bold": True,
                "font_name": _FN, "font_color": AO, "bg_color": "#F5F5F5",
                "align": "center", "valign": "vcenter",
                "num_format": _PP_FMT,
                "bottom": 1, "bottom_color": "#E4E7EC"})
            ws.write_number(r, n_adm+1, total_var_cat, fmt_mvt_r)
            r += 1

        # TOTAL row: variación del market share global
        ws.set_row(r, 20)
        ws.write(r, 0, "TOTAL", ftl)
        fmt_mvt_g = workbook.add_format({"font_size": 10, "bold": True,
            "font_color": "#FFFFFF", "bg_color": _HBG,
            "align": "center", "valign": "vcenter",
            "num_format": _PP_FMT,
            "top": 2, "top_color": _HBG, "bottom": 2, "bottom_color": _HBG,
            "font_name": _FN})
        for j, adm in enumerate(admins_orden):
            total_ref_adm = 0.0
            total_prev_adm = 0.0
            for cat in CATEGORIAS_PLAZO:
                total_ref_adm += _get_cat_val(_pac_ref_idx, adm, cat)
                total_prev_adm += _get_cat_val(pat_prev_c, adm, cat)
            pct_ref_g = total_ref_adm / total_mercado if total_mercado > 0 else 0
            pct_prev_g = (total_prev_adm / total_prev
                          if total_prev > 0 else 0)
            delta_g = (pct_ref_g - pct_prev_g) * 100
            ws.write_number(r, j+1, delta_g, fmt_mvt_g)
        ws.write_number(r, n_adm+1, 0.0, fmt_mvt_g)
        r += 1
        return r

    row = _write_ms_variation_matrix(row)

    # === COLUMNAS ===
    ws.set_column(0, 0, 22)
    ws.set_column(1, n_adm + 1, 12)

    ws.outline_settings(True, False, False, False)
    ws.hide_gridlines(2)
    ws.set_landscape(); ws.set_paper(9); ws.fit_to_pages(1, 0)
    log.info("  Resumen Ejecutivo creado (matrices Categoría×Admin + Market Share)")


# ===========================================================================
# FUNCIÓN PRINCIPAL
# ===========================================================================

def generar_reporte_visual() -> str | None:
    log.info("=" * 70)
    log.info("REPORTE VISUAL — Admin → Categoría (7 fijas) → Fondo Individual")
    log.info("Clasificación: permanencia_dias → nombre fondo → categoria_plazo")
    log.info("=" * 70)

    consolidado_path = encontrar_consolidado(OUTPUT_DIR)
    if consolidado_path is None:
        log.error(f"No se encontró CONSOLIDADO en {OUTPUT_DIR}")
        return None
    log.info(f"Consolidado: {consolidado_path.name}")

    catalogo = cargar_catalogo(OUTPUT_DIR)
    col_nombre_fondo = encontrar_col_nombre_fondo(catalogo) if catalogo is not None else None

    mapeo_csv_clasif = cargar_clasificacion_csv(None)

    # Intentar XLSX primero (fuente de verdad del script 05)
    df_caract = None  # para referencia en hoja INFO
    mapeo_caract_xlsx, mapeo_nombre_xlsx, mapeo_perm_xlsx = \
        cargar_caracteristicas_xlsx()

    if mapeo_caract_xlsx:
        log.info("  ✓ Clasificación cargada desde XLSX de características")
        mapeo_caract = mapeo_caract_xlsx
        mapeo_nombre_fondo = mapeo_nombre_xlsx
        mapeo_permanencia = mapeo_perm_xlsx
    else:
        log.info("  XLSX no disponible, intentando CSV como fallback...")
        df_caract, mapeo_caract, mapeo_nombre_fondo, mapeo_permanencia = \
            cargar_caracteristicas_csv(None)

    # Log distribución de categorías
    if mapeo_caract:
        from collections import Counter
        dist = Counter(mapeo_caract.values())
        log.info("  Distribución categorías (características):")
        for cat in CATEGORIAS_PLAZO:
            if dist.get(cat, 0) > 0:
                log.info(f"    {cat}: {dist[cat]}")

    # Leer hojas
    xls = pd.ExcelFile(consolidado_path, engine="openpyxl")
    hojas_datos = [h for h in xls.sheet_names if h.upper() not in HOJAS_EXCLUIR]
    log.info(f"Hojas datos: {hojas_datos}")
    if not hojas_datos:
        log.error("Sin hojas de datos"); return None

    frames = []
    for hoja in hojas_datos:
        df = leer_hoja_consolidado(consolidado_path, hoja)
        if df is None:
            log.info(f"  Hoja '{hoja}': omitida (sin datos o sin fila cabecera)")
            continue

        log.info(f"  Hoja '{hoja}': {len(df)} filas, cols: {list(df.columns)[:8]}...")

        col_fecha = None
        for c in df.columns:
            if "fecha" in c.lower():
                col_fecha = c; break
        if col_fecha is None:
            log.info(f"  Hoja '{hoja}': omitida (sin columna 'fecha')")
            continue

        col_pat = buscar_columna_metrica(list(df.columns), KW_PATRIMONIO)
        col_par = buscar_columna_metrica(list(df.columns), KW_PARTICIPES,
                                         excluir=KW_PARTICIPES_EXCLUIR)
        if col_par is None:
            col_par = buscar_columna_metrica(list(df.columns), KW_PARTICIPES)
        if col_pat is None and col_par is None:
            log.info(
                f"  Hoja '{hoja}': omitida "
                f"(sin columna patrimonio/partícipes)"
            )
            continue

        log.info(
            f"  Hoja '{hoja}': fecha='{col_fecha}', "
            f"patrimonio='{col_pat}', participes='{col_par}'"
        )

        df["RUC"] = df["ARCHIVO_ORIGEN"].apply(extraer_ruc_de_archivo)

        # Diagnóstico: RUCs extraídos
        rucs_unicos = df["RUC"].nunique()
        sample_rucs = df["RUC"].unique()[:5].tolist()
        log.info(
            f"  Hoja '{hoja}': {rucs_unicos} RUCs únicos extraídos, "
            f"muestra: {sample_rucs}"
        )

        if catalogo is not None and "ruc" in catalogo.columns:
            cols_cat = ["ruc"]
            rename = {"ruc": "RUC"}
            if "administradora" in catalogo.columns:
                cols_cat.append("administradora")
                rename["administradora"] = "ADMIN_ORIG"
            if col_nombre_fondo and col_nombre_fondo in catalogo.columns:
                cols_cat.append(col_nombre_fondo)
                rename[col_nombre_fondo] = "NOMBRE_FONDO"
            cat = catalogo[cols_cat].copy().rename(columns=rename).drop_duplicates("RUC")
            df = df.merge(cat, on="RUC", how="left")
            df["ADMIN_ORIG"]   = df.get("ADMIN_ORIG", pd.Series("Sin info")).fillna("Sin info")
            df["NOMBRE_FONDO"] = df.get("NOMBRE_FONDO", pd.Series("")).fillna("")
            matched = df[df["ADMIN_ORIG"] != "Sin info"]["RUC"].nunique()
            log.info(
                f"  Hoja '{hoja}': {matched}/{rucs_unicos} RUCs matchearon "
                f"con catálogo. Admins: "
                f"{df['ADMIN_ORIG'].unique()[:5].tolist()}"
            )
        else:
            df["ADMIN_ORIG"] = "Sin catalogo"
            df["NOMBRE_FONDO"] = ""

        df["GRUPO_ADMIN"] = df["ADMIN_ORIG"].apply(clasificar_administradora)

        # Clasificación con NUEVA lógica (permanencia primero)
        df["CATEGORIA"] = df.apply(
            lambda r: clasificar_fondo(
                r.get("RUC", ""), r.get("NOMBRE_FONDO", ""),
                mapeo_caract, mapeo_csv_clasif),
            axis=1)

        df["NOMBRE_CORTO"] = df.apply(
            lambda r: mapeo_nombre_fondo.get(
                str(r.get("RUC", "")).strip(),
                _nombre_corto_fondo(str(r.get("NOMBRE_FONDO", "")))),
            axis=1)

        resultado = pd.DataFrame()
        resultado["FECHA"] = df[col_fecha]
        resultado["GRUPO_ADMIN"] = df["GRUPO_ADMIN"]
        resultado["RUC"] = df["RUC"]
        resultado["CATEGORIA"] = df["CATEGORIA"]
        resultado["NOMBRE_CORTO"] = df["NOMBRE_CORTO"]
        if col_pat:
            resultado["PATRIMONIO"] = pd.to_numeric(df[col_pat], errors="coerce")
        if col_par:
            resultado["PARTICIPES"] = pd.to_numeric(df[col_par], errors="coerce")
        frames.append(resultado)

    if not frames:
        log.error("Sin datos"); return None

    df_all = pd.concat(frames, ignore_index=True)
    log.info(f"Datos: {len(df_all):,} filas, "
             f"{df_all['RUC'].nunique()} fondos, "
             f"{df_all['FECHA'].nunique()} fechas")

    metricas = []
    if "PATRIMONIO" in df_all.columns and df_all["PATRIMONIO"].notna().any():
        metricas.append(("PATRIMONIO", "Patrimonio Total", True))
    if "PARTICIPES" in df_all.columns and df_all["PARTICIPES"].notna().any():
        metricas.append(("PARTICIPES", "Num Participes", False))
    if not metricas:
        log.error("Sin métricas"); return None

    ahora = datetime.now().strftime("%Y%m%d_%H%M")
    salida = OUTPUT_DIR / f"REPORTE_VISUAL_resumen_diario_{ahora}.xlsx"
    hojas_ok = 0
    fr_g = fp_g = fm_g = fa_g = None
    tf_g = []

    with pd.ExcelWriter(salida, engine="xlsxwriter") as writer:
        for col_m, nombre_hoja, es_pat in metricas:
            log.info(f"\n--- {nombre_hoja} ---")

            # Pivots
            agr_a = (df_all.dropna(subset=[col_m])
                     .groupby(["GRUPO_ADMIN", "FECHA"])[col_m].sum().reset_index())
            piv_a = agr_a.pivot_table(values=col_m, index="GRUPO_ADMIN",
                                      columns="FECHA", aggfunc="sum").sort_index(axis=1)

            agr_c = (df_all.dropna(subset=[col_m])
                     .groupby(["GRUPO_ADMIN", "CATEGORIA", "FECHA"])[col_m]
                     .sum().reset_index())
            piv_c = agr_c.pivot_table(values=col_m, index=["GRUPO_ADMIN", "CATEGORIA"],
                                      columns="FECHA", aggfunc="sum")
            if not piv_c.empty:
                piv_c = piv_c.sort_index(axis=1)

            agr_f = (df_all.dropna(subset=[col_m])
                     .groupby(["GRUPO_ADMIN", "CATEGORIA", "RUC",
                               "NOMBRE_CORTO", "FECHA"])[col_m]
                     .sum().reset_index())
            piv_f = agr_f.pivot_table(values=col_m,
                index=["GRUPO_ADMIN", "CATEGORIA", "RUC", "NOMBRE_CORTO"],
                columns="FECHA", aggfunc="sum")
            if not piv_f.empty:
                piv_f = piv_f.sort_index(axis=1)

            todas_f = piv_a.columns.tolist()
            if not piv_c.empty: piv_c = piv_c.reindex(columns=todas_f)
            if not piv_f.empty: piv_f = piv_f.reindex(columns=todas_f)

            fs = sorted(todas_f)
            fr, fp, fm, fa = determinar_fechas_referencia(fs)
            if es_pat:
                fr_g, fp_g, fm_g, fa_g, tf_g = fr, fp, fm, fa, todas_f

            # Orden admins — usar fecha de referencia (penúltima, datos completos)
            # NO la última fecha que está incompleta (SCVS carga día N en día N+1)
            fecha_orden = fr if fr is not None and fr in piv_a.columns else (
                todas_f[-1] if todas_f else None)
            if fecha_orden is not None:
                admins_s = piv_a.loc[:, fecha_orden].sort_values(ascending=False).index.tolist()
            else:
                admins_s = sorted(piv_a.index.tolist())
            # Orden: patrimonio descendente (sin override manual)
            # Mover SIN INFO / OTROS al final
            for _tail in ("SIN INFO", "OTROS"):
                if _tail in admins_s:
                    admins_s.remove(_tail)
                    admins_s.append(_tail)

            # === CONSTRUIR FILAS (3 niveles, 7 categorías SIEMPRE) ===
            rows_list = []; row_names = []; row_types_list = []
            pai = {}; pci = {}  # parent maps

            for adm in admins_s:
                ai = len(rows_list)
                rows_list.append(piv_a.loc[adm].values)
                row_names.append(adm)
                row_types_list.append("admin")

                # TODAS las 7 categorías estándar (siempre se muestran)
                cats_show = list(CATEGORIAS_PLAZO)

                for cat in cats_show:
                    ci_idx = len(rows_list)
                    pai[ci_idx] = ai

                    if piv_c.empty or (adm, cat) not in piv_c.index:
                        # Categoría vacía — fila con ceros
                        rows_list.append(np.zeros(len(todas_f)))
                    else:
                        rows_list.append(piv_c.loc[(adm, cat)].values)
                    row_names.append(f"  {cat}")
                    row_types_list.append("categoria")

                    # Fondos individuales bajo esta categoría
                    if not piv_f.empty:
                        try:
                            fondos_cat = piv_f.loc[adm, cat]
                        except KeyError:
                            fondos_cat = pd.DataFrame()

                        if isinstance(fondos_cat, pd.Series):
                            fondos_cat = fondos_cat.to_frame().T

                        if not fondos_cat.empty:
                            if fecha_orden in fondos_cat.columns:
                                fondos_cat = fondos_cat.sort_values(
                                    by=fecha_orden, ascending=False)

                            for it in fondos_cat.index:
                                if isinstance(it, tuple):
                                    ruc_f, nombre_f = it
                                else:
                                    ruc_f = it
                                    nombre_f = mapeo_nombre_fondo.get(
                                        str(ruc_f), str(ruc_f))

                                fi = len(rows_list)
                                pai[fi] = ai; pci[fi] = ci_idx
                                rows_list.append(fondos_cat.loc[it].values)

                                perm = mapeo_permanencia.get(str(ruc_f).strip())
                                ps = ""
                                if perm is not None:
                                    if perm >= 365:
                                        a = perm/365
                                        ps = f" ({int(a)}a)" if a == int(a) else f" ({a:.1f}a)"
                                    else:
                                        ps = f" ({int(perm)}d)"
                                row_names.append(f"    · {nombre_f}{ps}")
                                row_types_list.append("fondo")

            # TOTAL
            rows_list.append(piv_a.sum(axis=0).values)
            row_names.append("TOTAL FONDOS")
            row_types_list.append("total")

            df_final = pd.DataFrame(rows_list, columns=todas_f, index=row_names)
            nf = len(todas_f)

            log.info(
                f"  {df_final.shape[0]} filas: "
                f"admin={sum(1 for t in row_types_list if t=='admin')}, "
                f"cat={sum(1 for t in row_types_list if t=='categoria')}, "
                f"fondo={sum(1 for t in row_types_list if t=='fondo')}")

            # === COLUMNAS EXTRA ===
            extra_h = []

            def _add_var(fr2, fp2, label):
                if fr2 is None or fp2 is None: return
                if fr2 not in df_final.columns or fp2 not in df_final.columns: return
                rv = df_final[fr2]; pv = df_final[fp2]
                h1 = f"Var {label}\n({fr2.strftime('%d/%m')} vs {fp2.strftime('%d/%m')})"
                df_final[h1] = rv - pv; extra_h.append(h1)
                h2 = f"Var {label} %"
                df_final[h2] = (rv - pv) / pv.replace(0, np.nan).abs()
                extra_h.append(h2)

            _add_var(fr, fp, "Día")
            _add_var(fr, fm, "Mes")
            _add_var(fr, fa, "Año")

            # MS%
            ms_h = f"% Part.\n({fr.strftime('%d/%m/%Y')})" if fr else "% Part."
            ti = row_names.index("TOTAL FONDOS")
            tr = df_final.iloc[ti][fr] if fr and fr in todas_f else np.nan

            ms = []
            for i, tipo in enumerate(row_types_list):
                if fr is None or fr not in todas_f:
                    ms.append(np.nan); continue
                rv = df_final.iloc[i][fr]
                if tipo == "total":
                    ms.append(1.0)
                elif tipo == "fondo":
                    ci2 = pci.get(i)
                    cv = df_final.iloc[ci2][fr] if ci2 is not None else np.nan
                    ms.append(rv/cv if pd.notna(cv) and cv != 0 else np.nan)
                elif tipo == "categoria":
                    ai2 = pai.get(i)
                    av = df_final.iloc[ai2][fr] if ai2 is not None else np.nan
                    ms.append(rv/av if pd.notna(av) and av != 0 else np.nan)
                else:
                    ms.append(rv/tr if pd.notna(tr) and tr != 0 else np.nan)
            df_final[ms_h] = ms; extra_h.append(ms_h)

            # Escribir
            nh = limpiar_nombre_hoja(nombre_hoja)
            df_final.to_excel(writer, sheet_name=nh, startrow=ENCABEZADO_FILAS,
                              startcol=0, merge_cells=False, header=False, index=False)
            formatear_hoja_admin(writer, nh, df_final, es_pat,
                                row_types_list, nf, extra_h, pai, pci,
                                header_offset=ENCABEZADO_FILAS)
            frs2 = fr.strftime("%d/%m/%Y") if fr else "N/D"
            tc = nf + len(extra_h)
            lp = SCRIPT_DIR / "assets" / LOGO_FILENAME
            escribir_encabezado(writer.book, writer.sheets[nh], tc, frs2,
                                nombre_hoja, logo_path=lp)
            hojas_ok += 1

        # Resumen Ejecutivo
        if hojas_ok > 0 and fr_g:
            generar_hoja_resumen(writer, df_all, mapeo_caract,
                                fr_g, fp_g, fm_g, fa_g, tf_g,
                                logo_path=SCRIPT_DIR/"assets"/LOGO_FILENAME)

        # INFO
        if hojas_ok > 0:
            cd = df_all.drop_duplicates("RUC")["CATEGORIA"].value_counts().to_dict()
            fc = sum(v for k, v in cd.items() if k in CATEGORIAS_PLAZO)
            info = {"Parametro": [
                "Fecha generación", "Consolidado", "Catálogo",
                "CSV clasificación", "XLSX características",
                "Total fondos", "Total fechas", "Administradoras",
                "Fondos clasificados",
                "Fecha referencia", "Hojas generadas",
                "Lógica clasificación",
            ], "Valor": [
                datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                consolidado_path.name,
                "Sí" if catalogo is not None else "No",
                "Sí" if mapeo_csv_clasif else "No",
                "Sí" if mapeo_caract_xlsx else ("CSV" if df_caract is not None else "No"),
                df_all["RUC"].nunique(), df_all["FECHA"].nunique(),
                len(df_all["GRUPO_ADMIN"].unique()),
                fc,
                fr_g.strftime("%d/%m/%Y") if fr_g else "N/D",
                hojas_ok,
                "permanencia_dias → nombre fondo → categoria_plazo → auto",
            ]}
            dfi = pd.DataFrame(info)
            dfi.to_excel(writer, sheet_name="INFO", index=False, startrow=1)
            wsi = writer.sheets["INFO"]
            ft = writer.book.add_format({"bold": True, "font_size": 14,
                "font_color": "#1F4E79"})
            wsi.write(0, 0, "REPORTE VISUAL — Admin → Categoría → Fondo", ft)
            wsi.set_column(0, 0, 40); wsi.set_column(1, 1, 60)

            # Distribución
            rs = len(info["Parametro"]) + 4
            fs2 = writer.book.add_format({"bold": True, "font_size": 12,
                "font_color": "#1F4E79", "bottom": 2, "bottom_color": "#1F4E79"})
            wsi.write(rs, 0, "Distribución por categoría", fs2)
            wsi.write(rs, 1, "", fs2); rc = rs + 1
            fb = writer.book.add_format({"bold": True, "border": 1})
            fv2 = writer.book.add_format({"border": 1, "align": "center"})
            for cat in CATEGORIAS_PLAZO:
                n = cd.get(cat, 0)
                if n > 0:
                    wsi.write(rc, 0, cat, fb); wsi.write(rc, 1, n, fv2); rc += 1

            # Detalle por admin
            rc += 2
            wsi.write(rc, 0, "Detalle por administradora", fs2)
            wsi.write(rc, 1, "", fs2); rc += 1
            fa2 = writer.book.add_format({"bold": True, "bg_color": "#D6E4F0", "border": 1})
            fd2 = writer.book.add_format({"italic": True, "border": 1})
            fn2 = writer.book.add_format({"border": 1, "text_wrap": True})
            for adm in sorted(df_all["GRUPO_ADMIN"].unique()):
                fa_df = df_all[df_all["GRUPO_ADMIN"]==adm].drop_duplicates("RUC")
                wsi.write(rc, 0, f"{adm} ({len(fa_df)} fondos)", fa2)
                wsi.write(rc, 1, "", fa2); rc += 1
                for cat in CATEGORIAS_PLAZO:
                    fc_df = fa_df[fa_df["CATEGORIA"]==cat]
                    if len(fc_df) > 0:
                        nombres = [r.get("NOMBRE_CORTO","") for _,r in fc_df.iterrows()]
                        wsi.write(rc, 0, f"  {cat}", fd2)
                        wsi.write(rc, 1, f"{len(fc_df)}: {', '.join(n for n in nombres if n)}", fn2)
                        rc += 1

    if hojas_ok == 0:
        salida.unlink(missing_ok=True)
        return None

    log.info(f"\n{'='*70}")
    log.info(f"REPORTE: {salida.name}")
    log.info(f"{'='*70}")
    return str(salida)


if __name__ == "__main__":
    try:
        r = generar_reporte_visual()
        if r is None:
            log.error("No se pudo generar el reporte."); sys.exit(1)
    except Exception as e:
        log.error(f"Error fatal: {e}", exc_info=True); sys.exit(1)
