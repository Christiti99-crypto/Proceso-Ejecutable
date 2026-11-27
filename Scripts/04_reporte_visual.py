#!/usr/bin/env python3
###############################################################################
# 04_reporte_visual.py
# Reporte visual agrupado por Administradora — Resumen Diario SCVS
# CON sub-filas por plazo: Corto / Mediano / Largo Plazo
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
#       TOP 5 | OTRAS
#     Columnas:
#       Una por cada fecha de corte
#
# USO:
#   python Scripts/04_reporte_visual.py
#
# REQUISITOS:
#   pip install pandas openpyxl xlsxwriter
###############################################################################

import sys
import logging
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
    """Clasificar administradora: una de las 5 objetivo o 'OTRAS'."""
    nombre_upper = str(nombre_admin).upper().strip()
    for admin in ADMIN_OBJETIVO:
        if admin.upper() in nombre_upper:
            return admin.upper()
    return "OTRAS"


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
        # Verificar que contenga alguna keyword
        if any(kw.lower() in cl for kw in keywords):
            # Verificar que NO contenga palabras excluidas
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

    # Si no, devolver la primera
    return candidatas[0]


def limpiar_nombre_hoja(nombre: str) -> str:
    """Limpiar nombre para hoja Excel (max 31 chars, sin caracteres invalidos)."""
    for c in ["\\", "/", "*", "?", ":", "[", "]"]:
        nombre = nombre.replace(c, "_")
    return nombre[:31]


# ---------------------------------------------------------------------------
# FORMATO EXCEL
# ---------------------------------------------------------------------------

def formatear_hoja_admin(writer, nombre_hoja: str,
                         df_final: pd.DataFrame, es_patrimonio: bool,
                         row_types: list) -> None:
    """Formato visual: admins en azul, sub-filas en gris, TOP 5 en amarillo."""
    workbook = writer.book
    ws = writer.sheets[nombre_hoja]

    # --- Formatos ---
    fmt_header = workbook.add_format({
        "bold": True, "font_color": "#FFFFFF", "bg_color": "#1F4E79",
        "border": 1, "text_wrap": True, "align": "center",
        "valign": "vcenter", "font_size": 10,
    })
    fmt_admin = workbook.add_format({
        "bold": True, "bg_color": "#D6E4F0", "border": 1,
        "valign": "vcenter", "font_size": 10,
    })
    fmt_top5_label = workbook.add_format({
        "bold": True, "bg_color": "#FFC000", "border": 2,
        "valign": "vcenter", "font_size": 11,
    })
    fmt_otras_label = workbook.add_format({
        "bold": True, "bg_color": "#E2EFDA", "border": 1,
        "valign": "vcenter", "font_size": 10,
    })
    fmt_plazo_label = workbook.add_format({
        "italic": True, "bg_color": "#F2F2F2", "border": 1,
        "valign": "vcenter", "font_size": 9, "indent": 1,
        "font_color": "#404040",
    })

    # Formato numerico segun metrica
    num_fmt = "#,##0.00" if es_patrimonio else "#,##0"

    fmt_num = workbook.add_format({
        "num_format": num_fmt, "border": 1, "align": "center",
        "valign": "vcenter", "font_size": 9,
    })
    fmt_num_top5 = workbook.add_format({
        "num_format": num_fmt, "border": 2, "align": "center",
        "valign": "vcenter", "font_size": 10, "bold": True,
        "bg_color": "#FFF2CC",
    })
    fmt_num_otras = workbook.add_format({
        "num_format": num_fmt, "border": 1, "align": "center",
        "valign": "vcenter", "font_size": 9, "bg_color": "#F0F7ED",
    })
    fmt_num_plazo = workbook.add_format({
        "num_format": num_fmt, "border": 1, "align": "center",
        "valign": "vcenter", "font_size": 8, "bg_color": "#FAFAFA",
        "font_color": "#505050",
    })

    n_filas, n_cols = df_final.shape

    # --- Fila de encabezado ---
    ws.write(0, 0, "Administradora", fmt_header)
    for j, col in enumerate(df_final.columns):
        col_str = (
            col.strftime("%d/%m/%Y") if hasattr(col, "strftime") else str(col)
        )
        ws.write(0, j + 1, col_str, fmt_header)

    # --- Filas de datos ---
    for i in range(n_filas):
        nombre = str(df_final.index[i])
        tipo = row_types[i] if i < len(row_types) else "admin"

        if tipo == "top5":
            lbl_fmt = fmt_top5_label
            val_fmt = fmt_num_top5
        elif tipo == "otras":
            lbl_fmt = fmt_otras_label
            val_fmt = fmt_num_otras
        elif tipo == "plazo":
            lbl_fmt = fmt_plazo_label
            val_fmt = fmt_num_plazo
        else:  # admin
            lbl_fmt = fmt_admin
            val_fmt = fmt_num

        ws.write(i + 1, 0, nombre, lbl_fmt)
        for j in range(n_cols):
            val = df_final.iloc[i, j]
            if pd.isna(val):
                ws.write(i + 1, j + 1, "", val_fmt)
            else:
                ws.write_number(i + 1, j + 1, val, val_fmt)

    # --- Anchos y paneles ---
    ws.set_column(0, 0, 50)        # Administradora (ancho para sub-filas)
    ws.set_column(1, n_cols, 14)   # Fechas
    ws.freeze_panes(1, 1)          # Congelar encabezado + col admin
    ws.set_row(0, 35)


# ---------------------------------------------------------------------------
# FUNCION PRINCIPAL
# ---------------------------------------------------------------------------

def generar_reporte_visual() -> str | None:
    """Generar reporte agrupado por administradora con sub-filas por plazo."""
    log.info("=" * 70)
    log.info("REPORTE VISUAL — Agrupado por Administradora + Plazo")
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
            # Fallback: buscar sin excluir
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

        # Estadisticas
        fondos_unicos = df["RUC"].nunique()
        distribucion = (
            df.drop_duplicates("RUC")["GRUPO_ADMIN"]
            .value_counts().to_dict()
        )
        log.info(f"  Fondos unicos: {fondos_unicos}")
        log.info(f"  Distribucion por grupo: {distribucion}")

        # Distribucion por plazo para cada admin objetivo
        for admin in ADMIN_OBJETIVO:
            fondos_admin = df[df["GRUPO_ADMIN"] == admin].drop_duplicates("RUC")
            if len(fondos_admin) > 0:
                dist_plazo = fondos_admin["PLAZO"].value_counts().to_dict()
                log.info(f"    {admin} plazos: {dist_plazo}")
                # Mostrar fondos y su clasificacion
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
    log.info(f"DATOS COMBINADOS")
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
            log.info(f"  Admins en pivot: {list(pivot_admin.index)}")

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

            log.info(f"  Pivot plazo: {pivot_plazo.shape}")

            # Asegurar mismas columnas (fechas) en ambos pivots
            todas_fechas = pivot_admin.columns
            if not pivot_plazo.empty:
                pivot_plazo = pivot_plazo.reindex(columns=todas_fechas)

            # --- Construir tabla final con sub-filas ---
            orden_objetivo = [a.upper() for a in ADMIN_OBJETIVO]
            filas_encontradas = [
                a for a in orden_objetivo if a in pivot_admin.index
            ]
            filas_no_encontradas = [
                a for a in orden_objetivo if a not in pivot_admin.index
            ]

            if filas_no_encontradas:
                log.warning(
                    f"  Administradoras no encontradas en datos: "
                    f"{filas_no_encontradas}"
                )

            rows_list = []
            row_names = []
            row_types = []

            for admin in filas_encontradas:
                # Fila principal de la administradora (TOTAL)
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

                # Sub-fila "Otros fondos" (fondos no clasificados en C/M/L)
                if (
                    not pivot_plazo.empty
                    and (admin, "Otros") in pivot_plazo.index
                ):
                    rows_list.append(
                        pivot_plazo.loc[(admin, "Otros")].values
                    )
                    row_names.append("  Otros fondos")
                    row_types.append("plazo")

            # TOP 5 (suma de las administradoras encontradas)
            if filas_encontradas:
                top5_sum = (
                    pivot_admin.loc[filas_encontradas].sum(axis=0).values
                )
                rows_list.append(top5_sum)
                row_names.append("TOP 5")
                row_types.append("top5")

            # OTRAS (todo lo demas)
            otras_admins = [
                a for a in pivot_admin.index if a not in orden_objetivo
            ]
            if otras_admins:
                otras_sum = (
                    pivot_admin.loc[otras_admins].sum(axis=0).values
                )
                rows_list.append(otras_sum)
                row_names.append("OTRAS")
                row_types.append("otras")

            if not rows_list:
                log.warning(f"  Sin datos para '{nombre_hoja}'")
                continue

            df_final = pd.DataFrame(
                rows_list,
                columns=todas_fechas,
                index=row_names,
            )

            log.info(
                f"  Tabla final: {df_final.shape[0]} filas x "
                f"{df_final.shape[1]} fechas"
            )
            log.info(f"  Filas: {list(df_final.index)}")

            # Escribir a Excel (sin formato default de pandas)
            nombre_hoja_limpio = limpiar_nombre_hoja(nombre_hoja)
            df_final.to_excel(
                writer,
                sheet_name=nombre_hoja_limpio,
                startrow=0,
                startcol=0,
                merge_cells=False,
                header=False,
                index=False,
            )

            # Formato visual
            formatear_hoja_admin(
                writer, nombre_hoja_limpio, df_final, es_patrimonio,
                row_types,
            )
            hojas_creadas += 1

        # --- Hoja INFO ---
        if hojas_creadas > 0:
            # Contar fondos clasificados vs no clasificados
            fondos_clasificados = df_all[
                df_all["PLAZO"].isin(ORDEN_PLAZOS)
            ]["RUC"].nunique()
            fondos_no_clasificados = df_all[
                ~df_all["PLAZO"].isin(ORDEN_PLAZOS)
                & df_all["GRUPO_ADMIN"].isin(orden_objetivo)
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
                "REPORTE VISUAL — Agrupado por Administradora + Plazo",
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
