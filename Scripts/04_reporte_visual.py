#!/usr/bin/env python3
###############################################################################
# 04_reporte_visual.py
# Generar reporte visual (tabla pivote) del Resumen Diario
# Superintendencia de Companias, Valores y Seguros del Ecuador
###############################################################################
#
# ENTRADA:
#   - BDD Final/resumen_diario/CONSOLIDADO_resumen_diario_*.xlsx
#     (el archivo consolidado mas reciente)
#   - BDD Final/resumen_diario/fondos_vigentes.csv
#     (catalogo con nombre y administradora de cada fondo)
#
# SALIDA:
#   - BDD Final/resumen_diario/REPORTE_VISUAL_resumen_diario_YYYYMMDD_HHMM.xlsx
#     Con una hoja por cada metrica numerica, donde:
#       Filas    = Fondo (nombre) + Administradora
#       Columnas = Fechas (una por dia)
#       Valores  = La metrica correspondiente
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

# ---------------------------------------------------------------------------
# CONFIGURACION
# ---------------------------------------------------------------------------
BASE_DIR = Path(__file__).resolve().parent.parent
OUTPUT_DIR = BASE_DIR / "BDD Final" / "resumen_diario"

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
    """Buscar el archivo CONSOLIDADO mas reciente en el directorio."""
    patron = "CONSOLIDADO_resumen_diario_*.xlsx"
    archivos = sorted(directorio.glob(patron), reverse=True)
    if not archivos:
        return None
    return archivos[0]


def cargar_catalogo(directorio: Path) -> pd.DataFrame | None:
    """Cargar el catalogo de fondos vigentes (fondos_vigentes.csv)."""
    catalogo_path = directorio / "fondos_vigentes.csv"
    if not catalogo_path.exists():
        log.warning(f"No se encontro catalogo: {catalogo_path}")
        return None
    df = pd.read_csv(catalogo_path, dtype=str)
    log.info(f"Catalogo cargado: {len(df)} fondos desde {catalogo_path.name}")
    return df


def extraer_ruc_de_archivo(nombre_archivo: str) -> str:
    """Extraer el RUC del nombre de archivo en ARCHIVO_ORIGEN.

    Formato esperado: rd_<RUC>.xlsx
    Ejemplo: rd_0190345678001.xlsx -> 0190345678001
    """
    nombre = nombre_archivo.replace("rd_", "").replace(".xlsx", "")
    return nombre.strip()


def detectar_columnas_metricas(df: pd.DataFrame) -> list:
    """Detectar columnas numericas que son metricas (no identificadores).

    Excluye columnas de texto/identificacion como ARCHIVO_ORIGEN,
    y la propia columna de fecha.
    """
    excluir = {
        "ARCHIVO_ORIGEN", "archivo_origen",
        "RUC", "ruc",
        "NOMBRE_FONDO", "nombre_fondo",
        "ADMINISTRADORA", "administradora",
    }

    metricas = []
    for col in df.columns:
        if col in excluir:
            continue
        # Intentar convertir a numerico para detectar metricas
        if df[col].dtype in ("float64", "float32", "int64", "int32"):
            metricas.append(col)
        else:
            # Intentar conversion: si >50% son numericos, es metrica
            numerico = pd.to_numeric(df[col], errors="coerce")
            pct_valido = numerico.notna().mean()
            if pct_valido > 0.5:
                metricas.append(col)

    return metricas


def detectar_columna_fecha(df: pd.DataFrame) -> str | None:
    """Detectar la columna que contiene las fechas de corte.

    Busca columnas con nombres tipicos de fecha en el consolidado.
    """
    candidatas = [
        "Fecha corte", "FECHA_CORTE", "fecha_corte", "Fecha_corte",
        "Fecha Corte", "fecha corte", "FECHA CORTE",
        "Fecha", "fecha", "FECHA",
    ]
    for c in candidatas:
        if c in df.columns:
            return c

    # Busqueda parcial
    for col in df.columns:
        col_lower = col.lower().strip()
        if "fecha" in col_lower:
            return col

    return None


def formatear_hoja(writer, nombre_hoja: str, df_pivot: pd.DataFrame) -> None:
    """Aplicar formato visual a una hoja del reporte.

    - Encabezados con fondo azul oscuro y texto blanco
    - Columnas de fondo/administradora con ancho adecuado
    - Columnas de fechas con formato numerico
    - Bordes y alineacion
    """
    workbook = writer.book
    worksheet = writer.sheets[nombre_hoja]

    # Formatos
    fmt_header = workbook.add_format({
        "bold": True,
        "font_color": "#FFFFFF",
        "bg_color": "#1F4E79",
        "border": 1,
        "text_wrap": True,
        "align": "center",
        "valign": "vcenter",
        "font_size": 10,
    })
    fmt_index = workbook.add_format({
        "bold": True,
        "bg_color": "#D6E4F0",
        "border": 1,
        "text_wrap": True,
        "valign": "vcenter",
        "font_size": 9,
    })
    fmt_numero = workbook.add_format({
        "num_format": "#,##0.000000",
        "border": 1,
        "align": "center",
        "valign": "vcenter",
        "font_size": 9,
    })
    fmt_numero_entero = workbook.add_format({
        "num_format": "#,##0",
        "border": 1,
        "align": "center",
        "valign": "vcenter",
        "font_size": 9,
    })

    n_filas, n_cols_datos = df_pivot.shape
    n_index = len(df_pivot.index.names)  # columnas de indice (fondo + admin)
    total_cols = n_index + n_cols_datos

    # Escribir encabezados de indice
    for i, idx_name in enumerate(df_pivot.index.names):
        worksheet.write(0, i, idx_name or "", fmt_header)

    # Escribir encabezados de columnas (fechas)
    for j, col in enumerate(df_pivot.columns):
        col_str = str(col)
        # Si es fecha, formatear como dd/mm/yyyy
        if hasattr(col, "strftime"):
            col_str = col.strftime("%d/%m/%Y")
        worksheet.write(0, n_index + j, col_str, fmt_header)

    # Escribir datos
    for fila_idx in range(n_filas):
        # Indices (nombre fondo, administradora)
        if n_index == 1:
            worksheet.write(fila_idx + 1, 0, str(df_pivot.index[fila_idx]), fmt_index)
        else:
            for k, val in enumerate(df_pivot.index[fila_idx]):
                worksheet.write(fila_idx + 1, k, str(val), fmt_index)

        # Valores
        for col_idx in range(n_cols_datos):
            valor = df_pivot.iloc[fila_idx, col_idx]
            if pd.isna(valor):
                worksheet.write(fila_idx + 1, n_index + col_idx, "", fmt_numero)
            elif isinstance(valor, float) and valor == int(valor) and abs(valor) > 100:
                worksheet.write_number(
                    fila_idx + 1, n_index + col_idx, valor, fmt_numero_entero
                )
            else:
                worksheet.write_number(
                    fila_idx + 1, n_index + col_idx, valor, fmt_numero
                )

    # Ajustar anchos de columna
    worksheet.set_column(0, 0, 45)  # Nombre del fondo
    if n_index > 1:
        worksheet.set_column(1, 1, 30)  # Administradora
    worksheet.set_column(n_index, total_cols - 1, 14)  # Columnas de fechas

    # Congelar paneles: filas de encabezado + columnas de indice
    worksheet.freeze_panes(1, n_index)

    # Altura de fila de encabezado
    worksheet.set_row(0, 35)


def limpiar_nombre_hoja(nombre: str) -> str:
    """Limpiar nombre para que sea valido como nombre de hoja Excel.

    Excel no permite: \\ / * ? : [ ] y maximo 31 caracteres.
    """
    invalidos = ["\\", "/", "*", "?", ":", "[", "]"]
    limpio = nombre
    for c in invalidos:
        limpio = limpio.replace(c, "_")
    return limpio[:31]


# ---------------------------------------------------------------------------
# FUNCION PRINCIPAL
# ---------------------------------------------------------------------------

def generar_reporte_visual() -> str | None:
    """Generar el reporte visual (pivot tables) del Resumen Diario.

    Returns:
        Ruta del archivo generado, o None si falla.
    """
    log.info("=" * 70)
    log.info("REPORTE VISUAL - Resumen Diario SCVS")
    log.info("=" * 70)

    # --- Buscar consolidado ---
    consolidado_path = encontrar_consolidado(OUTPUT_DIR)
    if consolidado_path is None:
        log.error(
            f"No se encontro ningun archivo CONSOLIDADO_resumen_diario_*.xlsx "
            f"en {OUTPUT_DIR}"
        )
        return None
    log.info(f"Consolidado encontrado: {consolidado_path.name}")

    # --- Cargar catalogo de fondos ---
    catalogo = cargar_catalogo(OUTPUT_DIR)

    # --- Leer consolidado ---
    # El consolidado puede tener multiples hojas (G01, G02, etc.)
    # Leemos todas las hojas de datos (excluyendo RESUMEN si existe)
    xls = pd.ExcelFile(consolidado_path, engine="openpyxl")
    hojas_datos = [h for h in xls.sheet_names if h.upper() != "RESUMEN"]
    log.info(f"Hojas de datos encontradas: {hojas_datos}")

    if not hojas_datos:
        log.error("El consolidado no tiene hojas de datos.")
        return None

    # --- Preparar archivo de salida ---
    ahora = datetime.now().strftime("%Y%m%d_%H%M")
    salida_path = OUTPUT_DIR / f"REPORTE_VISUAL_resumen_diario_{ahora}.xlsx"

    hojas_creadas = 0

    with pd.ExcelWriter(salida_path, engine="xlsxwriter") as writer:

        for hoja_nombre in hojas_datos:
            log.info(f"\n--- Procesando hoja: {hoja_nombre} ---")

            df = pd.read_excel(
                consolidado_path, sheet_name=hoja_nombre, engine="openpyxl"
            )
            log.info(f"Registros leidos: {len(df)} filas x {len(df.columns)} cols")
            log.info(f"Columnas: {list(df.columns)}")

            if df.empty:
                log.warning(f"Hoja {hoja_nombre} vacia. Saltando.")
                continue

            # --- Detectar columna de fecha ---
            col_fecha = detectar_columna_fecha(df)
            if col_fecha is None:
                log.warning(
                    f"No se detecto columna de fecha en {hoja_nombre}. "
                    f"Columnas disponibles: {list(df.columns)}"
                )
                continue
            log.info(f"Columna de fecha: '{col_fecha}'")

            # Convertir fecha
            df[col_fecha] = pd.to_datetime(df[col_fecha], errors="coerce")
            df = df.dropna(subset=[col_fecha])

            # --- Cruzar con catalogo para obtener nombre y administradora ---
            # Extraer RUC de ARCHIVO_ORIGEN (rd_<RUC>.xlsx)
            if "ARCHIVO_ORIGEN" in df.columns:
                df["RUC"] = df["ARCHIVO_ORIGEN"].apply(extraer_ruc_de_archivo)
            elif "archivo_origen" in df.columns:
                df["RUC"] = df["archivo_origen"].apply(extraer_ruc_de_archivo)
            else:
                log.warning(
                    f"No se encontro columna ARCHIVO_ORIGEN en {hoja_nombre}. "
                    "No se puede cruzar con catalogo."
                )
                continue

            if catalogo is not None and "ruc" in catalogo.columns:
                # Preparar catalogo para merge
                cat = catalogo[["ruc", "nombre", "administradora"]].copy()
                cat.columns = ["RUC", "NOMBRE_FONDO", "ADMINISTRADORA"]
                cat = cat.drop_duplicates(subset=["RUC"])

                df = df.merge(cat, on="RUC", how="left")

                # Rellenar NaN para fondos sin match
                df["NOMBRE_FONDO"] = df["NOMBRE_FONDO"].fillna(
                    "RUC: " + df["RUC"]
                )
                df["ADMINISTRADORA"] = df["ADMINISTRADORA"].fillna("Sin info")
                log.info(
                    f"Cruce con catalogo: "
                    f"{df['NOMBRE_FONDO'].ne('RUC: ' + df['RUC']).sum()} "
                    f"fondos identificados"
                )
            else:
                # Sin catalogo: usar RUC como nombre
                df["NOMBRE_FONDO"] = "RUC: " + df["RUC"]
                df["ADMINISTRADORA"] = "Sin catalogo"
                log.warning("Sin catalogo: se usara RUC como identificador")

            # --- Detectar metricas ---
            metricas = detectar_columnas_metricas(df)
            if not metricas:
                log.warning(f"No se detectaron metricas numericas en {hoja_nombre}")
                continue
            log.info(f"Metricas detectadas ({len(metricas)}): {metricas}")

            # --- Generar pivot por cada metrica ---
            for metrica in metricas:
                # Convertir a numerico
                df[metrica] = pd.to_numeric(df[metrica], errors="coerce")

                # Crear pivot table
                try:
                    pivot = df.pivot_table(
                        values=metrica,
                        index=["NOMBRE_FONDO", "ADMINISTRADORA"],
                        columns=col_fecha,
                        aggfunc="first",  # Un valor por fondo por fecha
                    )
                except Exception as e:
                    log.warning(f"Error en pivot de '{metrica}': {e}")
                    continue

                if pivot.empty:
                    log.warning(f"Pivot vacio para '{metrica}'. Saltando.")
                    continue

                # Ordenar columnas (fechas) cronologicamente
                pivot = pivot.sort_index(axis=1)

                # Ordenar filas alfabeticamente por nombre de fondo
                pivot = pivot.sort_index(axis=0)

                # Nombre de hoja: GrupoXX_Metrica (max 31 chars)
                sufijo_metrica = metrica.replace(" ", "_")[:20]
                nombre_hoja_xl = limpiar_nombre_hoja(
                    f"{hoja_nombre}_{sufijo_metrica}"
                )

                # Escribir sin formato default (lo hacemos manual)
                pivot.to_excel(
                    writer,
                    sheet_name=nombre_hoja_xl,
                    startrow=0,
                    startcol=0,
                    merge_cells=False,
                    header=False,
                    index=False,
                )

                # Aplicar formato visual
                formatear_hoja(writer, nombre_hoja_xl, pivot)
                hojas_creadas += 1

                log.info(
                    f"  Hoja '{nombre_hoja_xl}': "
                    f"{pivot.shape[0]} fondos x {pivot.shape[1]} fechas"
                )

        # --- Hoja de resumen ---
        if hojas_creadas > 0:
            resumen_data = {
                "Parametro": [
                    "Fecha de generacion",
                    "Archivo consolidado",
                    "Catalogo de fondos",
                    "Hojas generadas",
                ],
                "Valor": [
                    datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    consolidado_path.name,
                    "Si" if catalogo is not None else "No disponible",
                    hojas_creadas,
                ],
            }
            df_resumen = pd.DataFrame(resumen_data)
            df_resumen.to_excel(
                writer, sheet_name="INFO", index=False, startrow=1
            )
            ws_info = writer.sheets["INFO"]
            fmt_titulo = writer.book.add_format({
                "bold": True, "font_size": 14, "font_color": "#1F4E79"
            })
            ws_info.write(0, 0, "REPORTE VISUAL - Resumen Diario SCVS", fmt_titulo)
            ws_info.set_column(0, 0, 25)
            ws_info.set_column(1, 1, 60)

    if hojas_creadas == 0:
        log.error("No se genero ninguna hoja de reporte.")
        # Eliminar archivo vacio
        salida_path.unlink(missing_ok=True)
        return None

    log.info(f"\n{'=' * 70}")
    log.info(f"REPORTE GENERADO: {salida_path.name}")
    log.info(f"Total de hojas: {hojas_creadas} + INFO")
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
