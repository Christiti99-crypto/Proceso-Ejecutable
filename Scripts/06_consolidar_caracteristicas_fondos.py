#!/usr/bin/env python3
###############################################################################
# 06_consolidar_caracteristicas_fondos.py
# ───────────────────────────────────────────────────────────────────────────
# Consolidar datos crudos de características de fondos (descargados por
# 05_scrape_caracteristicas_fondo.py) y generar:
#
#   1. data/caracteristicas/caracteristicas_fondos.xlsx
#        → Reporte Excel ejecutivo con pestaña RESUMEN + una por administradora
#
#   2. clasificacion_fondos_plazo.csv
#        → Categorías de plazo actualizadas (alimenta a 04_reporte_visual.py)
#
# ENTRADA:
#   data/caracteristicas/caracteristicas_fondos.csv  ← generado por script 05
#
# CLASIFICACIÓN:
#   Este script RE-DERIVA la categoría de plazo desde los campos crudos
#   de permanencia (cantidad + unidad), de modo que si se cambia la lógica
#   de clasificación aquí, basta con re-ejecutar ESTE script sin volver
#   a descargar los datos del portal SCVS.
#
# REQUISITOS:
#   pip install pandas openpyxl
#
# USO:
#   python Scripts/06_consolidar_caracteristicas_fondos.py
###############################################################################

import re
import sys
import csv
import logging
from datetime import datetime
from pathlib import Path

import pandas as pd

# ── Logging ─────────────────────────────────────────────────────────────
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s │ %(levelname)-7s │ %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger("consolidar_caract")


# ── Rutas ───────────────────────────────────────────────────────────────
DIR_CARACT = Path("data/caracteristicas")
FILE_INPUT_CSV  = DIR_CARACT / "caracteristicas_fondos.csv"
FILE_OUTPUT_XLSX = DIR_CARACT / "caracteristicas_fondos.xlsx"
FILE_CLASIF = Path("clasificacion_fondos_plazo.csv")

DIR_CARACT.mkdir(parents=True, exist_ok=True)


# =========================================================================
# CLASIFICACIÓN POR PERMANENCIA MÍNIMA
# =========================================================================
# Duplicada desde 05_scrape_caracteristicas_fondo.py para independencia:
# si se modifica la lógica aquí, se re-ejecuta solo este script.
# =========================================================================

_FACTOR_DIAS = {
    "DIA": 1, "DIAS": 1, "DÍA": 1, "DÍAS": 1,
    "SEMANA": 7, "SEMANAS": 7,
    # MES: el portal SCVS almacena la cantidad YA en días cuando la
    # unidad es MES (ej: Cant=30 + Unidad=MES → 30 días = 1 mes).
    # NO se multiplica 30×30; el 30 ya representa los días.
    "MES": 1, "MESES": 1,
    "AÑO": 365, "AÑOS": 365, "ANO": 365, "ANOS": 365,
}


def permanencia_a_dias(cantidad, unidad: str):
    """Convierte permanencia a días numéricos. Retorna None si no se puede.

    Si la unidad está vacía pero la cantidad es un número positivo,
    se asume que la cantidad ya está expresada en DÍAS (caso común
    en el portal SCVS donde Perm.(Cant.) = días de permanencia mínima).
    """
    try:
        cantidad = float(str(cantidad).replace(",", "."))
    except (ValueError, TypeError):
        return None
    if cantidad <= 0:
        return None
    unidad_norm = (unidad or "").upper().strip()
    factor = _FACTOR_DIAS.get(unidad_norm)
    if factor is not None:
        return cantidad * factor
    # Sin unidad reconocida pero con cantidad positiva → asumir DÍAS
    if not unidad_norm or unidad_norm in ("", "N/A", "NA", "-"):
        return cantidad
    return None


def clasificar_permanencia(cantidad, unidad: str, tipo_fondo: str = "",
                           nombre_fondo: str = "") -> str:
    """Clasifica un fondo según su permanencia mínima.

    Jerarquía de clasificación:
      1. tipo_fondo_detectado contiene COLECTIVO/COTIZADO
      2. Nombre del fondo contiene COLECTIVO/COTIZADO
      3. Permanencia numérica (días) → rangos
      4. Si permanencia=0/INDEFINIDO (no calculable) → >361_DIAS

    Rangos (verificados con el usuario):
        dias < 30   → <30_DIAS     (Perm 1-29)
        dias < 90   → 30_90        (Perm 30-89)
        dias < 180  → 90_180       (Perm 90-179)
        dias < 360  → 180_361      (Perm 180-359)
        dias >= 360 → >361_DIAS    (Perm 360+)
        dias = 0/None → >361_DIAS  (indefinido)

    Retorna uno de:
        <30_DIAS, 30_90, 90_180, 180_361, >361_DIAS,
        FONDO_COLECTIVO, FONDO_COTIZADO
    """
    # --- Paso 1: Clasificar por tipo_fondo_detectado ---
    tipo_up = (tipo_fondo or "").upper().strip()
    if "COLECTIVO" in tipo_up:
        return "FONDO_COLECTIVO"
    if "COTIZADO" in tipo_up:
        return "FONDO_COTIZADO"

    # --- Paso 2: Clasificar por nombre del fondo ---
    nombre_up = (nombre_fondo or "").upper().strip()
    if "COLECTIVO" in nombre_up:
        return "FONDO_COLECTIVO"
    if "COTIZADO" in nombre_up:
        return "FONDO_COTIZADO"

    # --- Paso 3: Clasificar por permanencia numérica ---
    dias = permanencia_a_dias(cantidad, unidad)
    if dias is None or dias == 0:
        # Permanencia no informada o INDEFINIDO → se asume largo plazo
        return ">361_DIAS"

    if dias < 30:
        return "<30_DIAS"
    elif dias < 90:
        return "30_90"
    elif dias < 180:
        return "90_180"
    elif dias < 360:
        return "180_361"
    else:
        return ">361_DIAS"


# =========================================================================
# CONSTANTES DE REPORTE
# =========================================================================

_COLS_CSV = [
    "ruc", "nombre", "administradora", "tipo_fondo_detectado",
    # Montos mínimos
    "valor_inicial_unidad", "saldo_minimo", "incremento_minimo",
    # Porcentaje de inversión
    "pct_inversion_pais", "pct_inversion_exterior",
    # Permanencia mínima
    "permanencia_cantidad", "permanencia_unidad", "permanencia_dias",
    # Cargos por rescate anticipado
    "rescate_porcentaje", "rescate_monto",
    # Tiempo previo para solicitud de rescate
    "tiempo_previo_cantidad", "tiempo_previo_unidad",
    # Políticas de endeudamiento
    "endeudamiento_porcentaje", "endeudamiento_plazo",
    # Descripción del proyecto
    "proyecto_descripcion", "proyecto_valor_total",
    "proyecto_monto_min_colocacion", "proyecto_plazo_colocacion",
    # Clasificación
    "categoria_plazo",
]


# ── Nombres de columnas legibles para el reporte Excel ───────────────────
_HEADER_EXCEL = {
    "nombre":                       "Fondo",
    "tipo_fondo_detectado":         "Tipo",
    "categoria_plazo":              "Categoría",
    "permanencia_dias":             "Perm.\n(Días)",
    "permanencia_cantidad":         "Perm.\n(Cant.)",
    "permanencia_unidad":           "Perm.\n(Unidad)",
    "valor_inicial_unidad":         "Val. Inicial\n($)",
    "saldo_minimo":                 "Saldo Mín.\n($)",
    "incremento_minimo":            "Increm. Mín.\n($)",
    "pct_inversion_pais":           "Inv. País\n(%)",
    "pct_inversion_exterior":       "Inv. Ext.\n(%)",
    "rescate_porcentaje":           "Rescate\n(%)",
    "rescate_monto":                "Rescate\n($)",
    "tiempo_previo_cantidad":       "Preaviso\n(Cant.)",
    "tiempo_previo_unidad":         "Preaviso\n(Unidad)",
    "endeudamiento_porcentaje":     "Endeud.\n(%)",
    "endeudamiento_plazo":          "Endeud.\n(Plazo)",
    "proyecto_descripcion":         "Proyecto",
    "proyecto_valor_total":         "Val. Proyecto\n($)",
    "proyecto_monto_min_colocacion": "Monto Mín.\nColoc. ($)",
    "proyecto_plazo_colocacion":    "Plazo\nColoc.",
    "ruc":                          "RUC",
}

# ── Orden de columnas en hojas de administradora (sin "administradora") ──
_COLS_XLSX = [
    "nombre", "tipo_fondo_detectado", "categoria_plazo",
    "permanencia_dias", "permanencia_cantidad", "permanencia_unidad",
    "valor_inicial_unidad", "saldo_minimo", "incremento_minimo",
    "pct_inversion_pais", "pct_inversion_exterior",
    "rescate_porcentaje", "rescate_monto",
    "tiempo_previo_cantidad", "tiempo_previo_unidad",
    "endeudamiento_porcentaje", "endeudamiento_plazo",
    "proyecto_descripcion", "proyecto_valor_total",
    "proyecto_monto_min_colocacion", "proyecto_plazo_colocacion",
    "ruc",
]

# ── Etiquetas legibles para categorías de plazo ────────────────────────
_CAT_LABEL = {
    "<30_DIAS":        "< 30 días",
    "30_90":           "30 – 90 días",
    "90_180":          "90 – 180 días",
    "180_361":         "180 – 361 días",
    ">361_DIAS":       "> 361 días",
    "FONDO_COLECTIVO": "Fondo Colectivo",
    "FONDO_COTIZADO":  "Fondo Cotizado",
}

_CAT_ORDEN = [
    "<30_DIAS", "30_90", "90_180", "180_361", ">361_DIAS",
    "FONDO_COLECTIVO", "FONDO_COTIZADO",
]

# ── Colores por categoría (para etiquetas en hojas de detalle) ─────────
_CAT_COLOR = {
    "<30_DIAS":        "C6EFCE",   # verde claro
    "30_90":           "BDD7EE",   # azul claro
    "90_180":          "FFF2CC",   # amarillo claro
    "180_361":         "F8CBAD",   # naranja claro
    ">361_DIAS":       "F4B6B6",   # rojo claro
    "FONDO_COLECTIVO": "D9D2E9",   # morado claro
    "FONDO_COTIZADO":  "D0E0E3",   # teal claro
}

# Headers del resumen con etiquetas cortas para categorías
_RES_HEADERS = [
    "Administradora", "Fondos",
    "< 30d", "30–90", "90–180", "180–361", "> 361d",
    "Colect.", "Cotiz.",
]


# =========================================================================
# UTILIDADES DE FORMATO
# =========================================================================

def _nombre_corto_admin(nombre_completo: str) -> str:
    """Extraer nombre comercial corto de la razón social completa.

    Ejemplo:
        'FIDEVAL S.A. ADMINISTRADORA DE FONDOS Y FIDEICOMISOS' → 'FIDEVAL'
        'AFP GENESIS ADMINISTRADORA DE FONDOS Y FIDEICOMISOS S.A.' → 'AFP GENESIS'
    """
    n = nombre_completo.upper().strip()

    # Quitar paréntesis y su contenido
    n = re.sub(r'\([^)]*\)', '', n).strip()

    # Quitar sufijos legales comunes (orden importa: más largo primero)
    for suf in (
        'ADMINISTRADORA DE FONDOS DE INVERSION Y FIDEICOMISOS',
        'ADMINISTRADORA DE FONDOS Y FIDEICOMISOS MERCANTILES',
        'ADMINISTRADORA DE FONDOS Y FIDEICOMISOS',
        'ADMINISTRADORA DE FONDOS',
        'FIDUCIARIA',
        'S.A.',
        'SOC. ANONIMA',
    ):
        n = n.replace(suf, ' ')

    # Colapsar espacios y quitar comas/puntos
    n = ' '.join(n.split()).strip(' ,.')

    # Si quedan dos palabras y la segunda contiene la primera
    partes = n.split()
    if len(partes) == 2:
        a, b = partes
        if a in b:
            n = b
        elif b in a:
            n = a
        elif len(n) > 22:
            n = a

    # Caso especial: "FUTURA, FUTURFID" → "FUTURFID"
    if ',' in n:
        partes_coma = [p.strip() for p in n.split(',') if p.strip()]
        if len(partes_coma) >= 2:
            n = partes_coma[-1]

    return n or nombre_completo[:20]


def _limpiar_nombre_hoja(nombre: str) -> str:
    """Limpiar nombre para usar como pestaña de Excel (max 31 chars).

    Excel no permite: \\ / ? * [ ] :
    """
    nombre = _nombre_corto_admin(nombre)
    for ch in ('\\', '/', '?', '*', '[', ']', ':'):
        nombre = nombre.replace(ch, ' ')
    nombre = ' '.join(nombre.split())
    return nombre[:31].strip() or "HOJA"


def _val_limpio(valor, es_moneda=False, es_pct=False):
    """Limpiar valor para Excel: None→'', 0 no informativo→'-'.

    Para celdas numéricas se devuelve float cuando corresponde.
    """
    if valor is None or str(valor).strip().lower() in ('', 'none', 'nan'):
        return ""
    try:
        num = float(valor)
        if es_moneda or es_pct:
            if num == 0.0:
                return "–"
            return num
        return num
    except (ValueError, TypeError):
        return str(valor).strip()


# =========================================================================
# GUARDAR CSV (con categorías re-derivadas)
# =========================================================================

def _guardar_csv(resultados: list):
    """Guardar resultados (re-clasificados) en el CSV de características."""
    all_keys = set()
    for r in resultados:
        all_keys.update(r.keys())

    extras = sorted(all_keys - set(_COLS_CSV))
    cols = [c for c in _COLS_CSV if c in all_keys] + extras

    with open(FILE_INPUT_CSV, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=cols, extrasaction="ignore")
        writer.writeheader()
        for r in resultados:
            writer.writerow(r)

    log.info(f"CSV actualizado: {FILE_INPUT_CSV} ({len(resultados)} fondos)")


# =========================================================================
# GUARDAR XLSX (reporte ejecutivo)
# =========================================================================

def _guardar_xlsx(resultados: list):
    """Generar reporte Excel ejecutivo con una pestaña por administradora.

    Diseñado para presentación a gerencia:
      - Pestaña "RESUMEN" — dashboard con distribución por administradora
      - Una pestaña por administradora — fondos con formato profesional
    """
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    wb = Workbook()

    # ── Paleta de colores ────────────────────────────────────────────
    AZUL_OSCURO   = "1F3864"
    AZUL_MEDIO    = "2F5496"
    AZUL_CLARO    = "D6E4F0"
    GRIS_CLARO    = "F2F2F2"
    GRIS_BORDE    = "B4B4B4"
    BLANCO        = "FFFFFF"
    GRIS_TEXTO    = "404040"
    GRIS_SUB      = "808080"

    # ── Estilos reutilizables ────────────────────────────────────────
    borde_fino = Border(
        left=Side("thin", color=GRIS_BORDE),
        right=Side("thin", color=GRIS_BORDE),
        top=Side("thin", color=GRIS_BORDE),
        bottom=Side("thin", color=GRIS_BORDE),
    )
    borde_grueso_abajo = Border(
        left=Side("thin", color=GRIS_BORDE),
        right=Side("thin", color=GRIS_BORDE),
        top=Side("thin", color=GRIS_BORDE),
        bottom=Side("medium", color=AZUL_OSCURO),
    )

    # Título principal
    stl_titulo = Font(bold=True, size=16, name="Calibri", color=AZUL_OSCURO)
    # Subtítulos de sección
    stl_seccion = Font(bold=True, size=12, name="Calibri", color=AZUL_MEDIO)
    # Headers de tabla
    stl_hdr_font = Font(bold=True, color=BLANCO, size=9, name="Calibri")
    stl_hdr_fill = PatternFill("solid", fgColor=AZUL_MEDIO)
    stl_hdr_align = Alignment(horizontal="center", vertical="center",
                              wrap_text=True)
    # Datos normales
    stl_dato = Font(size=9, name="Calibri", color=GRIS_TEXTO)
    stl_dato_negrita = Font(bold=True, size=9, name="Calibri", color=GRIS_TEXTO)
    # Fila alternada
    stl_alt_fill = PatternFill("solid", fgColor=GRIS_CLARO)
    # Total
    stl_total_fill = PatternFill("solid", fgColor=AZUL_OSCURO)
    stl_total_font = Font(bold=True, size=10, name="Calibri", color=BLANCO)
    # Cabecera de pestaña admin
    stl_admin_banner_fill = PatternFill("solid", fgColor=AZUL_OSCURO)
    stl_admin_banner_font = Font(bold=True, size=13, name="Calibri",
                                 color=BLANCO)
    stl_admin_sub_font = Font(size=10, name="Calibri", color=GRIS_SUB)

    # Columnas monetarias y porcentuales (para formateo)
    _COLS_MONEDA = {
        "valor_inicial_unidad", "saldo_minimo", "incremento_minimo",
        "rescate_monto", "proyecto_valor_total",
        "proyecto_monto_min_colocacion",
    }
    _COLS_PCT = {
        "pct_inversion_pais", "pct_inversion_exterior",
        "rescate_porcentaje", "endeudamiento_porcentaje",
    }

    # ── Agrupar por administradora ───────────────────────────────────
    por_admin = {}
    for r in resultados:
        admin = (r.get("administradora") or "SIN ADMINISTRADORA").strip()
        por_admin.setdefault(admin, []).append(r)

    fecha_ext = datetime.now().strftime('%d/%m/%Y %H:%M')

    # ==================================================================
    # HOJA  "RESUMEN"
    # ==================================================================
    ws = wb.active
    ws.title = "RESUMEN"
    ws.sheet_properties.tabColor = AZUL_OSCURO

    # ── Cabecera institucional ────────────────────────────────────────
    ws.merge_cells("A1:I1")
    c = ws["A1"]
    c.value = "CARACTERÍSTICAS DE FONDOS DE INVERSIÓN"
    c.font = stl_titulo
    c.alignment = Alignment(vertical="center")

    ws.merge_cells("A2:I2")
    ws["A2"].value = "Superintendencia de Compañías, Valores y Seguros del Ecuador (SCVS)"
    ws["A2"].font = Font(size=10, name="Calibri", color=GRIS_SUB)

    # Línea separadora
    for ci in range(1, 10):
        ws.cell(row=2, column=ci).border = Border(
            bottom=Side("medium", color=AZUL_MEDIO))

    # Métricas resumen
    ws.merge_cells("A4:B4")
    ws["A4"].value = "Fecha de extracción:"
    ws["A4"].font = Font(size=10, name="Calibri", color=GRIS_SUB)
    ws["C4"] = fecha_ext
    ws["C4"].font = Font(bold=True, size=10, name="Calibri", color=GRIS_TEXTO)

    ws.merge_cells("A5:B5")
    ws["A5"].value = "Fondos procesados:"
    ws["A5"].font = Font(size=10, name="Calibri", color=GRIS_SUB)
    ws["C5"] = len(resultados)
    ws["C5"].font = Font(bold=True, size=14, name="Calibri", color=AZUL_OSCURO)

    ws.merge_cells("D5:E5")
    ws["D5"].value = "Administradoras:"
    ws["D5"].font = Font(size=10, name="Calibri", color=GRIS_SUB)
    ws["F5"] = len(por_admin)
    ws["F5"].font = Font(bold=True, size=14, name="Calibri", color=AZUL_OSCURO)

    # ── Tabla de distribución ─────────────────────────────────────────
    row = 7
    ws.cell(row=row, column=1,
            value="DISTRIBUCIÓN POR ADMINISTRADORA Y CATEGORÍA DE PLAZO"
            ).font = stl_seccion
    row += 1

    # Headers
    for ci, h in enumerate(_RES_HEADERS, 1):
        c = ws.cell(row=row, column=ci, value=h)
        c.font = stl_hdr_font
        c.fill = stl_hdr_fill
        c.alignment = stl_hdr_align
        c.border = borde_fino

    # Colores de header por categoría (cols 3-9)
    for ci, cat_key in enumerate(_CAT_ORDEN, 3):
        color = _CAT_COLOR.get(cat_key, GRIS_CLARO)
        ws.cell(row=row, column=ci).fill = PatternFill("solid", fgColor=color)
        ws.cell(row=row, column=ci).font = Font(
            bold=True, size=9, name="Calibri", color=GRIS_TEXTO)

    total_por_cat = {cat: 0 for cat in _CAT_ORDEN}
    total_fondos = 0

    for idx, admin_name in enumerate(sorted(por_admin.keys())):
        row += 1
        fondos_admin = por_admin[admin_name]
        total_fondos += len(fondos_admin)
        cats = {}
        for f in fondos_admin:
            cat = f.get("categoria_plazo", ">361_DIAS")
            cats[cat] = cats.get(cat, 0) + 1

        nombre_corto = _nombre_corto_admin(admin_name)
        c1 = ws.cell(row=row, column=1, value=nombre_corto)
        c1.font = stl_dato
        c1.border = borde_fino

        c2 = ws.cell(row=row, column=2, value=len(fondos_admin))
        c2.font = stl_dato_negrita
        c2.border = borde_fino
        c2.alignment = Alignment(horizontal="center")

        for ci, cat_key in enumerate(_CAT_ORDEN, 3):
            cnt = cats.get(cat_key, 0)
            total_por_cat[cat_key] += cnt
            c = ws.cell(row=row, column=ci,
                        value=cnt if cnt > 0 else "")
            c.border = borde_fino
            c.font = stl_dato
            c.alignment = Alignment(horizontal="center")

        if idx % 2 == 1:
            for ci in range(1, 10):
                ws.cell(row=row, column=ci).fill = stl_alt_fill

    # ── Fila de TOTALES ──────────────────────────────────────────────
    row += 1
    c = ws.cell(row=row, column=1, value="TOTAL")
    c.font = stl_total_font
    c.fill = stl_total_fill
    c.border = borde_fino

    c = ws.cell(row=row, column=2, value=total_fondos)
    c.font = stl_total_font
    c.fill = stl_total_fill
    c.border = borde_fino
    c.alignment = Alignment(horizontal="center")

    for ci, cat_key in enumerate(_CAT_ORDEN, 3):
        c = ws.cell(row=row, column=ci, value=total_por_cat.get(cat_key, 0))
        c.font = stl_total_font
        c.fill = stl_total_fill
        c.border = borde_fino
        c.alignment = Alignment(horizontal="center")

    # ── Anchos del resumen ────────────────────────────────────────────
    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 9
    for ci in range(3, 10):
        ws.column_dimensions[get_column_letter(ci)].width = 10

    ws.sheet_view.showGridLines = False

    # ==================================================================
    # PRE-CALCULAR NOMBRES DE PESTAÑA (para hipervínculos)
    # ==================================================================
    cols = _COLS_XLSX
    _tab_map = {}
    _existing_tabs = {"RESUMEN"}
    for admin_name in sorted(por_admin.keys()):
        sn = _limpiar_nombre_hoja(admin_name)
        base = sn
        sufijo = 2
        while sn in _existing_tabs:
            sn = base[:28] + f"_{sufijo}"
            sufijo += 1
        _existing_tabs.add(sn)
        _tab_map[admin_name] = sn

    # ── Hipervínculos RESUMEN → pestañas de admin ────────────────────
    for admin_name in sorted(por_admin.keys()):
        sn = _tab_map[admin_name]
        nombre_corto = _nombre_corto_admin(admin_name)
        for r_idx in range(9, ws.max_row + 1):
            cell = ws.cell(row=r_idx, column=1)
            if cell.value == nombre_corto:
                cell.hyperlink = f"#'{sn}'!A1"
                cell.font = Font(bold=False, size=9, name="Calibri",
                                 color="0563C1", underline="single")
                break

    # ==================================================================
    # HOJAS POR ADMINISTRADORA
    # ==================================================================
    for admin_name in sorted(por_admin.keys()):
        fondos_admin = por_admin[admin_name]
        nombre_corto = _nombre_corto_admin(admin_name)
        sheet_name = _tab_map[admin_name]

        ws_admin = wb.create_sheet(title=sheet_name)
        ws_admin.sheet_properties.tabColor = AZUL_MEDIO
        ws_admin.sheet_view.showGridLines = False

        # ── Banner con nombre de administradora ──────────────────────
        last_col_letter = get_column_letter(len(cols))

        ws_admin.merge_cells("A1:D1")
        c = ws_admin.cell(row=1, column=1)
        c.value = nombre_corto
        c.font = stl_admin_banner_font
        c.fill = stl_admin_banner_fill
        c.alignment = Alignment(vertical="center", horizontal="left",
                                indent=1)

        # Link "← RESUMEN" en columna E
        c_back = ws_admin.cell(row=1, column=5)
        c_back.value = "← RESUMEN"
        c_back.hyperlink = "#RESUMEN!A1"
        c_back.font = Font(bold=True, size=9, name="Calibri",
                           color=BLANCO, underline="single")
        c_back.fill = stl_admin_banner_fill
        c_back.alignment = Alignment(horizontal="center",
                                     vertical="center")

        # Rellenar resto del banner
        for ci_banner in range(6, len(cols) + 1):
            c_fill = ws_admin.cell(row=1, column=ci_banner)
            c_fill.fill = stl_admin_banner_fill
        ws_admin.row_dimensions[1].height = 32

        # Fila 2: nombre completo + métricas
        ws_admin.merge_cells(f"A2:{last_col_letter}2")
        ws_admin["A2"].value = (
            f"{admin_name}  ·  {len(fondos_admin)} fondos  ·  {fecha_ext}"
        )
        ws_admin["A2"].font = stl_admin_sub_font
        ws_admin["A2"].alignment = Alignment(indent=1)

        # Fila 3: separador
        ws_admin.row_dimensions[3].height = 6

        # ── Headers en fila 4 ────────────────────────────────────────
        hdr_row = 4
        ws_admin.row_dimensions[hdr_row].height = 36
        for ci, col_key in enumerate(cols, 1):
            c = ws_admin.cell(row=hdr_row, column=ci)
            c.value = _HEADER_EXCEL.get(col_key, col_key)
            c.font = stl_hdr_font
            c.fill = stl_hdr_fill
            c.alignment = stl_hdr_align
            c.border = borde_fino

        # ── Datos desde fila 5 ───────────────────────────────────────
        for ri, fondo in enumerate(fondos_admin):
            excel_row = hdr_row + 1 + ri

            for ci, col_key in enumerate(cols, 1):
                val = fondo.get(col_key, "")
                c = ws_admin.cell(row=excel_row, column=ci)

                # ── Formatear categoría de plazo ──
                if col_key == "categoria_plazo":
                    cat_raw = str(val).strip() if val else ">361_DIAS"
                    c.value = _CAT_LABEL.get(cat_raw, cat_raw)
                    color = _CAT_COLOR.get(cat_raw, "D9D9D9")
                    c.fill = PatternFill("solid", fgColor=color)
                    c.font = Font(bold=True, size=9, name="Calibri",
                                  color=GRIS_TEXTO)
                    c.alignment = Alignment(horizontal="center",
                                            vertical="center")
                    c.border = borde_fino
                    continue

                # ── RUC siempre como texto ──
                if col_key == "ruc":
                    ruc_str = str(val).strip() if val else ""
                    if ruc_str.endswith('.0'):
                        ruc_str = ruc_str[:-2]
                    c.value = ruc_str
                    c.number_format = '@'
                    c.font = stl_dato
                    c.border = borde_fino
                    c.alignment = Alignment(horizontal="center",
                                            vertical="center")
                    if ri % 2 == 1:
                        c.fill = stl_alt_fill
                    continue

                # ── Formatear valores monetarios y porcentuales ──
                es_moneda = col_key in _COLS_MONEDA
                es_pct = col_key in _COLS_PCT
                val_limpio = _val_limpio(val, es_moneda, es_pct)

                c.value = val_limpio
                c.font = stl_dato
                c.border = borde_fino

                if isinstance(val_limpio, (int, float)):
                    c.alignment = Alignment(horizontal="right",
                                            vertical="center")
                    if es_moneda:
                        c.number_format = '#,##0.00'
                    elif es_pct:
                        c.number_format = '0.00'
                elif col_key == "nombre":
                    c.alignment = Alignment(horizontal="left",
                                            vertical="center",
                                            wrap_text=True)
                    c.font = stl_dato_negrita
                else:
                    c.alignment = Alignment(horizontal="center",
                                            vertical="center")

                if ri % 2 == 1 and col_key != "categoria_plazo":
                    c.fill = stl_alt_fill

        # ── Autoajustar anchos ───────────────────────────────────────
        _ANCHOS_FIJOS = {
            "nombre": 42, "tipo_fondo_detectado": 15,
            "categoria_plazo": 16, "ruc": 16,
            "proyecto_descripcion": 30,
        }
        for ci, col_key in enumerate(cols, 1):
            if col_key in _ANCHOS_FIJOS:
                ancho = _ANCHOS_FIJOS[col_key]
            else:
                hdr_text = _HEADER_EXCEL.get(col_key, col_key)
                hdr_len = max(len(line) for line in hdr_text.split('\n'))
                max_len = hdr_len
                for row_cells in ws_admin.iter_rows(
                    min_row=hdr_row + 1, max_row=ws_admin.max_row,
                    min_col=ci, max_col=ci
                ):
                    for cell in row_cells:
                        if cell.value and cell.value != "–":
                            cell_len = len(str(cell.value))
                            max_len = max(max_len, min(cell_len, 25))
                ancho = min(max_len + 3, 20)
            ws_admin.column_dimensions[get_column_letter(ci)].width = ancho

        ws_admin.freeze_panes = f"A{hdr_row + 1}"

        last_data_row = hdr_row + len(fondos_admin)
        ws_admin.auto_filter.ref = (
            f"A{hdr_row}:{last_col_letter}{last_data_row}"
        )

    # ==================================================================
    # GUARDAR
    # ==================================================================
    wb.save(FILE_OUTPUT_XLSX)
    log.info(
        f"Excel guardado: {FILE_OUTPUT_XLSX} "
        f"({len(resultados)} fondos, {len(por_admin)} pestañas)"
    )


# =========================================================================
# ACTUALIZAR CLASIFICACIÓN
# =========================================================================

def _actualizar_clasificacion(resultados: list):
    """Actualizar clasificacion_fondos_plazo.csv con las categorías extraídas.
    Solo sobreescribe fondos cuya categoría cambió."""
    if not FILE_CLASIF.exists():
        log.warning(f"{FILE_CLASIF} no encontrado. No se actualiza clasificación.")
        return

    try:
        df_clasif = pd.read_csv(FILE_CLASIF, dtype=str)
    except Exception as e:
        log.error(f"Error leyendo {FILE_CLASIF}: {e}")
        return

    if "RUC" not in df_clasif.columns:
        log.warning("Columna 'RUC' no encontrada en clasificación. Nada que actualizar.")
        return

    por_ruc = {r["ruc"]: r for r in resultados if r.get("ruc")}
    actualizados = 0

    for idx, row in df_clasif.iterrows():
        ruc = str(row.get("RUC", "")).strip()
        if ruc not in por_ruc:
            continue

        campos = por_ruc[ruc]
        nueva_cat = campos.get("categoria_plazo", "")
        if not nueva_cat:
            continue

        cat_actual = str(row.get("CATEGORIA_PLAZO", "")).strip()
        if cat_actual != nueva_cat:
            df_clasif.at[idx, "CATEGORIA_PLAZO"] = nueva_cat
            df_clasif.at[idx, "CONFIANZA"] = "AUTO_SCRAPE"
            perm_c = campos.get("permanencia_cantidad", "")
            perm_u = campos.get("permanencia_unidad", "")
            df_clasif.at[idx, "NOTA"] = f"Perm: {perm_c} {perm_u} (scrape)"
            actualizados += 1

    if actualizados > 0:
        df_clasif.to_csv(FILE_CLASIF, index=False)
        log.info(
            f"Clasificación actualizada: {actualizados} fondos en {FILE_CLASIF.name}"
        )

        if "CATEGORIA_PLAZO" in df_clasif.columns:
            conteo = df_clasif["CATEGORIA_PLAZO"].value_counts()
            log.info("Distribución de categorías:")
            for cat, cnt in conteo.items():
                log.info(f"  {cat}: {cnt}")
    else:
        log.info("Clasificación sin cambios nuevos.")


# =========================================================================
# FUNCIÓN PRINCIPAL
# =========================================================================

def consolidar_caracteristicas():
    """Leer CSV crudo del script 05, re-clasificar y generar reportes."""

    log.info("=" * 60)
    log.info("CONSOLIDACIÓN DE CARACTERÍSTICAS DE FONDOS — SCVS")
    log.info("=" * 60)

    # ── 1. Leer CSV crudo ──────────────────────────────────────────────
    if not FILE_INPUT_CSV.exists():
        log.error(f"No se encontró archivo de entrada: {FILE_INPUT_CSV}")
        log.error(
            "Asegúrate de que 05_scrape_caracteristicas_fondo.py se ejecutó "
            "primero y generó el CSV."
        )
        sys.exit(1)

    resultados = []
    with open(FILE_INPUT_CSV, encoding="utf-8") as f:
        reader = csv.DictReader(f)
        for row in reader:
            resultados.append(dict(row))

    log.info(f"Leídos {len(resultados)} fondos de {FILE_INPUT_CSV}")

    if not resultados:
        log.warning("No hay datos para procesar. CSV vacío.")
        return

    # ── 2. Re-derivar categorías de plazo ──────────────────────────────
    # Esto permite cambiar la lógica de clasificación sin re-scrapear.
    log.info("Re-clasificando fondos por permanencia mínima...")
    cambios = 0
    for r in resultados:
        perm_c = r.get("permanencia_cantidad")
        perm_u = r.get("permanencia_unidad", "")
        tipo = r.get("tipo_fondo_detectado", "")
        nombre = r.get("nombre", "")

        dias = permanencia_a_dias(perm_c, perm_u)
        nueva_cat = clasificar_permanencia(
            perm_c, perm_u, tipo, nombre_fondo=nombre
        )

        cat_anterior = r.get("categoria_plazo", "")
        if cat_anterior != nueva_cat:
            cambios += 1

        r["permanencia_dias"] = dias
        r["categoria_plazo"] = nueva_cat

    if cambios > 0:
        log.info(f"  {cambios} fondos re-clasificados con categoría distinta.")
    else:
        log.info("  Todas las categorías coinciden (sin cambios).")

    # Distribución
    dist = {}
    for r in resultados:
        cat = r.get("categoria_plazo", "?")
        dist[cat] = dist.get(cat, 0) + 1
    log.info("Distribución de categorías:")
    for cat in _CAT_ORDEN:
        if cat in dist:
            log.info(f"  {_CAT_LABEL.get(cat, cat)}: {dist[cat]}")

    # ── 3. Generar salidas ─────────────────────────────────────────────
    _guardar_csv(resultados)

    try:
        _guardar_xlsx(resultados)
    except Exception as e:
        log.error(f"Error generando Excel: {e}", exc_info=True)

    _actualizar_clasificacion(resultados)

    # ── Resumen final ──────────────────────────────────────────────────
    admins = set(r.get("administradora", "") for r in resultados)
    log.info("=" * 60)
    log.info(
        f"CONSOLIDACIÓN COMPLETADA: {len(resultados)} fondos, "
        f"{len(admins)} administradoras"
    )
    log.info(f"  CSV:  {FILE_INPUT_CSV}")
    log.info(f"  XLSX: {FILE_OUTPUT_XLSX}")
    log.info(f"  Clas: {FILE_CLASIF}")
    log.info("=" * 60)


# =========================================================================
# EJECUTAR
# =========================================================================

if __name__ == "__main__":
    try:
        consolidar_caracteristicas()
    except KeyboardInterrupt:
        log.info("Interrumpido por el usuario")
        sys.exit(0)
    except Exception as e:
        log.error(f"Error fatal: {e}", exc_info=True)
        sys.exit(1)
