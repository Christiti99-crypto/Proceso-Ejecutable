#!/usr/bin/env python3
###############################################################################
# 03_sri_base_historica.py
# Une catastro + historico + IR causado (+ EEFF Supercias) en una base por RUC
###############################################################################
#
# No hace peticiones: solo procesa lo descargado por los scripts 01 y 02
# (y, si existen, los estados financieros del proyecto Supercias).
#
# SALIDAS (BDD Final/SRI/base_historica/):
#   empresas.csv        UNA fila por empresa: identidad + indicadores
#   linea_tiempo.csv    eventos fechados por empresa:
#                         - inicio / suspension / reinicio de actividades
#                           (fechas que trae el propio catastro)
#                         - cambios detectados entre fotos (script 01)
#   panel_anual.csv     RUC x ANIO con los conceptos del IR como columnas
#                       + datos de identidad (para analisis/econometria)
#   panel_financiero.csv  estados financieros Supercias unidos por RUC
#                         (solo si existen los CSV del otro proyecto)
#
# USO:
#   python 03_sri_base_historica.py
###############################################################################

import csv
import sys
from collections import defaultdict
from datetime import date

from sri_config import (
    CATASTRO_ACTUAL, HISTORICO_CAMBIOS, IR_PANEL, DIR_BASE, DIR_SUPERCIAS_EEFF,
)
from sri_utils import log, separador, leer_csv, escribir_csv

IDENTIDAD = ["RAZON_SOCIAL", "CODIGO_CIIU", "ACTIVIDAD_ECONOMICA", "PROVINCIA",
             "ESTADO_CONTRIBUYENTE", "CLASE_CONTRIBUYENTE"]


def _anios_desde(fecha_iso: str) -> str:
    try:
        y, m, d = (int(x) for x in fecha_iso[:10].split("-"))
        return f"{(date.today() - date(y, m, d)).days / 365.25:.1f}"
    except Exception:
        return ""


# ===========================================================================
# LINEA DE TIEMPO
# ===========================================================================

def construir_linea_tiempo(empresas: dict, historico: list) -> list:
    eventos = []
    for ruc, e in empresas.items():
        for campo, evento in (("FECHA_INICIO_ACTIVIDADES", "INICIO_ACTIVIDADES"),
                              ("FECHA_SUSPENSION_DEFINITIVA", "SUSPENSION_DEFINITIVA"),
                              ("FECHA_REINICIO_ACTIVIDADES", "REINICIO_ACTIVIDADES")):
            if e.get(campo):
                eventos.append({"RUC": ruc, "FECHA": e[campo], "EVENTO": evento,
                                "DETALLE": "", "FUENTE": "catastro"})
    for h in historico:
        if h["TIPO_CAMBIO"] == "CAMBIO":
            detalle = f"{h['CAMPO']}: {h['VALOR_ANTERIOR']} -> {h['VALOR_NUEVO']}"
        else:
            detalle = h.get("RAZON_SOCIAL", "")
        eventos.append({"RUC": h["RUC"], "FECHA": h["FECHA_SNAPSHOT"],
                        "EVENTO": f"{h['TIPO_CAMBIO']}_CATASTRO" if h["TIPO_CAMBIO"] != "CAMBIO"
                        else f"CAMBIO_{h['CAMPO']}",
                        "DETALLE": detalle,
                        "FUENTE": f"comparacion fotos {h['FECHA_ANTERIOR']} vs {h['FECHA_SNAPSHOT']}"})
    eventos.sort(key=lambda ev: (ev["RUC"], ev["FECHA"]))
    return eventos


# ===========================================================================
# PANEL ANUAL (IR)
# ===========================================================================

def construir_panel_anual(empresas: dict, ir: list) -> tuple:
    celdas = defaultdict(dict)   # (ruc, anio) -> {concepto: valor}
    conceptos = []
    for f in ir:
        clave = (f["RUC"], f["ANIO"])
        celdas[clave][f["CONCEPTO"]] = f["VALOR"]
        if f["CONCEPTO"] not in conceptos:
            conceptos.append(f["CONCEPTO"])

    filas = []
    for (ruc, anio) in sorted(celdas):
        e = empresas.get(ruc, {})
        fila = {"RUC": ruc, "ANIO": anio}
        fila.update({k: e.get(k, "") for k in IDENTIDAD})
        fila.update(celdas[(ruc, anio)])
        filas.append(fila)
    columnas = ["RUC", "ANIO"] + IDENTIDAD + conceptos
    return filas, columnas, conceptos


# ===========================================================================
# EEFF SUPERCIAS (opcional)
# ===========================================================================

def leer_eeff_supercias() -> list:
    """Unir los CSV eeff_<RUC>.csv del proyecto Supercias (si existen)."""
    if not DIR_SUPERCIAS_EEFF.exists():
        return []
    filas = []
    for f in sorted(DIR_SUPERCIAS_EEFF.glob("eeff_*.csv")):
        if "PARCIAL" in f.name:
            continue
        with open(f, encoding="utf-8-sig", newline="") as fh:
            for fila in csv.DictReader(fh):
                fila["RUC"] = (fila.get("expediente") or
                               f.stem.replace("eeff_", "")).strip()
                fila["ANIO"] = (fila.get("fecha_corte") or "")[:4]
                filas.append(fila)
    return filas


# ===========================================================================
# PRINCIPAL
# ===========================================================================

def main() -> None:
    separador("BASE HISTORICA DE EMPRESAS - SRI")

    if not CATASTRO_ACTUAL.exists():
        log.error("Falta el catastro: ejecuta primero 01_sri_catastro.py")
        sys.exit(2)

    empresas = {e["RUC"]: e for e in leer_csv(CATASTRO_ACTUAL)}
    historico = leer_csv(HISTORICO_CAMBIOS)
    ir = leer_csv(IR_PANEL)
    eeff = leer_eeff_supercias()
    log.info(f"Catastro: {len(empresas):,} empresas | cambios historicos: "
             f"{len(historico):,} | filas IR: {len(ir):,} | filas EEFF: {len(eeff):,}")

    # --- Linea de tiempo ---
    eventos = construir_linea_tiempo(empresas, historico)
    escribir_csv(DIR_BASE / "linea_tiempo.csv", eventos,
                 ["RUC", "FECHA", "EVENTO", "DETALLE", "FUENTE"])

    # --- Panel anual IR ---
    panel, cols_panel, conceptos = construir_panel_anual(empresas, ir)
    escribir_csv(DIR_BASE / "panel_anual.csv", panel, cols_panel)

    # --- Panel financiero Supercias ---
    rucs_eeff = set()
    if eeff:
        rucs_eeff = {f["RUC"] for f in eeff}
        escribir_csv(DIR_BASE / "panel_financiero.csv", eeff)

    # --- Tabla de empresas con indicadores ---
    cambios_por_ruc = defaultdict(int)
    ultimo_cambio = {}
    for h in historico:
        cambios_por_ruc[h["RUC"]] += 1
        ultimo_cambio[h["RUC"]] = max(ultimo_cambio.get(h["RUC"], ""), h["FECHA_SNAPSHOT"])

    anios_ir = defaultdict(set)
    for f in ir:
        anios_ir[f["RUC"]].add(f["ANIO"])

    filas_emp = []
    for ruc in sorted(empresas):
        e = dict(empresas[ruc])
        a = sorted(anios_ir.get(ruc, ()))
        e.update({
            "ANTIGUEDAD_ANIOS": _anios_desde(e.get("FECHA_INICIO_ACTIVIDADES", "")),
            "N_CAMBIOS_REGISTRADOS": cambios_por_ruc.get(ruc, 0),
            "FECHA_ULTIMO_CAMBIO": ultimo_cambio.get(ruc, ""),
            "IR_N_ANIOS": len(a),
            "IR_PRIMER_ANIO": a[0] if a else "",
            "IR_ULTIMO_ANIO": a[-1] if a else "",
            "TIENE_EEFF_SUPERCIAS": "S" if ruc in rucs_eeff else "N",
        })
        filas_emp.append(e)
    escribir_csv(DIR_BASE / "empresas.csv", filas_emp)

    separador("RESUMEN")
    con_ir = sum(1 for e in filas_emp if e["IR_N_ANIOS"])
    log.info(f"empresas.csv        {len(filas_emp):,} empresas ({con_ir:,} con historico IR)")
    log.info(f"linea_tiempo.csv    {len(eventos):,} eventos")
    log.info(f"panel_anual.csv     {len(panel):,} filas RUC-anio "
             f"({len(conceptos)} conceptos IR)")
    if eeff:
        log.info(f"panel_financiero.csv {len(eeff):,} filas ({len(rucs_eeff)} RUC)")
    log.info(f"Carpeta: {DIR_BASE}")


if __name__ == "__main__":
    main()
