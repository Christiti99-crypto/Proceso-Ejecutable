#!/usr/bin/env python3
###############################################################################
# 01_sri_catastro.py
# Catastro de empresas del SRI (datos abiertos) + historico de cambios
###############################################################################
#
# FUENTE: https://www.sri.gob.ec/datasets  (descarga directa, sin scraping)
#         24 zips "SRI_RUC_<Provincia>.zip", CSV separado por "|", UTF-8,
#         una fila por ESTABLECIMIENTO.
#
# QUE HACE:
#   1. Descarga los 24 zips (con limitador de ritmo y reanudacion)
#   2. Filtra SOCIEDADES (configurable) y consolida UNA fila por RUC:
#      datos de la matriz + numero de establecimientos (total y abiertos)
#   3. Guarda una FOTO fechada:  snapshots/catastro_empresas_<fecha>.csv.gz
#      y la version vigente:      catastro_empresas_actual.csv
#   4. Compara con la foto anterior y agrega al historico_cambios.csv:
#        ALTA     -> RUC nuevo en el catastro
#        BAJA     -> RUC que desaparecio del catastro
#        CAMBIO   -> cambio en un campo seguido (estado, CIIU, razon social...)
#
#   Ejecutandolo periodicamente (ej. cada mes) se construye el historico:
#   el SRI solo publica la foto actual, el historico lo armamos nosotros.
#
# USO:
#   python 01_sri_catastro.py
#   python 01_sri_catastro.py --provincias Galapagos Pichincha   (prueba)
###############################################################################

import argparse
import csv
import gzip
import io
import json
import sys
import zipfile
from datetime import date
from pathlib import Path
from urllib.parse import quote

from sri_config import (
    URL_DATOS_ABIERTOS, PROVINCIAS, CSV_SEPARADOR, CSV_ENCODING,
    TIPOS_CONTRIBUYENTE, CAMPOS_SEGUIMIENTO, BORRAR_ZIPS,
    DIR_SNAPSHOTS, DIR_DESCARGAS, CATASTRO_ACTUAL, HISTORICO_CAMBIOS,
    PAUSA_ENTRE_DESCARGAS, TIMEOUT_DESCARGA,
)
from sri_utils import (
    log, separador, esperar, BloqueoError, CaptchaError,
    crear_sesion, peticion, peticiones_realizadas,
    escribir_csv, leer_csv, anexar_csv,
)

# Columnas de la tabla consolidada (una fila por RUC)
COLUMNAS_EMPRESA = [
    "RUC", "RAZON_SOCIAL", "TIPO_CONTRIBUYENTE", "ESTADO_CONTRIBUYENTE",
    "CLASE_CONTRIBUYENTE", "OBLIGADO", "AGENTE_RETENCION", "ESPECIAL",
    "CODIGO_CIIU", "ACTIVIDAD_ECONOMICA",
    "FECHA_INICIO_ACTIVIDADES", "FECHA_ACTUALIZACION",
    "FECHA_SUSPENSION_DEFINITIVA", "FECHA_REINICIO_ACTIVIDADES",
    "CODIGO_JURISDICCION", "PROVINCIA", "CANTON", "PARROQUIA",
    "NOMBRE_COMERCIAL_MATRIZ",
    "N_ESTABLECIMIENTOS", "N_ESTABLECIMIENTOS_ABIERTOS",
    "_EST_MATRIZ",  # interno: numero de establecimiento usado como matriz
]
COLUMNAS_HISTORICO = [
    "RUC", "FECHA_ANTERIOR", "FECHA_SNAPSHOT", "TIPO_CAMBIO",
    "CAMPO", "VALOR_ANTERIOR", "VALOR_NUEVO", "RAZON_SOCIAL",
]


# ===========================================================================
# DESCARGA
# ===========================================================================

def descargar_zip(session, provincia: str, destino: Path) -> Path:
    """Descargar el zip de una provincia (en streaming)."""
    if destino.exists() and zipfile.is_zipfile(destino):
        log.info(f"  Ya descargado hoy: {destino.name}")
        return destino

    url = f"{URL_DATOS_ABIERTOS}/{quote(f'SRI_RUC_{provincia}.zip')}"
    log.info(f"  Descargando {url}")
    resp = peticion(session, "GET", url, stream=True,
                    timeout=TIMEOUT_DESCARGA, revisar=False)

    ctype = resp.headers.get("Content-Type", "")
    if "html" in ctype:
        raise RuntimeError(f"El servidor devolvio HTML en vez del zip ({provincia})")

    tmp = destino.with_suffix(".part")
    total = 0
    with open(tmp, "wb") as f:
        for bloque in resp.iter_content(chunk_size=1 << 20):
            f.write(bloque)
            total += len(bloque)
    if not zipfile.is_zipfile(tmp):
        tmp.unlink(missing_ok=True)
        raise RuntimeError(f"Archivo descargado no es un zip valido ({provincia})")
    tmp.replace(destino)
    log.info(f"  OK {destino.name} ({total / 1e6:.1f} MB)")
    return destino


# ===========================================================================
# PROCESAMIENTO
# ===========================================================================

def _fecha(valor: str) -> str:
    """'2001-05-28 00:00:00' -> '2001-05-28'."""
    return (valor or "").strip()[:10]


def _num_est(valor: str) -> int:
    try:
        return int(valor)
    except (TypeError, ValueError):
        return 999999


def procesar_zip(ruta_zip: Path, empresas: dict) -> tuple:
    """Leer el CSV del zip y consolidar SOCIEDADES por RUC dentro de `empresas`.

    Returns:
        (filas_leidas, filas_filtradas)
    """
    leidas = filtradas = 0
    with zipfile.ZipFile(ruta_zip) as z:
        miembros = [m for m in z.namelist() if m.lower().endswith(".csv")]
        if not miembros:
            raise RuntimeError(f"{ruta_zip.name} no contiene CSV")
        for miembro in miembros:
            with z.open(miembro) as raw:
                texto = io.TextIOWrapper(raw, encoding=CSV_ENCODING,
                                         errors="replace", newline="")
                lector = csv.DictReader(texto, delimiter=CSV_SEPARADOR,
                                        quoting=csv.QUOTE_NONE)
                for fila in lector:
                    leidas += 1
                    if fila.get("TIPO_CONTRIBUYENTE") not in TIPOS_CONTRIBUYENTE:
                        continue
                    filtradas += 1
                    _acumular(empresas, fila)
    return leidas, filtradas


def _acumular(empresas: dict, fila: dict) -> None:
    ruc = (fila.get("NUMERO_RUC") or "").strip()
    if not ruc:
        return
    n_est = _num_est(fila.get("NUMERO_ESTABLECIMIENTO"))
    abierto = fila.get("ESTADO_ESTABLECIMIENTO") == "ABI"

    emp = empresas.get(ruc)
    if emp is None:
        emp = {"RUC": ruc, "N_ESTABLECIMIENTOS": 0,
               "N_ESTABLECIMIENTOS_ABIERTOS": 0, "_EST_MATRIZ": 10**9}
        empresas[ruc] = emp

    emp["N_ESTABLECIMIENTOS"] += 1
    emp["N_ESTABLECIMIENTOS_ABIERTOS"] += int(abierto)

    # Datos generales: se toman del establecimiento con numero mas bajo (matriz)
    if n_est < emp["_EST_MATRIZ"]:
        emp["_EST_MATRIZ"] = n_est
        emp.update({
            "RAZON_SOCIAL": fila.get("RAZON_SOCIAL", "").strip(),
            "TIPO_CONTRIBUYENTE": fila.get("TIPO_CONTRIBUYENTE", ""),
            "ESTADO_CONTRIBUYENTE": fila.get("ESTADO_CONTRIBUYENTE", ""),
            "CLASE_CONTRIBUYENTE": fila.get("CLASE_CONTRIBUYENTE", ""),
            "OBLIGADO": fila.get("OBLIGADO", ""),
            "AGENTE_RETENCION": fila.get("AGENTE_RETENCION", ""),
            "ESPECIAL": fila.get("ESPECIAL", ""),
            "CODIGO_CIIU": fila.get("CODIGO_CIIU", ""),
            "ACTIVIDAD_ECONOMICA": fila.get("ACTIVIDAD_ECONOMICA", "").strip(),
            "FECHA_INICIO_ACTIVIDADES": _fecha(fila.get("FECHA_INICIO_ACTIVIDADES")),
            "FECHA_ACTUALIZACION": _fecha(fila.get("FECHA_ACTUALIZACION")),
            "FECHA_SUSPENSION_DEFINITIVA": _fecha(fila.get("FECHA_SUSPENSION_DEFINITIVA")),
            "FECHA_REINICIO_ACTIVIDADES": _fecha(fila.get("FECHA_REINICIO_ACTIVIDADES")),
            "CODIGO_JURISDICCION": fila.get("CODIGO_JURISDICCION", ""),
            "PROVINCIA": fila.get("DESCRIPCION_PROVINCIA_EST", ""),
            "CANTON": fila.get("DESCRIPCION_CANTON_EST", ""),
            "PARROQUIA": fila.get("DESCRIPCION_PARROQUIA_EST", ""),
            "NOMBRE_COMERCIAL_MATRIZ": fila.get("NOMBRE_FANTASIA_COMERCIAL", "").strip(),
        })


def _unir(total: dict, parte: dict) -> None:
    """Unir la consolidacion de una provincia al total nacional."""
    for ruc, emp in parte.items():
        acum = total.get(ruc)
        if acum is None:
            total[ruc] = emp
            continue
        n_tot = acum["N_ESTABLECIMIENTOS"] + emp["N_ESTABLECIMIENTOS"]
        n_abi = acum["N_ESTABLECIMIENTOS_ABIERTOS"] + emp["N_ESTABLECIMIENTOS_ABIERTOS"]
        if emp["_EST_MATRIZ"] < acum["_EST_MATRIZ"]:
            acum.update(emp)  # la matriz esta en esta provincia
        acum["N_ESTABLECIMIENTOS"] = n_tot
        acum["N_ESTABLECIMIENTOS_ABIERTOS"] = n_abi


# ===========================================================================
# SNAPSHOTS E HISTORICO
# ===========================================================================

def ruta_snapshot(fecha: str) -> Path:
    return DIR_SNAPSHOTS / f"catastro_empresas_{fecha}.csv.gz"


def guardar_snapshot(empresas: dict, fecha: str) -> Path:
    destino = ruta_snapshot(fecha)
    tmp = destino.with_suffix(".tmp")
    with gzip.open(tmp, "wt", encoding="utf-8", newline="") as f:
        w = csv.DictWriter(f, fieldnames=COLUMNAS_EMPRESA, extrasaction="ignore")
        w.writeheader()
        for ruc in sorted(empresas):
            w.writerow(empresas[ruc])
    tmp.replace(destino)
    return destino


def leer_snapshot(path: Path) -> dict:
    with gzip.open(path, "rt", encoding="utf-8", newline="") as f:
        return {fila["RUC"]: fila for fila in csv.DictReader(f)}


def snapshot_anterior(fecha: str):
    """Ultima foto con fecha ANTERIOR a `fecha` (o None)."""
    previas = sorted(
        p for p in DIR_SNAPSHOTS.glob("catastro_empresas_*.csv.gz")
        if p.name < ruta_snapshot(fecha).name
    )
    return previas[-1] if previas else None


def calcular_cambios(anterior: dict, actual: dict, f_ant: str, f_act: str) -> list:
    cambios = []

    def fila(ruc, tipo, campo="", v_ant="", v_new="", nombre=""):
        return {"RUC": ruc, "FECHA_ANTERIOR": f_ant, "FECHA_SNAPSHOT": f_act,
                "TIPO_CAMBIO": tipo, "CAMPO": campo, "VALOR_ANTERIOR": v_ant,
                "VALOR_NUEVO": v_new, "RAZON_SOCIAL": nombre}

    for ruc, emp in actual.items():
        prev = anterior.get(ruc)
        if prev is None:
            cambios.append(fila(ruc, "ALTA", nombre=emp.get("RAZON_SOCIAL", "")))
            continue
        for campo in CAMPOS_SEGUIMIENTO:
            v_ant = str(prev.get(campo, "") or "")
            v_new = str(emp.get(campo, "") or "")
            if v_ant != v_new:
                cambios.append(fila(ruc, "CAMBIO", campo, v_ant, v_new,
                                    emp.get("RAZON_SOCIAL", "")))
    for ruc, prev in anterior.items():
        if ruc not in actual:
            cambios.append(fila(ruc, "BAJA", nombre=prev.get("RAZON_SOCIAL", "")))
    return cambios


def actualizar_historico(cambios: list, fecha: str) -> None:
    """Agregar cambios al historico. Si ya se corrio hoy, reemplaza los de hoy."""
    existentes = leer_csv(HISTORICO_CAMBIOS)
    if any(f.get("FECHA_SNAPSHOT") == fecha for f in existentes):
        existentes = [f for f in existentes if f.get("FECHA_SNAPSHOT") != fecha]
        escribir_csv(HISTORICO_CAMBIOS, existentes + cambios, COLUMNAS_HISTORICO)
    else:
        anexar_csv(HISTORICO_CAMBIOS, cambios, COLUMNAS_HISTORICO)


# ===========================================================================
# PRINCIPAL
# ===========================================================================

def main(provincias: list) -> None:
    fecha = date.today().isoformat()
    separador(f"CATASTRO SRI - EMPRESAS ({', '.join(sorted(TIPOS_CONTRIBUYENTE))}) - {fecha}")

    completo = set(provincias) == set(PROVINCIAS)
    dir_hoy = DIR_DESCARGAS / fecha
    dir_hoy.mkdir(parents=True, exist_ok=True)

    session = crear_sesion()
    errores = []

    # Cada provincia se consolida y se guarda aparte (emp_<prov>.json.gz):
    # si se corta, al volver a ejecutar se reanuda sin re-descargar lo hecho.
    for i, prov in enumerate(provincias, start=1):
        parcial = dir_hoy / f"emp_{prov}.json.gz"
        if parcial.exists():
            log.info(f"[{i}/{len(provincias)}] {prov}: ya procesada hoy")
            continue
        log.info(f"[{i}/{len(provincias)}] {prov}")
        ruta = dir_hoy / f"SRI_RUC_{prov}.zip"
        try:
            descargar_zip(session, prov, ruta)
            emp_prov = {}
            leidas, filtradas = procesar_zip(ruta, emp_prov)
            log.info(f"  {leidas:,} filas leidas | {filtradas:,} de empresas | "
                     f"{len(emp_prov):,} RUC")
        except (BloqueoError, CaptchaError) as e:
            log.error(f"{e}. Se detiene; vuelve a ejecutar mas tarde (se reanuda).")
            break
        except Exception as e:
            log.error(f"  Error en {prov}: {e}")
            errores.append(prov)
            continue

        tmp = parcial.with_suffix(".tmp")
        with gzip.open(tmp, "wt", encoding="utf-8") as f:
            json.dump(emp_prov, f)
        tmp.replace(parcial)
        if BORRAR_ZIPS:
            ruta.unlink(missing_ok=True)
        esperar(PAUSA_ENTRE_DESCARGAS["base"], PAUSA_ENTRE_DESCARGAS["jitter"])

    faltan = [p for p in provincias if not (dir_hoy / f"emp_{p}.json.gz").exists()]
    if faltan:
        separador("INCOMPLETO")
        log.warning(f"Faltan provincias: {', '.join(faltan)}")
        log.warning("Vuelve a ejecutar: se reanuda donde quedo. "
                    "No se genera foto ni historico con datos incompletos.")
        sys.exit(1)

    # Unir provincias (un RUC puede tener establecimientos en varias)
    empresas = {}
    for prov in provincias:
        with gzip.open(dir_hoy / f"emp_{prov}.json.gz", "rt", encoding="utf-8") as f:
            _unir(empresas, json.load(f))
    log.info(f"Consolidado nacional: {len(empresas):,} empresas")

    if not completo:
        prueba = CATASTRO_ACTUAL.with_name("catastro_empresas_PRUEBA.csv")
        escribir_csv(prueba, (empresas[r] for r in sorted(empresas)),
                     [c for c in COLUMNAS_EMPRESA if not c.startswith("_")])
        log.info(f"Ejecucion de PRUEBA ({len(provincias)} provincias): {prueba.name}. "
                 "No se guarda foto ni se toca el historico.")
        return

    # Foto completa del dia
    snap = guardar_snapshot(empresas, fecha)
    escribir_csv(CATASTRO_ACTUAL, (empresas[r] for r in sorted(empresas)),
                 [c for c in COLUMNAS_EMPRESA if not c.startswith("_")])
    log.info(f"Foto guardada: {snap.name} ({len(empresas):,} empresas)")

    # Historico de cambios vs la foto anterior
    prev_path = snapshot_anterior(fecha)
    if prev_path is None:
        log.info("Primera foto: queda como linea base. "
                 "Los cambios se registran desde la proxima ejecucion.")
    else:
        f_ant = prev_path.name.replace("catastro_empresas_", "").replace(".csv.gz", "")
        cambios = calcular_cambios(leer_snapshot(prev_path), empresas, f_ant, fecha)
        actualizar_historico(cambios, fecha)
        resumen = {}
        for c in cambios:
            resumen[c["TIPO_CAMBIO"]] = resumen.get(c["TIPO_CAMBIO"], 0) + 1
        log.info(f"Cambios vs {f_ant}: {resumen or 'ninguno'}")

    # Limpiar parciales del dia
    for p in dir_hoy.glob("emp_*.json.gz"):
        p.unlink(missing_ok=True)

    separador("RESUMEN")
    activas = sum(1 for e in empresas.values() if e.get("ESTADO_CONTRIBUYENTE") == "ACTIVO")
    log.info(f"Empresas: {len(empresas):,} (activas: {activas:,})")
    log.info(f"Peticiones HTTP: {peticiones_realizadas()}")
    log.info(f"Archivo vigente: {CATASTRO_ACTUAL}")
    if errores:
        log.warning(f"Provincias con error: {errores}")


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description="Catastro de empresas SRI + historico")
    ap.add_argument("--provincias", nargs="+", choices=PROVINCIAS,
                    help="Procesar solo estas provincias (para pruebas)")
    args = ap.parse_args()
    try:
        main(args.provincias or PROVINCIAS)
    except KeyboardInterrupt:
        log.info("Interrumpido por el usuario (se reanuda al volver a ejecutar)")
        sys.exit(0)
