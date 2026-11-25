#!/usr/bin/env python3
###############################################################################
# 02_sri_impuesto_renta.py
# Historico de Impuesto a la Renta causado por RUC (consulta individual SRI)
###############################################################################
#
# FUENTE: consulta publica del SRI por RUC (IR causado / Salida de Divisas).
#         Es una consulta INDIVIDUAL: una peticion por empresa. Por eso:
#           - limitador de ritmo central (2-4 s entre peticiones)
#           - descanso largo cada N consultas
#           - tope de consultas por ejecucion (MAX_CONSULTAS_IR_POR_SESION)
#           - se detiene en seco ante bloqueo o CAPTCHA (no se intenta saltar)
#
# LA PETICION SE DEFINE EN sri_ir_request.json (no esta fija en el codigo):
#   El endpoint exacto del SRI no esta documentado publicamente. Se captura
#   UNA vez desde el navegador (ver instrucciones al ejecutar sin plantilla)
#   y el script la repite para cada RUC reemplazando {RUC}.
#
# SALIDAS:
#   impuesto_renta/raw/<RUC>.json        respuesta cruda (nunca se pierde nada)
#   impuesto_renta/ir_causado_panel.csv  panel largo: RUC, ANIO, CONCEPTO, VALOR
#
# ENTRADA (que RUC consultar), en este orden de prioridad:
#   1. impuesto_renta/rucs_objetivo.csv (columna RUC) si existe -> tu lista
#   2. si no: empresas ACTIVAS de catastro_empresas_actual.csv (script 01)
#
# USO:
#   python 02_sri_impuesto_renta.py                 consultar pendientes
#   python 02_sri_impuesto_renta.py --solo-parsear  rehacer el panel desde raw/
#   python 02_sri_impuesto_renta.py --probar 1790016919001   probar 1 RUC
###############################################################################

import argparse
import json
import re
import sys
from datetime import datetime
from pathlib import Path

from sri_config import (
    IR_REQUEST_PLANTILLA, DIR_IR_RAW, IR_PANEL, RUCS_OBJETIVO, CATASTRO_ACTUAL,
    MAX_CONSULTAS_IR_POR_SESION, DESCANSO_CADA_N, PAUSA_DESCANSO,
)
from sri_utils import (
    log, separador, esperar, BloqueoError, CaptchaError,
    crear_sesion, peticion, peticiones_realizadas, leer_csv, escribir_csv,
)

COLUMNAS_PANEL = ["RUC", "ANIO", "CONCEPTO", "VALOR", "FECHA_CONSULTA"]

INSTRUCCIONES_PLANTILLA = f"""
No existe la plantilla de la peticion: {IR_REQUEST_PLANTILLA.name}

Como crearla (una sola vez, ~2 minutos):
  1. Abre en Chrome/Edge la consulta del SRI de "Impuesto a la Renta causado"
     (SRI en linea > Consultas sin clave).
  2. Pulsa F12 > pestana "Red" (Network). Marca "Conservar registro".
  3. Haz la consulta con un RUC cualquiera.
  4. En la lista, busca la peticion que devuelve los valores (suele ser tipo
     "fetch/xhr" y su respuesta trae anios e importes).
  5. Clic derecho > Copiar > "Copiar como cURL (bash)" y pegaselo a Claude,
     o crea el archivo a mano copiando sri_ir_request.ejemplo.json.

Si la consulta del SRI exige resolver un CAPTCHA (casilla "No soy un robot"),
este script NO puede automatizarla: se detendra y avisara.
"""


# ===========================================================================
# PLANTILLA DE PETICION
# ===========================================================================

def cargar_plantilla() -> dict:
    if not IR_REQUEST_PLANTILLA.exists():
        print(INSTRUCCIONES_PLANTILLA)
        sys.exit(2)
    plantilla = json.loads(IR_REQUEST_PLANTILLA.read_text(encoding="utf-8"))
    if "{RUC}" not in json.dumps(plantilla):
        raise ValueError(f"{IR_REQUEST_PLANTILLA.name} no contiene el marcador {{RUC}}")
    return plantilla


def _reemplazar(obj, ruc: str):
    """Reemplazar {RUC} en cualquier string dentro de la plantilla."""
    if isinstance(obj, str):
        return obj.replace("{RUC}", ruc)
    if isinstance(obj, dict):
        return {k: _reemplazar(v, ruc) for k, v in obj.items()}
    if isinstance(obj, list):
        return [_reemplazar(v, ruc) for v in obj]
    return obj


def consultar_ruc(session, plantilla: dict, ruc: str):
    """Hacer la consulta de un RUC. Devuelve el contenido (dict/list o texto)."""
    p = _reemplazar(plantilla, ruc)
    kwargs = {"headers": p.get("headers") or {}}
    if p.get("params"):
        kwargs["params"] = p["params"]
    if p.get("json") is not None:
        kwargs["json"] = p["json"]
    elif p.get("data") is not None:
        kwargs["data"] = p["data"]

    resp = peticion(session, p.get("method", "GET").upper(), p["url"], **kwargs)
    try:
        return resp.json()
    except ValueError:
        return resp.text


# ===========================================================================
# PARSEO (generico: la estructura exacta se confirma con la 1a respuesta real)
# ===========================================================================

CLAVES_ANIO = ("anio", "año", "ano", "ejercicio", "periodo", "aniofiscal", "year")
PATRON_ANIO = re.compile(r"^(19|20)\d{2}$")


def _es_clave_anio(k: str) -> bool:
    k = k.lower().replace("_", "")
    return any(c in k for c in CLAVES_ANIO)


def _a_numero(v):
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v)
    if isinstance(v, str):
        s = v.strip().replace("$", "").replace(" ", "")
        if re.fullmatch(r"-?[\d.,]+", s):
            # 1.234,56 (es) o 1,234.56 (en)
            if "," in s and "." in s:
                s = s.replace(".", "").replace(",", ".") if s.rfind(",") > s.rfind(".") \
                    else s.replace(",", "")
            elif "," in s:
                s = s.replace(",", ".")
            try:
                return float(s)
            except ValueError:
                return None
    return None


def parsear_respuesta(ruc: str, contenido, fecha_consulta: str) -> list:
    """Buscar en la respuesta registros {anio, importes...} -> filas largas."""
    filas = []

    def recorrer(nodo):
        if isinstance(nodo, dict):
            anio = None
            for k, v in nodo.items():
                if _es_clave_anio(k) and PATRON_ANIO.match(str(v).strip()[:4]):
                    anio = str(v).strip()[:4]
                    break
            if anio:
                for k, v in nodo.items():
                    if _es_clave_anio(k):
                        continue
                    num = _a_numero(v)
                    if num is not None:
                        filas.append({"RUC": ruc, "ANIO": anio, "CONCEPTO": k,
                                      "VALOR": num, "FECHA_CONSULTA": fecha_consulta})
            for v in nodo.values():
                if isinstance(v, (dict, list)):
                    recorrer(v)
        elif isinstance(nodo, list):
            for v in nodo:
                recorrer(v)

    recorrer(contenido)
    return filas


def reconstruir_panel() -> int:
    """Rehacer el panel completo a partir de todos los raw/<RUC>.json."""
    filas = []
    for f in sorted(DIR_IR_RAW.glob("*.json")):
        try:
            reg = json.loads(f.read_text(encoding="utf-8"))
        except Exception:
            continue
        filas.extend(parsear_respuesta(reg["ruc"], reg["respuesta"], reg["fecha_consulta"]))
    return escribir_csv(IR_PANEL, filas, COLUMNAS_PANEL)


# ===========================================================================
# LISTA DE RUC A CONSULTAR
# ===========================================================================

def rucs_a_consultar() -> list:
    if RUCS_OBJETIVO.exists():
        rucs = [f["RUC"].strip() for f in leer_csv(RUCS_OBJETIVO) if f.get("RUC")]
        log.info(f"Lista propia: {RUCS_OBJETIVO.name} ({len(rucs):,} RUC)")
        return rucs
    if not CATASTRO_ACTUAL.exists():
        log.error("No hay lista de RUC: ejecuta primero 01_sri_catastro.py "
                  f"o crea {RUCS_OBJETIVO}")
        sys.exit(2)
    emp = leer_csv(CATASTRO_ACTUAL)
    rucs = [e["RUC"] for e in emp if e.get("ESTADO_CONTRIBUYENTE") == "ACTIVO"]
    log.info(f"Empresas ACTIVAS del catastro: {len(rucs):,}")
    return rucs


# ===========================================================================
# PRINCIPAL
# ===========================================================================

def guardar_raw(ruc: str, contenido, fecha: str) -> None:
    destino = DIR_IR_RAW / f"{ruc}.json"
    tmp = destino.with_suffix(".tmp")
    tmp.write_text(json.dumps({"ruc": ruc, "fecha_consulta": fecha,
                               "respuesta": contenido}, ensure_ascii=False),
                   encoding="utf-8")
    tmp.replace(destino)


def main(refrescar: bool) -> None:
    separador("IMPUESTO A LA RENTA CAUSADO POR RUC - SRI")
    plantilla = cargar_plantilla()

    todos = rucs_a_consultar()
    pendientes = [r for r in todos
                  if refrescar or not (DIR_IR_RAW / f"{r}.json").exists()]
    if MAX_CONSULTAS_IR_POR_SESION:
        lote = pendientes[:MAX_CONSULTAS_IR_POR_SESION]
    else:
        lote = pendientes
    log.info(f"Ya consultados: {len(todos) - len(pendientes):,} | pendientes: "
             f"{len(pendientes):,} | en esta ejecucion: {len(lote):,}")

    session = crear_sesion()
    ok = sin_datos = errores = 0
    motivo_parada = ""

    for n, ruc in enumerate(lote, start=1):
        if n > 1 and (n - 1) % DESCANSO_CADA_N == 0:
            log.info(f"Descanso tras {n - 1} consultas...")
            esperar(PAUSA_DESCANSO["base"], PAUSA_DESCANSO["jitter"])

        fecha = datetime.now().isoformat(timespec="seconds")
        try:
            contenido = consultar_ruc(session, plantilla, ruc)
        except CaptchaError as e:
            motivo_parada = (f"{e}. La consulta exige CAPTCHA humano: "
                             "no se automatiza. Revisa la fuente.")
            break
        except BloqueoError as e:
            motivo_parada = f"{e}. Espera 1-2 horas y vuelve a ejecutar (se reanuda)."
            break
        except Exception as e:
            errores += 1
            log.warning(f"[{n}/{len(lote)}] {ruc}: error {str(e)[:120]}")
            if errores >= 5 and ok == 0:
                motivo_parada = ("5 errores sin ninguna consulta buena: "
                                 "revisa la plantilla de la peticion.")
                break
            continue

        guardar_raw(ruc, contenido, fecha)
        filas = parsear_respuesta(ruc, contenido, fecha)
        if filas:
            ok += 1
            anios = sorted({f["ANIO"] for f in filas})
            log.info(f"[{n}/{len(lote)}] {ruc}: {len(anios)} anios "
                     f"({anios[0]}-{anios[-1]})")
        else:
            sin_datos += 1
            log.info(f"[{n}/{len(lote)}] {ruc}: sin valores reconocibles "
                     "(respuesta guardada en raw/)")

    n_filas = reconstruir_panel()

    separador("RESUMEN")
    log.info(f"Con datos: {ok} | sin datos: {sin_datos} | errores: {errores} | "
             f"peticiones HTTP: {peticiones_realizadas()}")
    log.info(f"Panel: {IR_PANEL.name} ({n_filas:,} filas)")
    if motivo_parada:
        log.warning(f"SESION DETENIDA: {motivo_parada}")
    elif len(pendientes) > len(lote):
        log.info(f"Quedan {len(pendientes) - len(lote):,} RUC. Vuelve a ejecutar.")


def probar(ruc: str) -> None:
    """Consultar un solo RUC y mostrar la respuesta (para validar la plantilla)."""
    plantilla = cargar_plantilla()
    contenido = consultar_ruc(crear_sesion(), plantilla, ruc)
    texto = json.dumps(contenido, ensure_ascii=False, indent=2) \
        if not isinstance(contenido, str) else contenido
    print(texto[:4000])
    filas = parsear_respuesta(ruc, contenido, datetime.now().isoformat(timespec="seconds"))
    print(f"\n--> {len(filas)} valores reconocidos")
    for f in filas[:20]:
        print(f"    {f['ANIO']} | {f['CONCEPTO']} = {f['VALOR']}")


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description="IR causado por RUC (SRI)")
    ap.add_argument("--solo-parsear", action="store_true",
                    help="No consulta: rehace el panel desde raw/")
    ap.add_argument("--refrescar", action="store_true",
                    help="Volver a consultar tambien los RUC ya consultados")
    ap.add_argument("--probar", metavar="RUC", help="Probar la plantilla con 1 RUC")
    args = ap.parse_args()
    try:
        if args.solo_parsear:
            log.info(f"Panel reconstruido: {reconstruir_panel():,} filas")
        elif args.probar:
            probar(args.probar)
        else:
            main(args.refrescar)
    except KeyboardInterrupt:
        log.info("Interrumpido (lo consultado ya esta guardado en raw/)")
        sys.exit(0)
