###############################################################################
# sri_utils.py
# Utilidades compartidas - Base historica de empresas (SRI Ecuador)
#
#   - Logging
#   - Limitador de ritmo CENTRAL (toda peticion pasa por aqui)
#   - Peticiones con reintentos + deteccion de bloqueo / CAPTCHA
#   - Checkpoint JSON
#   - Lectura / escritura de CSV
###############################################################################

import csv
import json
import logging
import random
import time
from pathlib import Path
from typing import Iterable, Optional

import requests

from sri_config import (
    USER_AGENT, MAX_REINTENTOS, TIMEOUT_HTTP,
    PAUSA_ENTRE_REQUESTS, TEXTOS_BLOQUEO, TEXTOS_CAPTCHA,
)

# ===========================================================================
# LOGGING
# ===========================================================================
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
log = logging.getLogger("sri")


def separador(msg: str) -> None:
    log.info("=" * 60)
    log.info(msg)
    log.info("=" * 60)


def esperar(base: float, jitter: float = 0) -> None:
    time.sleep(base + random.uniform(0, jitter))


# ===========================================================================
# ERRORES
# ===========================================================================
class BloqueoError(Exception):
    """El servidor bloqueo o limito el acceso. Hay que parar, no insistir."""


class CaptchaError(Exception):
    """El servicio exige CAPTCHA. No se intenta saltar: se detiene."""


# ===========================================================================
# LIMITADOR CENTRAL DE RITMO
# ===========================================================================
_ultimo = 0.0
_contador = 0


def _limitar_ritmo() -> None:
    global _ultimo, _contador
    intervalo = PAUSA_ENTRE_REQUESTS["base"] + random.uniform(
        0, PAUSA_ENTRE_REQUESTS["jitter"]
    )
    faltante = _ultimo + intervalo - time.monotonic()
    if faltante > 0:
        time.sleep(faltante)
    _ultimo = time.monotonic()
    _contador += 1


def peticiones_realizadas() -> int:
    return _contador


# ===========================================================================
# HTTP
# ===========================================================================
def crear_sesion() -> requests.Session:
    s = requests.Session()
    s.headers.update({"User-Agent": USER_AGENT})
    return s


def _revisar_respuesta(resp: requests.Response, contexto: str) -> None:
    if resp.status_code in (403, 429):
        raise BloqueoError(f"HTTP {resp.status_code} en {contexto}")
    ctype = resp.headers.get("Content-Type", "")
    if any(t in ctype for t in ("text", "json", "xml", "html")):
        texto = resp.text
        if any(t in texto for t in TEXTOS_BLOQUEO):
            raise BloqueoError(f"Pagina de bloqueo en {contexto}")
        bajo = texto[:20000].lower()
        if any(t in bajo for t in TEXTOS_CAPTCHA):
            raise CaptchaError(f"El servicio pide CAPTCHA en {contexto}")


def peticion(
    session: requests.Session,
    method: str,
    url: str,
    max_intentos: int = MAX_REINTENTOS,
    revisar: bool = True,
    **kwargs,
) -> requests.Response:
    """Peticion HTTP con limitador, reintentos y deteccion de bloqueo.

    Bloqueo y CAPTCHA se propagan SIN reintentar.
    """
    kwargs.setdefault("timeout", TIMEOUT_HTTP)
    contexto = f"{method} {url[:90]}"
    for intento in range(1, max_intentos + 1):
        try:
            _limitar_ritmo()
            resp = session.request(method, url, **kwargs)
            if revisar:
                _revisar_respuesta(resp, contexto)
            resp.raise_for_status()
            return resp
        except (BloqueoError, CaptchaError):
            raise
        except Exception as e:
            if intento == max_intentos:
                raise
            espera = 10 * (2 ** (intento - 1))
            log.warning(f"Intento {intento}/{max_intentos} fallo ({e}). "
                        f"Reintentando en {espera}s...")
            time.sleep(espera)
    raise RuntimeError("Reintentos agotados")


# ===========================================================================
# CHECKPOINT
# ===========================================================================
def cargar_checkpoint(path: Path) -> set:
    if path.exists():
        try:
            return set(json.loads(path.read_text(encoding="utf-8")).get("hechos", []))
        except Exception as e:
            log.warning(f"Checkpoint ilegible ({e}); se empieza de cero")
    return set()


def guardar_checkpoint(path: Path, hechos: set) -> None:
    tmp = path.with_suffix(".tmp")
    tmp.write_text(json.dumps({"hechos": sorted(hechos)}, indent=1), encoding="utf-8")
    tmp.replace(path)


# ===========================================================================
# CSV
# ===========================================================================
def leer_csv(path: Path) -> list:
    if not path.exists():
        return []
    with open(path, encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def escribir_csv(path: Path, filas: Iterable[dict], columnas: Optional[list] = None) -> int:
    """Escribir CSV de forma atomica (temporal + reemplazo). Devuelve n filas."""
    filas = list(filas)
    if columnas is None:
        columnas = []
        for fila in filas:
            for k in fila:
                if k not in columnas:
                    columnas.append(k)
    tmp = path.with_suffix(path.suffix + ".tmp")
    # utf-8-sig: Excel abre bien tildes y ñ
    with open(tmp, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=columnas, extrasaction="ignore")
        w.writeheader()
        w.writerows(filas)
    tmp.replace(path)
    return len(filas)


def anexar_csv(path: Path, filas: list, columnas: list) -> None:
    """Agregar filas al final de un CSV (crea cabecera si no existe)."""
    if not filas:
        return
    nuevo = not path.exists()
    with open(path, "a", encoding="utf-8-sig" if nuevo else "utf-8", newline="") as f:
        w = csv.DictWriter(f, fieldnames=columnas, extrasaction="ignore")
        if nuevo:
            w.writeheader()
        w.writerows(filas)
