#!/usr/bin/env python3
###############################################################################
# 01_scrape_resumen_diario.py
# Descargar el Resumen Diario (Excel) de cada Fondo de Inversion VIGENTE
# Superintendencia de Companias, Valores y Seguros del Ecuador
###############################################################################
#
# ESTRATEGIA: Peticiones HTTP directas con requests (sin navegador)
# METODO:     Exportar el Excel nativo del portal (no se parsean tablas HTML)
#
# FLUJO:
#   1. Navegar catastro -> listado (scvs_utils.navegar_al_listado)
#   2. Leer el listado DEL PORTAL y quedarse con los fondos VIGENTE
#      (cada fila trae RUC, estado y su propio link de detalle; no se
#      depende del orden de ningun CSV)
#   Por cada fondo VIGENTE:
#   3. Click en el link de detalle de SU fila -> parametro
#   4. GET pagina de detalle
#   5. Menu "Resumen Diario" (+ CAPTCHA si aparece)
#   6. Boton "Exportar a Excel" (+ CAPTCHA si aparece, y se vuelve a pedir)
#   7. Descargar y validar el .xlsx -> BDD Final/resumen_diario/rd_<RUC>.xlsx
#
# ROBUSTEZ:
#   - Bloqueo de IP: se detiene en seco, sin reintentar (ver scvs_utils)
#   - Checkpoint POR DIA: solo se marcan los fondos descargados OK;
#     los fallidos se reintentan al volver a ejecutar. Al dia siguiente
#     se empieza de cero.
#   - Si varios fondos seguidos fallan en el detalle, se detiene
#     (indica que el listado del portal no cargo bien).
#   - El Excel se escribe primero a un temporal: si falla la descarga,
#     el archivo anterior no se pierde.
#
# USO:
#   python 01_scrape_resumen_diario.py
#
# REQUISITOS:
#   pip install requests beautifulsoup4
###############################################################################

import sys
import csv
from datetime import date
from pathlib import Path

from scvs_config import (
    INFO_URL,
    HEADERS_AJAX,
    OUTPUT_DIR_RD, DEBUG_DIR,
    PAUSA_ENTRE_FONDOS, PAUSA_ENTRE_PASOS, PAUSA_REFRESCO,
    DESCANSO_CADA_N_FONDOS, PAUSA_DESCANSO,
    MAX_FONDOS_POR_SESION,
    LISTADO_FORM,
    MENU_RESUMEN_DIARIO, MENU_FORM,
    PANEL_INFO, INFO_FORM,
    CAPTCHA_FORM, CAPTCHA_BTN_POPUP, CAPTCHA_BTN_CONTENIDO,
    CAPTCHA_PAYLOAD, CAPTCHA_PANEL,
)
from scvs_utils import (
    log, separador, esperar,
    IPBlockedError,
    crear_sesion, request_con_reintentos,
    extraer_viewstate_html, extraer_viewstate_ajax,
    extraer_args_ajax, extraer_update_cdata,
    resolver_altcha, extraer_excel_button_id, extraer_form_action,
    navegar_al_listado, refrescar_listado,
    cargar_checkpoint, guardar_checkpoint,
    esperar_tras_error_listado, requests_realizados,
)

ESTADO_OBJETIVO = "VIGENTE"

# Si tantos fondos seguidos fallan al abrir el detalle, el listado
# probablemente esta roto: mejor parar que recorrer todo en vano.
MAX_SIN_DETALLE_SEGUIDOS = 3


# ===========================================================================
# UTILIDADES LOCALES
# ===========================================================================

def _guardar_debug(nombre: str, contenido: str) -> None:
    """Guardar un archivo de debug (solo se usa cuando algo falla)."""
    try:
        (DEBUG_DIR / nombre).write_text(contenido, encoding="utf-8")
    except Exception:
        pass


def _requiere_captcha(args: dict, xml: str) -> bool:
    return (
        args.get("presentarPopupCaptcha") is True
        or "altcha-widget" in xml
        or "altcha-challenge" in xml
    )


def _resultado(status: str, vs_listado: str, archivo: str = None) -> dict:
    return {"status": status, "archivo": archivo, "vs_listado": vs_listado}


# ===========================================================================
# PASOS DEL FLUJO POR FONDO
# ===========================================================================

def _click_detalle(session, url_listado: str, vs_listado: str, link_id: str):
    """Click en el link de detalle de la fila del fondo.

    Returns:
        (args_ajax, xml, vs_listado_actualizado)
    """
    data = {
        "javax.faces.partial.ajax": "true",
        "javax.faces.source": link_id,
        "javax.faces.partial.execute": "@all",
        "javax.faces.partial.render": "@none",
        link_id: link_id,
        LISTADO_FORM: LISTADO_FORM,
        "javax.faces.ViewState": vs_listado,
    }
    for intento in (1, 2):
        resp = request_con_reintentos(
            session, "POST", url_listado, headers=HEADERS_AJAX, data=data
        )
        xml = resp.text
        args = extraer_args_ajax(xml)
        vs_listado = extraer_viewstate_ajax(xml) or vs_listado
        data["javax.faces.ViewState"] = vs_listado
        if args.get("parametro"):
            return args, xml, vs_listado
        if intento == 1:
            log.warning("No se obtuvo parametro de detalle. Reintentando...")
            esperar(2, 1)
    return args, xml, vs_listado


def _pedir_excel(session, url_post: str, excel_btn_id: str, vs: str):
    """POST al boton 'Exportar a Excel'.

    Returns:
        (args_ajax, xml, vs_actualizado)
    """
    resp = request_con_reintentos(
        session, "POST", url_post,
        headers=HEADERS_AJAX,
        data={
            "javax.faces.partial.ajax": "true",
            "javax.faces.source": excel_btn_id,
            "javax.faces.partial.execute": excel_btn_id,
            "javax.faces.partial.render": f"dlgCaptcha {CAPTCHA_PANEL}",
            excel_btn_id: excel_btn_id,
            INFO_FORM: INFO_FORM,
            "javax.faces.ViewState": vs,
        },
    )
    xml = resp.text
    return extraer_args_ajax(xml), xml, extraer_viewstate_ajax(xml) or vs


def _verificar_captcha_excel(session, url_post: str, vs: str):
    """Resolver ALTCHA y enviarlo desde el dialogo del Excel.

    Returns:
        (ok: bool, vs_actualizado, xml)
    """
    solucion = resolver_altcha(session)
    if solucion is None:
        return False, vs, ""

    resp = request_con_reintentos(
        session, "POST", url_post,
        headers=HEADERS_AJAX,
        data={
            "javax.faces.partial.ajax": "true",
            "javax.faces.source": CAPTCHA_BTN_CONTENIDO,
            "javax.faces.partial.execute": CAPTCHA_FORM,
            "javax.faces.partial.render": f"{PANEL_INFO} frmCaptcha:msgCaptcha",
            CAPTCHA_BTN_CONTENIDO: CAPTCHA_BTN_CONTENIDO,
            CAPTCHA_FORM: CAPTCHA_FORM,
            CAPTCHA_PAYLOAD: solucion,
            "javax.faces.ViewState": vs,
        },
    )
    xml = resp.text
    args = extraer_args_ajax(xml)
    vs = extraer_viewstate_ajax(xml) or vs
    return args.get("captchaCorrecto") is True, vs, xml


def _descargar_excel(session, url: str, destino: Path) -> str:
    """Descargar el Excel y validarlo. Devuelve status ('ok' o motivo)."""
    resp = request_con_reintentos(session, "GET", url)
    contenido = resp.content

    # Un .xlsx es un ZIP: siempre empieza por 'PK'
    if not contenido.startswith(b"PK"):
        _guardar_debug(f"rd_descarga_invalida_{destino.stem}.html",
                       resp.text[:200_000])
        return "excel_invalido"

    temporal = destino.with_suffix(".xlsx.tmp")
    temporal.write_bytes(contenido)
    temporal.replace(destino)  # reemplazo atomico: no deja archivos a medias
    return "ok"


# ===========================================================================
# SCRAPE DE UN FONDO
# ===========================================================================

def scrape_rd_fondo(session, url_listado: str, vs_listado: str, fondo: dict) -> dict:
    """Descargar el Excel de Resumen Diario de un fondo.

    Returns:
        dict con: status ('ok' u otro motivo), archivo, vs_listado
    """
    ruc = fondo["ruc"]

    # --- Click detalle (link propio de la fila de este fondo) ---
    args_det, xml_det, vs_listado = _click_detalle(
        session, url_listado, vs_listado, fondo["link_id"]
    )
    if not args_det.get("parametro"):
        _guardar_debug(f"rd_sin_detalle_{ruc}.xml", xml_det)
        return _resultado("sin_detalle", vs_listado)

    # --- GET pagina de detalle ---
    url_detalle = f"{INFO_URL}?p={args_det['parametro']}"
    origen = args_det.get("origen", args_det.get("parametro2", ""))
    if origen:
        url_detalle += f"&o={origen}"

    html_detalle = request_con_reintentos(session, "GET", url_detalle).text
    vs_det = extraer_viewstate_html(html_detalle)
    url_post = extraer_form_action(html_detalle, MENU_FORM)
    esperar(PAUSA_ENTRE_PASOS["base"], PAUSA_ENTRE_PASOS["jitter"])

    # --- Menu "Resumen Diario" ---
    log.info("Abriendo Resumen Diario...")
    xml_rd = request_con_reintentos(
        session, "POST", url_post,
        headers=HEADERS_AJAX,
        data={
            "javax.faces.partial.ajax": "true",
            "javax.faces.source": MENU_RESUMEN_DIARIO,
            "javax.faces.partial.execute": "@all",
            "javax.faces.partial.render": f"{PANEL_INFO} {CAPTCHA_PANEL}",
            MENU_RESUMEN_DIARIO: MENU_RESUMEN_DIARIO,
            MENU_FORM: MENU_FORM,
            "javax.faces.ViewState": vs_det,
        },
    ).text
    vs_rd = extraer_viewstate_ajax(xml_rd) or vs_det

    if _requiere_captcha(extraer_args_ajax(xml_rd), xml_rd):
        log.info("CAPTCHA en menu - resolviendo ALTCHA...")
        solucion = resolver_altcha(session)
        if solucion is None:
            return _resultado("captcha_fallido", vs_listado)
        xml_rd = request_con_reintentos(
            session, "POST", url_post,
            headers=HEADERS_AJAX,
            data={
                "javax.faces.partial.ajax": "true",
                "javax.faces.source": CAPTCHA_BTN_POPUP,
                "javax.faces.partial.execute": "@all",
                "javax.faces.partial.render": f"{PANEL_INFO} {CAPTCHA_PANEL}",
                CAPTCHA_BTN_POPUP: CAPTCHA_BTN_POPUP,
                CAPTCHA_FORM: CAPTCHA_FORM,
                CAPTCHA_PAYLOAD: solucion,
                "javax.faces.ViewState": vs_rd,
            },
        ).text
        vs_rd = extraer_viewstate_ajax(xml_rd) or vs_rd

    html_panel = extraer_update_cdata(xml_rd, PANEL_INFO)
    if not html_panel or len(html_panel) < 100:
        _guardar_debug(f"rd_panel_vacio_{ruc}.xml", xml_rd)
        return _resultado("panel_vacio", vs_listado)

    excel_btn_id = extraer_excel_button_id(html_panel)
    if not excel_btn_id:
        _guardar_debug(f"rd_sin_boton_excel_{ruc}.html", html_panel)
        return _resultado("sin_boton_excel", vs_listado)
    esperar(PAUSA_ENTRE_PASOS["base"], PAUSA_ENTRE_PASOS["jitter"])

    # --- Boton "Exportar a Excel" ---
    log.info("Pidiendo Excel...")
    args_xl, xml_xl, vs_xl = _pedir_excel(session, url_post, excel_btn_id, vs_rd)

    if not args_xl.get("rutaArchivoExcel") and _requiere_captcha(args_xl, xml_xl):
        log.info("CAPTCHA en Excel - resolviendo ALTCHA...")
        ok, vs_xl, xml_cap = _verificar_captcha_excel(session, url_post, vs_xl)
        if not ok:
            _guardar_debug(f"rd_captcha_excel_{ruc}.xml", xml_cap)
            return _resultado("captcha_fallido", vs_listado)
        # Tras el CAPTCHA el portal NO devuelve el Excel: hay que pedirlo de nuevo
        esperar(PAUSA_ENTRE_PASOS["base"], PAUSA_ENTRE_PASOS["jitter"])
        args_xl, xml_xl, vs_xl = _pedir_excel(session, url_post, excel_btn_id, vs_xl)

    ruta_excel = args_xl.get("rutaArchivoExcel", "")
    if not ruta_excel:
        _guardar_debug(f"rd_sin_url_excel_{ruc}.xml", xml_xl)
        return _resultado("sin_url_excel", vs_listado)

    # --- Descarga ---
    destino = OUTPUT_DIR_RD / f"rd_{ruc}.xlsx"
    status = _descargar_excel(session, ruta_excel, destino)
    if status != "ok":
        return _resultado(status, vs_listado)

    log.info(f"Descargado: {destino.name} ({destino.stat().st_size / 1024:.1f} KB)")
    return _resultado("ok", vs_listado, str(destino))


# ===========================================================================
# FUNCION PRINCIPAL
# ===========================================================================

def scrape_resumen_diario() -> list:
    """Descargar el Excel de Resumen Diario de todos los fondos VIGENTE."""

    separador("RESUMEN DIARIO (Excel) - Fondos de Inversion VIGENTES - SCVS")

    hoy = date.today().isoformat()
    checkpoint_file = OUTPUT_DIR_RD / f".checkpoint_rd_{hoy}.json"
    completados = cargar_checkpoint(checkpoint_file)

    session = crear_sesion()

    # --- Listado y filtro VIGENTE (desde el portal) ---
    nav = navegar_al_listado(session)
    url_listado = nav["url_listado"]
    vs_listado = nav["vs"]
    total_fondos = nav["total_fondos"]

    vigentes = [f for f in nav["fondos"] if f.get("estado") == ESTADO_OBJETIVO]

    # Guardar catálogo de fondos vigentes para el reporte visual
    catalogo_path = OUTPUT_DIR_RD / "fondos_vigentes.csv"
    if vigentes:
        campos_csv = [k for k in vigentes[0].keys() if k != "link_id"]
        with open(catalogo_path, "w", newline="", encoding="utf-8") as f:
            writer = csv.DictWriter(f, fieldnames=campos_csv, extrasaction="ignore")
            writer.writeheader()
            for fondo_v in vigentes:
                writer.writerow({k: fondo_v.get(k, "") for k in campos_csv})
        log.info(f"Catalogo guardado: {catalogo_path.name} ({len(vigentes)} fondos)")

    pendientes = [f for f in vigentes if f["ruc"] not in completados]
    ya_hechos = len(vigentes) - len(pendientes)
    if MAX_FONDOS_POR_SESION is not None:
        pendientes = pendientes[:MAX_FONDOS_POR_SESION]

    separador("DESCARGA POR FONDO")
    log.info(
        f"VIGENTES: {len(vigentes)} | ya descargados hoy: {ya_hechos} | "
        f"a procesar ahora: {len(pendientes)}"
    )
    if not vigentes:
        log.error("No se encontraron fondos VIGENTE en el listado. Revisar el portal.")
        return []

    descargados = []
    fallidos = []          # (ruc, nombre, motivo)
    ip_bloqueada = False
    sin_detalle_seguidos = 0

    for n, fondo in enumerate(pendientes, start=1):
        ruc, nombre = fondo["ruc"], fondo.get("nombre", "")

        # Refrescar el listado antes de cada fondo (salvo el primero) y
        # volver a ubicar el fondo por su RUC
        if n > 1:
            # Descanso largo periodico
            if (n - 1) % DESCANSO_CADA_N_FONDOS == 0:
                log.info(f"Descanso tras {n - 1} fondos...")
                esperar(PAUSA_DESCANSO["base"], PAUSA_DESCANSO["jitter"])

            try:
                vs_listado, filas = refrescar_listado(
                    session, url_listado, total_fondos, devolver_filas=True
                )
            except IPBlockedError:
                ip_bloqueada = True
                log.error("IP BLOQUEADA al refrescar el listado. Se detiene la sesion.")
                break
            except Exception as e:
                # Senal de saturacion: frenar ANTES de volver a navegar
                log.warning(f"Error refrescando listado: {e}")
                esperar_tras_error_listado()
                try:
                    nav = navegar_al_listado(session)
                except IPBlockedError:
                    ip_bloqueada = True
                    log.error("IP BLOQUEADA al re-navegar. Se detiene la sesion.")
                    break
                except Exception as e2:
                    log.error(
                        f"El portal sigue sin responder bien ({e2}). "
                        "Se detiene la sesion; vuelve a ejecutar mas tarde."
                    )
                    break
                url_listado, vs_listado = nav["url_listado"], nav["vs"]
                filas = nav["fondos"]

            fila_actual = next((f for f in filas if f["ruc"] == ruc), None)
            if fila_actual is None:
                # El listado esta completo (se valida), asi que el fondo
                # realmente salio del portal
                log.warning(f"RUC {ruc} ya no aparece en el listado. Se omite.")
                fallidos.append((ruc, nombre, "no_en_listado"))
                esperar(PAUSA_ENTRE_FONDOS["base"], PAUSA_ENTRE_FONDOS["jitter"])
                continue
            fondo = fila_actual
            esperar(PAUSA_REFRESCO["base"], PAUSA_REFRESCO["jitter"])

        print()
        separador(f"FONDO {n}/{len(pendientes)} | RUC {ruc}")
        log.info(nombre)

        try:
            res = scrape_rd_fondo(session, url_listado, vs_listado, fondo)
        except IPBlockedError:
            ip_bloqueada = True
            log.error("IP BLOQUEADA. Se detiene la sesion.")
            break
        except Exception as e:
            log.error(f"Error inesperado: {e}")
            fallidos.append((ruc, nombre, f"error: {str(e)[:120]}"))
            esperar(PAUSA_ENTRE_FONDOS["base"], PAUSA_ENTRE_FONDOS["jitter"])
            continue

        vs_listado = res["vs_listado"] or vs_listado

        if res["status"] == "ok":
            descargados.append(res["archivo"])
            completados.append(ruc)
            guardar_checkpoint(checkpoint_file, completados)
            sin_detalle_seguidos = 0
        else:
            log.warning(f"=> Sin Excel: {res['status']}")
            fallidos.append((ruc, nombre, res["status"]))
            if res["status"] == "sin_detalle":
                sin_detalle_seguidos += 1
                if sin_detalle_seguidos >= MAX_SIN_DETALLE_SEGUIDOS:
                    log.error(
                        f"{sin_detalle_seguidos} fondos seguidos sin detalle: "
                        "el listado del portal no esta respondiendo bien. Deteniendo."
                    )
                    break
            else:
                sin_detalle_seguidos = 0

        esperar(PAUSA_ENTRE_FONDOS["base"], PAUSA_ENTRE_FONDOS["jitter"])

    # --- Resumen ---
    separador("RESUMEN")
    hechos_hoy = sum(1 for f in vigentes if f["ruc"] in completados)
    log.info(
        f"Descargados en esta sesion: {len(descargados)} "
        f"({requests_realizados()} peticiones HTTP)"
    )
    log.info(f"Progreso de hoy: {hechos_hoy}/{len(vigentes)} fondos VIGENTES")

    if fallidos:
        log.warning(f"Fondos sin Excel ({len(fallidos)}) - se reintentaran al volver a ejecutar:")
        for ruc, nombre, motivo in fallidos:
            log.warning(f"  - {ruc} | {motivo} | {nombre[:60]}")

    if ip_bloqueada:
        log.warning("SESION INTERRUMPIDA POR BLOQUEO DE IP. Espera 1-2 horas y vuelve a ejecutar.")
    elif hechos_hoy < len(vigentes):
        log.info(f"Faltan {len(vigentes) - hechos_hoy}. Ejecuta de nuevo para continuar.")
    else:
        log.info("Todos los fondos VIGENTES descargados hoy.")

    return descargados


# ===========================================================================
# EJECUTAR
# ===========================================================================

if __name__ == "__main__":
    try:
        scrape_resumen_diario()
    except IPBlockedError as e:
        log.error(str(e))
        sys.exit(1)
    except KeyboardInterrupt:
        log.info("Interrumpido por el usuario")
        sys.exit(0)
    except Exception as e:
        log.error(f"Error fatal: {e}", exc_info=True)
        sys.exit(1)
