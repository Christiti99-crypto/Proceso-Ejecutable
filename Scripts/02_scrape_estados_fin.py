#!/usr/bin/env python3
###############################################################################
# 02_scrape_estados_fin.py
# Descargar Estados Financieros de cada Fondo de Inversion
# Superintendencia de Companias del Ecuador
###############################################################################
#
# ESTRATEGIA: Peticiones HTTP directas con requests (sin headless Chrome)
#
# DATOS OBJETIVO (4 tablas financieras por fondo/fecha):
#   - Estado de Situacion (Balance General)
#   - Estado de Resultados
#   - Cuentas de Orden (fuera de balance)
#   - Estado de Flujo de Efectivo
#
# Cada tabla tiene tipicamente 3 columnas: Cuenta (codigo), Nombre, Valor
# Las columnas se descubren dinamicamente del <thead>.
#
# FLUJO POR FONDO:
#   1-5.  Navegar catastro -> listado (modulo scvs_utils)
#   6.    Click detalle del fondo -> obtener parametro
#   7.    GET pagina de detalle
#   8.    POST menu "Estados Financieros" + CAPTCHA
#   9.    Parsear tabla de fechas (tblEstadosFinancierosEntregados)
#  10.    Para cada fecha: click commandLink -> extraer 4 tablas
#  11.    Guardar CSV por fondo + consolidar
#
# USO:
#   python scvs_scrape_estados_fin.py
#
# REQUISITOS:
#   pip install requests beautifulsoup4
###############################################################################


import csv
import sys
import logging
from pathlib import Path
from datetime import datetime

from bs4 import BeautifulSoup

from scvs_config import (
    BASE_URL, INFO_URL,
    HEADERS_AJAX,
    OUTPUT_DIR_EEFF, DEBUG_DIR,
    PAUSA_ENTRE_FONDOS, PAUSA_ENTRE_PASOS, PAUSA_REFRESCO, PAUSA_ENTRE_FECHAS,
    MAX_FONDOS_POR_SESION, MAX_FECHAS_POR_FONDO,
    LISTADO_FORM, LISTADO_TABLE, DETALLE_SUFFIX,
    MENU_ESTADOS_FIN, MENU_FORM,
    PANEL_INFO, PANEL_EEFF, INFO_FORM,
    CAPTCHA_FORM, CAPTCHA_BTN_POPUP,
    CAPTCHA_PAYLOAD, CAPTCHA_PANEL,
    TABLAS_EEFF, TABLE_FECHAS_EEFF, CLICK_FECHA_SUFFIX,
)
from scvs_utils import (
    log, separador, esperar,
    IPBlockedError, verificar_bloqueo,
    crear_sesion, request_con_reintentos,
    extraer_viewstate_html, extraer_viewstate_ajax,
    extraer_args_ajax, extraer_update_cdata, extraer_total_filas,
    resolver_altcha, extraer_form_action,
    navegar_al_listado, refrescar_listado,
    cargar_checkpoint, guardar_checkpoint,
    parsear_datatable, parsear_tabla_fechas,
)

import re


# ===========================================================================
# PAGINAR TABLA DE FECHAS EEFF
# ===========================================================================

def paginar_tabla_fechas(
    session,
    vs: str,
    total_fechas: int,
) -> tuple:
    """Paginar la tabla de fechas EEFF para obtener todas las filas.

    Returns:
        (fechas_list, nuevo_vs)
    """
    log.info(f"Paginando tabla de fechas ({total_fechas} filas)...")

    resp_pag = request_con_reintentos(
        session, "POST", INFO_URL,
        headers=HEADERS_AJAX,
        data={
            "javax.faces.partial.ajax": "true",
            "javax.faces.source": TABLE_FECHAS_EEFF,
            "javax.faces.partial.execute": TABLE_FECHAS_EEFF,
            "javax.faces.partial.render": TABLE_FECHAS_EEFF,
            f"{TABLE_FECHAS_EEFF}_pagination": "true",
            f"{TABLE_FECHAS_EEFF}_first": "0",
            f"{TABLE_FECHAS_EEFF}_rows": str(total_fechas),
            f"{TABLE_FECHAS_EEFF}_encodeFeature": "true",
            INFO_FORM: INFO_FORM,
            "javax.faces.ViewState": vs,
        },
    )
    xml_pag = resp_pag.text
    vs_new = extraer_viewstate_ajax(xml_pag) or vs

    # Intentar extraer CDATA con ID exacto
    cdata_fechas = extraer_update_cdata(xml_pag, TABLE_FECHAS_EEFF)

    # Fallback: buscar cualquier CDATA con datos de tabla
    if not cdata_fechas:
        log.info("  CDATA con id exacto no encontrado, buscando alternativo...")
        all_cdata = re.findall(r'<!\[CDATA\[([\s\S]*?)\]\]>', xml_pag)
        for cd in all_cdata:
            if "ui-datatable-data" in cd and len(cd) > 100:
                cdata_fechas = cd
                log.info(f"  Encontrado CDATA alternativo ({len(cd)} chars)")
                break

    if cdata_fechas:
        fechas = parsear_tabla_fechas(cdata_fechas)
        return fechas, vs_new
    else:
        log.info("No se pudo extraer CDATA de paginacion de fechas")
        return [], vs_new


# ===========================================================================
# PARSEAR TABLAS FINANCIERAS DESDE PANEL HTML
# ===========================================================================

def parsear_tablas_eeff(html_panel: str) -> dict:
    """Parsear las 4 tablas financieras de un panel HTML.

    Returns:
        dict con key = tipo_eeff, value = lista de dicts (filas)
    """
    soup = BeautifulSoup(f"<div>{html_panel}</div>", "html.parser")

    resultado = {}
    for tipo_name, tid in TABLAS_EEFF.items():
        # Buscar div/table con el ID exacto
        div_dt = soup.find(id=tid)

        if not div_dt:
            log.info(f"  Tabla {tipo_name}: no encontrada (id={tid})")
            continue

        # Parsear el HTML del div como datatable
        tabla_html = str(div_dt)
        filas = parsear_datatable(tabla_html)

        if filas:
            resultado[tipo_name] = filas
            log.info(f"  Tabla {tipo_name}: {len(filas)} filas")

    return resultado


# ===========================================================================
# SCRAPE EEFF DE UN FONDO
# ===========================================================================

def scrape_eeff_fondo(
    session,
    url_listado: str,
    vs_listado: str,
    idx_fila: int,
    nombre_fondo: str = "",
    ruc_fondo: str = "",
) -> dict:
    """Scrape Estados Financieros de un fondo individual.

    Returns:
        dict con keys: datos (list of dicts), vs_listado, status
    """
    log.info(f"--- EEFF fondo #{idx_fila}: {nombre_fondo} ---")

    # -------------------------------------------------------------------
    # 6. Click detalle del fondo
    # -------------------------------------------------------------------
    source_id = f"{LISTADO_TABLE}:{idx_fila}:{DETALLE_SUFFIX}"
    log.info(f"Click detalle: {source_id}")

    resp_det = request_con_reintentos(
        session, "POST", url_listado,
        headers=HEADERS_AJAX,
        data={
            "javax.faces.partial.ajax": "true",
            "javax.faces.source": source_id,
            "javax.faces.partial.execute": "@all",
            "javax.faces.partial.render": "@none",
            source_id: source_id,
            LISTADO_FORM: LISTADO_FORM,
            "javax.faces.ViewState": vs_listado,
        },
    )
    xml_det = resp_det.text
    args_det = extraer_args_ajax(xml_det)
    vs_new = extraer_viewstate_ajax(xml_det)
    if vs_new:
        vs_listado = vs_new

    if not args_det.get("parametro"):
        log.warning(
            f"No se obtuvo parametro para fondo #{idx_fila} ({nombre_fondo}). "
            "Posiblemente fondo cancelado/liquidado."
        )
        debug_file = DEBUG_DIR / f"debug_click_sin_param_f{idx_fila}.xml"
        if not debug_file.exists():
            debug_file.write_text(xml_det, encoding="utf-8")
        return {"datos": [], "vs_listado": vs_listado, "status": "sin_detalle"}

    # -------------------------------------------------------------------
    # 7. GET pagina de detalle
    # -------------------------------------------------------------------
    param_det = args_det["parametro"]
    origen = args_det.get("origen", args_det.get("parametro2", ""))
    url_detalle = f"{INFO_URL}?p={param_det}"
    if origen:
        url_detalle += f"&o={origen}"

    log.info(f"GET detalle: {url_detalle[:100]}...")
    resp_info = request_con_reintentos(session, "GET", url_detalle)
    html_detalle = resp_info.text

    verificar_bloqueo(html_detalle, f"GET detalle fondo #{idx_fila}")
    vs_det = extraer_viewstate_html(html_detalle)

    # Extraer action URL del form frmMenu
    url_post = extraer_form_action(html_detalle, "frmMenu")

    esperar(PAUSA_ENTRE_PASOS["base"], PAUSA_ENTRE_PASOS["jitter"])

    # -------------------------------------------------------------------
    # 8. POST AJAX menu "Estados Financieros"
    # -------------------------------------------------------------------
    log.info("POST menu Estados Financieros...")
    resp_eeff = request_con_reintentos(
        session, "POST", url_post,
        headers=HEADERS_AJAX,
        data={
            "javax.faces.partial.ajax": "true",
            "javax.faces.source": MENU_ESTADOS_FIN,
            "javax.faces.partial.execute": "@all",
            "javax.faces.partial.render": f"{PANEL_INFO} {CAPTCHA_PANEL}",
            MENU_ESTADOS_FIN: MENU_ESTADOS_FIN,
            MENU_FORM: MENU_FORM,
            "javax.faces.ViewState": vs_det,
        },
    )
    xml_eeff = resp_eeff.text
    verificar_bloqueo(xml_eeff, f"POST menu EEFF fondo #{idx_fila}")

    args_eeff = extraer_args_ajax(xml_eeff)
    vs_eeff = extraer_viewstate_ajax(xml_eeff) or vs_det

    # -------------------------------------------------------------------
    # 9. CAPTCHA del menu si necesario
    # -------------------------------------------------------------------
    captcha_requerido = (
        args_eeff.get("presentarPopupCaptcha") is True
        or "altcha-widget" in xml_eeff
        or "altcha-challenge" in xml_eeff
    )

    if captcha_requerido:
        log.info("CAPTCHA requerido para menu EEFF - resolviendo ALTCHA...")
        altcha_sol = resolver_altcha(session)
        if altcha_sol is None:
            log.error("No se pudo resolver ALTCHA para menu EEFF")
            return {"datos": [], "vs_listado": vs_listado, "status": "error"}

        resp_cap = request_con_reintentos(
            session, "POST", url_post,
            headers=HEADERS_AJAX,
            data={
                "javax.faces.partial.ajax": "true",
                "javax.faces.source": CAPTCHA_BTN_POPUP,
                "javax.faces.partial.execute": "@all",
                "javax.faces.partial.render": f"{PANEL_INFO} {CAPTCHA_PANEL}",
                CAPTCHA_BTN_POPUP: CAPTCHA_BTN_POPUP,
                CAPTCHA_FORM: CAPTCHA_FORM,
                CAPTCHA_PAYLOAD: altcha_sol,
                "javax.faces.ViewState": vs_eeff,
            },
        )
        xml_cap = resp_cap.text
        vs_eeff = extraer_viewstate_ajax(xml_cap) or vs_eeff
        xml_eeff = xml_cap
        log.info("CAPTCHA menu EEFF OK")

    # -------------------------------------------------------------------
    # 10. Extraer tabla de fechas EEFF
    # -------------------------------------------------------------------
    html_panel = extraer_update_cdata(xml_eeff, PANEL_INFO)

    if not html_panel or TABLE_FECHAS_EEFF not in html_panel:
        log.warning(f"Tabla de fechas EEFF no encontrada para fondo #{idx_fila}")
        return {"datos": [], "vs_listado": vs_listado, "status": "sin_datos"}

    # Obtener total de fechas
    total_fechas = extraer_total_filas(html_panel)
    log.info(f"Total fechas EEFF: {total_fechas}")

    # Debug: guardar panel inicial del primer fondo
    if idx_fila == 0:
        debug_panel = DEBUG_DIR / "debug_eeff_panel_inicial.html"
        debug_panel.write_text(html_panel, encoding="utf-8")

    # Parsear fechas del panel inicial
    dt_fechas = parsear_tabla_fechas(html_panel)
    log.info(f"Fechas parseadas del panel inicial: {len(dt_fechas)}")

    # Si hay mas fechas que las visibles, paginar
    if (
        total_fechas is not None
        and total_fechas > len(dt_fechas)
        and len(dt_fechas) < total_fechas
    ):
        try:
            fechas_pag, vs_eeff = paginar_tabla_fechas(
                session, vs_eeff, total_fechas
            )
            if len(fechas_pag) > len(dt_fechas):
                dt_fechas = fechas_pag
                log.info(f"Fechas paginadas OK: {len(dt_fechas)} filas")
            else:
                log.info(
                    f"Paginacion no mejoro ({len(fechas_pag)} vs {len(dt_fechas)}), "
                    "usando panel inicial"
                )
        except IPBlockedError:
            raise
        except Exception as e:
            log.warning(f"Error paginando fechas: {e}")

    # Aplicar limite de fechas por fondo
    if MAX_FECHAS_POR_FONDO is not None and len(dt_fechas) > MAX_FECHAS_POR_FONDO:
        log.info(
            f"Limitando a {MAX_FECHAS_POR_FONDO} fechas "
            f"(de {len(dt_fechas)} disponibles)"
        )
        dt_fechas = dt_fechas[:MAX_FECHAS_POR_FONDO]

    log.info(f"Fechas a procesar: {len(dt_fechas)}")

    if not dt_fechas:
        return {"datos": [], "vs_listado": vs_listado, "status": "sin_datos"}

    # -------------------------------------------------------------------
    # 11. Para cada fecha: click commandLink y extraer 4 tablas
    # -------------------------------------------------------------------
    all_eeff = []

    for f_idx, fecha_row in enumerate(dt_fechas):
        fecha = fecha_row.get("fecha_corte", "")
        periodicidad = fecha_row.get("periodicidad", "")
        ri = fecha_row.get("data_ri", str(f_idx))

        log.info(
            f"  Click fecha {f_idx + 1}/{len(dt_fechas)}: "
            f"{fecha} ({periodicidad}) ri={ri}"
        )

        source_click = f"{TABLE_FECHAS_EEFF}:{ri}:{CLICK_FECHA_SUFFIX}"
        update_click = (
            f"{PANEL_EEFF} dlgCaptcha {CAPTCHA_PANEL}"
        )

        try:
            resp_fecha = request_con_reintentos(
                session, "POST", INFO_URL,
                headers=HEADERS_AJAX,
                data={
                    "javax.faces.partial.ajax": "true",
                    "javax.faces.source": source_click,
                    "javax.faces.partial.execute": source_click,
                    "javax.faces.partial.render": update_click,
                    source_click: source_click,
                    INFO_FORM: INFO_FORM,
                    "javax.faces.ViewState": vs_eeff,
                },
            )
        except IPBlockedError:
            log.error(f"  IP BLOQUEADA en click fecha {fecha}")
            return {
                "datos": all_eeff,
                "vs_listado": vs_listado,
                "status": "ip_bloqueada",
            }
        except Exception as e:
            log.warning(f"  Error click fecha {fecha}: {e}")
            continue

        xml_fecha = resp_fecha.text

        # Detectar bloqueo IP
        if "Acceso Temporalmente" in xml_fecha:
            log.error(f"  IP BLOQUEADA en click fecha {fecha}")
            return {
                "datos": all_eeff,
                "vs_listado": vs_listado,
                "status": "ip_bloqueada",
            }

        args_fecha = extraer_args_ajax(xml_fecha)
        vs_fecha = extraer_viewstate_ajax(xml_fecha) or vs_eeff

        # CAPTCHA por click en fecha
        captcha_fecha = (
            args_fecha.get("presentarPopupCaptcha") is True
            or "altcha-widget" in xml_fecha
            or "altcha-challenge" in xml_fecha
        )

        if captcha_fecha:
            log.info(f"  CAPTCHA para fecha {fecha} - resolviendo...")
            altcha_sol2 = resolver_altcha(session)
            if altcha_sol2:
                resp_cap2 = request_con_reintentos(
                    session, "POST", INFO_URL,
                    headers=HEADERS_AJAX,
                    data={
                        "javax.faces.partial.ajax": "true",
                        "javax.faces.source": CAPTCHA_BTN_POPUP,
                        "javax.faces.partial.execute": "@all",
                        "javax.faces.partial.render": (
                            f"{PANEL_EEFF} {CAPTCHA_PANEL}"
                        ),
                        CAPTCHA_BTN_POPUP: CAPTCHA_BTN_POPUP,
                        CAPTCHA_FORM: CAPTCHA_FORM,
                        CAPTCHA_PAYLOAD: altcha_sol2,
                        "javax.faces.ViewState": vs_fecha,
                    },
                )
                xml_fecha = resp_cap2.text
                vs_fecha = extraer_viewstate_ajax(xml_fecha) or vs_fecha
                log.info("  CAPTCHA fecha OK")

        vs_eeff = vs_fecha  # Actualizar para proximo click

        # Extraer panel con las 4 tablas EEFF
        html_ef = extraer_update_cdata(xml_fecha, PANEL_EEFF)

        if not html_ef or len(html_ef) < 50:
            log.warning(f"  Panel financiero vacio para fecha {fecha}")
            if idx_fila <= 1:
                debug_f = DEBUG_DIR / f"debug_eeff_fecha_xml_f{idx_fila}_d{f_idx}.xml"
                debug_f.write_text(xml_fecha, encoding="utf-8")
            continue

        # Debug: primer fondo, primera fecha
        if idx_fila == 0 and f_idx == 0:
            debug_ef = DEBUG_DIR / "debug_eeff_panel_financiero.html"
            debug_ef.write_text(html_ef, encoding="utf-8")

        # Parsear cada tabla financiera
        tablas = parsear_tablas_eeff(html_ef)
        tablas_encontradas = len(tablas)

        for tipo_name, filas in tablas.items():
            for fila in filas:
                fila["tipo_eeff"] = tipo_name
                fila["fecha_corte"] = fecha
                fila["periodicidad"] = periodicidad
                fila["expediente"] = ruc_fondo
                fila["denominacion"] = nombre_fondo
                all_eeff.append(fila)

        log.info(
            f"  Fecha {fecha}: {tablas_encontradas}/{len(TABLAS_EEFF)} "
            "tablas encontradas"
        )
        esperar(PAUSA_ENTRE_FECHAS["base"], PAUSA_ENTRE_FECHAS["jitter"])

    status = "ok" if all_eeff else "sin_datos"
    return {"datos": all_eeff, "vs_listado": vs_listado, "status": status}


# ===========================================================================
# GUARDAR CSV POR FONDO
# ===========================================================================

def guardar_csv_fondo(datos: list, ruc: str) -> Path:
    """Guardar datos EEFF de un fondo a CSV."""
    if not datos:
        return None

    archivo = OUTPUT_DIR_EEFF / f"eeff_{ruc.replace('.', '_')}.csv"

    # Obtener todas las claves unicas
    all_keys = []
    for d in datos:
        for k in d.keys():
            if k not in all_keys:
                all_keys.append(k)

    with open(archivo, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=all_keys)
        writer.writeheader()
        writer.writerows(datos)

    return archivo


# ===========================================================================
# FUNCION PRINCIPAL
# ===========================================================================

def scrape_estados_financieros():
    """Funcion principal: scrape EEFF de todos los fondos."""

    separador("DESCARGA ESTADOS FINANCIEROS - Fondos de Inversion SCVS")
    log.info("Metodo: HTTP directo con requests (sin headless Chrome)")

    # Checkpoint
    checkpoint_file = OUTPUT_DIR_EEFF / ".checkpoint_eeff.json"
    fondos_completados = cargar_checkpoint(checkpoint_file)

    # Crear sesion HTTP
    session = crear_sesion()

    # FASE 1: Navegar al listado
    nav = navegar_al_listado(session)
    fondos = nav["fondos"]
    url_listado = nav["url_listado"]
    total_fondos = nav["total_fondos"]

    # FASE 2: Scrape EEFF por fondo
    separador("FASE 2: Scrape Estados Financieros por fondo")

    # Determinar fondos pendientes (todos, no solo VIGENTE)
    fondos_pendientes = sum(
        1 for f in fondos if f["ruc"] not in fondos_completados
    )
    fondos_a_procesar = fondos_pendientes
    if MAX_FONDOS_POR_SESION is not None:
        fondos_a_procesar = min(fondos_pendientes, MAX_FONDOS_POR_SESION)
    log.info(
        f"Fondos pendientes: {fondos_pendientes}, "
        f"a procesar esta sesion: {fondos_a_procesar}"
    )

    vs_listado = nav["vs"]
    archivos_guardados = []
    errores = []
    fondos_procesados = 0
    ip_bloqueada = False
    fondos_sin_refrescar = 0
    total_filas_eeff = 0
    sin_detalle_seguidos = 0
    MAX_SIN_DETALLE_SEGUIDOS = 3

    for i in range(total_fondos):
        if fondos_procesados >= fondos_a_procesar:
            log.info(f"Limite alcanzado ({fondos_a_procesar}). Deteniendo.")
            break

        nombre = fondos[i].get("nombre", "")
        ruc = fondos[i].get("ruc", "")

        if ruc in fondos_completados:
            continue

        # Re-navegar para refrescar ViewState
        if fondos_sin_refrescar > 0:
            try:
                vs_listado = refrescar_listado(session, url_listado, total_fondos)
                fondos_sin_refrescar = 0
            except IPBlockedError:
                log.error("IP BLOQUEADA durante refresco. Deteniendo.")
                ip_bloqueada = True
                break
            except Exception as e:
                log.warning(f"Error refrescando listado: {e}")
                try:
                    nav = navegar_al_listado(session)
                    url_listado = nav["url_listado"]
                    vs_listado = nav["vs"]
                    fondos_sin_refrescar = 0
                except IPBlockedError:
                    ip_bloqueada = True
                    break
                except Exception as e2:
                    log.error(f"Re-navegacion fallida: {e2}")
                    break
            esperar(PAUSA_REFRESCO["base"], PAUSA_REFRESCO["jitter"])

        # Procesar fondo
        print()
        separador(f"FONDO {fondos_procesados + 1}/{fondos_a_procesar} | RUC: {ruc}")
        log.info(f"Nombre: {nombre}")

        try:
            resultado = scrape_eeff_fondo(
                session=session,
                url_listado=url_listado,
                vs_listado=vs_listado,
                idx_fila=i,  # PrimeFaces indice 0-based
                nombre_fondo=nombre,
                ruc_fondo=ruc,
            )

            fondos_sin_refrescar += 1

            if resultado["status"] == "ip_bloqueada":
                log.error(f"IP BLOQUEADA en fondo #{i}. NO se marca como completado.")
                ip_bloqueada = True

                # Guardar datos parciales si los hay
                if resultado["datos"]:
                    archivo_parcial = OUTPUT_DIR_EEFF / f"eeff_PARCIAL_{ruc}.csv"
                    guardar_csv_fondo(resultado["datos"], f"PARCIAL_{ruc}")
                    log.warning(f"Datos PARCIALES guardados: {archivo_parcial.name}")
            else:
                fondos_procesados += 1

                if resultado["datos"]:
                    archivo = guardar_csv_fondo(resultado["datos"], ruc)
                    n_filas = len(resultado["datos"])
                    total_filas_eeff += n_filas
                    archivos_guardados.append(str(archivo))
                    log.info(f"=> EEFF: OK | {n_filas} filas | {archivo.name}")
                else:
                    log.info(
                        f"=> EEFF: {resultado['status']} | Sin datos financieros"
                    )

                if resultado["vs_listado"]:
                    vs_listado = resultado["vs_listado"]

                if resultado["status"] == "sin_detalle":
                    # No marcar como completado: puede ser fallo del listado,
                    # no del fondo. Se reintentara en la proxima ejecucion.
                    sin_detalle_seguidos += 1
                    errores.append(f"{ruc}: sin_detalle (no se obtuvo parametro)")
                    if sin_detalle_seguidos >= MAX_SIN_DETALLE_SEGUIDOS:
                        log.error(
                            f"{sin_detalle_seguidos} fondos seguidos sin detalle. "
                            "El listado probablemente no cargo bien. Deteniendo."
                        )
                        break
                else:
                    sin_detalle_seguidos = 0
                    # Marcar como completado
                    fondos_completados.append(ruc)
                    guardar_checkpoint(checkpoint_file, fondos_completados)

        except IPBlockedError:
            log.error("IP BLOQUEADA durante scraping. Deteniendo.")
            ip_bloqueada = True
        except Exception as e:
            log.error(f"Error en fondo #{i} ({nombre}): {e}")
            errores.append(f"{ruc}: {str(e)[:200]}")
            fondos_sin_refrescar += 1
            fondos_procesados += 1

        if ip_bloqueada:
            break

        # Pausa entre fondos
        esperar(PAUSA_ENTRE_FONDOS["base"], PAUSA_ENTRE_FONDOS["jitter"])

    # FASE 3: Resumen final
    separador("RESUMEN FINAL - ESTADOS FINANCIEROS")

    total_completados = sum(
        1 for f in fondos if f["ruc"] in fondos_completados
    )

    if archivos_guardados:
        log.info(f"CSVs guardados esta sesion: {len(archivos_guardados)}")
        log.info(f"Total filas EEFF: {total_filas_eeff}")
        for arch in archivos_guardados:
            p = Path(arch)
            log.info(f"  - {p.name} ({round(p.stat().st_size / 1024, 1)} KB)")
    else:
        log.warning("No se guardaron archivos EEFF esta sesion")

    if errores:
        log.warning(f"Fondos con errores ({len(errores)}):")
        for err in errores:
            log.warning(f"  - {err}")

    # Limpiar checkpoint si todo completado
    if (
        total_completados >= total_fondos
        and not errores
        and checkpoint_file.exists()
    ):
        checkpoint_file.unlink()
        log.info("Todos los fondos procesados. Checkpoint eliminado.")

    log.info(
        f"Sesion: {fondos_procesados} fondos, "
        f"{len(archivos_guardados)} CSVs, {len(errores)} errores"
    )
    log.info(f"Progreso: {total_completados}/{total_fondos} fondos completados")

    if ip_bloqueada:
        log.warning("SESION INTERRUMPIDA POR BLOQUEO IP")
        log.warning("Espera 1-2 horas y ejecuta de nuevo.")
    elif total_completados < total_fondos:
        restantes = total_fondos - total_completados
        log.info(f"Quedan {restantes} fondos. Ejecutar de nuevo para continuar.")

    return archivos_guardados


# ===========================================================================
# EJECUTAR
# ===========================================================================

if __name__ == "__main__":
    try:
        scrape_estados_financieros()
    except IPBlockedError as e:
        log.error(str(e))
        sys.exit(1)
    except KeyboardInterrupt:
        log.info("Interrumpido por el usuario")
        sys.exit(0)
    except Exception as e:
        log.error(f"Error fatal: {e}", exc_info=True)
        sys.exit(1)
