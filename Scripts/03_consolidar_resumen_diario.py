"""
03_consolidar_resumen_diario.py
===============================
Consolida todos los archivos Excel (.xlsx) descargados del scraping
de Resumen Diario (SCVS) en un solo archivo Excel.

Lógica:
  1. Lee todos los .xlsx de BDD Final/resumen_diario/
  2. Agrupa por estructura (misma cantidad y nombres de columnas)
  3. Unifica cada grupo, agrega columna ARCHIVO_ORIGEN
  4. Genera un Excel con una hoja por estructura + hojas de resumen

Uso:
  python Scripts/03_consolidar_resumen_diario.py
"""

import os, re, sys, unicodedata, datetime as dt, logging
from collections import OrderedDict
from pathlib import Path

import numpy as np
import pandas as pd

# ============================================================
# CONFIGURACIÓN
# ============================================================
SCRIPT_DIR = Path(__file__).resolve().parent
PROJECT_DIR = SCRIPT_DIR.parent

CARPETA_ENTRADA = PROJECT_DIR / "BDD Final" / "resumen_diario"
CARPETA_SALIDA = PROJECT_DIR / "BDD Final" / "resumen_diario"
NOMBRE_SALIDA = "CONSOLIDADO_resumen_diario"

FILA_ENCABEZADO = 0
LEER_TODAS_LAS_HOJAS = False
LIMPIAR_VACIOS = True

IGNORAR_MAYUSCULAS = True
IGNORAR_TILDES = True
RESPETAR_ORDEN_COLUMNAS = False

COLUMNA_ORIGEN = "ARCHIVO_ORIGEN"
INCLUIR_HOJA_ORIGEN = False
FORMATO_FECHA = "dd/mm/yyyy"
FORMATO_FECHA_HORA = "dd/mm/yyyy hh:mm:ss"

MAX_FILAS_EXCEL = 1_048_575
EXTENSIONES = ('.xlsx', '.xlsm', '.xls', '.xlsb')

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger("consolidador")


def normalizar_nombre(col):
    s = str(col).strip()
    if IGNORAR_TILDES:
        s = ''.join(c for c in unicodedata.normalize('NFKD', s)
                    if not unicodedata.combining(c))
    if IGNORAR_MAYUSCULAS:
        s = s.upper()
    s = re.sub(r'\s+', ' ', s)
    return s


def limpiar_df(df):
    if LIMPIAR_VACIOS:
        df = df.dropna(how='all')
        vacias = [c for c in df.columns
                  if str(c).startswith('Unnamed:') and df[c].isna().all()]
        df = df.drop(columns=vacias)
    return df.reset_index(drop=True)


def restaurar_tipos(df):
    for c in df.columns:
        v = df[c].dropna()
        if v.empty:
            continue
        if all(isinstance(x, (pd.Timestamp, dt.datetime, dt.date)) for x in v):
            df[c] = pd.to_datetime(df[c], errors='coerce')
        elif all(isinstance(x, (int, float, np.integer, np.floating))
                 and not isinstance(x, (bool, np.bool_)) for x in v):
            df[c] = pd.to_numeric(df[c], errors='coerce')
        elif all(isinstance(x, (bool, np.bool_)) for x in v):
            df[c] = df[c].astype(object)
        elif all(isinstance(x, str) for x in v):
            df[c] = df[c].astype(object)
    return df


def leer_excel(ruta, nombre_archivo):
    ext = os.path.splitext(nombre_archivo)[1].lower()
    motor = {
        '.xlsx': 'openpyxl', '.xlsm': 'openpyxl',
        '.xls': 'xlrd', '.xlsb': 'pyxlsb',
    }.get(ext)
    if motor is None:
        raise ValueError(f'Extensión no soportada: {ext}')
    hojas = None if LEER_TODAS_LAS_HOJAS else 0
    datos = pd.read_excel(
        ruta, sheet_name=hojas, header=FILA_ENCABEZADO,
        engine=motor, dtype=object
    )
    if not isinstance(datos, dict):
        xl = pd.ExcelFile(ruta, engine=motor)
        datos = {xl.sheet_names[0]: datos}
    salida = []
    for hoja, df in datos.items():
        df = limpiar_df(df)
        if df.shape[1] == 0 or df.shape[0] == 0:
            continue
        df = restaurar_tipos(df)
        if motor == 'pyxlsb':
            for c in df.columns:
                if re.search(r'fec|date|dia', str(c), re.I) \
                        and pd.api.types.is_numeric_dtype(df[c]):
                    df[c] = pd.to_datetime(
                        df[c], unit='D', origin='1899-12-30', errors='coerce'
                    )
        salida.append((hoja, df))
    return salida


def clave_estructura(df):
    nombres = [normalizar_nombre(c) for c in df.columns]
    if not RESPETAR_ORDEN_COLUMNAS:
        nombres = sorted(nombres)
    return (len(nombres), tuple(nombres))


def describir_tipo(serie):
    v = serie.dropna()
    if v.empty:
        return 'vacía'
    if pd.api.types.is_datetime64_any_dtype(serie):
        return 'fecha'
    if pd.api.types.is_bool_dtype(serie):
        return 'booleano'
    if pd.api.types.is_numeric_dtype(serie):
        return 'número'
    tipos = set()
    for x in v.head(5000):
        if isinstance(x, (pd.Timestamp, dt.datetime, dt.date)):
            tipos.add('fecha')
        elif isinstance(x, (bool, np.bool_)):
            tipos.add('booleano')
        elif isinstance(x, (int, float, np.integer, np.floating)):
            tipos.add('número')
        elif isinstance(x, dt.time):
            tipos.add('hora')
        else:
            tipos.add('texto')
    return tipos.pop() if len(tipos) == 1 else 'mixto(' + '/'.join(sorted(tipos)) + ')'


def consolidar_grupo(items):
    base = items[0]['df']
    mapa_base = OrderedDict((normalizar_nombre(c), c) for c in base.columns)
    partes, tipos_por_col = [], {c: set() for c in base.columns}
    for it in items:
        df = it['df'].copy()
        ren = {c: mapa_base[normalizar_nombre(c)] for c in df.columns}
        df = df.rename(columns=ren)[list(base.columns)]
        for c in df.columns:
            t = describir_tipo(df[c])
            if t != 'vacía':
                tipos_por_col[c].add(t)
        df = df.astype(object).where(df.notna(), None)
        df.insert(0, COLUMNA_ORIGEN, it['archivo'])
        if INCLUIR_HOJA_ORIGEN:
            df.insert(1, 'HOJA_ORIGEN', it['hoja'])
        partes.append(df)
    unificado = pd.concat(partes, ignore_index=True)
    for c in base.columns:
        t = tipos_por_col[c]
        if t == {'fecha'}:
            unificado[c] = pd.to_datetime(unificado[c], errors='coerce')
        elif t == {'número'}:
            unificado[c] = pd.to_numeric(unificado[c], errors='coerce')
    conflictos = {c: sorted(t) for c, t in tipos_por_col.items() if len(t) > 1}
    return unificado, conflictos


def preparar_para_excel(df):
    df = df.copy()
    for c in df.columns:
        s = df[c]
        if pd.api.types.is_datetime64_any_dtype(s):
            if getattr(s.dt, 'tz', None) is not None:
                s = s.dt.tz_localize(None)
            nn = s.dropna()
            if len(nn) and (nn == nn.dt.normalize()).all():
                df[c] = pd.Series(
                    [x.date() if pd.notna(x) else None for x in s],
                    index=s.index, dtype=object
                )
            else:
                df[c] = s
        elif s.dtype == object:
            def _f(x):
                if isinstance(x, (pd.Timestamp, dt.datetime)):
                    if x.tzinfo is not None:
                        x = x.replace(tzinfo=None)
                    if x.hour == x.minute == x.second == 0 and x.microsecond == 0:
                        return x.date()
                    return x.to_pydatetime() if isinstance(x, pd.Timestamp) else x
                return x
            df[c] = s.map(_f)
    return df


def nombre_hoja_valido(nombre, usados):
    nombre = re.sub(r'[\[\]\:\*\?\/\\]', '_', nombre)[:31]
    base, i = nombre, 1
    while nombre in usados:
        sufijo = f'_{i}'
        nombre = base[:31 - len(sufijo)] + sufijo
        i += 1
    usados.add(nombre)
    return nombre


def escribir_excel(ruta_salida, grupos_unificados, resumen_archivos, resumen_grupos):
    usados = set()
    with pd.ExcelWriter(ruta_salida, engine='xlsxwriter',
                        date_format=FORMATO_FECHA,
                        datetime_format=FORMATO_FECHA_HORA) as writer:
        wb = writer.book
        fmt_head = wb.add_format({
            'bold': True, 'bg_color': '#1F4E78',
            'font_color': 'white', 'border': 1,
        })
        for nombre, df in [('RESUMEN_GRUPOS', resumen_grupos),
                           ('RESUMEN_ARCHIVOS', resumen_archivos)]:
            h = nombre_hoja_valido(nombre, usados)
            df.to_excel(writer, sheet_name=h, index=False)
            ws = writer.sheets[h]
            for j, col in enumerate(df.columns):
                ws.write(0, j, col, fmt_head)
                ancho = min(
                    max(len(str(col)),
                        df[col].astype(str).str.len().max() if len(df) else 0) + 2,
                    80,
                )
                ws.set_column(j, j, ancho)
            ws.freeze_panes(1, 0)
        for gid, df in grupos_unificados.items():
            df = preparar_para_excel(df)
            trozos = range(0, max(len(df), 1), MAX_FILAS_EXCEL)
            for k, ini in enumerate(trozos):
                parte = df.iloc[ini:ini + MAX_FILAS_EXCEL]
                h = nombre_hoja_valido(
                    gid if k == 0 else f'{gid}_p{k+1}', usados
                )
                parte.to_excel(writer, sheet_name=h, index=False)
                ws = writer.sheets[h]
                for j, col in enumerate(parte.columns):
                    ws.write(0, j, str(col), fmt_head)
                    ws.set_column(j, j, min(max(len(str(col)), 12) + 2, 45))
                ws.freeze_panes(1, 0)
                ws.autofilter(0, 0, len(parte), len(parte.columns) - 1)


def procesar(archivos):
    registros, resumen_arch, errores = [], [], []
    for nombre, ruta in archivos:
        try:
            for hoja, df in leer_excel(ruta, nombre):
                registros.append({
                    'archivo': nombre, 'hoja': hoja,
                    'df': df, 'clave': clave_estructura(df),
                })
        except Exception as e:
            errores.append((nombre, str(e)))
            resumen_arch.append({
                'ARCHIVO': nombre, 'HOJA': '', 'GRUPO': 'ERROR',
                'N_COLUMNAS': None, 'N_FILAS': None, 'DETALLE': str(e),
            })
    grupos = OrderedDict()
    for r in registros:
        grupos.setdefault(r['clave'], []).append(r)
    grupos = OrderedDict(
        sorted(grupos.items(), key=lambda kv: (kv[0][0], -len(kv[1])))
    )
    unificados, resumen_g = OrderedDict(), []
    for i, (clave, items) in enumerate(grupos.items(), start=1):
        gid = f'G{i:02d}_{clave[0]}col'
        df_u, conflictos = consolidar_grupo(items)
        unificados[gid] = df_u
        resumen_g.append({
            'GRUPO': gid, 'N_COLUMNAS': clave[0],
            'N_ARCHIVOS': len(items), 'N_FILAS': len(df_u),
            'COLUMNAS': ' | '.join(map(str, items[0]['df'].columns)),
            'CONFLICTOS_DE_TIPO': '; '.join(
                f'{c}: {"/".join(t)}' for c, t in conflictos.items()
            ) or 'Ninguno',
        })
        for it in items:
            resumen_arch.append({
                'ARCHIVO': it['archivo'], 'HOJA': it['hoja'],
                'GRUPO': gid, 'N_COLUMNAS': it['df'].shape[1],
                'N_FILAS': it['df'].shape[0], 'DETALLE': 'OK',
            })
    return unificados, pd.DataFrame(resumen_g), pd.DataFrame(resumen_arch), errores


def main():
    log.info("=" * 60)
    log.info("CONSOLIDADOR DE RESUMEN DIARIO - SCVS")
    log.info("=" * 60)

    archivos = []
    for f in sorted(CARPETA_ENTRADA.iterdir()):
        if (f.suffix.lower() in EXTENSIONES
                and not f.name.startswith(('~$', '.', 'CONSOLIDADO'))
                and f.name.startswith('rd_')):
            archivos.append((f.name, str(f)))

    if not archivos:
        log.warning("No se encontraron archivos Excel en %s", CARPETA_ENTRADA)
        sys.exit(0)

    log.info("Archivos encontrados: %d", len(archivos))

    unificados, resumen_grupos, resumen_archivos, errores = procesar(archivos)

    log.info("Estructuras identificadas: %d", len(unificados))
    for _, row in resumen_grupos.iterrows():
        log.info("  %s: %d archivos, %d filas, %d columnas",
                 row['GRUPO'], row['N_ARCHIVOS'], row['N_FILAS'], row['N_COLUMNAS'])

    if errores:
        log.warning("Archivos con error: %d", len(errores))
        for n, e in errores:
            log.warning("  %s: %s", n, e)

    if unificados:
        marca = dt.datetime.now().strftime('%Y%m%d_%H%M')
        salida = CARPETA_SALIDA / f"{NOMBRE_SALIDA}_{marca}.xlsx"
        escribir_excel(str(salida), unificados, resumen_archivos, resumen_grupos)
        log.info("Consolidado generado: %s", salida.name)
        total_filas = sum(len(df) for df in unificados.values())
        log.info("Total de filas consolidadas: %s", f"{total_filas:,}")
    else:
        log.warning("No hay información para exportar.")

    log.info("Proceso finalizado.")


if __name__ == "__main__":
    main()
