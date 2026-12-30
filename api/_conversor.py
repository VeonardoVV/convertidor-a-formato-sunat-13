"""Convierte el kardex (.xlsx) al Formato 13.1 usando la plantilla."""
import datetime as dt
import re
from pathlib import Path

import openpyxl
import xlrd
import xlwt
from xlutils.filter import XLRDReader, XLWTWriter, process

# ---------- Valores por defecto de la cabecera ----------
RUC = "20613860321"
RAZON_SOCIAL = "DISTRIBUIDORA FERRETERIA GORRIONCITO EIRL"
ESTABLECIMIENTO = "Almacén principal"
CODIGO_EXISTENCIA = "M-001"
TIPO_EXISTENCIA = "01"
SERIES_PERMITIDAS = ("BB01", "FF01")  # solo estas series se exportan

CARPETA = Path(__file__).resolve().parent.parent
PLANTILLA = CARPETA / "plantilla" / "formato_final.xls"

MESES = ("Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio",
         "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre")
NUM_COLS = 14  # columnas A..N


def texto(valor):
    return "" if valor is None else str(valor).strip()


def numero(valor):
    if isinstance(valor, str):
        valor = valor.replace(",", "").strip()
    return float(valor or 0)


def convertir_fecha(valor):
    """Acepta una fecha de Excel, 01-12-2026 o 2026-12-01. Devuelve None si no es fecha."""
    if isinstance(valor, (dt.date, dt.datetime)):
        return valor
    for formato in ("%d-%m-%Y", "%Y-%m-%d", "%d/%m/%Y"):
        try:
            return dt.datetime.strptime(texto(valor), formato)
        except ValueError:
            pass
    return None


def leer_kardex(ruta):
    """Devuelve (fecha de inicio, producto, movimientos)."""
    libro = openpyxl.load_workbook(ruta, data_only=True)
    filas = list(libro.worksheets[0].iter_rows(values_only=True))

    inicio, productos, movimientos, en_tabla = None, [], [], False
    for fila in filas:
        for celda in map(texto, fila[:3]):
            etiqueta, _, valor = celda.partition(":")
            if etiqueta.upper() in ("INCIO", "INICIO"):  # el reporte escribe "INCIO"
                inicio = convertir_fecha(valor.strip())
            elif etiqueta.upper() == "PRODUCTO":
                productos.append(valor.strip())

        if texto(fila[0]).upper() == "FECHA":
            en_tabla = True
            continue

        fecha = convertir_fecha(fila[0]) if en_tabla else None
        if fecha:
            comprobante = texto(fila[1])
            serie, _ = separar_comprobante(comprobante)
            if serie.upper() in SERIES_PERMITIDAS:
                movimientos.append((fecha, comprobante, [numero(v) for v in fila[3:12]]))

    if inicio is None or len(productos) != 1:
        raise ValueError("El reporte debe tener la fecha de INICIO y un solo PRODUCTO.")
    if not movimientos:
        raise ValueError(
            f"El reporte no tiene movimientos de las series {', '.join(SERIES_PERMITIDAS)}.")
    return inicio, productos[0], movimientos


def separar_comprobante(comprobante):
    """'BOL: BB01-00012553' -> ('BB01', '00012553')"""
    documento = comprobante.split(":", 1)[-1].strip()
    serie, _, correlativo = documento.rpartition("-")
    return serie, correlativo


def buscar_fila(hoja, columna, fragmento):
    for r in range(hoja.nrows):
        if fragmento in str(hoja.cell_value(r, columna)):
            return r
    raise ValueError(f"La plantilla no tiene el texto '{fragmento}'.")


def generar(destino, inicio, producto, movimientos):
    plantilla = xlrd.open_workbook(PLANTILLA, formatting_info=True)
    hoja = plantilla.sheet_by_index(0)
    copia = XLWTWriter()
    process(XLRDReader(plantilla, PLANTILLA.name), copia)
    libro = copia.output[0][1]
    ws = libro.get_sheet(0)

    # Posiciones según los textos de la plantilla (contando desde 0)
    fila_datos = buscar_fila(hoja, 4, "(TABLA 12)") + 1
    fila_totales = buscar_fila(hoja, 4, "TOTALES")
    fila_nota = buscar_fila(hoja, 0, "(1)")
    fila_modelo = fila_datos + 1

    def estilo(fila, columna):
        return copia.style_list[hoja.cell_xf_index(fila, columna)]

    def copiar_alto(fila, modelo):
        info = hoja.rowinfo_map.get(modelo)
        if info:
            ws.row(fila).height = info.height
            ws.row(fila).height_mismatch = True

    # Cabecera: (fila, columna, valor)
    estilo_cabecera = xlwt.easyxf("font: name Arial, height 160; align: vert centre")
    cabecera = (
        (2, 1, f"{MESES[inicio.month - 1]} {inicio.year}"),
        (3, 1, RUC),
        (4, 4, RAZON_SOCIAL),
        (5, 2, ESTABLECIMIENTO),
        (6, 2, CODIGO_EXISTENCIA),
        (7, 2, TIPO_EXISTENCIA),
        (8, 2, producto),
    )
    for fila, columna, valor in cabecera:
        ws.write(fila, columna, valor, estilo_cabecera)

    # Borrar los datos de ejemplo, los totales y la nota de la plantilla
    estilo_vacio = xlwt.XFStyle()
    for r in range(fila_datos, hoja.nrows):
        for c in range(NUM_COLS):
            ws.write(r, c, "", estilo_vacio)

    # Movimientos (se agregan tantas filas como tenga el reporte)
    for r, (fecha, comprobante, n) in enumerate(movimientos, start=fila_datos):
        serie, correlativo = separar_comprobante(comprobante)
        valores = [
            fecha.strftime("%d-%m-%Y"),
            "",                     # Tipo (Tabla 10): vacío
            serie,
            correlativo,
            "",                     # Tipo de operación (Tabla 12): vacío
            *n[:7],                 # entradas, salidas y cantidad del saldo
            "",                     # costo unitario del saldo final: vacío
            n[8],                   # costo total del saldo
        ]
        for c, valor in enumerate(valores):
            # B y E usan el estilo centrado de la columna C
            ws.write(r, c, valor, estilo(fila_modelo, 2 if c in (1, 4) else c))
        copiar_alto(r, fila_modelo)

    # Totales
    fila_total = fila_datos + len(movimientos)
    for c in range(NUM_COLS):
        valor = ""
        if c == 4:
            valor = hoja.cell_value(fila_totales, c)
        elif c in (5, 7, 8, 10):    # cantidad y costo total de entradas y salidas
            letra = xlwt.Utils.rowcol_to_cell(0, c)[:-1]
            valor = xlwt.Formula(f"SUM({letra}{fila_datos + 1}:{letra}{fila_total})")
        ws.write(fila_total, c, valor, estilo(fila_totales, c))
    copiar_alto(fila_total, fila_totales)
    ws.write(fila_total + 2, 0, hoja.cell_value(fila_nota, 0), estilo(fila_nota, 0))

    # Impresión: A4 horizontal, ajustado al ancho
    ws.portrait = False
    ws.paper_size_code = 9
    ws.fit_num_pages = 1
    ws.fit_width_to_pages = 1
    ws.fit_height_to_pages = 0

    libro.save(destino)
