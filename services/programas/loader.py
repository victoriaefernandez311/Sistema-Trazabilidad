"""
Carga rápida de programas Excel.
Lee estructura sin cargar todo el archivo y permite leer solo columnas necesarias.
"""

from __future__ import annotations

import csv
import io
from openpyxl import load_workbook
import pandas as pd

from services.utils.column_detector import detectar_columna


def _leer_bytes(archivo) -> bytes:
    if isinstance(archivo, bytes):
        return archivo
    if hasattr(archivo, "seek"):
        archivo.seek(0)
    return archivo.read() if hasattr(archivo, "read") else open(archivo, "rb").read()


def obtener_hojas_programa(archivo) -> list:
    contenido = _leer_bytes(archivo)
    wb = load_workbook(io.BytesIO(contenido), read_only=True, data_only=True)
    hojas = wb.sheetnames
    wb.close()
    return hojas


def obtener_columnas_programa(archivo, hoja: str) -> list:
    contenido = _leer_bytes(archivo)
    wb = load_workbook(io.BytesIO(contenido), read_only=True, data_only=True)
    ws = wb[hoja]
    columnas = []
    for row in ws.iter_rows(min_row=1, max_row=1, values_only=True):
        columnas = [str(c).strip() if c is not None and str(c).strip() else f"Columna_{i+1}" for i, c in enumerate(row)]
        break
    wb.close()
    return columnas


def obtener_columnas_por_hoja(archivo, hojas: list[str]) -> dict[str, list[str]]:
    contenido = _leer_bytes(archivo)
    wb = load_workbook(io.BytesIO(contenido), read_only=True, data_only=True)
    resultado = {}
    for hoja in hojas:
        ws = wb[hoja]
        columnas = []
        for row in ws.iter_rows(min_row=1, max_row=1, values_only=True):
            columnas = [str(c).strip() if c is not None and str(c).strip() else f"Columna_{i+1}" for i, c in enumerate(row)]
            break
        resultado[hoja] = columnas
    wb.close()
    return resultado


def leer_hoja_programa(archivo, hoja: str) -> pd.DataFrame:
    contenido = _leer_bytes(archivo)
    df = pd.read_excel(io.BytesIO(contenido), sheet_name=hoja, dtype=str, engine="openpyxl")
    df.columns = [str(c).strip() for c in df.columns]
    return df.fillna("")


def leer_hoja_programa_columnas(
    archivo,
    hoja: str,
    columnas_necesarias: list[str],
    progress_callback=None,
) -> pd.DataFrame:
    """
    Lee únicamente las columnas requeridas usando openpyxl en modo streaming.
    Esto evita cargar columnas pesadas que no serán usadas.
    """
    contenido = _leer_bytes(archivo)
    wb = load_workbook(io.BytesIO(contenido), read_only=True, data_only=True)
    ws = wb[hoja]

    rows = ws.iter_rows(values_only=True)
    try:
        encabezado = next(rows)
    except StopIteration:
        wb.close()
        return pd.DataFrame(columns=columnas_necesarias)

    columnas_reales = [str(c).strip() if c is not None and str(c).strip() else f"Columna_{i+1}" for i, c in enumerate(encabezado)]
    indices = []
    columnas_finales = []
    for col in dict.fromkeys(columnas_necesarias):
        if col in columnas_reales:
            indices.append(columnas_reales.index(col))
            columnas_finales.append(col)

    if not indices:
        wb.close()
        return pd.DataFrame(columns=[])

    total_estimado = ws.max_row or 0
    buffer = io.StringIO()
    writer = csv.writer(buffer, quoting=csv.QUOTE_MINIMAL)
    writer.writerow(columnas_finales)

    leidas = 1
    for row in rows:
        salida = []
        for idx in indices:
            valor = row[idx] if idx < len(row) else ""
            salida.append("" if valor is None else str(valor).strip())
        writer.writerow(salida)
        leidas += 1
        if progress_callback and total_estimado and leidas % 5000 == 0:
            pct = min(95, int(leidas / total_estimado * 100))
            progress_callback(pct, f"Leyendo {hoja}: {leidas:,} filas")

    wb.close()
    buffer.seek(0)
    df = pd.read_csv(buffer, dtype=str).fillna("")
    df.columns = [str(c).strip() for c in df.columns]
    return df


def detectar_col_curp(columnas: list) -> str | None:
    return detectar_columna(columnas, "CURP")
