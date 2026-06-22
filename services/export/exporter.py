"""
Exportación rápida de la trazabilidad final a Excel.

La versión anterior usaba pandas.ExcelWriter + DataFrame.to_excel. Ese flujo es
correcto, pero para trazabilidades grandes suele ser lento porque pandas escribe
y formatea el libro completo con bastante sobrecarga.

Esta versión usa openpyxl en modo write_only, que escribe el archivo por filas y
consume menos memoria. La aplicación sigue trabajando internamente en DataFrame/
CSV para velocidad, y solamente al final genera el .xlsx requerido.
"""

from __future__ import annotations

import os
import tempfile
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from services.apoyos.manager import (
    TOTAL_COL,
    recalcular_total_apoyos,
    reordenar_columnas,
    obtener_columnas_apoyos,
)

_TRUE_EXPORT_VALUES = {"1", "1.0", "SI", "SÍ", "S", "TRUE", "T", "X", "YES", "Y"}


def _emit(progress_callback, pct: int, msg: str) -> None:
    if progress_callback:
        progress_callback(int(max(0, min(100, pct))), msg)


def _convertir_apoyos_exportacion(df: pd.DataFrame, columnas_apoyos: list[str]) -> pd.DataFrame:
    """Convierte columnas de apoyo a SI/NO de forma vectorizada."""
    for col in columnas_apoyos:
        if col not in df.columns:
            continue
        valores = df[col].fillna("").astype(str).str.strip().str.upper()
        activos = valores.isin(_TRUE_EXPORT_VALUES)
        df[col] = "NO"
        df.loc[activos, col] = "SI"
    return df


def _preparar_dataframe_exportacion(
    df: pd.DataFrame,
    columnas_maestras: list,
    columnas_apoyos: list | None,
    progress_callback=None,
) -> tuple[pd.DataFrame, list[str]]:
    _emit(progress_callback, 5, "Preparando estructura de exportación...")

    # Se recalcula antes de exportar para garantizar consistencia, pero todo se
    # hace vectorizado. Si TOTAL_APOYOS ya estaba calculado, esta pasada asegura
    # que refleje exactamente las columnas de apoyo registradas.
    df_export = recalcular_total_apoyos(df.copy(), columnas_maestras, columnas_apoyos)
    df_export = reordenar_columnas(df_export, columnas_maestras, columnas_apoyos)

    cols_apoyos = obtener_columnas_apoyos(df_export, columnas_maestras, columnas_apoyos)

    _emit(progress_callback, 18, "Convirtiendo apoyos internos 1/0 a SI/NO...")
    df_export = _convertir_apoyos_exportacion(df_export, cols_apoyos)

    # Evita que openpyxl reciba NaN/NA y reduce errores por tipos extraños.
    df_export = df_export.where(pd.notna(df_export), "")

    # Normaliza TOTAL_APOYOS para que salga como número entero cuando sea posible.
    if TOTAL_COL in df_export.columns:
        df_export[TOTAL_COL] = pd.to_numeric(df_export[TOTAL_COL], errors="coerce").fillna(0).astype(int)

    return df_export, cols_apoyos


def generar_excel(
    df: pd.DataFrame,
    columnas_maestras: list,
    columnas_apoyos: list | None = None,
    progress_callback=None,
    aplicar_formato: bool = True,
) -> bytes:
    """
    Genera TRAZABILIDAD_FINAL.xlsx optimizado para archivos grandes.

    - Usa openpyxl Workbook(write_only=True).
    - Escribe por filas, no celda por celda con pandas.
    - Aplica formato mínimo solo al encabezado.
    - Reporta progreso durante la escritura y guardado.
    """
    df_export, _ = _preparar_dataframe_exportacion(
        df=df,
        columnas_maestras=columnas_maestras,
        columnas_apoyos=columnas_apoyos,
        progress_callback=progress_callback,
    )

    total_filas = len(df_export)
    total_columnas = len(df_export.columns)

    _emit(progress_callback, 25, f"Creando Excel final: {total_filas:,} filas y {total_columnas:,} columnas...")

    wb = Workbook(write_only=True)
    ws = wb.create_sheet("TRAZABILIDAD")

    # Estas propiedades deben definirse antes de escribir muchas filas.
    ws.freeze_panes = "A2"
    if total_columnas > 0:
        ws.auto_filter.ref = f"A1:{get_column_letter(total_columnas)}{total_filas + 1}"

    headers = list(df_export.columns)

    if aplicar_formato:
        header_fill = PatternFill("solid", fgColor="1F4E78")
        header_font = Font(color="FFFFFF", bold=True)
        header_alignment = Alignment(horizontal="center", vertical="center")
        header_border = Border(bottom=Side(style="thin", color="B7B7B7"))

        header_row = []
        for nombre in headers:
            cell = WriteOnlyCell(ws, value=str(nombre))
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = header_alignment
            cell.border = header_border
            header_row.append(cell)
        ws.append(header_row)

        # Ajuste de ancho simple y barato: solo depende del encabezado, no recorre
        # todas las celdas del archivo.
        for col_idx, header in enumerate(headers[:120], start=1):
            width = min(max(len(str(header)) + 2, 12), 35)
            ws.column_dimensions[get_column_letter(col_idx)].width = width
    else:
        ws.append(headers)

    _emit(progress_callback, 30, "Escribiendo filas en modo rápido...")

    # itertuples evita la sobrecarga de iterrows. Se actualiza la barra cada bloque
    # para que Streamlit no parezca congelado durante archivos grandes.
    if total_filas > 0:
        for i, row in enumerate(df_export.itertuples(index=False, name=None), start=1):
            ws.append(row)
            if progress_callback and (i % 2500 == 0 or i == total_filas):
                pct = 30 + int((i / total_filas) * 55)
                _emit(progress_callback, pct, f"Escribiendo Excel final: {i:,} de {total_filas:,} filas...")

    _emit(progress_callback, 88, "Comprimiendo y guardando archivo XLSX...")

    tmp_path: str | None = None
    try:
        with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp:
            tmp_path = tmp.name
        wb.save(tmp_path)

        _emit(progress_callback, 96, "Preparando descarga...")
        data = Path(tmp_path).read_bytes()
    finally:
        if tmp_path and os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except OSError:
                pass

    _emit(progress_callback, 100, "Excel final generado correctamente.")
    return data
