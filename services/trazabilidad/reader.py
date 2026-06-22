"""
Lectura optimizada de la trazabilidad maestra.

La trazabilidad original puede ser grande. Para evitar que Streamlit quede
bloqueado leyendo el .xlsx con pandas, el flujo real es:

1) Abrir el Excel con openpyxl en modo read_only.
2) Convertir la hoja seleccionada a un CSV interno temporal.
3) Leer ese CSV con pandas, que es mucho más rápido que leer Excel directo.
4) Exportar al final nuevamente en .xlsx desde el módulo de exportación.

El CSV interno queda cacheado por hash de archivo + hoja, por lo que si el
usuario recarga la misma trazabilidad durante la sesión no se vuelve a convertir.
"""

from __future__ import annotations

import csv
import hashlib
import io
import os
import re
import tempfile
from pathlib import Path

from openpyxl import load_workbook
import pandas as pd


CACHE_DIR = Path(tempfile.gettempdir()) / "trazabilidad_csv_cache"
CACHE_DIR.mkdir(parents=True, exist_ok=True)


def _leer_bytes(archivo) -> bytes:
    if isinstance(archivo, bytes):
        return archivo
    if hasattr(archivo, "seek"):
        archivo.seek(0)
    return archivo.read() if hasattr(archivo, "read") else open(archivo, "rb").read()


def _hash_bytes(contenido: bytes) -> str:
    return hashlib.sha256(contenido).hexdigest()


def _nombre_seguro(valor: str) -> str:
    valor = str(valor or "hoja").strip()
    valor = re.sub(r"[^A-Za-z0-9_.-]+", "_", valor)
    return valor[:80] or "hoja"


def _normalizar_encabezados(encabezado) -> list[str]:
    columnas = []
    usados: dict[str, int] = {}
    for i, celda in enumerate(encabezado):
        nombre = str(celda).strip() if celda is not None and str(celda).strip() else f"Columna_{i + 1}"
        if nombre in usados:
            usados[nombre] += 1
            nombre = f"{nombre}_{usados[nombre]}"
        else:
            usados[nombre] = 1
        columnas.append(nombre)
    return columnas


def _valor_csv(valor) -> str:
    if valor is None:
        return ""
    return str(valor).strip()


def obtener_hojas(archivo) -> list[str]:
    contenido = _leer_bytes(archivo)
    wb = load_workbook(io.BytesIO(contenido), read_only=True, data_only=True)
    hojas = list(wb.sheetnames)
    wb.close()
    return hojas


def obtener_columnas(archivo, hoja: str) -> list[str]:
    contenido = _leer_bytes(archivo)
    wb = load_workbook(io.BytesIO(contenido), read_only=True, data_only=True)
    ws = wb[hoja]
    columnas = []
    for row in ws.iter_rows(min_row=1, max_row=1, values_only=True):
        columnas = _normalizar_encabezados(row)
        break
    wb.close()
    return columnas


def convertir_hoja_excel_a_csv(
    archivo,
    hoja: str,
    progress_callback=None,
) -> Path:
    """Convierte una hoja de Excel a CSV interno y devuelve la ruta del CSV.

    No usa pandas para leer el Excel. Esto es deliberado: pandas.read_excel es
    cómodo, pero suele ser lento para archivos grandes. openpyxl en modo
    streaming permite ir avanzando fila por fila y actualizar la barra de carga.
    """
    contenido = _leer_bytes(archivo)
    archivo_hash = _hash_bytes(contenido)
    csv_path = CACHE_DIR / f"trazabilidad_{archivo_hash}_{_nombre_seguro(hoja)}.csv"

    if csv_path.exists() and csv_path.stat().st_size > 0:
        if progress_callback:
            progress_callback(10, "CSV interno ya existente. Preparando lectura rápida...")
        return csv_path

    if progress_callback:
        progress_callback(5, "Abriendo Excel original...")

    wb = load_workbook(io.BytesIO(contenido), read_only=True, data_only=True)
    if hoja not in wb.sheetnames:
        wb.close()
        raise ValueError(f"No existe la hoja seleccionada: {hoja}")

    ws = wb[hoja]
    total_filas = ws.max_row or 0

    if progress_callback:
        progress_callback(12, "Convirtiendo trazabilidad a CSV interno...")

    tmp_path = csv_path.with_suffix(".tmp")
    filas_escritas = 0

    try:
        with open(tmp_path, "w", newline="", encoding="utf-8-sig") as fh:
            writer = csv.writer(fh, quoting=csv.QUOTE_MINIMAL)
            rows = ws.iter_rows(values_only=True)
            try:
                encabezado = next(rows)
            except StopIteration:
                writer.writerow([])
                wb.close()
                os.replace(tmp_path, csv_path)
                return csv_path

            columnas = _normalizar_encabezados(encabezado)
            writer.writerow(columnas)
            filas_escritas = 1

            for row in rows:
                # Evita conservar filas completamente vacías en la trazabilidad.
                if row is None or all(v is None or str(v).strip() == "" for v in row):
                    continue

                valores = [_valor_csv(v) for v in row[: len(columnas)]]
                if len(valores) < len(columnas):
                    valores.extend([""] * (len(columnas) - len(valores)))
                writer.writerow(valores)
                filas_escritas += 1

                if progress_callback and total_filas and filas_escritas % 2000 == 0:
                    pct = 12 + int(min(68, (filas_escritas / max(total_filas, 1)) * 68))
                    progress_callback(
                        min(pct, 80),
                        f"Convirtiendo a CSV interno: {filas_escritas:,} filas procesadas...",
                    )

        wb.close()
        os.replace(tmp_path, csv_path)
    except Exception:
        wb.close()
        if tmp_path.exists():
            tmp_path.unlink(missing_ok=True)
        raise

    if progress_callback:
        progress_callback(82, f"CSV interno listo: {filas_escritas:,} filas")

    return csv_path


def leer_trazabilidad_completa(archivo, hoja: str, progress_callback=None) -> pd.DataFrame:
    """Carga la trazabilidad usando CSV interno para acelerar el proceso."""
    csv_path = convertir_hoja_excel_a_csv(archivo, hoja, progress_callback=progress_callback)

    if progress_callback:
        progress_callback(88, "Leyendo CSV interno con pandas...")

    df = pd.read_csv(
        csv_path,
        dtype=str,
        keep_default_na=False,
        na_filter=False,
        low_memory=False,
    )

    if progress_callback:
        progress_callback(96, "Normalizando columnas y limpiando datos...")

    df.columns = [str(c).strip() if str(c).strip() else f"Columna_{i + 1}" for i, c in enumerate(df.columns)]
    df = df.dropna(how="all").fillna("")
    df = df.loc[:, ~pd.Index(df.columns).duplicated()].copy()

    if progress_callback:
        progress_callback(100, f"Trazabilidad cargada desde CSV interno: {len(df):,} registros")

    return df
