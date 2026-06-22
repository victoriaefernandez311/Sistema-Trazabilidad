"""
Manejo de columnas de apoyos y cálculo de TOTAL_APOYOS.
"""

from __future__ import annotations

import pandas as pd
from services.utils.column_detector import es_columna_apoyo
from services.beneficiarios.matcher import serie_apoyo_activo

TOTAL_COL = "TOTAL_APOYOS"


def consolidar_columnas_duplicadas(df: pd.DataFrame) -> pd.DataFrame:
    """Devuelve un DataFrame sin etiquetas de columnas duplicadas.

    Si hay duplicadas, conserva la primera aparición. Esto evita fallas de Pandas
    en vista previa/exportación cuando versiones anteriores generaron columnas con
    el mismo nombre de apoyo.
    """
    if not pd.Index(df.columns).duplicated().any():
        return df
    return df.loc[:, ~pd.Index(df.columns).duplicated()].copy()


def obtener_columnas_apoyos(
    df: pd.DataFrame,
    columnas_maestras: list,
    columnas_apoyos_registradas: list | None = None,
) -> list:
    if columnas_apoyos_registradas is not None:
        columnas_unicas = set(df.columns)
        return [c for c in dict.fromkeys(columnas_apoyos_registradas) if c in columnas_unicas and c != TOTAL_COL]

    cols_apoyos = []
    for col in df.columns:
        if col in columnas_maestras or col == TOTAL_COL:
            continue
        if es_columna_apoyo(col):
            cols_apoyos.append(col)
    return cols_apoyos


def normalizar_columnas_apoyos(df: pd.DataFrame, columnas_apoyos: list) -> pd.DataFrame:
    df = consolidar_columnas_duplicadas(df.copy())
    for col in columnas_apoyos:
        if col not in df.columns:
            df[col] = 0
        serie = df[col]
        if isinstance(serie, pd.DataFrame):
            serie = serie.apply(lambda fila: 1 if serie_apoyo_activo(fila).max() == 1 else 0, axis=1)
        df[col] = serie_apoyo_activo(serie).astype("int8")
    return df


def recalcular_total_apoyos(
    df: pd.DataFrame,
    columnas_maestras: list,
    columnas_apoyos_registradas: list | None = None,
) -> pd.DataFrame:
    df = consolidar_columnas_duplicadas(df.copy())
    cols_apoyos = obtener_columnas_apoyos(df, columnas_maestras, columnas_apoyos_registradas)
    df = normalizar_columnas_apoyos(df, cols_apoyos)

    if cols_apoyos:
        df[TOTAL_COL] = df[cols_apoyos].sum(axis=1).astype(int)
    else:
        df[TOTAL_COL] = 0
    return df


def reordenar_columnas(
    df: pd.DataFrame,
    columnas_maestras: list,
    columnas_apoyos_registradas: list | None = None,
) -> pd.DataFrame:
    df = consolidar_columnas_duplicadas(df.copy())
    cols_apoyos = obtener_columnas_apoyos(df, columnas_maestras, columnas_apoyos_registradas)
    maestras_existentes = [c for c in columnas_maestras if c in df.columns]
    apoyos_existentes = [c for c in cols_apoyos if c in df.columns]
    orden = maestras_existentes + apoyos_existentes + ([TOTAL_COL] if TOTAL_COL in df.columns else [])
    otras = [c for c in df.columns if c not in orden]
    return df[orden + otras] if otras else df[orden]
