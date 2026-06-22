"""
Integración vectorizada de programas con la trazabilidad maestra.
CURP se usa como clave primaria interna.
"""

from __future__ import annotations

import re
import pandas as pd

from services.utils.column_detector import detectar_columna

CURP_REGEX = re.compile(r"^[A-Z0-9]{18}$")

FALSE_VALUES = {
    "", "NO", "N", "0", "0.0", "FALSE", "F", "NAN", "NONE", "NULL",
    "NA", "N/A", "NO APLICA", "SIN APOYO", "SIN BENEFICIO", "INACTIVO",
}
TRUE_VALUES = {
    "SI", "SÍ", "S", "YES", "Y", "1", "1.0", "TRUE", "T", "X",
    "ACTIVO", "APROBADO", "APROBADA", "BENEFICIARIO", "BENEFICIARIA",
    "RECIBE", "OTORGADO", "OTORGADA",
}


def _valor_texto(valor: object) -> str:
    return "" if valor is None else str(valor).strip()


def _nombre_unico(nombre: str, existentes: set[str]) -> str:
    base = _valor_texto(nombre) or "PROGRAMA"
    candidato = base
    i = 2
    while candidato in existentes:
        candidato = f"{base} ({i})"
        i += 1
    existentes.add(candidato)
    return candidato


def normalizar_especificaciones_apoyo(columnas_programa_apoyo, columnas_apoyos_existentes: list[str] | None = None) -> list[dict]:
    """
    Normaliza la configuración de programas.

    Acepta el formato anterior:
        ["SERVICIO", "BECA"]

    Y el formato nuevo:
        [{"columna_origen": "SERVICIO", "nombre_apoyo": "PSICOLOGIA 2026", "por_presencia": True}]

    El nombre de apoyo es el nombre final de la columna SI/NO en la trazabilidad.
    "columna_origen" es la columna que viene del Excel de programas.
    "por_presencia" indica que basta con que la CURP exista en la hoja para marcar SI.
    """
    existentes = set(columnas_apoyos_existentes or [])
    resultado = []

    for item in columnas_programa_apoyo or []:
        if isinstance(item, dict):
            origen = _valor_texto(item.get("columna_origen") or item.get("origen") or item.get("columna") or item.get("nombre_apoyo"))
            nombre = _valor_texto(item.get("nombre_apoyo") or item.get("nombre") or origen)
            por_presencia = bool(item.get("por_presencia", True))
        else:
            origen = _valor_texto(item)
            nombre = origen
            por_presencia = False

        if not origen:
            continue

        # Si el apoyo ya existía con ese mismo nombre, se actualiza.
        # Si aparece repetido dentro del mismo procesamiento, se vuelve único.
        if nombre in (columnas_apoyos_existentes or []):
            nombre_final = nombre
        else:
            nombre_final = _nombre_unico(nombre, existentes)

        resultado.append({
            "columna_origen": origen,
            "nombre_apoyo": nombre_final,
            "por_presencia": por_presencia,
        })

    return resultado


def normalizar_curp(serie: pd.Series) -> pd.Series:
    return (
        serie.fillna("")
        .astype(str)
        .str.upper()
        .str.replace(r"\s+", "", regex=True)
        .str.replace("-", "", regex=False)
        .str.strip()
    )


def curp_valida(valor: object) -> bool:
    curp = "" if valor is None else str(valor).upper().strip().replace(" ", "").replace("-", "")
    return bool(CURP_REGEX.match(curp))


def mascara_curp_valida(serie: pd.Series) -> pd.Series:
    return normalizar_curp(serie).str.match(CURP_REGEX, na=False)


def obtener_col_curp_df(df: pd.DataFrame) -> str | None:
    return detectar_columna(list(df.columns), "CURP")


def serie_apoyo_activo(serie: pd.Series) -> pd.Series:
    valores = serie.fillna("").astype(str).str.strip().str.upper()
    valores = valores.str.replace(r"\s+", " ", regex=True)
    es_falso = valores.isin(FALSE_VALUES)
    es_verdadero = valores.isin(TRUE_VALUES)
    return ((es_verdadero) | ((~es_falso) & (valores != ""))).astype("int8")


def _preparar_trazabilidad(
    df_traz: pd.DataFrame,
    col_curp_traz: str,
    columnas_apoyos: list[str],
) -> pd.DataFrame:
    df = df_traz.copy()
    if col_curp_traz not in df.columns:
        raise ValueError(f"No existe la columna CURP seleccionada en trazabilidad: {col_curp_traz}")

    df["__CURP_NORM__"] = normalizar_curp(df[col_curp_traz])
    df = df[df["__CURP_NORM__"].str.match(CURP_REGEX, na=False)].copy()
    df = df.drop_duplicates("__CURP_NORM__", keep="first")

    for col in columnas_apoyos:
        if col not in df.columns:
            df[col] = 0
        df[col] = serie_apoyo_activo(df[col])

    return df.set_index("__CURP_NORM__", drop=False)


def _detectar_mapeo_maestras(
    columnas_programa: list[str],
    columnas_maestras: list[str],
    col_curp_traz: str,
    col_curp_prog: str,
    mapeo_manual: dict | None = None,
) -> dict[str, str]:
    mapeo = {}
    mapeo_manual = mapeo_manual or {}

    for col_maestra in columnas_maestras:
        if col_maestra == col_curp_traz:
            mapeo[col_maestra] = col_curp_prog
            continue

        manual = mapeo_manual.get(col_maestra)
        if manual:
            mapeo[col_maestra] = manual
            continue

        detectada = detectar_columna(columnas_programa, col_maestra)
        if detectada:
            mapeo[col_maestra] = detectada
        elif col_maestra in columnas_programa:
            mapeo[col_maestra] = col_maestra

    return mapeo


def procesar_programa_columnas(
    df_traz: pd.DataFrame,
    col_curp_traz: str,
    df_programa: pd.DataFrame,
    col_curp_prog: str,
    columnas_programa_apoyo: list[str],
    columnas_maestras: list[str],
    columnas_apoyos: list[str] | None = None,
    mapeo_maestras: dict | None = None,
) -> tuple[pd.DataFrame, list[str], dict]:
    """
    Procesa una hoja de programa en una sola pasada.

    Cada columna incluida en columnas_programa_apoyo se convierte en una columna
    de apoyo independiente dentro de la trazabilidad.
    """
    if not columnas_programa_apoyo:
        return df_traz, columnas_apoyos or [], {"nuevos": 0, "actualizados": 0, "ignorados": 0}

    if col_curp_prog not in df_programa.columns:
        raise ValueError(f"No existe la columna CURP seleccionada en el programa: {col_curp_prog}")

    columnas_apoyos = list(dict.fromkeys([str(c).strip() for c in (columnas_apoyos or []) if str(c).strip()]))
    specs_apoyo = normalizar_especificaciones_apoyo(columnas_programa_apoyo, columnas_apoyos)
    if not specs_apoyo:
        return df_traz, columnas_apoyos, {"nuevos": 0, "actualizados": 0, "ignorados": 0}

    for spec in specs_apoyo:
        if spec["nombre_apoyo"] not in columnas_apoyos:
            columnas_apoyos.append(spec["nombre_apoyo"])

    # Evita errores de Pandas cuando por datos anteriores quedaron columnas duplicadas.
    df_traz = df_traz.loc[:, ~pd.Index(df_traz.columns).duplicated()].copy()
    df_idx = _preparar_trazabilidad(df_traz, col_curp_traz, columnas_apoyos)

    df_prog = df_programa.copy()
    df_prog.columns = [str(c).strip() for c in df_prog.columns]
    df_prog["__CURP_NORM__"] = normalizar_curp(df_prog[col_curp_prog])
    total_original = len(df_prog)
    df_prog = df_prog[df_prog["__CURP_NORM__"].str.match(CURP_REGEX, na=False)].copy()
    ignorados = total_original - len(df_prog)

    if df_prog.empty:
        resultado = df_idx.drop(columns=["__CURP_NORM__"], errors="ignore").reset_index(drop=True)
        return resultado, columnas_apoyos, {"nuevos": 0, "actualizados": 0, "ignorados": ignorados}

    # Orden real de la hoja: los beneficiarios nuevos deben agregarse al final
    # en el mismo orden en que aparecen en el programa, no ordenados alfabéticamente.
    curps_programa_ordenados = pd.Index(df_prog["__CURP_NORM__"].drop_duplicates(keep="first").tolist())

    # Si una CURP aparece varias veces en la hoja, se consolida su apoyo con MAX.
    # El índice se reordena al orden original de aparición para que las altas nuevas
    # queden al final de la trazabilidad de forma previsible.
    apoyo_por_curp = pd.DataFrame(index=curps_programa_ordenados)
    for spec in specs_apoyo:
        col_origen = spec["columna_origen"]
        nombre_apoyo = spec["nombre_apoyo"]
        if col_origen not in df_prog.columns:
            continue

        if spec.get("por_presencia", True):
            activos = pd.Series(1, index=df_prog.index, dtype="int8")
        else:
            activos = serie_apoyo_activo(df_prog[col_origen])

        tmp = pd.DataFrame({"__CURP_NORM__": df_prog["__CURP_NORM__"], nombre_apoyo: activos})
        consolidado = tmp.groupby("__CURP_NORM__", sort=False)[nombre_apoyo].max()
        apoyo_por_curp[nombre_apoyo] = consolidado.reindex(curps_programa_ordenados).fillna(0).astype("int8")

    apoyo_por_curp = apoyo_por_curp.fillna(0).astype("int8")

    mapeo = _detectar_mapeo_maestras(
        list(df_prog.columns), columnas_maestras, col_curp_traz, col_curp_prog, mapeo_maestras
    )

    # Para datos maestros se conserva el último dato no vacío de una CURP repetida.
    # Si la CURP ya existe en la trazabilidad, se mantiene el dato original y solo se
    # completa cuando el campo original está vacío. Si la CURP no existe, se crea una
    # fila nueva al final y se completa con las columnas maestras disponibles del programa.
    prog_unicos = (
        df_prog.replace({pd.NA: ""})
        .drop_duplicates("__CURP_NORM__", keep="last")
        .set_index("__CURP_NORM__")
    )
    curps_programa = apoyo_por_curp.index
    curps_existentes = df_idx.index.intersection(curps_programa)
    curps_nuevos = pd.Index([curp for curp in curps_programa if curp not in set(df_idx.index)])

    # Garantiza que la estructura maestra original exista antes de anexar nuevos beneficiarios.
    for col_maestra in columnas_maestras:
        if col_maestra not in df_idx.columns:
            df_idx[col_maestra] = ""

    if len(curps_nuevos) > 0:
        nuevas = pd.DataFrame("", index=curps_nuevos, columns=df_idx.columns)
        nuevas["__CURP_NORM__"] = curps_nuevos
        nuevas[col_curp_traz] = curps_nuevos
        for col_apoyo in columnas_apoyos:
            if col_apoyo in nuevas.columns:
                nuevas[col_apoyo] = 0
        df_idx = pd.concat([df_idx, nuevas], axis=0)

    # Completar columnas maestras:
    # - existente: solo si el dato original está vacío;
    # - nuevo: completa con los datos disponibles del archivo de programa;
    # - no copia columnas ajenas a la estructura maestra.
    curps_todos = pd.Index([curp for curp in curps_programa if curp in df_idx.index and curp in prog_unicos.index])
    for col_maestra, col_prog in mapeo.items():
        if col_maestra not in df_idx.columns or col_prog not in prog_unicos.columns or len(curps_todos) == 0:
            continue
        nuevos_valores = prog_unicos.loc[curps_todos, col_prog].fillna("").astype(str).str.strip()
        actuales = df_idx.loc[curps_todos, col_maestra].fillna("").astype(str).str.strip()
        mascara_vacios = actuales.str.upper().isin(["", "NAN", "NONE", "NULL", "NA", "N/A"])
        curps_para_actualizar = mascara_vacios[mascara_vacios].index
        if len(curps_para_actualizar) > 0:
            df_idx.loc[curps_para_actualizar, col_maestra] = nuevos_valores.loc[curps_para_actualizar]

    # Marcar apoyos 1/0. Mantiene 1 si ya estaba activo por otro archivo/hoja.
    for nombre_apoyo in apoyo_por_curp.columns:
        if nombre_apoyo not in df_idx.columns:
            df_idx[nombre_apoyo] = 0
        serie_actual = pd.to_numeric(df_idx.loc[curps_programa, nombre_apoyo], errors="coerce").fillna(0).astype("int8")
        serie_nueva = apoyo_por_curp[nombre_apoyo].reindex(curps_programa).fillna(0).astype("int8")
        df_idx.loc[curps_programa, nombre_apoyo] = pd.concat([serie_actual, serie_nueva], axis=1).max(axis=1).values

    resultado = df_idx.drop(columns=["__CURP_NORM__"], errors="ignore").reset_index(drop=True)
    resumen = {
        "nuevos": int(len(curps_nuevos)),
        "actualizados": int(len(curps_existentes)),
        "ignorados": int(ignorados),
    }
    return resultado, columnas_apoyos, resumen


# Compatibilidad con el flujo anterior.
def procesar_programa(
    df_traz: pd.DataFrame,
    col_curp_traz: str,
    df_programa: pd.DataFrame,
    nombre_programa: str,
    columnas_maestras: list,
    hojas_seleccionadas: list = None,
) -> pd.DataFrame:
    col_curp_prog = obtener_col_curp_df(df_programa)
    if col_curp_prog is None:
        raise ValueError(f"No se encontró columna CURP en el programa '{nombre_programa}'.")
    if nombre_programa not in df_programa.columns:
        df_programa = df_programa.copy()
        df_programa[nombre_programa] = 1
    df, _, _ = procesar_programa_columnas(
        df_traz=df_traz,
        col_curp_traz=col_curp_traz,
        df_programa=df_programa,
        col_curp_prog=col_curp_prog,
        columnas_programa_apoyo=[nombre_programa],
        columnas_maestras=columnas_maestras,
        columnas_apoyos=[nombre_programa],
    )
    return df
