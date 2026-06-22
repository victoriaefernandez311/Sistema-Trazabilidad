"""
Detección y normalización de columnas equivalentes.
"""

from __future__ import annotations

import re
import unicodedata


ALIASES = {
    "CURP": [
        "CURP", "C.U.R.P", "CURP_BENEFICIARIO", "CURP BENEFICIARIO",
        "CURP (18 DIGITOS)", "CURP 18 DIGITOS", "CURP18",
        "CLAVE UNICA", "CLAVE ÚNICA", "CLAVE UNICA DE REGISTRO",
        "CLAVE ÚNICA DE REGISTRO", "CLAVE UNICA DE REGISTRO DE POBLACION",
    ],
    "NOMBRE": [
        "NOMBRE", "NOMBRES", "NOMBRE COMPLETO", "NOMBRE_COMPLETO",
        "NOMBRE DEL BENEFICIARIO", "NOMBRE BENEFICIARIO",
    ],
    "APELLIDO_PATERNO": [
        "APELLIDO PATERNO", "APELLIDO_PATERNO", "PRIMER APELLIDO",
        "A PATERNO", "AP. PATERNO", "PATERNO",
    ],
    "APELLIDO_MATERNO": [
        "APELLIDO MATERNO", "APELLIDO_MATERNO", "SEGUNDO APELLIDO",
        "A MATERNO", "AP. MATERNO", "MATERNO",
    ],
    "APELLIDOS": [
        "APELLIDOS", "APELLIDO", "APELLIDOS BENEFICIARIO",
    ],
    "TELEFONO": [
        "TELEFONO", "TELÉFONO", "TEL", "CELULAR", "NUMERO DE TELEFONO",
        "NÚMERO DE TELÉFONO", "NUMERO_TELEFONO", "NO. TELEFONO",
        "TEL BENEFICIARIO", "TELEFONO BENEFICIARIO",
    ],
    "LOCALIDAD": [
        "LOCALIDAD", "LOCALIDAD DE RESIDENCIA", "COMUNIDAD",
        "COLONIA", "BARRIO", "LOCALIDAD BENEFICIARIO",
    ],
    "MUNICIPIO": [
        "MUNICIPIO", "MUNICIPIO DE RESIDENCIA", "MUNICIPIO_RESIDENCIA",
        "ALCALDIA", "ALCALDÍA",
    ],
    "ESTADO": [
        "ESTADO", "ENTIDAD", "ENTIDAD FEDERATIVA", "ESTADO DE RESIDENCIA",
    ],
    "GENERO": [
        "GENERO", "GÉNERO", "SEXO", "SEXO_BENEFICIARIO", "GENERO BENEFICIARIO",
    ],
    "FECHA_NACIMIENTO": [
        "FECHA NACIMIENTO", "FECHA_NACIMIENTO", "F. NACIMIENTO",
        "F.NACIMIENTO", "FECHA DE NACIMIENTO", "NACIMIENTO",
    ],
}


def normalizar_texto(texto: object) -> str:
    texto = "" if texto is None else str(texto)
    texto = texto.strip().upper()
    texto = unicodedata.normalize("NFKD", texto)
    texto = "".join(ch for ch in texto if not unicodedata.combining(ch))
    texto = re.sub(r"[^A-Z0-9]+", " ", texto)
    return re.sub(r"\s+", " ", texto).strip()


def detectar_columna(columnas_disponibles: list, campo_canonico: str) -> str | None:
    aliases = ALIASES.get(campo_canonico, [campo_canonico])
    aliases_norm = [normalizar_texto(a) for a in aliases]
    campo_norm = normalizar_texto(campo_canonico)

    columnas_norm = [(col, normalizar_texto(col)) for col in columnas_disponibles]

    for col, col_norm in columnas_norm:
        if col_norm in aliases_norm:
            return col

    if campo_canonico == "CURP":
        for col, col_norm in columnas_norm:
            if "CURP" in col_norm:
                return col

    for col, col_norm in columnas_norm:
        if campo_norm and campo_norm in col_norm:
            return col

    return None


def detectar_todas_columnas(columnas_disponibles: list) -> dict:
    resultado = {}
    for campo in ALIASES:
        col = detectar_columna(columnas_disponibles, campo)
        if col is not None:
            resultado[campo] = col
    return resultado


def es_columna_apoyo(nombre_columna: str) -> bool:
    nombre = normalizar_texto(nombre_columna)
    if nombre in {"TOTAL APOYOS", "TOTAL APOYO"}:
        return False
    for anio in range(2018, 2040):
        if str(anio) in nombre:
            return True
    palabras = ("APOYO", "APOYOS", "BECA", "BECAS", "PIPA", "PIPAS", "PROGRAMA")
    return any(p in nombre.split() for p in palabras)
