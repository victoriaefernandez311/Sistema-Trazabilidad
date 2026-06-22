import pandas as pd


def obtener_hojas(archivo):
    """
    Devuelve las hojas del Excel.
    """

    excel = pd.ExcelFile(archivo)

    return excel.sheet_names


def leer_hoja(archivo, hoja):
    """
    Lee una hoja específica y devuelve un DataFrame.
    """

    return pd.read_excel(
        archivo,
        sheet_name=hoja
    )