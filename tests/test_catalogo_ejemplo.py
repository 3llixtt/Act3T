"""Pruebas del catalogo de ejemplo: sin duplicados y busqueda de nombre comercial por sucursal."""
import csv
from pathlib import Path

DATA = Path(__file__).parent / "data" / "listas_ejemplo.csv"


def cargar():
    with open(DATA, encoding="utf-8", newline="") as f:
        return list(csv.DictReader(f))


def nombre_comercial(filas, sucursal):
    """Equivale a la formula INDEX/MATCH del libro: devuelve el nombre comercial en mayusculas o ''."""
    for fila in filas:
        if fila["Sucursal"].strip().upper() == sucursal.strip().upper():
            return fila["Nombre comercial"].upper()
    return ""


def test_columnas():
    assert set(cargar()[0]) == {"Sucursal", "Nombre comercial", "Razon social", "Domicilio"}


def test_sin_sucursales_duplicadas():
    sucursales = [f["Sucursal"].upper() for f in cargar()]
    assert len(sucursales) == len(set(sucursales))


def test_nombre_comercial_por_sucursal():
    assert nombre_comercial(cargar(), "sucursal norte") == "EJEMPLO NORTE"


def test_sucursal_inexistente_regresa_vacio():
    assert nombre_comercial(cargar(), "NO EXISTE") == ""
