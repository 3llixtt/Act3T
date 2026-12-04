"""Pruebas de convenciones de los modulos VBA (src/vba/*.bas)."""
import re
from pathlib import Path
import pytest

VBA = Path(__file__).resolve().parent.parent / "src" / "vba"
MODULOS = sorted(VBA.glob("*.bas"))
# Modulos de documentos: ademas deben ser ASCII y llevar version en la linea 2
DOCUMENTOS = ["carta_servicio.bas", "certificado_calidad.bas", "constancia_bajas.bas", "carta_hidrostatica.bas"]


def lineas(p):
    return p.read_bytes().decode("latin-1").splitlines()


def test_hay_modulos():
    assert MODULOS, "No hay modulos en src/vba"


@pytest.mark.parametrize("p", MODULOS, ids=lambda p: p.name)
def test_lineas_menores_a_1023(p):
    largas = [i + 1 for i, l in enumerate(lineas(p)) if len(l) >= 1023]
    assert not largas, f"Lineas demasiado largas (VBA no las acepta): {largas}"


@pytest.mark.parametrize("p", MODULOS, ids=lambda p: p.name)
def test_option_explicit(p):
    assert any(l.strip() == "Option Explicit" for l in lineas(p))


@pytest.mark.parametrize("p", MODULOS, ids=lambda p: p.name)
def test_const_antes_de_procedimientos(p):
    """VBA marca error de compilacion si un Const a nivel de modulo va despues de un Sub/Function."""
    visto_proc = False
    for i, l in enumerate(lineas(p), 1):
        s = l.strip()
        if re.match(r"(Public |Private )?(Sub|Function) ", s):
            visto_proc = True
        if visto_proc and re.match(r"(Public |Private )?Const ", s) and l[:1] not in (" ", "\t"):
            pytest.fail(f"Const a nivel de modulo despues de un procedimiento (linea {i})")
        if re.match(r"End (Sub|Function)", s):
            visto_proc = False  # al salir del procedimiento se permite el siguiente bloque de declaraciones


@pytest.mark.parametrize("nombre", DOCUMENTOS)
def test_documentos_ascii_y_version(nombre):
    p = VBA / nombre
    assert p.exists(), f"Falta {nombre}"
    datos = p.read_bytes()
    no_ascii = [i + 1 for i, l in enumerate(datos.split(b"\n")) if any(b > 127 for b in l)]
    assert not no_ascii, f"Caracteres no ASCII en lineas {no_ascii[:5]}"
    assert lineas(p)[1].startswith("' VERSION"), "La linea 2 debe declarar la version"
