"""Catálogo de cuentas: orden, renglones de ancho fijo y respaldo del cuentas.txt (sin base de datos)."""

import datetime

import pandas as pd
from openpyxl import load_workbook

import consola
from reportes.datasets import catalogo_cuentas as datos
from reportes.predefinidos import catalogo_cuentas as reporte
from exportacion import catalogo_txt


def _cuenta(id_cuenta, codigo, nombre, tipo="A", mayor=2, agrupador=None, rubro=None, **otros):
    return {"Id": id_cuenta, "Codigo": codigo, "Nombre": nombre, "NomIdioma": nombre.upper(), "Tipo": tipo,
            "EsBaja": False, "CtaMayor": mayor, "CtaEfectivo": False, "FechaRegistro": datetime.datetime(2026, 2, 13),
            "SistOrigen": 11, "IdMoneda": 1, "DigAgrup": 0, "IdSegNeg": 0, "SegNegMovtos": False, "Consume": 0,
            "Afectable": 1, "Agrupador": agrupador, "Rubro": rubro, **otros}


def _catalogo(**cambios_de_la_hija):
    """Un grupo interno de activo y, dado de alta después, el de cuentas de orden."""
    cuentas = pd.DataFrame([
        _cuenta(1, "_GLOBAL", "Global"), _cuenta(2, "_ORDEN", "Orden"),
        _cuenta(3, "10200000", "Bancos", mayor=1),
        _cuenta(4, "10202000", "Segunda por número", agrupador="102.02", rubro="1101.02"),
        _cuenta(5, "10201000", "Primera por número", agrupador="102.01", **cambios_de_la_hija),
        _cuenta(6, "80000000", "Cuentas de Orden", tipo="L", mayor=3),
    ])
    relaciones = pd.DataFrame([(1, 3), (3, 4), (3, 5), (2, 6)], columns=["IdPadre", "IdHijo"])
    return datos.armar_catalogo(cuentas, relaciones)


def test_orden_como_lo_exporta_contpaqi():
    catalogo = _catalogo()
    assert [c.codigo for c in catalogo] == ["80000000", "10200000", "10202000", "10201000"]
    assert [c.codigo_padre for c in catalogo] == ["00000000", "00000000", "10200000", "10200000"]
    assert [c.nivel for c in catalogo] == [1, 1, 2, 2]


def test_el_excel_va_de_la_100_en_adelante():
    assert [c.codigo for c in reporte.en_orden_de_lectura(_catalogo())] == [
        "10200000", "10201000", "10202000", "80000000"]


def test_renglones_de_ancho_fijo():
    contenido = catalogo_txt.texto_del_catalogo(_catalogo(), "10200000")
    lineas = contenido.decode("cp1252").split("\r\n")
    assert lineas[0] == "F  " + "10200000".ljust(31)
    assert lineas[-1] == ""                                              # termina con fin de línea
    cuenta = next(linea for linea in lineas if linea.startswith("C  10202000"))
    assert len(cuenta) == 228
    assert lineas[lineas.index(cuenta) + 1] == "RF 1101.02    "          # su rubro va justo debajo
    # Las posiciones que lee el importador de XML (catalogo_contpaqi.py).
    assert cuenta[34:85].strip() == "Segunda por número" and cuenta[136:167].strip() == "10200000"
    assert cuenta[167:] == "A 0 2 0 20260213 11    1    0 0    0  0 102.02               "
    assert cuenta[167:].split()[-1] == "102.02"
    sin_agrupador = next(linea for linea in lineas if linea.startswith("C  80000000"))
    assert sin_agrupador[167:].split()[-1] == "0"


def test_avisa_de_lo_que_no_se_ha_comparado():
    assert datos.describir_lo_no_comparado(_catalogo()) == []
    avisos = datos.describir_lo_no_comparado(_catalogo(IdSegNeg=3, EsBaja=True))
    assert "segmento de negocio" in avisos[0] and "baja" in avisos[1]


def test_guarda_los_dos_archivos_y_respalda_el_txt_anterior(tmp_path):
    ruta = tmp_path / reporte.nombre_de_archivo_del_catalogo(datetime.date(2026, 12, 7))
    assert ruta.name == "Catalogo de cuentas al 07-12-2026.xlsx"

    primero = reporte.construir_catalogo(_catalogo(), "10200000", str(ruta), {"nombre_empresa": "Demo"})
    txt = tmp_path / "cuentas.txt"
    assert primero.filas_exportadas == 4 and primero.archivos_adicionales == [str(txt)]
    assert "Se creó cuentas.txt." in primero.resumen
    valores = [c.value for c in load_workbook(ruta)["Catálogo"]["A"]]
    assert "102-01-000" in valores

    repetido = reporte.construir_catalogo(_catalogo(), "10200000", str(ruta), {})
    assert "cuentas.txt ya estaba al día: no cambió." in repetido.resumen
    assert not (tmp_path / "cuentas (anterior).txt").exists()

    antes = txt.read_bytes()
    cambiado = reporte.construir_catalogo(_catalogo(Nombre="Otro nombre"), "10200000", str(ruta), {})
    assert "1 cambiada(s) (102-01-000)" in cambiado.resumen[1]
    assert (tmp_path / "cuentas (anterior).txt").read_bytes() == antes != txt.read_bytes()


def test_el_comando_catalogo():
    opciones = consola.leer_argumentos(["catalogo", "--salida", "C"])
    generador, nombre, propias = consola.PREPARADORES[opciones.reporte](opciones)
    assert generador is reporte.generar_catalogo_cuentas and nombre.startswith("Catalogo de cuentas al ")
    assert propias == {} and opciones.reemplazar is False
