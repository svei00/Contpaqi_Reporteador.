"""Lo que se pega en el papel de trabajo: solo valores desde A1 y los tipos que el papel sabe sumar."""

import datetime

from openpyxl import load_workbook

import consola
from reportes.datasets.auxiliar import CuentaDeAuxiliar, CuentaElegida, MovimientoDeAuxiliar
from reportes.datasets.balanza import RenglonDeBalanza
from reportes.predefinidos import para_el_papel as reporte


def _movimiento(dia, folio, cargo, abono, cargo_me=0.0):
    return MovimientoDeAuxiliar(datetime.date(2026, 11, dia), "Diario", folio, "Pago", "F1", cargo, abono, 0.0,
                                cargo_me, 0.0, 0.0, "")


def _banco(movimientos, moneda=1):
    return CuentaDeAuxiliar(CuentaElegida(1, "10201001", "Banco Demo", True, moneda), 0.0, 0.0, movimientos)


def test_las_partidas_llevan_el_tipo_que_suma_el_papel():
    partidas = reporte.partidas_de_banco(_banco([_movimiento(3, 7, 100.0, 0.0, 5.0), _movimiento(4, 8, 0.0, 40.0)], 2))
    assert partidas[0] == [datetime.date(2026, 11, 3), "Diario 7 · Pago · F1 (moneda extranjera 5.00)",
                           reporte.DEPOSITO_EN_TRANSITO, 100.0]
    assert partidas[1][2:] == [reporte.CHEQUE_EN_CIRCULACION, 40.0]


def test_el_excel_se_pega_sin_encabezados(tmp_path):
    ruta = tmp_path / reporte.nombre_de_archivo_para_el_papel(2026, 11)
    assert ruta.name == "Para el papel 11-2026.xlsx"
    renglones = [RenglonDeBalanza("102-01-001", "Banco Demo", 3, False, True, 10.0, None, 100.0, 40.0, 70.0, None)]
    muchos = [_movimiento(5, n, 1.0, 0.0) for n in range(16)]
    resultado = reporte.construir_libro_para_el_papel(renglones, [_banco(muchos)], 2026, 11, str(ruta))

    libro = load_workbook(ruta)
    assert libro.sheetnames == ["Instrucciones", "Balanza", "Banco 102-01-001"]
    assert [c.value for c in libro["Balanza"][1]] == ["102-01-001", "Banco Demo", 10.0, " ", 100.0, 40.0, 70.0, " "]
    assert libro["Banco 102-01-001"]["C1"].value == reporte.DEPOSITO_EN_TRANSITO
    assert libro["Instrucciones"]["B5"].value == "Hoja 11-2026, celda A2"
    assert "16 movimientos" in resultado.pendientes[0]


def test_el_comando_papel():
    opciones = consola.leer_argumentos(["papel", "--ejercicio", "2026", "--periodo", "11", "--salida", "C"])
    generador, nombre, propias = consola.PREPARADORES[opciones.reporte](opciones)
    assert generador is reporte.generar_para_el_papel and nombre == "Para el papel 11-2026.xlsx"
    assert propias == {"ejercicio": 2026, "periodo": 11}
