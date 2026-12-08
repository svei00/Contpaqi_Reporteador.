"""Pólizas del periodo: qué se marca en cada una y cómo queda el Excel (sin base de datos)."""

import datetime

import pandas as pd
from openpyxl import load_workbook

import consola
from reportes.datasets import polizas as datos
from reportes.predefinidos import polizas_del_periodo as reporte

UUID_A, UUID_B = "AAAAAAAA-0000-0000-0000-000000000001", "BBBBBBBB-0000-0000-0000-000000000002"


def _poliza(id_poliza, folio, cargos, abonos, clase=1, tipo=3, dia=5):
    return {"Id": id_poliza, "Fecha": datetime.datetime(2026, 11, dia), "TipoPol": tipo, "TipoPoliza": "Diario",
            "Folio": folio, "Concepto": f"Póliza {folio}", "Cargos": cargos, "Abonos": abonos, "Clase": clase,
            "Guid": f"p{id_poliza}"}


def _movimiento(id_poliza, numero, tipo_movto, importe):
    return {"IdPoliza": id_poliza, "NumMovto": numero, "Codigo": "10201001", "NombreCuenta": "Banco",
            "TipoMovto": tipo_movto, "Importe": importe, "Referencia": "F1", "Concepto": "",
            "Guid": f"m{id_poliza}-{numero}"}


def _polizas():
    """1 bien y con dos UUID · 2 no cuadra · 3 y 4 repiten folio (una sin afectar) · 5 sin movimientos."""
    encabezados = pd.DataFrame([
        _poliza(1, 1, 100, 100, dia=1), _poliza(2, 2, 50, 40, dia=2), _poliza(3, 3, 10, 10, dia=3),
        _poliza(4, 3, 20, 20, clase=2, dia=4), _poliza(5, 5, 0, 0, dia=5)])
    movimientos = pd.DataFrame([
        _movimiento(1, 2, 1, 100), _movimiento(1, 1, 0, 100), _movimiento(2, 1, 0, 50), _movimiento(2, 2, 1, 40),
        _movimiento(3, 1, 0, 10), _movimiento(3, 2, 1, 10), _movimiento(4, 1, 0, 20), _movimiento(4, 2, 1, 20)])
    # Un UUID ligado a la póliza y otro a un movimiento; el primero repetido en ambos lados.
    uuids = pd.DataFrame([("p1", UUID_A), ("m1-1", UUID_A), ("m1-2", UUID_B)], columns=["GuidRef", "UUID"])
    return datos.armar_polizas(encabezados, movimientos, uuids)


def test_que_se_marca_en_cada_poliza():
    bien, descuadrada, repetida, sin_afectar, vacia = _polizas()
    assert bien.observaciones == [] and bien.uuids == [UUID_A, UUID_B]
    assert [m.numero for m in bien.movimientos] == [1, 2] and (bien.cargos, bien.abonos) == (100, 100)
    assert descuadrada.problemas == [datos.NO_CUADRA]
    assert repetida.problemas == [datos.FOLIO_REPETIDO]
    assert sin_afectar.observaciones == [datos.FOLIO_REPETIDO, datos.SIN_AFECTAR, datos.SIN_UUID]
    assert vacia.problemas == [datos.SIN_MOVIMIENTOS]


def test_el_excel_y_los_avisos(tmp_path):
    ruta = tmp_path / reporte.nombre_de_archivo_de_polizas(2026, 11)
    assert ruta.name == "Polizas 11-2026.xlsx"
    resultado = reporte.construir_libro_de_polizas(_polizas(), 2026, 11, str(ruta), {"nombre_empresa": "Demo"})

    assert resultado.filas_exportadas == 5
    # La sin afectar no entra en las sumas que deben cuadrar con la balanza.
    assert "Afectadas: 4 · cargos 160.00 · abonos 150.00" in resultado.resumen
    assert [a.split(":")[0] for a in resultado.advertencias] == [datos.NO_CUADRA, datos.SIN_MOVIMIENTOS,
                                                                 datos.FOLIO_REPETIDO]
    assert [p.split(":")[0] for p in resultado.pendientes] == ["Sin afectar", "Sin UUID asociado"]

    libro = load_workbook(ruta)
    assert libro.sheetnames == ["Pólizas", "Movimientos"]
    observaciones = [c.value for c in libro["Pólizas"]["K"]]
    assert f"{datos.NO_CUADRA}, {datos.SIN_UUID}" in observaciones
    assert sum(1 for c in libro["Movimientos"]["E"] if c.value == "102-01-001") == 8


def test_el_comando_polizas():
    opciones = consola.leer_argumentos(["polizas", "--ejercicio", "2026", "--periodo", "11", "--salida", "C"])
    generador, nombre, propias = consola.PREPARADORES[opciones.reporte](opciones)
    assert generador is reporte.generar_polizas_del_periodo and nombre == "Polizas 11-2026.xlsx"
    assert propias == {"ejercicio": 2026, "periodo": 11}
