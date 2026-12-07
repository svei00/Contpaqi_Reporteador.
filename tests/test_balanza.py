"""Balanza de comprobación: reglas, acomodo igual al de CONTPAQi y comparación. Sin base de datos."""

import datetime

import pandas as pd
import pytest
from openpyxl import Workbook, load_workbook

import consola
import fabrica_datos_raya as fabrica
from reportes.datasets.balanza import armar_renglones, calcular_sumas_iguales, revisar_cuadre
from reportes.datasets.comparar_balanza import comparar_balanzas, leer_balanza_de_excel
from reportes.datasets.saldos_contables import PeriodoContable, calcular_fecha_de_corte
from reportes.predefinidos.balanza_comprobacion import (TEXTO_DE_COINCIDENCIA, construir_libro_balanza,
                                                        nombre_de_archivo_de_balanza)

PERIODO = PeriodoContable(2026, 10, datetime.date(2026, 10, 31))
OPCIONES = {"nombre_empresa": "Empresa Demo SA de CV"}

# Id, Codigo, Nombre, Tipo, CtaMayor, Afectable
CUENTAS = [
    (1, "_GLOBAL", "Agrupador", "A", 3, 0),
    (2, "10000000", "Activo", "A", 3, 0),
    (3, "10100000", "Caja", "A", 1, 0),
    (4, "10101000", "Caja chica", "A", 2, 1),
    (5, "20000000", "Pasivo", "D", 3, 0),
    (6, "20100000", "Proveedores", "D", 2, 1),
    (7, "10002000", "Activo a largo plazo", "A", 3, 0),
    (8, "15400000", "Automóviles", "A", 2, 1),
    (9, "30000000", "Sin movimientos", "E", 2, 1),
    (10, "10001000", "Activo a corto plazo", "A", 3, 0),
]
RELACIONES = [(1, 2), (2, 10), (10, 3), (3, 4), (2, 7), (7, 8), (1, 5), (5, 6), (1, 9)]
# IdCuenta, Inicial, Cargos, Abonos, Final
SALDOS = [
    (2, 300.0, 50.0, 20.0, 330.0), (3, 100.0, 50.0, 20.0, 130.0), (4, 100.0, 50.0, 20.0, 130.0),
    (5, 300.0, 20.0, 50.0, 330.0), (6, 300.0, 20.0, 50.0, 330.0),
    (7, 200.0, 0.0, 0.0, 200.0), (8, 200.0, 0.0, 0.0, 200.0), (9, 0.0, 0.0, 0.0, 0.0),
    (10, 100.0, 50.0, 20.0, 130.0),
]


def _renglones(saldos=SALDOS):
    return armar_renglones(
        pd.DataFrame(CUENTAS, columns=["Id", "Codigo", "Nombre", "Tipo", "CtaMayor", "Afectable"]),
        pd.DataFrame(RELACIONES, columns=["IdPadre", "IdHijo"]),
        pd.DataFrame(saldos, columns=["IdCuenta", "Inicial", "Cargos", "Abonos", "Final"]))


def _generar(ruta, **extra):
    return construir_libro_balanza(_renglones(), PERIODO, (70.0, 70.0), str(ruta), {**OPCIONES, **extra})


def _como_contpaqi(ruta):
    """Una referencia 'de CONTPAQi': nuestra hoja 1 sola, sin la hoja que nos delata."""
    _generar(ruta)
    libro = load_workbook(ruta)
    del libro[libro.sheetnames[1]]
    libro.save(ruta)
    return ruta


def test_orden_por_jerarquia_niveles_y_cuentas_en_cero():
    renglones = _renglones()
    assert [r.cuenta for r in renglones] == [
        "100-00-000", "100-01-000", "101-00-000", "101-01-000", "100-02-000", "154-00-000", "200-00-000",
        "201-00-000"]
    assert [r.nivel for r in renglones] == [1, 2, 3, 4, 2, 3, 1, 2]
    assert [r.es_de_mayor for r in renglones] == [False, False, True, False, False, False, False, False]


def test_naturaleza_y_sumas_solo_de_afectables():
    renglones = _renglones()
    proveedores = renglones[-1]
    assert proveedores.importes() == (None, 300.0, 20.0, 50.0, None, 330.0)
    assert calcular_sumas_iguales(renglones) == {
        "inicial_deudor": 300.0, "inicial_acreedor": 300.0, "cargos": 70.0, "abonos": 70.0,
        "actual_deudor": 330.0, "actual_acreedor": 330.0}
    assert revisar_cuadre(renglones, (70.0, 70.0)) == []


def test_avisa_si_no_cuadra_o_los_saldos_no_estan_al_dia():
    descuadrada = [fila if fila[0] != 6 else (6, 300.0, 20.0, 51.0, 331.0) for fila in SALDOS]
    avisos = " ".join(revisar_cuadre(_renglones(descuadrada), (70.0, 70.0)))
    assert "NO cuadran los cargos y abonos" in avisos and "no coinciden con las pólizas" in avisos


def test_hoja_1_con_el_acomodo_de_contpaqi(tmp_path):
    ruta = tmp_path / "balanza.xlsx"
    resultado = _generar(ruta)
    hoja = load_workbook(ruta).worksheets[0]
    filas = [list(f) for f in hoja.iter_rows(values_only=True)]
    assert resultado.filas_exportadas == 8 and resultado.advertencias == []
    assert filas[0][0] == "CONTPAQ i" and filas[0][3] == "Empresa Demo SA de CV"
    assert filas[1][0] == "Balanza de comprobación al 31/Oct/2026"
    assert filas[4][:4] == ["C u e n t a", "N o m b r e", "Saldos", "Iniciales"]
    assert filas[5][2:] == ["Deudor", "Acreedor", "Cargos", "Abonos", "Deudor", "Acreedor"]
    assert filas[7] == ["100-00-000", "Activo", 300.0, " ", 50.0, 20.0, 330.0, " "]
    assert filas[-2][1:] == ["Sumas Iguales: ", 300.0, None, 70.0, 70.0, 330.0, None]
    assert filas[-1][3] == 300.0 and filas[-1][7] == 330.0
    assert hoja["A10"].font.b and not hoja["A9"].font.b


def test_la_lee_igual_que_el_importador_de_xml(tmp_path):
    """El importador usa pandas sobre la primera hoja y toma las filas con cuenta NNN-NN-NNN."""
    ruta = tmp_path / "balanza.xlsx"
    _generar(ruta)
    tabla = pd.read_excel(ruta, header=None)
    assert int(tabla[0].astype(str).str.fullmatch(r"\d{3}-\d{2}-\d{3}").sum()) == 8
    assert "al 31/Oct/2026" in str(tabla.iloc[1, 0])


def test_coincide_con_la_referencia_y_detecta_diferencias(tmp_path):
    referencia = _como_contpaqi(tmp_path / "de_contpaqi.xlsx")
    assert comparar_balanzas(_renglones(), "31/Oct/2026", leer_balanza_de_excel(referencia)) == []
    resultado = _generar(tmp_path / "salida.xlsx", ruta_comparar=str(referencia))
    assert any(TEXTO_DE_COINCIDENCIA in linea for linea in resultado.resumen)

    cambiada = [fila if fila[0] != 4 else (4, 100.0, 50.0, 20.0, 130.01) for fila in SALDOS]
    diferencias = comparar_balanzas(_renglones(cambiada), "31/Oct/2026", leer_balanza_de_excel(referencia))
    assert any(d.startswith("101-01-000 saldo actual deudor") for d in diferencias)
    otro_corte = comparar_balanzas(_renglones(), "30/Sep/2026", leer_balanza_de_excel(referencia))
    assert "cortado al 31/Oct/2026" in otro_corte[0]


def test_no_pisa_sin_permiso_un_archivo_ajeno(tmp_path):
    ruta = tmp_path / "Balanza de Comprobacion 10-2026.xlsx"
    ajeno = Workbook()
    ajeno.active["A1"] = "lo que exportó CONTPAQi"
    ajeno.save(ruta)
    with pytest.raises(ValueError, match="no lo generó este programa"):
        _generar(ruta)
    assert load_workbook(ruta).active["A1"].value == "lo que exportó CONTPAQi"
    _generar(ruta, reemplazar=True)
    _generar(ruta)  # el nuestro sí se puede volver a generar encima


def test_no_acepta_compararse_contra_una_balanza_propia(tmp_path):
    ruta = tmp_path / "nuestra.xlsx"
    _generar(ruta)
    with pytest.raises(ValueError, match="lo generó este programa"):
        _generar(tmp_path / "otra.xlsx", ruta_comparar=str(ruta))


def test_nombre_de_archivo():
    assert nombre_de_archivo_de_balanza(2026, 9) == "Balanza de Comprobacion 09-2026.xlsx"


def test_la_consola_explica_que_falta_un_acceso_guardado(tmp_path, monkeypatch, capsys):
    monkeypatch.setenv("CONTPAQI_PERFILES_RUTA", str(tmp_path / "profiles.json"))
    codigo = consola.main(["balanza", "--ejercicio", "2026", "--periodo", "10", "--salida", str(tmp_path)])
    assert codigo == consola.SALIDA_ERROR
    assert "No hay un acceso guardado" in capsys.readouterr().err


def test_la_consola_rechaza_un_periodo_fuera_de_rango():
    with pytest.raises(SystemExit) as salida:
        consola.leer_argumentos(["balanza", "--ejercicio", "2026", "--periodo", "13", "--salida", "x"])
    assert salida.value.code == 2


@pytest.mark.skipif(fabrica.buscar_libreoffice() is None, reason="LibreOffice no está disponible")
def test_las_formulas_de_la_hoja_de_presentacion_suman_solo_afectables(tmp_path):
    ruta = tmp_path / "balanza.xlsx"
    _generar(ruta)
    recalculado = load_workbook(fabrica.recalcular_con_libreoffice(ruta, tmp_path / "recalculado"), data_only=True)
    ultima = list(recalculado.worksheets[1].iter_rows(values_only=True))[-1]
    assert list(ultima[1:8]) == ["Sumas iguales", 300, 300, 70, 70, 330, 330]


def test_avisa_si_un_saldo_no_se_arrastro_aunque_las_sumas_cuadren():
    """Dos cuentas con el saldo final perdido en ambos lados: los totales siguen cuadrando."""
    perdidos = {8: (8, 200.0, 0.0, 0.0, 0.0), 6: (6, 300.0, 20.0, 50.0, 130.0)}
    avisos = revisar_cuadre(_renglones([perdidos.get(fila[0], fila) for fila in SALDOS]), (70.0, 70.0))
    assert len(avisos) == 1 and "154-00-000" in avisos[0] and "201-00-000" in avisos[0]


@pytest.mark.parametrize("periodos, periodo, inicios, esperado", [
    (12, 10, {"FecIniPer11": "2026-11-01"}, datetime.date(2026, 10, 31)),
    (12, 12, {}, datetime.date(2026, 12, 31)),
    (13, 12, {"FecIniPer13": "2026-12-31"}, datetime.date(2026, 12, 31)),   # 13 = periodo de ajustes
])
def test_fecha_de_corte(periodos, periodo, inicios, esperado):
    fila = {"Periodos": periodos, "FecFinEje": "2026-12-31", **inicios}
    assert calcular_fecha_de_corte(fila, periodo) == esperado


def test_nunca_pisa_el_excel_con_el_que_se_compara(tmp_path):
    referencia = _como_contpaqi(tmp_path / "Balanza de Comprobacion 10-2026.xlsx")
    antes = referencia.read_bytes()
    escrita_distinto = str(referencia).replace("\\", "/").upper()
    with pytest.raises(ValueError, match="se perdería el de CONTPAQi"):
        _generar(referencia, ruta_comparar=escrita_distinto, reemplazar=True)
    assert referencia.read_bytes() == antes


def test_las_polizas_sin_afectar_se_recuerdan_sin_poner_en_duda_la_balanza(tmp_path):
    ruta = tmp_path / "balanza.xlsx"
    resultado = construir_libro_balanza(_renglones(), PERIODO, (70.0, 70.0), str(ruta), dict(OPCIONES),
                                        [(9, 1, 100.0), (10, 2, 50.5)])
    assert resultado.advertencias == []
    assert "Hay 3 póliza(s) SIN AFECTAR" in resultado.pendientes[0]
    assert "Septiembre: 1" in resultado.pendientes[0] and "Octubre: 2 con cargos por 50.50" in resultado.pendientes[0]
    libro = load_workbook(ruta)
    textos = [str(c.value) for fila in libro.worksheets[1].iter_rows(max_row=5) for c in fila if c.value]
    assert any("SIN AFECTAR" in t for t in textos)
    # La hoja que lee el importador queda igual que la de CONTPAQi.
    assert not any("SIN AFECTAR" in str(c.value) for fila in libro.worksheets[0].iter_rows() for c in fila)
