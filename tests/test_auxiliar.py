"""Auxiliar de cuentas y conciliación bancaria: reglas, Excel y protecciones. Sin base de datos."""

import datetime

import pandas as pd
import pytest
from openpyxl import load_workbook

import consola
import fabrica_datos_raya as fabrica
from reportes.datasets.auxiliar import (armar_auxiliar, describir_movimientos_sin_afectar, elegir_cuentas,
                                        es_cuenta_completa, limpiar_codigo, revisar_contra_saldos_guardados,
                                        agrupar_cuentas_para_elegir)
from reportes.predefinidos.auxiliar_cuentas import (construir_libro_auxiliar, nombre_de_archivo_de_auxiliar,
                                                    perderia_capturas)
from ui.filtro_auxiliar import FiltroAuxiliar
from ui.nombres_de_archivo import NombresDeArchivo

DESDE, HASTA = datetime.date(2026, 10, 1), datetime.date(2026, 10, 31)
MONEDAS = {1: ("Peso Mexicano", "MXN"), 2: ("Dólar Americano", "USD")}
OPCIONES = {"nombre_empresa": "Empresa Demo SA de CV"}

# Id, Codigo, Nombre, Tipo, CtaMayor, Afectable, IdMoneda
CUENTAS = [
    (1, "10200000", "Bancos", "A", 1, 0, 1),
    (2, "10201001", "Banco Uno", "A", 2, 1, 1),
    (3, "10202001", "Banco Dolares", "A", 2, 1, 2),
    (4, "20500000", "Acreedores", "D", 1, 0, 1),
    (5, "20501001", "Acreedor Uno", "D", 2, 1, 1),
]
RELACIONES = [(1, 2), (1, 3), (4, 5)]
# IdCuenta, Tipo (1 pesos, 4 moneda extranjera), SaldoIni
SALDOS_INICIALES = [(2, 1, 1000.0)]


def _movimiento(id_cuenta, fecha, folio, tipo_movto, importe, clase=1, importe_me=0.0, concepto="Pago",
                guid="", guid_poliza=""):
    return (id_cuenta, pd.Timestamp(fecha), clase, 2, "Egresos", folio, 1, tipo_movto, importe, importe_me,
            "REF", concepto, "Concepto de la poliza", guid, guid_poliza)


COLUMNAS_DE_MOVIMIENTOS = ["IdCuenta", "Fecha", "Clase", "TipoPol", "TipoPoliza", "Folio", "NumMovto", "TipoMovto",
                           "Importe", "ImporteME", "Referencia", "Concepto", "ConceptoPoliza", "GuidMovimiento",
                           "GuidPoliza"]
MOVIMIENTOS = [
    _movimiento(2, "2026-09-15", 1, 0, 500.0),                              # antes del rango
    _movimiento(2, "2026-10-20", 3, 1, 200.0, concepto="", guid_poliza="p3"),
    _movimiento(2, "2026-10-05", 2, 0, 300.0, guid="m2", guid_poliza="p2"),
    _movimiento(2, "2026-10-25", 9, 1, 999.0, clase=2),                     # sin afectar
    _movimiento(3, "2026-10-08", 4, 0, 180.0, importe_me=10.0),
    _movimiento(3, "2026-10-31", 5, 0, 5.0),                                # revaluación: solo pesos
    _movimiento(5, "2026-10-09", 6, 1, 70.0),
]
UUIDS = [("M2", "aaa"), ("m2", "bbb"), ("p2", "zzz"), ("p3", "ccc")]


def _cuentas():
    return pd.DataFrame(CUENTAS, columns=["Id", "Codigo", "Nombre", "Tipo", "CtaMayor", "Afectable", "IdMoneda"])


def _jerarquia():
    return pd.DataFrame(RELACIONES, columns=["IdPadre", "IdHijo"])


def _movimientos():
    return pd.DataFrame(MOVIMIENTOS, columns=COLUMNAS_DE_MOVIMIENTOS)


def _auxiliar(desde="", hasta=""):
    return armar_auxiliar(elegir_cuentas(_cuentas(), _jerarquia(), desde, hasta),
                          pd.DataFrame(SALDOS_INICIALES, columns=["IdCuenta", "Tipo", "SaldoIni"]),
                          _movimientos(), pd.DataFrame(UUIDS, columns=["GuidRef", "UUID"]), DESDE)


def _generar(tmp_path, cuentas=None, **opciones):
    ruta = str(tmp_path / "Auxiliar de bancos.xlsx")
    resultado = construir_libro_auxiliar(cuentas or _auxiliar(), DESDE, HASTA, MONEDAS, ruta, {**OPCIONES, **opciones})
    return ruta, resultado


def test_sin_cuentas_elegidas_salen_los_bancos():
    assert [c.codigo for c in elegir_cuentas(_cuentas(), _jerarquia(), "", "")] == ["10201001", "10202001"]


def test_una_cuenta_de_mayor_incluye_sus_subcuentas():
    assert [c.codigo for c in elegir_cuentas(_cuentas(), _jerarquia(), "20500000", "")] == ["20501001"]


def test_una_cuenta_que_no_existe_se_dice():
    with pytest.raises(ValueError, match="No existe la cuenta"):
        elegir_cuentas(_cuentas(), _jerarquia(), "99900000", "")


def test_los_desplegables_agrupan_por_cuenta_de_mayor_solo_con_movimientos():
    grupos = agrupar_cuentas_para_elegir(_cuentas(), _jerarquia(), {2, 5})
    assert grupos == {"102-00-000  Bancos": ["102-01-001  Banco Uno"],
                      "205-00-000  Acreedores": ["205-01-001  Acreedor Uno"]}
    assert limpiar_codigo("102-01-001  Banco Uno") == "10201001"
    assert es_cuenta_completa("205-01-001") and not es_cuenta_completa("205-0")


class _Combo:
    """Lo mínimo de un desplegable de Tk para probar la lógica sin abrir la ventana."""

    def __init__(self):
        self.valores, self.texto = [], ""

    def __setitem__(self, llave, valor):
        self.valores = list(valor)

    def get(self):
        return self.texto

    def set(self, texto):
        self.texto = texto

    def current(self, indice):
        self.texto = self.valores[indice]


def _panel():
    panel = FiltroAuxiliar()
    panel.auxiliar_grupo_combo, panel.auxiliar_cuenta_combo = _Combo(), _Combo()
    panel._update_default_filename = lambda: None
    panel._cuentas_contables_listas({"102-00-000  Bancos": ["102-01-001  Banco Uno", "102-02-001  Banco Dolares"],
                                     "205-00-000  Acreedores": ["205-01-001  Hugo", "205-01-002  Hugo dos"]})
    return panel


def test_al_elegir_la_cuenta_de_mayor_cambia_el_segundo_desplegable():
    panel = _panel()
    assert panel.auxiliar_cuenta_combo.valores == ["(todas)", "102-01-001  Banco Uno", "102-02-001  Banco Dolares"]
    assert panel._cuentas_de_auxiliar_elegidas() == ("", "")                 # todos los bancos
    panel.auxiliar_grupo_combo.set("205-00-000  Acreedores")
    panel._al_elegir_grupo()
    assert panel.auxiliar_cuenta_combo.valores == ["(todas)", "205-01-001  Hugo", "205-01-002  Hugo dos"]
    assert panel._cuentas_de_auxiliar_elegidas() == ("205-00-000  Acreedores",) * 2
    panel.auxiliar_cuenta_combo.set("205-01-002  Hugo dos")
    assert panel._cuentas_de_auxiliar_elegidas() == ("205-01-002  Hugo dos",) * 2


def test_saldo_inicial_acumula_lo_anterior_y_el_corriente_va_en_orden_de_fecha():
    banco = _auxiliar()[0]
    assert banco.saldo_inicial == 1500.0
    assert [(m.folio, m.saldo) for m in banco.movimientos] == [(2, 1800.0), (3, 1600.0)]
    assert (banco.total_cargos, banco.total_abonos, banco.saldo_final) == (300.0, 200.0, 1600.0)


def test_uuid_del_movimiento_y_si_no_hay_los_de_la_poliza():
    primero, segundo = _auxiliar()[0].movimientos
    assert primero.uuids == "AAA, BBB"
    assert segundo.uuids == "CCC"
    assert segundo.concepto == "Concepto de la poliza"


def test_en_una_cuenta_acreedora_el_abono_sube_el_saldo():
    assert _auxiliar("20501001")[0].saldo_final == 70.0


def test_las_polizas_sin_afectar_no_suman_pero_se_recuerdan():
    elegidas = elegir_cuentas(_cuentas(), _jerarquia(), "", "")
    aviso = describir_movimientos_sin_afectar(elegidas, _movimientos())
    assert "1 movimiento(s)" in aviso[0] and "102-01-001: cargos 0.00, abonos 999.00" in aviso[0]


def test_avisa_si_no_coincide_con_el_saldo_de_contpaqi():
    guardados = pd.DataFrame([(2, 1600.0), (3, 190.0)], columns=["IdCuenta", "Final"])
    avisos = revisar_contra_saldos_guardados(_auxiliar(), guardados)
    assert "102-02-001" in avisos[0] and "102-01-001" not in avisos[0]


def test_hay_una_hoja_de_conciliacion_por_banco_y_se_puede_omitir(tmp_path):
    ruta, resultado = _generar(tmp_path)
    assert load_workbook(ruta).sheetnames == ["Consulta por cuenta", "Auxiliar", "Conc 102-01-001",
                                              "Conc 102-02-001", "Datos consulta"]
    assert resultado.filas_exportadas == 4
    ruta, _ = _generar(tmp_path, con_conciliacion=False, reemplazar=True)
    assert load_workbook(ruta).sheetnames == ["Consulta por cuenta", "Auxiliar", "Datos consulta"]


def _celda(hoja, texto):
    return next(c for fila in hoja.iter_rows() for c in fila if c.value == texto)


def test_no_pisa_una_conciliacion_ya_trabajada(tmp_path):
    ruta, _ = _generar(tmp_path)
    assert not perderia_capturas(ruta)          # recién generado: se puede volver a generar
    libro = load_workbook(ruta)
    hoja = libro["Conc 102-01-001"]
    hoja.cell(row=_celda(hoja, "Saldo según estado de cuenta (captúralo)").row, column=4, value=1600)
    libro.save(ruta)
    assert perderia_capturas(ruta)
    with pytest.raises(ValueError, match="conciliación capturada"):
        _generar(tmp_path)


@pytest.mark.skipif(fabrica.buscar_libreoffice() is None, reason="LibreOffice no está disponible")
def test_las_formulas_concilian_con_partidas_en_transito(tmp_path):
    ruta, _ = _generar(tmp_path)
    libro = load_workbook(ruta)
    hoja = libro["Conc 102-01-001"]
    columna_marca = _celda(hoja, "¿En el estado de cuenta?")
    # El primer movimiento (cargo 300) sí está en el banco; el retiro de 200 sigue en circulación.
    hoja.cell(row=columna_marca.row + 1, column=7, value="Sí")
    # Además el banco cobró 25 de comisión que no está en libros.
    partidas = _celda(hoja, "Tipo").row + 1
    hoja.cell(row=partidas, column=3, value="Cargo no registrado (comisión/IVA)")
    hoja.cell(row=partidas, column=4, value=25)
    fila_banco = _celda(hoja, "Saldo según estado de cuenta (captúralo)").row
    hoja.cell(row=fila_banco, column=4, value=1600 + 200 - 25)
    libro.save(ruta)

    recalculado = load_workbook(fabrica.recalcular_con_libreoffice(ruta, tmp_path / "rec"), data_only=True)
    hoja = recalculado["Conc 102-01-001"]
    assert hoja.cell(row=fila_banco + 2, column=4).value == 200          # retiros en circulación
    assert hoja.cell(row=_celda(hoja, "Resultado").row, column=4).value == "CONCILIADO"
    auxiliar = recalculado["Auxiliar"]
    saldos = [auxiliar.cell(row=f, column=8).value for f in range(1, auxiliar.max_row + 1)
              if auxiliar.cell(row=f, column=4).value == "Totales y saldo final"]
    assert saldos == [1600, 185]


def test_la_conciliacion_en_dolares_usa_dolares_y_omite_la_revaluacion(tmp_path):
    ruta, _ = _generar(tmp_path)
    hoja = load_workbook(ruta)["Conc 102-02-001"]
    assert hoja.cell(row=_celda(hoja, "Saldo según libros al 31/10/2026").row, column=4).value == 10.0
    inicio = _celda(hoja, "¿En el estado de cuenta?").row + 1
    assert (hoja.cell(row=inicio, column=5).value, hoja.cell(row=inicio + 1, column=5).value) == (10, None)


def test_con_una_sola_cuenta_no_hay_consulta(tmp_path):
    ruta, _ = _generar(tmp_path, cuentas=_auxiliar("20501001"))
    assert load_workbook(ruta).sheetnames == ["Auxiliar"]


def test_la_lista_desplegable_trae_las_cuentas_del_auxiliar(tmp_path):
    ruta, _ = _generar(tmp_path)
    libro = load_workbook(ruta)
    hoja = libro["Consulta por cuenta"]
    assert libro.active.title == "Consulta por cuenta"
    assert libro["Datos consulta"].sheet_state == "hidden"
    assert [libro["Datos consulta"].cell(row=f, column=15).value for f in (2, 3)] == [
        "102-01-001  Banco Uno", "102-02-001  Banco Dolares"]
    assert hoja.data_validations.dataValidation[0].formula1 == "'Datos consulta'!$O$2:$O$3"


@pytest.mark.skipif(fabrica.buscar_libreoffice() is None, reason="LibreOffice no está disponible")
def test_al_elegir_otra_cuenta_cambia_la_consulta(tmp_path):
    ruta, _ = _generar(tmp_path)

    def consultar(etiqueta, carpeta):
        libro = load_workbook(ruta)
        hoja = libro["Consulta por cuenta"]
        hoja.cell(row=_celda(hoja, "Cuenta:").row, column=4, value=etiqueta)
        copia = str(tmp_path / f"{carpeta}.xlsx")
        libro.save(copia)
        hoja = load_workbook(fabrica.recalcular_con_libreoffice(copia, tmp_path / carpeta),
                             data_only=True)["Consulta por cuenta"]
        totales = _celda(hoja, "Totales y saldo final").row
        # Saldo final, saldo inicial, y (cargo, abono, saldo) de los dos primeros renglones.
        return (hoja.cell(totales, 8).value, hoja.cell(totales + 1, 8).value,
                [tuple(hoja.cell(totales + n, c).value for c in (6, 7, 8)) for n in (2, 3)],
                hoja.cell(totales, 11).value)

    final, inicial, renglones, extranjero = consultar("102-01-001  Banco Uno", "uno")
    assert (final, inicial) == (1600, 1500)
    assert [tuple(v or None for v in r) for r in renglones] == [(300, None, 1800), (None, 200, 1600)]
    assert not extranjero
    final, inicial, renglones, extranjero = consultar("102-02-001  Banco Dolares", "dolares")
    assert (final, inicial, extranjero) == (185, 0, 10)


@pytest.mark.skipif(fabrica.buscar_libreoffice() is None, reason="LibreOffice no está disponible")
def test_la_consulta_muestra_el_uuid_tambien_sin_cuentas_en_dolares(tmp_path):
    solo_pesos = [c for c in _auxiliar() if not c.datos.en_moneda_extranjera] + _auxiliar("20501001")
    ruta, _ = _generar(tmp_path, cuentas=solo_pesos)
    hoja = load_workbook(fabrica.recalcular_con_libreoffice(ruta, tmp_path / "rec"),
                         data_only=True)["Consulta por cuenta"]
    encabezado = _celda(hoja, "UUID")
    assert hoja.cell(encabezado.row + 3, encabezado.column).value == "AAA, BBB"
    assert hoja.cell(encabezado.row + 3, 4).value == "Pago"


@pytest.mark.parametrize("cuentas, nombre", [
    (("", ""), "Auxiliar de bancos 01-10-2026 al 31-10-2026.xlsx"),
    (("205-01-001  Uno", ""), "Auxiliar 205-01-001 01-10-2026 al 31-10-2026.xlsx"),
    (("205-01-001", "205-01-002"), "Auxiliar 205-01-001 a 205-01-002 01-10-2026 al 31-10-2026.xlsx"),
])
def test_nombre_de_archivo_sugerido(cuentas, nombre):
    assert nombre_de_archivo_de_auxiliar(*cuentas, DESDE, HASTA) == nombre
    assert NombresDeArchivo._es_nombre_sugerido(nombre)


def test_un_nombre_que_puso_svei_no_se_reemplaza():
    assert not NombresDeArchivo._es_nombre_sugerido("Auxiliar para Hugo.xlsx")


def test_la_consola_acepta_el_auxiliar():
    argumentos = consola.leer_argumentos(["auxiliar", "--del", "01/10/2026", "--al", "31/10/2026", "--salida", "x"])
    assert (argumentos.fecha_desde, argumentos.fecha_hasta, argumentos.cuenta_inicial) == (DESDE, HASTA, "")
    generador, nombre, opciones = consola.preparar_auxiliar(argumentos)
    assert nombre == "Auxiliar de bancos 01-10-2026 al 31-10-2026.xlsx" and opciones["con_conciliacion"]
