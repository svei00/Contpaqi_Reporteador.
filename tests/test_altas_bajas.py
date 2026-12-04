import contextlib
import datetime
import re

import pandas as pd
import pytest
from openpyxl import load_workbook

import fabrica_datos_raya as fabrica
from mapeo_esquema.mapeo_columnas import EsquemaIncompletoError, EsquemaNominas
from reportes.datasets.fechas_laborales import (
    calcular_antiguedad, construir_consulta_fechas_laborales, convertir_a_fecha, formatear_antiguedad,
    normalizar_fechas_contpaqi, sumar_anios)
from reportes.predefinidos import altas_bajas
from reportes.predefinidos.altas_bajas import (
    construir_libro_altas_bajas, construir_movimientos_de_personal, rango_del_mes_anterior, resolver_rango_de_fechas)

NOVIEMBRE = (datetime.date(2026, 11, 1), datetime.date(2026, 11, 30))
HOY = datetime.date(2026, 12, 3)


def _movimientos(tipo="ambas", rango=NOVIEMBRE, fechas=None, **extra):
    return construir_movimientos_de_personal(
        fabrica.construir_empleados_con_alta_falsos(),
        fabrica.construir_fechas_laborales_falsas() if fechas is None else fechas,
        rango[0], rango[1], tipo, hoy=HOY, **extra)


def _construir(tmp_path, rango=NOVIEMBRE, nombre="altas_bajas.xlsx", fechas=None, hay_fecha_de_baja=True, **opciones):
    ruta = tmp_path / nombre
    opciones.setdefault("nombre_empresa", "Empresa Demo SA de CV")
    resultado = construir_libro_altas_bajas(
        fabrica.construir_empleados_con_alta_falsos(),
        fabrica.construir_fechas_laborales_falsas() if fechas is None else fechas,
        rango[0], rango[1], str(ruta), opciones, hay_fecha_de_baja)
    return ruta, resultado


# ───────────── fechas y antigüedad ─────────────
def test_rango_por_omision_es_el_mes_anterior_completo():
    assert rango_del_mes_anterior(datetime.date(2026, 12, 3)) == (datetime.date(2026, 11, 1), datetime.date(2026, 11, 30))
    assert rango_del_mes_anterior(datetime.date(2026, 1, 15)) == (datetime.date(2025, 12, 1), datetime.date(2025, 12, 31))
    assert rango_del_mes_anterior(datetime.date(2028, 3, 1)) == (datetime.date(2028, 2, 1), datetime.date(2028, 2, 29))
    assert resolver_rango_de_fechas({}, HOY) == NOVIEMBRE
    assert resolver_rango_de_fechas({"fecha_desde": "05/11/2026"}, HOY) == (datetime.date(2026, 11, 5), datetime.date(2026, 11, 30))


def test_convertir_a_fecha_acepta_varios_formatos_y_rechaza_basura():
    esperada = datetime.date(2026, 11, 5)
    for valor in (esperada, datetime.datetime(2026, 11, 5, 8, 0), pd.Timestamp("2026-11-05"), "2026-11-05",
                  "2026-11-05 00:00:00", "05/11/2026", "5/11/2026"):
        assert convertir_a_fecha(valor) == esperada
    with pytest.raises(ValueError, match="No se entiende la fecha"):
        convertir_a_fecha("ayer")
    with pytest.raises(ValueError, match="es posterior a la final"):
        resolver_rango_de_fechas({"fecha_desde": "2026-12-01", "fecha_hasta": "2026-11-01"}, HOY)


def test_calculo_de_antiguedad_en_anios_y_dias():
    assert calcular_antiguedad(datetime.date(2020, 3, 15), datetime.date(2026, 12, 4)) == (6, 264)
    assert calcular_antiguedad(datetime.date(2020, 3, 15), datetime.date(2026, 3, 15)) == (6, 0)    # el día del aniversario
    assert calcular_antiguedad(datetime.date(2020, 3, 15), datetime.date(2026, 3, 14)) == (5, 364)  # un día antes
    assert calcular_antiguedad(datetime.date(2026, 12, 1), datetime.date(2026, 11, 1)) == (0, 0)    # corte antes del ingreso
    assert calcular_antiguedad(datetime.date(2020, 2, 29), datetime.date(2021, 2, 28)) == (1, 0)    # 29-feb cae el 28-feb
    assert sumar_anios(datetime.date(2020, 2, 29), 1) == datetime.date(2021, 2, 28)
    assert formatear_antiguedad(1, 1) == "1 año, 1 día" and formatear_antiguedad(0, 12) == "0 años, 12 días"


def test_fechas_vacias_de_contpaqi_quedan_como_nat():
    serie = pd.Series(["1899-12-30", "1900-01-01", None, "texto", "2026-11-05", pd.Timestamp("2020-01-01")])
    normalizada = normalizar_fechas_contpaqi(serie)
    assert normalizada.isna().tolist() == [True, True, True, True, False, False]


# ───────────── detección de movimientos ─────────────
def test_altas_y_bajas_dentro_del_rango_ordenadas_por_fecha():
    movimientos = _movimientos()
    assert list(zip(movimientos["Codigo"], movimientos["TipoMovimiento"])) == [
        ("T02", "Reingreso"), ("A02", "Alta"), ("A03", "Baja"), ("T01", "Alta"), ("T01", "Baja")]
    assert movimientos["FechaMovimiento"].tolist() == [pd.Timestamp(f) for f in (
        "2026-11-05", "2026-11-10", "2026-11-20", "2026-11-25", "2026-11-30")]


def test_filtro_altas_bajas_o_ambas():
    assert list(_movimientos("altas")["TipoMovimiento"]) == ["Reingreso", "Alta", "Alta"]
    assert list(_movimientos("bajas")["TipoMovimiento"]) == ["Baja", "Baja"]
    assert len(_movimientos("ambas")) == 5


def test_los_limites_del_rango_son_inclusivos():
    assert list(_movimientos(rango=(datetime.date(2026, 11, 10), datetime.date(2026, 11, 10)))["Codigo"]) == ["A02"]
    assert list(_movimientos(rango=(datetime.date(2026, 11, 20), datetime.date(2026, 11, 20)))["Codigo"]) == ["A03"]
    assert _movimientos(rango=(datetime.date(2026, 10, 1), datetime.date(2026, 10, 31))).empty


def test_antiguedad_de_baja_al_dia_de_la_baja_y_de_alta_al_corte():
    movimientos = _movimientos().set_index(["Codigo", "TipoMovimiento"])
    assert movimientos.at[("A03", "Baja"), "Antiguedad"] == "7 años, 323 días"       # 2019-01-01 a 2026-11-20
    assert movimientos.at[("A02", "Alta"), "Antiguedad"] == "0 años, 20 días"        # 2026-11-10 al corte (30-nov)
    assert movimientos.at[("T01", "Baja"), "Antiguedad"] == "0 años, 5 días"         # 25-nov a 30-nov


def test_el_corte_de_antiguedad_nunca_es_futuro():
    # hoy = 3-dic-2026 y el rango llega hasta junio de 2027: la antigüedad se calcula a "hoy", no a junio.
    reingreso = construir_movimientos_de_personal(
        fabrica.construir_empleados_con_alta_falsos(), fabrica.construir_fechas_laborales_falsas(),
        datetime.date(2026, 11, 1), datetime.date(2027, 6, 30), "altas", hoy=HOY).set_index("Codigo")
    assert reingreso.at["A02", "Antiguedad"] == "0 años, 23 días"      # 10-nov al 3-dic (hoy), no al 30-jun


def test_sin_columna_de_fecha_de_baja_se_usa_el_estado_y_se_avisa():
    sin_fechas_de_baja = fabrica.construir_fechas_laborales_falsas().assign(FechaBaja=pd.NaT)
    movimientos = _movimientos("bajas", fechas=sin_fechas_de_baja, hay_fecha_de_baja=False)
    assert list(movimientos["TipoMovimiento"]) == ["Baja (sin fecha)", "Baja (sin fecha)"]
    assert set(movimientos["Codigo"]) == {"A03", "T01"} and movimientos["FechaMovimiento"].isna().all()
    ruta_aviso = _construir_con_aviso(sin_fechas_de_baja)
    assert any("no trae una columna de fecha de baja" in a for a in ruta_aviso.advertencias)


def _construir_con_aviso(fechas):
    import tempfile
    from pathlib import Path
    with tempfile.TemporaryDirectory() as carpeta:
        return _construir(Path(carpeta), fechas=fechas, hay_fecha_de_baja=False, tipo_movimiento="bajas")[1]


def test_inactivo_sin_fecha_de_baja_con_columna_presente_solo_avisa(tmp_path):
    fechas = fabrica.construir_fechas_laborales_falsas()
    fechas.loc[fechas["IdEmpleado"] == 3, "FechaBaja"] = pd.NaT       # inactivo, pero sin fecha capturada
    movimientos = _movimientos("bajas", fechas=fechas)
    assert list(movimientos["Codigo"]) == ["T01"]
    _, resultado = _construir(tmp_path, fechas=fechas, tipo_movimiento="bajas")
    assert any("1 empleado(s) inactivo(s) no tienen fecha de baja" in a for a in resultado.advertencias)


def test_reingreso_anterior_al_alta_no_cuenta_como_movimiento():
    fechas = fabrica.construir_fechas_laborales_falsas()
    fechas.loc[fechas["IdEmpleado"] == 5, "FechaReingreso"] = pd.Timestamp("2020-01-01")  # antes de su alta (2021)
    assert "T02" not in list(_movimientos(fechas=fechas)["Codigo"])


# ───────────── el libro ─────────────
def test_hoja_columnas_filas_y_conteos(tmp_path):
    ruta, resultado = _construir(tmp_path)
    hoja = load_workbook(ruta)["Altas y bajas"]
    assert [c.value for c in hoja[6]] == [
        "Código", "Nombre", "NSS", "RFC", "Departamento", "Fecha de alta", "Fecha de baja", "Salario diario", "SDI",
        "Tipo de movimiento", "Fecha del movimiento", "Antigüedad"]
    assert hoja["A7"].value == "T02" and hoja["J7"].value == "Reingreso"
    assert hoja["F7"].number_format == "dd/mm/yyyy" and hoja["F7"].value == datetime.datetime(2021, 6, 1)
    assert hoja["C7"].value.count("-") == 4                                  # NSS con guiones 2-2-2-4-1
    assert hoja["B12"].value == "TOTAL — 5 movimientos"
    assert [hoja[f"B{f}"].value for f in (14, 15, 16)] == ["Altas:", "Reingresos:", "Bajas:"]
    assert hoja["C14"].value == '=COUNTIF(J7:J11,"Alta")'
    assert hoja.freeze_panes == "C7" and hoja.auto_filter.ref == "A6:L11"
    assert resultado.filas_exportadas == 5 and resultado.trabajadores == 4
    assert "Altas: 2 · Reingresos: 1 · Bajas: 2" in resultado.resumen
    assert hoja["A3"].value == "Del 01/Nov/2026 al 30/Nov/2026"


def test_rango_sin_movimientos_genera_archivo_vacio_con_aviso(tmp_path):
    ruta, resultado = _construir(tmp_path, rango=(datetime.date(2026, 10, 1), datetime.date(2026, 10, 31)))
    hoja = load_workbook(ruta)["Altas y bajas"]
    assert resultado.filas_exportadas == 0 and hoja["B7"].value == "TOTAL — 0 movimientos"
    assert any("No hay movimientos de personal" in a for a in resultado.advertencias)


def test_tipo_de_movimiento_invalido(tmp_path):
    with pytest.raises(ValueError, match="'tipo_movimiento' debe ser"):
        _construir(tmp_path, tipo_movimiento="todas")


@pytest.mark.skipif(fabrica.buscar_libreoffice() is None, reason="LibreOffice no está disponible")
def test_conteos_recalculados(tmp_path):
    ruta, _ = _construir(tmp_path)
    hoja = load_workbook(fabrica.recalcular_con_libreoffice(ruta, tmp_path / "rec"), data_only=True)["Altas y bajas"]
    assert (hoja["C14"].value, hoja["C15"].value, hoja["C16"].value) == (2, 1, 2)


# ───────────── logo ─────────────
def test_encabezado_con_y_sin_logo(tmp_path):
    ruta, _ = _construir(tmp_path)
    hoja = load_workbook(ruta).active
    assert hoja["A1"].value == "Empresa Demo SA de CV" and len(hoja._images) == 0
    (tmp_path / "l").mkdir()
    ruta_logo, _ = _construir(tmp_path / "l", ruta_logo=fabrica.crear_logo_png(tmp_path / "logo.png"))
    hoja = load_workbook(ruta_logo).active
    assert len(hoja._images) == 1
    fabrica.comprobar_texto_junto_al_logo(hoja, "Empresa Demo SA de CV")


# ───────────── SQL y generador ─────────────
def _esquema(columnas):
    return EsquemaNominas.desde_catalogo({"nom10001": ["idempleado", "codigoempleado"] + columnas})


def test_consulta_de_fechas_usa_candidatos_y_nulos_si_faltan():
    sql = construir_consulta_fechas_laborales(_esquema(["fechaingreso", "fechabaja", "estadoempleado"]))
    assert "E.[fechaingreso]" in sql and "E.[fechabaja]" in sql
    assert re.search(r"NULL\s+AS FechaReingreso", sql)             # la columna no existe: sale NULL
    assert "IN ('A', 'R')" in sql
    sin_estado = construir_consulta_fechas_laborales(_esquema(["fechaalta"]))
    assert re.search(r"NULL\s+AS EsActivo", sin_estado) and re.search(r"NULL\s+AS Estado", sin_estado)


def test_generador_exige_fecha_de_alta(tmp_path, monkeypatch):
    @contextlib.contextmanager
    def conexion_sin_alta(datos, bd):
        yield None, _esquema(["fechabaja"])

    monkeypatch.setattr(altas_bajas, "conexion_con_esquema", conexion_sin_alta)
    with pytest.raises(EsquemaIncompletoError, match="fecha de alta.*diagnostico_esquema"):
        altas_bajas.generar_altas_bajas(None, "ctDEMO", str(tmp_path / "x.xlsx"), {})


def test_generador_con_esquema_sin_fecha_de_baja_avisa(tmp_path, monkeypatch):
    @contextlib.contextmanager
    def conexion_falsa(datos, bd):
        yield None, _esquema(["fechaalta", "estadoempleado"])

    monkeypatch.setattr(altas_bajas, "conexion_con_esquema", conexion_falsa)
    monkeypatch.setattr(altas_bajas, "consultar_empleados", lambda *a, **k: fabrica.construir_empleados_con_alta_falsos())
    monkeypatch.setattr(altas_bajas, "consultar_fechas_laborales",
                        lambda *a: fabrica.construir_fechas_laborales_falsas().assign(FechaBaja=pd.NaT))
    monkeypatch.setattr(altas_bajas, "nombre_de_empresa_para_encabezado", lambda c, bd, o: "Empresa Desde BD")
    resultado = altas_bajas.generar_altas_bajas(
        None, "ctDEMO", str(tmp_path / "g.xlsx"), {"fecha_desde": "2026-11-01", "fecha_hasta": "2026-11-30"})
    assert any("no trae una columna de fecha de baja" in a for a in resultado.advertencias)
    assert load_workbook(tmp_path / "g.xlsx").active["A1"].value == "Empresa Desde BD"
