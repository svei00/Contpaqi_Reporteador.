import contextlib
import datetime

import pandas as pd
import pytest
from openpyxl import load_workbook

import fabrica_datos_raya as fabrica
from mapeo_esquema.mapeo_columnas import EsquemaIncompletoError, EsquemaNominas
from reportes.predefinidos import provision_aguinaldo_vacaciones as provision
from reportes.predefinidos.provision_aguinaldo_vacaciones import (
    calcular_provision_de_trabajador, calcular_totales_de_provision, construir_libro_provision_aguinaldo_vacaciones,
    dias_de_vacaciones_lft, redondear_a_centavos, seleccionar_trabajadores_a_provisionar)

SIN_LIBREOFFICE = fabrica.buscar_libreoffice() is None
CORTE = datetime.date(2026, 12, 31)
PRIMERA_FILA = 13         # el encabezado de la tabla está en la fila 12 (arriba van los parámetros)


def _construir(tmp_path, nombre="provision.xlsx", fechas=None, empleados=None, **opciones):
    ruta = tmp_path / nombre
    opciones.setdefault("nombre_empresa", "Empresa Demo SA de CV")
    opciones.setdefault("fecha_corte", "31/12/2026")
    resultado = construir_libro_provision_aguinaldo_vacaciones(
        fabrica.construir_empleados_con_alta_falsos() if empleados is None else empleados,
        fabrica.construir_fechas_laborales_falsas() if fechas is None else fechas, str(ruta), opciones)
    return ruta, resultado


def _filas_por_codigo(hoja, ultima=40):
    return {hoja.cell(row=f, column=1).value: f for f in range(PRIMERA_FILA, ultima) if hoja.cell(row=f, column=1).value}


# ───────────── tabla LFT 2023 ─────────────
@pytest.mark.parametrize("anio_de_servicio, dias", [
    (1, 12), (2, 14), (3, 16), (4, 18), (5, 20),                  # +2 por año hasta 20
    (6, 22), (7, 22), (10, 22),                                   # 6 a 10 = 22
    (11, 24), (15, 24), (16, 26), (20, 26), (21, 28), (25, 28), (26, 30), (30, 30), (31, 32)])  # +2 cada 5 años
def test_tabla_lft_2023(anio_de_servicio, dias):
    assert dias_de_vacaciones_lft(anio_de_servicio) == dias


def test_lft_antes_del_primer_anio_es_cero():
    assert dias_de_vacaciones_lft(0) == 0 and dias_de_vacaciones_lft(-3) == 0


# ───────────── cálculo (espejo de las fórmulas) ─────────────
def test_redondeo_de_excel_es_mitad_hacia_arriba():
    assert redondear_a_centavos(109.2775) == 109.28 and redondear_a_centavos(0.125) == 0.13
    assert redondear_a_centavos(2.5) == 2.5 and redondear_a_centavos(6120.0) == 6120.0


def test_trabajador_de_ingreso_a_inicio_de_anio_tiene_aguinaldo_y_vacaciones_completos():
    calculo = calcular_provision_de_trabajador(datetime.date(2026, 1, 1), 408.0, CORTE, 15, 25)
    assert (calculo.anios_cumplidos, calculo.dias_trabajados_en_el_anio) == (0, 365)
    assert calculo.aguinaldo == 6120.00                                  # 15 días x 408
    assert (calculo.dias_de_vacaciones, calculo.dias_desde_el_aniversario) == (12, 365)
    assert calculo.vacaciones == 4896.00 and calculo.prima_vacacional == 1224.00
    assert calculo.total == 12240.00


def test_trabajador_con_un_aniversario_reciente():
    calculo = calcular_provision_de_trabajador(datetime.date(2025, 12, 4), 407.0, CORTE, 15, 25)
    assert calculo.anios_cumplidos == 1 and calculo.dias_de_vacaciones == 14   # ya está en su 2.º año de servicio
    assert calculo.dias_desde_el_aniversario == 28                             # del 4 al 31 de dic, inclusive
    assert calculo.aguinaldo == 6105.00
    assert calculo.vacaciones == 437.11 and calculo.prima_vacacional == 109.28


def test_trabajador_que_ingreso_a_mitad_de_anio_es_proporcional():
    calculo = calcular_provision_de_trabajador(datetime.date(2026, 11, 10), 402.0, datetime.date(2026, 12, 4), 15, 25)
    assert calculo.dias_trabajados_en_el_anio == 25                             # 10-nov a 4-dic, inclusive
    assert calculo.aguinaldo == redondear_a_centavos(15 * 25 / 365 * 402)
    assert calculo.dias_de_vacaciones == 12 and calculo.dias_desde_el_aniversario == 25


def test_el_dia_del_aniversario_ya_cuenta_el_nuevo_anio_de_servicio():
    ingreso = datetime.date(2020, 3, 15)
    antes = calcular_provision_de_trabajador(ingreso, 400.0, datetime.date(2026, 3, 14), 15, 25)
    ese_dia = calcular_provision_de_trabajador(ingreso, 400.0, datetime.date(2026, 3, 15), 15, 25)
    assert (antes.anios_cumplidos, antes.dias_de_vacaciones) == (5, 22) and antes.dias_desde_el_aniversario == 365
    assert (ese_dia.anios_cumplidos, ese_dia.dias_de_vacaciones) == (6, 22) and ese_dia.dias_desde_el_aniversario == 1


def test_parametros_distintos_cambian_el_resultado_proporcionalmente():
    base = calcular_provision_de_trabajador(datetime.date(2025, 12, 4), 407.0, CORTE, 15, 25)
    doble = calcular_provision_de_trabajador(datetime.date(2025, 12, 4), 407.0, CORTE, 30, 50)
    assert doble.aguinaldo == 2 * base.aguinaldo and doble.vacaciones == base.vacaciones
    assert doble.prima_vacacional == redondear_a_centavos(base.vacaciones * 0.5)


def test_corte_anterior_al_ingreso_da_cero():
    calculo = calcular_provision_de_trabajador(datetime.date(2026, 11, 10), 402.0, datetime.date(2026, 6, 30), 15, 25)
    assert calculo.total == 0 and calculo.dias_trabajados_en_el_anio == 0


# ───────────── quién entra a la provisión ─────────────
def test_solo_activos_con_ingreso_valido():
    elegidos, advertencias = seleccionar_trabajadores_a_provisionar(
        fabrica.construir_empleados_con_alta_falsos(), fabrica.construir_fechas_laborales_falsas(), CORTE)
    assert list(elegidos["Codigo"]) == ["A01", "A02", "N01", "T02", "T03", "T04"]   # sin los inactivos A03 y T01
    assert advertencias == []


def test_trabajadores_sin_ingreso_o_posteriores_al_corte_se_avisan():
    fechas = fabrica.construir_fechas_laborales_falsas()
    fechas.loc[fechas["IdEmpleado"] == 6, "FechaAlta"] = pd.NaT
    elegidos, advertencias = seleccionar_trabajadores_a_provisionar(
        fabrica.construir_empleados_con_alta_falsos(), fechas, datetime.date(2026, 11, 1))
    assert "T03" not in list(elegidos["Codigo"]) and "A02" not in list(elegidos["Codigo"])   # A02 ingresa el 10-nov
    assert any("no tienen fecha de ingreso" in a and "T03" in a for a in advertencias)
    assert any("1 trabajador(es) ingresan después de la fecha de corte (01/11/2026)" in a for a in advertencias)


def test_sin_columna_de_estado_se_usa_la_fecha_de_baja():
    fechas = fabrica.construir_fechas_laborales_falsas().assign(EsActivo=float("nan"))
    elegidos, _ = seleccionar_trabajadores_a_provisionar(fabrica.construir_empleados_con_alta_falsos(), fechas, CORTE)
    assert list(elegidos["Codigo"]) == ["A01", "A02", "N01", "T02", "T03", "T04"]


def test_sin_salario_se_avisa_pero_se_incluye():
    empleados = fabrica.construir_empleados_con_alta_falsos()
    empleados.loc[empleados["IdEmpleado"] == 1, "SalarioDiario"] = None
    elegidos, advertencias = seleccionar_trabajadores_a_provisionar(
        empleados, fabrica.construir_fechas_laborales_falsas(), CORTE)
    assert "A01" in list(elegidos["Codigo"]) and any("no tienen salario diario" in a for a in advertencias)


def test_sin_trabajadores_para_provisionar_da_error_claro(tmp_path):
    with pytest.raises(ValueError, match="No hay trabajadores activos con fecha de ingreso"):
        _construir(tmp_path, fechas=fabrica.construir_fechas_laborales_falsas().assign(EsActivo=0))


# ───────────── el libro ─────────────
def test_parametros_amarillos_y_leyenda_de_estimacion(tmp_path):
    ruta, resultado = _construir(tmp_path)
    hoja = load_workbook(ruta)["Provisión"]
    assert [hoja[f"B{f}"].value for f in (6, 7, 8, 9)] == ["Fecha de corte:", "Días de aguinaldo:", "Prima vacacional:",
                                                           "Días del año:"]
    assert hoja["C6"].value == datetime.datetime(2026, 12, 31) and hoja["C6"].number_format == "dd/mm/yyyy"
    assert (hoja["C7"].value, hoja["C8"].value, hoja["C9"].value) == (15, 0.25, 365)
    for celda in ("C6", "C7", "C8", "C9"):
        assert hoja[celda].fill.start_color.rgb.endswith("FFF2CC")
    assert hoja["A4"].value == "ESTIMACIÓN: no sustituye el cálculo de ContpaqI."
    assert "ESTIMACIÓN" in hoja["B10"].value and "año 1 = 12 días" in hoja["B10"].value
    assert resultado.resumen[0].startswith("ESTIMACIÓN: no sustituye el cálculo de ContpaqI.")


def test_parametros_personalizados_llegan_a_las_celdas(tmp_path):
    ruta, _ = _construir(tmp_path, dias_aguinaldo=30, porcentaje_prima_vacacional=50, fecha_corte="2026-06-30")
    hoja = load_workbook(ruta)["Provisión"]
    assert (hoja["C7"].value, hoja["C8"].value) == (30, 0.5)
    assert hoja["C6"].value == datetime.datetime(2026, 6, 30)


def test_fila_de_formulas_apunta_a_los_parametros(tmp_path):
    ruta, resultado = _construir(tmp_path)
    hoja = load_workbook(ruta)["Provisión"]
    assert [c.value for c in hoja[12]] == [
        "Código", "Nombre", "Departamento", "Fecha de ingreso", "Salario diario", "Antigüedad (años cumplidos)",
        "Días trabajados en el año", "Aguinaldo proporcional", "Días de vacaciones (LFT)",
        "Días desde el último aniversario", "Vacaciones devengadas", "Prima vacacional", "Total provisión"]
    assert hoja["A13"].value == "A01" and hoja["D13"].value == datetime.datetime(2020, 3, 15)
    assert hoja["F13"].value == '=IF(D13>$C$6,0,DATEDIF(D13,$C$6,"Y"))'
    assert hoja["H13"].value == "=ROUND($C$7*G13/$C$9*E13,2)"
    assert hoja["I13"].value == "=IF(F13+1<=5,10+2*(F13+1),22+2*INT((F13+1-6)/5))"
    assert hoja["J13"].value == "=MAX(0,MIN($C$9,$C$6-EDATE(D13,12*F13)+1))"
    assert hoja["L13"].value == "=ROUND(K13*$C$8,2)" and hoja["M13"].value == "=H13+K13+L13"
    assert hoja["B19"].value == "TOTAL PROVISIÓN — 6 trabajadores" and hoja["M19"].value == "=SUBTOTAL(9,M13:M18)"
    assert hoja.freeze_panes == "C13" and hoja.auto_filter.ref == "A12:M18"
    assert resultado.trabajadores == 6
    assert any(linea.startswith("Total provisión: $") for linea in resultado.resumen)


@pytest.mark.skipif(SIN_LIBREOFFICE, reason="LibreOffice no está disponible")
def test_excel_recalculado_coincide_con_el_calculo_en_python(tmp_path):
    ruta, _ = _construir(tmp_path)
    hoja = load_workbook(fabrica.recalcular_con_libreoffice(ruta, tmp_path / "rec"), data_only=True)["Provisión"]
    empleados = fabrica.construir_empleados_con_alta_falsos().set_index("Codigo")
    fechas = fabrica.construir_fechas_laborales_falsas().set_index("IdEmpleado")
    for codigo, fila in _filas_por_codigo(hoja).items():
        id_empleado = int(empleados.at[codigo, "IdEmpleado"])
        esperado = calcular_provision_de_trabajador(fechas.at[id_empleado, "FechaAlta"].date(),
                                                    float(empleados.at[codigo, "SalarioDiario"]), CORTE, 15, 25)
        valores = [hoja.cell(row=fila, column=c).value for c in range(6, 14)]
        assert valores[0] == esperado.anios_cumplidos and valores[1] == esperado.dias_trabajados_en_el_anio, codigo
        assert valores[3] == esperado.dias_de_vacaciones and valores[4] == esperado.dias_desde_el_aniversario, codigo
        for obtenido, previsto in zip((valores[2], valores[5], valores[6], valores[7]),
                                      (esperado.aguinaldo, esperado.vacaciones, esperado.prima_vacacional, esperado.total)):
            assert obtenido == pytest.approx(previsto, abs=0.0051), codigo
    totales = calcular_totales_de_provision(
        provision.seleccionar_trabajadores_a_provisionar(fabrica.construir_empleados_con_alta_falsos(),
                                                         fabrica.construir_fechas_laborales_falsas(), CORTE)[0],
        CORTE, 15, 25)
    assert hoja["M19"].value == pytest.approx(totales["total"], abs=0.0051)
    assert hoja["H19"].value == pytest.approx(totales["aguinaldo"], abs=0.0051)


@pytest.mark.skipif(SIN_LIBREOFFICE, reason="LibreOffice no está disponible")
def test_cambiar_un_parametro_en_excel_recalcula_todo(tmp_path):
    ruta, _ = _construir(tmp_path)
    libro = load_workbook(ruta)
    libro["Provisión"]["C7"].value = 30                  # lo que haría el usuario: días de aguinaldo 15 -> 30
    editado = tmp_path / "editado.xlsx"
    libro.save(editado)
    original = load_workbook(fabrica.recalcular_con_libreoffice(ruta, tmp_path / "rec1"), data_only=True)["Provisión"]
    doblado = load_workbook(fabrica.recalcular_con_libreoffice(editado, tmp_path / "rec2"), data_only=True)["Provisión"]
    assert doblado["H13"].value == pytest.approx(2 * original["H13"].value, abs=0.011)
    assert doblado["K13"].value == original["K13"].value             # las vacaciones no dependen del aguinaldo


@pytest.mark.skipif(SIN_LIBREOFFICE, reason="LibreOffice no está disponible")
def test_corte_editado_antes_de_un_ingreso_no_produce_errores_de_excel(tmp_path):
    """El usuario puede mover la fecha de corte en Excel a antes del ingreso de alguien: debe dar 0, no #NUM!."""
    ruta, _ = _construir(tmp_path)
    libro = load_workbook(ruta)
    libro["Provisión"]["C6"].value = datetime.datetime(2026, 6, 30)
    editado = tmp_path / "editado.xlsx"
    libro.save(editado)
    hoja = load_workbook(fabrica.recalcular_con_libreoffice(editado, tmp_path / "rec"), data_only=True)["Provisión"]
    fila_a02 = _filas_por_codigo(hoja)["A02"]                         # ingresó el 10-nov-2026, después del nuevo corte
    assert [hoja.cell(row=fila_a02, column=c).value for c in (6, 7, 8, 11, 12, 13)] == [0, 0, 0, 0, 0, 0]
    fila_a01 = _filas_por_codigo(hoja)["A01"]                         # un antiguo sigue con valores normales
    assert hoja.cell(row=fila_a01, column=8).value > 0 and not isinstance(hoja.cell(row=fila_a01, column=8).value, str)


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
    assert hoja["C4"].value == "ESTIMACIÓN: no sustituye el cálculo de ContpaqI."


# ───────────── generador ─────────────
def _esquema(columnas):
    return EsquemaNominas.desde_catalogo({"nom10001": ["idempleado", "codigoempleado"] + columnas})


def test_generador_exige_fecha_de_ingreso(tmp_path, monkeypatch):
    @contextlib.contextmanager
    def conexion_sin_ingreso(datos, bd):
        yield None, _esquema(["sueldodiario"])

    monkeypatch.setattr(provision, "conexion_con_esquema", conexion_sin_ingreso)
    with pytest.raises(EsquemaIncompletoError, match="fecha de ingreso.*diagnostico_esquema"):
        provision.generar_provision_aguinaldo_vacaciones(None, "ctDEMO", str(tmp_path / "x.xlsx"), {})


def test_generador_arma_el_libro_con_datos_de_la_bd(tmp_path, monkeypatch):
    @contextlib.contextmanager
    def conexion_falsa(datos, bd):
        yield None, _esquema(["fechaalta"])

    monkeypatch.setattr(provision, "conexion_con_esquema", conexion_falsa)
    monkeypatch.setattr(provision, "consultar_empleados", lambda *a, **k: fabrica.construir_empleados_con_alta_falsos())
    monkeypatch.setattr(provision, "consultar_fechas_laborales", lambda *a: fabrica.construir_fechas_laborales_falsas())
    monkeypatch.setattr(provision, "nombre_de_empresa_para_encabezado", lambda c, bd, o: "Empresa Desde BD")
    resultado = provision.generar_provision_aguinaldo_vacaciones(
        None, "ctDEMO", str(tmp_path / "g.xlsx"), {"fecha_corte": "2026-12-31"})
    assert resultado.trabajadores == 6
    assert load_workbook(tmp_path / "g.xlsx")["Provisión"]["A1"].value == "Empresa Desde BD"
