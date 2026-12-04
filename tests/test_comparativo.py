import contextlib

import pytest
from openpyxl import load_workbook

import fabrica_datos_raya as fabrica
from reportes.predefinidos import comparativo_periodos
from reportes.predefinidos.comparativo_periodos import (
    PeriodoComparado, calcular_variacion_porcentual, comparar_conceptos, comparar_detalle, comparar_trabajadores,
    construir_libro_comparativo_periodos, supera_el_umbral)

PERIODO_A = PeriodoComparado(fabrica.ID_PERIODO_A, "Semanal 47/2026 (21/Nov/2026 al 27/Nov/2026)", "Per. 47/2026")
PERIODO_B = PeriodoComparado(fabrica.ID_PERIODO_B, "Semanal 48/2026 (28/Nov/2026 al 04/Dic/2026)", "Per. 48/2026")
SIN_LIBREOFFICE = fabrica.buscar_libreoffice() is None


def _construir(tmp_path, nombre="comparativo.xlsx", **opciones):
    ruta = tmp_path / nombre
    opciones.setdefault("nombre_empresa", "Empresa Demo SA de CV")
    resultado = construir_libro_comparativo_periodos(
        fabrica.construir_movimientos_de_dos_periodos_falsos(), fabrica.construir_empleados_con_alta_falsos(),
        PERIODO_A, PERIODO_B, str(ruta), opciones)
    return ruta, resultado


def _filas_por_codigo(hoja, primera=7, ultima=14, columna_codigo=1):
    return {hoja.cell(row=f, column=columna_codigo).value: f for f in range(primera, ultima + 1)}


# ───────────── cálculo ─────────────
def test_variacion_porcentual_y_umbral():
    assert calcular_variacion_porcentual(100, 125) == pytest.approx(0.25)
    assert calcular_variacion_porcentual(-100, -150) == pytest.approx(-0.5)   # sobre el valor absoluto de A
    assert calcular_variacion_porcentual(0, 50) is None                        # sin base de comparación
    assert supera_el_umbral(100, 125, 0.20) and not supera_el_umbral(100, 119, 0.20)
    assert not supera_el_umbral(100, 120, 0.20)                                # "mayor a": el 20 % exacto no
    assert supera_el_umbral(100, 70, 0.20)                                     # las bajas también cuentan
    assert not supera_el_umbral(0, 500, 0.20)


def test_alta_y_baja_entre_periodos_y_netos():
    trabajadores, sin_catalogo = comparar_trabajadores(
        fabrica.construir_movimientos_de_dos_periodos_falsos(), fabrica.construir_empleados_con_alta_falsos(),
        fabrica.ID_PERIODO_A, fabrica.ID_PERIODO_B)
    situaciones = dict(zip(trabajadores["Codigo"], trabajadores["Situacion"]))
    assert sin_catalogo == 0 and len(trabajadores) == 8
    assert situaciones["T04"] == "Baja" and situaciones["N01"] == "Alta"
    assert {c for c, s in situaciones.items() if s == "En ambos"} == {"A01", "A02", "A03", "T01", "T02", "T03"}
    por_codigo = trabajadores.set_index("Codigo")
    assert por_codigo.at["A01", "NetoA"] == 2731.67 and por_codigo.at["A01", "NetoB"] == 3731.67
    assert por_codigo.at["T04", "NetoA"] == 1102.60 and por_codigo.at["T04", "NetoB"] == 0.0
    assert por_codigo.at["N01", "NetoA"] == 0.0 and por_codigo.at["N01", "NetoB"] == 1102.64


def test_conceptos_nuevos_y_que_ya_no_aparecen():
    conceptos = comparar_conceptos(fabrica.construir_movimientos_de_dos_periodos_falsos(),
                                   fabrica.ID_PERIODO_A, fabrica.ID_PERIODO_B)
    por_numero = conceptos.set_index("Numero")
    assert por_numero.at[60, "Observacion"] == "Concepto nuevo"
    assert por_numero.at[70, "Observacion"] == "Ya no aparece"
    assert por_numero.at[1, "Observacion"] == "" and por_numero.at[1, "ImporteA"] == 11500.00
    assert por_numero.at[1, "ImporteB"] == 12500.00
    assert list(conceptos["Clase"]).index("deduccion") > list(conceptos["Clase"]).index("percepcion")


def test_detalle_trabajador_concepto():
    detalle = comparar_detalle(fabrica.construir_movimientos_de_dos_periodos_falsos(),
                               fabrica.construir_empleados_con_alta_falsos(),
                               fabrica.ID_PERIODO_A, fabrica.ID_PERIODO_B)
    sueldo_1 = detalle[(detalle["Codigo"] == "A01") & (detalle["NumeroConcepto"] == 1)].iloc[0]
    assert (sueldo_1["ImporteA"], sueldo_1["ImporteB"]) == (2500.0, 3500.0)
    assert not ((detalle["ImporteA"] == 0) & (detalle["ImporteB"] == 0)).any()


# ───────────── el libro ─────────────
def test_hojas_umbral_editable_y_formulas(tmp_path):
    ruta, resultado = _construir(tmp_path)
    libro = load_workbook(ruta)
    assert libro.sheetnames == ["Resumen por concepto", "Por trabajador", "Detalle trabajador-concepto"]
    conceptos = libro["Resumen por concepto"]
    assert conceptos["C5"].value == "Umbral de variación:" and conceptos["D5"].value == 0.2
    assert conceptos["D5"].fill.start_color.rgb.endswith("FFF2CC")          # amarillo de entrada
    assert [c.value for c in conceptos[6]][:8] == [
        "Tipo", "Número", "Concepto", "Importe Per. 47/2026", "Importe Per. 48/2026", "Diferencia",
        "% variación", "Observación"]
    assert conceptos["F7"].value == "=E7-D7"
    assert conceptos["G7"].value == '=IF(D7=0,"",(E7-D7)/ABS(D7))'
    assert conceptos.freeze_panes == "D7" and conceptos.auto_filter.ref.startswith("A6:H")

    trabajadores = libro["Por trabajador"]
    assert trabajadores["C5"].value == "='Resumen por concepto'!$D$5"
    filas = _filas_por_codigo(trabajadores)
    assert trabajadores.cell(row=filas["A01"], column=12).value == f'=IF(I{filas["A01"]}=0,"",(J{filas["A01"]}-I{filas["A01"]})/ABS(I{filas["A01"]}))'
    assert trabajadores["B15"].value == "TOTAL — 8 trabajadores" and trabajadores["J15"].value == "=SUBTOTAL(9,J7:J14)"
    assert trabajadores["K15"].value == "=J15-I15"
    assert trabajadores.page_setup.orientation == "landscape" and trabajadores.print_title_rows == "$6:$6"
    assert "Trabajadores que son Alta entre periodos: 1 · Baja: 1" in resultado.resumen


def test_resaltado_rojo_claro_para_altas_bajas_y_conceptos_nuevos(tmp_path):
    ruta, _ = _construir(tmp_path)
    libro = load_workbook(ruta)
    trabajadores = libro["Por trabajador"]
    filas = _filas_por_codigo(trabajadores)
    rojo = "FFC7CE"
    assert trabajadores.cell(row=filas["N01"], column=4).value == "Alta"
    assert trabajadores.cell(row=filas["N01"], column=4).fill.start_color.rgb.endswith(rojo)
    assert trabajadores.cell(row=filas["T04"], column=4).fill.start_color.rgb.endswith(rojo)
    assert not trabajadores.cell(row=filas["A01"], column=4).fill.start_color.rgb.endswith(rojo)
    conceptos = libro["Resumen por concepto"]
    observaciones = {conceptos.cell(row=f, column=8).value: conceptos.cell(row=f, column=8).fill.start_color.rgb
                     for f in range(7, 7 + 12) if conceptos.cell(row=f, column=8).value}
    assert observaciones["Concepto nuevo"].endswith(rojo) and observaciones["Ya no aparece"].endswith(rojo)


def test_formato_condicional_apunta_a_la_celda_del_umbral(tmp_path):
    ruta, _ = _construir(tmp_path)
    libro = load_workbook(ruta)
    reglas = {str(rango.sqref): [r.formula[0] for r in lista]
              for rango, lista in libro["Por trabajador"].conditional_formatting._cf_rules.items()}
    assert reglas["G7:H14"] == ["AND(ISNUMBER($H7),ABS($H7)>$C$5)"]
    assert reglas["K7:L14"] == ["AND(ISNUMBER($L7),ABS($L7)>$C$5)"]
    reglas_conceptos = libro["Resumen por concepto"].conditional_formatting._cf_rules
    assert [r.formula[0] for lista in reglas_conceptos.values() for r in lista] == ["AND(ISNUMBER($G7),ABS($G7)>$D$5)"]


def test_umbral_personalizado_cambia_la_celda_y_el_conteo_del_log(tmp_path):
    ruta, resultado_20 = _construir(tmp_path, "u20.xlsx")
    _, resultado_50 = _construir(tmp_path, "u50.xlsx", umbral_porcentaje=50)
    assert load_workbook(tmp_path / "u50.xlsx")["Resumen por concepto"]["D5"].value == 0.5
    sobre_20 = [linea for linea in resultado_20.resumen if "variación de neto mayor a 20%" in linea]
    sobre_50 = [linea for linea in resultado_50.resumen if "variación de neto mayor a 50%" in linea]
    assert sobre_20[0].endswith(": 1") and sobre_50[0].endswith(": 0")     # solo el empleado 1 (+36.6 %)


def test_error_sin_movimientos(tmp_path):
    with pytest.raises(ValueError, match="Ninguno de los dos periodos tiene movimientos"):
        construir_libro_comparativo_periodos(
            fabrica.construir_movimientos_falsos().iloc[0:0], fabrica.construir_empleados_falsos(),
            PERIODO_A, PERIODO_B, str(tmp_path / "x.xlsx"), {})


def test_un_periodo_sin_movimientos_marca_a_todos_como_alta(tmp_path):
    solo_b = fabrica.construir_movimientos_de_dos_periodos_falsos()
    solo_b = solo_b[solo_b["IdPeriodo"] == fabrica.ID_PERIODO_B]
    resultado = construir_libro_comparativo_periodos(
        solo_b, fabrica.construir_empleados_con_alta_falsos(), PERIODO_A, PERIODO_B,
        str(tmp_path / "x.xlsx"), {})
    assert resultado.trabajadores == 7
    hoja = load_workbook(tmp_path / "x.xlsx")["Por trabajador"]
    assert {hoja.cell(row=f, column=4).value for f in range(7, 14)} == {"Alta"}


# ───────────── logo ─────────────
def test_encabezado_con_y_sin_logo(tmp_path):
    ruta, _ = _construir(tmp_path)
    for hoja in load_workbook(ruta).worksheets:
        assert hoja["A1"].value == "Empresa Demo SA de CV" and len(hoja._images) == 0
        assert hoja["A2"].value.startswith("Comparativo de periodos")
    (tmp_path / "logo").mkdir()
    ruta_logo, _ = _construir(tmp_path / "logo", ruta_logo=fabrica.crear_logo_png(tmp_path / "logo.png"))
    for hoja in load_workbook(ruta_logo).worksheets:
        assert len(hoja._images) == 1
        fabrica.comprobar_texto_junto_al_logo(hoja, "Empresa Demo SA de CV")


# ───────────── recalculado con LibreOffice ─────────────
@pytest.mark.skipif(SIN_LIBREOFFICE, reason="LibreOffice no está disponible")
def test_totales_y_variaciones_recalculados(tmp_path):
    ruta, _ = _construir(tmp_path)
    libro = load_workbook(fabrica.recalcular_con_libreoffice(ruta, tmp_path / "rec"), data_only=True)
    trabajadores = libro["Por trabajador"]
    filas = _filas_por_codigo(trabajadores)
    a01 = filas["A01"]
    assert round(trabajadores.cell(row=a01, column=11).value, 2) == 1000.00           # diferencia de neto
    assert round(trabajadores.cell(row=a01, column=12).value, 4) == round(1000 / 2731.67, 4)
    assert trabajadores.cell(row=filas["N01"], column=12).value in (None, "")        # sin base: % vacío
    assert round(trabajadores["I15"].value, 2) == 12755.40       # neto A = lista de raya 48 (12,605.40) + 150 de prima dominical
    # neto B = 12,605.40 - baja (T04 1,102.60) + alta (N01 1,102.64) + 1,000 (sueldo de A01) + 200 (bono de A02)
    assert round(trabajadores["J15"].value, 2) == 13805.44
    assert round(trabajadores["K15"].value, 2) == round(trabajadores["J15"].value - trabajadores["I15"].value, 2)
    detalle = libro["Detalle trabajador-concepto"]
    assert detalle["G7"].value == 0 or isinstance(detalle["G7"].value, (int, float))


# ───────────── generador con BD ─────────────
def test_generador_valida_ids_y_arma_el_libro(tmp_path, monkeypatch):
    with pytest.raises(ValueError, match="Falta elegir los dos periodos"):
        comparativo_periodos.generar_comparativo_periodos(None, "ctDEMO", str(tmp_path / "a.xlsx"), {})
    with pytest.raises(ValueError, match="mismo"):
        comparativo_periodos.generar_comparativo_periodos(
            None, "ctDEMO", str(tmp_path / "a.xlsx"), {"id_periodo_a": 5, "id_periodo_b": 5})

    import pandas as pd

    @contextlib.contextmanager
    def conexion_falsa(datos, bd):
        yield None, None

    def leer_periodo_falso(conexion, esquema, id_periodo):
        numero = 47 if id_periodo == fabrica.ID_PERIODO_A else 48
        return {"IdPeriodo": id_periodo, "IdTipoPeriodo": 1 if numero == 47 else 2, "NombreTipoPeriodo": "Semanal",
                "Numero": numero, "Ejercicio": 2026, "FechaInicio": pd.Timestamp("2026-11-21"),
                "FechaFin": pd.Timestamp("2026-11-27")}

    consultados = []
    monkeypatch.setattr(comparativo_periodos, "conexion_con_esquema", conexion_falsa)
    monkeypatch.setattr(comparativo_periodos, "leer_periodo_por_id", leer_periodo_falso)
    monkeypatch.setattr(comparativo_periodos, "consultar_empleados",
                        lambda *a, **k: fabrica.construir_empleados_con_alta_falsos())
    monkeypatch.setattr(comparativo_periodos, "consultar_movimientos",
                        lambda c, e, ids: (consultados.append(ids) or fabrica.construir_movimientos_de_dos_periodos_falsos(), []))
    monkeypatch.setattr(comparativo_periodos, "nombre_de_empresa_para_encabezado", lambda c, bd, o: "Empresa Desde BD")
    resultado = comparativo_periodos.generar_comparativo_periodos(
        None, "ctDEMO", str(tmp_path / "g.xlsx"),
        {"id_periodo_a": fabrica.ID_PERIODO_A, "id_periodo_b": fabrica.ID_PERIODO_B})
    assert consultados == [[fabrica.ID_PERIODO_A, fabrica.ID_PERIODO_B]]
    assert any("tipos distintos" in a for a in resultado.advertencias)     # el fake mezcla tipo 1 y 2 a propósito
    hoja = load_workbook(tmp_path / "g.xlsx")["Por trabajador"]
    assert hoja["A1"].value == "Empresa Desde BD"
    assert "Semanal 47/2026 (21/Nov/2026 al 27/Nov/2026)" in hoja["A3"].value
