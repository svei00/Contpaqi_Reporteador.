import datetime

import pandas as pd
import pytest
from openpyxl import load_workbook

from reportes.predefinidos.isn_mensual import (
    CRITERIO_FECHA_FIN, CRITERIO_MES_CONTPAQI, CRITERIO_PROPORCIONAL, EncabezadoIsn,
    asignar_periodos_al_mes, calcular_base_e_isn_por_periodo, calcular_tasa_efectiva_porcentaje,
    construir_libro_isn, es_concepto_de_isn)


def _periodos_semanales_sabado_a_viernes() -> pd.DataFrame:
    """Semanas sáb-vie. Octubre 2026 tiene 5 viernes (2,9,16,23,30); noviembre tiene 4.

    El periodo 31/oct-06/nov cruza de mes. Además se simula que ContpaqI asigna cada
    periodo al mes de su fecha de INICIO (por eso Mes=10 en ese cruce y Mes=11 en 28/nov-04/dic).
    """
    inicios = [datetime.date(2026, 9, 26) + datetime.timedelta(days=7 * i) for i in range(10)]
    filas = []
    for i, inicio in enumerate(inicios):
        fin = inicio + datetime.timedelta(days=6)
        filas.append({"IdPeriodo": 100 + i, "IdTipoPeriodo": 1, "NombreTipoPeriodo": "Semanal",
                      "Numero": 39 + i, "Ejercicio": 2026, "Mes": inicio.month,
                      "FechaInicio": pd.Timestamp(inicio), "FechaFin": pd.Timestamp(fin)})
    return pd.DataFrame(filas)


def _numeros_incluidos(asignados):
    return list(asignados[asignados["Incluido"]]["Numero"])


def test_octubre_tiene_5_periodos_y_35_dias_con_fecha_fin():
    asignados = asignar_periodos_al_mes(_periodos_semanales_sabado_a_viernes(), 2026, 10, CRITERIO_FECHA_FIN)
    incluidos = asignados[asignados["Incluido"]]
    assert len(incluidos) == 5
    assert incluidos["DiasPeriodo"].sum() == 35


def test_noviembre_tiene_4_periodos_y_28_dias_con_fecha_fin():
    asignados = asignar_periodos_al_mes(_periodos_semanales_sabado_a_viernes(), 2026, 11, CRITERIO_FECHA_FIN)
    incluidos = asignados[asignados["Incluido"]]
    assert len(incluidos) == 4
    assert incluidos["DiasPeriodo"].sum() == 28
    # el que termina el 06/nov (cruza de mes) entra; el 28/nov-04/dic no
    assert pd.Timestamp("2026-11-06") in list(incluidos["FechaFin"])
    assert pd.Timestamp("2026-12-04") not in list(incluidos["FechaFin"])


def test_mes_asignado_por_contpaqi_difiere_del_criterio_de_fecha():
    asignados = asignar_periodos_al_mes(_periodos_semanales_sabado_a_viernes(), 2026, 11, CRITERIO_MES_CONTPAQI)
    incluidos = asignados[asignados["Incluido"]]
    assert len(incluidos) == 4
    # con este criterio entra el 28/nov-04/dic y sale el 31/oct-06/nov
    assert pd.Timestamp("2026-12-04") in list(incluidos["FechaFin"])
    assert pd.Timestamp("2026-11-06") not in list(incluidos["FechaFin"])


def test_proporcional_reparte_por_dias_naturales_y_suma_30_dias_de_noviembre():
    asignados = asignar_periodos_al_mes(_periodos_semanales_sabado_a_viernes(), 2026, 11, CRITERIO_PROPORCIONAL)
    incluidos = asignados[asignados["Incluido"]]
    assert incluidos["DiasEnMes"].sum() == 30
    cruce_inicio = incluidos[incluidos["FechaFin"] == pd.Timestamp("2026-11-06")].iloc[0]
    assert cruce_inicio["DiasEnMes"] == 6 and cruce_inicio["Factor"] == pytest.approx(6 / 7)
    cruce_fin = incluidos[incluidos["FechaFin"] == pd.Timestamp("2026-12-04")].iloc[0]
    assert cruce_fin["DiasEnMes"] == 3


def test_deteccion_del_concepto_de_isn_y_tasa_efectiva():
    assert es_concepto_de_isn("2% Impuesto estatal")
    assert es_concepto_de_isn("Impuesto Sobre Nómina")
    assert es_concepto_de_isn("ISN")
    assert not es_concepto_de_isn("IMSS empresa")
    # verificado por Svei: el concepto "2%" calcula 3%
    assert calcular_tasa_efectiva_porcentaje(264.64, 8821.12) == 3.00
    assert calcular_tasa_efectiva_porcentaje(0, 100) is None


def _movimientos_por_periodo(periodos: pd.DataFrame, base_por_periodo: float = 1000.0) -> pd.DataFrame:
    filas = []
    for id_periodo in periodos["IdPeriodo"]:
        filas.append({"IdPeriodo": id_periodo, "IdEmpleado": 1, "IdConcepto": 1, "NumeroConcepto": 1,
                      "TipoConcepto": "P", "DescripcionConcepto": "Sueldo", "Valor": 7.0, "Importe": base_por_periodo})
        filas.append({"IdPeriodo": id_periodo, "IdEmpleado": 1, "IdConcepto": 251, "NumeroConcepto": 251,
                      "TipoConcepto": "O", "DescripcionConcepto": "2% Impuesto estatal",
                      "Valor": None, "Importe": base_por_periodo * 0.03})
    return pd.DataFrame(filas)


def test_base_e_isn_por_periodo():
    periodos = _periodos_semanales_sabado_a_viernes()
    resumen = calcular_base_e_isn_por_periodo(_movimientos_por_periodo(periodos))
    assert list(resumen.columns) == ["IdPeriodo", "BaseCompleta", "IsnContpaqi"]
    assert resumen["BaseCompleta"].iloc[0] == 1000.0 and resumen["IsnContpaqi"].iloc[0] == pytest.approx(30.0)


def _empleados_minimos():
    return pd.DataFrame([{"IdEmpleado": 1, "Codigo": "A01", "Nombre": "Ana Demo", "Departamento": "Admin"}])


def test_libro_isn_tres_hojas_tasa_y_formulas(tmp_path):
    periodos = _periodos_semanales_sabado_a_viernes()
    periodos = periodos[periodos["FechaFin"] >= pd.Timestamp("2026-10-31")]  # los que tocan noviembre
    ruta = tmp_path / "isn.xlsx"
    resultado = construir_libro_isn(periodos, _movimientos_por_periodo(periodos), _empleados_minimos(),
                                    EncabezadoIsn("Empresa Demo", 2026, 11), {"criterio": CRITERIO_FECHA_FIN}, str(ruta))
    libro = load_workbook(ruta)
    assert libro.sheetnames == ["ISN mensual", "Base por concepto", "Por empleado"]
    hoja = libro["ISN mensual"]
    assert hoja["B5"].value == pytest.approx(0.03)            # tasa efectiva detectada
    assert hoja["K9"].value == "=ROUND(I9*$B$5,2)"
    assert "Tasa efectiva de ContpaqI: 3.00%" in resultado.resumen
    assert "Días considerados: 28" in resultado.resumen
    base = libro["Base por concepto"]
    assert base["B2"].value == "Sueldo" and base["D2"].value == "Sí"
    assert base["C2"].value == pytest.approx(4000.0)           # 4 periodos incluidos x 1000
    assert "SUMIF" in str(hoja["B" + str(hoja.max_row - 8)].value) or any(
        isinstance(c.value, str) and "SUMIF('Base por concepto'" in c.value for fila in hoja.iter_rows() for c in fila)
    assert len(base.data_validations.dataValidation) == 1


def test_tasa_manual_tiene_prioridad_y_sin_concepto_isn_avisa(tmp_path):
    periodos = _periodos_semanales_sabado_a_viernes().iloc[3:7]
    movimientos = _movimientos_por_periodo(periodos)
    sin_isn = movimientos[movimientos["TipoConcepto"] == "P"]
    resultado = construir_libro_isn(periodos, sin_isn, _empleados_minimos(), EncabezadoIsn("Demo", 2026, 10),
                                    {"criterio": CRITERIO_FECHA_FIN}, str(tmp_path / "a.xlsx"))
    assert any("No se encontró un concepto de ISN" in a for a in resultado.advertencias)
    resultado = construir_libro_isn(periodos, movimientos, _empleados_minimos(), EncabezadoIsn("Demo", 2026, 10),
                                    {"criterio": CRITERIO_FECHA_FIN, "tasa_isn": 2.5}, str(tmp_path / "b.xlsx"))
    assert load_workbook(tmp_path / "b.xlsx")["ISN mensual"]["B5"].value == pytest.approx(0.025)


def test_criterio_mes_contpaqi_sin_columna_mes_lanza_error(tmp_path):
    periodos = _periodos_semanales_sabado_a_viernes()
    periodos["Mes"] = None
    with pytest.raises(ValueError, match="columna 'mes'"):
        construir_libro_isn(periodos, _movimientos_por_periodo(periodos), _empleados_minimos(),
                            EncabezadoIsn("Demo", 2026, 11), {"criterio": CRITERIO_MES_CONTPAQI}, str(tmp_path / "c.xlsx"))
