import datetime

import pandas as pd
import pytest
from openpyxl import load_workbook

import fabrica_datos_raya as fabrica

from reportes.predefinidos.isn_mensual import (
    CRITERIO_FECHA_FIN, CRITERIO_MES_CONTPAQI, CRITERIO_PROPORCIONAL, EncabezadoIsn,
    asignar_periodos_al_mes, calcular_base_e_isn_por_periodo, calcular_tasa_efectiva_porcentaje,
    construir_libro_isn, es_concepto_de_isn, PagadoEnElMes,
    describir_otras_entidades)
from reportes.datasets import cfdi_nomina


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


# ──────────────────────────────────────────────
# ISN al 3% de Jalisco + conceptos de ISN partidos (2% + 1%)
# ──────────────────────────────────────────────
def _periodos_de_noviembre() -> pd.DataFrame:
    periodos = _periodos_semanales_sabado_a_viernes()
    return periodos[periodos["FechaFin"] >= pd.Timestamp("2026-10-31")]  # los que tocan noviembre


def _movimientos_con_isn_en(periodos: pd.DataFrame, conceptos_isn: list[tuple[int, str, float]],
                            base_por_periodo: float = 1000.0) -> pd.DataFrame:
    """Sueldo de 1000 por periodo y un concepto de obligación por cada (numero, descripcion, tasa) dado."""
    filas = []
    for id_periodo in periodos["IdPeriodo"]:
        filas.append({"IdPeriodo": id_periodo, "IdEmpleado": 1, "IdConcepto": 1, "NumeroConcepto": 1,
                      "TipoConcepto": "P", "DescripcionConcepto": "Sueldo", "Valor": 7.0, "Importe": base_por_periodo})
        for numero, descripcion, tasa in conceptos_isn:
            filas.append({"IdPeriodo": id_periodo, "IdEmpleado": 1, "IdConcepto": numero, "NumeroConcepto": numero,
                          "TipoConcepto": "O", "DescripcionConcepto": descripcion, "Valor": None,
                          "Importe": base_por_periodo * tasa})
    return pd.DataFrame(filas)


def _filas_del_bloque_de_conceptos_isn(hoja) -> list[list]:
    """Las filas que siguen al título 'Conceptos de ISN en ContpaqI' (hasta la fila vacía)."""
    inicio = next(c.row for c in hoja["A"] if c.value == "Conceptos de ISN en ContpaqI")
    filas = []
    for fila in range(inicio + 1, hoja.max_row + 1):
        valores = [hoja.cell(row=fila, column=col).value for col in range(1, 5)]
        if valores[0] is None:
            break
        filas.append(valores)
    return filas


def test_deteccion_de_conceptos_de_isn_partidos_en_2_y_1_por_ciento():
    assert es_concepto_de_isn("1% Educación y asistencia")
    assert es_concepto_de_isn("Impuesto Sobre Nómina")
    assert es_concepto_de_isn("2% Impuesto estatal")
    assert not es_concepto_de_isn("Riesgo de trabajo")


def test_conceptos_2_y_1_por_ciento_suman_3_y_no_hay_advertencia(tmp_path):
    periodos = _periodos_de_noviembre()
    movimientos = _movimientos_con_isn_en(periodos, [(251, "2% Impuesto estatal", 0.02),
                                                     (256, "1% Educación y asistencia", 0.01)])
    resultado = construir_libro_isn(periodos, movimientos, _empleados_minimos(), EncabezadoIsn("Demo", 2026, 11),
                                    {"criterio": CRITERIO_FECHA_FIN}, str(tmp_path / "isn.xlsx"))
    assert not any("ContpaqI aplicó" in a for a in resultado.advertencias)
    assert "Tasa efectiva de ContpaqI: 3.00%" in resultado.resumen
    hoja = load_workbook(tmp_path / "isn.xlsx")["ISN mensual"]
    assert hoja["B5"].value == pytest.approx(0.03)

    filas = _filas_del_bloque_de_conceptos_isn(hoja)
    assert [f[0] for f in filas] == ["2% Impuesto estatal", "1% Educación y asistencia", "Suma de conceptos de ISN"]
    assert [f[1] for f in filas[:2]] == [251, 256]
    assert filas[0][3] == pytest.approx(80.0) and filas[1][3] == pytest.approx(40.0)   # 4 periodos x 1000
    assert filas[2][3].startswith("=SUM(D") and filas[0][2].startswith("=IF($B$")      # tasa implícita = fórmula


def test_un_solo_concepto_de_2_por_ciento_avisa_con_la_diferencia_en_pesos(tmp_path):
    periodos = _periodos_de_noviembre()
    movimientos = _movimientos_con_isn_en(periodos, [(251, "2% Impuesto estatal", 0.02)])
    resultado = construir_libro_isn(periodos, movimientos, _empleados_minimos(), EncabezadoIsn("Demo", 2026, 11),
                                    {"criterio": CRITERIO_FECHA_FIN}, str(tmp_path / "isn.xlsx"))
    # Base 4,000: al 3% son 120.00; ContpaqI calculó 80.00 (2%): faltan 40.00.
    assert "ContpaqI aplicó 2.00 %; Jalisco es 3.00 %. Diferencia: $40.00" in resultado.advertencias
    hoja = load_workbook(tmp_path / "isn.xlsx")["ISN mensual"]
    assert hoja["B5"].value == pytest.approx(0.03)             # el valor inicial ya NO es la tasa efectiva (2%)
    assert str(hoja["A7"].value).startswith("⚠ ContpaqI aplicó 2.00 %")   # y la advertencia se ve en la hoja
    assert any("Diferencia (ISN calculado - ISN ContpaqI): $40.00" == linea for linea in resultado.resumen)


def test_tasa_por_omision_es_3_aunque_contpaqi_haya_aplicado_otra(tmp_path):
    periodos = _periodos_de_noviembre()
    movimientos = _movimientos_con_isn_en(periodos, [(251, "ISN", 0.025)])
    construir_libro_isn(periodos, movimientos, _empleados_minimos(), EncabezadoIsn("Demo", 2026, 11),
                        {"criterio": CRITERIO_FECHA_FIN}, str(tmp_path / "isn.xlsx"))
    assert load_workbook(tmp_path / "isn.xlsx")["ISN mensual"]["B5"].value == pytest.approx(0.03)


def test_sin_concepto_de_isn_el_bloque_lo_dice(tmp_path):
    periodos = _periodos_de_noviembre()
    movimientos = _movimientos_con_isn_en(periodos, [])
    resultado = construir_libro_isn(periodos, movimientos, _empleados_minimos(), EncabezadoIsn("Demo", 2026, 11),
                                    {"criterio": CRITERIO_FECHA_FIN}, str(tmp_path / "isn.xlsx"))
    assert any("No se encontró un concepto de ISN" in a for a in resultado.advertencias)
    filas = _filas_del_bloque_de_conceptos_isn(load_workbook(tmp_path / "isn.xlsx")["ISN mensual"])
    assert filas[0][0] == "(ContpaqI no tiene conceptos de ISN con importe)"


def test_advertir_si_la_tasa_no_coincide_casos():
    from reportes.predefinidos.isn_mensual import advertir_si_la_tasa_no_coincide
    assert advertir_si_la_tasa_no_coincide(120.0, 4000.0, 3.0) == []                    # coincide
    assert advertir_si_la_tasa_no_coincide(120.004, 4000.0, 3.0) == []                  # solo redondeo
    assert advertir_si_la_tasa_no_coincide(0.0, 4000.0, 3.0)[0].startswith("No se encontró un concepto de ISN")
    # Si el usuario cambió la tasa, el aviso no dice "Jalisco".
    assert advertir_si_la_tasa_no_coincide(120.0, 4000.0, 2.5) == [
        "ContpaqI aplicó 3.00 %; la tasa elegida es 2.50 %. Diferencia: -$20.00"]


def test_encabezado_del_isn_usa_el_helper_con_logo(tmp_path):
    from PIL import Image
    logo = tmp_path / "logo.png"
    Image.new("RGB", (200, 80), "navy").save(logo)
    periodos = _periodos_de_noviembre()
    construir_libro_isn(periodos, _movimientos_con_isn_en(periodos, [(251, "ISN", 0.03)]), _empleados_minimos(),
                        EncabezadoIsn("Empresa Demo", 2026, 11),
                        {"criterio": CRITERIO_FECHA_FIN, "ruta_logo": str(logo)}, str(tmp_path / "isn.xlsx"))
    hoja = load_workbook(tmp_path / "isn.xlsx")["ISN mensual"]
    assert len(hoja._images) == 1
    fabrica.comprobar_texto_junto_al_logo(hoja, "Empresa Demo", ancho_logo_pixeles=180)   # 200x80 reducido a 72 de alto
    columna = fabrica.columna_del_texto_del_encabezado(hoja)
    assert hoja.cell(row=2, column=columna).value == "Impuesto sobre nómina — Noviembre 2026"
    assert hoja["B5"].value == pytest.approx(0.03)         # la tasa sigue en B5 aunque haya logo


# ──────────────────────────────────────────────
# Criterio por fecha de pago del CFDI y entidad del trabajador
# ──────────────────────────────────────────────
def _recibos(*filas) -> pd.DataFrame:
    """(IdPeriodo, IdEmpleado, Estado, 'AAAA-MM-DD')."""
    return pd.DataFrame([{"IdPeriodo": p, "IdEmpleado": e, "Estado": s, "FechaPago": pd.Timestamp(f)}
                         for p, e, s, f in filas])


def test_solo_cuentan_los_recibos_vigentes_pagados_en_el_mes():
    recibos = _recibos((100, 1, 3, "2026-11-06"), (101, 1, 3, "2026-12-04"), (102, 1, 4, "2026-11-13"),
                       (103, 1, 0, "2026-11-20"), (104, 2, 3, "2026-11-30"), (104, 2, 3, "2026-11-30"))
    pagados = cfdi_nomina.recibos_pagados_en_el_mes(recibos, 2026, 11)
    assert list(pagados["IdPeriodo"]) == [100, 104]
    assert "más de un CFDI vigente" in cfdi_nomina.describir_recibos_repetidos(recibos, pagados)[0]


def test_los_movimientos_son_solo_los_del_periodo_y_trabajador_del_recibo():
    periodos = _periodos_de_noviembre()
    movimientos = _movimientos_por_periodo(periodos)
    otro = movimientos.assign(IdEmpleado=2)
    pagados = cfdi_nomina.recibos_pagados_en_el_mes(_recibos((105, 2, 3, "2026-11-06")), 2026, 11)
    suyos = cfdi_nomina.movimientos_de_los_recibos(pd.concat([movimientos, otro]), pagados)
    assert set(zip(suyos["IdPeriodo"], suyos["IdEmpleado"])) == {(105, 2)}


def test_avisa_la_nomina_que_no_esta_timbrada():
    movimientos = _movimientos_por_periodo(_periodos_de_noviembre())
    recibos = _recibos((105, 1, 3, "2026-12-01"), (106, 1, 4, "2026-11-13"))
    avisos = cfdi_nomina.describir_percepciones_sin_timbrar(movimientos, recibos, [105, 106])
    assert avisos == ["1 recibo(s) de periodos que terminan en el mes no están timbrados: "
                      "$1,000.00 de percepciones NO entran en la base por fecha de pago."]
    assert cfdi_nomina.describir_percepciones_sin_timbrar(movimientos, recibos, [105]) == []


def _pagado(periodos: pd.DataFrame, ids_pagados: list[int], movimientos: pd.DataFrame) -> PagadoEnElMes:
    recibos = pd.DataFrame([{"IdPeriodo": i, "IdEmpleado": 1, "FechaPago": pd.Timestamp("2026-11-13")}
                            for i in ids_pagados])
    return PagadoEnElMes(periodos[periodos["IdPeriodo"].isin(ids_pagados)],
                         cfdi_nomina.movimientos_de_los_recibos(movimientos, recibos), recibos)


def test_libro_por_fecha_de_pago_suma_lo_pagado_y_marca_otra_entidad(tmp_path):
    periodos = _periodos_semanales_sabado_a_viernes()
    del_mes = periodos[periodos["FechaFin"] >= pd.Timestamp("2026-10-31")]
    movimientos = _movimientos_con_isn_en(periodos, [(251, "ISN", 0.03)])
    # El periodo 100 (septiembre) se pagó en noviembre: entra aunque no toque el mes.
    pagado = _pagado(periodos, [100, 105], movimientos)
    empleados = _empleados_minimos().assign(Entidad="MIC")
    resultado = construir_libro_isn(
        del_mes, movimientos[movimientos["IdPeriodo"].isin(del_mes["IdPeriodo"])], empleados,
        EncabezadoIsn("Demo", 2026, 11), {}, str(tmp_path / "isn.xlsx"), pagado)

    assert "Base del mes: $2,000.00" in resultado.resumen
    assert "ISN calculado: $60.00" in resultado.resumen
    assert any("no tienen JAL" in a and "A01 Ana Demo (MIC)" in a for a in resultado.advertencias)
    libro = load_workbook(tmp_path / "isn.xlsx")
    hoja = libro["ISN mensual"]
    assert hoja["B6"].value == "Fecha de pago del CFDI (lo pagado en el mes)"
    assert "no tienen JAL" in hoja["A7"].value
    nombres = [c.value for c in hoja["A"]]
    assert "Fecha de pago del CFDI (lo pagado en el mes) (elegido)" in nombres
    assert "Fecha fin del periodo dentro del mes" in nombres      # los otros criterios siguen para comparar
    empleado = libro["Por empleado"]
    assert [c.value for c in empleado[1]][3] == "Entidad" and empleado["D2"].value == "MIC"
    assert empleado["D2"].fill.fgColor.rgb.endswith("FFC7CE")
    assert empleado["E2"].value == pytest.approx(2000.0) and empleado["H2"].value == "13/11/2026"


def test_por_fecha_de_pago_sin_recibos_lo_dice(tmp_path):
    periodos = _periodos_de_noviembre()
    movimientos = _movimientos_por_periodo(periodos)
    with pytest.raises(ValueError, match="timbrados"):
        construir_libro_isn(periodos, movimientos, _empleados_minimos(), EncabezadoIsn("Demo", 2026, 11),
                            {"criterio": "fecha_pago"}, str(tmp_path / "isn.xlsx"), _pagado(periodos, [], movimientos))


def test_todos_los_periodos_del_mes_pagados_no_truena(tmp_path):
    periodos = _periodos_de_noviembre()
    movimientos = _movimientos_por_periodo(periodos)
    pagado = _pagado(periodos, [int(i) for i in periodos["IdPeriodo"]], movimientos)
    resultado = construir_libro_isn(periodos, movimientos, _empleados_minimos(), EncabezadoIsn("Demo", 2026, 11),
                                    {}, str(tmp_path / "isn.xlsx"), pagado)
    assert f"Base del mes: ${1000 * len(periodos):,.2f}" in resultado.resumen


def test_el_aviso_de_entidad_no_lista_a_todos():
    empleados = pd.DataFrame([{"IdEmpleado": i, "Codigo": f"E{i}", "Nombre": "Demo", "Entidad": "NLE"}
                              for i in range(1, 6)])
    movimientos = pd.DataFrame([{"IdEmpleado": i, "TipoConcepto": "P"} for i in range(1, 6)])
    aviso = describir_otras_entidades(movimientos, empleados)[0]
    assert aviso.startswith("5 trabajador(es)") and "E3 Demo (NLE); y 2 más" in aviso and "E4" not in aviso
