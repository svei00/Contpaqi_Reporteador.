import contextlib

import pandas as pd
import pytest
from openpyxl import load_workbook

import fabrica_datos_raya as fabrica
from reportes.datasets.neto_empleados import CLASE_DEDUCCION, CLASE_OBLIGACION, CLASE_PERCEPCION
from reportes.datasets.rubros_obligaciones import (
    RUBRO_IMSS, RUBRO_ISN, RUBRO_OTRAS, RUBRO_RCV_INFONAVIT, clasificar_rubro, extraer_obligaciones)
from reportes.datasets.contexto_de_generacion import CoberturaResuelta
from reportes.predefinidos import obligaciones_patronales
from reportes.predefinidos.obligaciones_patronales import (
    calcular_totales_por_rubro, construir_libro_obligaciones_patronales, resumir_por_concepto, unir_con_empleados)

SIN_LIBREOFFICE = fabrica.buscar_libreoffice() is None
COBERTURA = CoberturaResuelta("Noviembre 2026 · Periodos 44–48", "Semanal Noviembre 2026", 5)


def _movimientos_con_isn_partido() -> pd.DataFrame:
    """La lista de raya base + el ISN partido en dos conceptos tipo O (2 % y 1 %) para el empleado 1."""
    adicional = pd.DataFrame([
        fabrica._fila_de_movimiento(fabrica.ID_PERIODO, 1, 256, 256, "O", "1% Impuesto estatal adicional", 50.00),
        fabrica._fila_de_movimiento(fabrica.ID_PERIODO, 1, 257, 257, "O", "Aportación varia", 10.00)])
    return pd.concat([fabrica.construir_movimientos_falsos(), adicional], ignore_index=True)


def _construir(tmp_path, movimientos=None, nombre="obligaciones.xlsx", empleados=None, **opciones):
    ruta = tmp_path / nombre
    opciones.setdefault("nombre_empresa", "Empresa Demo SA de CV")
    resultado = construir_libro_obligaciones_patronales(
        fabrica.construir_movimientos_falsos() if movimientos is None else movimientos,
        fabrica.construir_empleados_falsos() if empleados is None else empleados, COBERTURA, str(ruta), opciones)
    return ruta, resultado


# ───────────── clasificación en rubros ─────────────
@pytest.mark.parametrize("clase, descripcion, esperado", [
    (CLASE_OBLIGACION, "I.M.S.S. empresa", (RUBRO_IMSS, "Patrón")),
    (CLASE_OBLIGACION, "Riesgo de trabajo", (RUBRO_IMSS, "Patrón")),
    (CLASE_OBLIGACION, "Guardería", (RUBRO_IMSS, "Patrón")),
    (CLASE_OBLIGACION, "SAR", (RUBRO_RCV_INFONAVIT, "Patrón")),
    (CLASE_OBLIGACION, "Infonavit empresa", (RUBRO_RCV_INFONAVIT, "Patrón")),
    (CLASE_OBLIGACION, "Cesantía y vejez patronal", (RUBRO_RCV_INFONAVIT, "Patrón")),
    (CLASE_OBLIGACION, "2% Impuesto estatal", (RUBRO_ISN, "Patrón")),
    (CLASE_OBLIGACION, "Impuesto sobre nómina", (RUBRO_ISN, "Patrón")),
    (CLASE_OBLIGACION, "I.S.N.", (RUBRO_ISN, "Patrón")),
    (CLASE_OBLIGACION, "Aportación varia", (RUBRO_OTRAS, "Patrón")),
    (CLASE_DEDUCCION, "I.M.S.S.", (RUBRO_IMSS, "Trabajador")),
    (CLASE_DEDUCCION, "Crédito Infonavit", (RUBRO_RCV_INFONAVIT, "Trabajador")),
    (CLASE_DEDUCCION, "I.S.R. (sp)", None),
    (CLASE_DEDUCCION, "Ajuste al neto", None),
    (CLASE_PERCEPCION, "Sueldo", None),
])
def test_clasificar_rubro(clase, descripcion, esperado):
    assert clasificar_rubro(clase, descripcion) == esperado


def test_impuesto_estatal_gana_a_otras_coincidencias():
    # "Impuesto estatal educación y asistencia" no debe caer en otro rubro por contener palabras sueltas.
    assert clasificar_rubro(CLASE_OBLIGACION, "Impuesto estatal para educación y asistencia social") == (RUBRO_ISN, "Patrón")


def test_extraer_obligaciones_toma_las_tipo_o_y_las_cuotas_obreras():
    obligaciones = extraer_obligaciones(fabrica.construir_movimientos_falsos())
    assert set(obligaciones["Rubro"]) == {RUBRO_IMSS, RUBRO_RCV_INFONAVIT, RUBRO_ISN}
    assert set(obligaciones["DescripcionConcepto"]) == {
        "SAR", "2% Impuesto estatal", "Riesgo de trabajo", "I.M.S.S. empresa", "Infonavit empresa", "Guardería",
        "I.M.S.S."}                                                       # esta última es la deducción obrera
    assert extraer_obligaciones(fabrica.construir_movimientos_falsos().iloc[0:0]).empty


def test_totales_por_rubro_coinciden_con_la_lista_de_raya_de_referencia():
    obligaciones, _ = unir_con_empleados(extraer_obligaciones(fabrica.construir_movimientos_falsos()),
                                         fabrica.construir_empleados_falsos())
    totales = calcular_totales_por_rubro(resumir_por_concepto(obligaciones))
    assert totales[RUBRO_IMSS] == {"patron": 3617.40, "trabajador": 176.10, "total": 3793.50}   # 872.72+2,599.24+145.44 ; 3 x 58.70
    assert totales[RUBRO_RCV_INFONAVIT] == {"patron": 1018.20, "trabajador": 0.0, "total": 1018.20}
    assert totales[RUBRO_ISN] == {"patron": 396.96, "trabajador": 0.0, "total": 396.96}
    assert round(sum(t["patron"] for t in totales.values()), 2) == 5032.56   # las obligaciones de la lista de ContpaqI


def test_isn_partido_en_dos_conceptos_se_suma_en_un_solo_rubro():
    obligaciones, _ = unir_con_empleados(extraer_obligaciones(_movimientos_con_isn_partido()),
                                         fabrica.construir_empleados_falsos())
    resumen = resumir_por_concepto(obligaciones)
    isn = resumen[resumen["Rubro"] == RUBRO_ISN]
    assert sorted(isn["Numero"]) == [251, 256] and round(isn["Importe"].sum(), 2) == 446.96
    assert calcular_totales_por_rubro(resumen)[RUBRO_ISN]["total"] == 446.96
    assert calcular_totales_por_rubro(resumen)[RUBRO_OTRAS]["total"] == 10.00


def test_conceptos_en_cero_no_aparecen():
    cero = pd.DataFrame([fabrica._fila_de_movimiento(fabrica.ID_PERIODO, 1, 258, 258, "O", "SAR anulado", 0.0)])
    obligaciones, _ = unir_con_empleados(
        extraer_obligaciones(pd.concat([fabrica.construir_movimientos_falsos(), cero], ignore_index=True)),
        fabrica.construir_empleados_falsos())
    assert 258 not in list(resumir_por_concepto(obligaciones)["Numero"])


# ───────────── el libro ─────────────
def test_hojas_y_estructura_por_concepto(tmp_path):
    ruta, resultado = _construir(tmp_path)
    libro = load_workbook(ruta)
    assert libro.sheetnames == ["Resumen por rubro", "Por concepto", "Por trabajador"]
    hoja = libro["Por concepto"]
    assert [c.value for c in hoja[6]] == ["Rubro", "Origen", "Número", "Concepto", "Importe acumulado", "Trabajadores"]
    assert hoja["D7"].value == "Rubro: IMSS"                                  # fila-título del primer rubro
    textos = {hoja.cell(row=f, column=4).value: f for f in range(7, hoja.max_row + 1) if hoja.cell(row=f, column=4).value}
    assert "Subtotal IMSS — 4 conceptos" in textos                              # empresa, riesgo, guardería + I.M.S.S. obrero
    assert "TOTAL A PAGAR (patrón + trabajador)" in textos
    assert hoja.page_setup.orientation == "landscape" and hoja.freeze_panes == "A7"
    assert resultado.trabajadores == 7 and "TOTAL A PAGAR: $5,208.66" in resultado.resumen


def test_hoja_resumen_usa_sumifs_sobre_por_concepto(tmp_path):
    ruta, _ = _construir(tmp_path)
    resumen = load_workbook(ruta)["Resumen por rubro"]
    assert [c.value for c in resumen[6]] == ["Rubro", "Cuota patronal", "Cuota obrera / retención", "Total a pagar"]
    assert [resumen.cell(row=f, column=1).value for f in (7, 8, 9)] == ["IMSS", "RCV / Infonavit", "ISN"]
    assert resumen["B7"].value.startswith("=SUMIFS('Por concepto'!$E$")
    assert '"Patrón")' in resumen["B7"].value and '"Trabajador")' in resumen["C7"].value
    assert resumen["D7"].value == "=B7+C7" and resumen["B10"].value == "=SUBTOTAL(9,B7:B9)"
    assert resumen["A10"].value == "TOTAL"


def test_hoja_por_trabajador_columnas_contiguas_por_rubro(tmp_path):
    ruta, _ = _construir(tmp_path)
    hoja = load_workbook(ruta)["Por trabajador"]
    titulos = [c.value for c in hoja[6]]
    assert titulos[:3] == ["Código", "Nombre", "Departamento"]
    # Dentro de un rubro: primero lo del patrón (por número de concepto) y al final la cuota obrera.
    assert titulos[3:7] == ["IMSS · 252 Riesgo de trabajo", "IMSS · 253 I.M.S.S. empresa", "IMSS · 255 Guardería",
                            "IMSS · 52 I.M.S.S. (obrero)"]
    assert titulos[7:9] == ["RCV / Infonavit · 250 SAR", "RCV / Infonavit · 254 Infonavit empresa"]
    assert titulos[-4:] == ["Total IMSS", "Total RCV / Infonavit", "Total ISN", "Total a pagar"]
    assert hoja["B14"].value == "TOTAL — 7 trabajadores"
    letras = {t: c.column_letter for t, c in zip(titulos, hoja[6])}
    assert hoja[f"{letras['Total a pagar']}7"].value == f"=SUM({letras['Total IMSS']}7:{letras['Total ISN']}7)"
    assert hoja[f"{letras['Total ISN']}7"].value == f"=SUM({letras['ISN · 251 2% Impuesto estatal']}7:{letras['ISN · 251 2% Impuesto estatal']}7)"


@pytest.mark.skipif(SIN_LIBREOFFICE, reason="LibreOffice no está disponible")
def test_totales_recalculados_por_rubro(tmp_path):
    ruta, _ = _construir(tmp_path)
    libro = load_workbook(fabrica.recalcular_con_libreoffice(ruta, tmp_path / "rec"), data_only=True)
    resumen = libro["Resumen por rubro"]
    esperado = {"IMSS": (3617.40, 176.10, 3793.50), "RCV / Infonavit": (1018.20, 0.0, 1018.20),
                "ISN": (396.96, 0.0, 396.96)}
    for fila in (7, 8, 9):
        patron, trabajador, total = esperado[resumen.cell(row=fila, column=1).value]
        assert round(resumen.cell(row=fila, column=2).value, 2) == patron
        assert round(resumen.cell(row=fila, column=3).value, 2) == trabajador
        assert round(resumen.cell(row=fila, column=4).value, 2) == total
    assert round(resumen["D10"].value, 2) == 5208.66
    por_trabajador = libro["Por trabajador"]
    titulos = [c.value for c in por_trabajador[6]]
    total_general = por_trabajador.cell(row=14, column=titulos.index("Total a pagar") + 1).value
    assert round(total_general, 2) == 5208.66


@pytest.mark.skipif(SIN_LIBREOFFICE, reason="LibreOffice no está disponible")
def test_isn_partido_recalculado_suma_ambos_conceptos(tmp_path):
    ruta, _ = _construir(tmp_path, movimientos=_movimientos_con_isn_partido())
    libro = load_workbook(fabrica.recalcular_con_libreoffice(ruta, tmp_path / "rec"), data_only=True)
    resumen = libro["Resumen por rubro"]
    filas = {resumen.cell(row=f, column=1).value: f for f in range(7, 12)}
    assert round(resumen.cell(row=filas["ISN"], column=4).value, 2) == 446.96
    assert round(resumen.cell(row=filas["Otras obligaciones"], column=4).value, 2) == 10.00


# ───────────── validaciones ─────────────
def test_sin_movimientos_o_sin_obligaciones(tmp_path):
    with pytest.raises(ValueError, match="no tiene movimientos"):
        _construir(tmp_path, movimientos=fabrica.construir_movimientos_falsos().iloc[0:0])
    solo_percepciones = fabrica.construir_movimientos_falsos()
    solo_percepciones = solo_percepciones[solo_percepciones["TipoConcepto"] == "P"]
    with pytest.raises(ValueError, match="No se encontraron obligaciones patronales"):
        _construir(tmp_path, movimientos=solo_percepciones)


def test_empleados_fuera_del_filtro_generan_advertencia(tmp_path):
    empleados = fabrica.construir_empleados_falsos().iloc[:5]
    _, resultado = _construir(tmp_path, empleados=empleados)
    assert resultado.trabajadores == 5
    assert any("2 empleado(s) con movimientos no se encontraron" in a for a in resultado.advertencias)


# ───────────── logo ─────────────
def test_encabezado_con_y_sin_logo(tmp_path):
    ruta, _ = _construir(tmp_path)
    for hoja in load_workbook(ruta).worksheets:
        assert hoja["A1"].value == "Empresa Demo SA de CV" and len(hoja._images) == 0
    (tmp_path / "l").mkdir()
    ruta_logo, _ = _construir(tmp_path / "l", ruta_logo=fabrica.crear_logo_png(tmp_path / "logo.png"))
    for hoja in load_workbook(ruta_logo).worksheets:
        assert len(hoja._images) == 1
        fabrica.comprobar_texto_junto_al_logo(hoja, "Empresa Demo SA de CV")


# ───────────── generador con BD ─────────────
def test_generador_pasa_los_ids_de_la_cobertura(tmp_path, monkeypatch):
    fabrica.instalar_cobertura_falsa(monkeypatch, [4401, 4402, 4403], descripcion="Periodos 44–46",
                                     etiqueta_archivo="Semanal 44-46-2026")
    consultados = []

    @contextlib.contextmanager
    def conexion_falsa(datos, bd):
        yield None, None

    monkeypatch.setattr(obligaciones_patronales, "conexion_con_esquema", conexion_falsa)
    monkeypatch.setattr(obligaciones_patronales, "consultar_empleados", lambda *a, **k: fabrica.construir_empleados_falsos())
    monkeypatch.setattr(obligaciones_patronales, "consultar_movimientos",
                        lambda c, e, ids: (consultados.append(ids) or fabrica.construir_movimientos_falsos(), ["aviso"]))
    monkeypatch.setattr(obligaciones_patronales, "nombre_de_empresa_para_encabezado", lambda c, bd, o: "Empresa Desde BD")
    resultado = obligaciones_patronales.generar_obligaciones_patronales(
        None, "ctDEMO", str(tmp_path / "g.xlsx"), {"cobertura": "rango"})
    assert consultados == [[4401, 4402, 4403]] and resultado.advertencias == ["aviso"]
    assert load_workbook(tmp_path / "g.xlsx")["Resumen por rubro"]["A3"].value == "Periodos 44–46"
