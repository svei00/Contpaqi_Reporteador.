"""Red de seguridad: los 6 reportes de la iteración 2, recalculados con LibreOffice, no deben traer
ningún error de fórmula (#NAME?, #VALUE!, #REF!, #DIV/0!, Err:xxx) en ninguna celda de ninguna hoja.

Una fórmula mal escrita no truena al guardar el .xlsx (openpyxl solo guarda texto); solo se ve al
abrirlo en Excel. Esta prueba la hace visible.
"""

import datetime

import pytest
from openpyxl import load_workbook

import fabrica_datos_raya as fabrica
from reportes.datasets.contexto_de_generacion import CoberturaResuelta
from reportes.predefinidos.acumulado_conceptos import construir_libro_acumulado_conceptos
from reportes.predefinidos.altas_bajas import construir_libro_altas_bajas
from reportes.predefinidos.comparativo_periodos import PeriodoComparado, construir_libro_comparativo_periodos
from reportes.predefinidos.dispersion_bancaria import construir_libro_dispersion_bancaria
from reportes.predefinidos.obligaciones_patronales import construir_libro_obligaciones_patronales
from reportes.predefinidos.provision_aguinaldo_vacaciones import construir_libro_provision_aguinaldo_vacaciones

pytestmark = pytest.mark.skipif(fabrica.buscar_libreoffice() is None, reason="LibreOffice no está disponible")
COBERTURA = CoberturaResuelta("Periodos 47–48", "Semanal 47-48-2026", 2)
OPCIONES = {"nombre_empresa": "Empresa Demo SA de CV"}


def _dispersion(ruta):
    return construir_libro_dispersion_bancaria(
        fabrica.construir_movimientos_falsos(), fabrica.construir_empleados_falsos(),
        fabrica.construir_datos_bancarios_falsos(), fabrica.construir_cobertura_falsa(), ruta, dict(OPCIONES))


def _comparativo(ruta):
    return construir_libro_comparativo_periodos(
        fabrica.construir_movimientos_de_dos_periodos_falsos(), fabrica.construir_empleados_con_alta_falsos(),
        PeriodoComparado(fabrica.ID_PERIODO_A, "A", "Per. 47"), PeriodoComparado(fabrica.ID_PERIODO_B, "B", "Per. 48"),
        ruta, dict(OPCIONES))


def _acumulado(ver_por):
    def construir(ruta):
        return construir_libro_acumulado_conceptos(
            fabrica.construir_movimientos_de_dos_periodos_falsos(), fabrica.construir_empleados_con_alta_falsos(),
            COBERTURA, ruta, {**OPCIONES, "ver_por": ver_por})
    return construir


def _altas_bajas(ruta):
    return construir_libro_altas_bajas(
        fabrica.construir_empleados_con_alta_falsos(), fabrica.construir_fechas_laborales_falsas(),
        datetime.date(2026, 11, 1), datetime.date(2026, 11, 30), ruta, dict(OPCIONES))


def _obligaciones(ruta):
    return construir_libro_obligaciones_patronales(
        fabrica.construir_movimientos_falsos(), fabrica.construir_empleados_falsos(), COBERTURA, ruta, dict(OPCIONES))


def _provision(ruta):
    return construir_libro_provision_aguinaldo_vacaciones(
        fabrica.construir_empleados_con_alta_falsos(), fabrica.construir_fechas_laborales_falsas(), ruta,
        {**OPCIONES, "fecha_corte": "31/12/2026"})


@pytest.mark.parametrize("construir", [
    _dispersion, _comparativo, _acumulado("concepto"), _acumulado("trabajador"), _altas_bajas, _obligaciones,
    _provision], ids=["dispersion", "comparativo", "acumulado_concepto", "acumulado_trabajador", "altas_bajas",
                      "obligaciones", "provision"])
def test_ninguna_celda_recalculada_trae_error_de_formula(tmp_path, construir):
    ruta = tmp_path / "reporte.xlsx"
    construir(str(ruta))
    libro = load_workbook(fabrica.recalcular_con_libreoffice(ruta, tmp_path / "rec"), data_only=True)
    errores = [f"{hoja.title}!{celda.coordinate}={celda.value}" for hoja in libro.worksheets
               for fila in hoja.iter_rows() for celda in fila
               if isinstance(celda.value, str) and (celda.value.startswith("#") or celda.value.startswith("Err:"))]
    assert errores == []
