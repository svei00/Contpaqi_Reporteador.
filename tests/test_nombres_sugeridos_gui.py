"""Los nombres de archivo que la GUI sugiere deben ser reconocidos por PATRONES_DE_NOMBRE_SUGERIDO.

Si un patrón no reconoce el nombre que la propia aplicación sugirió, al cambiar de periodo o de reporte
la ventana lo tomaría por un nombre "personalizado" y dejaría de actualizarlo (un error que ya pasó con los
rangos tipo "Semanal 47-48-2026"). Aquí no se abre ninguna ventana: solo se importa el módulo.

También se vigila que `run.bat` siga lanzando la aplicación y avise de las librerías que falten.
"""
import os

import pytest

from reportes.registro import CATALOGO_REPORTES
from ui.paneles_registro import PANELES_DE_FILTROS
from ui.ventana import App

NOMBRES_QUE_SUGIERE_LA_APLICACION = [
    "Trabajadores Activos al 03-12-2026.xlsx",
    "Todos los Trabajadores al 03-12-2026.xlsx",
    "Lista de raya.xlsx",
    "Lista de raya Semanal 48-2026.xlsx",
    "Lista de raya Semanal 44-48-2026.xlsx",
    "Lista de raya Semanal Noviembre 2026.xlsx",
    "Lista de raya Semanal Acumulado 1-48-2026.xlsx",
    "ISN Noviembre 2026.xlsx",
    "Validacion de datos al 03-12-2026.xlsx",
    "Dispersion.xlsx",
    "Dispersion Semanal 48-2026.xlsx",
    "Dispersion Semanal 47-48-2026.xlsx",
    "Dispersion Semanal Noviembre 2026.xlsx",
    "Comparativo periodos.xlsx",
    "Comparativo periodos 47 vs 48 2026.xlsx",
    "Acumulado por concepto Noviembre 2026.xlsx",
    "Acumulado por trabajador Semanal 44-48-2026.xlsx",
    "Acumulado por concepto Semanal Acumulado 1-48-2026.xlsx",
    "Acumulado por concepto.xlsx",
    "Altas y bajas.xlsx",
    "Altas y bajas 01-11-2026 al 30-11-2026.xlsx",
    "Altas 01-11-2026 al 30-11-2026.xlsx",
    "Bajas 01-11-2026 al 30-11-2026.xlsx",
    "Obligaciones patronales.xlsx",
    "Obligaciones patronales Semanal Noviembre 2026.xlsx",
    "Obligaciones patronales Quincenal 23-24-2026.xlsx",
    "Provision aguinaldo y vacaciones.xlsx",
    "Provision aguinaldo y vacaciones al 03-12-2026.xlsx",
    "Balanza de Comprobacion 10-2026.xlsx",
]


@pytest.mark.parametrize("nombre", NOMBRES_QUE_SUGIERE_LA_APLICACION)
def test_el_patron_reconoce_el_nombre_sugerido(nombre):
    assert App._es_nombre_sugerido(os.path.join("C:\\salida", nombre))


@pytest.mark.parametrize("nombre", ["mi_archivo_a_mano.xlsx", "Dispersion de diciembre revisada.xlsx",
                                    "Reporte_Empleados.xlsx", "Comparativo final.xlsx"])
def test_un_nombre_personalizado_no_se_confunde_con_uno_sugerido(nombre):
    assert not App._es_nombre_sugerido(nombre)


def test_cada_reporte_del_catalogo_tiene_su_nombre_y_sus_paneles_existen():
    """Agregar un reporte al catálogo sin darle nombre sugerido o con una clave de panel inexistente se nota aquí."""
    claves_de_panel = {panel.clave for panel in PANELES_DE_FILTROS}
    claves_sin_panel_a_proposito = {"departamentos", "incluir_obligaciones", "nss_con_guiones", "cobertura_ejercicio", "cobertura_salida"}
    for reporte in CATALOGO_REPORTES:
        assert set(reporte.filtros_usados) <= claves_de_panel | claves_sin_panel_a_proposito, reporte.id
    for panel in PANELES_DE_FILTROS:
        for nombre_de_metodo in (panel.construir, panel.leer_opciones, panel.leer_memoria, panel.restaurar_memoria):
            assert nombre_de_metodo is None or hasattr(App, nombre_de_metodo), f"{panel.clave}: falta App.{nombre_de_metodo}"
    # Los métodos de nombre sugerido se arman por reporte; no deben faltar para ninguno.
    class AppSinVentana(App):
        def __init__(self):  # no se crea la ventana
            pass
    sugeridos = AppSinVentana()._nombres_sugeridos_por_reporte()
    assert {reporte.id for reporte in CATALOGO_REPORTES} <= set(sugeridos)


def _leer_del_proyecto(nombre, codificacion):
    carpeta_del_proyecto = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    with open(os.path.join(carpeta_del_proyecto, nombre), encoding=codificacion) as archivo:
        return archivo.read()


def test_run_bat_solo_delega_en_el_vbs_sin_dejar_consola():
    contenido = _leer_del_proyecto("run.bat", "ascii")
    assert "Reporteador.vbs" in contenido and "wscript" in contenido
    assert "pause" not in contenido.lower()  # un pause dejaria la ventana de consola abierta


def test_vbs_usa_pythonw_comprueba_librerias_y_no_deja_ventana():
    contenido = _leer_del_proyecto("Reporteador.vbs", "cp1252")
    assert "pythonw" in contenido and "app\\main.py" in contenido
    assert "pip install -r requirements.txt" in contenido
    for libreria in ("pyodbc", "pandas", "openpyxl", "keyring", "PIL"):
        assert libreria in contenido
    # La app se lanza oculta y sin esperar: ultima linea ejecutable del script.
    assert 'VENTANA_OCULTA, False' in contenido
    # VBScript lee ANSI: sin acentos para que no se vean mal.
    assert contenido.isascii()
