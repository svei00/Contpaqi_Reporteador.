"""Pestañas Nómina / Contabilidad: qué empresas se listan y qué se recuerda de cada una. Sin ventana ni BD."""

from acceso_datos.introspeccion import BaseDeDatosContpaqi
from config import perfiles
from reportes.registro import AREA_CONTABILIDAD, AREA_NOMINA, CATALOGO_REPORTES, reportes_de_area
from ui.ventana import App

EMPRESAS = [BaseDeDatosContpaqi("ctNomina", "Nóminas", "Demo"),
            BaseDeDatosContpaqi("ctContable", "Contabilidad", "ctContable"),
            BaseDeDatosContpaqi("document_x", "Otro", "document_x")]


def _empresas_de(area):
    app = App.__new__(App)  # sin ventana
    app._area, app._empresas_descubiertas = area, EMPRESAS
    return [empresa.nombre_bd for empresa in app._empresas_visibles()]


def test_cada_pestana_lista_solo_las_bases_de_su_sistema():
    assert _empresas_de(AREA_NOMINA) == ["ctNomina"]
    assert _empresas_de(AREA_CONTABILIDAD) == ["ctContable"]


def test_cada_pestana_tiene_sus_reportes():
    assert [r.id for r in reportes_de_area(AREA_CONTABILIDAD)] == ["balanza_comprobacion", "auxiliar_cuentas",
                                                                  "polizas_del_periodo",
                                                                  "catalogo_cuentas", "para_el_papel", "paquete_de_cierre"]
    assert len(reportes_de_area(AREA_NOMINA)) == len(CATALOGO_REPORTES) - len(reportes_de_area(AREA_CONTABILIDAD))


def test_cada_pestana_arranca_con_su_reporte():
    app = App.__new__(App)  # sin ventana
    app._reporte_por_area, app._ultimo_acceso = {}, {"reporte": "isn_mensual"}
    app._area = AREA_NOMINA
    assert app._reporte_inicial() == "isn_mensual"
    app._area = AREA_CONTABILIDAD
    assert app._reporte_inicial() == "balanza_comprobacion"
    app._area, app._reporte_por_area = AREA_NOMINA, {AREA_NOMINA: "lista_de_raya"}
    assert app._reporte_inicial() == "lista_de_raya"


def test_cada_pestana_recuerda_su_empresa(tmp_path):
    ruta = str(tmp_path / "profiles.json")
    perfiles.guardar_ultimo_acceso("S", "sql", "sa", "D", "ctNomina", ruta=ruta, area=AREA_NOMINA)
    anterior = perfiles.obtener_ultimo_acceso(ruta)["base_de_datos"]
    perfiles.guardar_ultimo_acceso("S", "sql", "sa", "D", anterior, ruta=ruta, area=AREA_CONTABILIDAD,
                                   base_contabilidad="ctContable")
    perfiles.guardar_ultimo_acceso("S", "sql", "sa", "D", anterior, ruta=ruta)  # no manda nada nuevo
    acceso = perfiles.obtener_ultimo_acceso(ruta)
    assert (acceso["base_de_datos"], acceso["base_contabilidad"], acceso["area"]) == (
        "ctNomina", "ctContable", AREA_CONTABILIDAD)


def test_al_cambiar_de_servidor_se_olvida_la_empresa_contable(tmp_path):
    ruta = str(tmp_path / "profiles.json")
    perfiles.guardar_ultimo_acceso("S", "sql", "sa", "D", ruta=ruta, base_contabilidad="ctContable")
    perfiles.guardar_ultimo_acceso("OTRO", "sql", "sa", "D", ruta=ruta)
    assert "base_contabilidad" not in perfiles.obtener_ultimo_acceso(ruta)
