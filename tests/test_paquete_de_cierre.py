"""Paquete de cierre: qué piezas van, que un fallo no detenga a las demás y el índice (sin base de datos)."""

import datetime
import os

import pytest
from openpyxl import Workbook, load_workbook

import consola
from acceso_datos.conexion import DatosConexion
from reportes.predefinidos import paquete_de_cierre as cierre
from reportes.registro import ResultadoReporte

DATOS = DatosConexion("SERVIDOR", "driver", "sa", "x", "sql")


def test_nombres_y_mes_anterior(tmp_path):
    assert cierre.mes_anterior(2026, 11) == (2026, 10)
    assert cierre.mes_anterior(2027, 1) == (2026, 12)
    assert cierre.nombre_de_carpeta_del_mes(2) == "02. Febrero"
    assert cierre.ruta_sugerida_del_paquete("C", 2026, 11) == os.path.join(
        "C", "11. Noviembre", "Paquete de cierre 11-2026.xlsx")


def test_la_balanza_no_pisa_la_de_contpaqi_y_se_compara_con_ella(tmp_path):
    libre = cierre.pieza_de_balanza(str(tmp_path), "conta", 2027, 1)
    assert libre.archivo == "Balanza de Comprobacion 12-2026.xlsx" and "ruta_comparar" not in libre.opciones

    de_contpaqi = tmp_path / "Balanza de Comprobacion 10-2026.xlsx"
    Workbook().save(de_contpaqi)
    pieza = cierre.pieza_de_balanza(str(tmp_path), "conta", 2026, 11)
    assert pieza.archivo == "Balanza de Comprobacion 10-2026 (reporteador).xlsx"
    assert pieza.opciones == {"ejercicio": 2026, "periodo": 10, "ruta_comparar": str(de_contpaqi)}


def test_el_auxiliar_va_de_enero_al_fin_del_mes():
    pieza = cierre.pieza_de_auxiliar("conta", 2026, 11, "205-01-000")
    assert pieza.opciones["fecha_desde"] == datetime.date(2026, 1, 1)
    assert pieza.opciones["fecha_hasta"] == datetime.date(2026, 11, 30)
    assert pieza.opciones["cuenta_desde"] == pieza.opciones["cuenta_hasta"] == "20501000"


def test_lista_y_obligaciones_una_por_tipo_de_periodo():
    piezas = cierre.piezas_por_tipo_de_periodo("nom", 2026, 11, "fecha_fin", [(1, "Semanal"), (2, "Quincenal")])
    assert [p.archivo for p in piezas] == [
        "Lista de raya Semanal Noviembre 2026.xlsx", "Obligaciones patronales Semanal Noviembre 2026.xlsx",
        "Lista de raya Quincenal Noviembre 2026.xlsx", "Obligaciones patronales Quincenal Noviembre 2026.xlsx"]
    assert piezas[2].opciones["id_tipo_periodo"] == 2 and piezas[2].opciones["cobertura"] == "mes"


def _generador_de_mentira(resultado=None, error=None):
    def generar(datos, base_de_datos, ruta, opciones):
        if error:
            raise error
        Workbook().save(ruta)
        return resultado or ResultadoReporte(1, 1, resumen=["Base: $10.00"])
    return generar


@pytest.fixture
def piezas_de_mentira(monkeypatch):
    """Cambia los generadores reales por unos que escriben un Excel vacío; el ISN avisa y el auxiliar falla."""
    monkeypatch.setattr(cierre, "generar_balanza_comprobacion", _generador_de_mentira())
    monkeypatch.setattr(cierre, "generar_auxiliar_cuentas", _generador_de_mentira(error=ValueError("sin cuenta")))
    monkeypatch.setattr(cierre, "generar_isn_mensual", _generador_de_mentira(
        ResultadoReporte(1, 1, advertencias=["entidad distinta"], pendientes=["algo pendiente"])))
    monkeypatch.setattr(cierre, "generar_lista_de_raya", _generador_de_mentira())
    monkeypatch.setattr(cierre, "generar_obligaciones_patronales", _generador_de_mentira(error=PermissionError()))
    monkeypatch.setattr(cierre, "consultar_tipos_con_nomina", lambda *a: [(1, "Semanal")])
    monkeypatch.setattr(cierre.perfiles, "obtener_memoria_empresa", lambda *a: {})
    monkeypatch.setattr(cierre.logos, "ruta_logo_de_empresa", lambda *a: None)


def test_un_fallo_no_detiene_el_paquete_y_el_indice_lo_dice(tmp_path, piezas_de_mentira):
    ruta = cierre.ruta_sugerida_del_paquete(str(tmp_path), 2026, 11)
    resultado = cierre.generar_paquete_de_cierre(
        DATOS, "conta", ruta, {"ejercicio": 2026, "mes": 11, "base_de_nomina": "nom", "nombre_empresa": "Demo"})

    assert resultado.filas_exportadas == 3
    assert sorted(os.listdir(os.path.dirname(ruta))) == [
        "Balanza de Comprobacion 10-2026.xlsx", "ISN Noviembre 2026.xlsx",
        "Lista de raya Semanal Noviembre 2026.xlsx", "Paquete de cierre 11-2026.xlsx"]
    assert "Auxiliar 205-01-000: NO se generó. sin cuenta" in resultado.advertencias
    assert "ISN del mes: entidad distinta" in resultado.advertencias
    assert any("está abierto en Excel" in a for a in resultado.advertencias)
    assert resultado.pendientes == ["ISN del mes: algo pendiente"]

    hoja = load_workbook(ruta)["Cierre"]
    filas = [tuple(c.value for c in fila[:3]) for fila in hoja.iter_rows()]
    assert ("ISN del mes", "Revisar", "ISN Noviembre 2026.xlsx") in filas
    assert ("Auxiliar 205-01-000", "No se generó", None) in filas
    assert ("Auxiliar 205-01-000", "No se generó", "sin cuenta") in filas
    assert ("ISN del mes", "Pendiente", "algo pendiente") in filas
    enlaces = [c.hyperlink.target for c in hoja["C"] if c.hyperlink]
    assert "ISN Noviembre 2026.xlsx" in enlaces


def test_sin_empresa_de_nomina_o_sin_carpeta_del_cliente_no_empieza(tmp_path):
    ruta = str(tmp_path / "no-existe" / "11. Noviembre" / "p.xlsx")
    with pytest.raises(ValueError, match="Nóminas"):
        cierre.generar_paquete_de_cierre(DATOS, "conta", ruta, {"ejercicio": 2026, "mes": 11})
    with pytest.raises(ValueError, match="carpeta del cliente"):
        cierre._preparar_carpeta(ruta)


def test_el_comando_cierre_completa_con_lo_recordado():
    assert consola.ejercicio_del_ultimo_mes(12, datetime.date(2027, 1, 5)) == 2026
    assert consola.ejercicio_del_ultimo_mes(11, datetime.date(2026, 12, 7)) == 2026
    opciones = consola.leer_argumentos(["cierre", "--periodo", "11", "--ejercicio", "2026"])
    consola.completar_cierre_con_la_memoria(
        opciones, {"carpeta_de_cierre": "C", "base_de_nomina": "nom"})
    _, ruta, propias = consola.preparar_cierre(opciones)
    assert ruta == os.path.join("11. Noviembre", "Paquete de cierre 11-2026.xlsx")
    assert propias["base_de_nomina"] == "nom" and opciones.salida == "C"
    with pytest.raises(ValueError, match="--nomina"):
        consola.completar_cierre_con_la_memoria(
            consola.leer_argumentos(["cierre", "--periodo", "11", "--salida", "C"]), {})


def test_reconoce_a_la_empresa_de_nomina_aunque_no_traiga_el_regimen():
    from ui.filtro_cierre import nombre_comparable
    completo = nombre_comparable("Demo Obras & Diseño, S.A. de C.V")
    assert completo == nombre_comparable("DEMO OBRAS & DISEÑO")
    assert completo == nombre_comparable("Demo Obras & Diseño SA de CV.")
    assert nombre_comparable("Casa Demo") == "casademo"           # "sa" dentro de una palabra no es régimen
    assert nombre_comparable("Demo S. de R.L. de C.V.") == "demo"
