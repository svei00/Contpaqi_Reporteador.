"""Pruebas del logo por empresa (config/logos.py) y de que los reportes salgan con o sin logo.

Todo en carpetas temporales: CONTPAQI_PERFILES_RUTA apunta a tmp_path, así `logos/` se crea ahí
y nunca se ensucia la carpeta real de la app.
"""
import os

import pytest
from openpyxl import load_workbook
from PIL import Image

from config import logos
from config.logos import LogoInvalidoError
import fabrica_datos_raya
from fabrica_datos_raya import construir_empleados_falsos
from reportes.predefinidos.trabajadores import construir_libro_trabajadores
from reportes.predefinidos.validacion_datos import construir_libro_validacion, construir_observaciones

SERVIDOR, BD = "SERVER\\COMPAC", "ctDemo"


@pytest.fixture(autouse=True)
def perfiles_en_carpeta_temporal(tmp_path, monkeypatch):
    monkeypatch.setenv("CONTPAQI_PERFILES_RUTA", str(tmp_path / "profiles.json"))


def _crear_imagen(ruta, formato="PNG", tamano=(240, 90)):
    Image.new("RGB", tamano, "navy").save(ruta, format=formato)
    return str(ruta)


# ──────────────────────────────────────────────
# config/logos.py
# ──────────────────────────────────────────────
def test_guardar_logo_copia_a_logos_junto_a_profiles_con_nombre_saneado(tmp_path):
    origen = _crear_imagen(tmp_path / "mi logo.png")
    guardado = logos.guardar_logo_de_empresa(SERVIDOR, BD, origen)
    assert os.path.dirname(guardado) == str(tmp_path / "logos")
    assert os.path.basename(guardado) == "SERVER_COMPAC_ctDemo.png"
    assert os.path.isfile(guardado) and open(guardado, "rb").read() == open(origen, "rb").read()
    assert logos.ruta_logo_de_empresa(SERVIDOR, BD) == guardado


def test_la_copia_sigue_funcionando_aunque_se_borre_el_original(tmp_path):
    origen = _crear_imagen(tmp_path / "original.png")
    guardado = logos.guardar_logo_de_empresa(SERVIDOR, BD, origen)
    os.remove(origen)
    assert logos.ruta_logo_de_empresa(SERVIDOR, BD) == guardado


def test_empresa_sin_logo_devuelve_none_y_el_logo_es_por_empresa(tmp_path):
    logos.guardar_logo_de_empresa(SERVIDOR, BD, _crear_imagen(tmp_path / "a.png"))
    assert logos.ruta_logo_de_empresa(SERVIDOR, "ctOtra") is None
    assert logos.ruta_logo_de_empresa("OTRO\\SERVIDOR", BD) is None


def test_si_el_archivo_guardado_desaparece_devuelve_none(tmp_path):
    guardado = logos.guardar_logo_de_empresa(SERVIDOR, BD, _crear_imagen(tmp_path / "a.png"))
    os.remove(guardado)
    assert logos.ruta_logo_de_empresa(SERVIDOR, BD) is None


def test_cambiar_de_png_a_jpg_deja_un_solo_logo(tmp_path):
    logos.guardar_logo_de_empresa(SERVIDOR, BD, _crear_imagen(tmp_path / "a.png"))
    nuevo = logos.guardar_logo_de_empresa(SERVIDOR, BD, _crear_imagen(tmp_path / "b.jpg", "JPEG"))
    assert nuevo.endswith(".jpg") and logos.ruta_logo_de_empresa(SERVIDOR, BD) == nuevo
    assert os.listdir(tmp_path / "logos") == ["SERVER_COMPAC_ctDemo.jpg"]


def test_volver_a_elegir_la_copia_guardada_no_la_pierde(tmp_path):
    guardado = logos.guardar_logo_de_empresa(SERVIDOR, BD, _crear_imagen(tmp_path / "a.png"))
    assert logos.guardar_logo_de_empresa(SERVIDOR, BD, guardado) == guardado
    assert os.path.getsize(guardado) > 0


def test_quitar_logo(tmp_path):
    logos.guardar_logo_de_empresa(SERVIDOR, BD, _crear_imagen(tmp_path / "a.png"))
    assert logos.quitar_logo_de_empresa(SERVIDOR, BD) is True
    assert logos.ruta_logo_de_empresa(SERVIDOR, BD) is None
    assert logos.quitar_logo_de_empresa(SERVIDOR, BD) is False  # ya no había nada


def test_extension_no_permitida(tmp_path):
    origen = tmp_path / "logo.gif"
    Image.new("RGB", (10, 10)).save(origen, format="GIF")
    with pytest.raises(LogoInvalidoError, match="PNG o JPG"):
        logos.guardar_logo_de_empresa(SERVIDOR, BD, str(origen))


def test_archivo_inexistente(tmp_path):
    with pytest.raises(LogoInvalidoError, match="No se encontró"):
        logos.guardar_logo_de_empresa(SERVIDOR, BD, str(tmp_path / "no_existe.png"))


def test_archivo_que_no_es_imagen_aunque_tenga_extension_png(tmp_path):
    falso = tmp_path / "falso.png"
    falso.write_text("esto no es una imagen")
    with pytest.raises(LogoInvalidoError, match="no es una imagen válida"):
        logos.guardar_logo_de_empresa(SERVIDOR, BD, str(falso))


def test_imagen_truncada_se_rechaza(tmp_path):
    completa = _crear_imagen(tmp_path / "completa.png", tamano=(400, 400))
    truncada = tmp_path / "truncada.png"
    truncada.write_bytes(open(completa, "rb").read()[:200])
    with pytest.raises(LogoInvalidoError):
        logos.guardar_logo_de_empresa(SERVIDOR, BD, str(truncada))


def test_formato_real_distinto_a_la_extension(tmp_path):
    gif_disfrazado = tmp_path / "disfrazado.png"
    Image.new("RGB", (10, 10)).save(gif_disfrazado, format="GIF")
    with pytest.raises(LogoInvalidoError, match="no es una imagen PNG o JPG"):
        logos.guardar_logo_de_empresa(SERVIDOR, BD, str(gif_disfrazado))


def test_tamano_maximo(tmp_path, monkeypatch):
    origen = _crear_imagen(tmp_path / "grande.png")
    monkeypatch.setattr(logos, "TAMANO_MAXIMO_EN_BYTES", 100)
    with pytest.raises(LogoInvalidoError, match="pesa demasiado"):
        logos.guardar_logo_de_empresa(SERVIDOR, BD, origen)


def test_logo_invalido_conserva_el_anterior(tmp_path):
    guardado = logos.guardar_logo_de_empresa(SERVIDOR, BD, _crear_imagen(tmp_path / "bueno.png"))
    falso = tmp_path / "malo.png"
    falso.write_text("no es imagen")
    with pytest.raises(LogoInvalidoError):
        logos.guardar_logo_de_empresa(SERVIDOR, BD, str(falso))
    assert logos.ruta_logo_de_empresa(SERVIDOR, BD) == guardado


# ──────────────────────────────────────────────
# Los reportes con logo presente / ausente / corrupto
# ──────────────────────────────────────────────
def _libro_de_trabajadores(tmp_path, ruta_logo):
    ruta = tmp_path / "trab.xlsx"
    construir_libro_trabajadores(construir_empleados_falsos(), str(ruta),
                                 {"nombre_empresa": "Empresa Demo SA", "ruta_logo": ruta_logo})
    return load_workbook(ruta)["Empleados"]


def test_reporte_con_logo_valido_lo_incrusta_y_recorre_el_texto(tmp_path):
    hoja = _libro_de_trabajadores(tmp_path, _crear_imagen(tmp_path / "logo.png"))
    assert len(hoja._images) == 1
    fabrica_datos_raya.comprobar_texto_junto_al_logo(hoja, "Empresa Demo SA", ancho_logo_pixeles=192)   # 240x90 reducido a 72 de alto
    columna = fabrica_datos_raya.columna_del_texto_del_encabezado(hoja)
    assert hoja.cell(row=2, column=columna).value == "Trabajadores activos"
    assert hoja["B7"].value == "Ana Demo Pruebas"  # la tabla no se mueve por el logo


def test_reporte_sin_logo_pone_el_texto_en_la_primera_columna(tmp_path):
    hoja = _libro_de_trabajadores(tmp_path, None)
    assert len(hoja._images) == 0
    assert hoja["A1"].value == "Empresa Demo SA"


def test_reporte_con_logo_inexistente_se_genera_sin_logo(tmp_path):
    hoja = _libro_de_trabajadores(tmp_path, str(tmp_path / "ya_no_existe.png"))
    assert len(hoja._images) == 0 and hoja["B7"].value == "Ana Demo Pruebas"


def test_reporte_con_logo_corrupto_se_genera_sin_logo(tmp_path):
    corrupto = tmp_path / "corrupto.png"
    corrupto.write_bytes(b"\x89PNG basura que no es una imagen")
    hoja = _libro_de_trabajadores(tmp_path, str(corrupto))
    assert len(hoja._images) == 0 and hoja["B7"].value == "Ana Demo Pruebas"


def test_validacion_tambien_lleva_logo_y_sigue_funcionando_con_logo_roto(tmp_path):
    observaciones = construir_observaciones(construir_empleados_falsos().assign(RFC="", CURP="", NSS=""))
    con_logo = tmp_path / "con_logo.xlsx"
    construir_libro_validacion(observaciones, str(con_logo), "Empresa Demo SA", _crear_imagen(tmp_path / "l.png"))
    assert len(load_workbook(con_logo)["Validación"]._images) == 1
    roto = tmp_path / "roto.xlsx"
    construir_libro_validacion(observaciones, str(roto), "Empresa Demo SA", str(tmp_path / "no_hay.png"))
    assert len(load_workbook(roto)["Validación"]._images) == 0


# ──────────────────────────────────────────────
# Dónde empieza el texto del encabezado respecto al logo (exportacion/encabezado_reporte.py)
# ──────────────────────────────────────────────
from openpyxl import Workbook

from exportacion.encabezado_reporte import (
    COLUMNA_MAXIMA_DEL_TEXTO, acomodar_encabezados_del_libro, escribir_encabezado_reporte)


def _hoja_con_encabezado(tmp_path, anchos_por_columna=None, tamano_logo=(240, 90), minimo=1, acomodar=False):
    """Hoja nueva con anchos dados (antes o después de escribir el encabezado) y el encabezado con logo."""
    libro = Workbook()
    hoja = libro.active
    if not acomodar:
        for letra, ancho in (anchos_por_columna or {}).items():
            hoja.column_dimensions[letra].width = ancho
    logo = _crear_imagen(tmp_path / "logo_prueba.png", tamano=tamano_logo)
    primera_fila_libre = escribir_encabezado_reporte(hoja, "Empresa Demo", "Titulo", ["Sub"], logo, minimo)
    assert primera_fila_libre == 6
    if acomodar:
        for letra, ancho in (anchos_por_columna or {}).items():
            hoja.column_dimensions[letra].width = ancho
        acomodar_encabezados_del_libro(libro)
    return hoja


def test_con_columnas_a_y_b_angostas_el_texto_se_corre_hasta_cubrir_el_logo(tmp_path):
    hoja = _hoja_con_encabezado(tmp_path, {"A": 5, "B": 5})
    # Logo 192 px (+8 de margen = 200): A+B = 70 px y cada C, D, E suma 59 => 70+177 = 247 >= 200 con A..E; el texto va en F.
    assert fabrica_datos_raya.columna_del_texto_del_encabezado(hoja) == 6
    fabrica_datos_raya.comprobar_texto_junto_al_logo(hoja, "Empresa Demo", ancho_logo_pixeles=192)


def test_con_una_columna_a_ancha_el_texto_empieza_en_la_b(tmp_path):
    hoja = _hoja_con_encabezado(tmp_path, {"A": 38})
    assert fabrica_datos_raya.columna_del_texto_del_encabezado(hoja) == 2
    assert hoja["B2"].value == "Titulo" and hoja["B3"].value == "Sub"


def test_un_logo_enorme_se_reduce_y_el_texto_nunca_pasa_de_la_columna_tope(tmp_path):
    # Un banner de 2000x100 se limita a 260 px de ancho; con columnas diminutas aun así toparía en H.
    hoja = _hoja_con_encabezado(tmp_path, {letra: 2 for letra in "ABCDEFGHIJ"}, tamano_logo=(2000, 100))
    assert fabrica_datos_raya.columna_del_texto_del_encabezado(hoja) == COLUMNA_MAXIMA_DEL_TEXTO
    assert hoja._images[0].width <= 260


def test_la_primera_columna_pedida_es_un_minimo(tmp_path):
    hoja = _hoja_con_encabezado(tmp_path, {"A": 38}, minimo=3)
    assert fabrica_datos_raya.columna_del_texto_del_encabezado(hoja) == 3


def test_sin_logo_el_texto_empieza_donde_se_pide_y_no_se_mueve(tmp_path):
    libro = Workbook()
    hoja = libro.active
    escribir_encabezado_reporte(hoja, "Empresa Demo", "Titulo", [], None, 1)
    acomodar_encabezados_del_libro(libro)
    assert hoja["A1"].value == "Empresa Demo" and hoja["A2"].value == "Titulo"


def test_los_anchos_que_se_fijan_despues_reubican_el_texto_con_su_formato(tmp_path):
    # El reporte escribe el encabezado con anchos por omisión (texto en E) y después deja A y B angostas.
    hoja = _hoja_con_encabezado(tmp_path, {"A": 4, "B": 4}, acomodar=True)
    columna = fabrica_datos_raya.columna_del_texto_del_encabezado(hoja)
    assert columna == 6                                   # A+B = 56 px; con C y D (174 px) aún no cubre 200, con E sí
    assert hoja["A1"].value is None and hoja.cell(row=1, column=columna).font.bold
    assert hoja.cell(row=1, column=columna).font.size == 14 and hoja.cell(row=2, column=columna).value == "Titulo"
    for columna_vieja in (3, 4, 5):                           # la ubicación inicial quedó vacía
        assert hoja.cell(row=1, column=columna_vieja).value is None
