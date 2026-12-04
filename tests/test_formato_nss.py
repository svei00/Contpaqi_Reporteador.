from openpyxl import Workbook

from exportacion.formato_nss import (
    agregar_control_nss, construir_formula_nss_visible, dar_formato_con_guiones,
    escribir_nss_en_fila, limpiar_nss)


def test_limpiar_nss_deja_solo_digitos_como_texto():
    assert limpiar_nss("48-16-00-7288-9") == "48160072889"
    assert limpiar_nss(" 0123 4567 890 ") == "01234567890"
    assert limpiar_nss(None) == ""
    assert limpiar_nss("4816007288.0") == "4816007288"


def test_formato_con_guiones_2_2_2_4_1():
    assert dar_formato_con_guiones("48160072889") == "48-16-00-7288-9"


def test_nss_que_no_tiene_11_digitos_se_deja_tal_cual():
    assert dar_formato_con_guiones("1234") == "1234"


def test_formula_usa_control_y_maneja_longitud():
    formula = construir_formula_nss_visible("Z7", "$X$2")
    assert formula.startswith("=IF(LEN(Z7)<>11,")
    assert '$X$2="Sí"' in formula
    assert 'MID(Z7,7,4)' in formula


def test_control_tiene_validacion_de_lista_si_no_y_default_si():
    libro = Workbook()
    hoja = libro.active
    referencia = agregar_control_nss(hoja, fila=2, columna_etiqueta=20)
    assert referencia == "$U$2"
    assert hoja["U2"].value == "Sí"
    validaciones = hoja.data_validations.dataValidation
    assert len(validaciones) == 1
    assert validaciones[0].type == "list"
    assert validaciones[0].formula1 == '"Sí,No"'
    assert "U2" in str(validaciones[0].sqref)


def test_nss_crudo_se_guarda_como_texto_con_ceros():
    libro = Workbook()
    hoja = libro.active
    escribir_nss_en_fila(hoja, 5, 3, 9, "$K$1", "01-23-45-6789-0")
    assert hoja.cell(row=5, column=9).value == "01234567890"
    assert hoja.cell(row=5, column=9).data_type == "s"
    assert hoja.cell(row=5, column=3).value.startswith("=IF(")
