import pandas as pd

from reportes.predefinidos.validacion_datos import (
    calcular_digito_verificador_nss, construir_libro_validacion, construir_observaciones,
    validar_curp, validar_fechas_rfc_curp, validar_nss, validar_rfc)


def test_digito_verificador_del_ejemplo_48_16_00_7288_9():
    assert calcular_digito_verificador_nss("4816007288") == 9
    assert validar_nss("48-16-00-7288-9") is None


def test_nss_con_digito_incorrecto_o_longitud_mala():
    assert validar_nss("48160072880") == "Dígito verificador incorrecto"
    assert validar_nss("1234") == "Debe tener 11 dígitos"
    assert validar_nss("") == "Falta"
    assert validar_nss(None) == "Falta"


def test_rfc_persona_fisica():
    assert validar_rfc("PEMA-900101 AB1") is None
    assert validar_rfc("pema900101ab1") is None
    assert validar_rfc("") == "Falta"
    assert validar_rfc("PEMA9001") == "Formato inválido"
    assert validar_rfc("PEM900101AB1") == "Formato inválido"


def test_curp():
    assert validar_curp("PEMA900101HJCRRN09") is None
    assert validar_curp("") == "Falta"
    assert validar_curp("PEMA900101XJCRRN09") == "Formato inválido"


def test_fechas_de_rfc_y_curp_deben_coincidir():
    assert validar_fechas_rfc_curp("PEMA900101AB1", "PEMA900101HJCRRN09") is None
    assert validar_fechas_rfc_curp("PEMA900101AB1", "PEMA900202HJCRRN09") == "Fecha de RFC y CURP no coinciden"
    assert validar_fechas_rfc_curp("", "PEMA900202HJCRRN09") is None  # ya se reporta como falta


def test_entidad_distinta_de_jalisco_se_reporta():
    df = pd.DataFrame([
        {**_empleado("J1", "PEMA900101AB1", "PEMA900101HJCRRN09", "48160072889"), "Entidad": "JAL"},
        {**_empleado("M1", "PEMA900101AB1", "PEMA900101HJCRRN09", "48160072889"), "Entidad": "MIC"},
        {**_empleado("V1", "PEMA900101AB1", "PEMA900101HJCRRN09", "48160072889"), "Entidad": ""},
        {**_empleado("N1", "PEMA900101AB1", "PEMA900101HJCRRN09", "48160072889"), "Entidad": None},
    ])
    obs = construir_observaciones(df)
    assert list(obs["Código"]) == ["M1", "V1"]
    assert list(obs["Problema"]) == ["No es JAL; confirma dónde trabaja", "Falta"]


def _empleado(codigo, rfc, curp, nss):
    return {"Codigo": codigo, "Nombre": f"Empleado {codigo}", "Departamento": "Demo",
            "RFC": rfc, "CURP": curp, "NSS": nss}


def test_observaciones_una_fila_por_problema(tmp_path):
    df = pd.DataFrame([
        _empleado("OK1", "PEMA900101AB1", "PEMA900101HJCRRN09", "48160072889"),
        _empleado("M1", "", "PEMA900101HJCRRN09", "48160072880"),
        _empleado("M2", "PEMA900101AB1", "PEMA900202HJCRRN09", "48160072889"),
    ])
    obs = construir_observaciones(df)
    assert list(obs["Código"]) == ["M1", "M1", "M2"]
    assert list(obs["Campo"]) == ["RFC", "NSS", "RFC/CURP"]

    ruta = tmp_path / "validacion.xlsx"
    assert construir_libro_validacion(obs, str(ruta)) == 2
    from openpyxl import load_workbook
    hoja = load_workbook(ruta)["Validación"]
    # Tabla desde la fila 6: encabezado 6, 3 observaciones (7-9), total 2 filas abajo (11).
    assert hoja["B11"].value == "Empleados con observaciones:" and hoja["C11"].value == 2
