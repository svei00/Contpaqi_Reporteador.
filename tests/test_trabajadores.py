from openpyxl import load_workbook

from fabrica_datos_raya import construir_empleados_falsos
from reportes.predefinidos.trabajadores import construir_libro_trabajadores


def test_libro_de_trabajadores_columnas_nss_filtro_y_total(tmp_path):
    ruta = tmp_path / "trab.xlsx"
    construir_libro_trabajadores(construir_empleados_falsos(), str(ruta), {"nss_con_guiones": False})
    hoja = load_workbook(ruta)["Empleados"]
    # Filas 1-4: encabezado común (empresa/título); la tabla empieza en la fila 6.
    assert hoja["A2"].value == "Trabajadores activos"
    assert [c.value for c in hoja[6]][:8] == ["Código", "Nombre", "NSS", "RFC", "CURP",
                                              "Salario Diario", "SDI", "Departamento"]
    assert hoja["B7"].value == "Ana Demo Pruebas"
    assert hoja["C7"].value.startswith("=IF(LEN(I7)<>11")
    assert len(str(hoja["I7"].value)) == 11 and hoja["I7"].data_type == "s"
    assert hoja["K1"].value == "NSS con guiones:" and hoja["L1"].value == "No"                    # switch: se pidió sin guiones
    assert hoja.auto_filter.ref == "A6:H13"
    assert hoja.freeze_panes == "A7"
    assert hoja["B15"].value == "Total Empleados:" and hoja["C15"].value == "=SUBTOTAL(103, A7:A13)"
    assert hoja.column_dimensions["I"].hidden is True
    assert hoja.data_validations.dataValidation[0].formula1 == '"Sí,No"'
