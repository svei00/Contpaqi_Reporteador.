import shutil
import subprocess
from pathlib import Path

import pytest
from openpyxl import load_workbook

from fabrica_datos_raya import (
    construir_empleados_falsos, construir_encabezado_falso, construir_movimientos_falsos)
from reportes.predefinidos.lista_de_raya import (
    calcular_totales, clasificar_conceptos, construir_libro_lista_de_raya, es_concepto_informativo,
    pivotear_importes)

FILA_ENCABEZADO = 6


def _construir(tmp_path, **opciones):
    ruta = tmp_path / "raya.xlsx"
    resultado = construir_libro_lista_de_raya(
        construir_movimientos_falsos(), construir_empleados_falsos(), construir_encabezado_falso(),
        opciones, str(ruta))
    return ruta, resultado


def _titulos(hoja):
    return [c.value for c in hoja[FILA_ENCABEZADO] if c.value]


def test_informativos_se_reconocen_sin_acentos_ni_mayusculas():
    assert es_concepto_informativo("I.S.R. antes de Subs al Empleo")
    assert es_concepto_informativo("SUBS AL EMPLEO ACREDITADO")
    assert es_concepto_informativo("Subsidio al empleo causado")
    assert not es_concepto_informativo("Ajuste al neto")
    assert not es_concepto_informativo("I.S.R. (sp)")


def test_cifras_de_referencia_de_contpaqi():
    movimientos = construir_movimientos_falsos()
    clasificados = clasificar_conceptos(movimientos)
    pivote = pivotear_importes(movimientos)
    todos = calcular_totales(pivote, clasificados, list(range(1, 8)))
    assert todos == {"trabajadores": 7, "percepciones": 13231.68, "deducciones": 626.28,
                     "neto": 12605.40, "obligaciones": 5032.56}
    assert calcular_totales(pivote, clasificados, [1, 2, 3])["neto"] == 8195.00
    assert calcular_totales(pivote, clasificados, [4, 5, 6, 7])["neto"] == 4410.40
    assert [c.numero for c in clasificados.informativos] == [107, 108]
    assert 99 in [c.numero for c in clasificados.deducciones]  # el ajuste al neto SÍ suma


def test_columnas_en_el_orden_de_la_especificacion(tmp_path):
    ruta, _ = _construir(tmp_path)
    hoja = load_workbook(ruta)["Lista de raya"]
    titulos = _titulos(hoja)
    assert titulos[:7] == ["Código", "Nombre", "NSS", "RFC", "Salario diario", "SDI", "Días pagados"]
    assert "Departamento" not in titulos  # se agrupa por departamento: la columna sobra
    assert titulos.index("Total percepciones") < titulos.index("Total deducciones") \
        < titulos.index("Neto a pagar") < titulos.index("Total obligaciones") < titulos.index("Costo total")
    assert titulos.index("5 Séptimo día") > titulos.index("1 Sueldo")
    informativos = [t for t in titulos if "(informativo)" in t]
    assert len(informativos) == 2
    # informativos: después de Total deducciones y antes del neto
    assert titulos.index("Total deducciones") < titulos.index(informativos[0]) < titulos.index("Neto a pagar")


def test_informativos_no_estan_dentro_del_rango_de_total_deducciones(tmp_path):
    ruta, _ = _construir(tmp_path)
    hoja = load_workbook(ruta)["Lista de raya"]
    letras = {c.value: c.column_letter for c in hoja[FILA_ENCABEZADO] if c.value}
    primera_deduccion, ultima_deduccion = letras["45 I.S.R. (sp)"], letras["99 Ajuste al neto"]
    assert hoja[f"{letras['Total deducciones']}8"].value == f"=SUM({primera_deduccion}8:{ultima_deduccion}8)"
    assert hoja[f"{letras['Neto a pagar']}8"].value == \
        f"={letras['Total percepciones']}8-{letras['Total deducciones']}8"


def test_estructura_filas_grupos_subtotales_y_total_general(tmp_path):
    ruta, resultado = _construir(tmp_path)
    hoja = load_workbook(ruta)["Lista de raya"]
    assert resultado.trabajadores == 7
    assert hoja["B7"].value == "Departamento: Administrativo"
    assert hoja["A8"].value == "A01"
    assert hoja["B11"].value == "Subtotal Administrativo — 3 trabajadores"
    assert hoja["B12"].value == "Departamento: Temporales"
    assert hoja["B17"].value == "Subtotal Temporales — 4 trabajadores"
    assert hoja["B18"].value == "TOTAL GENERAL — 7 trabajadores"
    letras = {c.value: c.column_letter for c in hoja[FILA_ENCABEZADO] if c.value}
    neto = letras["Neto a pagar"]
    assert hoja[f"{neto}11"].value == f"=SUBTOTAL(9,{neto}8:{neto}10)"
    assert hoja[f"{neto}18"].value == f"=SUBTOTAL(9,{neto}7:{neto}16)"
    assert hoja["B21"].value == "Neto a pagar total:" and hoja["C21"].value == f"={neto}18"
    assert hoja["C20"].value == "=SUBTOTAL(103,A7:A16)"


def test_neto_de_las_celdas_suma_12605_40_y_resumen_del_log(tmp_path):
    ruta, resultado = _construir(tmp_path)
    hoja = load_workbook(ruta)["Lista de raya"]
    letras = {c.value: c.column_letter for c in hoja[FILA_ENCABEZADO] if c.value}
    percepciones = [letras["1 Sueldo"], letras["5 Séptimo día"]]
    deducciones = [letras[t] for t in ("45 I.S.R. (sp)", "52 I.M.S.S.", "99 Ajuste al neto")]
    neto = 0.0
    for fila in (8, 9, 10, 13, 14, 15, 16):
        neto += sum(hoja[f"{c}{fila}"].value for c in percepciones)
        neto -= sum(hoja[f"{c}{fila}"].value for c in deducciones)
    assert round(neto, 2) == 12605.40
    assert "Neto general: $12,605.40" in resultado.resumen
    assert "Total obligaciones: $5,032.56" in resultado.resumen


def test_nss_autofiltro_freeze_e_impresion(tmp_path):
    ruta, _ = _construir(tmp_path)
    hoja = load_workbook(ruta)["Lista de raya"]
    assert hoja.freeze_panes == "C7"
    assert hoja.auto_filter.ref.startswith("A6:") and hoja.auto_filter.ref.endswith("16")
    assert hoja.page_setup.orientation == "landscape"
    assert hoja.sheet_properties.pageSetUpPr.fitToPage is True
    assert hoja.page_setup.fitToWidth == 1
    assert hoja.print_title_rows == "$6:$6"
    assert hoja.oddFooter.center.text == "Página &P de &N"
    validaciones = hoja.data_validations.dataValidation
    assert len(validaciones) == 1 and validaciones[0].formula1 == '"Sí,No"'
    assert hoja["C8"].value.startswith("=IF(LEN(")
    # el último título de la fila 6 es "NSS (crudo)"
    columna_cruda = hoja.cell(row=FILA_ENCABEZADO, column=len(_titulos(hoja))).column_letter
    assert hoja.column_dimensions[columna_cruda].hidden is True


def test_agrupar_por_ninguno_incluye_columna_departamento_y_sin_subtotales(tmp_path):
    ruta, _ = _construir(tmp_path, agrupar_por="ninguno", incluir_obligaciones=False)
    hoja = load_workbook(ruta)["Lista de raya"]
    titulos = _titulos(hoja)
    assert "Departamento" in titulos and "Total obligaciones" not in titulos
    assert hoja["A7"].value == "A01"
    assert hoja["B14"].value == "TOTAL GENERAL — 7 trabajadores"


def test_hoja_resumen_apunta_a_la_hoja_principal(tmp_path):
    ruta, _ = _construir(tmp_path)
    libro = load_workbook(ruta)
    resumen = libro["Resumen"]
    valores = [[c.value for c in fila] for fila in resumen.iter_rows()]
    assert any(f[0] == "TOTAL GENERAL" and f[1] == 7 for f in valores)
    assert any(f[0] == "Informativo" for f in valores)
    assert any(isinstance(c.value, str) and c.value.startswith("='Lista de raya'!") for fila in resumen.iter_rows() for c in fila)


def test_sin_movimientos_lanza_error_claro(tmp_path):
    movimientos = construir_movimientos_falsos().iloc[0:0]
    with pytest.raises(ValueError, match="no tiene movimientos"):
        construir_libro_lista_de_raya(movimientos, construir_empleados_falsos(), construir_encabezado_falso(),
                                      {}, str(tmp_path / "x.xlsx"))


SOFFICE = shutil.which("soffice") or (r"C:\Program Files\LibreOffice\program\soffice.exe"
                                      if Path(r"C:\Program Files\LibreOffice\program\soffice.exe").exists() else None)


@pytest.mark.skipif(SOFFICE is None, reason="LibreOffice no está disponible")
def test_recalculado_con_libreoffice_da_neto_12605_40(tmp_path):
    ruta, _ = _construir(tmp_path)
    salida = tmp_path / "recalculado"
    subprocess.run([SOFFICE, "--headless", "--convert-to", "xlsx", "--outdir", str(salida), str(ruta)],
                   check=True, capture_output=True, timeout=180)
    hoja = load_workbook(salida / "raya.xlsx", data_only=True)["Lista de raya"]
    letras = {c.value: c.column_letter for c in hoja[FILA_ENCABEZADO] if c.value}
    neto = letras["Neto a pagar"]
    assert round(hoja[f"{neto}18"].value, 2) == 12605.40
    assert round(hoja[f"{neto}11"].value, 2) == 8195.00
    assert round(hoja[f"{neto}17"].value, 2) == 4410.40
    assert hoja["C20"].value == 7
    assert round(hoja[f"{letras['Total obligaciones']}18"].value, 2) == 5032.56
