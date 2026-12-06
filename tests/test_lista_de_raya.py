import shutil
import subprocess
from pathlib import Path

import pytest
from openpyxl import load_workbook

import fabrica_datos_raya as fabrica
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


# ──────────────────────────────────────────────
# Cobertura de varios periodos: concentrado y un bloque por periodo
# ──────────────────────────────────────────────
import dataclasses

import pandas as pd

ID_PERIODO_2 = 4901


def _movimientos_de_dos_periodos() -> pd.DataFrame:
    """Periodo 48 (las cifras de referencia) + periodo 49 en el que solo cobraron los trabajadores 1 y 2."""
    primero = construir_movimientos_falsos()
    segundo = primero[primero["IdEmpleado"].isin([1, 2])].copy()
    segundo["IdPeriodo"] = ID_PERIODO_2
    return pd.concat([primero, segundo], ignore_index=True)


def _encabezados_de_dos_periodos():
    base = construir_encabezado_falso()
    segundo = dataclasses.replace(base, numero_periodo=49, fecha_inicio=pd.Timestamp("2026-12-05"),
                                  fecha_fin=pd.Timestamp("2026-12-11"))
    return [(4801, base), (ID_PERIODO_2, segundo)]


def _encabezado_concentrado():
    base = construir_encabezado_falso()
    return dataclasses.replace(base, fecha_fin=pd.Timestamp("2026-12-11"),
                               texto_periodos="Periodos Semanal 48–49 · Ejercicio 2026")


# Neto de A01 + A02 en el periodo 49: (2500+440.37-150-58.70-0.00) + (2500+440.37-150-58.70-0.01)
NETO_PERIODO_2 = 5463.33


def test_un_solo_periodo_sigue_cuadrando_12605_40_con_encabezado_de_cobertura(tmp_path):
    """Regresión de la iteración 1: el concentrado de UN periodo es la lista de siempre."""
    ruta, resultado = _construir(tmp_path)
    assert "Neto general: $12,605.40" in resultado.resumen
    hoja = load_workbook(ruta)["Lista de raya"]
    # Filas 1-4 vienen del helper común: empresa, título, periodo y fecha de generación.
    assert hoja["A1"].value == "Empresa Demo SA de CV"
    assert hoja["A2"].value == "Lista de raya del 28/Nov/2026 al 04/Dic/2026"
    assert hoja["A3"].value == "Periodo Semanal No. 48 · Ejercicio 2026"
    assert hoja["A4"].value == "Generado: 05/12/2026 09:30"


def test_concentrado_suma_importes_y_dias_de_los_periodos(tmp_path):
    ruta = tmp_path / "concentrado.xlsx"
    resultado = construir_libro_lista_de_raya(
        _movimientos_de_dos_periodos(), construir_empleados_falsos(), _encabezado_concentrado(), {}, str(ruta))
    # Siguen siendo 7 trabajadores (los de solo un periodo entran con lo que cobraron) y el neto es la suma.
    assert resultado.trabajadores == 7
    assert f"Neto general: ${12605.40 + NETO_PERIODO_2:,.2f}" in resultado.resumen
    hoja = load_workbook(ruta)["Lista de raya"]
    assert hoja["A3"].value == "Periodos Semanal 48–49 · Ejercicio 2026"
    letras = {c.value: c.column_letter for c in hoja[FILA_ENCABEZADO] if c.value}
    assert hoja[f"{letras['Días pagados']}8"].value == 14.0     # A01 cobró en los dos periodos
    assert hoja[f"{letras['Días pagados']}10"].value == 7.0     # A03, solo en el primero
    assert hoja[f"{letras['1 Sueldo']}8"].value == 5000.0 and hoja[f"{letras['1 Sueldo']}10"].value == 2500.0


def test_concentrado_recalculado_en_python_coincide_con_la_suma_de_los_dos_periodos():
    movimientos = _movimientos_de_dos_periodos()
    clasificados, pivote = clasificar_conceptos(movimientos), pivotear_importes(movimientos)
    total = calcular_totales(pivote, clasificados, list(range(1, 8)))
    assert total["neto"] == round(12605.40 + NETO_PERIODO_2, 2)
    assert total["obligaciones"] == round(5032.56 + sum(
        movimientos[(movimientos["IdPeriodo"] == ID_PERIODO_2) & (movimientos["TipoConcepto"] == "O")]["Importe"]), 2)


def test_salida_por_periodo_una_hoja_por_periodo_mas_concentrado_y_resumen(tmp_path):
    from reportes.predefinidos.lista_de_raya import construir_libro_lista_de_raya_por_periodo
    ruta = tmp_path / "por_periodo.xlsx"
    resultado = construir_libro_lista_de_raya_por_periodo(
        _movimientos_de_dos_periodos(), construir_empleados_falsos(), _encabezados_de_dos_periodos(),
        _encabezado_concentrado(), {}, str(ruta))
    libro = load_workbook(ruta)
    assert libro.sheetnames == ["Periodo 48", "Periodo 49", "Concentrado", "Resumen"]
    assert libro["Periodo 48"]["B18"].value == "TOTAL GENERAL — 7 trabajadores"     # el periodo de referencia
    assert libro["Periodo 49"]["B11"].value == "TOTAL GENERAL — 2 trabajadores"
    assert libro["Concentrado"]["B18"].value == "TOTAL GENERAL — 7 trabajadores"
    assert libro["Concentrado"]["A2"].value == "Lista de raya del 28/Nov/2026 al 11/Dic/2026"
    assert libro["Periodo 49"]["A3"].value == "Periodo Semanal No. 49 · Ejercicio 2026"
    # Cada hoja trae su propio switch de NSS (cada una con su celda de control).
    assert all(len(libro[n].data_validations.dataValidation) == 1 for n in ("Periodo 48", "Periodo 49", "Concentrado"))
    # El resumen describe el concentrado.
    referencias = [c.value for fila in libro["Resumen"].iter_rows() for c in fila
                   if isinstance(c.value, str) and c.value.startswith("=")]
    assert referencias and all(r.startswith("='Concentrado'!") for r in referencias)
    assert f"Neto general: ${12605.40 + NETO_PERIODO_2:,.2f}" in resultado.resumen
    assert "  Periodo 48: 7 trabajador(es), neto $12,605.40" in resultado.resumen
    assert f"  Periodo 49: 2 trabajador(es), neto ${NETO_PERIODO_2:,.2f}" in resultado.resumen


def test_por_periodo_omite_el_periodo_sin_movimientos_y_avisa(tmp_path):
    from reportes.predefinidos.lista_de_raya import construir_libro_lista_de_raya_por_periodo
    base = construir_encabezado_falso()
    sin_movimientos = (5000, dataclasses.replace(base, numero_periodo=50))
    ruta = tmp_path / "vacio.xlsx"
    resultado = construir_libro_lista_de_raya_por_periodo(
        construir_movimientos_falsos(), construir_empleados_falsos(), [(4801, base), sin_movimientos],
        base, {}, str(ruta))
    assert load_workbook(ruta).sheetnames == ["Periodo 48", "Concentrado", "Resumen"]
    assert "El periodo 50 no tiene movimientos; se omitió su hoja." in resultado.advertencias


def test_nombres_de_hoja_repetidos_entre_ejercicios_llevan_el_anio(tmp_path):
    from reportes.predefinidos.lista_de_raya import _nombre_de_hoja_del_periodo
    base = construir_encabezado_falso()
    assert _nombre_de_hoja_del_periodo(base, set()) == "Periodo 48"
    assert _nombre_de_hoja_del_periodo(dataclasses.replace(base, ejercicio=2027), {"Periodo 48"}) == "Periodo 48-2027"


def test_lista_de_raya_con_logo_valido_roto_o_inexistente(tmp_path):
    from PIL import Image
    logo = tmp_path / "logo.png"
    Image.new("RGB", (300, 100), "navy").save(logo)
    roto = tmp_path / "roto.png"
    roto.write_bytes(b"no es imagen")
    for nombre, ruta_logo, esperadas in (("con", logo, 1), ("roto", roto, 0), ("nada", tmp_path / "no.png", 0)):
        destino = tmp_path / f"{nombre}.xlsx"
        construir_libro_lista_de_raya(construir_movimientos_falsos(), construir_empleados_falsos(),
                                      construir_encabezado_falso(), {"ruta_logo": str(ruta_logo)}, str(destino))
        hoja = load_workbook(destino)["Lista de raya"]
        assert len(hoja._images) == esperadas
        assert hoja["A8"].value == "A01"   # la tabla no se mueve por el logo
    # Con logo, el switch de NSS y la tabla siguen donde siempre.
    hoja = load_workbook(tmp_path / "con.xlsx")["Lista de raya"]
    fabrica.comprobar_texto_junto_al_logo(hoja, "Empresa Demo SA de CV", ancho_logo_pixeles=216)   # 300x100 reducido a 72 de alto
    assert hoja.freeze_panes == "C7"


def test_neto_en_verde_respeta_la_alternancia_de_bandas(tmp_path):
    """El neto destaca en verde pero alterna dos tonos igual que el resto de la fila (no un bloque liso)."""
    ruta, _ = _construir(tmp_path)
    hoja = load_workbook(ruta)["Lista de raya"]
    letras = {c.value: c.column_letter for c in hoja[FILA_ENCABEZADO] if c.value}
    neto = letras["Neto a pagar"]
    assert hoja[f"{neto}{FILA_ENCABEZADO}"].fill.start_color.rgb.endswith("1E8E5A")
    # Trabajadores del primer grupo: filas 8, 9 y 10 (la 7 es el título del grupo).
    tonos = [hoja[f"{neto}{fila}"].fill.start_color.rgb[-6:] for fila in (8, 9, 10)]
    assert tonos[0] == tonos[2] and tonos[0] != tonos[1]
    # Y el verde no es el azul de la tabla.
    assert all(t != "3182DF" and t.upper()[2:4] > t.upper()[0:2] for t in tonos)


def test_agrupadores_dejan_solo_codigo_nombre_y_neto(tmp_path):
    ruta, _ = _construir(tmp_path)
    hoja = load_workbook(ruta)["Lista de raya"]
    letras = {c.value: c.column_letter for c in hoja[FILA_ENCABEZADO] if c.value}
    nivel = lambda titulo: hoja.column_dimensions[letras[titulo]].outlineLevel
    assert nivel("Código") == 0 and nivel("Nombre") == 0 and nivel("Neto a pagar") == 0
    assert nivel("NSS") == 1 and nivel("Total deducciones") == 1 and nivel("Costo total") == 1
    # Los botones de grupo quedan a la izquierda y no se pierden los anchos individuales.
    assert hoja.sheet_properties.outlinePr.summaryRight is False
    assert hoja.column_dimensions[letras["Nombre"]].width != hoja.column_dimensions[letras["Salario diario"]].width
