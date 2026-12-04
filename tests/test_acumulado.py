import contextlib

import pandas as pd
import pytest
from openpyxl import load_workbook

import fabrica_datos_raya as fabrica
from reportes.datasets.contexto_de_generacion import CoberturaResuelta
from reportes.predefinidos import acumulado_conceptos
from reportes.predefinidos.acumulado_conceptos import (
    SIN_DEPARTAMENTO, construir_libro_acumulado_conceptos, listar_conceptos_por_clase,
    preparar_movimientos_con_departamento)

SIN_LIBREOFFICE = fabrica.buscar_libreoffice() is None
COBERTURA = CoberturaResuelta("Del 21/Nov/2026 al 04/Dic/2026 · Periodos 47–48", "Semanal 47-48-2026", 2)


def _construir(tmp_path, nombre="acumulado.xlsx", movimientos=None, empleados=None, **opciones):
    ruta = tmp_path / nombre
    opciones.setdefault("nombre_empresa", "Empresa Demo SA de CV")
    resultado = construir_libro_acumulado_conceptos(
        fabrica.construir_movimientos_de_dos_periodos_falsos() if movimientos is None else movimientos,
        fabrica.construir_empleados_con_alta_falsos() if empleados is None else empleados,
        COBERTURA, str(ruta), opciones)
    return ruta, resultado


def _filas_por_texto(hoja, columna, primera=7):
    return {hoja.cell(row=f, column=columna).value: f for f in range(primera, hoja.max_row + 1)
            if hoja.cell(row=f, column=columna).value}


# ───────────── preparación ─────────────
def test_departamento_vacio_se_llama_sin_departamento():
    empleados = fabrica.construir_empleados_con_alta_falsos()
    empleados.loc[empleados["IdEmpleado"] == 8, "Departamento"] = None
    movimientos, descartados = preparar_movimientos_con_departamento(
        fabrica.construir_movimientos_de_dos_periodos_falsos(), empleados)
    assert descartados == 0 and SIN_DEPARTAMENTO in set(movimientos["Departamento"])


def test_empleados_fuera_del_catalogo_se_descartan_y_se_cuentan():
    empleados = fabrica.construir_empleados_falsos()      # sin el empleado 8 (que sí tiene movimientos en B)
    _, descartados = preparar_movimientos_con_departamento(
        fabrica.construir_movimientos_de_dos_periodos_falsos(), empleados)
    assert descartados == 1


def test_conceptos_con_total_cero_no_generan_fila():
    movimientos, _ = preparar_movimientos_con_departamento(
        fabrica.construir_movimientos_de_dos_periodos_falsos(), fabrica.construir_empleados_con_alta_falsos())
    anulado = pd.concat([movimientos, movimientos[movimientos["IdConcepto"] == 60].assign(Importe=-200.0)])
    numeros = {n for clase in listar_conceptos_por_clase(anulado).values() for _, n, _ in clase}
    assert 60 not in numeros and 1 in numeros


# ───────────── vista por concepto ─────────────
def test_por_concepto_una_columna_por_departamento_con_subtotales_y_neto(tmp_path):
    ruta, resultado = _construir(tmp_path, ver_por="concepto")
    libro = load_workbook(ruta)
    assert libro.sheetnames == ["Acumulado por concepto"]
    hoja = libro["Acumulado por concepto"]
    assert [c.value for c in hoja[6]] == ["Tipo", "Número", "Concepto", "Administrativo", "Temporales",
                                          "Total acumulado", "Trabajadores"]
    filas = _filas_por_texto(hoja, 3)
    sueldo = filas["Sueldo"]
    assert (hoja.cell(row=sueldo, column=4).value, hoja.cell(row=sueldo, column=5).value) == (16000.0, 8000.0)
    assert hoja.cell(row=sueldo, column=6).value == f"=SUM(D{sueldo}:E{sueldo})"
    assert hoja.cell(row=sueldo, column=7).value == 8                        # 8 trabajadores distintos
    assert hoja["C7"].value == "Percepciones"                                # fila-título del bloque
    assert "Subtotal Percepciones — 4 conceptos" in filas                    # sueldo, séptimo día, bono y prima dominical
    assert "Informativos (no suman al neto)" in filas and "Obligaciones patronales" in filas
    fila_neto = filas["NETO (percepciones − deducciones)"]
    sub_percepciones, sub_deducciones = filas["Subtotal Percepciones — 4 conceptos"], filas["Subtotal Deducciones — 3 conceptos"]
    assert hoja.cell(row=fila_neto, column=4).value == f"=D{sub_percepciones}-D{sub_deducciones}"
    assert hoja.freeze_panes == "D7" and hoja.page_setup.orientation == "landscape"
    assert any(linea.startswith("Neto acumulado:") for linea in resultado.resumen)


@pytest.mark.skipif(SIN_LIBREOFFICE, reason="LibreOffice no está disponible")
def test_por_concepto_recalculado_cuadra_con_el_neto_de_la_lista(tmp_path):
    ruta, _ = _construir(tmp_path, ver_por="concepto")
    hoja = load_workbook(fabrica.recalcular_con_libreoffice(ruta, tmp_path / "rec"), data_only=True)["Acumulado por concepto"]
    filas = _filas_por_texto(hoja, 3)
    sueldo = filas["Sueldo"]
    assert hoja.cell(row=sueldo, column=6).value == 24000.0
    neto = hoja.cell(row=filas["NETO (percepciones − deducciones)"], column=6).value
    # Neto acumulado de los dos periodos = 12,755.40 (periodo 47) + 13,805.44 (periodo 48)
    assert round(neto, 2) == 26560.84
    informativos = hoja.cell(row=filas["Informativos (no suman al neto)"], column=6).value
    assert informativos in (None, "")                                         # la fila-título no lleva importe


# ───────────── vista por trabajador ─────────────
def test_por_trabajador_agrupa_por_departamento_con_subtotal_y_total(tmp_path):
    ruta, resultado = _construir(tmp_path, ver_por="trabajador")
    hoja = load_workbook(ruta)["Acumulado por trabajador"]
    titulos = [c.value for c in hoja[6] if c.value]
    assert titulos[:3] == ["Código", "Nombre", "1 Sueldo"]
    assert titulos.index("Total percepciones") < titulos.index("Total deducciones") < titulos.index("Neto acumulado")
    assert titulos[-1] == "Total obligaciones"
    assert sum("(informativo)" in t for t in titulos) == 2
    assert hoja["B7"].value == "Departamento: Administrativo"
    filas = _filas_por_texto(hoja, 2)
    assert "Subtotal Administrativo — 3 trabajadores" in filas and "Subtotal Temporales — 5 trabajadores" in filas
    assert filas["TOTAL GENERAL — 8 trabajadores"] == filas["Subtotal Temporales — 5 trabajadores"] + 1
    letras = {c.value: c.column_letter for c in hoja[6] if c.value}
    fila_total = filas["TOTAL GENERAL — 8 trabajadores"]
    assert hoja[f"{letras['Neto acumulado']}8"].value == f"={letras['Total percepciones']}8-{letras['Total deducciones']}8"
    assert hoja[f"{letras['Total percepciones']}8"].value.startswith("=SUM(C8:")
    assert hoja[f"{letras['1 Sueldo']}{fila_total}"].value == f"=SUBTOTAL(9,{letras['1 Sueldo']}7:{letras['1 Sueldo']}{fila_total - 1})"
    assert resultado.trabajadores == 8 and hoja.freeze_panes == "C7"
    assert hoja.auto_filter.ref.startswith("A6:") and hoja.auto_filter.ref.endswith(str(fila_total - 1))


@pytest.mark.skipif(SIN_LIBREOFFICE, reason="LibreOffice no está disponible")
def test_por_trabajador_recalculado_suma_dos_periodos(tmp_path):
    ruta, _ = _construir(tmp_path, ver_por="trabajador")
    hoja = load_workbook(fabrica.recalcular_con_libreoffice(ruta, tmp_path / "rec"), data_only=True)["Acumulado por trabajador"]
    filas = _filas_por_texto(hoja, 2)
    letras = {c.value: c.column_letter for c in hoja[6] if c.value}
    fila_total = filas["TOTAL GENERAL — 8 trabajadores"]
    assert round(hoja[f"{letras['Neto acumulado']}{fila_total}"].value, 2) == 26560.84
    fila_a01 = next(f for f in range(8, fila_total) if hoja.cell(row=f, column=1).value == "A01")
    assert hoja[f"{letras['1 Sueldo']}{fila_a01}"].value == 6000.0           # 2,500 + 3,500
    assert hoja[f"{letras['Neto acumulado']}{fila_a01}"].value == pytest.approx(2731.67 + 3731.67)


# ───────────── validaciones ─────────────
def test_ver_por_invalido_y_sin_movimientos(tmp_path):
    with pytest.raises(ValueError, match="'ver_por' debe ser"):
        _construir(tmp_path, ver_por="departamento")
    with pytest.raises(ValueError, match="no tiene movimientos"):
        _construir(tmp_path, movimientos=fabrica.construir_movimientos_falsos().iloc[0:0])


def test_empleados_fuera_del_filtro_generan_advertencia(tmp_path):
    _, resultado = _construir(tmp_path, empleados=fabrica.construir_empleados_falsos())
    assert any("1 empleado(s) con movimientos no se encontraron" in a for a in resultado.advertencias)


# ───────────── logo ─────────────
@pytest.mark.parametrize("ver_por", ["concepto", "trabajador"])
def test_encabezado_con_y_sin_logo(tmp_path, ver_por):
    ruta, _ = _construir(tmp_path, ver_por=ver_por)
    hoja = load_workbook(ruta).active
    assert hoja["A1"].value == "Empresa Demo SA de CV" and len(hoja._images) == 0
    assert COBERTURA.descripcion in (hoja["A3"].value or "")
    (tmp_path / "l").mkdir()
    ruta_logo, _ = _construir(tmp_path / "l", ver_por=ver_por,
                              ruta_logo=fabrica.crear_logo_png(tmp_path / "logo.png"))
    hoja = load_workbook(ruta_logo).active
    assert len(hoja._images) == 1
    fabrica.comprobar_texto_junto_al_logo(hoja, "Empresa Demo SA de CV")
    assert hoja["C3"].value == COBERTURA.descripcion


# ───────────── generador con BD ─────────────
def test_generador_pasa_los_ids_de_la_cobertura_a_la_consulta(tmp_path, monkeypatch):
    fabrica.instalar_cobertura_falsa(monkeypatch, [fabrica.ID_PERIODO_A, fabrica.ID_PERIODO_B],
                                     descripcion="Periodos 47–48", etiqueta_archivo="Semanal 47-48-2026")
    consultados = []

    @contextlib.contextmanager
    def conexion_falsa(datos, bd):
        yield None, None

    monkeypatch.setattr(acumulado_conceptos, "conexion_con_esquema", conexion_falsa)
    monkeypatch.setattr(acumulado_conceptos, "consultar_empleados",
                        lambda *a, **k: fabrica.construir_empleados_con_alta_falsos())
    monkeypatch.setattr(acumulado_conceptos, "consultar_movimientos",
                        lambda c, e, ids: (consultados.append(ids) or fabrica.construir_movimientos_de_dos_periodos_falsos(), []))
    monkeypatch.setattr(acumulado_conceptos, "nombre_de_empresa_para_encabezado", lambda c, bd, o: "Empresa Desde BD")
    resultado = acumulado_conceptos.generar_acumulado_conceptos(
        None, "ctDEMO", str(tmp_path / "g.xlsx"), {"cobertura": "rango", "ver_por": "trabajador"})
    assert consultados == [[fabrica.ID_PERIODO_A, fabrica.ID_PERIODO_B]] and resultado.trabajadores == 8
    hoja = load_workbook(tmp_path / "g.xlsx").active
    assert hoja["A1"].value == "Empresa Desde BD" and hoja["A3"].value == "Periodos 47–48"
