import contextlib

import pandas as pd
import pytest
from openpyxl import load_workbook

import fabrica_datos_raya as fabrica
from mapeo_esquema.mapeo_columnas import EsquemaIncompletoError, EsquemaNominas
from reportes.datasets.dispersion_datos import (
    construir_consulta_catalogo_bancos, construir_consulta_datos_bancarios, resolver_nombre_de_banco)
from reportes.datasets.neto_empleados import calcular_neto_por_empleado
from reportes.dispersion.clabe import calcular_digito_verificador_clabe, limpiar_clabe, validar_clabe
from reportes.dispersion.efectivo import (
    DENOMINACIONES_EN_CENTAVOS, convertir_a_centavos, formatear_denominacion, repartir_efectivo)
from reportes.dispersion.layouts_banco import (
    FilaDeDispersion, construir_layout_banco, guardar_layout, listar_bancos_disponibles)
from reportes.predefinidos import dispersion_bancaria
from reportes.predefinidos.dispersion_bancaria import (
    concepto_de_pago_por_omision, construir_libro_dispersion_bancaria)

SIN_LIBREOFFICE = fabrica.buscar_libreoffice() is None


def _construir(tmp_path, movimientos=None, **opciones):
    ruta = tmp_path / "dispersion.xlsx"
    opciones.setdefault("nombre_empresa", "Empresa Demo SA de CV")
    resultado = construir_libro_dispersion_bancaria(
        movimientos if movimientos is not None else fabrica.construir_movimientos_falsos(),
        fabrica.construir_empleados_falsos(), fabrica.construir_datos_bancarios_falsos(),
        fabrica.construir_cobertura_falsa(), str(ruta), opciones)
    return ruta, resultado


# ───────────── CLABE ─────────────
@pytest.mark.parametrize("clabe", ["032180000118359719", "002010077777777771", "012 180 00000123456 3"])
def test_clabes_validas(clabe):
    assert validar_clabe(clabe).es_valida


def test_clabe_con_digito_verificador_incorrecto():
    resultado = validar_clabe("032180000118359718")
    assert not resultado.es_valida and "verificador" in resultado.motivo


@pytest.mark.parametrize("clabe, texto", [
    ("", "Sin CLABE"), (None, "Sin CLABE"), ("0321800001183597", "debe tener 18 dígitos (tiene 16)"),
    ("03218000011835971900", "tiene 20"), ("03218000011835971A", "no son dígitos")])
def test_clabes_invalidas_dan_motivo_en_espanol(clabe, texto):
    resultado = validar_clabe(clabe)
    assert not resultado.es_valida and texto in resultado.motivo


def test_digito_verificador_sigue_pesos_3_7_1():
    # "032180000118359719" es una CLABE de ejemplo publicada: su 18.º dígito (9) es el verificador de los 17 primeros.
    assert calcular_digito_verificador_clabe("03218000011835971") == 9
    assert limpiar_clabe("1234 5678-90") == "1234567890"
    assert limpiar_clabe("0123.0") == "0123"


# ───────────── reparto de efectivo ─────────────
def test_reparto_voraz_de_efectivo_caso_conocido():
    reparto = repartir_efectivo(1102.60)
    assert reparto.piezas_por_denominacion == {50000: 2, 20000: 0, 10000: 1, 5000: 0, 2000: 0, 1000: 0,
                                               500: 0, 200: 1, 100: 0, 50: 1}
    assert reparto.resto_en_centavos == 10   # $0.10 no se puede pagar con la moneda más chica ($0.50)


@pytest.mark.parametrize("importe", [0.0, 0.49, 0.50, 1999.99, 2731.67, 12605.40, 0.1 + 0.2])
def test_reparto_de_efectivo_siempre_suma_el_importe(importe):
    reparto = repartir_efectivo(importe)
    pagado = sum(d * n for d, n in reparto.piezas_por_denominacion.items()) + reparto.resto_en_centavos
    assert pagado == convertir_a_centavos(importe)
    assert 0 <= reparto.resto_en_centavos < 50


def test_reparto_de_efectivo_negativo_es_cero_y_denominaciones_se_nombran():
    assert sum(repartir_efectivo(-5).piezas_por_denominacion.values()) == 0
    assert [formatear_denominacion(d) for d in DENOMINACIONES_EN_CENTAVOS[-3:]] == ["$2", "$1", "$0.50"]


# ───────────── layouts por banco ─────────────
def test_layout_generico_csv_utf8_con_bom(tmp_path):
    filas = [FilaDeDispersion("A01", "Ana, Demo \"Pruebas\"", "DEMO900101AB1", "BBVA", "0123", "012180000001234563",
                              2731.675, "NOMINA SEMANAL 48-2026")]
    archivo = construir_layout_banco("generico", filas)
    assert archivo.extension == "csv" and archivo.codificacion == "utf-8-sig"
    ruta = guardar_layout(str(tmp_path / "salida"), archivo)
    contenido = open(ruta, "rb").read()
    assert contenido.startswith(b"\xef\xbb\xbf")
    texto = contenido.decode("utf-8-sig")
    assert texto.splitlines()[0] == "Codigo,Nombre,RFC,Banco,Cuenta,CLABE,Importe,Concepto"
    assert '"Ana, Demo ""Pruebas"""' in texto and "012180000001234563" in texto


def test_banco_sin_layout_da_error_claro_y_el_registro_solo_trae_generico():
    assert listar_bancos_disponibles() == ["generico"]
    with pytest.raises(ValueError, match="Todavía no hay layout para el banco 'Santander'.*generico"):
        construir_layout_banco("Santander", [])
    assert construir_layout_banco("", []).extension == "csv"   # vacío = genérico


# ───────────── datos bancarios (SQL y nombres de banco) ─────────────
def _esquema(columnas_empleado, con_bancos=False):
    catalogo = {"nom10001": ["idempleado", "codigoempleado"] + columnas_empleado}
    if con_bancos:
        catalogo["nom10036"] = ["idbanco", "nombrebanco"]
    return EsquemaNominas.desde_catalogo(catalogo)


def test_consulta_de_datos_bancarios_usa_candidatos_y_exige_clabe_o_cuenta():
    sql = construir_consulta_datos_bancarios(_esquema(["clabeinterbancaria", "cuentapagoelectronico", "idbanco"]))
    assert "AS CLABE" in sql and "[clabeinterbancaria]" in sql and "[idbanco]" in sql
    solo_clabe = construir_consulta_datos_bancarios(_esquema(["clabe"]))
    assert "[clabe]" in solo_clabe and "'' " in solo_clabe          # banco y cuenta faltan: salen como texto vacío
    with pytest.raises(EsquemaIncompletoError, match="diagnostico_esquema"):
        construir_consulta_datos_bancarios(_esquema(["nombre"]))


def test_catalogo_de_bancos_es_opcional():
    assert construir_consulta_catalogo_bancos(_esquema(["clabe"])) is None
    sql = construir_consulta_catalogo_bancos(_esquema(["clabe"], con_bancos=True))
    assert "[nom10036]" in sql and "[idbanco]" in sql and "[nombrebanco]" in sql


def test_resolver_nombre_de_banco_por_id_o_dejar_el_texto():
    catalogo = {"12": "BBVA México", "72": "Banorte"}
    assert resolver_nombre_de_banco("12", catalogo) == "BBVA México"
    assert resolver_nombre_de_banco(72.0, catalogo) == "Banorte"
    assert resolver_nombre_de_banco("Santander", catalogo) == "Santander"
    assert resolver_nombre_de_banco("99", catalogo) == "99"          # id que no está en el catálogo: se muestra el id
    assert resolver_nombre_de_banco(None, catalogo) == ""


# ───────────── el libro ─────────────
def test_concepto_de_pago_por_omision_sin_acentos_ni_signos():
    cobertura = fabrica.construir_cobertura_falsa()
    assert concepto_de_pago_por_omision(cobertura) == "NOMINA SEMANAL 48-2026"
    larga = type(cobertura)("x", "Quincenal Año Ñandú (11/2026) con un texto larguísimo que no cabe en el banco")
    texto = concepto_de_pago_por_omision(larga)
    assert texto.isascii() and len(texto) <= 40 and texto.startswith("NOMINA QUINCENAL ANO")


def test_hojas_y_reparto_entre_dispersion_y_sin_datos(tmp_path):
    ruta, resultado = _construir(tmp_path)
    libro = load_workbook(ruta)
    assert libro.sheetnames == ["Dispersión", "Sin datos bancarios", "Efectivo", "Resumen"]
    dispersion = libro["Dispersión"]
    codigos = [dispersion.cell(row=f, column=1).value for f in range(7, 10)]
    assert codigos == ["A01", "A02", "T03"]                       # solo CLABE válida, orden por código
    assert dispersion["B10"].value == "TOTAL A DISPERSAR — 3 trabajadores"
    assert dispersion["G10"].value == "=SUBTOTAL(9,G7:G9)"
    assert dispersion["H7"].value == "NOMINA SEMANAL 48-2026"
    assert dispersion["F7"].value == "012180000001234563" and dispersion["F7"].number_format == "@"
    assert dispersion.freeze_panes == "C7" and dispersion.auto_filter.ref == "A6:H9"
    assert dispersion.page_setup.orientation == "landscape"

    sin_datos = libro["Sin datos bancarios"]
    motivos = {sin_datos.cell(row=f, column=1).value: sin_datos.cell(row=f, column=9).value for f in range(7, 11)}
    assert motivos["A03"] == "CLABE inválida: el dígito verificador no coincide"
    assert motivos["T01"].startswith("Tiene número de cuenta pero no CLABE")
    assert motivos["T02"] == "Sin CLABE ni cuenta"
    assert "debe tener 18 dígitos (tiene 17)" in motivos["T04"]
    assert resultado.trabajadores == 7
    assert any("CLABE capturada pero inválida" in a for a in resultado.advertencias)


def test_csv_generico_solo_con_trabajadores_de_clabe_valida(tmp_path):
    ruta, resultado = _construir(tmp_path)
    ruta_csv = tmp_path / "dispersion.csv"
    assert resultado.archivos_adicionales == [str(ruta_csv)]
    lineas = ruta_csv.read_bytes().decode("utf-8-sig").splitlines()
    assert len(lineas) == 4                                      # encabezado + 3 trabajadores
    assert lineas[1].startswith("A01,Ana Demo Pruebas,") and lineas[1].endswith(",2731.67,NOMINA SEMANAL 48-2026")
    assert any("CSV" in linea for linea in resultado.resumen)


def test_opciones_concepto_propio_sin_csv_y_sin_efectivo(tmp_path):
    ruta, resultado = _construir(tmp_path, concepto_pago="PAGO QUINCENA 12", generar_csv=False,
                                 incluir_efectivo=False)
    libro = load_workbook(ruta)
    assert "Efectivo" not in libro.sheetnames
    assert libro["Dispersión"]["H7"].value == "PAGO QUINCENA 12"
    assert not (tmp_path / "dispersion.csv").exists() and resultado.archivos_adicionales == []


def test_hoja_efectivo_reparte_solo_a_los_sin_datos(tmp_path):
    ruta, _ = _construir(tmp_path)
    hoja = load_workbook(ruta)["Efectivo"]
    encabezados = [c.value for c in hoja[6]]
    assert encabezados[:3] == ["Código", "Nombre", "Neto en efectivo"]
    assert encabezados[3:13] == ["$500", "$200", "$100", "$50", "$20", "$10", "$5", "$2", "$1", "$0.50"]
    assert encabezados[13] == "Resto menor a $0.50"
    assert hoja["A7"].value == "A03" and hoja["C7"].value == 2731.67
    assert (hoja["D7"].value, hoja["E7"].value, hoja["F7"].value) == (5, 1, 0)   # 2731.67 = 5x$500 + 1x$200 + ...
    assert hoja["B11"].value == "TOTAL EN EFECTIVO — 4 trabajadores"
    assert hoja["D11"].value == "=SUBTOTAL(9,D7:D10)"


def test_neto_negativo_se_excluye_por_omision_y_se_incluye_si_se_pide(tmp_path):
    movimientos = fabrica.construir_movimientos_falsos()
    prestamo = pd.DataFrame([fabrica._fila_de_movimiento(fabrica.ID_PERIODO, 5, 300, 300, "D", "Préstamo", 5000.0)])
    movimientos = pd.concat([movimientos, prestamo], ignore_index=True)
    _, resultado = _construir(tmp_path, movimientos=movimientos)
    assert resultado.trabajadores == 6
    assert any("neto en cero o negativo" in a for a in resultado.advertencias)
    _, con_negativo = _construir(tmp_path, movimientos=movimientos, solo_neto_positivo=False)
    assert con_negativo.trabajadores == 7


def test_neto_de_dispersion_es_el_mismo_de_la_lista_de_raya():
    netos = calcular_neto_por_empleado(fabrica.construir_movimientos_falsos())
    assert round(netos["Neto"].sum(), 2) == 12605.40
    assert round(netos["Obligaciones"].sum(), 2) == 5032.56
    assert netos.set_index("IdEmpleado").at[1, "Neto"] == 2731.67   # los informativos (107, 108) NO restan


def test_sin_movimientos_y_sin_neto_dan_error_claro(tmp_path):
    with pytest.raises(ValueError, match="no tiene movimientos"):
        _construir(tmp_path, movimientos=fabrica.construir_movimientos_falsos().iloc[0:0])
    todos_en_cero = fabrica.construir_movimientos_falsos()
    todos_en_cero["Importe"] = 0.0
    with pytest.raises(ValueError, match="neto por pagar"):
        _construir(tmp_path, movimientos=todos_en_cero)


# ───────────── encabezado con y sin logo ─────────────
def test_encabezado_sin_logo_y_con_logo_en_todas_las_hojas(tmp_path):
    ruta, _ = _construir(tmp_path)
    for hoja in load_workbook(ruta).worksheets:
        assert hoja["A1"].value == "Empresa Demo SA de CV" and len(hoja._images) == 0
    logo = fabrica.crear_logo_png(tmp_path / "logo.png")
    (tmp_path / "con_logo").mkdir()
    ruta_con_logo, _ = _construir(tmp_path / "con_logo", ruta_logo=logo)
    for hoja in load_workbook(ruta_con_logo).worksheets:
        assert len(hoja._images) == 1
        fabrica.comprobar_texto_junto_al_logo(hoja, "Empresa Demo SA de CV")


def test_logo_corrupto_no_rompe_el_reporte(tmp_path):
    falso = tmp_path / "logo.png"
    falso.write_text("esto no es una imagen")
    ruta, resultado = _construir(tmp_path, ruta_logo=str(falso))
    hoja = load_workbook(ruta)["Dispersión"]
    assert resultado.trabajadores == 7 and len(hoja._images) == 0 and hoja["A1"].value == "Empresa Demo SA de CV"


# ───────────── recalculado con LibreOffice ─────────────
@pytest.mark.skipif(SIN_LIBREOFFICE, reason="LibreOffice no está disponible")
def test_totales_recalculados_dispersado_mas_efectivo_es_el_neto_de_la_lista(tmp_path):
    ruta, _ = _construir(tmp_path)
    libro = load_workbook(fabrica.recalcular_con_libreoffice(ruta, tmp_path / "recalculado"), data_only=True)
    assert round(libro["Dispersión"]["G10"].value, 2) == 6565.93
    assert round(libro["Sin datos bancarios"]["H11"].value, 2) == 6039.47
    resumen = libro["Resumen"]
    assert round(resumen["B7"].value, 2) == 6565.93 and round(resumen["B8"].value, 2) == 6039.47
    assert round(resumen["B9"].value, 2) == 12605.40
    por_banco = {resumen.cell(row=f, column=1).value: (resumen.cell(row=f, column=2).value,
                                                        resumen.cell(row=f, column=3).value) for f in (13, 14)}
    assert por_banco["BBVA"] == (pytest.approx(3834.27), 2) and por_banco["Banorte"] == (pytest.approx(2731.66), 1)
    efectivo = libro["Efectivo"]
    valor_piezas = sum(efectivo.cell(row=12, column=c).value for c in range(4, 14))
    assert round(valor_piezas + efectivo["N11"].value, 2) == round(efectivo["C11"].value, 2) == 6039.47


# ───────────── el generador con BD (todo lo que consulta, reemplazado por datos inventados) ─────────────
def test_generador_usa_cobertura_consultas_y_nombre_de_empresa(tmp_path, monkeypatch):
    llamadas = fabrica.instalar_cobertura_falsa(monkeypatch, [fabrica.ID_PERIODO])
    ids_consultados = []

    @contextlib.contextmanager
    def conexion_falsa(datos, bd):
        yield None, None

    def movimientos_falsos(conexion, esquema, ids):
        ids_consultados.append(ids)
        return fabrica.construir_movimientos_falsos(), ["aviso de movimientos"]

    monkeypatch.setattr(dispersion_bancaria, "conexion_con_esquema", conexion_falsa)
    monkeypatch.setattr(dispersion_bancaria, "consultar_empleados", lambda *a, **k: fabrica.construir_empleados_falsos())
    monkeypatch.setattr(dispersion_bancaria, "consultar_movimientos", movimientos_falsos)
    monkeypatch.setattr(dispersion_bancaria, "consultar_datos_bancarios", lambda *a: fabrica.construir_datos_bancarios_falsos())
    monkeypatch.setattr(dispersion_bancaria, "nombre_de_empresa_para_encabezado", lambda c, bd, o: "Empresa Desde BD")

    opciones = {"cobertura": "periodo", "id_periodo": fabrica.ID_PERIODO}
    resultado = dispersion_bancaria.generar_dispersion_bancaria(None, "ctDEMO", str(tmp_path / "d.xlsx"), opciones)
    assert llamadas == [opciones] and ids_consultados == [[fabrica.ID_PERIODO]]
    assert resultado.advertencias[0] == "aviso de movimientos"
    assert load_workbook(tmp_path / "d.xlsx")["Dispersión"]["A1"].value == "Empresa Desde BD"


# ───────────── diagnóstico del esquema ─────────────
def test_diagnostico_vuelca_el_catalogo_de_bancos_y_avisa_si_no_existe():
    from herramientas.diagnostico_esquema import describir_catalogo_de_bancos

    class CursorFalso:
        description = [("IdBanco",), ("NombreBanco",)]

        def execute(self, sql):
            self.sql = sql

        def fetchall(self):
            return [(12, "BBVA"), (72, "Banorte")]

    class ConexionFalsa:
        def cursor(self):
            return CursorFalso()

    con_tabla = describir_catalogo_de_bancos(ConexionFalsa(), _esquema(["clabe"], con_bancos=True))
    assert con_tabla[-3:] == ["IdBanco\tNombreBanco", "12\tBBVA", "72\tBanorte"]
    sin_tabla = describir_catalogo_de_bancos(ConexionFalsa(), _esquema(["clabe"]))
    assert "sin tabla de bancos" in sin_tabla[-1]
