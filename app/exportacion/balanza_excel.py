"""Las dos hojas del Excel de la balanza.

Hoja 1: el MISMO acomodo que exporta CONTPAQi (8 columnas, datos desde la fila 8 y "Sumas
Iguales" al final), porque el importador de XML la lee así. No cambiarla sin revisar
`importar_xml_a_contabilidad/balanza_contpaqi.py`.
Hoja 2: la misma información con el formato de la casa (logo, bandas, sangría por nivel).
"""

import datetime

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter

from exportacion import tabla_reporte
from exportacion.encabezado_reporte import acomodar_encabezados_del_libro
from exportacion.estilos_excel import color_suave_del_azul, estilizar_celda_de_datos, FORMATO_IMPORTE
from reportes.datasets.balanza import NOMBRES_DE_LOS_SEIS_IMPORTES, RenglonDeBalanza, calcular_sumas_iguales

NOMBRE_HOJA_CONTPAQI = "Balanza de Comprobación"
# Esta hoja además delata que el archivo lo generó este programa y no CONTPAQi.
NOMBRE_HOJA_PRESENTACION = "Presentación Reporteador"
MESES_ABREVIADOS = ("Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic")
FORMATO_DE_IMPORTE_CONTPAQI = "#,##0.00"
PRIMERA_FILA_DE_CUENTAS = 8
ANCHOS_DE_COLUMNA = (13.7, 46, 14, 14, 14, 14, 14, 14)
CELDA_EN_BLANCO = " "          # CONTPAQi deja un espacio en el lado que no aplica


def fecha_como_contpaqi(fecha: datetime.date) -> str:
    """date(2026, 10, 31) -> '31/Oct/2026'."""
    return f"{fecha.day:02d}/{MESES_ABREVIADOS[fecha.month - 1]}/{fecha.year}"


def titulo_de_la_balanza(fecha_corte: datetime.date) -> str:
    return f"Balanza de comprobación al {fecha_como_contpaqi(fecha_corte)}"


def _escribir(hoja, fila: int, columna: int, valor, tamano: int = 10, negrita: bool = False,
              alineacion: str | None = None, es_importe: bool = False):
    celda = hoja.cell(row=fila, column=columna, value=valor)
    celda.font = Font(name="Arial", size=tamano, bold=negrita)
    if es_importe and not isinstance(valor, str):
        celda.number_format = FORMATO_DE_IMPORTE_CONTPAQI
        alineacion = alineacion or "right"
    elif isinstance(valor, str):
        celda.number_format = "@"
    if alineacion:
        celda.alignment = Alignment(horizontal=alineacion)
    return celda


def _escribir_encabezado_contpaqi(hoja, nombre_empresa: str, fecha_corte: datetime.date, fecha_impresion: datetime.date):
    _escribir(hoja, 1, 1, "CONTPAQ i", tamano=12)
    _escribir(hoja, 1, 4, nombre_empresa, tamano=12, alineacion="center")
    _escribir(hoja, 1, 8, "Hoja:      1", tamano=12, alineacion="right")
    _escribir(hoja, 2, 1, titulo_de_la_balanza(fecha_corte), tamano=12)
    _escribir(hoja, 2, 8, f"Fecha: {fecha_como_contpaqi(fecha_impresion)}", tamano=12, alineacion="right")
    for columna, texto in ((1, "C u e n t a"), (2, "N o m b r e"), (3, "Saldos"), (4, "Iniciales"),
                           (7, "Saldos"), (8, "Actuales")):
        _escribir(hoja, 5, columna, texto, negrita=True)
    for columna, texto in enumerate(("Deudor", "Acreedor", "Cargos", "Abonos", "Deudor", "Acreedor"), start=3):
        _escribir(hoja, 6, columna, texto, negrita=True)


def _escribir_pie_contpaqi(hoja, fila: int, sumas: dict):
    """Bloque final de CONTPAQi. Con 'movimientos o saldo no cero' lo no impreso siempre suma cero."""
    _escribir(hoja, fila, 1, CELDA_EN_BLANCO)
    _escribir(hoja, fila + 1, 2, "Total cuentas no impresas")
    for columna in (3, 5, 6, 7):
        _escribir(hoja, fila + 1, columna, 0, es_importe=True)
    _escribir(hoja, fila + 2, 2, CELDA_EN_BLANCO)
    for columna in (4, 8):
        _escribir(hoja, fila + 2, columna, 0, es_importe=True)
    _escribir(hoja, fila + 3, 1, CELDA_EN_BLANCO)
    _escribir(hoja, fila + 5, 2, "Sumas Iguales: ")
    for columna, nombre in ((3, "inicial_deudor"), (5, "cargos"), (6, "abonos"), (7, "actual_deudor")):
        _escribir(hoja, fila + 5, columna, sumas[nombre], es_importe=True)
    for columna, nombre in ((4, "inicial_acreedor"), (8, "actual_acreedor")):
        _escribir(hoja, fila + 6, columna, sumas[nombre], es_importe=True)


def escribir_hoja_contpaqi(hoja, renglones: list[RenglonDeBalanza], nombre_empresa: str,
                           fecha_corte: datetime.date, fecha_impresion: datetime.date):
    _escribir_encabezado_contpaqi(hoja, nombre_empresa, fecha_corte, fecha_impresion)
    fila = PRIMERA_FILA_DE_CUENTAS
    for renglon in renglones:
        _escribir(hoja, fila, 1, renglon.cuenta, negrita=renglon.es_de_mayor)
        _escribir(hoja, fila, 2, renglon.nombre, negrita=renglon.es_de_mayor)
        for columna, importe in enumerate(renglon.importes(), start=3):
            _escribir(hoja, fila, columna, CELDA_EN_BLANCO if importe is None else importe,
                      negrita=renglon.es_de_mayor, es_importe=True)
        fila += 1
    _escribir_pie_contpaqi(hoja, fila, calcular_sumas_iguales(renglones))
    for columna, ancho in enumerate(ANCHOS_DE_COLUMNA, start=1):
        hoja.column_dimensions[get_column_letter(columna)].width = ancho
    hoja.page_setup.orientation = "landscape"
    hoja.sheet_properties.pageSetUpPr.fitToPage = True
    hoja.page_setup.fitToHeight = 0
    hoja.print_title_rows = "5:6"


def _columnas_de_presentacion() -> list[tabla_reporte.ColumnaDeTabla]:
    columna = tabla_reporte.ColumnaDeTabla
    importes = ("Inicial deudor", "Inicial acreedor", "Cargos", "Abonos", "Actual deudor", "Actual acreedor")
    return ([columna("Cuenta", 13.7, "texto"), columna("Nombre", 50)]
            + [columna(titulo, 16, "importe") for titulo in importes]
            # Oculta: la usan las fórmulas de Sumas Iguales para no sumar dos veces mayor e hijas.
            + [columna("Afectable", 10, oculta=True)])


def _escribir_sumas_de_presentacion(hoja, columnas, primera: int, ultima: int):
    fila = ultima + 1
    letra_afectable = get_column_letter(len(columnas))
    for indice, columna in enumerate(columnas, start=1):
        letra, valor = get_column_letter(indice), None
        if indice == 2:
            valor = "Sumas iguales"
        elif columna.formato == "importe":
            valor = (f'=SUMIF(${letra_afectable}${primera}:${letra_afectable}${ultima},"Sí",'
                     f"{letra}{primera}:{letra}{ultima})")
        celda = hoja.cell(row=fila, column=indice, value=valor)
        estilizar_celda_de_datos(celda, color_suave_del_azul(0.60), negrita=True,
                                 formato_numero=FORMATO_IMPORTE if columna.formato == "importe" else None)


def escribir_hoja_de_presentacion(hoja, renglones: list[RenglonDeBalanza], fecha_corte: datetime.date, opciones: dict):
    columnas = _columnas_de_presentacion()
    fila_encabezado = tabla_reporte.escribir_encabezado_del_reporte(
        hoja, opciones, titulo_de_la_balanza(fecha_corte),
        [texto for texto in ("Cuentas con movimientos o saldo distinto de cero",
                             opciones.get("nota_de_la_balanza")) if texto])
    filas = [[r.cuenta, r.nombre, *r.importes(), "Sí" if r.es_afectable else "No"] for r in renglones]
    ubicacion = tabla_reporte.escribir_tabla_completa(
        hoja, fila_encabezado, columnas, [tabla_reporte.GrupoDeFilas(filas)], texto_total_general=None,
        congelar_en=f"C{fila_encabezado + 1}")
    for fila, renglon in zip(ubicacion.filas_de_datos, renglones):
        hoja.cell(row=fila, column=2).alignment = Alignment(vertical="center", indent=renglon.nivel - 1)
        if renglon.es_de_mayor:
            for columna in range(1, len(NOMBRES_DE_LOS_SEIS_IMPORTES) + 3):
                hoja.cell(row=fila, column=columna).font = Font(name="Calibri", size=10, bold=True)
    if renglones:
        _escribir_sumas_de_presentacion(hoja, columnas, ubicacion.primera_fila_datos, ubicacion.ultima_fila_cuerpo)


def guardar_libro_balanza(ruta: str, renglones: list[RenglonDeBalanza], fecha_corte: datetime.date, opciones: dict,
                          fecha_impresion: datetime.date | None = None):
    libro = Workbook()
    hoja_contpaqi = libro.active
    hoja_contpaqi.title = NOMBRE_HOJA_CONTPAQI
    escribir_hoja_contpaqi(hoja_contpaqi, renglones, opciones.get("nombre_empresa") or "", fecha_corte,
                           fecha_impresion or datetime.date.today())
    escribir_hoja_de_presentacion(libro.create_sheet(NOMBRE_HOJA_PRESENTACION), renglones, fecha_corte, opciones)
    acomodar_encabezados_del_libro(libro)
    libro.save(ruta)
