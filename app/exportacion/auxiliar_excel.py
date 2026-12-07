"""El Excel del auxiliar: una consulta por cuenta (si hay varias), una hoja con un bloque por cuenta
y, para los bancos, su conciliación."""

import datetime

from openpyxl import Workbook
from openpyxl.utils import get_column_letter

from exportacion import conciliacion_excel, consulta_por_cuenta, tabla_reporte
from exportacion.encabezado_reporte import acomodar_encabezados_del_libro
from exportacion.estilos_excel import (color_de_banda, color_suave_del_azul, configurar_impresion_horizontal,
                                       estilizar_celda_de_datos)
from reportes.datasets.auxiliar import CuentaDeAuxiliar

NOMBRE_HOJA_AUXILIAR = "Auxiliar"
_Columna = tabla_reporte.ColumnaDeTabla
COLUMNAS_EN_PESOS = [_Columna("Fecha", 12, "fecha"), _Columna("Tipo", 10), _Columna("Folio", 8, "entero"),
                     _Columna("Concepto", 52), _Columna("Referencia", 20, "texto"), _Columna("Cargo", 15, "importe"),
                     _Columna("Abono", 15, "importe"), _Columna("Saldo", 16, "importe")]
COLUMNAS_EN_MONEDA_EXTRANJERA = [_Columna("Cargo M.E.", 13, "importe"), _Columna("Abono M.E.", 13, "importe"),
                                 _Columna("Saldo M.E.", 14, "importe")]
COLUMNA_UUID = _Columna("UUID", 40, "texto")


def _escribir_fila(hoja, fila: int, columnas: list, valores: list, color: str, negrita: bool = False):
    for indice, (columna, valor) in enumerate(zip(columnas, valores), start=1):
        celda = hoja.cell(row=fila, column=indice, value=valor)
        estilizar_celda_de_datos(celda, color, negrita=negrita,
                                 formato_numero=tabla_reporte.FORMATOS_DE_NUMERO.get(columna.formato))


def _escribir_bloque(hoja, fila: int, columnas: list, cuenta: CuentaDeAuxiliar, con_extranjera: bool) -> int:
    """Título, saldo inicial, movimientos y totales de una cuenta. Devuelve la siguiente fila libre.

    El saldo de cada renglón es una fórmula sobre el anterior, para que se pueda auditar en Excel.
    """
    signo = ("+", "-") if cuenta.datos.deudora else ("-", "+")
    titulo = f"{cuenta.cuenta}  {cuenta.datos.nombre}"
    _escribir_fila(hoja, fila, columnas, [titulo] + [None] * (len(columnas) - 1), color_suave_del_azul(0.80), True)
    hoja.cell(row=fila, column=1).number_format = "General"
    fila += 1

    # En las cuentas en pesos las columnas de moneda extranjera quedan vacías.
    extranjera = con_extranjera and cuenta.datos.en_moneda_extranjera
    inicial = [None] * len(columnas)
    inicial[3], inicial[7] = "Saldo inicial", cuenta.saldo_inicial
    if extranjera:
        inicial[10] = cuenta.saldo_inicial_extranjero
    _escribir_fila(hoja, fila, columnas, inicial, color_de_banda(1))
    fila_inicial = fila
    fila += 1

    for numero, m in enumerate(cuenta.movimientos, start=2):
        valores = [m.fecha, m.tipo_poliza, m.folio, m.concepto, m.referencia, m.cargo or None, m.abono or None,
                   f"=H{fila - 1}{signo[0]}F{fila}{signo[1]}G{fila}"]
        if con_extranjera:
            valores += ([m.cargo_extranjero or None, m.abono_extranjero or None,
                         f"=K{fila - 1}{signo[0]}I{fila}{signo[1]}J{fila}"] if extranjera else [None] * 3)
        _escribir_fila(hoja, fila, columnas, valores + [m.uuids or None], color_de_banda(numero))
        fila += 1

    ultima = fila - 1
    totales = [None] * len(columnas)
    totales[3] = "Totales y saldo final"
    for indice, letra in ((5, "F"), (6, "G")):
        totales[indice] = f"=SUM({letra}{fila_inicial}:{letra}{ultima})"
    totales[7] = f"=H{ultima}"
    if extranjera:
        totales[8] = f"=SUM(I{fila_inicial}:I{ultima})"
        totales[9] = f"=SUM(J{fila_inicial}:J{ultima})"
        totales[10] = f"=K{ultima}"
    _escribir_fila(hoja, fila, columnas, totales, color_suave_del_azul(0.60), True)
    return fila + 2


def columnas_del_auxiliar(cuentas: list[CuentaDeAuxiliar]) -> list:
    """Las columnas de moneda extranjera solo salen si alguna cuenta la usa."""
    con_extranjera = any(c.datos.en_moneda_extranjera for c in cuentas)
    return COLUMNAS_EN_PESOS + (COLUMNAS_EN_MONEDA_EXTRANJERA if con_extranjera else []) + [COLUMNA_UUID]


def escribir_hoja_auxiliar(hoja, cuentas: list[CuentaDeAuxiliar], desde: datetime.date, hasta: datetime.date,
                           opciones: dict):
    con_extranjera = any(c.datos.en_moneda_extranjera for c in cuentas)
    columnas = columnas_del_auxiliar(cuentas)
    fila_encabezado = tabla_reporte.escribir_encabezado_del_reporte(
        hoja, opciones, f"Auxiliar de cuentas del {desde:%d/%m/%Y} al {hasta:%d/%m/%Y}",
        [texto for texto in ("Solo pólizas afectadas", opciones.get("nota_del_auxiliar")) if texto])
    tabla_reporte.escribir_encabezados_de_tabla(hoja, fila_encabezado, columnas)
    fila = fila_encabezado + 1
    for cuenta in cuentas:
        fila = _escribir_bloque(hoja, fila, columnas, cuenta, con_extranjera)
    tabla_reporte.aplicar_anchos_de_columnas(hoja, columnas)
    hoja.freeze_panes = f"A{fila_encabezado + 1}"
    hoja.print_area = f"A1:{get_column_letter(len(columnas))}{fila}"
    configurar_impresion_horizontal(hoja, fila_titulos=fila_encabezado)


def guardar_libro_auxiliar(ruta: str, cuentas: list[CuentaDeAuxiliar], desde: datetime.date, hasta: datetime.date,
                           monedas: dict, opciones: dict):
    libro = Workbook()
    hoja = libro.active
    hoja.title = NOMBRE_HOJA_AUXILIAR
    escribir_hoja_auxiliar(hoja, cuentas, desde, hasta, opciones)
    if opciones.get("con_conciliacion", True):
        for cuenta in (c for c in cuentas if c.datos.es_de_banco):
            nombre_moneda, clave = monedas.get(cuenta.datos.id_moneda, ("", ""))
            conciliacion_excel.escribir_hoja_de_conciliacion(
                libro.create_sheet(conciliacion_excel.nombre_de_la_hoja(cuenta)), cuenta, hasta,
                f"{nombre_moneda} ({clave})" if clave else nombre_moneda, opciones)
    # Con una sola cuenta no hay nada que elegir.
    if len(cuentas) > 1:
        consulta_por_cuenta.escribir_consulta(libro, cuentas, desde, hasta, columnas_del_auxiliar(cuentas), opciones)
    acomodar_encabezados_del_libro(libro)
    libro.save(ruta)
