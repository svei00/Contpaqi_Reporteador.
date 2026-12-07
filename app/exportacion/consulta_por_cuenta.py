"""Hoja "Consulta por cuenta": una lista desplegable y debajo los movimientos de la cuenta elegida.

La lista sale de las cuentas que trae el propio auxiliar, así que no hay que dar de alta ninguna en
el código. Funciona con fórmulas (sin macros): los datos viven en una hoja oculta y la hoja visible
los va a buscar según la cuenta elegida.
"""

import datetime

from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from exportacion import tabla_reporte
from exportacion.estilos_excel import (AMARILLO_ENTRADA, borde_fino, color_de_banda, color_suave_del_azul,
                                       configurar_impresion_horizontal, estilizar_celda_de_datos, relleno_solido)
from reportes.datasets.auxiliar import CuentaDeAuxiliar

NOMBRE_HOJA_CONSULTA = "Consulta por cuenta"
NOMBRE_HOJA_DE_DATOS = "Datos consulta"

# En la hoja oculta: los movimientos empiezan en la columna A y la lista de cuentas en la O.
PRIMERA_COLUMNA_DE_CUENTAS = 15
# Por cada cuenta: etiqueta, primera fila de sus movimientos, cuántos son y sus saldos y totales.
CAMPOS_DE_CUENTA = ("cuenta", "primera_fila", "movimientos", "saldo_inicial", "cargos", "abonos", "saldo_final",
                    "inicial_me", "cargos_me", "abonos_me", "final_me", "es_extranjera")


def etiqueta_de_cuenta(cuenta: CuentaDeAuxiliar) -> str:
    return f"{cuenta.cuenta}  {cuenta.datos.nombre}"


def _letra_del_campo(campo: str) -> str:
    return get_column_letter(PRIMERA_COLUMNA_DE_CUENTAS + CAMPOS_DE_CUENTA.index(campo))


def _datos_de_la_cuenta(cuenta: CuentaDeAuxiliar, primera_fila: int) -> list:
    extranjera = cuenta.datos.en_moneda_extranjera
    return [etiqueta_de_cuenta(cuenta), primera_fila, len(cuenta.movimientos), cuenta.saldo_inicial,
            cuenta.total_cargos, cuenta.total_abonos, cuenta.saldo_final, cuenta.saldo_inicial_extranjero,
            round(sum(m.cargo_extranjero for m in cuenta.movimientos), 2),
            round(sum(m.abono_extranjero for m in cuenta.movimientos), 2),
            cuenta.saldo_final_extranjero, 1 if extranjera else 0]


def _escribir_datos(hoja, cuentas: list[CuentaDeAuxiliar], con_extranjera: bool):
    """Hoja oculta: todos los movimientos seguidos, cuenta por cuenta, y la lista de cuentas.

    Las columnas de los movimientos van EN EL MISMO ORDEN que las de la hoja visible, porque cada
    fórmula toma la columna de su misma letra.
    """
    for columna, campo in enumerate(CAMPOS_DE_CUENTA, start=PRIMERA_COLUMNA_DE_CUENTAS):
        hoja.cell(row=1, column=columna, value=campo)
    fila = 2
    for numero, cuenta in enumerate(cuentas, start=2):
        for columna, valor in enumerate(_datos_de_la_cuenta(cuenta, fila), start=PRIMERA_COLUMNA_DE_CUENTAS):
            hoja.cell(row=numero, column=columna, value=valor)
        extranjera = cuenta.datos.en_moneda_extranjera
        for m in cuenta.movimientos:
            valores = [m.fecha, m.tipo_poliza, m.folio, m.concepto, m.referencia, m.cargo or None, m.abono or None,
                       m.saldo]
            if con_extranjera:
                valores += ([m.cargo_extranjero or None, m.abono_extranjero or None, m.saldo_extranjero]
                            if extranjera else [None] * 3)
            for columna, valor in enumerate(valores + [m.uuids or None], start=1):
                hoja.cell(row=fila, column=columna, value=valor)
            fila += 1


def _dato_elegido(campo: str, celda_de_posicion: str, cantidad_de_cuentas: int) -> str:
    """Fórmula (sin '=') que trae un campo de la cuenta elegida."""
    letra = _letra_del_campo(campo)
    return f"INDEX('{NOMBRE_HOJA_DE_DATOS}'!${letra}$2:${letra}${cantidad_de_cuentas + 1},{celda_de_posicion})"


def escribir_consulta(libro, cuentas: list[CuentaDeAuxiliar], desde: datetime.date, hasta: datetime.date,
                      columnas: list, opciones: dict):
    """Agrega al libro la hoja de consulta (la primera) y su hoja oculta de datos.

    `columnas` son las mismas de la hoja del auxiliar, y van en el mismo orden que los datos.
    """
    hoja = libro.create_sheet(NOMBRE_HOJA_CONSULTA, 0)
    datos = libro.create_sheet(NOMBRE_HOJA_DE_DATOS)
    con_extranjera = any(c.datos.en_moneda_extranjera for c in cuentas)
    _escribir_datos(datos, cuentas, con_extranjera)
    datos.sheet_state = "hidden"
    total_de_cuentas = len(cuentas)
    mas_movimientos = max(len(c.movimientos) for c in cuentas)

    fila = tabla_reporte.escribir_encabezado_del_reporte(
        hoja, opciones, f"Auxiliar por cuenta del {desde:%d/%m/%Y} al {hasta:%d/%m/%Y}",
        ["Elige la cuenta en la celda amarilla"])

    # La lista desplegable, y a un lado (oculta) la posición de la cuenta elegida.
    hoja.cell(row=fila, column=1, value="Cuenta:").font = Font(name="Calibri", size=11, bold=True)
    hoja.merge_cells(start_row=fila, start_column=4, end_row=fila, end_column=5)
    selector = hoja.cell(row=fila, column=4, value=etiqueta_de_cuenta(cuentas[0]))
    for columna in (4, 5):
        celda = hoja.cell(row=fila, column=columna)
        celda.fill, celda.border = relleno_solido(AMARILLO_ENTRADA), borde_fino()
    selector.font = Font(name="Calibri", size=11, bold=True)
    etiquetas = _letra_del_campo("cuenta")
    lista = DataValidation(type="list", allow_blank=False,
                           formula1=f"'{NOMBRE_HOJA_DE_DATOS}'!${etiquetas}$2:${etiquetas}${total_de_cuentas + 1}")
    hoja.add_data_validation(lista)
    lista.add(selector)

    columna_oculta = len(columnas) + 1
    letra_oculta = get_column_letter(columna_oculta)
    hoja.column_dimensions[letra_oculta].hidden = True
    posicion = f"${letra_oculta}${fila}"
    hoja.cell(row=fila, column=columna_oculta,
              value=f"=MATCH($D${fila},'{NOMBRE_HOJA_DE_DATOS}'!${etiquetas}$2:${etiquetas}${total_de_cuentas + 1},0)")

    fila_encabezado = fila + 2
    tabla_reporte.escribir_encabezados_de_tabla(hoja, fila_encabezado, columnas)
    _escribir_totales_y_saldo_inicial(hoja, fila_encabezado + 1, columnas, posicion, total_de_cuentas, con_extranjera)
    _escribir_renglones(hoja, fila_encabezado + 3, columnas, posicion, total_de_cuentas, mas_movimientos)

    tabla_reporte.aplicar_anchos_de_columnas(hoja, columnas)
    hoja.freeze_panes = f"A{fila_encabezado + 3}"
    hoja.print_area = f"A1:{get_column_letter(len(columnas))}{fila_encabezado + 2 + max(mas_movimientos, 1)}"
    configurar_impresion_horizontal(hoja, fila_titulos=fila_encabezado)
    libro.active = 0


def _escribir_totales_y_saldo_inicial(hoja, fila: int, columnas: list, posicion: str, total_de_cuentas: int,
                                      con_extranjera: bool):
    """Van arriba de los movimientos: así se ven sin importar cuántos tenga la cuenta elegida."""
    def dato(campo):
        return "=" + _dato_elegido(campo, posicion, total_de_cuentas)

    def dato_en_extranjera(campo):
        es_extranjera = _dato_elegido("es_extranjera", posicion, total_de_cuentas)
        return f'=IF({es_extranjera}=1,{_dato_elegido(campo, posicion, total_de_cuentas)},"")'

    totales = {4: "Totales y saldo final", 6: dato("cargos"), 7: dato("abonos"), 8: dato("saldo_final")}
    inicial = {4: "Saldo inicial", 8: dato("saldo_inicial")}
    if con_extranjera:
        totales.update({9: dato_en_extranjera("cargos_me"), 10: dato_en_extranjera("abonos_me"),
                        11: dato_en_extranjera("final_me")})
        inicial[11] = dato_en_extranjera("inicial_me")
    for numero, (valores, color, negrita) in enumerate(
            ((totales, color_suave_del_azul(0.60), True), (inicial, color_de_banda(1), False))):
        for indice, columna in enumerate(columnas, start=1):
            celda = hoja.cell(row=fila + numero, column=indice, value=valores.get(indice))
            estilizar_celda_de_datos(celda, color, negrita=negrita,
                                     formato_numero=tabla_reporte.FORMATOS_DE_NUMERO.get(columna.formato))


def _escribir_renglones(hoja, primera: int, columnas: list, posicion: str, total_de_cuentas: int,
                        mas_movimientos: int):
    """Tantos renglones como la cuenta con más movimientos; los que sobran quedan en blanco."""
    if not mas_movimientos:
        return
    letra_oculta = get_column_letter(len(columnas) + 1)
    cantidad = _dato_elegido("movimientos", posicion, total_de_cuentas)
    primera_en_datos = _dato_elegido("primera_fila", posicion, total_de_cuentas)
    for numero in range(1, mas_movimientos + 1):
        fila = primera + numero - 1
        # En la columna oculta: la fila de la hoja de datos que toca, o nada si la cuenta ya terminó.
        hoja.cell(row=fila, column=len(columnas) + 1,
                  value=f'=IF({numero}<={cantidad},{primera_en_datos}+{numero - 1},"")')
        origen = f"${letra_oculta}{fila}"
        for indice, columna in enumerate(columnas, start=1):
            letra = get_column_letter(indice)
            valor = f"INDEX('{NOMBRE_HOJA_DE_DATOS}'!{letra}:{letra},{origen})"
            # El IF doble evita que una celda vacía salga como 0.
            celda = hoja.cell(row=fila, column=indice,
                              value=f'=IF({origen}="","",IF({valor}="","",{valor}))')
            formato = tabla_reporte.FORMATOS_DE_NUMERO.get(columna.formato)
            # Con formato de texto Excel mostraría la fórmula en lugar de su resultado.
            if formato and formato != "@":
                celda.number_format = formato
            celda.font = Font(name="Calibri", size=10)
            celda.alignment = Alignment(vertical="center")
    rango = f"A{primera}:{get_column_letter(len(columnas))}{primera + mas_movimientos - 1}"
    con_dato = f'${letra_oculta}{primera}<>""'
    hoja.conditional_formatting.add(rango, FormulaRule(
        formula=[f"AND({con_dato},MOD(ROW(),2)=0)"], fill=relleno_solido(color_suave_del_azul(0.90))))
    hoja.conditional_formatting.add(rango, FormulaRule(formula=[con_dato], border=borde_fino()))
