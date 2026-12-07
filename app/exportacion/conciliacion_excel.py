"""Hoja de conciliación bancaria: una por cada cuenta de banco del auxiliar.

Arriba el cálculo (banco ajustado contra libros ajustado), en medio los movimientos de los libros
para marcar los que ya aparecen en el estado de cuenta y abajo las partidas que se capturan a mano.
Los cuatro tipos de partida y su orden (Fecha, Concepto, Tipo, Importe) son los de la hoja
Conciliacion_Bancaria del papel de trabajo, para poder pegarlas ahí.
"""

import datetime

from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font
from openpyxl.worksheet.datavalidation import DataValidation

from exportacion import tabla_reporte
from exportacion.estilos_excel import (AMARILLO_ENTRADA, FORMATO_IMPORTE, color_de_banda, color_suave_del_azul,
                                       estilizar_celda_de_datos, relleno_solido)
from reportes.datasets.auxiliar import CuentaDeAuxiliar

PREFIJO_DE_HOJA = "Conc "
DEPOSITO_EN_TRANSITO = "Depósito en tránsito"
CHEQUE_EN_CIRCULACION = "Cheque en circulación"
CARGO_NO_REGISTRADO = "Cargo no registrado (comisión/IVA)"
ABONO_NO_REGISTRADO = "Abono no registrado (interés)"
TIPOS_DE_PARTIDA = (DEPOSITO_EN_TRANSITO, CHEQUE_EN_CIRCULACION, CARGO_NO_REGISTRADO, ABONO_NO_REGISTRADO)
RENGLONES_PARA_PARTIDAS = 15
MARCA_SI, MARCA_NO = "Sí", "No"
ETIQUETA_SALDO_DEL_BANCO = "Saldo según estado de cuenta (captúralo)"
TEXTO_CONCILIADO, TEXTO_POR_REVISAR = "CONCILIADO", "Revisar"
COLUMNA_DEL_TIPO, COLUMNA_DE_LA_MARCA = 3, 7


def nombre_de_la_hoja(cuenta: CuentaDeAuxiliar) -> str:
    return f"{PREFIJO_DE_HOJA}{cuenta.cuenta}"


def _movimientos_que_ve_el_banco(cuenta: CuentaDeAuxiliar) -> list[tuple]:
    """(movimiento, cargo, abono) en la moneda de la cuenta.

    En una cuenta en dólares se usan los dólares; las revaluaciones (solo pesos) no pasan por el banco.
    """
    if cuenta.datos.en_moneda_extranjera:
        filas = [(m, m.cargo_extranjero, m.abono_extranjero) for m in cuenta.movimientos]
    else:
        filas = [(m, m.cargo, m.abono) for m in cuenta.movimientos]
    return [(m, cargo, abono) for m, cargo, abono in filas if cargo or abono]


def _titulo_de_seccion(hoja, fila: int, texto: str):
    for columna in range(1, COLUMNA_DE_LA_MARCA + 1):
        celda = hoja.cell(row=fila, column=columna, value=texto if columna == 1 else None)
        celda.fill = relleno_solido(color_suave_del_azul(0.80))
        celda.font = Font(name="Calibri", size=10, bold=True)


def _renglon_de_calculo(hoja, fila: int, etiqueta: str, valor, negrita: bool = False, es_captura: bool = False):
    """Etiqueta en la columna B e importe en la D."""
    celda_etiqueta = hoja.cell(row=fila, column=2, value=etiqueta)
    celda_etiqueta.font = Font(name="Calibri", size=10, bold=negrita)
    celda = hoja.cell(row=fila, column=4, value=valor)
    estilizar_celda_de_datos(celda, AMARILLO_ENTRADA if es_captura else "FFFFFF", negrita=negrita,
                             formato_numero=FORMATO_IMPORTE)


def _escribir_movimientos(hoja, fila_encabezado: int, filas: list[tuple]) -> tuple[int, int]:
    """Tabla de movimientos de los libros. Devuelve (primera, última) fila de datos."""
    titulos = ("Fecha", "Concepto", "Referencia", "Póliza", "Cargo (depósito)", "Abono (retiro)",
               "¿En el estado de cuenta?")
    tabla_reporte.escribir_encabezados_de_tabla(hoja, fila_encabezado,
                                                [tabla_reporte.ColumnaDeTabla(t) for t in titulos])
    marcas = DataValidation(type="list", formula1=f'"{MARCA_SI},{MARCA_NO}"', allow_blank=True)
    hoja.add_data_validation(marcas)
    primera = fila = fila_encabezado + 1
    # Aunque no haya movimientos queda un renglón vacío, para que las fórmulas tengan un rango.
    for numero, datos in enumerate(filas or [None], start=1):
        movimiento, cargo, abono = datos if datos else (None, None, None)
        valores = ([movimiento.fecha, movimiento.concepto, movimiento.referencia,
                    f"{movimiento.tipo_poliza} {movimiento.folio}", cargo or None, abono or None, None]
                   if movimiento else [None] * len(titulos))
        for columna, valor in enumerate(valores, start=1):
            celda = hoja.cell(row=fila, column=columna, value=valor)
            es_marca = columna == COLUMNA_DE_LA_MARCA
            estilizar_celda_de_datos(
                celda, AMARILLO_ENTRADA if es_marca else color_de_banda(numero),
                formato_numero={1: "dd/mm/yyyy", 5: FORMATO_IMPORTE, 6: FORMATO_IMPORTE}.get(columna),
                alineacion_horizontal="center" if es_marca else None)
        marcas.add(hoja.cell(row=fila, column=COLUMNA_DE_LA_MARCA))
        fila += 1
    return primera, fila - 1


def _escribir_partidas_de_captura(hoja, fila_encabezado: int) -> tuple[int, int]:
    titulos = ("Fecha", "Concepto", "Tipo", "Importe")
    tabla_reporte.escribir_encabezados_de_tabla(hoja, fila_encabezado,
                                                [tabla_reporte.ColumnaDeTabla(t) for t in titulos])
    lista = DataValidation(type="list", formula1=f'"{",".join(TIPOS_DE_PARTIDA)}"', allow_blank=True)
    hoja.add_data_validation(lista)
    primera, ultima = fila_encabezado + 1, fila_encabezado + RENGLONES_PARA_PARTIDAS
    for fila in range(primera, ultima + 1):
        for columna, formato in enumerate(("dd/mm/yyyy", "@", "@", FORMATO_IMPORTE), start=1):
            estilizar_celda_de_datos(hoja.cell(row=fila, column=columna), AMARILLO_ENTRADA, formato_numero=formato)
        lista.add(hoja.cell(row=fila, column=COLUMNA_DEL_TIPO))
    return primera, ultima


def escribir_hoja_de_conciliacion(hoja, cuenta: CuentaDeAuxiliar, hasta: datetime.date, moneda: str, opciones: dict):
    extranjera = cuenta.datos.en_moneda_extranjera
    saldo_en_libros = cuenta.saldo_final_extranjero if extranjera else cuenta.saldo_final
    subtitulos = [f"{cuenta.cuenta}  {cuenta.datos.nombre}", f"Importes en {moneda}" if moneda else ""]
    fila = tabla_reporte.escribir_encabezado_del_reporte(
        hoja, opciones, f"Conciliación bancaria al {hasta:%d/%m/%Y}", [s for s in subtitulos if s])

    # Los renglones del cálculo van en posiciones fijas respecto a este primero.
    banco, deposito, cheque, banco_ajustado = fila, fila + 1, fila + 2, fila + 3
    libros, abono, cargo, libros_ajustado = fila + 5, fila + 6, fila + 7, fila + 8
    diferencia, resultado = fila + 10, fila + 11

    _titulo_de_seccion(hoja, fila + 13, "Movimientos del periodo según libros: pon Sí en los que aparecen en el estado de cuenta")
    primera, ultima = _escribir_movimientos(hoja, fila + 14, _movimientos_que_ve_el_banco(cuenta))
    _titulo_de_seccion(hoja, ultima + 2,
                       "Otras partidas: lo que está en el banco y no en libros, y lo pendiente de meses anteriores")
    desde_partida, hasta_partida = _escribir_partidas_de_captura(hoja, ultima + 3)

    def por_marcar(columna):
        """Movimientos de los libros que NO se marcaron con Sí (en blanco cuenta como No)."""
        return f'SUMIFS({columna}{primera}:{columna}{ultima},$G${primera}:$G${ultima},"<>{MARCA_SI}")'

    def capturado(tipo):
        return f'SUMIF($C${desde_partida}:$C${hasta_partida},"{tipo}",$D${desde_partida}:$D${hasta_partida})'

    _renglon_de_calculo(hoja, banco, ETIQUETA_SALDO_DEL_BANCO, None, es_captura=True)
    _renglon_de_calculo(hoja, deposito, "(+) Depósitos en tránsito",
                        f"={por_marcar('E')}+{capturado(DEPOSITO_EN_TRANSITO)}")
    _renglon_de_calculo(hoja, cheque, "(−) Cheques y retiros en circulación",
                        f"={por_marcar('F')}+{capturado(CHEQUE_EN_CIRCULACION)}")
    _renglon_de_calculo(hoja, banco_ajustado, "(=) Saldo del banco ajustado",
                        f"=D{banco}+D{deposito}-D{cheque}", negrita=True)
    _renglon_de_calculo(hoja, libros, f"Saldo según libros al {hasta:%d/%m/%Y}", saldo_en_libros)
    _renglon_de_calculo(hoja, abono, "(+) Abonos no registrados", f"={capturado(ABONO_NO_REGISTRADO)}")
    _renglon_de_calculo(hoja, cargo, "(−) Cargos no registrados", f"={capturado(CARGO_NO_REGISTRADO)}")
    _renglon_de_calculo(hoja, libros_ajustado, "(=) Saldo en libros ajustado",
                        f"=D{libros}+D{abono}-D{cargo}", negrita=True)
    _renglon_de_calculo(hoja, diferencia, "Diferencia (banco ajustado − libros ajustado)",
                        f'=IF(ISBLANK(D{banco}),"",ROUND(D{banco_ajustado}-D{libros_ajustado},2))', negrita=True)
    _renglon_de_calculo(hoja, resultado, "Resultado",
                        f'=IF(ISBLANK(D{banco}),"Captura el saldo del banco",'
                        f'IF(ABS(D{diferencia})<0.005,"{TEXTO_CONCILIADO}","{TEXTO_POR_REVISAR}"))', negrita=True)
    hoja.cell(row=resultado, column=4).alignment = Alignment(horizontal="center")
    for texto, color in ((TEXTO_CONCILIADO, "C6EFCE"), (TEXTO_POR_REVISAR, tabla_reporte.ROJO_CLARO)):
        hoja.conditional_formatting.add(
            f"D{resultado}", FormulaRule(formula=[f'$D${resultado}="{texto}"'], fill=relleno_solido(color)))

    for columna, ancho in zip("ABCDEFG", (13, 52, 34, 18, 16, 16, 24)):
        hoja.column_dimensions[columna].width = ancho
    hoja.page_setup.orientation = "landscape"
    hoja.sheet_properties.pageSetUpPr.fitToPage = True
    hoja.page_setup.fitToHeight = 0


def tiene_capturas(hoja) -> bool:
    """True si en esta hoja alguien ya capturó el saldo del banco, una marca o una partida."""
    for fila in hoja.iter_rows(max_col=COLUMNA_DE_LA_MARCA, values_only=True):
        fila = tuple(fila) + (None,) * (COLUMNA_DE_LA_MARCA - len(fila))
        if fila[1] == ETIQUETA_SALDO_DEL_BANCO and fila[3] not in (None, ""):
            return True
        if fila[COLUMNA_DEL_TIPO - 1] in TIPOS_DE_PARTIDA or fila[COLUMNA_DE_LA_MARCA - 1] in (MARCA_SI, MARCA_NO):
            return True
    return False
