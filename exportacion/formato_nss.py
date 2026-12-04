"""NSS con o sin guiones, controlado por una celda de la propia hoja.

Excel no permite insertar un checkbox de formulario con openpyxl. La solución
que funciona en cualquier versión: una celda con lista desplegable "Sí/No".
El NSS crudo (11 dígitos, texto) vive en una columna auxiliar oculta y la
columna visible es una fórmula que lo muestra con o sin guiones según esa celda.
"""

import re

from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from exportacion.estilos_excel import AMARILLO_ENTRADA, relleno_solido

VALOR_CON_GUIONES = "Sí"
VALOR_SIN_GUIONES = "No"
ETIQUETA_CONTROL = "NSS con guiones:"


def limpiar_nss(valor) -> str:
    """Deja solo dígitos. Siempre devuelve texto.

    Texto y no número: si fuera número se perderían los ceros a la izquierda
    (hay NSS que empiezan en 0).
    """
    if valor is None:
        return ""
    texto = str(valor)
    if re.fullmatch(r"\d+\.0", texto):  # pandas a veces convierte 1234 en "1234.0"
        texto = texto[:-2]
    return re.sub(r"\D", "", texto)


def dar_formato_con_guiones(nss: str) -> str:
    """Mismo cálculo que hace la fórmula de Excel, para pruebas y para el log.

    Formato 2-2-2-4-1 como ContpaqI: 48-16-00-7288-9. Si no tiene 11 dígitos se
    devuelve tal cual: no inventamos un NSS.
    """
    if len(nss) != 11:
        return nss
    return f"{nss[0:2]}-{nss[2:4]}-{nss[4:6]}-{nss[6:10]}-{nss[10:11]}"


def construir_formula_nss_visible(celda_nss_crudo: str, celda_control_absoluta: str) -> str:
    """Fórmula (notación inglesa, openpyxl la guarda así; Excel la traduce solo).

    `n&""` en la rama sin guiones convierte un crudo vacío en texto vacío; sin
    eso Excel mostraría 0 para los trabajadores sin NSS.
    """
    n = celda_nss_crudo
    con_guiones = (f'MID({n},1,2)&"-"&MID({n},3,2)&"-"&MID({n},5,2)'
                   f'&"-"&MID({n},7,4)&"-"&MID({n},11,1)')
    return (f'=IF(LEN({n})<>11,{n}&"",'
            f'IF({celda_control_absoluta}="{VALOR_CON_GUIONES}",{con_guiones},{n}&""))')


def agregar_control_nss(hoja, fila: int, columna_etiqueta: int, con_guiones: bool = True) -> str:
    """Escribe 'NSS con guiones: [Sí]' y devuelve la referencia absoluta de la celda Sí/No."""
    hoja.cell(row=fila, column=columna_etiqueta, value=ETIQUETA_CONTROL).font = Font(
        bold=True, name="Calibri", size=10)
    hoja.cell(row=fila, column=columna_etiqueta).alignment = Alignment(horizontal="right")

    celda_control = hoja.cell(row=fila, column=columna_etiqueta + 1,
                              value=VALOR_CON_GUIONES if con_guiones else VALOR_SIN_GUIONES)
    celda_control.fill = relleno_solido(AMARILLO_ENTRADA)
    celda_control.font = Font(bold=True, name="Calibri", size=10)
    celda_control.alignment = Alignment(horizontal="center")

    validacion = DataValidation(type="list", formula1=f'"{VALOR_CON_GUIONES},{VALOR_SIN_GUIONES}"',
                                allow_blank=False, showDropDown=False)
    validacion.error = "Elige Sí o No"
    validacion.errorTitle = "Valor no válido"
    hoja.add_data_validation(validacion)
    validacion.add(celda_control)

    letra = get_column_letter(celda_control.column)
    return f"${letra}${fila}"


def escribir_nss_en_fila(hoja, fila: int, columna_visible: int, columna_cruda: int,
                         control_absoluto: str, nss_original):
    """Escribe el NSS crudo (texto) y la fórmula visible en la fila indicada."""
    letra_cruda = get_column_letter(columna_cruda)
    celda_cruda = hoja.cell(row=fila, column=columna_cruda, value=limpiar_nss(nss_original))
    celda_cruda.number_format = "@"  # formato texto
    hoja.cell(row=fila, column=columna_visible,
              value=construir_formula_nss_visible(f"{letra_cruda}{fila}", control_absoluto))
