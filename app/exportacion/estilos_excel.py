"""Estilos compartidos de los reportes en Excel.

Aquí vive la paleta que antes estaba metida dentro de export_data() en el
monolito (azul 3182DF, banda EEF4FB, borde BDD0E8) más pequeños ayudantes para
no repetir el mismo bloque de estilos en cada reporte.
"""

from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

from exportacion.tint import tint

AZUL_ENCABEZADO = "3182DF"
FILA_ALTERNA = "EEF4FB"
COLOR_BORDE = "BDD0E8"
FONDO_TOTAL = "D6E4F5"

# Color de realce del NETO A PAGAR: un verde esmeralda. Contrasta con el azul de la tabla (la
# vista lo separa de inmediato) y es armónico con él (azul y verde son colores vecinos y ambos
# de temperatura fría). Antes el neto usaba un azul más oscuro, lo que rompía el bandeado.
VERDE_NETO = "1E8E5A"
GRIS_INFORMATIVO = "8C8C8C"
AMARILLO_ENTRADA = "FFF2CC"
TEXTO_OSCURO = "0F1117"

# Importes con dos decimales; los negativos salen en rojo para que salten a la vista.
FORMATO_IMPORTE = "#,##0.00;[Red]-#,##0.00"

_BORDE_FINO = Border(**{lado: Side(style="thin", color=COLOR_BORDE)
                        for lado in ("left", "right", "top", "bottom")})


def borde_fino() -> Border:
    return _BORDE_FINO


def relleno_solido(color_hex: str) -> PatternFill:
    """Relleno liso; acepta el color con o sin '#'."""
    color = color_hex.lstrip("#")
    return PatternFill(start_color=color, end_color=color, fill_type="solid")


def color_suave_del_azul(fraccion_blanco: float) -> str:
    """Azul institucional mezclado con blanco (sin '#'), para realces."""
    return tint(AZUL_ENCABEZADO, fraccion_blanco, con_almohadilla=False)


def estilizar_encabezado(celda, color_fondo: str = AZUL_ENCABEZADO, ajustar_texto: bool = False):
    """Encabezado de tabla: fondo a fuerza completa y texto blanco en negrita."""
    celda.fill = relleno_solido(color_fondo)
    celda.font = Font(bold=True, color="FFFFFF", name="Calibri", size=11)
    celda.border = _BORDE_FINO
    celda.alignment = Alignment(horizontal="center", vertical="center", wrap_text=ajustar_texto)


def estilizar_celda_de_datos(celda, color_fondo: str = "FFFFFF", negrita: bool = False,
                             formato_numero: str | None = None, color_texto: str | None = None,
                             alineacion_horizontal: str | None = None):
    """Celda de cuerpo: Calibri 10, borde fino y el color de banda que se pida."""
    celda.fill = relleno_solido(color_fondo)
    celda.border = _BORDE_FINO
    argumentos_fuente = {"name": "Calibri", "size": 10, "bold": negrita}
    if color_texto:
        argumentos_fuente["color"] = color_texto
    celda.font = Font(**argumentos_fuente)
    celda.alignment = Alignment(vertical="center", horizontal=alineacion_horizontal)
    if formato_numero:
        celda.number_format = formato_numero


def color_de_banda(numero_de_fila_en_grupo: int) -> str:
    """Filas alternas: la primera del grupo es blanca, la segunda azul claro..."""
    return FILA_ALTERNA if numero_de_fila_en_grupo % 2 == 1 else "FFFFFF"


def ajustar_ancho_automatico(hoja, ancho_maximo: int = 50, fila_inicial: int = 1):
    """Ancho por columna según el texto más largo.

    Las fórmulas (empiezan con '=') se ignoran: su texto es largo pero lo que
    se ve en pantalla es corto y ensancharía la columna sin necesidad.
    """
    for columna in hoja.columns:
        largos = [len(str(c.value)) for c in columna
                  if c.row >= fila_inicial and c.value is not None
                  and not str(c.value).startswith("=")]
        mayor = max(largos, default=10)
        hoja.column_dimensions[get_column_letter(columna[0].column)].width = min(mayor + 4, ancho_maximo)


def configurar_impresion_horizontal(hoja, fila_titulos: int | None = None):
    """Horizontal, 1 página de ancho, márgenes estrechos y pie 'Página X de Y'."""
    hoja.page_setup.orientation = "landscape"
    hoja.page_setup.fitToWidth = 1
    hoja.page_setup.fitToHeight = 0  # 0 = todas las páginas que hagan falta a lo alto
    hoja.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    hoja.page_margins.left = hoja.page_margins.right = 0.25
    hoja.page_margins.top = hoja.page_margins.bottom = 0.4
    hoja.oddFooter.center.text = "Página &P de &N"
    if fila_titulos:
        hoja.print_title_rows = f"{fila_titulos}:{fila_titulos}"


# Bandeado del neto: usa las MISMAS dos alternancias que el resto de la tabla (una fila clara y
# otra más clara), solo que en verde. Así el neto destaca por color sin perder el "banded row".
_NETO_FILA_CLARA = 0.82
_NETO_FILA_MAS_CLARA = 0.92


def color_neto_de_banda(color_banda_de_la_fila: str) -> str:
    """Verde de la celda de neto que corresponde a la banda (azul claro o blanca) de su fila."""
    fraccion = _NETO_FILA_CLARA if color_banda_de_la_fila == FILA_ALTERNA else _NETO_FILA_MAS_CLARA
    return tint(VERDE_NETO, fraccion, con_almohadilla=False)


def color_neto_de_totales(fraccion_blanco: float = 0.65) -> str:
    """Verde más marcado para el neto en las filas de subtotal y total general."""
    return tint(VERDE_NETO, fraccion_blanco, con_almohadilla=False)
