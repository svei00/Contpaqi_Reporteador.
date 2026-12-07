"""Encabezado común de todos los reportes: logo de la empresa + título + subtítulos.

Todos los reportes (los de hoy y los que se agreguen) llaman a
`escribir_encabezado_reporte` para que el logo y el nombre de la empresa salgan
siempre en el mismo lugar. Así, agregar un reporte nuevo no obliga a volver a
resolver cómo se pone el logo.

Si el logo no existe, no se puede leer o Pillow no está instalado, el reporte
se genera igual, sin logo: un logo roto nunca debe impedir sacar la nómina.
"""

import copy
import os
import weakref
from dataclasses import dataclass

from openpyxl.drawing.image import Image as ImagenExcel
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter

# Alto máximo del logo en píxeles. Cabe en las 4 filas de encabezado (~80 px).
ALTO_MAXIMO_LOGO_PIXELES = 72
# Un logo muy apaisado (un banner) también se reduce a lo ancho: si no, empujaría el título
# varias columnas a la derecha y la hoja se vería vacía arriba.
ANCHO_MAXIMO_LOGO_PIXELES = 260
ALTO_FILA_ENCABEZADO_PUNTOS = 20

# Excel mide el ancho de columna en "caracteres" (~7 píxeles cada uno con Calibri 11). Una columna
# sin ancho propio mide 8.43. Se usa para saber cuántas columnas tapa el logo.
PIXELES_POR_UNIDAD_DE_ANCHO = 7
ANCHO_DE_COLUMNA_POR_OMISION = 8.43
# Separación entre el borde del logo y el inicio del texto.
MARGEN_ENTRE_LOGO_Y_TEXTO_PIXELES = 8
# Tope: aunque el logo sea enorme, el texto nunca se corre más allá de la columna H.
COLUMNA_MAXIMA_DEL_TEXTO = 8
FILAS_DEL_ENCABEZADO = range(1, 5)


@dataclass
class _EncabezadoEscrito:
    """Lo que hay que recordar de una hoja para volver a acomodar el texto cuando cambien los anchos."""
    ancho_logo_pixeles: int
    columna_minima: int      # lo que pidió quien llamó (primera_columna_texto)
    columna_actual: int      # dónde está hoy el texto


# Una entrada por hoja con logo. WeakKeyDictionary: si la hoja se descarta, la entrada desaparece sola.
_ENCABEZADOS_CON_LOGO = weakref.WeakKeyDictionary()


def _reducir_sin_deformar(imagen):
    """Baja alto y ancho al máximo permitido conservando la proporción (nunca agranda)."""
    factor = min(1.0, ALTO_MAXIMO_LOGO_PIXELES / imagen.height, ANCHO_MAXIMO_LOGO_PIXELES / imagen.width)
    if factor < 1.0:
        imagen.width = max(int(imagen.width * factor), 1)
        imagen.height = max(int(imagen.height * factor), 1)


def _insertar_logo(hoja, ruta_logo: str, celda_ancla: str = "A1") -> int | None:
    """Pone el logo reducido (sin deformarlo) en la hoja. Devuelve su ancho en píxeles, o None si no pudo."""
    if not ruta_logo or not os.path.isfile(ruta_logo):
        return None
    try:
        imagen = ImagenExcel(ruta_logo)
        _reducir_sin_deformar(imagen)
        hoja.add_image(imagen, celda_ancla)
        return int(imagen.width)
    except Exception:
        # Imagen corrupta, formato no soportado o Pillow ausente: seguimos sin logo.
        return None


def _ancho_en_pixeles_de_la_columna(hoja, numero_columna: int) -> float:
    """Ancho visible de una columna en píxeles; una columna oculta no ocupa lugar."""
    dimension = hoja.column_dimensions.get(get_column_letter(numero_columna))
    if dimension is not None and dimension.hidden:
        return 0
    ancho = dimension.width if dimension is not None and dimension.width else ANCHO_DE_COLUMNA_POR_OMISION
    return ancho * PIXELES_POR_UNIDAD_DE_ANCHO


def _primera_columna_libre_del_logo(hoja, ancho_logo_pixeles: int, columna_minima: int) -> int:
    """Primera columna donde ya cabe el texto sin quedar encima del logo.

    El logo arranca en A. Se van sumando los anchos de A, B, C... hasta cubrir el logo (más un
    margen); el texto empieza en la columna siguiente. Con A y B angostas eso es la D o la E;
    con una A ancha (p. ej. 38) basta la B. Nunca pasa de COLUMNA_MAXIMA_DEL_TEXTO.
    """
    necesario = ancho_logo_pixeles + MARGEN_ENTRE_LOGO_Y_TEXTO_PIXELES
    acumulado, columna = 0, 0
    while acumulado < necesario and columna < COLUMNA_MAXIMA_DEL_TEXTO - 1:
        columna += 1
        acumulado += _ancho_en_pixeles_de_la_columna(hoja, columna)
    return max(columna + 1, columna_minima)


def _mover_texto_del_encabezado(hoja, columna_origen: int, columna_destino: int):
    """Mueve valor y estilo de las filas 1-4 de una columna a otra (el texto y su formato viajan juntos)."""
    for fila in FILAS_DEL_ENCABEZADO:
        celda_vieja = hoja.cell(row=fila, column=columna_origen)
        if celda_vieja.value is None:
            continue
        celda_nueva = hoja.cell(row=fila, column=columna_destino, value=celda_vieja.value)
        celda_nueva.font = copy.copy(celda_vieja.font)
        celda_nueva.alignment = copy.copy(celda_vieja.alignment)
        celda_vieja.value = None


def acomodar_texto_del_encabezado(hoja):
    """Vuelve a calcular dónde empieza el texto con los anchos de columna YA definitivos.

    Al escribir el encabezado todavía no se sabe qué anchos tendrán las columnas (cada reporte los
    fija después, al terminar la tabla). Si A y B quedaron angostas, el logo se montaría sobre el
    título. Por eso los reportes llaman a `acomodar_encabezados_del_libro` justo antes de guardar.
    No hace nada en hojas sin logo.
    """
    registro = _ENCABEZADOS_CON_LOGO.get(hoja)
    if registro is None:
        return
    nueva_columna = _primera_columna_libre_del_logo(hoja, registro.ancho_logo_pixeles, registro.columna_minima)
    if nueva_columna != registro.columna_actual:
        _mover_texto_del_encabezado(hoja, registro.columna_actual, nueva_columna)
        registro.columna_actual = nueva_columna


def acomodar_encabezados_del_libro(libro):
    """Acomoda el texto del encabezado en TODAS las hojas del libro. Llamarla justo antes de `libro.save`."""
    for hoja in libro.worksheets:
        acomodar_texto_del_encabezado(hoja)


def escribir_encabezado_reporte(hoja, nombre_empresa: str, titulo: str,
                                subtitulos: list[str] | None = None,
                                ruta_logo: str | None = None,
                                primera_columna_texto: int = 1) -> int:
    """Escribe el bloque superior de la hoja y devuelve la fila donde YA se puede empezar.

    Layout: filas 1-4 reservadas. Si hay logo, ocupa A1 y el texto se recorre a la derecha, hasta
    la primera columna donde ya no queda encima de la imagen: se suman los anchos de A, B, C...
    (leídos de `hoja.column_dimensions`, 8.43 si no tienen) hasta cubrir el ancho del logo.
    `primera_columna_texto` es el mínimo. Como los anchos finales se fijan después, el reporte debe
    llamar a `acomodar_encabezados_del_libro(libro)` antes de guardar para reubicar el texto.
    Fila 1 empresa (negrita 14), fila 2 título (negrita 12), filas 3-4 subtítulos.
    Retorna 6 (una fila en blanco antes de la tabla), igual que la lista de raya.
    """
    ancho_logo_pixeles = _insertar_logo(hoja, ruta_logo or "")
    if ancho_logo_pixeles is None:
        columna_texto = primera_columna_texto
    else:
        columna_texto = _primera_columna_libre_del_logo(hoja, ancho_logo_pixeles, primera_columna_texto)
        _ENCABEZADOS_CON_LOGO[hoja] = _EncabezadoEscrito(ancho_logo_pixeles, primera_columna_texto, columna_texto)

    lineas = [(nombre_empresa, 14, True), (titulo, 12, True)]
    for subtitulo in (subtitulos or [])[:2]:
        lineas.append((subtitulo, 10, False))

    for desplazamiento, (texto, tamano, negrita) in enumerate(lineas):
        celda = hoja.cell(row=1 + desplazamiento, column=columna_texto, value=texto)
        celda.font = Font(name="Calibri", size=tamano, bold=negrita)
        celda.alignment = Alignment(vertical="center")
    for fila in range(1, 5):
        hoja.row_dimensions[fila].height = ALTO_FILA_ENCABEZADO_PUNTOS
    return 6
