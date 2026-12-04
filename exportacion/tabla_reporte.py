"""Tablas de reporte con el estilo común (azul, bandeado, autofiltro, congelar, impresión).

Los reportes nuevos de la iteración 2 (dispersión, comparativo, acumulado, altas y
bajas, obligaciones, provisión) escriben todos una tabla parecida. En vez de repetir
en cada uno el bloque "encabezado azul + filas bandeadas + subtotales + autofiltro",
aquí vive una sola implementación. Cada reporte solo decide QUÉ columnas y QUÉ filas.

Convenciones de este archivo:
  * Una celda de una fila puede ser un valor, `None` o una fórmula (texto que empieza
    con "="). Dentro de una fórmula, `{fila}` se sustituye por el número de fila real
    de la celda: así se puede escribir `=F{fila}-E{fila}` sin llevar la cuenta a mano.
  * Los totales usan SUBTOTAL(9, ...) para que, al filtrar en Excel, el total siga
    lo que se ve en pantalla, y para que el total general no duplique los subtotales.
"""

import datetime
from dataclasses import dataclass, field

import pandas as pd
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter

from exportacion.encabezado_reporte import escribir_encabezado_reporte
from exportacion.estilos_excel import (
    AMARILLO_ENTRADA, AZUL_ENCABEZADO, FONDO_TOTAL, FORMATO_IMPORTE, color_de_banda,
    color_suave_del_azul, configurar_impresion_horizontal, estilizar_celda_de_datos,
    estilizar_encabezado, relleno_solido)

# Claves de formato que usan las columnas (así los reportes no repiten cadenas de Excel).
FORMATOS_DE_NUMERO = {
    "importe": FORMATO_IMPORTE,
    "entero": "0",
    "decimal": "#,##0.00",
    "porcentaje": "0.0%",
    "fecha": "dd/mm/yyyy",
    "texto": "@",
}
ROJO_CLARO = "FFC7CE"


@dataclass
class ColumnaDeTabla:
    titulo: str
    ancho: float = 14
    formato: str | None = None           # clave de FORMATOS_DE_NUMERO
    alineacion: str | None = None        # "left" | "center" | "right"
    suma_en_totales: bool = False        # subtotal / total general = SUBTOTAL(9, ...)
    formula_en_totales: str | None = None  # alternativa a la suma (usa {fila}); p. ej. un % calculado
    color_encabezado: str = AZUL_ENCABEZADO
    en_negrita: bool = False
    color_texto: str | None = None
    oculta: bool = False


@dataclass
class GrupoDeFilas:
    """Un bloque de filas con su fila-título y su subtotal opcionales."""
    filas: list[list]
    nombre: str | None = None            # "Administrativo"
    titulo: str | None = None            # "Departamento: Administrativo" (None = sin fila-título ni subtotal)


@dataclass
class UbicacionDeTabla:
    """Dónde quedó cada cosa, para que otras hojas puedan apuntar con fórmulas."""
    fila_encabezado: int
    primera_fila_datos: int
    ultima_fila_cuerpo: int              # última fila antes del total general (incluye subtotales)
    fila_total_general: int | None = None
    fila_subtotal_por_grupo: dict = field(default_factory=dict)
    filas_de_datos: list[int] = field(default_factory=list)


def escribir_encabezado_del_reporte(hoja, opciones: dict, titulo: str,
                                    subtitulos: list[str] | None = None) -> int:
    """Logo + empresa + título + subtítulos, leyendo `ruta_logo` y `nombre_empresa` de las opciones.

    Si la GUI no pasó el nombre de la empresa, queda en blanco (el generador con BD ya lo
    rellena con el nombre real antes de llamar al constructor).
    """
    return escribir_encabezado_reporte(
        hoja, opciones.get("nombre_empresa") or "", titulo, subtitulos, opciones.get("ruta_logo"))


# ──────────────────────────────────────────────
# Celdas
# ──────────────────────────────────────────────
def valor_para_excel(valor):
    """Convierte nulos de pandas/numpy y fechas de pandas en tipos que openpyxl entiende."""
    if valor is None:
        return None
    if isinstance(valor, pd.Timestamp):
        return None if pd.isna(valor) else valor.to_pydatetime()
    if isinstance(valor, str):
        return valor
    if isinstance(valor, (datetime.date, datetime.datetime)):
        return valor
    try:
        if pd.isna(valor):
            return None
    except (TypeError, ValueError):
        pass
    return valor.item() if hasattr(valor, "item") else valor


def _contenido_de_celda(valor, fila: int):
    valor = valor_para_excel(valor)
    if isinstance(valor, str) and valor.startswith("="):
        return valor.replace("{fila}", str(fila))
    return valor


def _escribir_celda(hoja, fila: int, columna: int, valor, definicion: ColumnaDeTabla, color_fondo: str,
                    negrita: bool = False):
    celda = hoja.cell(row=fila, column=columna, value=_contenido_de_celda(valor, fila))
    estilizar_celda_de_datos(
        celda, color_fondo, negrita=negrita or definicion.en_negrita,
        formato_numero=FORMATOS_DE_NUMERO.get(definicion.formato) if definicion.formato else None,
        color_texto=definicion.color_texto, alineacion_horizontal=definicion.alineacion)
    return celda


# ──────────────────────────────────────────────
# Encabezado de la tabla, anchos y cierre de la hoja
# ──────────────────────────────────────────────
def escribir_encabezados_de_tabla(hoja, fila: int, columnas: list[ColumnaDeTabla], alto_fila: float = 32):
    for indice, columna in enumerate(columnas, start=1):
        estilizar_encabezado(hoja.cell(row=fila, column=indice, value=columna.titulo),
                             color_fondo=columna.color_encabezado, ajustar_texto=True)
    hoja.row_dimensions[fila].height = alto_fila


def aplicar_anchos_de_columnas(hoja, columnas: list[ColumnaDeTabla]):
    for indice, columna in enumerate(columnas, start=1):
        dimension = hoja.column_dimensions[get_column_letter(indice)]
        dimension.width = columna.ancho
        if columna.oculta:
            dimension.hidden = True


def terminar_hoja_de_tabla(hoja, ubicacion: UbicacionDeTabla, cantidad_columnas: int,
                           congelar_en: str | None = None, con_autofiltro: bool = True):
    """Autofiltro sobre encabezado + cuerpo (sin el total general), paneles congelados e impresión."""
    if con_autofiltro and ubicacion.ultima_fila_cuerpo >= ubicacion.primera_fila_datos:
        hoja.auto_filter.ref = (f"A{ubicacion.fila_encabezado}:"
                                f"{get_column_letter(cantidad_columnas)}{ubicacion.ultima_fila_cuerpo}")
    hoja.freeze_panes = congelar_en or f"A{ubicacion.primera_fila_datos}"
    configurar_impresion_horizontal(hoja, fila_titulos=ubicacion.fila_encabezado)


# ──────────────────────────────────────────────
# Cuerpo: filas, subtotales y total general
# ──────────────────────────────────────────────
def _escribir_fila_de_totales(hoja, fila: int, columnas: list[ColumnaDeTabla], rango_filas: tuple[int, int],
                              texto: str, indice_columna_texto: int, color_fondo: str):
    inicio, fin = rango_filas
    for indice, columna in enumerate(columnas):
        letra = get_column_letter(indice + 1)
        valor = None
        if indice == indice_columna_texto:
            valor = texto
        elif columna.formula_en_totales:
            valor = columna.formula_en_totales
        elif columna.suma_en_totales:
            valor = f"=SUBTOTAL(9,{letra}{inicio}:{letra}{fin})"
        celda = _escribir_celda(hoja, fila, indice + 1, valor, columna, color_fondo, negrita=True)
        if indice == indice_columna_texto:
            celda.number_format = "General"


def _escribir_fila_titulo_de_grupo(hoja, fila: int, columnas: list[ColumnaDeTabla], texto: str,
                                   indice_columna_texto: int):
    for indice, columna in enumerate(columnas):
        celda = hoja.cell(row=fila, column=indice + 1, value=texto if indice == indice_columna_texto else None)
        estilizar_celda_de_datos(celda, color_suave_del_azul(0.80), negrita=True)


def _texto_de_cantidad(cantidad: int, singular: str, plural: str) -> str:
    return f"{cantidad} {singular if cantidad == 1 else plural}"


def escribir_cuerpo_de_tabla(hoja, fila_encabezado: int, columnas: list[ColumnaDeTabla],
                             grupos: list[GrupoDeFilas], texto_total_general: str | None,
                             indice_columna_texto: int = 1, singular: str = "trabajador",
                             plural: str = "trabajadores") -> UbicacionDeTabla:
    """Escribe los grupos (con título y subtotal si lo piden) y, al final, el total general.

    El texto de subtotales y totales va en `indice_columna_texto` (por omisión la 2.ª columna,
    "Nombre") para no engordar un conteo SUBTOTAL(103) hecho sobre la primera columna.
    `texto_total_general=None` -> la tabla no lleva total general.
    """
    ubicacion = UbicacionDeTabla(fila_encabezado, fila_encabezado + 1, fila_encabezado)
    fila = fila_encabezado + 1
    for grupo in grupos:
        if grupo.titulo:
            _escribir_fila_titulo_de_grupo(hoja, fila, columnas, grupo.titulo, indice_columna_texto)
            fila += 1
        primera_del_grupo = fila
        # La banda se reinicia en cada grupo: la primera fila de cada grupo es blanca.
        for numero_en_grupo, valores in enumerate(grupo.filas, start=1):
            for indice, columna in enumerate(columnas):
                valor = valores[indice] if indice < len(valores) else None
                _escribir_celda(hoja, fila, indice + 1, valor, columna, color_de_banda(numero_en_grupo))
            ubicacion.filas_de_datos.append(fila)
            fila += 1
        if grupo.titulo:
            _escribir_fila_de_totales(
                hoja, fila, columnas, (primera_del_grupo, fila - 1),
                f"Subtotal {grupo.nombre} — {_texto_de_cantidad(len(grupo.filas), singular, plural)}",
                indice_columna_texto, FONDO_TOTAL)
            ubicacion.fila_subtotal_por_grupo[grupo.nombre] = fila
            fila += 1
    ubicacion.ultima_fila_cuerpo = fila - 1
    if texto_total_general is not None:
        _escribir_fila_de_totales(hoja, fila, columnas, (ubicacion.primera_fila_datos, fila - 1),
                                  texto_total_general, indice_columna_texto, color_suave_del_azul(0.60))
        ubicacion.fila_total_general = fila
    return ubicacion


def escribir_tabla_completa(hoja, fila_encabezado: int, columnas: list[ColumnaDeTabla],
                            grupos: list[GrupoDeFilas], texto_total_general: str | None,
                            congelar_en: str | None = None, indice_columna_texto: int = 1,
                            singular: str = "trabajador", plural: str = "trabajadores",
                            con_autofiltro: bool = True) -> UbicacionDeTabla:
    """Atajo: encabezado + cuerpo + anchos + autofiltro/freeze/impresión."""
    escribir_encabezados_de_tabla(hoja, fila_encabezado, columnas)
    ubicacion = escribir_cuerpo_de_tabla(hoja, fila_encabezado, columnas, grupos, texto_total_general,
                                         indice_columna_texto, singular, plural)
    aplicar_anchos_de_columnas(hoja, columnas)
    terminar_hoja_de_tabla(hoja, ubicacion, len(columnas), congelar_en, con_autofiltro)
    return ubicacion


# ──────────────────────────────────────────────
# Celdas de entrada (parámetros editables) y notas
# ──────────────────────────────────────────────
def escribir_parametro_editable(hoja, fila: int, columna_etiqueta: int, etiqueta: str, valor,
                                formato: str | None = None, editable: bool = True):
    """'Etiqueta: [valor]' con la celda del valor en amarillo (entrada) y devuelve su referencia absoluta.

    El amarillo avisa "aquí se puede cambiar"; las fórmulas del reporte apuntan a esta celda.
    Con `editable=False` la celda queda gris claro (es una fórmula que viene de otra hoja).
    """
    celda_etiqueta = hoja.cell(row=fila, column=columna_etiqueta, value=etiqueta)
    celda_etiqueta.font = Font(bold=True, name="Calibri", size=10)
    celda_etiqueta.alignment = Alignment(horizontal="right")
    celda_valor = hoja.cell(row=fila, column=columna_etiqueta + 1, value=valor_para_excel(valor))
    celda_valor.fill = relleno_solido(AMARILLO_ENTRADA if editable else "F2F2F2")
    celda_valor.font = Font(bold=True, name="Calibri", size=10)
    celda_valor.alignment = Alignment(horizontal="center")
    if formato:
        celda_valor.number_format = FORMATOS_DE_NUMERO.get(formato, formato)
    return f"${get_column_letter(celda_valor.column)}${fila}"


def escribir_nota(hoja, fila: int, columna: int, texto: str, color: str = "7F7F7F", negrita: bool = False):
    celda = hoja.cell(row=fila, column=columna, value=texto)
    celda.font = Font(name="Calibri", size=9, italic=not negrita, bold=negrita, color=color)
    return celda
