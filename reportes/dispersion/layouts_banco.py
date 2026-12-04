"""Layouts (archivos de dispersión) por banco.

Hoy solo existe el layout "generico": un CSV UTF-8 con BOM que sirve para subir a la
banca electrónica que acepte CSV o para cargarlo en Excel. Los layouts fijos de cada
banco (TXT de ancho fijo, con sus encabezados y totales de control) son una COSTURA:
cuando se tenga el formato oficial de un banco se escribe una función
`construir_layout_<banco>(filas) -> ArchivoDeLayout` y se agrega UNA línea a
LAYOUTS_DE_BANCO. Nada más del reporte cambia.
"""

import csv
import io
import os
from dataclasses import dataclass
from typing import Callable

ENCABEZADOS_CSV_GENERICO = ["Codigo", "Nombre", "RFC", "Banco", "Cuenta", "CLABE", "Importe", "Concepto"]


@dataclass(frozen=True)
class FilaDeDispersion:
    codigo: str
    nombre: str
    rfc: str
    banco: str
    cuenta: str
    clabe: str
    importe: float
    concepto: str


@dataclass(frozen=True)
class ArchivoDeLayout:
    extension: str        # sin punto: "csv", "txt"
    codificacion: str     # "utf-8-sig" = UTF-8 con BOM (Excel lo abre con acentos bien)
    contenido: str


def construir_layout_generico(filas: list[FilaDeDispersion]) -> ArchivoDeLayout:
    """CSV con coma, comillas cuando hacen falta, importe con punto y 2 decimales.

    Nota para quien lo abra en Excel: Excel quita los ceros iniciales de la CLABE (muchos
    bancos empiezan en 0) al abrir un CSV con doble clic. El archivo en sí SÍ los conserva;
    para revisarlo en Excel conviene importarlo con la columna CLABE como texto.
    """
    salida = io.StringIO()
    escritor = csv.writer(salida, lineterminator="\r\n")
    escritor.writerow(ENCABEZADOS_CSV_GENERICO)
    for fila in filas:
        escritor.writerow([fila.codigo, fila.nombre, fila.rfc, fila.banco, fila.cuenta, fila.clabe,
                           f"{fila.importe:.2f}", fila.concepto])
    return ArchivoDeLayout("csv", "utf-8-sig", salida.getvalue())


# Registro de bancos: nombre interno -> función que arma el archivo.
LAYOUTS_DE_BANCO: dict[str, Callable[[list[FilaDeDispersion]], ArchivoDeLayout]] = {
    "generico": construir_layout_generico,
}


def listar_bancos_disponibles() -> list[str]:
    return sorted(LAYOUTS_DE_BANCO)


def construir_layout_banco(banco: str, filas: list[FilaDeDispersion]) -> ArchivoDeLayout:
    """Arma el archivo de dispersión del banco pedido; error claro si ese layout aún no existe."""
    clave = (banco or "generico").strip().lower()
    if clave not in LAYOUTS_DE_BANCO:
        raise ValueError(f"Todavía no hay layout para el banco '{banco}'. Disponibles: "
                         f"{', '.join(listar_bancos_disponibles())}. Para agregarlo se necesita el "
                         f"formato oficial del banco.")
    return LAYOUTS_DE_BANCO[clave](filas)


def guardar_layout(ruta_sin_extension: str, archivo: ArchivoDeLayout) -> str:
    """Escribe el archivo junto al .xlsx (mismo nombre, otra extensión) y devuelve su ruta."""
    ruta = f"{ruta_sin_extension}.{archivo.extension}"
    with open(ruta, "w", encoding=archivo.codificacion, newline="") as destino:
        destino.write(archivo.contenido)
    return ruta


def ruta_sin_extension(ruta_xlsx: str) -> str:
    return os.path.splitext(ruta_xlsx)[0]
