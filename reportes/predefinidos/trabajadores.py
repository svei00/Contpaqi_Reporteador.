"""Reporte "Trabajadores Activos / Todos" (antes export_data del monolito) + NSS con switch.

La consulta (datasets/empleados.py) está separada de la construcción del Excel
para poder probar el libro con un DataFrame inventado, sin base de datos.
"""

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font

from acceso_datos.conexion import DatosConexion, abrir_conexion
from exportacion.estilos_excel import (
    AZUL_ENCABEZADO, FILA_ALTERNA, FONDO_TOTAL, TEXTO_OSCURO, ajustar_ancho_automatico,
    borde_fino, estilizar_celda_de_datos, estilizar_encabezado, relleno_solido)
from exportacion.formato_nss import agregar_control_nss, escribir_nss_en_fila
from mapeo_esquema.mapeo_columnas import EsquemaNominas
from reportes.datasets.empleados import consultar_empleados
from reportes.registro import ResultadoReporte

# Orden de columnas del reporte (el nombre queda junto al código, como en la lista de raya).
ENCABEZADOS = ["Código", "Nombre", "NSS", "RFC", "CURP", "Salario Diario", "SDI", "Departamento"]
COLUMNA_NSS_VISIBLE = 3
COLUMNA_NSS_CRUDO = len(ENCABEZADOS) + 1       # auxiliar oculta, justo después de la última
COLUMNA_ETIQUETA_CONTROL = len(ENCABEZADOS) + 3  # deja una columna libre entre la tabla y el switch


def _valores_de_fila(registro) -> dict[int, object]:
    """{columna: valor} de las columnas que no son NSS (el NSS va con fórmula aparte)."""
    return {1: registro.Codigo, 2: registro.Nombre, 4: registro.RFC, 5: registro.CURP,
            6: registro.SalarioDiario, 7: registro.SDI, 8: registro.Departamento}


def _escribir_encabezados(hoja):
    for columna, titulo in enumerate(ENCABEZADOS, start=1):
        estilizar_encabezado(hoja.cell(row=1, column=columna, value=titulo))
    hoja.row_dimensions[1].height = 24


def _escribir_filas(hoja, df_empleados: pd.DataFrame, control_nss: str):
    for fila, registro in enumerate(df_empleados.itertuples(index=False), start=2):
        # Filas cebra: igual que el monolito (par = azul claro).
        color = FILA_ALTERNA if fila % 2 == 0 else "FFFFFF"
        for columna, valor in _valores_de_fila(registro).items():
            celda = hoja.cell(row=fila, column=columna, value=None if pd.isna(valor) else valor)
            estilizar_celda_de_datos(celda, color)
        escribir_nss_en_fila(hoja, fila, COLUMNA_NSS_VISIBLE, COLUMNA_NSS_CRUDO, control_nss, registro.NSS)
        estilizar_celda_de_datos(hoja.cell(row=fila, column=COLUMNA_NSS_VISIBLE), color)


def _escribir_fila_total(hoja, ultima_fila_datos: int):
    """'Total Empleados' en B y C, dejando la A libre (corrección del monolito)."""
    fila_total = ultima_fila_datos + 2
    # SUBTOTAL(103, ...) cuenta solo las filas visibles al filtrar.
    formula_total = f"=SUBTOTAL(103, A2:A{ultima_fila_datos})"
    for columna, (valor, alineacion, color) in enumerate(
            [("Total Empleados:", "right", TEXTO_OSCURO), (formula_total, "center", AZUL_ENCABEZADO)], start=2):
        celda = hoja.cell(row=fila_total, column=columna, value=valor)
        celda.font = Font(bold=True, color=color, name="Calibri", size=11)
        celda.fill = relleno_solido(FONDO_TOTAL)
        celda.alignment = Alignment(horizontal=alineacion)
        celda.border = borde_fino()


def construir_libro_trabajadores(df_empleados: pd.DataFrame, ruta_salida: str, opciones: dict | None = None):
    """Escribe el libro de trabajadores. opciones: nss_con_guiones (bool, default True)."""
    opciones = opciones or {}
    libro = Workbook()
    hoja = libro.active
    hoja.title = "Empleados"

    _escribir_encabezados(hoja)
    control_nss = agregar_control_nss(hoja, fila=1, columna_etiqueta=COLUMNA_ETIQUETA_CONTROL,
                                      con_guiones=opciones.get("nss_con_guiones", True))
    _escribir_filas(hoja, df_empleados, control_nss)
    ultima_fila = hoja.max_row if len(df_empleados) else 1

    ajustar_ancho_automatico(hoja)
    hoja.column_dimensions["C"].width = 18  # el NSS visible es fórmula: no se mide solo
    hoja.column_dimensions[hoja.cell(row=1, column=COLUMNA_NSS_CRUDO).column_letter].hidden = True

    # Autofiltro desde A1 hasta la última columna/fila de la tabla (sin la auxiliar ni el switch).
    hoja.auto_filter.ref = f"A1:{hoja.cell(row=1, column=len(ENCABEZADOS)).column_letter}{ultima_fila}"
    _escribir_fila_total(hoja, ultima_fila)
    hoja.freeze_panes = "A2"
    libro.save(ruta_salida)


def generar_trabajadores(datos_conexion: DatosConexion, base_de_datos: str,
                         ruta_salida: str, opciones: dict) -> ResultadoReporte:
    """opciones: solo_activos (bool, default True), ids_departamento (lista), nss_con_guiones (bool)."""
    conexion = abrir_conexion(datos_conexion, base_de_datos)
    try:
        esquema = EsquemaNominas.descubrir(conexion)
        empleados = consultar_empleados(conexion, esquema,
                                        solo_activos=opciones.get("solo_activos", True),
                                        ids_departamento=opciones.get("ids_departamento"))
    finally:
        conexion.close()

    if empleados.empty:
        raise ValueError("La consulta no arrojó resultados. Verifica los filtros elegidos.")
    construir_libro_trabajadores(empleados, ruta_salida, opciones)
    return ResultadoReporte(filas_exportadas=len(empleados), trabajadores=len(empleados),
                            resumen=[f"Empleados exportados: {len(empleados)}"])
