"""Reporte "Trabajadores Activos / Todos" (antes export_data del monolito) + NSS con switch.

La consulta (datasets/empleados.py) está separada de la construcción del Excel
para poder probar el libro con un DataFrame inventado, sin base de datos.
"""

import datetime

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font

from acceso_datos.conexion import DatosConexion, abrir_conexion
from acceso_datos.introspeccion import obtener_nombre_empresa
from exportacion.encabezado_reporte import acomodar_encabezados_del_libro, escribir_encabezado_reporte
from exportacion.estilos_excel import (
    AZUL_ENCABEZADO, FILA_ALTERNA, FONDO_TOTAL, TEXTO_OSCURO, ajustar_ancho_automatico,
    borde_fino, estilizar_celda_de_datos, estilizar_encabezado, relleno_solido)
from exportacion.formato_fechas import formatear_fecha_hora
from exportacion.formato_nss import agregar_control_nss, escribir_nss_en_fila
from mapeo_esquema.mapeo_columnas import EsquemaNominas
from reportes.datasets.empleados import consultar_empleados
from reportes.registro import ResultadoReporte

# Orden de columnas del reporte (el nombre queda junto al código, como en la lista de raya).
ENCABEZADOS = ["Código", "Nombre", "NSS", "RFC", "CURP", "Salario Diario", "SDI", "Departamento"]
# Filas 1-4: encabezado común con logo (escribir_encabezado_reporte); la fila 5 queda en blanco y
# la tabla empieza en la 6, igual que en la lista de raya.
FILA_ENCABEZADO_TABLA = 6
PRIMERA_FILA_DE_DATOS = FILA_ENCABEZADO_TABLA + 1
COLUMNA_NSS_VISIBLE = 3
COLUMNA_NSS_CRUDO = len(ENCABEZADOS) + 1       # auxiliar oculta, justo después de la última
COLUMNA_ETIQUETA_CONTROL = len(ENCABEZADOS) + 3  # deja una columna libre entre la tabla y el switch


def _valores_de_fila(registro) -> dict[int, object]:
    """{columna: valor} de las columnas que no son NSS (el NSS va con fórmula aparte)."""
    return {1: registro.Codigo, 2: registro.Nombre, 4: registro.RFC, 5: registro.CURP,
            6: registro.SalarioDiario, 7: registro.SDI, 8: registro.Departamento}


def _escribir_encabezados(hoja):
    for columna, titulo in enumerate(ENCABEZADOS, start=1):
        estilizar_encabezado(hoja.cell(row=FILA_ENCABEZADO_TABLA, column=columna, value=titulo))
    hoja.row_dimensions[FILA_ENCABEZADO_TABLA].height = 24


def _escribir_filas(hoja, df_empleados: pd.DataFrame, control_nss: str):
    for fila, registro in enumerate(df_empleados.itertuples(index=False), start=PRIMERA_FILA_DE_DATOS):
        # Filas cebra: igual que el monolito (par = azul claro).
        color = FILA_ALTERNA if (fila - PRIMERA_FILA_DE_DATOS) % 2 == 0 else "FFFFFF"
        for columna, valor in _valores_de_fila(registro).items():
            celda = hoja.cell(row=fila, column=columna, value=None if pd.isna(valor) else valor)
            estilizar_celda_de_datos(celda, color)
        escribir_nss_en_fila(hoja, fila, COLUMNA_NSS_VISIBLE, COLUMNA_NSS_CRUDO, control_nss, registro.NSS)
        estilizar_celda_de_datos(hoja.cell(row=fila, column=COLUMNA_NSS_VISIBLE), color)


def _escribir_fila_total(hoja, ultima_fila_datos: int):
    """'Total Empleados' en B y C, dejando la A libre (corrección del monolito)."""
    fila_total = ultima_fila_datos + 2
    # SUBTOTAL(103, ...) cuenta solo las filas visibles al filtrar.
    formula_total = f"=SUBTOTAL(103, A{PRIMERA_FILA_DE_DATOS}:A{ultima_fila_datos})"
    for columna, (valor, alineacion, color) in enumerate(
            [("Total Empleados:", "right", TEXTO_OSCURO), (formula_total, "center", AZUL_ENCABEZADO)], start=2):
        celda = hoja.cell(row=fila_total, column=columna, value=valor)
        celda.font = Font(bold=True, color=color, name="Calibri", size=11)
        celda.fill = relleno_solido(FONDO_TOTAL)
        celda.alignment = Alignment(horizontal=alineacion)
        celda.border = borde_fino()


def _titulo_del_reporte(opciones: dict) -> str:
    return "Trabajadores activos" if opciones.get("solo_activos", True) else "Todos los trabajadores"


def construir_libro_trabajadores(df_empleados: pd.DataFrame, ruta_salida: str, opciones: dict | None = None):
    """Escribe el libro de trabajadores.

    opciones: nss_con_guiones (bool, default True), solo_activos (solo para el título),
    nombre_empresa y ruta_logo (opcionales; sin logo o con logo dañado el libro sale igual).
    """
    opciones = opciones or {}
    libro = Workbook()
    hoja = libro.active
    hoja.title = "Empleados"

    escribir_encabezado_reporte(
        hoja, opciones.get("nombre_empresa") or "", _titulo_del_reporte(opciones),
        [f"Generado: {formatear_fecha_hora(datetime.datetime.now())}"], opciones.get("ruta_logo"))
    _escribir_encabezados(hoja)
    control_nss = agregar_control_nss(hoja, fila=1, columna_etiqueta=COLUMNA_ETIQUETA_CONTROL,
                                      con_guiones=opciones.get("nss_con_guiones", True))
    _escribir_filas(hoja, df_empleados, control_nss)
    ultima_fila = FILA_ENCABEZADO_TABLA + len(df_empleados)

    # El ancho se mide desde la fila de la tabla: el título de la empresa (texto largo en A1) no debe ensanchar "Código".
    ajustar_ancho_automatico(hoja, fila_inicial=FILA_ENCABEZADO_TABLA)
    hoja.column_dimensions["C"].width = 18  # el NSS visible es fórmula: no se mide solo
    hoja.column_dimensions[hoja.cell(row=FILA_ENCABEZADO_TABLA, column=COLUMNA_NSS_CRUDO).column_letter].hidden = True

    # Autofiltro desde el encabezado de la tabla hasta la última fila (sin la auxiliar ni el switch).
    ultima_letra = hoja.cell(row=FILA_ENCABEZADO_TABLA, column=len(ENCABEZADOS)).column_letter
    hoja.auto_filter.ref = f"A{FILA_ENCABEZADO_TABLA}:{ultima_letra}{ultima_fila}"
    _escribir_fila_total(hoja, ultima_fila)
    hoja.freeze_panes = f"A{PRIMERA_FILA_DE_DATOS}"
    acomodar_encabezados_del_libro(libro)  # con los anchos ya definitivos, el texto no queda bajo el logo
    libro.save(ruta_salida)


def generar_trabajadores(datos_conexion: DatosConexion, base_de_datos: str,
                         ruta_salida: str, opciones: dict) -> ResultadoReporte:
    """opciones: solo_activos (bool, default True), ids_departamento (lista), nss_con_guiones (bool),
    nombre_empresa y ruta_logo (opcionales; los llena la GUI)."""
    conexion = abrir_conexion(datos_conexion, base_de_datos)
    try:
        esquema = EsquemaNominas.descubrir(conexion)
        empleados = consultar_empleados(conexion, esquema,
                                        solo_activos=opciones.get("solo_activos", True),
                                        ids_departamento=opciones.get("ids_departamento"))
        # La GUI ya conoce el nombre de la empresa; si no lo mandó, se busca en la BD (nunca lanza).
        empresa = opciones.get("nombre_empresa") or obtener_nombre_empresa(conexion, base_de_datos)
    finally:
        conexion.close()

    if empleados.empty:
        raise ValueError("La consulta no arrojó resultados. Verifica los filtros elegidos.")
    construir_libro_trabajadores(empleados, ruta_salida, {**opciones, "nombre_empresa": empresa})
    return ResultadoReporte(filas_exportadas=len(empleados), trabajadores=len(empleados),
                            resumen=[f"Empleados exportados: {len(empleados)}"])
