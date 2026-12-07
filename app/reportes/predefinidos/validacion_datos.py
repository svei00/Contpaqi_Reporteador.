"""Reporte: validación de RFC, CURP, NSS y entidad federativa antes de timbrar.

Una fila por problema encontrado en empleados activos. Las reglas de validación
son funciones puras (texto -> mensaje de problema o None) para probarlas sin BD.
"""

import datetime
import re

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter

from acceso_datos.conexion import DatosConexion, abrir_conexion
from acceso_datos.introspeccion import obtener_nombre_empresa
from exportacion.encabezado_reporte import acomodar_encabezados_del_libro, escribir_encabezado_reporte
from exportacion.estilos_excel import (
    AZUL_ENCABEZADO, FONDO_TOTAL, ajustar_ancho_automatico, borde_fino, color_de_banda,
    estilizar_celda_de_datos, estilizar_encabezado, relleno_solido)
from exportacion.formato_fechas import formatear_fecha_hora
from exportacion.formato_nss import limpiar_nss
from mapeo_esquema.mapeo_columnas import EsquemaNominas
from reportes.datasets.empleados import ENTIDAD_DEL_ISN, consultar_empleados, es_otra_entidad
from reportes.registro import ResultadoReporte

PATRON_RFC_PERSONA_FISICA = re.compile(r"^[A-ZÑ&]{4}\d{6}[A-Z0-9]{3}$")
PATRON_CURP = re.compile(r"^[A-Z]{4}\d{6}[HM][A-Z]{5}[A-Z0-9]\d$")

# Filas 1-4: encabezado común con logo; la fila 5 queda en blanco y la tabla empieza en la 6.
FILA_ENCABEZADO_TABLA = 6
PRIMERA_FILA_DE_DATOS = FILA_ENCABEZADO_TABLA + 1

COLUMNAS_VALIDACION = ["Código", "Nombre", "Departamento", "Campo", "Valor actual", "Problema"]


def _normalizar_rfc_o_curp(valor) -> str:
    """Quita guiones y espacios y pasa a mayúsculas (así lo escriben a mano)."""
    return re.sub(r"[\s\-]", "", str(valor or "")).upper()


def validar_rfc(valor) -> str | None:
    """None si está bien; si no, el problema ('Falta' o 'Formato inválido')."""
    rfc = _normalizar_rfc_o_curp(valor)
    if not rfc:
        return "Falta"
    return None if PATRON_RFC_PERSONA_FISICA.match(rfc) else "Formato inválido"


def validar_curp(valor) -> str | None:
    curp = _normalizar_rfc_o_curp(valor)
    if not curp:
        return "Falta"
    return None if PATRON_CURP.match(curp) else "Formato inválido"


def calcular_digito_verificador_nss(primeros_diez_digitos: str) -> int:
    """Algoritmo del IMSS: pesos 1,2,1,2... sobre los 10 primeros dígitos.

    Si un producto tiene dos cifras (>9) se suman sus cifras. El verificador es
    lo que falta para llegar a la siguiente decena.
    """
    suma = 0
    for posicion, caracter in enumerate(primeros_diez_digitos):
        producto = int(caracter) * (1 if posicion % 2 == 0 else 2)
        suma += producto if producto < 10 else producto - 9
    return (10 - suma % 10) % 10


def validar_nss(valor) -> str | None:
    nss = limpiar_nss(valor)
    if not nss:
        return "Falta"
    if len(nss) != 11:
        return "Debe tener 11 dígitos"
    if calcular_digito_verificador_nss(nss[:10]) != int(nss[10]):
        return "Dígito verificador incorrecto"
    return None


def validar_fechas_rfc_curp(rfc, curp) -> str | None:
    """Los 6 dígitos de fecha de RFC y CURP deben ser iguales (ambos salen de la fecha de nacimiento)."""
    rfc_limpio, curp_limpio = _normalizar_rfc_o_curp(rfc), _normalizar_rfc_o_curp(curp)
    if len(rfc_limpio) < 10 or len(curp_limpio) < 10:
        return None  # ya se reportó como falta/inválido; no duplicar el aviso
    if rfc_limpio[4:10] != curp_limpio[4:10]:
        return "Fecha de RFC y CURP no coinciden"
    return None


def validar_entidad(valor) -> str | None:
    """La entidad (ClaveEntFed) va en el CFDI y decide a qué estado se le paga el ISN."""
    if not es_otra_entidad(valor):
        return None
    return f"No es {ENTIDAD_DEL_ISN}; confirma dónde trabaja" if str(valor).strip() else "Falta"


def _problemas_de_un_empleado(empleado) -> list[tuple[str, str, str]]:
    """Lista de (campo, valor_actual, problema) para un empleado."""
    problemas = []
    for campo, valor, validador in (("RFC", empleado["RFC"], validar_rfc),
                                    ("CURP", empleado["CURP"], validar_curp),
                                    ("NSS", empleado["NSS"], validar_nss)):
        problema = validador(valor)
        if problema:
            problemas.append((campo, str(valor or ""), problema))
    problema_fechas = validar_fechas_rfc_curp(empleado["RFC"], empleado["CURP"])
    if problema_fechas:
        problemas.append(("RFC/CURP", f"{empleado['RFC']} / {empleado['CURP']}", problema_fechas))
    problema_entidad = validar_entidad(empleado.get("Entidad"))
    if problema_entidad:
        problemas.append(("Entidad", str(empleado.get("Entidad") or ""), problema_entidad))
    return problemas


def construir_observaciones(df_empleados: pd.DataFrame) -> pd.DataFrame:
    """DataFrame COLUMNAS_VALIDACION, una fila por problema."""
    filas = []
    for _, empleado in df_empleados.iterrows():
        for campo, valor_actual, problema in _problemas_de_un_empleado(empleado):
            filas.append([empleado["Codigo"], empleado["Nombre"], empleado["Departamento"],
                          campo, valor_actual, problema])
    return pd.DataFrame(filas, columns=COLUMNAS_VALIDACION)


def construir_libro_validacion(df_observaciones: pd.DataFrame, ruta_salida: str,
                               nombre_empresa: str = "", ruta_logo: str | None = None):
    """Escribe el libro (hoja 'Validación'). Devuelve cuántos empleados distintos tienen observaciones.

    nombre_empresa y ruta_logo son opcionales: sin logo (o con un logo dañado) el libro sale igual.
    """
    libro = Workbook()
    hoja = libro.active
    hoja.title = "Validación"

    escribir_encabezado_reporte(
        hoja, nombre_empresa, "Validación de datos (RFC / CURP / NSS / entidad)",
        ["Empleados activos con datos faltantes o por confirmar, antes de timbrar",
         f"Generado: {formatear_fecha_hora(datetime.datetime.now())}"], ruta_logo)

    for columna, titulo in enumerate(COLUMNAS_VALIDACION, start=1):
        estilizar_encabezado(hoja.cell(row=FILA_ENCABEZADO_TABLA, column=columna, value=titulo))
    hoja.row_dimensions[FILA_ENCABEZADO_TABLA].height = 24

    for fila, registro in enumerate(df_observaciones.itertuples(index=False), start=PRIMERA_FILA_DE_DATOS):
        color = color_de_banda(fila - FILA_ENCABEZADO_TABLA)
        for columna, valor in enumerate(registro, start=1):
            celda = hoja.cell(row=fila, column=columna, value=valor)
            estilizar_celda_de_datos(celda, color)

    ultima_fila = FILA_ENCABEZADO_TABLA + len(df_observaciones)
    hoja.freeze_panes = f"A{PRIMERA_FILA_DE_DATOS}"
    # El ancho se mide desde la tabla: el título de la empresa no debe ensanchar la primera columna.
    ajustar_ancho_automatico(hoja, fila_inicial=FILA_ENCABEZADO_TABLA)

    empleados_con_observaciones = df_observaciones["Código"].nunique() if not df_observaciones.empty else 0
    if not df_observaciones.empty:
        hoja.auto_filter.ref = (f"A{FILA_ENCABEZADO_TABLA}:"
                                f"{get_column_letter(len(COLUMNAS_VALIDACION))}{ultima_fila}")
    fila_total = ultima_fila + 2
    for columna, valor in ((2, "Empleados con observaciones:"), (3, empleados_con_observaciones)):
        celda = hoja.cell(row=fila_total, column=columna, value=valor)
        celda.font = Font(bold=True, name="Calibri", size=11,
                          color="0F1117" if columna == 2 else AZUL_ENCABEZADO)
        celda.fill = relleno_solido(FONDO_TOTAL)
        celda.border = borde_fino()
        celda.alignment = Alignment(horizontal="right" if columna == 2 else "center")

    acomodar_encabezados_del_libro(libro)  # con los anchos ya definitivos, el texto no queda bajo el logo

    libro.save(ruta_salida)
    return empleados_con_observaciones


def generar_validacion_datos(datos_conexion: DatosConexion, base_de_datos: str,
                             ruta_salida: str, opciones: dict) -> ResultadoReporte:
    """opciones: ids_departamento (lista, opcional), nombre_empresa y ruta_logo (opcionales; los llena la GUI)."""
    conexion = abrir_conexion(datos_conexion, base_de_datos)
    try:
        esquema = EsquemaNominas.descubrir(conexion)
        empleados = consultar_empleados(conexion, esquema, solo_activos=True,
                                        ids_departamento=opciones.get("ids_departamento"))
        empresa = opciones.get("nombre_empresa") or obtener_nombre_empresa(conexion, base_de_datos)
    finally:
        conexion.close()

    if empleados.empty:
        raise ValueError("La consulta no arrojó resultados. Verifica los filtros elegidos.")
    observaciones = construir_observaciones(empleados)
    con_observaciones = construir_libro_validacion(observaciones, ruta_salida, empresa, opciones.get("ruta_logo"))
    resumen = [f"Empleados revisados: {len(empleados)}",
               f"Empleados con observaciones: {con_observaciones}",
               f"Problemas encontrados: {len(observaciones)}"]
    return ResultadoReporte(filas_exportadas=len(observaciones), trabajadores=len(empleados),
                            resumen=resumen)
