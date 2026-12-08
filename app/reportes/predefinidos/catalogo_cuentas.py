"""Catálogo de cuentas: un Excel para leerlo y el `cuentas.txt` que lee el importador de XML.

La usan la ventana (pestaña Contabilidad) y el comando `app/consola.py`.
"""

import datetime
import os
import shutil

from openpyxl import Workbook

from acceso_datos.conexion import DatosConexion, abrir_conexion
from acceso_datos.introspeccion import (TIPO_CONTABILIDAD, clasificar_tipo_sistema, leer_nombres_de_tablas,
                                        obtener_nombre_empresa_contable)
from exportacion import catalogo_txt, tabla_reporte
from exportacion.encabezado_reporte import acomodar_encabezados_del_libro
from exportacion.formato_fechas import formatear_fecha_hora
from reportes.datasets import catalogo_cuentas as datos_del_catalogo
from reportes.datasets.auxiliar import MONEDA_NACIONAL
from reportes.datasets.balanza import TIPOS_DE_CUENTA_DEUDORA, formatear_cuenta, ordenar_por_jerarquia
from reportes.registro import ResultadoReporte

NOMBRE_DEL_TXT = "cuentas.txt"
NOMBRE_DEL_ANTERIOR = "cuentas (anterior).txt"
CUENTAS_QUE_SE_NOMBRAN = 5
TEXTO_DE_MAYOR = {1: "Sí", 2: "No", 3: "Título"}

_COLUMNA = tabla_reporte.ColumnaDeTabla
COLUMNAS = [
    _COLUMNA("Cuenta", 14, "texto"), _COLUMNA("Nombre", 58), _COLUMNA("Cuenta padre", 14, "texto"),
    _COLUMNA("Nivel", 8, "entero", "center"), _COLUMNA("Naturaleza", 12), _COLUMNA("Tipo", 7, alineacion="center"),
    _COLUMNA("De mayor", 10, alineacion="center"), _COLUMNA("Afectable", 11, alineacion="center"),
    _COLUMNA("Moneda", 11), _COLUMNA("Agrupador SAT", 14, "texto"), _COLUMNA("Rubro NIF", 12, "texto"),
    _COLUMNA("Estado", 9, alineacion="center"),
]


def nombre_de_archivo_del_catalogo(fecha: datetime.date | None = None) -> str:
    return f"Catalogo de cuentas al {fecha or datetime.date.today():%d-%m-%Y}.xlsx"


def _fila_de_excel(cuenta) -> list:
    padre = "" if set(cuenta.codigo_padre) <= {"0"} else formatear_cuenta(cuenta.codigo_padre)
    return [formatear_cuenta(cuenta.codigo), "    " * (cuenta.nivel - 1) + cuenta.nombre, padre, cuenta.nivel,
            "Deudora" if cuenta.tipo in TIPOS_DE_CUENTA_DEUDORA else "Acreedora", cuenta.tipo,
            TEXTO_DE_MAYOR.get(cuenta.cuenta_de_mayor, ""), "Sí" if cuenta.afectable else "No",
            "Nacional" if cuenta.moneda == MONEDA_NACIONAL else "Extranjera",
            cuenta.agrupador_sat, cuenta.rubro_nif, "Baja" if cuenta.es_baja else "Alta"]


def en_orden_de_lectura(catalogo: list) -> list:
    """Para el Excel: de la 100 en adelante, cada cuenta seguida de sus hijas (el TXT va en otro orden)."""
    por_codigo = {cuenta.codigo: cuenta for cuenta in catalogo}
    relaciones = [(c.codigo_padre, c.codigo) for c in catalogo if c.codigo_padre in por_codigo]
    codigos = {codigo: codigo for codigo in por_codigo}
    return [por_codigo[codigo] for codigo, _ in ordenar_por_jerarquia(codigos, relaciones)]


def _guardar_excel(catalogo: list, ruta: str, opciones: dict):
    libro = Workbook()
    hoja = libro.active
    hoja.title = "Catálogo"
    fila = tabla_reporte.escribir_encabezado_del_reporte(
        hoja, opciones, "Catálogo de cuentas", [f"Generado: {formatear_fecha_hora(datetime.datetime.now())}"])
    tabla_reporte.escribir_tabla_completa(
        hoja, fila, COLUMNAS, [tabla_reporte.GrupoDeFilas([_fila_de_excel(c) for c in en_orden_de_lectura(catalogo)])],
        texto_total_general=None, singular="cuenta", plural="cuentas")
    acomodar_encabezados_del_libro(libro)
    libro.save(ruta)


def describir_cambios(antes: bytes, ahora: bytes) -> str:
    """'2 nuevas (102-01-002, ...), 1 cambiada (...)' comparando dos cuentas.txt."""
    viejas, nuevas = catalogo_txt.cuentas_de_un_txt(antes), catalogo_txt.cuentas_de_un_txt(ahora)
    grupos = (("nueva(s)", [c for c in nuevas if c not in viejas]),
              ("quitada(s)", [c for c in viejas if c not in nuevas]),
              ("cambiada(s)", [c for c in nuevas if c in viejas and nuevas[c] != viejas[c]]))
    partes = []
    for texto, cuentas in grupos:
        if cuentas:
            nombradas = ", ".join(formatear_cuenta(c) for c in cuentas[:CUENTAS_QUE_SE_NOMBRAN])
            resto = ", ..." if len(cuentas) > CUENTAS_QUE_SE_NOMBRAN else ""
            partes.append(f"{len(cuentas)} {texto} ({nombradas}{resto})")
    return ", ".join(partes) or "las mismas cuentas, con otro acomodo"


def guardar_txt_conservando_el_anterior(carpeta: str, contenido: bytes) -> tuple[str, str]:
    """Escribe cuentas.txt; si ya había uno distinto, primero lo copia aparte. Devuelve (ruta, qué pasó)."""
    ruta = os.path.join(carpeta, NOMBRE_DEL_TXT)
    antes = None
    if os.path.exists(ruta):
        with open(ruta, "rb") as archivo:
            antes = archivo.read()
    if antes == contenido:
        return ruta, f"{NOMBRE_DEL_TXT} ya estaba al día: no cambió."
    if antes is not None:
        shutil.copy2(ruta, os.path.join(carpeta, NOMBRE_DEL_ANTERIOR))
    with open(ruta, "wb") as archivo:
        archivo.write(contenido)
    if antes is None:
        return ruta, f"Se creó {NOMBRE_DEL_TXT}."
    return ruta, (f"{NOMBRE_DEL_TXT} actualizado: {describir_cambios(antes, contenido)}. "
                  f"El que estaba quedó como {NOMBRE_DEL_ANTERIOR}.")


def construir_catalogo(catalogo: list, cuenta_de_flujo: str, ruta_salida: str, opciones: dict) -> ResultadoReporte:
    """Escribe los dos archivos a partir de datos ya leídos (se puede probar sin base de datos)."""
    if not catalogo:
        raise ValueError("La empresa no tiene cuentas en su catálogo.")
    _guardar_excel(catalogo, ruta_salida, opciones)
    ruta_txt, que_paso = guardar_txt_conservando_el_anterior(
        os.path.dirname(os.path.abspath(ruta_salida)), catalogo_txt.texto_del_catalogo(catalogo, cuenta_de_flujo))
    return ResultadoReporte(
        filas_exportadas=len(catalogo), trabajadores=0,
        resumen=[f"Catálogo de cuentas: {len(catalogo)} cuentas", que_paso],
        advertencias=datos_del_catalogo.describir_lo_no_comparado(catalogo),
        archivos_adicionales=[ruta_txt])


def generar_catalogo_cuentas(datos_conexion: DatosConexion, base_de_datos: str, ruta_salida: str,
                             opciones: dict) -> ResultadoReporte:
    """opciones: ruta_logo, nombre_empresa. El cuentas.txt queda en la misma carpeta que el Excel."""
    conexion = abrir_conexion(datos_conexion, base_de_datos)
    try:
        if clasificar_tipo_sistema(leer_nombres_de_tablas(conexion)) != TIPO_CONTABILIDAD:
            raise ValueError(f"{base_de_datos} no es una base de CONTPAQi Contabilidad.")
        opciones = {**opciones, "nombre_empresa": (opciones.get("nombre_empresa")
                                                   or obtener_nombre_empresa_contable(conexion, base_de_datos))}
        catalogo = datos_del_catalogo.leer_catalogo(conexion)
        cuenta_de_flujo = datos_del_catalogo.leer_cuenta_de_flujo(conexion)
    finally:
        conexion.close()
    return construir_catalogo(catalogo, cuenta_de_flujo, ruta_salida, opciones)
