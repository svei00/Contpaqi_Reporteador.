"""Balanza de comprobación (CONTPAQi Contabilidad), igual a la que exporta CONTPAQi.

La usan la ventana (pestaña Contabilidad) y el comando `app/consola.py`.
"""

import os
import warnings

from openpyxl import load_workbook

from acceso_datos.conexion import DatosConexion, abrir_conexion
from acceso_datos.introspeccion import (TIPO_CONTABILIDAD, clasificar_tipo_sistema, leer_nombres_de_tablas,
                                        obtener_nombre_empresa_contable)
from exportacion import balanza_excel
from reportes.datasets import saldos_contables
from reportes.datasets.balanza import (armar_renglones, calcular_sumas_iguales, describir_polizas_sin_afectar,
                                       revisar_cuadre)
from reportes.datasets.comparar_balanza import comparar_balanzas, leer_balanza_de_excel
from reportes.registro import ResultadoReporte

DIFERENCIAS_QUE_SE_MUESTRAN = 15
TEXTO_DE_COINCIDENCIA = "Coincide al centavo con el Excel de CONTPAQi"


def nombre_de_archivo_de_balanza(ejercicio: int, periodo: int) -> str:
    """El mismo nombre que usa CONTPAQi: 'Balanza de Comprobacion 10-2026.xlsx'."""
    return f"Balanza de Comprobacion {periodo:02d}-{ejercicio}.xlsx"


def la_genero_este_programa(ruta: str) -> bool:
    try:
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            libro = load_workbook(ruta, read_only=True)
        try:
            return balanza_excel.NOMBRE_HOJA_PRESENTACION in libro.sheetnames
        finally:
            libro.close()
    except Exception:
        return False


def pisaria_un_archivo_ajeno(ruta: str) -> bool:
    """True si ya hay ahí un archivo que no generamos: casi siempre la exportación de CONTPAQi."""
    return os.path.exists(ruta) and not la_genero_este_programa(ruta)


MENSAJE_MISMO_ARCHIVO = ("El Excel para comparar es el mismo donde se va a guardar la balanza: se perdería el de "
                         "CONTPAQi. Guarda con otro nombre o en otra carpeta.")


def son_el_mismo_archivo(una_ruta: str, otra_ruta: str) -> bool:
    """True aunque estén escritas distinto (diagonales, mayúsculas, ruta relativa)."""
    if os.path.exists(una_ruta) and os.path.exists(otra_ruta):
        return os.path.samefile(una_ruta, otra_ruta)
    return os.path.normcase(os.path.abspath(una_ruta)) == os.path.normcase(os.path.abspath(otra_ruta))


def _leer_referencia(ruta_comparar: str | None, ruta_salida: str):
    """La referencia nunca puede ser el archivo de salida, ni con permiso de reemplazar."""
    if not ruta_comparar:
        return None
    if not os.path.isfile(ruta_comparar):
        raise ValueError(f"No encuentro el Excel para comparar: {ruta_comparar}")
    if son_el_mismo_archivo(ruta_comparar, ruta_salida):
        raise ValueError(MENSAJE_MISMO_ARCHIVO)
    if la_genero_este_programa(ruta_comparar):
        raise ValueError("El Excel para comparar lo generó este programa; elige el que exportó CONTPAQi.")
    return leer_balanza_de_excel(ruta_comparar)


def construir_libro_balanza(renglones, periodo_contable, totales_de_movimientos, ruta_salida: str,
                            opciones: dict, polizas_sin_afectar: list | None = None) -> ResultadoReporte:
    """Escribe el Excel a partir de datos ya leídos (se puede probar sin base de datos)."""
    if not renglones:
        raise ValueError("Ese periodo no tiene cuentas con saldo ni movimientos.")
    referencia = _leer_referencia(opciones.get("ruta_comparar"), ruta_salida)
    if pisaria_un_archivo_ajeno(ruta_salida) and not opciones.get("reemplazar"):
        raise ValueError(f"Ya existe {ruta_salida} y no lo generó este programa (parece la exportación de "
                         "CONTPAQi). Guarda con otro nombre o carpeta, o confirma que se reemplace.")
    pendientes = describir_polizas_sin_afectar(polizas_sin_afectar or [])
    balanza_excel.guardar_libro_balanza(ruta_salida, renglones, periodo_contable.fecha_corte,
                                        {**opciones, "nota_de_la_balanza": pendientes[0] if pendientes else None})

    sumas = calcular_sumas_iguales(renglones)
    resumen = [
        f"{balanza_excel.titulo_de_la_balanza(periodo_contable.fecha_corte)}: {len(renglones)} cuentas",
        f"Saldos iniciales {sumas['inicial_deudor']:,.2f} · Cargos {sumas['cargos']:,.2f} · "
        f"Abonos {sumas['abonos']:,.2f} · Saldos actuales {sumas['actual_deudor']:,.2f}",
    ]
    advertencias = revisar_cuadre(renglones, totales_de_movimientos)
    if referencia is not None:
        diferencias = comparar_balanzas(
            renglones, balanza_excel.fecha_como_contpaqi(periodo_contable.fecha_corte), referencia)
        if diferencias:
            advertencias.append(f"NO coincide con el Excel de CONTPAQi: {len(diferencias)} diferencia(s).")
            advertencias += diferencias[:DIFERENCIAS_QUE_SE_MUESTRAN]
        else:
            resumen.append(f"{TEXTO_DE_COINCIDENCIA}: {opciones['ruta_comparar']}")
    return ResultadoReporte(filas_exportadas=len(renglones), trabajadores=0, resumen=resumen,
                            advertencias=advertencias, pendientes=pendientes)


def generar_balanza_comprobacion(datos_conexion: DatosConexion, base_de_datos: str, ruta_salida: str,
                                 opciones: dict) -> ResultadoReporte:
    """opciones: ejercicio, periodo (1-12), ruta_comparar y reemplazar (opcionales), ruta_logo, nombre_empresa."""
    ejercicio, periodo = int(opciones["ejercicio"]), int(opciones["periodo"])
    if periodo not in saldos_contables.PERIODOS_DE_LA_BALANZA:
        raise ValueError("El periodo de la balanza va de 1 a 12.")
    conexion = abrir_conexion(datos_conexion, base_de_datos)
    try:
        if clasificar_tipo_sistema(leer_nombres_de_tablas(conexion)) != TIPO_CONTABILIDAD:
            raise ValueError(f"{base_de_datos} no es una base de CONTPAQi Contabilidad.")
        opciones = {**opciones, "nombre_empresa": (opciones.get("nombre_empresa")
                                                   or obtener_nombre_empresa_contable(conexion, base_de_datos))}
        periodo_contable = saldos_contables.leer_periodo_contable(conexion, ejercicio, periodo)
        renglones = armar_renglones(saldos_contables.leer_cuentas(conexion),
                                    saldos_contables.leer_jerarquia(conexion),
                                    saldos_contables.leer_saldos_del_periodo(conexion, ejercicio, periodo))
        totales = saldos_contables.leer_totales_de_movimientos(conexion, ejercicio, periodo)
        sin_afectar = saldos_contables.leer_polizas_sin_afectar(conexion, ejercicio, periodo)
    finally:
        conexion.close()
    return construir_libro_balanza(renglones, periodo_contable, totales, ruta_salida, opciones, sin_afectar)
