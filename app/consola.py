"""Reportes sin ventana, para que otro programa (p. ej. el importador de XML) los pida.

    python app\\consola.py balanza --ejercicio 2026 --periodo 10 --salida "D:\\carpeta"
    python app\\consola.py auxiliar --del 01/10/2026 --al 31/10/2026 --salida "D:\\carpeta"
    (sin --cuenta-inicial ni --cuenta-final salen todos los bancos)
    python app\\consola.py polizas --ejercicio 2026 --periodo 11 --salida "D:\\carpeta"
    python app\\consola.py catalogo --salida "D:\\carpeta"
    (deja ahí el Excel y el cuentas.txt)
    python app\\consola.py cierre --periodo 11
    (usa la carpeta del cliente y la empresa de Nóminas recordadas; ver --salida y --nomina)

Usa el servidor y el usuario del último acceso en la ventana, y la contraseña guardada en el
Administrador de credenciales de Windows. Se puede correr desde cualquier carpeta.

Códigos de salida: 0 bien · 1 error · 2 argumentos mal escritos · 3 se generó pero NO coincide
con el Excel de --comparar o no cuadra con los saldos de CONTPAQi (en el cierre: algo hay que revisar).
"""

import argparse
import datetime
import os
import sys

from acceso_datos.conexion import MODO_AUTH_SQL, DatosConexion
from config import credenciales, logos, perfiles
from reportes.datasets.fechas_laborales import convertir_a_fecha
from reportes.predefinidos.auxiliar_cuentas import generar_auxiliar_cuentas, nombre_de_archivo_de_auxiliar
from reportes.predefinidos.balanza_comprobacion import generar_balanza_comprobacion, nombre_de_archivo_de_balanza
from reportes.predefinidos.catalogo_cuentas import generar_catalogo_cuentas, nombre_de_archivo_del_catalogo
from reportes.predefinidos.polizas_del_periodo import generar_polizas_del_periodo, nombre_de_archivo_de_polizas
from reportes.predefinidos.para_el_papel import generar_para_el_papel, nombre_de_archivo_para_el_papel
from reportes.predefinidos.paquete_de_cierre import (generar_paquete_de_cierre, nombre_de_archivo_del_paquete,
                                                     nombre_de_carpeta_del_mes)

SALIDA_BIEN, SALIDA_ERROR, SALIDA_CON_AVISOS = 0, 1, 3


def leer_argumentos(argumentos=None) -> argparse.Namespace:
    lector = argparse.ArgumentParser(prog="consola.py", description="Reportes de CONTPAQi sin ventana.")
    reportes = lector.add_subparsers(dest="reporte", required=True)
    balanza = reportes.add_parser("balanza", help="Balanza de comprobación de Contabilidad")
    balanza.add_argument("--ejercicio", type=int, required=True)
    balanza.add_argument("--periodo", type=int, required=True, choices=range(1, 13), metavar="1-12")
    balanza.add_argument("--comparar", help="Excel de la balanza exportada de CONTPAQi")
    auxiliar = reportes.add_parser("auxiliar", help="Auxiliar de cuentas con conciliación bancaria")
    auxiliar.add_argument("--del", dest="fecha_desde", required=True, type=convertir_a_fecha, help="DD/MM/AAAA")
    auxiliar.add_argument("--al", dest="fecha_hasta", required=True, type=convertir_a_fecha, help="DD/MM/AAAA")
    auxiliar.add_argument("--cuenta-inicial", default="", help="Por omisión, todos los bancos")
    auxiliar.add_argument("--cuenta-final", default="")
    auxiliar.add_argument("--sin-conciliacion", action="store_true", help="Solo la hoja del auxiliar")
    polizas = reportes.add_parser("polizas", help="Pólizas del periodo con sus movimientos y avisos")
    polizas.add_argument("--ejercicio", type=int, required=True)
    polizas.add_argument("--periodo", type=int, required=True, choices=range(1, 13), metavar="1-12")
    papel = reportes.add_parser("papel", help="Balanza y bancos listos para pegar en el papel de trabajo")
    papel.add_argument("--ejercicio", type=int, required=True)
    papel.add_argument("--periodo", type=int, required=True, choices=range(1, 13), metavar="1-12")
    catalogo = reportes.add_parser("catalogo", help="Catálogo de cuentas en Excel y cuentas.txt")
    for reporte in (balanza, auxiliar, polizas, papel, catalogo):
        reporte.add_argument("--salida", required=True, help="Carpeta donde guardar")
        reporte.add_argument("--empresa", help="Base de datos; por omisión la última usada en Contabilidad")
        reporte.add_argument("--reemplazar", action="store_true",
                             help="Reemplaza un archivo que no se debe pisar sin permiso")
    cierre = reportes.add_parser("cierre", help="Paquete de cierre del mes (Contabilidad y Nóminas)")
    cierre.add_argument("--periodo", type=int, required=True, choices=range(1, 13), metavar="1-12")
    cierre.add_argument("--ejercicio", type=int, help="Por omisión, el año del último mes con ese número")
    cierre.add_argument("--salida", help="Carpeta del cliente; dentro se usa la del mes")
    cierre.add_argument("--empresa", help="Base de Contabilidad; por omisión la última usada")
    cierre.add_argument("--nomina", help="Base de Nóminas; por omisión la recordada para esa empresa")
    cierre.add_argument("--cuenta", help="Cuenta del auxiliar; por omisión 205-01-000")
    cierre.set_defaults(reemplazar=False)
    return lector.parse_args(argumentos)


def datos_del_ultimo_acceso() -> tuple[DatosConexion, str]:
    """(conexión, base contable recordada) a partir de lo que guardó la ventana."""
    acceso = perfiles.obtener_ultimo_acceso()
    if not acceso.get("servidor") or not acceso.get("driver_odbc"):
        raise ValueError("No hay un acceso guardado: abre el programa y conéctate una vez.")
    modo, usuario, password = acceso.get("modo_auth", MODO_AUTH_SQL), acceso.get("usuario_sql"), None
    if modo == MODO_AUTH_SQL:
        password = credenciales.leer_password(acceso["servidor"], usuario)
        if password is None:
            raise ValueError("No hay contraseña guardada: abre el programa y conéctate una vez.")
    datos = DatosConexion(acceso["servidor"], acceso["driver_odbc"], usuario, password, modo)
    return datos, acceso.get("base_contabilidad") or ""


def preparar_balanza(opciones_de_consola):
    """(generador, nombre de archivo, opciones propias) de la balanza."""
    return (generar_balanza_comprobacion,
            nombre_de_archivo_de_balanza(opciones_de_consola.ejercicio, opciones_de_consola.periodo),
            {"ejercicio": opciones_de_consola.ejercicio, "periodo": opciones_de_consola.periodo,
             "ruta_comparar": opciones_de_consola.comparar})


def preparar_auxiliar(opciones_de_consola):
    """(generador, nombre de archivo, opciones propias) del auxiliar."""
    desde, hasta = opciones_de_consola.fecha_desde, opciones_de_consola.fecha_hasta
    cuentas = opciones_de_consola.cuenta_inicial, opciones_de_consola.cuenta_final
    return (generar_auxiliar_cuentas, nombre_de_archivo_de_auxiliar(*cuentas, desde, hasta),
            {"fecha_desde": desde, "fecha_hasta": hasta, "cuenta_desde": cuentas[0], "cuenta_hasta": cuentas[1],
             "con_conciliacion": not opciones_de_consola.sin_conciliacion})


def preparar_polizas(opciones_de_consola):
    """(generador, nombre de archivo, opciones propias) de las pólizas del periodo."""
    return (generar_polizas_del_periodo,
            nombre_de_archivo_de_polizas(opciones_de_consola.ejercicio, opciones_de_consola.periodo),
            {"ejercicio": opciones_de_consola.ejercicio, "periodo": opciones_de_consola.periodo})


def preparar_papel(opciones_de_consola):
    """(generador, nombre de archivo, opciones propias) de lo que se pega en el papel de trabajo."""
    return (generar_para_el_papel,
            nombre_de_archivo_para_el_papel(opciones_de_consola.ejercicio, opciones_de_consola.periodo),
            {"ejercicio": opciones_de_consola.ejercicio, "periodo": opciones_de_consola.periodo})


def preparar_catalogo(opciones_de_consola):
    """(generador, nombre de archivo, opciones propias) del catálogo de cuentas."""
    return generar_catalogo_cuentas, nombre_de_archivo_del_catalogo(), {}


def ejercicio_del_ultimo_mes(mes: int, hoy: datetime.date | None = None) -> int:
    """El año del mes más reciente con ese número: en enero, diciembre es del año pasado."""
    hoy = hoy or datetime.date.today()
    return hoy.year if mes <= hoy.month else hoy.year - 1


def completar_cierre_con_la_memoria(opciones_de_consola, memoria: dict):
    """Lo que no se escribió en el comando sale de lo que recordó la ventana."""
    opciones_de_consola.ejercicio = opciones_de_consola.ejercicio or ejercicio_del_ultimo_mes(opciones_de_consola.periodo)
    opciones_de_consola.salida = opciones_de_consola.salida or memoria.get("carpeta_de_cierre")
    opciones_de_consola.nomina = opciones_de_consola.nomina or memoria.get("base_de_nomina")
    opciones_de_consola.cuenta = opciones_de_consola.cuenta or memoria.get("cuenta_de_cierre")
    if not opciones_de_consola.salida:
        raise ValueError("Indica la carpeta del cliente con --salida.")
    if not opciones_de_consola.nomina:
        raise ValueError("Indica la empresa de Nóminas con --nomina.")


def preparar_cierre(opciones_de_consola):
    """(generador, ruta relativa del índice, opciones propias) del paquete de cierre."""
    ejercicio, mes = opciones_de_consola.ejercicio, opciones_de_consola.periodo
    return (generar_paquete_de_cierre,
            os.path.join(nombre_de_carpeta_del_mes(mes), nombre_de_archivo_del_paquete(ejercicio, mes)),
            {"ejercicio": ejercicio, "mes": mes, "base_de_nomina": opciones_de_consola.nomina,
             "cuenta_de_cierre": opciones_de_consola.cuenta})


PREPARADORES = {"balanza": preparar_balanza, "auxiliar": preparar_auxiliar, "catalogo": preparar_catalogo,
                "polizas": preparar_polizas, "papel": preparar_papel, "cierre": preparar_cierre}


def correr_reporte(opciones_de_consola) -> int:
    datos, base_recordada = datos_del_ultimo_acceso()
    base_de_datos = opciones_de_consola.empresa or base_recordada
    if not base_de_datos:
        raise ValueError("Indica la empresa con --empresa (o elígela una vez en la pestaña Contabilidad).")
    if opciones_de_consola.reporte == "cierre":
        completar_cierre_con_la_memoria(opciones_de_consola,
                                        perfiles.obtener_memoria_empresa(datos.servidor, base_de_datos))
    if not os.path.isdir(opciones_de_consola.salida):
        raise ValueError(f"No existe la carpeta de salida: {opciones_de_consola.salida}")
    generador, nombre, propias = PREPARADORES[opciones_de_consola.reporte](opciones_de_consola)
    ruta = os.path.join(opciones_de_consola.salida, nombre)
    resultado = generador(datos, base_de_datos, ruta, {
        **propias, "reemplazar": opciones_de_consola.reemplazar,
        "ruta_logo": logos.ruta_logo_de_empresa(datos.servidor, base_de_datos)})
    print(f"Generado: {ruta}")
    for linea in resultado.resumen:
        print(linea)
    for advertencia in resultado.advertencias + resultado.pendientes:
        print(f"AVISO: {advertencia}", file=sys.stderr)
    for archivo in resultado.archivos_adicionales:
        print(f"Archivo: {archivo}")
    return SALIDA_CON_AVISOS if resultado.advertencias else SALIDA_BIEN


def main(argumentos=None) -> int:
    # Una consola con otra codificación no debe tumbar el reporte por un acento.
    for salida in (sys.stdout, sys.stderr):
        if hasattr(salida, "reconfigure"):
            salida.reconfigure(errors="replace")
    opciones = leer_argumentos(argumentos)
    try:
        return correr_reporte(opciones)
    except Exception as error:
        print(f"ERROR: {error}", file=sys.stderr)
        return SALIDA_ERROR


if __name__ == "__main__":
    sys.exit(main())
