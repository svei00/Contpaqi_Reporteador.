"""Reportes sin ventana, para que otro programa (p. ej. el importador de XML) los pida.

    python app\\consola.py balanza --ejercicio 2026 --periodo 10 --salida "D:\\carpeta"

Usa el servidor y el usuario del último acceso en la ventana, y la contraseña guardada en el
Administrador de credenciales de Windows. Se puede correr desde cualquier carpeta.

Códigos de salida: 0 bien · 1 error · 2 argumentos mal escritos · 3 se generó pero NO coincide
con el Excel de --comparar o no cuadra.
"""

import argparse
import os
import sys

from acceso_datos.conexion import MODO_AUTH_SQL, DatosConexion
from config import credenciales, logos, perfiles
from reportes.predefinidos.balanza_comprobacion import generar_balanza_comprobacion, nombre_de_archivo_de_balanza

SALIDA_BIEN, SALIDA_ERROR, SALIDA_CON_AVISOS = 0, 1, 3


def leer_argumentos(argumentos=None) -> argparse.Namespace:
    lector = argparse.ArgumentParser(prog="consola.py", description="Reportes de CONTPAQi sin ventana.")
    reportes = lector.add_subparsers(dest="reporte", required=True)
    balanza = reportes.add_parser("balanza", help="Balanza de comprobación de Contabilidad")
    balanza.add_argument("--ejercicio", type=int, required=True)
    balanza.add_argument("--periodo", type=int, required=True, choices=range(1, 13), metavar="1-12")
    balanza.add_argument("--salida", required=True, help="Carpeta donde guardar")
    balanza.add_argument("--empresa", help="Base de datos; por omisión la última usada en Contabilidad")
    balanza.add_argument("--comparar", help="Excel de la balanza exportada de CONTPAQi")
    balanza.add_argument("--reemplazar", action="store_true",
                         help="Reemplaza un archivo que no generó este programa")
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


def correr_balanza(opciones_de_consola) -> int:
    datos, base_recordada = datos_del_ultimo_acceso()
    base_de_datos = opciones_de_consola.empresa or base_recordada
    if not base_de_datos:
        raise ValueError("Indica la empresa con --empresa (o elígela una vez en la pestaña Contabilidad).")
    if not os.path.isdir(opciones_de_consola.salida):
        raise ValueError(f"No existe la carpeta de salida: {opciones_de_consola.salida}")
    ruta = os.path.join(opciones_de_consola.salida, nombre_de_archivo_de_balanza(
        opciones_de_consola.ejercicio, opciones_de_consola.periodo))
    resultado = generar_balanza_comprobacion(datos, base_de_datos, ruta, {
        "ejercicio": opciones_de_consola.ejercicio, "periodo": opciones_de_consola.periodo,
        "ruta_comparar": opciones_de_consola.comparar, "reemplazar": opciones_de_consola.reemplazar,
        "ruta_logo": logos.ruta_logo_de_empresa(datos.servidor, base_de_datos)})
    print(f"Generado: {ruta}")
    for linea in resultado.resumen:
        print(linea)
    for advertencia in resultado.advertencias + resultado.pendientes:
        print(f"AVISO: {advertencia}", file=sys.stderr)
    return SALIDA_CON_AVISOS if resultado.advertencias else SALIDA_BIEN


def main(argumentos=None) -> int:
    # Una consola con otra codificación no debe tumbar el reporte por un acento.
    for salida in (sys.stdout, sys.stderr):
        if hasattr(salida, "reconfigure"):
            salida.reconfigure(errors="replace")
    opciones = leer_argumentos(argumentos)
    try:
        return correr_balanza(opciones)
    except Exception as error:
        print(f"ERROR: {error}", file=sys.stderr)
        return SALIDA_ERROR


if __name__ == "__main__":
    sys.exit(main())
