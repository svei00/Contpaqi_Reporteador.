"""Piezas que todos los generadores de reporte repiten: conexión, nombre de empresa y cobertura.

Un generador (`generar_<reporte>`) hace siempre lo mismo antes de consultar:
abrir conexión + descubrir el esquema, resolver qué periodos entran (si el reporte
usa cobertura) y averiguar el nombre de la empresa para el encabezado. Aquí viven
esos pasos para no copiarlos en cada archivo.
"""

from contextlib import contextmanager
from dataclasses import dataclass

from acceso_datos.conexion import DatosConexion, abrir_conexion
from acceso_datos.introspeccion import obtener_nombre_empresa
from mapeo_esquema.mapeo_columnas import EsquemaNominas


@contextmanager
def conexion_con_esquema(datos_conexion: DatosConexion, base_de_datos: str):
    """Abre la conexión, descubre el esquema y SIEMPRE cierra la conexión al terminar."""
    conexion = abrir_conexion(datos_conexion, base_de_datos)
    try:
        yield conexion, EsquemaNominas.descubrir(conexion)
    finally:
        conexion.close()


def nombre_de_empresa_para_encabezado(conexion, base_de_datos: str, opciones: dict) -> str:
    """El nombre que la GUI ya conoce (opciones["nombre_empresa"]); si falta, se busca en la BD."""
    return opciones.get("nombre_empresa") or obtener_nombre_empresa(conexion, base_de_datos)


def opciones_con_nombre_de_empresa(opciones: dict, nombre_empresa: str) -> dict:
    """Copia de las opciones con el nombre de empresa definitivo (los constructores lo leen de ahí)."""
    return {**opciones, "nombre_empresa": nombre_empresa}


# ──────────────────────────────────────────────
# COBERTURA (periodo, rango, mes o ejercicio a la fecha)
# ──────────────────────────────────────────────
@dataclass(frozen=True)
class CoberturaResuelta:
    """Lo que un constructor de Excel necesita saber de la cobertura (sin depender de la BD)."""
    descripcion: str          # "Del 28/Nov/2026 al 31/Dic/2026 · Periodos 48–52"
    etiqueta_archivo: str     # "Semanal 44-48-2026"
    cantidad_periodos: int = 1


def resolver_cobertura(datos_conexion: DatosConexion, base_de_datos: str, opciones: dict):
    """Llama a `reportes.datasets.cobertura.resolver_periodos_de_cobertura` y devuelve su resultado.

    El import va DENTRO de la función a propósito: ese módulo lo escribe otro
    ingeniero y las pruebas de los constructores (sin BD) no deben depender de él.
    """
    from reportes.datasets.cobertura import resolver_periodos_de_cobertura
    return resolver_periodos_de_cobertura(datos_conexion, base_de_datos, opciones)


def describir_cobertura(resultado_cobertura) -> CoberturaResuelta:
    return CoberturaResuelta(
        descripcion=str(resultado_cobertura.descripcion),
        etiqueta_archivo=str(resultado_cobertura.etiqueta_archivo),
        cantidad_periodos=len(resultado_cobertura.ids_periodo))
