"""Catálogo simple de reportes: la GUI lo recorre para armar el selector.

Agregar un reporte = agregar una línea al CATALOGO_REPORTES. El generador se
guarda como texto "módulo:función" y se importa hasta que se necesita; así este
archivo no importa a los generadores (que a su vez importan ResultadoReporte de
aquí) y se evita un import circular.
"""

import importlib
from dataclasses import dataclass, field


@dataclass
class ResultadoReporte:
    """Lo que devuelve todo generador, para que la GUI lo muestre en el log."""
    filas_exportadas: int
    trabajadores: int
    resumen: list[str] = field(default_factory=list)       # líneas para el log (p. ej. "Neto general: $12,605.40")
    advertencias: list[str] = field(default_factory=list)


@dataclass(frozen=True)
class ReporteDisponible:
    id: str
    nombre_visible: str
    descripcion: str
    ruta_generador: str            # "reportes.predefinidos.lista_de_raya:generar_lista_de_raya"
    filtros_usados: tuple[str, ...]  # qué paneles de filtros debe mostrar la GUI

    def obtener_generador(self):
        """Importa y devuelve la función generar_<reporte>(datos, bd, ruta, opciones)."""
        modulo, nombre_funcion = self.ruta_generador.split(":")
        return getattr(importlib.import_module(modulo), nombre_funcion)


CATALOGO_REPORTES = [
    ReporteDisponible(
        id="trabajadores",
        nombre_visible="Trabajadores (activos / todos)",
        descripcion="Listado de empleados con NSS, RFC, CURP, salario y departamento.",
        ruta_generador="reportes.predefinidos.trabajadores:generar_trabajadores",
        filtros_usados=("solo_activos", "departamentos", "nss_con_guiones"),
    ),
    ReporteDisponible(
        id="lista_de_raya",
        nombre_visible="Lista de raya",
        descripcion="Percepciones, deducciones y neto por trabajador de un periodo, agrupado.",
        ruta_generador="reportes.predefinidos.lista_de_raya:generar_lista_de_raya",
        filtros_usados=("tipo_periodo", "ejercicio", "periodo", "departamentos",
                        "agrupar_por", "incluir_obligaciones"),
    ),
    ReporteDisponible(
        id="isn_mensual",
        nombre_visible="ISN mensual",
        descripcion="Impuesto sobre nómina del mes completo, con comparación de criterios.",
        ruta_generador="reportes.predefinidos.isn_mensual:generar_isn_mensual",
        filtros_usados=("ejercicio", "mes", "tipos_periodo", "criterio", "tasa_isn", "departamentos"),
    ),
    ReporteDisponible(
        id="validacion_datos",
        nombre_visible="Validación de datos (RFC/CURP/NSS)",
        descripcion="Empleados activos con RFC, CURP o NSS faltante o mal formado, antes de timbrar.",
        ruta_generador="reportes.predefinidos.validacion_datos:generar_validacion_datos",
        filtros_usados=("departamentos",),
    ),
]


def obtener_reporte(id_reporte: str) -> ReporteDisponible:
    for reporte in CATALOGO_REPORTES:
        if reporte.id == id_reporte:
            return reporte
    raise KeyError(f"No existe el reporte {id_reporte!r}")
