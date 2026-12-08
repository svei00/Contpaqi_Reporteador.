"""Textos, opciones y patrones que usan varios modulos de la interfaz."""

from acceso_datos.introspeccion import TIPO_CONTABILIDAD, TIPO_NOMINAS
from reportes.datasets.cobertura import COBERTURA_EJERCICIO, COBERTURA_MES, COBERTURA_RANGO, COBERTURA_UN_PERIODO
from reportes.predefinidos.acumulado_conceptos import VER_POR_CONCEPTO, VER_POR_TRABAJADOR
from reportes.predefinidos.altas_bajas import TIPO_ALTAS, TIPO_AMBAS, TIPO_BAJAS
from reportes.registro import AREA_CONTABILIDAD, AREA_NOMINA


# El paso 4 es nuevo: elegir QUÉ reporte generar (trabajadores, lista de raya, ISN, validación).
STEPS = ["1  Servidor", "2  Empresa", "3  Departamentos", "4  Reporte", "5  Exportar"]
# Índices de STEPS para no andar escribiendo números sueltos en el código.
PASO_SERVIDOR, PASO_EMPRESA, PASO_DEPARTAMENTOS, PASO_REPORTE, PASO_EXPORTAR = range(5)

# Pestaña activa -> tipo de sistema de las bases de datos que se listan en ella.
TIPO_DE_SISTEMA_DEL_AREA = {AREA_NOMINA: TIPO_NOMINAS, AREA_CONTABILIDAD: TIPO_CONTABILIDAD}


class OpcionesInvalidasError(Exception):
    """Falta o está mal un dato que el usuario debe corregir antes de generar (el mensaje ya viene en español claro)."""


# Texto del combo "Agrupar por" -> valor que entiende el generador de la lista de raya.
OPCIONES_DE_AGRUPACION = {
    "Departamento": "departamento",
    "Tipo de contrato": "tipo_contrato",
    "Sin agrupar": "ninguno",
}
# Cobertura de periodos (panel "cobertura"): valor del generador -> texto del botón de opción.
# "Ejercicio a la fecha" solo se ofrece a los reportes que declaran la bandera "cobertura_ejercicio".
OPCIONES_DE_COBERTURA = [
    (COBERTURA_UN_PERIODO, "Un periodo"),
    (COBERTURA_RANGO, "Rango de periodos"),
    (COBERTURA_MES, "Mes completo"),
    (COBERTURA_EJERCICIO, "Ejercicio a la fecha"),
]
# Salida de los reportes con varios periodos: valor del generador -> texto del botón de opción.
OPCIONES_DE_SALIDA = [
    ("concentrado", "Concentrado (una fila por trabajador, importes sumados)"),
    ("por_periodo", "Un bloque (hoja) por periodo"),
]
# Texto de la etiqueta del combo de periodo según la cobertura elegida.
ETIQUETA_DEL_PERIODO_SEGUN_COBERTURA = {
    COBERTURA_UN_PERIODO: "Periodo:",
    COBERTURA_RANGO: "Desde el periodo:",
    COBERTURA_EJERCICIO: "Hasta el periodo:",
}
# Tasa ISN con la que arranca el campo (Jalisco). Se recuerda por empresa.
TASA_ISN_INICIAL = "3"
# Panel "acumulado": valor del generador -> texto del botón de opción.
OPCIONES_DE_VER_POR = [
    (VER_POR_CONCEPTO, "Por concepto (una fila por concepto, subtotal por departamento)"),
    (VER_POR_TRABAJADOR, "Por trabajador (una columna por concepto)"),
]
# Panel "fechas" (altas y bajas): valor del generador -> texto del botón de opción.
OPCIONES_DE_TIPO_MOVIMIENTO = [
    (TIPO_AMBAS, "Altas y bajas"),
    (TIPO_ALTAS, "Solo altas"),
    (TIPO_BAJAS, "Solo bajas"),
]
# Panel "dispersion": nombre interno del layout (reportes/dispersion/layouts_banco.py) -> texto del combo.
# Un banco nuevo solo necesita su línea en LAYOUTS_DE_BANCO; si aquí no tiene nombre bonito se muestra su clave.
NOMBRES_DE_BANCO_EN_PANTALLA = {"generico": "Genérico (CSV para banca electrónica)"}
# Las fechas se teclean como se acostumbra en México (DD/MM/AAAA); en el nombre del archivo van con guiones.
FORMATO_DE_FECHA_EN_PANTALLA = "%d/%m/%Y"
FORMATO_DE_FECHA_EN_NOMBRE_DE_ARCHIVO = "%d-%m-%Y"
# Con 10 reportes, dos columnas de tarjetas con descripción ocupaban media pantalla: ahora son tarjetas
# compactas (solo el nombre, la descripción sale en una línea debajo y al pasar el mouse).
COLUMNAS_DE_TARJETAS_DE_REPORTE = 3

# Criterios de asignación de periodos al mes (cobertura "mes completo" y, para comparar, el ISN):
# texto visible -> valor del generador.
CRITERIOS_DEL_MES = [
    ("fecha_fin", "Fecha fin del periodo dentro del mes"),
    ("mes_contpaqi", "Mes asignado por ContpaqI"),
    ("proporcional", "Proporcional por días naturales"),
]
# El ISN grava lo pagado en el mes: por eso su criterio por omisión (el primero) es la fecha del CFDI.
CRITERIOS_ISN = [("fecha_pago", "Fecha de pago del CFDI (lo pagado en el mes, con bajas)")] + CRITERIOS_DEL_MES
# Cómo se reconoce un nombre de archivo que la propia aplicación sugirió (y que por
# tanto se puede reemplazar sin pisar un nombre que el usuario personalizó).
# Un reporte nuevo agrega aquí SU patrón (junto con su línea en _nombres_sugeridos_por_reporte).
PATRONES_DE_NOMBRE_SUGERIDO = [
    r"^(Trabajadores Activos|Todos los Trabajadores) al \d{2}-\d{2}-\d{4}\.xlsx$",
    # Lista de raya: "Lista de raya.xlsx", "... Semanal 48-2026", "... Semanal 44-48-2026" (rango),
    # "... Semanal Acumulado 1-48-2026", "... Semanal Noviembre 2026" (mes) y el formato anterior
    # "... Semanal 48-2026 (28-11 al 04-12)". El tipo de periodo (Semanal...) es texto libre.
    r"^Lista de raya( .+ (Acumulado )?\d+(-\d+)?-\d{4}( \(\d{2}-\d{2} al \d{2}-\d{2}\))?| .+ [^\W\d_]+ \d{4})?\.xlsx$",
    r"^ISN \S+ \d{4}\.xlsx$",
    r"^Paquete de cierre \d{2}-\d{4}\.xlsx$",
    r"^Polizas \d{2}-\d{4}\.xlsx$",
    r"^Para el papel \d{2}-\d{4}\.xlsx$",
    r"^Catalogo de cuentas al \d{2}-\d{2}-\d{4}\.xlsx$",
    r"^Validacion de datos al \d{2}-\d{2}-\d{4}\.xlsx$",
    # Reportes de la iteración 2. Sin cobertura/fechas todavía elegidas, el nombre es solo el prefijo.
    r"^Dispersion( .+[ -]\d{4})?\.xlsx$",                                  # "Dispersion Semanal 48-2026" / "... Noviembre 2026"
    r"^Comparativo periodos( \d+ vs \d+ \d{4})?\.xlsx$",                  # "Comparativo periodos 47 vs 48 2026"
    r"^Acumulado por (concepto|trabajador)( .+[ -]\d{4})?\.xlsx$",        # "Acumulado por concepto Noviembre 2026"
    r"^(Altas y bajas|Altas|Bajas)( \d{2}-\d{2}-\d{4} al \d{2}-\d{2}-\d{4})?\.xlsx$",
    r"^Obligaciones patronales( .+[ -]\d{4})?\.xlsx$",                    # "Obligaciones patronales Semanal Noviembre 2026"
    r"^Provision aguinaldo y vacaciones( al \d{2}-\d{2}-\d{4})?\.xlsx$",
    r"^Balanza de Comprobacion \d{2}-\d{4}\.xlsx$",                       # Contabilidad, como CONTPAQi
    r"^Auxiliar( de bancos| \d{3}-\d{2}-\d{3}( a \d{3}-\d{2}-\d{3})?)( \d{2}-\d{2}-\d{4} al \d{2}-\d{2}-\d{4})?\.xlsx$",
]
