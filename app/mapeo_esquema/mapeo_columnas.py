"""Nombre lógico -> nombre físico de tablas y columnas de ContpaqI Nóminas.

Cada versión de ContpaqI nombra distinto sus tablas/columnas (nom10001 vs
NomEmpleado, SueldoDiario vs cSueldoDiario...). Esta capa formaliza el patrón
`get_real_col` del monolito: se declara una lista de candidatos por nombre
lógico y se resuelve contra lo que realmente existe en la BD.

Regla de seguridad SQL: los únicos nombres de tabla/columna que llegan a un
SELECT son los que devuelve esta clase, y siempre salen de la introspección
(whitelist), encerrados en corchetes.
"""

from acceso_datos.introspeccion import corchetes, leer_columnas_por_tabla, leer_nombres_de_tablas


class EsquemaIncompletoError(Exception):
    """Falta una tabla o columna indispensable en la BD de nóminas."""


# Tablas: lógico -> candidatos (en orden de preferencia).
CANDIDATOS_TABLAS = {
    "empleados": ["nom10001", "NomEmpleado"],
    "departamentos": ["nom10003", "NomDepartamento"],
    "periodos": ["nom10002", "NomPeriodo"],
    "tipos_periodo": ["nom10023", "NomTipoPeriodo"],
    "conceptos": ["nom10004", "NomConcepto"],
    "movimientos_historicos": ["nom10007", "NomMovtoPDOHist", "NomMovimientosHistorico"],
    "movimientos_actuales": ["nom10008", "NomMovtoPDO", "NomMovimientos"],
    # Catálogo de bancos (iteración 2, dispersión bancaria): opcional. Si el empleado guarda el
    # banco como número (id), esta tabla permite mostrar el nombre; si no existe, se muestra el id.
    # Nombres tomados de la especificación; sin BD real no están verificados.
    "bancos": ["nom10036", "NomBanco", "nombanco"],
    # Recibos timbrados (CFDI de nómina): los usa el ISN por fecha de pago. Opcional.
    "recibos": ["nom10043"],
}

_COLUMNAS_MOVIMIENTOS = {
    "id_periodo": ["idperiodo"],
    "id_empleado": ["idempleado"],
    "id_concepto": ["idconcepto"],
    "valor": ["valor"],
    "importe": ["importetotal"],
}

# Columnas: tabla lógica -> {columna lógica: candidatos}. La comparación es sin
# distinguir mayúsculas/minúsculas.
CANDIDATOS_COLUMNAS = {
    "empleados": {
        "id": ["idempleado", "cidempleado"],
        "codigo": ["codigoempleado", "ccodigoempleado"],
        "nombre_largo": ["nombrelargo"],
        "nombre": ["nombre", "cnombre"],
        "paterno": ["apellidopaterno", "capellidopaterno"],
        "materno": ["apellidomaterno", "capellidomaterno"],
        "nss": ["numerosegurosocial", "cnumerosegurosocial", "nss"],
        # RFC y CURP: los mismos candidatos que usaba export_data en el monolito.
        "rfc": ["RFC", "cRFC"],
        "homoclave": ["Homoclave", "cHomoclave"],
        "fecha_rfc": ["FechaRFC", "cFechaRFC"],
        "fecha_nacimiento": ["FechaNacimiento", "cFechaNacimiento"],
        "curp": ["CURP", "cCURP"],
        "curpi": ["CURPI", "cCURPI"],
        "curpf": ["CURPF", "cCURPF"],
        "sueldo_diario": ["sueldodiario", "csueldodiario"],
        "sdi": ["sueldointegrado", "salariodiariointegrado", "sbcpartefija", "sbcpartfija",
                "sbc", "csalariodiariointegrado"],
        "estado": ["estadoempleado", "cestatus"],
        "id_departamento": ["iddepartamento", "ciddepartamento"],
        "id_tipo_periodo": ["idtipoperiodo"],
        "tipo_contrato": ["tipocontrato"],
        "fecha_alta": ["fechaalta", "fechaingreso"],
        # Fecha de baja y de reingreso: la usa el reporte de altas y bajas. Si no existen, ese
        # reporte se apoya en el estado del empleado y avisa que no puede ubicar la fecha.
        "fecha_baja": ["fechabaja"],
        "fecha_reingreso": ["fechareingreso"],
        # Datos bancarios para la dispersión: banco puede ser un id numérico o un nombre.
        "banco": ["bancopagoelectronico", "idbanco"],
        "cuenta": ["cuentapagoelectronico", "numerocuenta"],
        "clabe": ["clabeinterbancaria", "clabe"],
        # Entidad donde presta el servicio (ClaveEntFed del CFDI: JAL, MIC...). En nom10001 la
        # columna se llama "estado"; no confundir con "estado" de arriba, que es alta/baja.
        "entidad": ["claveentfed", "estado"],
    },
    "departamentos": {
        "id": ["iddepartamento", "ciddepartamento"],
        "descripcion": ["descripcion", "cnombredepartamento"],
    },
    "periodos": {
        "id": ["idperiodo"],
        "id_tipo_periodo": ["idtipoperiodo"],
        "numero": ["numeroperiodo"],
        "ejercicio": ["ejercicio"],
        "mes": ["mes"],
        "fecha_inicio": ["fechainicio"],
        "fecha_fin": ["fechafin"],
        "dias_pago": ["diasdepago"],
        "afectado": ["afectado"],
        "inicio_mes": ["iniciomes"],
        "fin_mes": ["finmes"],
    },
    "tipos_periodo": {
        "id": ["idtipoperiodo"],
        "nombre": ["nombretipoperiodo", "nombre"],
        "dias": ["diasdelperiodo"],
    },
    "conceptos": {
        "id": ["idconcepto"],
        "numero": ["numeroconcepto"],
        # P percepción, D deducción, O obligación patronal
        "tipo": ["tipoconcepto"],
        "descripcion": ["descripcion"],
        # "En especie" de Nóminas: el concepto se muestra o desglosa, pero NO suma
        "en_especie": ["especie"],
        "formula": ["formulaimportetotal"],
    },
    "movimientos_historicos": _COLUMNAS_MOVIMIENTOS,
    "movimientos_actuales": _COLUMNAS_MOVIMIENTOS,
    "recibos": {
        "id_periodo": ["idperiodo"],
        "id_empleado": ["idempleado"],
        "estado": ["estado"],
        "fecha_pago": ["fechapago"],
    },
    "bancos": {
        "id": ["idbanco", "cidbanco", "id"],
        "nombre": ["nombrebanco", "nombre", "descripcion", "cnombrebanco", "banco"],
    },
}

MENSAJE_DIAGNOSTICO = ("Corre `python app\\herramientas\\diagnostico_esquema.py` para ver cómo "
                       "se llaman las tablas y columnas en esta base de datos.")


def _buscar_sin_mayusculas(candidatos: list[str], existentes: dict[str, str]) -> str | None:
    """Primer candidato presente en `existentes` ({minúsculas: nombre real})."""
    for candidato in candidatos:
        if candidato.lower() in existentes:
            return existentes[candidato.lower()]
    return None


class EsquemaNominas:
    """Resuelve nombres lógicos a físicos sobre un catálogo {tabla_real: [columnas_reales]}."""

    def __init__(self, columnas_por_tabla: dict[str, list[str]]):
        self._columnas_por_tabla = columnas_por_tabla
        self._tablas_en_minusculas = {t.lower(): t for t in columnas_por_tabla}

    @classmethod
    def desde_catalogo(cls, columnas_por_tabla: dict[str, list[str]]) -> "EsquemaNominas":
        """Para pruebas y para quien ya tenga el catálogo en la mano."""
        return cls(columnas_por_tabla)

    @classmethod
    def descubrir(cls, conexion) -> "EsquemaNominas":
        """Lee de la BD las tablas candidatas y sus columnas (2 consultas en total)."""
        existentes = {t.lower(): t for t in leer_nombres_de_tablas(conexion)}
        candidatas_reales = []
        for candidatos in CANDIDATOS_TABLAS.values():
            real = _buscar_sin_mayusculas(candidatos, existentes)
            if real:
                candidatas_reales.append(real)
        return cls(leer_columnas_por_tabla(conexion, candidatas_reales))

    # ---- tablas ----
    def tabla_opcional(self, tabla_logica: str) -> str | None:
        return _buscar_sin_mayusculas(CANDIDATOS_TABLAS[tabla_logica], self._tablas_en_minusculas)

    def tabla(self, tabla_logica: str) -> str:
        real = self.tabla_opcional(tabla_logica)
        if real is None:
            raise EsquemaIncompletoError(
                f"No se encontró la tabla de '{tabla_logica}' (se buscó: "
                f"{', '.join(CANDIDATOS_TABLAS[tabla_logica])}). {MENSAJE_DIAGNOSTICO}")
        return real

    # ---- columnas ----
    def columna_opcional(self, tabla_logica: str, columna_logica: str) -> str | None:
        tabla_real = self.tabla_opcional(tabla_logica)
        if tabla_real is None:
            return None
        existentes = {c.lower(): c for c in self._columnas_por_tabla.get(tabla_real, [])}
        return _buscar_sin_mayusculas(CANDIDATOS_COLUMNAS[tabla_logica][columna_logica], existentes)

    def columna(self, tabla_logica: str, columna_logica: str) -> str:
        self.tabla(tabla_logica)  # si falta la tabla, el error ya lo explica
        real = self.columna_opcional(tabla_logica, columna_logica)
        if real is None:
            raise EsquemaIncompletoError(
                f"No se encontró la columna '{columna_logica}' en la tabla '{tabla_logica}' "
                f"(se buscó: {', '.join(CANDIDATOS_COLUMNAS[tabla_logica][columna_logica])}). "
                f"{MENSAJE_DIAGNOSTICO}")
        return real

    # ---- referencias listas para pegar en SQL (con corchetes) ----
    def sql_tabla(self, tabla_logica: str) -> str:
        return corchetes(self.tabla(tabla_logica))

    def sql_columna(self, tabla_logica: str, columna_logica: str, alias_tabla: str) -> str:
        """'E.[CodigoEmpleado]'; el alias lo elige el SELECT (es texto fijo del código)."""
        return f"{alias_tabla}.{corchetes(self.columna(tabla_logica, columna_logica))}"

    def sql_columna_opcional(self, tabla_logica: str, columna_logica: str, alias_tabla: str) -> str | None:
        real = self.columna_opcional(tabla_logica, columna_logica)
        return f"{alias_tabla}.{corchetes(real)}" if real else None
