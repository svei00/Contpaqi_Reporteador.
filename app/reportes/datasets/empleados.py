"""Dataset de empleados (lo que antes hacía export_data en el monolito) + NSS."""

import pandas as pd

from acceso_datos.ejecutar_consulta import construir_marcadores_in, ejecutar_consulta
from mapeo_esquema.mapeo_columnas import EsquemaNominas

COLUMNAS_EMPLEADOS = ["IdEmpleado", "Codigo", "Nombre", "NSS", "RFC", "CURP", "SalarioDiario",
                      "SDI", "IdDepartamento", "Departamento", "TipoContrato", "Entidad"]

# Entidad cuyo ISN se calcula. Quien tenga otra se marca para revisarlo (suele ser error de captura).
ENTIDAD_DEL_ISN = "JAL"


def es_otra_entidad(entidad) -> bool:
    """True si el trabajador no tiene la entidad del ISN. Sin la columna en la base (None) no se opina."""
    if entidad is None or pd.isna(entidad):
        return False
    return str(entidad).strip().upper() != ENTIDAD_DEL_ISN


def _sql_parte_fecha_de_rfc(esquema: EsquemaNominas) -> str:
    """Los 6 dígitos AAMMDD que ContpaqI NO guarda dentro del RFC/CURP (el problema de ContpaqI)."""
    fecha_rfc = esquema.sql_columna_opcional("empleados", "fecha_rfc", "E")
    fecha_nacimiento = esquema.sql_columna_opcional("empleados", "fecha_nacimiento", "E")
    if fecha_rfc:
        return f"ISNULL({fecha_rfc}, '')"
    if fecha_nacimiento:
        # Convierte la Fecha de Nacimiento en formato AAMMDD (Ej: 920929)
        return (f"CASE WHEN {fecha_nacimiento} <= '1900-01-01' THEN '' "
                f"ELSE ISNULL(CONVERT(varchar(6), {fecha_nacimiento}, 12), '') END")
    return "''"


def _sql_rfc(esquema: EsquemaNominas) -> str:
    """RFC = letras + fecha + homoclave (ContpaqI los guarda por separado)."""
    parte_fecha = _sql_parte_fecha_de_rfc(esquema)
    rfc_p1 = esquema.sql_columna_opcional("empleados", "rfc", "E")
    rfc_p3 = esquema.sql_columna_opcional("empleados", "homoclave", "E")
    if rfc_p1 and rfc_p3:
        return f"LTRIM(RTRIM(ISNULL({rfc_p1}, '') + {parte_fecha} + ISNULL({rfc_p3}, '')))"
    if rfc_p1:
        return f"LTRIM(RTRIM({rfc_p1}))"
    return "''"


def _sql_curp(esquema: EsquemaNominas) -> str:
    parte_fecha = _sql_parte_fecha_de_rfc(esquema)
    curpi = esquema.sql_columna_opcional("empleados", "curpi", "E")
    curpf = esquema.sql_columna_opcional("empleados", "curpf", "E")
    curp_completo = esquema.sql_columna_opcional("empleados", "curp", "E")
    if curpi and curpf:
        return f"LTRIM(RTRIM(ISNULL({curpi}, '') + {parte_fecha} + ISNULL({curpf}, '')))"
    if curp_completo:
        return f"LTRIM(RTRIM({curp_completo}))"
    return "''"


def _sql_nombre(esquema: EsquemaNominas) -> str:
    """NombreLargo si existe; si no, nombre + paterno + materno."""
    nombre_largo = esquema.sql_columna_opcional("empleados", "nombre_largo", "E")
    if nombre_largo:
        return nombre_largo
    partes = [esquema.sql_columna_opcional("empleados", logica, "E")
              for logica in ("nombre", "paterno", "materno")]
    partes = [p for p in partes if p]
    if not partes:
        return "''"
    return "LTRIM(RTRIM(" + " + ' ' + ".join(f"ISNULL({p}, '')" for p in partes) + "))"


def _sql_nss(esquema: EsquemaNominas) -> str:
    nss = esquema.sql_columna_opcional("empleados", "nss", "E")
    return f"ISNULL(CAST({nss} AS varchar(30)), '')" if nss else "''"


def _condiciones_where(esquema: EsquemaNominas, solo_activos: bool,
                       ids_departamento: list | None) -> tuple[list[str], list]:
    condiciones, parametros = [], []
    estatus = esquema.columna_opcional("empleados", "estado")
    if solo_activos and estatus:
        columna = esquema.sql_columna("empleados", "estado", "E")
        # Mismo criterio del monolito: columnas "estado" guardan letras; las demás, 1/0.
        condiciones.append(f"{columna} IN ('A', 'R')" if "estado" in estatus.lower() else f"{columna} = 1")
    columna_departamento = esquema.sql_columna_opcional("empleados", "id_departamento", "E")
    if ids_departamento and columna_departamento:
        condiciones.append(f"{columna_departamento} IN ({construir_marcadores_in(len(ids_departamento))})")
        parametros += list(ids_departamento)
    return condiciones, parametros


def _sql_join_departamentos(esquema: EsquemaNominas) -> tuple[str, str, str]:
    """(join, id_departamento_sql, descripcion_sql); sin catálogo de departamentos: vacíos."""
    id_empleado_dep = esquema.sql_columna_opcional("empleados", "id_departamento", "E")
    id_catalogo = esquema.sql_columna_opcional("departamentos", "id", "D")
    descripcion = esquema.sql_columna_opcional("departamentos", "descripcion", "D")
    if id_empleado_dep and id_catalogo and descripcion:
        join = f"LEFT JOIN {esquema.sql_tabla('departamentos')} D ON {id_empleado_dep} = {id_catalogo}"
        return join, id_empleado_dep, descripcion
    return "", id_empleado_dep or "NULL", "''"


def construir_consulta_empleados(esquema: EsquemaNominas, solo_activos: bool = False,
                                 ids_departamento: list | None = None) -> tuple[str, list]:
    """Devuelve (sql, parametros). Separada de la ejecución para poder probarla sin BD."""
    join, id_departamento, descripcion_departamento = _sql_join_departamentos(esquema)
    condiciones, parametros = _condiciones_where(esquema, solo_activos, ids_departamento)
    where = ("WHERE " + " AND ".join(condiciones)) if condiciones else ""
    codigo = esquema.sql_columna("empleados", "codigo", "E")
    sueldo = esquema.sql_columna_opcional("empleados", "sueldo_diario", "E") or "NULL"
    sdi = esquema.sql_columna_opcional("empleados", "sdi", "E") or "NULL"
    contrato = esquema.sql_columna_opcional("empleados", "tipo_contrato", "E") or "NULL"
    columna_entidad = esquema.sql_columna_opcional("empleados", "entidad", "E")
    entidad = f"LTRIM(RTRIM(ISNULL({columna_entidad}, '')))" if columna_entidad else "NULL"
    sql = f"""
    SELECT
        {esquema.sql_columna('empleados', 'id', 'E')} AS IdEmpleado,
        {codigo}                  AS Codigo,
        {_sql_nombre(esquema)}    AS Nombre,
        {_sql_nss(esquema)}       AS NSS,
        {_sql_rfc(esquema)}       AS RFC,
        {_sql_curp(esquema)}      AS CURP,
        {sueldo}                  AS SalarioDiario,
        {sdi}                     AS SDI,
        {id_departamento}         AS IdDepartamento,
        {descripcion_departamento} AS Departamento,
        {contrato}                AS TipoContrato,
        {entidad}                 AS Entidad
    FROM {esquema.sql_tabla('empleados')} E
    {join}
    {where}
    ORDER BY {codigo}
    """
    return sql, parametros


def consultar_empleados(conexion, esquema: EsquemaNominas, solo_activos: bool = False,
                        ids_departamento: list | None = None) -> pd.DataFrame:
    """Empleados con columnas COLUMNAS_EMPLEADOS (puede venir vacío)."""
    sql, parametros = construir_consulta_empleados(esquema, solo_activos, ids_departamento)
    return ejecutar_consulta(conexion, sql, parametros)
