import pandas as pd
import pytest

from acceso_datos.conexion import DatosConexion, construir_cadena_conexion, ordenar_drivers_por_prioridad
from acceso_datos.ejecutar_consulta import construir_marcadores_in
from acceso_datos.introspeccion import (
    clasificar_tipo_sistema, corchetes, elegir_nombre_empresa, es_base_del_sistema)
from mapeo_esquema.mapeo_columnas import EsquemaIncompletoError, EsquemaNominas
from reportes.catalogos_nomina import calcular_limites_del_mes, normalizar_periodos, periodo_sugerido
from reportes.datasets.empleados import construir_consulta_empleados
from reportes.datasets.movimientos import combinar_historicos_y_actuales, construir_consulta_movimientos
from reportes.registro import CATALOGO_REPORTES, obtener_reporte


def _esquema_version_nueva() -> EsquemaNominas:
    return EsquemaNominas.desde_catalogo({
        "nom10001": ["idempleado", "codigoempleado", "nombrelargo", "numerosegurosocial", "rfc", "homoclave",
                     "fecharfc", "curpi", "curpf", "sueldodiario", "salariodiariointegrado",
                     "estadoempleado", "iddepartamento", "tipocontrato"],
        "nom10003": ["iddepartamento", "descripcion"],
        "nom10007": ["idperiodo", "idempleado", "idconcepto", "valor", "importetotal"],
        "nom10008": ["IdPeriodo", "IdEmpleado", "IdConcepto", "Valor", "ImporteTotal"],
        "nom10004": ["idconcepto", "numeroconcepto", "tipoconcepto", "descripcion"],
    })


def _esquema_version_vieja() -> EsquemaNominas:
    return EsquemaNominas.desde_catalogo({
        "NomEmpleado": ["cIdEmpleado", "cCodigoEmpleado", "cNombre", "cApellidoPaterno", "cApellidoMaterno",
                        "cRFC", "cHomoclave", "cSueldoDiario", "cSalarioDiarioIntegrado", "cEstatus",
                        "cIdDepartamento"],
        "NomDepartamento": ["cIdDepartamento", "cNombreDepartamento"],
    })


def test_esquema_resuelve_por_candidatos_sin_distinguir_mayusculas():
    nuevo, viejo = _esquema_version_nueva(), _esquema_version_vieja()
    assert nuevo.tabla("empleados") == "nom10001"
    assert viejo.tabla("empleados") == "NomEmpleado"
    assert nuevo.columna("empleados", "sdi") == "salariodiariointegrado"
    assert viejo.columna("empleados", "sdi") == "cSalarioDiarioIntegrado"
    assert nuevo.columna("movimientos_actuales", "importe") == "ImporteTotal"
    assert nuevo.columna_opcional("empleados", "banco") is None
    assert nuevo.sql_columna("departamentos", "id", "D") == "D.[iddepartamento]"


def test_esquema_incompleto_da_mensaje_en_espanol_con_sugerencia():
    with pytest.raises(EsquemaIncompletoError, match="diagnostico_esquema"):
        _esquema_version_vieja().tabla("periodos")
    with pytest.raises(EsquemaIncompletoError, match="columna 'codigo'"):
        EsquemaNominas.desde_catalogo({"nom10001": ["idempleado"]}).columna("empleados", "codigo")


def test_consulta_de_empleados_usa_parametros_y_no_pega_los_ids():
    sql, parametros = construir_consulta_empleados(_esquema_version_nueva(), True, [3, 17, 21])
    assert "IN (?,?,?)" in sql and parametros == [3, 17, 21]
    assert "17" not in sql
    assert "IN ('A', 'R')" in sql  # columna 'estadoempleado': letras
    assert "[nom10001] E" in sql


def test_consulta_de_empleados_funciona_con_esquema_viejo_sin_nss_ni_curp():
    sql, parametros = construir_consulta_empleados(_esquema_version_vieja(), False, None)
    assert parametros == [] and "WHERE" not in sql
    assert "AS NSS" in sql and "[cNombre]" in sql and "[cApellidoPaterno]" in sql


def test_consulta_de_movimientos_parametriza_periodos():
    sql = construir_consulta_movimientos(_esquema_version_nueva(), "movimientos_historicos", 3)
    assert "IN (?,?,?)" in sql and "[nom10007]" in sql and "[nom10004]" in sql


def test_combinar_historicos_y_actuales_prefiere_la_actual_y_avisa():
    columnas = ["IdPeriodo", "IdEmpleado", "IdConcepto", "NumeroConcepto", "TipoConcepto",
                "DescripcionConcepto", "Valor", "Importe"]
    historicos = pd.DataFrame([[1, 1, 1, 1, "P", "Sueldo", 7, 100.0], [2, 1, 1, 1, "P", "Sueldo", 7, 50.0]], columns=columnas)
    actuales = pd.DataFrame([[2, 1, 1, 1, "P", "Sueldo", 7, 55.0]], columns=columnas)
    combinados, avisos = combinar_historicos_y_actuales(historicos, actuales)
    assert sorted(combinados["Importe"]) == [55.0, 100.0]
    assert len(avisos) == 1 and "2" in avisos[0]
    sin_conflicto, sin_avisos = combinar_historicos_y_actuales(historicos, None)
    assert len(sin_conflicto) == 2 and sin_avisos == []


def test_clasificar_tipo_de_sistema_y_bases_ocultas():
    assert clasificar_tipo_sistema(["NOM10001", "x"]) == "Nóminas"
    assert clasificar_tipo_sistema(["NomEmpleado"]) == "Nóminas"
    assert clasificar_tipo_sistema(["Cuentas", "Polizas"]) == "Contabilidad"
    assert clasificar_tipo_sistema(["Cuentas", "SaldosCuentas"]) == "Contabilidad"
    assert clasificar_tipo_sistema(["admDocumentos"]) == "Comercial"
    assert clasificar_tipo_sistema(["otra"]) == "Otro"
    assert es_base_del_sistema("nomGenerales") and es_base_del_sistema("master")
    assert not es_base_del_sistema("ctECA")


def test_elegir_nombre_de_empresa_por_coincidencia_con_la_bd():
    filas = [("Empresa Uno SA", "C:\\Compac\\Empresas\\ctUNO"), ("Empresa Dos SA", "ctDOS"),
             ("Empresa Dos Bis", "ctDOS_BIS")]
    assert elegir_nombre_empresa(filas, "ctDOS") == "Empresa Dos SA"   # igualdad gana a "contiene"
    assert elegir_nombre_empresa(filas, "ctUNO") == "Empresa Uno SA"   # último tramo de la ruta
    assert elegir_nombre_empresa(filas, "noexiste") is None


def test_corchetes_y_marcadores_in():
    assert corchetes("a]b") == "[a]]b]"
    assert construir_marcadores_in(3) == "?,?,?"
    with pytest.raises(ValueError):
        construir_marcadores_in(0)


def test_cadena_de_conexion_sql_windows_y_contrasena_en_blanco():
    sql = construir_cadena_conexion(DatosConexion("SRV\\COMPAC", "SQL Server", "sa", "", "sql"), "ctDEMO")
    assert "UID=sa;PWD=;" in sql and "DATABASE=ctDEMO;" in sql and "Trusted" not in sql
    windows = construir_cadena_conexion(DatosConexion("SRV", "SQL Server", modo_auth="windows"))
    assert "Trusted_Connection=yes;" in windows and "UID" not in windows
    rara = construir_cadena_conexion(DatosConexion("SRV", "SQL Server", "sa", "a;b}c", "sql"))
    assert "PWD={a;b}}c};" in rara
    assert "a;b" not in repr(DatosConexion("SRV", "D", "sa", "secreto"))


def test_orden_de_drivers():
    assert ordenar_drivers_por_prioridad(["SQL Server", "Raro", "ODBC Driver 17 for SQL Server"]) == [
        "ODBC Driver 17 for SQL Server", "SQL Server", "Raro"]


def test_periodo_sugerido_y_etiquetas():
    periodos = normalizar_periodos(pd.DataFrame({
        "IdPeriodo": [1, 2, 3], "Numero": [47, 48, 49],
        "FechaInicio": ["2026-11-21", "2026-11-28", "2026-12-05"],
        "FechaFin": ["2026-11-27", "2026-12-04", "2026-12-11"]}))
    assert periodos["Etiqueta"][1] == "48 · 28/11/2026 – 04/12/2026"
    import datetime
    assert periodo_sugerido(periodos, datetime.date(2026, 12, 3)) == 2
    assert periodo_sugerido(periodos, datetime.date(2026, 1, 1)) == 1   # todos futuros: el primero
    assert periodo_sugerido(periodos.iloc[0:0]) is None
    # El periodo en curso todavía sin calcular no se propone.
    calculados = periodos.assign(ConMovimientos=periodos["IdPeriodo"] == 1)
    assert periodo_sugerido(calculados, datetime.date(2026, 12, 3)) == 1


def test_limites_del_mes():
    import datetime
    assert calcular_limites_del_mes(2026, 12) == (datetime.date(2026, 12, 1), datetime.date(2026, 12, 31))
    assert calcular_limites_del_mes(2028, 2)[1] == datetime.date(2028, 2, 29)


def test_registro_de_reportes():
    assert [r.id for r in CATALOGO_REPORTES] == [
        "trabajadores", "lista_de_raya", "isn_mensual", "validacion_datos",
        "dispersion_bancaria", "comparativo_periodos", "acumulado_conceptos", "altas_bajas",
        "obligaciones_patronales", "provision_aguinaldo_vacaciones", "balanza_comprobacion", "auxiliar_cuentas",
        "polizas_del_periodo", "catalogo_cuentas", "para_el_papel", "paquete_de_cierre"]
    # Paneles que la GUI debe pintar para los 6 reportes de la iteración 2 (ver el comentario de registro.py).
    paneles = {r.id: r.filtros_usados for r in CATALOGO_REPORTES}
    assert paneles["dispersion_bancaria"] == ("cobertura", "departamentos", "dispersion")
    assert paneles["comparativo_periodos"] == ("comparativo", "departamentos")
    assert "acumulado" in paneles["acumulado_conceptos"] and "cobertura" in paneles["acumulado_conceptos"]
    assert paneles["altas_bajas"] == ("fechas", "departamentos")
    assert paneles["obligaciones_patronales"] == ("cobertura", "departamentos")
    assert paneles["provision_aguinaldo_vacaciones"] == ("provision", "departamentos")
    for reporte in CATALOGO_REPORTES:
        assert callable(reporte.obtener_generador())
    with pytest.raises(KeyError):
        obtener_reporte("no_existe")
