"""Ejecutar SQL parametrizado y devolver un DataFrame."""

import warnings

import pandas as pd

# Pandas lanza alertas cuando no usamos SQLAlchemy.
# Como usamos pyodbc de manera directa por eficiencia, silenciamos estos mensajes.
warnings.filterwarnings('ignore', message='.*SQLAlchemy.*')
warnings.filterwarnings('ignore', message='.*DBAPI2.*')


def ejecutar_consulta(conexion, sql: str, parametros: list | tuple | None = None) -> pd.DataFrame:
    """Corre `sql` con parámetros `?` y devuelve el resultado como DataFrame.

    Los VALORES (ids, fechas, años) siempre viajan en `parametros`; en `sql`
    solo deben ir nombres de tabla/columna que salieron de la introspección.
    """
    with warnings.catch_warnings():
        warnings.simplefilter('ignore', UserWarning)
        return pd.read_sql(sql, conexion, params=list(parametros) if parametros else None)


def construir_marcadores_in(cantidad: int) -> str:
    """'?,?,?' para armar IN (...) con parámetros en vez de pegar los ids al texto."""
    if cantidad < 1:
        raise ValueError("Un IN necesita al menos un valor")
    return ",".join("?" * cantidad)


def limpiar_texto_de_serie(series: pd.Series) -> pd.Series:
    """Limpia los datos, previniendo que Pandas agregue decimales (.0) a los textos.

    (Antes se llamaba safe_str en el monolito.) Una columna de números guardados como
    texto, con algún NULL, llega como float y "123" se vuelve "123.0": aquí se quita
    ese ".0" final y los espacios sobrantes. Hoy ningún reporte la necesita, pero se
    conserva por si un dataset futuro lee códigos o NSS de columnas mixtas.
    """
    return series.fillna('').astype(str).str.replace(r'\.0$', '', regex=True).str.strip()
