"""Pruebas de la cobertura de periodos (un periodo, rango, mes o ejercicio a la fecha). Sin BD."""
import datetime

import pandas as pd
import pytest

from reportes.datasets import cobertura as modulo_cobertura
from reportes.datasets.cobertura import (
    CRITERIO_MES_CONTPAQI, CRITERIO_PROPORCIONAL, etiqueta_de_archivo_de_mes, resolver_cobertura_en_periodos)


def _periodos_semanales(cantidad: int = 14) -> pd.DataFrame:
    """Semanas sáb-vie desde el 26/sep/2026: No. 39 (26/sep-02/oct) ... No. 52. Ids 100 + posición."""
    inicio_base = datetime.date(2026, 9, 26)
    filas = []
    for i in range(cantidad):
        inicio = inicio_base + datetime.timedelta(days=7 * i)
        filas.append({"IdPeriodo": 100 + i, "IdTipoPeriodo": 1, "NombreTipoPeriodo": "Semanal", "Numero": 39 + i,
                      "Ejercicio": 2026, "Mes": inicio.month, "FechaInicio": pd.Timestamp(inicio),
                      "FechaFin": pd.Timestamp(inicio + datetime.timedelta(days=6))})
    return pd.DataFrame(filas)


def _id_del_periodo(numero: int) -> int:
    return 100 + (numero - 39)


def test_un_periodo_describe_y_etiqueta():
    resultado = resolver_cobertura_en_periodos(
        _periodos_semanales(), {"cobertura": "periodo", "id_periodo": _id_del_periodo(48)})
    assert resultado.ids_periodo == [_id_del_periodo(48)]
    assert resultado.descripcion == "Periodo 48 · 28/Nov/2026 al 04/Dic/2026"
    assert resultado.etiqueta_archivo == "Semanal 48-2026"


def test_sin_clave_cobertura_se_asume_un_periodo():
    resultado = resolver_cobertura_en_periodos(_periodos_semanales(), {"id_periodo": _id_del_periodo(40)})
    assert resultado.ids_periodo == [_id_del_periodo(40)]


def test_rango_de_periodos_44_a_48():
    resultado = resolver_cobertura_en_periodos(
        _periodos_semanales(),
        {"cobertura": "rango", "id_periodo": _id_del_periodo(44), "id_periodo_hasta": _id_del_periodo(48)})
    assert resultado.ids_periodo == [_id_del_periodo(n) for n in range(44, 49)]
    assert resultado.descripcion == "Periodos 44–48 · 31/Oct/2026 al 04/Dic/2026"
    assert resultado.etiqueta_archivo == "Semanal 44-48-2026"
    assert list(resultado.df_periodos["Numero"]) == [44, 45, 46, 47, 48]


def test_rango_de_un_solo_periodo_se_comporta_como_un_periodo():
    resultado = resolver_cobertura_en_periodos(
        _periodos_semanales(),
        {"cobertura": "rango", "id_periodo": _id_del_periodo(45), "id_periodo_hasta": _id_del_periodo(45)})
    assert resultado.etiqueta_archivo == "Semanal 45-2026"
    assert resultado.descripcion.startswith("Periodo 45 ·")


def test_rango_invertido_da_mensaje_claro():
    with pytest.raises(ValueError, match="al revés.*No. 48.*No. 44"):
        resolver_cobertura_en_periodos(
            _periodos_semanales(),
            {"cobertura": "rango", "id_periodo": _id_del_periodo(48), "id_periodo_hasta": _id_del_periodo(44)})


def test_rango_sin_hasta_pide_el_dato():
    with pytest.raises(ValueError, match="periodo final"):
        resolver_cobertura_en_periodos(_periodos_semanales(), {"cobertura": "rango", "id_periodo": 100})


def test_periodo_que_no_existe_da_mensaje_claro():
    with pytest.raises(ValueError, match="id 999 no existe"):
        resolver_cobertura_en_periodos(_periodos_semanales(), {"cobertura": "periodo", "id_periodo": 999})


def test_periodo_sin_elegir_pide_el_dato():
    with pytest.raises(ValueError, match="Falta elegir el periodo"):
        resolver_cobertura_en_periodos(_periodos_semanales(), {"cobertura": "periodo"})


def test_cobertura_desconocida():
    with pytest.raises(ValueError, match="Cobertura desconocida"):
        resolver_cobertura_en_periodos(_periodos_semanales(), {"cobertura": "trimestre"})


def test_mes_por_fecha_fin_noviembre_son_4_periodos():
    resultado = resolver_cobertura_en_periodos(
        _periodos_semanales(), {"cobertura": "mes", "ejercicio": 2026, "mes": 11})
    # Terminan en noviembre: 44 (06/nov), 45, 46 y 47 (27/nov). El 48 termina el 04/dic: no entra.
    assert list(resultado.df_periodos["Numero"]) == [44, 45, 46, 47]
    assert resultado.etiqueta_archivo == "Semanal Noviembre 2026"
    assert resultado.descripcion == "Noviembre 2026 · Periodos 44–47 · 31/Oct/2026 al 27/Nov/2026"


def test_mes_proporcional_incluye_los_que_tocan_el_mes_y_avisa():
    resultado = resolver_cobertura_en_periodos(
        _periodos_semanales(),
        {"cobertura": "mes", "ejercicio": 2026, "mes": 11, "criterio_mes": CRITERIO_PROPORCIONAL})
    assert list(resultado.df_periodos["Numero"]) == [44, 45, 46, 47, 48]
    assert any("COMPLETOS" in aviso for aviso in resultado.advertencias)


def test_mes_con_criterio_de_contpaqi_sin_columna_mes_avisa():
    periodos = _periodos_semanales()
    periodos["Mes"] = None
    with pytest.raises(ValueError, match="columna 'mes'"):
        resolver_cobertura_en_periodos(
            periodos, {"cobertura": "mes", "ejercicio": 2026, "mes": 11, "criterio_mes": CRITERIO_MES_CONTPAQI})


def test_mes_sin_periodos_da_mensaje_claro():
    with pytest.raises(ValueError, match="No hay periodos Semanal en Febrero 2026"):
        resolver_cobertura_en_periodos(_periodos_semanales(), {"cobertura": "mes", "ejercicio": 2026, "mes": 2})


def test_mes_fuera_de_rango():
    with pytest.raises(ValueError, match="entre 1 y 12"):
        resolver_cobertura_en_periodos(_periodos_semanales(), {"cobertura": "mes", "ejercicio": 2026, "mes": 13})


def test_ejercicio_a_la_fecha_va_del_primer_periodo_al_de_corte():
    resultado = resolver_cobertura_en_periodos(
        _periodos_semanales(), {"cobertura": "ejercicio", "id_periodo": _id_del_periodo(41)})
    assert list(resultado.df_periodos["Numero"]) == [39, 40, 41]
    assert resultado.etiqueta_archivo == "Semanal Acumulado 39-41-2026"


def test_ejercicio_a_la_fecha_sin_corte_usa_hoy():
    resultado = resolver_cobertura_en_periodos(
        _periodos_semanales(), {"cobertura": "ejercicio"}, hoy=datetime.date(2026, 10, 10))
    assert list(resultado.df_periodos["Numero"]) == [39, 40, 41]  # el 41 inicia el 10/oct


def test_etiqueta_de_archivo_de_mes_y_limpieza_de_caracteres_prohibidos():
    assert etiqueta_de_archivo_de_mes("Semanal", 2026, 11) == "Semanal Noviembre 2026"
    assert etiqueta_de_archivo_de_mes("Quin/cenal: A", 2026, 1) == "Quincenal A Enero 2026"


def test_periodos_que_cruzan_de_ejercicio_se_listan_con_comas():
    periodos = pd.DataFrame([
        {"IdPeriodo": 1, "IdTipoPeriodo": 1, "NombreTipoPeriodo": "Semanal", "Numero": 52, "Ejercicio": 2026,
         "Mes": 12, "FechaInicio": pd.Timestamp("2026-12-19"), "FechaFin": pd.Timestamp("2026-12-25")},
        {"IdPeriodo": 2, "IdTipoPeriodo": 1, "NombreTipoPeriodo": "Semanal", "Numero": 1, "Ejercicio": 2027,
         "Mes": 1, "FechaInicio": pd.Timestamp("2026-12-26"), "FechaFin": pd.Timestamp("2027-01-01")}])
    resultado = resolver_cobertura_en_periodos(periodos, {"cobertura": "mes", "ejercicio": 2026, "mes": 12,
                                                          "criterio_mes": CRITERIO_PROPORCIONAL})
    assert resultado.descripcion == "Diciembre 2026 · Periodos 52, 1 · 19/Dic/2026 al 01/Ene/2027"


def test_consulta_deduce_tipo_y_ejercicio_del_periodo(monkeypatch):
    """Quien solo conoce id_periodo (como la primera iteración) no necesita decir tipo ni año."""
    periodos = _periodos_semanales()
    llamadas = {}
    monkeypatch.setattr(modulo_cobertura, "leer_periodo_por_id",
                        lambda con, esq, id_periodo: {"IdTipoPeriodo": 1, "Ejercicio": 2026})
    monkeypatch.setattr(modulo_cobertura, "consultar_periodos",
                        lambda con, esq, tipo, ejercicio: llamadas.update(tipo=tipo, ejercicio=ejercicio) or periodos)
    monkeypatch.setattr(modulo_cobertura, "consultar_tipos_periodo",
                        lambda con, esq: pd.DataFrame({"Id": [1], "Nombre": ["Semanal"]}))
    resultado = modulo_cobertura.resolver_periodos_de_cobertura_con_conexion(
        None, None, {"id_periodo": _id_del_periodo(48)})
    assert llamadas == {"tipo": 1, "ejercicio": 2026}
    assert resultado.etiqueta_archivo == "Semanal 48-2026"


def test_consulta_sin_tipo_ni_periodo_pide_el_dato(monkeypatch):
    with pytest.raises(ValueError, match="tipo de periodo"):
        modulo_cobertura.resolver_periodos_de_cobertura_con_conexion(None, None, {"cobertura": "rango"})


def test_sin_memoria_se_propone_el_tipo_con_mas_periodos():
    from reportes.catalogos_nomina import posicion_del_tipo_por_omision

    tipos = pd.DataFrame({"Id": [1, 2], "Nombre": ["Periodo Extraordinario", "Quincenal"], "Periodos": [0, 48]})
    assert posicion_del_tipo_por_omision(tipos) == 1
    assert posicion_del_tipo_por_omision(tipos.drop(columns=["Periodos"])) == 0
