"""El total de IMSS y su desglose "en especie" nunca se suman a la vez (sin base de datos)."""

import pandas as pd

from reportes.datasets.neto_empleados import calcular_neto_por_empleado
from reportes.datasets.rubros_obligaciones import extraer_obligaciones, usar_el_desglose
from reportes.predefinidos.lista_de_raya import clasificar_conceptos

# id, tipo, descripción, en especie, fórmula, importe
CONCEPTOS = [
    (1, "P", "Sueldo", False, "", 1000.0),
    (5, "D", "Ret. Inv. Y Vida", True, "CuotaObreroInvalidezYVida5", 10.0),
    (6, "D", "Ret. Cesantia", True, "CuotaObreroCesantia6", 20.0),
    (11, "D", "Ret. Enf. y Mat. obrero", True, "CuotaObreroEG1 + CuotaObreroEG4", 15.0),
    (52, "D", "I.M.S.S.", False,
     "CuotaObreroEG1 + CuotaObreroEG4 + CuotaObreroInvalidezYVida5 + CuotaObreroCesantia6", 45.0),
    (105, "O", "Invalidez y Vida", True, "CuotaPatronInvalidezyVida5", 30.0),
    (106, "O", "Cesantia y Vejez", True, "CuotaPatronCesantia6", 50.0),
    (107, "O", "Enf. y Mat. Patron", True, "CuotaPatronEG1 + CuotaPatronEG2", 70.0),
    (196, "O", "I.M.S.S. empresa", False,
     "CuotaPatronEG1 + CuotaPatronEG2 + CuotaPatronInvalidezyVida5 + CuotaPatronCesantia6", 150.0),
    (193, "O", "Riesgo de trabajo (9)", False, "CuotaRT9", 5.0),
]


def _movimientos(**cambios) -> pd.DataFrame:
    filas = [{"IdPeriodo": 1, "IdEmpleado": 7, "IdConcepto": i, "NumeroConcepto": i, "TipoConcepto": t,
              "DescripcionConcepto": d, "Valor": 0.0, "Importe": cambios.get(f"c{i}", importe),
              "EnEspecie": especie, "Formula": formula}
             for i, t, d, especie, formula, importe in CONCEPTOS]
    return pd.DataFrame(filas)


def _por_rubro(obligaciones: pd.DataFrame) -> dict:
    return obligaciones.groupby(["Rubro", "Origen"])["Importe"].sum().to_dict()


def test_el_neto_resta_el_imss_una_sola_vez():
    neto = calcular_neto_por_empleado(_movimientos()).iloc[0]
    assert (neto.Deducciones, neto.Neto, neto.Obligaciones) == (45.0, 955.0, 155.0)

    clasificados = clasificar_conceptos(_movimientos())
    assert [c.numero for c in clasificados.deducciones] == [52]
    assert [c.numero for c in clasificados.informativos] == [5, 6, 11]
    assert [c.numero for c in clasificados.obligaciones] == [193, 196]


def test_las_obligaciones_usan_el_desglose_y_separan_cesantia():
    movimientos, avisos = usar_el_desglose(_movimientos())
    assert avisos == []
    assert _por_rubro(extraer_obligaciones(movimientos)) == {
        ("IMSS", "Patrón"): 105.0, ("IMSS", "Trabajador"): 25.0,
        ("RCV / Infonavit", "Patrón"): 50.0, ("RCV / Infonavit", "Trabajador"): 20.0}


def test_si_el_desglose_no_suma_el_total_se_usa_el_total():
    movimientos, avisos = usar_el_desglose(_movimientos(c196=160.0))
    assert len(avisos) == 1 and "I.M.S.S. empresa" in avisos[0]
    assert _por_rubro(extraer_obligaciones(movimientos))[("IMSS", "Patrón")] == 165.0
    assert ("RCV / Infonavit", "Patrón") not in _por_rubro(extraer_obligaciones(movimientos))


def test_sin_las_columnas_del_catalogo_no_cambia_nada():
    sin_columnas = _movimientos().drop(columns=["EnEspecie", "Formula"])
    movimientos, avisos = usar_el_desglose(sin_columnas)
    assert movimientos is sin_columnas and avisos == []
