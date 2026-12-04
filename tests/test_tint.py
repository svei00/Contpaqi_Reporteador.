import pytest

from exportacion.tint import tint


def test_ejemplo_verificado_dorado_del_handoff():
    assert tint("#99763c", 0.88) == "#F3EFE8"


def test_ejemplo_verificado_azul_gris_del_handoff():
    assert tint("#3d425f", 0.88) == "#E8E8EC"


def test_cero_deja_igual_y_uno_da_blanco():
    assert tint("#3182DF", 0) == "#3182DF"
    assert tint("#3182DF", 1) == "#FFFFFF"


def test_sin_almohadilla_para_openpyxl():
    assert tint("99763c", 0.88, con_almohadilla=False) == "F3EFE8"


def test_valores_invalidos_lanzan_error():
    with pytest.raises(ValueError):
        tint("#12345", 0.5)
    with pytest.raises(ValueError):
        tint("#112233", 1.5)
