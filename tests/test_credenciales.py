"""
Pruebas de config/credenciales.py con un keyring FALSO en memoria.
Nunca se escribe en el Administrador de credenciales real.
"""
import pytest

from config import credenciales


class _ErrorDeAlmacen(Exception):
    pass


class _BackendSeguroFalso:
    """Se hace pasar por un backend real (el nombre de la clase no es fail/null/plaintext)."""
    pass


class _KeyringFalso:
    def __init__(self, backend):
        self._backend = backend
        self.datos = {}

    def get_keyring(self):
        return self._backend

    def set_password(self, servicio, usuario, password):
        self.datos[(servicio, usuario)] = password

    def get_password(self, servicio, usuario):
        return self.datos.get((servicio, usuario))

    def delete_password(self, servicio, usuario):
        if (servicio, usuario) not in self.datos:
            raise _ErrorDeAlmacen("no existe")
        del self.datos[(servicio, usuario)]


@pytest.fixture(autouse=True)
def memoria_limpia():
    credenciales._contrasenas_en_memoria.clear()
    yield
    credenciales._contrasenas_en_memoria.clear()


@pytest.fixture
def keyring_falso(monkeypatch):
    falso = _KeyringFalso(_BackendSeguroFalso())
    monkeypatch.setattr(credenciales, "_importar_keyring", lambda: falso)
    return falso


@pytest.fixture
def sin_keyring(monkeypatch):
    monkeypatch.setattr(credenciales, "_importar_keyring", lambda: None)


def test_lista_default_recortada():
    assert credenciales.CONTRASENAS_DEFAULT_CONTPAQI == [
        "Compac1", "COMPAC1", "compac", "Contpaqi1", "contpaqi", "CONTPAQI1", "",
    ]
    for generica in ("123456", "admin", "root", "sa"):
        assert generica not in credenciales.CONTRASENAS_DEFAULT_CONTPAQI


def test_guardar_leer_y_olvidar_con_almacen_seguro(keyring_falso):
    assert credenciales.hay_almacen_seguro() is True
    assert credenciales.guardar_password("SRV", "sa", "secreta") is True
    assert keyring_falso.datos[("contpaqi_reporteador", "SRV|sa")] == "secreta"
    assert credenciales.leer_password("SRV", "sa") == "secreta"
    credenciales.olvidar_password("SRV", "sa")
    assert credenciales.leer_password("SRV", "sa") is None


def test_olvidar_algo_inexistente_no_truena(keyring_falso):
    credenciales.olvidar_password("SRV", "nadie")


def test_servidores_distintos_no_se_mezclan(keyring_falso):
    credenciales.guardar_password("A", "sa", "uno")
    credenciales.guardar_password("B", "sa", "dos")
    assert credenciales.leer_password("A", "sa") == "uno"
    assert credenciales.leer_password("B", "sa") == "dos"


def test_sin_keyring_instalado_usa_solo_memoria(sin_keyring):
    assert credenciales.hay_almacen_seguro() is False
    assert credenciales.guardar_password("SRV", "sa", "temporal") is False
    assert credenciales.leer_password("SRV", "sa") == "temporal"
    credenciales.olvidar_password("SRV", "sa")
    assert credenciales.leer_password("SRV", "sa") is None


@pytest.mark.parametrize("nombre_clase", ["Keyring", "NullKeyring", "PlaintextKeyring"])
def test_backend_fail_null_o_plaintext_no_es_seguro(monkeypatch, nombre_clase):
    modulo = {"Keyring": "keyring.backends.fail", "NullKeyring": "keyring.backends.null",
              "PlaintextKeyring": "keyrings.alt.file"}[nombre_clase]
    clase = type(nombre_clase, (), {"__module__": modulo})
    falso = _KeyringFalso(clase())
    monkeypatch.setattr(credenciales, "_importar_keyring", lambda: falso)
    assert credenciales.hay_almacen_seguro() is False
    assert credenciales.guardar_password("S", "u", "x") is False
    assert falso.datos == {}  # jamás llegó al almacén inseguro


def test_encadenador_sin_hijos_viables_no_es_seguro(monkeypatch):
    clase = type("ChainerBackend", (), {"__module__": "keyring.backends.chainer", "backends": []})
    falso = _KeyringFalso(clase())
    monkeypatch.setattr(credenciales, "_importar_keyring", lambda: falso)
    assert credenciales.hay_almacen_seguro() is False


def test_si_el_almacen_falla_al_guardar_cae_a_memoria(keyring_falso, monkeypatch):
    def _explota(*args):
        raise _ErrorDeAlmacen("boom")
    monkeypatch.setattr(keyring_falso, "set_password", _explota)
    assert credenciales.guardar_password("S", "u", "x") is False
    assert credenciales.leer_password("S", "u") == "x"


def test_contrasena_en_blanco_se_distingue_de_ausente(keyring_falso):
    credenciales.guardar_password("S", "sa", "")
    assert credenciales.leer_password("S", "sa") == ""
    assert credenciales.leer_password("S", "otro") is None
