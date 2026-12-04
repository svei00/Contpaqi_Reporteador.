"""
Contraseñas de SQL Server en el Administrador de credenciales de Windows (vía keyring).

REGLA DURA: la contraseña NUNCA se escribe a disco en claro. Si no hay un almacén
seguro (keyring ausente o con backend "fail"/"null"/texto plano) se trabaja "solo
memoria": un diccionario que vive mientras la app está abierta y se pierde al cerrar.
"""

NOMBRE_SERVICIO = "contpaqi_reporteador"

# Contraseñas DEFAULT reales de ContpaqI (el instalador las pone). Se quitaron las
# genéricas (123456, admin, root...) porque no aportan y hacían ver la app como
# herramienta de ataque. El "" es "(en blanco)".
CONTRASENAS_DEFAULT_CONTPAQI = [
    "Compac1", "COMPAC1", "compac", "Contpaqi1", "contpaqi", "CONTPAQI1", "",
]

# Modo "solo memoria": se llena únicamente si no hay almacén seguro.
_contrasenas_en_memoria = {}

# Fragmentos de nombre de backend que NO son seguros o no sirven.
_BACKENDS_NO_SEGUROS = ("fail", "null", "plaintext")


def _importar_keyring():
    """Importa keyring o devuelve None si no está instalado (así la app sigue viva)."""
    try:
        import keyring
        return keyring
    except Exception:
        return None


def _backend_es_seguro(backend):
    """Un backend es seguro si su clase no es fail/null/plaintext (y, si es un encadenador, alguno de sus hijos sí)."""
    nombre = f"{type(backend).__module__}.{type(backend).__name__}".lower()
    if any(fragmento in nombre for fragmento in _BACKENDS_NO_SEGUROS):
        return False
    hijos = getattr(backend, "backends", None)
    if hijos is not None:
        # El "Chainer" de keyring agrupa varios backends: basta con que uno sirva.
        return any(_backend_es_seguro(hijo) for hijo in hijos)
    return True


def hay_almacen_seguro():
    """True si existe un backend de keyring real (en Windows: el Credential Manager)."""
    keyring = _importar_keyring()
    if keyring is None:
        return False
    try:
        return _backend_es_seguro(keyring.get_keyring())
    except Exception:
        return False


def _nombre_de_usuario_en_almacen(servidor, usuario):
    """Etiqueta con la que se archiva la clave: separa servidores y usuarios distintos."""
    return f"{servidor}|{usuario}"


def guardar_password(servidor, usuario, password):
    """
    Guarda la contraseña. Devuelve True si quedó en el almacén seguro; False si
    solo quedó en memoria (sin almacén, o el almacén falló).
    """
    llave = _nombre_de_usuario_en_almacen(servidor, usuario)
    if hay_almacen_seguro():
        try:
            _importar_keyring().set_password(NOMBRE_SERVICIO, llave, password)
            return True
        except Exception:
            pass  # si el almacén falla, se cae a memoria; NUNCA a un archivo.
    _contrasenas_en_memoria[llave] = password
    return False


def leer_password(servidor, usuario):
    """Devuelve la contraseña guardada o None. No lanza excepción si el almacén falla."""
    llave = _nombre_de_usuario_en_almacen(servidor, usuario)
    if hay_almacen_seguro():
        try:
            guardada = _importar_keyring().get_password(NOMBRE_SERVICIO, llave)
            if guardada is not None:
                return guardada
        except Exception:
            pass
    return _contrasenas_en_memoria.get(llave)


def olvidar_password(servidor, usuario):
    """Borra la contraseña del almacén seguro y de la memoria. Si no existía, no pasa nada."""
    llave = _nombre_de_usuario_en_almacen(servidor, usuario)
    _contrasenas_en_memoria.pop(llave, None)
    if hay_almacen_seguro():
        try:
            _importar_keyring().delete_password(NOMBRE_SERVICIO, llave)
        except Exception:
            pass
