"""
Memoria local de la app: último acceso y preferencias por empresa.

Todo vive en profiles.json (que NO se sube a git, ver .gitignore) y contiene
SOLO metadatos no secretos. La contraseña jamás pasa por aquí: para eso está
config/credenciales.py.

Forma del archivo:
{
  "version": 1,
  "ultimo_acceso": {"servidor": ..., "modo_auth": ..., "usuario_sql": ...,
                    "driver_odbc": ..., "base_de_datos": ..., "reporte": ...,
                    "area": ..., "base_contabilidad": ...},
  "empresas": {"SERVIDOR|bd": {"ultima_carpeta_guardado": ..., ...}}
}
"""

import json
import os

VERSION_ARCHIVO_PERFILES = 1
NOMBRE_ARCHIVO_PERFILES = "profiles.json"

# Variable de entorno para apuntar a otro archivo (pruebas, o quien quiera
# guardar su perfil en otra carpeta). Si no existe, se usa la carpeta datos/.
VARIABLE_ENTORNO_RUTA = "CONTPAQI_PERFILES_RUTA"

# Este archivo es app/config/perfiles.py: la raíz del proyecto está tres niveles arriba.
RAIZ_DEL_PROYECTO = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
# Todo lo local de esta máquina (memoria, logos, errores) va junto y fuera de git.
CARPETA_DE_DATOS = os.path.join(RAIZ_DEL_PROYECTO, "datos")


def ruta_archivo_perfiles(ruta=None):
    """Decide dónde vive profiles.json: parámetro > variable de entorno > carpeta datos/."""
    if ruta:
        return ruta
    desde_entorno = os.environ.get(VARIABLE_ENTORNO_RUTA)
    if desde_entorno:
        return desde_entorno
    return os.path.join(CARPETA_DE_DATOS, NOMBRE_ARCHIVO_PERFILES)


def _perfiles_vacios():
    """Estructura base de un profiles.json recién creado."""
    return {"version": VERSION_ARCHIVO_PERFILES, "ultimo_acceso": {}, "empresas": {}}


def _completar_estructura(datos):
    """Si al archivo le faltan secciones (o no es un diccionario), las repone sin tronar."""
    if not isinstance(datos, dict):
        return _perfiles_vacios()
    datos.setdefault("version", VERSION_ARCHIVO_PERFILES)
    if not isinstance(datos.get("ultimo_acceso"), dict):
        datos["ultimo_acceso"] = {}
    if not isinstance(datos.get("empresas"), dict):
        datos["empresas"] = {}
    return datos


def _apartar_archivo_corrupto(ruta_archivo):
    """Renombra el JSON dañado a .corrupto para no perderlo y poder empezar limpio."""
    ruta_corrupto = ruta_archivo + ".corrupto"
    try:
        os.replace(ruta_archivo, ruta_corrupto)
    except OSError:
        pass
    return ruta_corrupto


def cargar_perfiles_con_avisos(ruta=None):
    """
    Lee profiles.json y devuelve (perfiles, avisos).

    'avisos' es una lista de textos para el log de la GUI. Un JSON corrupto no
    truena la app: se aparta como profiles.json.corrupto y se empieza vacío.
    """
    ruta_archivo = ruta_archivo_perfiles(ruta)
    if not os.path.exists(ruta_archivo):
        return _perfiles_vacios(), []
    try:
        with open(ruta_archivo, "r", encoding="utf-8") as archivo:
            return _completar_estructura(json.load(archivo)), []
    except (ValueError, OSError):
        ruta_corrupto = _apartar_archivo_corrupto(ruta_archivo)
        aviso = f"profiles.json estaba dañado; se guardó como {os.path.basename(ruta_corrupto)} y se empieza con memoria vacía."
        return _perfiles_vacios(), [aviso]


def cargar_perfiles(ruta=None):
    """Igual que cargar_perfiles_con_avisos pero devolviendo solo los perfiles."""
    return cargar_perfiles_con_avisos(ruta)[0]


def _guardar_perfiles(perfiles, ruta=None):
    """
    Escritura atómica: se escribe a un .tmp y luego os.replace lo cambia de golpe.
    Así, si la app se cierra a media escritura, profiles.json nunca queda a medias.
    """
    ruta_archivo = ruta_archivo_perfiles(ruta)
    ruta_temporal = ruta_archivo + ".tmp"
    os.makedirs(os.path.dirname(os.path.abspath(ruta_archivo)), exist_ok=True)
    with open(ruta_temporal, "w", encoding="utf-8") as archivo:
        json.dump(perfiles, archivo, indent=2, ensure_ascii=False)
    os.replace(ruta_temporal, ruta_archivo)


def obtener_ultimo_acceso(ruta=None):
    """Devuelve el diccionario del último acceso ({} si nunca se ha guardado)."""
    return dict(cargar_perfiles(ruta)["ultimo_acceso"])


def guardar_ultimo_acceso(servidor, modo_auth, usuario_sql, driver_odbc,
                          base_de_datos="", reporte=None, ruta=None, area=None, base_contabilidad=None):
    """
    Guarda con qué servidor/usuario/driver/empresa se entró por última vez.

    La BD se reemplaza siempre (si cambió el servidor, la BD anterior ya no aplica).
    El reporte, en cambio, se conserva si no se manda uno nuevo.
    'base_de_datos' es la de Nóminas; la de Contabilidad se recuerda aparte y, igual que la
    pestaña ('area'), se conserva si no se manda (la empresa, solo si el servidor es el mismo).
    """
    perfiles = cargar_perfiles(ruta)
    anterior = perfiles["ultimo_acceso"]
    perfiles["ultimo_acceso"] = {
        "servidor": servidor,
        "modo_auth": modo_auth,
        "usuario_sql": usuario_sql,
        "driver_odbc": driver_odbc,
        "base_de_datos": base_de_datos,
        "reporte": reporte if reporte is not None else anterior.get("reporte"),
    }
    if base_contabilidad is None and anterior.get("servidor") == servidor:
        base_contabilidad = anterior.get("base_contabilidad")
    opcionales = {"area": area or anterior.get("area"), "base_contabilidad": base_contabilidad}
    perfiles["ultimo_acceso"].update({clave: valor for clave, valor in opcionales.items() if valor})
    _guardar_perfiles(perfiles, ruta)


def clave_empresa(servidor, base_de_datos):
    """Llave de la memoria por empresa. Servidor y BD juntos: nunca se mezclan empresas."""
    return f"{servidor}|{base_de_datos}"


def obtener_memoria_empresa(servidor, base_de_datos, ruta=None):
    """Devuelve la memoria de ESA empresa ({} si no hay nada guardado)."""
    empresas = cargar_perfiles(ruta)["empresas"]
    return dict(empresas.get(clave_empresa(servidor, base_de_datos), {}))


def guardar_memoria_empresa(servidor, base_de_datos, ruta=None, **campos):
    """Agrega o actualiza campos (carpeta, departamentos, tasa...) solo de esa empresa."""
    perfiles = cargar_perfiles(ruta)
    clave = clave_empresa(servidor, base_de_datos)
    memoria = perfiles["empresas"].setdefault(clave, {})
    memoria.update(campos)
    _guardar_perfiles(perfiles, ruta)


def _carpetas_de_respaldo():
    """Documentos y Escritorio del usuario (con nombre en inglés o español), en ese orden."""
    casa = os.path.expanduser("~")
    return [
        ("Documentos", [os.path.join(casa, "Documents"), os.path.join(casa, "Documentos")]),
        ("el Escritorio", [os.path.join(casa, "Desktop"), os.path.join(casa, "Escritorio")]),
    ]


def carpeta_sugerida(servidor, base_de_datos, ruta=None):
    """
    Carpeta donde proponer guardar el reporte. Devuelve (carpeta, mensaje_para_log).

    Cascada: carpeta recordada de la empresa -> Documentos -> Escritorio -> directorio
    actual. El mensaje es None si se usó la carpeta recordada o si no había ninguna
    recordada; solo habla cuando la recordada YA NO existe (USB, unidad de red...).
    """
    recordada = obtener_memoria_empresa(servidor, base_de_datos, ruta).get("ultima_carpeta_guardado")
    if recordada and os.path.isdir(recordada):
        return recordada, None

    nombre_elegido, carpeta_elegida = "el directorio actual", os.getcwd()
    for nombre, candidatas in _carpetas_de_respaldo():
        existente = next((c for c in candidatas if os.path.isdir(c)), None)
        if existente:
            nombre_elegido, carpeta_elegida = nombre, existente
            break

    if not recordada:
        return carpeta_elegida, None
    return carpeta_elegida, f"La carpeta recordada ya no está disponible; usando {nombre_elegido}."
