"""Logo por empresa: se guarda UNA copia dentro de la carpeta de la app.

Por qué se COPIA el archivo y no se recuerda su ruta original: si el usuario mueve,
renombra o borra el logo de su Escritorio, el reporte seguiría saliendo con logo.

Dónde vive la copia: carpeta `logos/` junto a profiles.json (si se usa la variable de
entorno CONTPAQI_PERFILES_RUTA para las pruebas, `logos/` queda junto a ESE archivo,
así las pruebas nunca ensucian la carpeta real). El nombre es `servidor_bd.ext`,
saneado; por eso no hace falta un campo "ruta_logo" en profiles.json: la ruta se
DEDUCE del nombre de la empresa (si el archivo existe, hay logo).

Este módulo no importa tkinter. Pillow se usa solo para comprobar que el archivo
sea una imagen de verdad (un .png renombrado desde un .txt no pasa).
"""

import os
import re

from config import perfiles

EXTENSIONES_PERMITIDAS = (".png", ".jpg", ".jpeg")
# Formatos que Pillow debe reportar para que la imagen cuente como válida.
FORMATOS_DE_IMAGEN_PERMITIDOS = ("PNG", "JPEG")
TAMANO_MAXIMO_EN_BYTES = 5 * 1024 * 1024
NOMBRE_CARPETA_LOGOS = "logos"


class LogoInvalidoError(ValueError):
    """El archivo elegido no sirve como logo (el mensaje ya viene en español claro para la GUI)."""


def carpeta_de_logos(ruta_perfiles=None) -> str:
    """Carpeta `logos/` junto a profiles.json (o junto al archivo de CONTPAQI_PERFILES_RUTA)."""
    carpeta_del_archivo = os.path.dirname(os.path.abspath(perfiles.ruta_archivo_perfiles(ruta_perfiles)))
    return os.path.join(carpeta_del_archivo, NOMBRE_CARPETA_LOGOS)


def _sanear_para_nombre_de_archivo(texto: str) -> str:
    """Letras, números, punto y guion; todo lo demás (\\ | : espacios) pasa a guion bajo."""
    return re.sub(r"[^A-Za-z0-9.\-]+", "_", texto).strip("_") or "sin_nombre"


def nombre_base_del_logo(servidor: str, base_de_datos: str) -> str:
    """'SERVER\\COMPAC' + 'ctECA' -> 'SERVER_COMPAC_ctECA' (sin extensión)."""
    return f"{_sanear_para_nombre_de_archivo(servidor)}_{_sanear_para_nombre_de_archivo(base_de_datos)}"


def _validar_extension(ruta_origen: str) -> str:
    extension = os.path.splitext(ruta_origen)[1].lower()
    if extension not in EXTENSIONES_PERMITIDAS:
        raise LogoInvalidoError("El logo debe ser un archivo PNG o JPG (.png, .jpg o .jpeg).")
    return extension


def _validar_tamano(ruta_origen: str):
    if os.path.getsize(ruta_origen) > TAMANO_MAXIMO_EN_BYTES:
        megas = TAMANO_MAXIMO_EN_BYTES // (1024 * 1024)
        raise LogoInvalidoError(f"El logo pesa demasiado (máximo {megas} MB). Usa una imagen más pequeña.")


def _validar_que_pillow_lo_abre(ruta_origen: str):
    """Abre y verifica la imagen; cualquier fallo se traduce a un mensaje entendible."""
    try:
        from PIL import Image
        with Image.open(ruta_origen) as imagen:
            formato = imagen.format
            imagen.verify()  # detecta archivos truncados o corruptos sin cargar todo en memoria
    except Exception:
        raise LogoInvalidoError("El archivo no es una imagen válida (está dañado o no es PNG/JPG).") from None
    if formato not in FORMATOS_DE_IMAGEN_PERMITIDOS:
        raise LogoInvalidoError("El archivo no es una imagen PNG o JPG, aunque tenga esa extensión.")


def _validar_logo(ruta_origen: str) -> str:
    """Todas las comprobaciones; devuelve la extensión (en minúsculas) si el logo sirve."""
    if not ruta_origen or not os.path.isfile(ruta_origen):
        raise LogoInvalidoError("No se encontró el archivo del logo.")
    extension = _validar_extension(ruta_origen)
    _validar_tamano(ruta_origen)
    _validar_que_pillow_lo_abre(ruta_origen)
    return extension


def _rutas_posibles_del_logo(servidor: str, base_de_datos: str, ruta_perfiles=None) -> list[str]:
    carpeta = carpeta_de_logos(ruta_perfiles)
    nombre_base = nombre_base_del_logo(servidor, base_de_datos)
    return [os.path.join(carpeta, nombre_base + extension) for extension in EXTENSIONES_PERMITIDAS]


def ruta_logo_de_empresa(servidor: str, base_de_datos: str, ruta_perfiles=None) -> str | None:
    """Ruta del logo guardado de ESA empresa; None si no tiene (o si el archivo ya no existe)."""
    for ruta in _rutas_posibles_del_logo(servidor, base_de_datos, ruta_perfiles):
        if os.path.isfile(ruta):
            return ruta
    return None


def quitar_logo_de_empresa(servidor: str, base_de_datos: str, ruta_perfiles=None) -> bool:
    """Borra la copia del logo (con cualquier extensión). True si había algo que borrar."""
    habia_logo = False
    for ruta in _rutas_posibles_del_logo(servidor, base_de_datos, ruta_perfiles):
        if os.path.isfile(ruta):
            os.remove(ruta)
            habia_logo = True
    return habia_logo


def guardar_logo_de_empresa(servidor: str, base_de_datos: str, ruta_origen: str, ruta_perfiles=None) -> str:
    """Valida el archivo, lo COPIA a `logos/` y devuelve la ruta de la copia.

    Si la empresa ya tenía un logo (aunque fuera de otra extensión) se reemplaza: así
    nunca quedan dos logos y `ruta_logo_de_empresa` no tiene que adivinar cuál usar.
    Lanza LogoInvalidoError si el archivo no sirve; en ese caso el logo anterior se conserva.
    """
    extension = _validar_logo(ruta_origen)
    carpeta = carpeta_de_logos(ruta_perfiles)
    os.makedirs(carpeta, exist_ok=True)
    # Los bytes se leen ANTES de borrar el logo anterior: si el usuario vuelve a elegir
    # justo la copia guardada, borrarla primero dejaría el origen sin archivo.
    with open(ruta_origen, "rb") as origen:
        contenido = origen.read()
    quitar_logo_de_empresa(servidor, base_de_datos, ruta_perfiles)
    ruta_destino = os.path.join(carpeta, nombre_base_del_logo(servidor, base_de_datos) + extension)
    with open(ruta_destino, "wb") as destino:
        destino.write(contenido)
    return ruta_destino
