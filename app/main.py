"""Punto de entrada de la aplicación: lo abre Reporteador.vbs (o `python app\\main.py`).

Al ejecutar este archivo, Python pone la carpeta app/ en la ruta de búsqueda; por eso
los paquetes se importan directo (`from reportes...`, `from ui...`).
"""

import datetime
import os
import sys
import tkinter as tk
from tkinter import messagebox

from config import perfiles
from ui.ventana import App

ARCHIVO_DE_ERRORES = os.path.join(perfiles.CARPETA_DE_DATOS, "error_log.txt")


def _registrar_error_fatal(tipo_error, error, traza):
    """Guarda en error_log.txt un error que tumbaría la app y avisa con un cuadro de dialogo.

    Por qué existe: la app se abre con pythonw.exe (sin consola, ver Reporteador.vbs). Sin
    consola, un error al arrancar no se vería en ningún lado y la ventana simplemente no
    abriría. Así el usuario recibe un mensaje y el error queda guardado para revisarlo.
    """
    import traceback
    texto = "".join(traceback.format_exception(tipo_error, error, traza))
    try:
        os.makedirs(perfiles.CARPETA_DE_DATOS, exist_ok=True)
        with open(ARCHIVO_DE_ERRORES, "a", encoding="utf-8") as archivo:
            archivo.write(f"--- {datetime.datetime.now():%Y-%m-%d %H:%M:%S} ---\n{texto}\n")
    except OSError:
        pass  # carpeta sin permiso de escritura: al menos se muestra el aviso
    try:
        messagebox.showerror(
            "Error inesperado",
            f"La aplicacion tuvo un error:\n\n{error}\n\nEl detalle quedo guardado en:\n{ARCHIVO_DE_ERRORES}")
    except Exception:
        pass


def abrir_aplicacion():
    sys.excepthook = _registrar_error_fatal  # cubre errores al arrancar y en la ventana principal
    root = tk.Tk()
    root.report_callback_exception = _registrar_error_fatal  # errores dentro de botones y eventos
    App(root)
    root.mainloop()


if __name__ == "__main__":
    abrir_aplicacion()
