"""Pestañas Nómina / Contabilidad: qué empresas y qué pasos se ven en cada una.

El paso 1 (servidor) es común: los dos sistemas viven en el mismo SQL Server. Del paso 2
en adelante cambia según la pestaña: sus empresas, sus tarjetas de reportes y, en
Contabilidad, el paso 3 solo dice que no aplica (así los pasos conservan su número).
"""

import tkinter as tk

from config import perfiles
from reportes.registro import AREA_CONTABILIDAD, AREA_NOMINA
from ui.tema import C

PESTANAS = [(AREA_NOMINA, "Nómina"), (AREA_CONTABILIDAD, "Contabilidad")]


class PestanasDeArea:
    """Parte de App; no se usa por separado."""

    def _construir_pestanas(self, padre):
        """Barra de pestañas: cada una es un texto con una raya debajo que se enciende al elegirla."""
        barra = tk.Frame(padre, bg=C["surface"])
        barra.pack(fill="x")
        self._pestanas = {}
        for area, texto in PESTANAS:
            marco = tk.Frame(barra, bg=C["surface"])
            marco.pack(side="left", padx=(16 if area == AREA_NOMINA else 0, 0))
            boton = tk.Button(marco, text=texto, command=lambda a=area: self._al_cambiar_area(a), bg=C["surface"],
                              activebackground=C["surface"], activeforeground=C["white"], relief="flat", bd=0,
                              cursor="hand2", font=("Segoe UI", 11, "bold"), padx=18, pady=6)
            boton.pack(fill="x")
            raya = tk.Frame(marco, height=3, bg=C["surface"])
            raya.pack(fill="x")
            self._pestanas[area] = (boton, raya)

    def _al_cambiar_area(self, area):
        """Clic en una pestaña: cambia lo visible y selecciona la última empresa usada en ella."""
        if area == self._area:
            return
        self._area = area
        self._mostrar_area()
        self._guardar_acceso_actual()
        # Antes de conectar no hay empresas que filtrar. Tampoco hay que tocar nada: invalidar el
        # contexto aquí descartaría la conexión que pueda estar en camino.
        if self._empresas_descubiertas:
            self._refrescar_combo_de_empresas(self._base_recordada_del_area())

    def _mostrar_area(self):
        """Pinta la pestaña activa y muestra sus departamentos, tarjetas y filtros."""
        for area, (boton, raya) in self._pestanas.items():
            activa = area == self._area
            boton.configure(fg=C["white"] if activa else C["text_dim"])
            raya.configure(bg=C["accent2"] if activa else C["surface"])
        es_contabilidad = self._area == AREA_CONTABILIDAD
        (self._marco_de_departamentos if es_contabilidad else self._nota_sin_departamentos).pack_forget()
        (self._nota_sin_departamentos if es_contabilidad else self._marco_de_departamentos).pack(fill="x")
        self._acomodar_tarjetas()
        self._set_reporte(self._reporte_inicial(), recordar=False)

    def _base_recordada_del_area(self):
        """Última empresa usada en la pestaña activa, solo si es del servidor que está escrito."""
        acceso = perfiles.obtener_ultimo_acceso()
        if acceso.get("servidor") != self.server_combo.get().strip():
            return None
        return acceso.get("base_contabilidad" if self._area == AREA_CONTABILIDAD else "base_de_datos")
