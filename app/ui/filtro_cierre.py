"""Panel del paquete de cierre: mes, empresa de Nóminas, cuenta del auxiliar y carpeta del cliente.

La empresa de Contabilidad es la del paso 2; aquí se elige su pareja de Nóminas, que se recuerda.
"""

import os
import re
import tkinter as tk
from tkinter import filedialog

from acceso_datos.introspeccion import TIPO_NOMINAS
from config import perfiles
from reportes.catalogos_nomina import NOMBRES_MESES
from reportes.datasets.auxiliar import es_cuenta_completa
from reportes.predefinidos.paquete_de_cierre import CUENTA_DE_CIERRE
from ui.constantes import OpcionesInvalidasError
from ui.tema import C


# "S.A. de C.V.", "S. de R.L.", "S.C."...: Contabilidad suele guardar el régimen y Nóminas no.
REGIMEN_AL_FINAL = re.compile(r"[\s,]+(s\.?\s*a\.?\s*(p\.?\s*i\.?|s\.?)?|s\.?\s*de\s*r\.?\s*l\.?|s\.?\s*c\.?|a\.?\s*c\.?)"
                              r"(\s*de\s*c\.?\s*v\.?)?[\s.]*$")


def nombre_comparable(texto: str) -> str:
    """El nombre de la empresa sin régimen, espacios ni signos, para reconocer a su pareja."""
    return re.sub(r"[^0-9a-z]", "", REGIMEN_AL_FINAL.sub("", str(texto).lower()))


class FiltroCierre:
    """Parte de App; no se usa por separado."""

    def _construir_panel_cierre(self, padre):
        panel = tk.Frame(padre, bg=C["card"])
        self._nominas_del_cierre = {}   # texto del combo -> base de datos
        # Por omisión el mes anterior: se cierra el mes ya terminado.
        ejercicio, mes = self._mes_anterior_al_actual()
        self._crear_etiqueta_de_filtro(panel, "Ejercicio:", 0)
        self.cierre_ejercicio_combo = self._crear_combo_de_filtro(
            panel, 0, self._update_default_filename, ancho=12, valores=[str(ejercicio), str(ejercicio - 1)])
        self.cierre_ejercicio_combo.set(str(ejercicio))
        self._crear_etiqueta_de_filtro(panel, "Mes que se cierra:", 1)
        self.cierre_mes_combo = self._crear_combo_de_filtro(
            panel, 1, self._update_default_filename, ancho=16, valores=NOMBRES_MESES)
        self.cierre_mes_combo.current(mes - 1)

        self._crear_etiqueta_de_filtro(panel, "Empresa de Nóminas:", 2)
        self.cierre_nomina_combo = self._crear_combo_de_filtro(panel, 2, lambda: None, ancho=62, valores=[])
        self._crear_etiqueta_de_filtro(panel, "Auxiliar de la cuenta:", 3)
        self._cierre_cuenta_var = tk.StringVar(value=CUENTA_DE_CIERRE)
        self._crear_entrada_de_filtro(panel, 14, self._cierre_cuenta_var).grid(row=3, column=1, sticky="w", pady=3)

        self._crear_etiqueta_de_filtro(panel, "Carpeta del cliente:", 4)
        fila = tk.Frame(panel, bg=C["card"])
        fila.grid(row=4, column=1, sticky="w", pady=3)
        self._cierre_carpeta_var = self._crear_variable_que_define_el_nombre("")
        self._crear_entrada_de_filtro(fila, 46, self._cierre_carpeta_var).pack(side="left")
        self._mk_btn(fila, "\U0001f4c1 Examinar", self._elegir_carpeta_de_cierre, "ghost").pack(side="left", padx=(6, 0))
        self._crear_nota_de_filtro(
            panel, "Dentro se usa la carpeta del mes (11. Noviembre). La balanza es la del mes anterior;\n"
                   "el ISN, la lista de raya y las obligaciones, las del mes.", 5)
        return panel

    def _elegir_carpeta_de_cierre(self):
        carpeta = filedialog.askdirectory(title="Carpeta del cliente (la que tiene las carpetas de cada mes)",
                                          initialdir=self._cierre_carpeta_var.get() or None)
        if carpeta:
            self._cierre_carpeta_var.set(os.path.normpath(carpeta))

    def _periodo_de_cierre_elegido(self):
        """(ejercicio, mes) de los combos."""
        return int(self.cierre_ejercicio_combo.get()), max(self.cierre_mes_combo.current(), 0) + 1

    def _cargar_datos_de_cierre(self):
        """Empresa contable elegida: repone su pareja de Nóminas, su cuenta y su carpeta."""
        servidor, base_de_datos = self.server_combo.get().strip(), self._obtener_base_de_datos_elegida()
        memoria = perfiles.obtener_memoria_empresa(servidor, base_de_datos)
        nominas = [e for e in self._empresas_descubiertas if e.tipo_sistema == TIPO_NOMINAS]
        self._nominas_del_cierre = {self._texto_de_empresa(e): e.nombre_bd for e in nominas}
        self.cierre_nomina_combo["values"] = list(self._nominas_del_cierre)
        self.cierre_nomina_combo.set(self._nomina_inicial_del_cierre(nominas, base_de_datos,
                                                                     memoria.get("base_de_nomina")))
        self._cierre_cuenta_var.set(memoria.get("cuenta_de_cierre") or CUENTA_DE_CIERRE)
        self._cierre_carpeta_var.set(memoria.get("carpeta_de_cierre")
                                     or perfiles.carpeta_sugerida(servidor, base_de_datos)[0] or "")

    def _nomina_inicial_del_cierre(self, nominas, base_contable, recordada) -> str:
        """La recordada o la que se llama igual que la empresa contable; si no hay certeza, ninguna."""
        for empresa in nominas:
            if empresa.nombre_bd == recordada:
                return self._texto_de_empresa(empresa)
        contable = self._nombre_de_empresa_conocido(base_contable)
        iguales = [e for e in nominas if contable
                   and nombre_comparable(e.nombre_empresa) == nombre_comparable(contable)]
        return self._texto_de_empresa(iguales[0]) if len(iguales) == 1 else ""

    def _opciones_de_cierre(self):
        ejercicio, mes = self._periodo_de_cierre_elegido()
        base_nomina = self._nominas_del_cierre.get(self.cierre_nomina_combo.get())
        if not base_nomina:
            raise OpcionesInvalidasError("Elige la empresa de Nóminas del cierre (Paso 4).")
        cuenta = self._cierre_cuenta_var.get().strip()
        if not es_cuenta_completa(cuenta):
            raise OpcionesInvalidasError(f"Escribe la cuenta completa, por ejemplo {CUENTA_DE_CIERRE}.")
        if not os.path.isdir(self._cierre_carpeta_var.get().strip()):
            raise OpcionesInvalidasError("Elige la carpeta del cliente (Paso 4): ahí queda la carpeta del mes.")
        return {"ejercicio": ejercicio, "mes": mes, "base_de_nomina": base_nomina, "cuenta_de_cierre": cuenta}

    def _memoria_de_cierre(self, opciones):
        return {"base_de_nomina": opciones["base_de_nomina"], "cuenta_de_cierre": opciones["cuenta_de_cierre"],
                "carpeta_de_cierre": self._cierre_carpeta_var.get().strip()}
