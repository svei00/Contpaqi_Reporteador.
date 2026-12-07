"""Panel del ISN mensual."""

import datetime
import tkinter as tk

from config import perfiles
from reportes import catalogos_nomina
from reportes.catalogos_nomina import NOMBRES_MESES
from ui.constantes import CRITERIOS_DEL_MES, CRITERIOS_ISN, TASA_ISN_INICIAL
from ui.tema import C


class FiltroIsn:
    """Parte de App; no se usa por separado."""

    def _construir_panel_isn(self, padre):
        """ISN mensual: ejercicio, mes, tipos de periodo, criterio de asignación y tasa."""
        panel = tk.Frame(padre, bg=C["card"])
        self._crear_etiqueta_de_filtro(panel, "Ejercicio:", 0)
        self.isn_ejercicio_combo = self._crear_combo_de_filtro(panel, 0, self._al_cambiar_mes_isn, ancho=12)
        self._crear_etiqueta_de_filtro(panel, "Mes:", 1)
        self.isn_mes_combo = self._crear_combo_de_filtro(panel, 1, self._al_cambiar_mes_isn, ancho=16, valores=NOMBRES_MESES)

        # Por omisión el mes ANTERIOR al actual: el ISN se declara ya terminado el mes.
        ejercicio_por_omision, mes_por_omision = self._mes_anterior_al_actual()
        self.isn_ejercicio_combo["values"] = [str(ejercicio_por_omision)]
        self.isn_ejercicio_combo.set(str(ejercicio_por_omision))
        self.isn_mes_combo.current(mes_por_omision - 1)

        self._crear_etiqueta_de_filtro(panel, "Tipos de periodo:", 2)
        self.isn_tipos_listbox = tk.Listbox(panel, selectmode=tk.MULTIPLE, exportselection=False, height=3, width=34, bg=C["surface"], fg=C["text"],
                                            selectbackground=C["accent"], selectforeground=C["white"], font=("Segoe UI", 9), relief="flat", bd=0,
                                            activestyle="none", highlightthickness=1, highlightcolor=C["border"], highlightbackground=C["border"])
        self.isn_tipos_listbox.grid(row=2, column=1, sticky="w", pady=3)

        self._crear_etiqueta_de_filtro(panel, "Criterio:", 3)
        marco_criterios = tk.Frame(panel, bg=C["card"])
        marco_criterios.grid(row=3, column=1, sticky="w")
        self._isn_criterio_var = tk.StringVar(value=CRITERIOS_ISN[0][0])
        self._radios_de_criterio = {}
        for valor, texto in CRITERIOS_ISN:
            radio = tk.Radiobutton(marco_criterios, text=texto, value=valor, variable=self._isn_criterio_var, bg=C["card"], fg=C["text"],
                                   activebackground=C["card"], activeforeground=C["white"], selectcolor=C["surface"],
                                   disabledforeground=C["text_mute"], font=("Segoe UI", 9), relief="flat", anchor="w")
            radio.pack(anchor="w")
            self._radios_de_criterio[valor] = radio

        tk.Label(marco_criterios, text="Con la fecha de pago entran todos los tipos de periodo; la lista de arriba es para comparar.",
                 bg=C["card"], fg=C["text_mute"], font=("Segoe UI", 8), anchor="w").pack(anchor="w")

        self._crear_etiqueta_de_filtro(panel, "Tasa ISN %:", 4)
        marco_tasa = tk.Frame(panel, bg=C["card"])
        marco_tasa.grid(row=4, column=1, sticky="w", pady=3)
        self.isn_tasa_entry = tk.Entry(marco_tasa, width=8, font=("Segoe UI", 10), bg=C["surface"], fg=C["text"], insertbackground=C["white"], relief="flat",
                                       highlightthickness=1, highlightcolor=C["accent"], highlightbackground=C["border"])
        self.isn_tasa_entry.pack(side="left")
        # Jalisco = 3%. Arranca en 3 (ya no vacío); la tasa que realmente aplicó ContpaqI se muestra en el reporte.
        self.isn_tasa_entry.insert(0, TASA_ISN_INICIAL)
        tk.Label(marco_tasa, text="  Jalisco: 3 (la fija la Ley de Ingresos de cada estado; se recuerda por empresa)", bg=C["card"],
                 fg=C["text_mute"], font=("Segoe UI", 8)).pack(side="left")
        return panel

    @staticmethod
    def _mes_anterior_al_actual(hoy=None):
        """(ejercicio, mes) del mes pasado; en enero es diciembre del año anterior."""
        hoy = hoy or datetime.date.today()
        if hoy.month == 1:
            return hoy.year - 1, 12
        return hoy.year, hoy.month - 1

    def _restaurar_memoria_de_isn(self, servidor, base_de_datos):
        """Tasa y criterio recordados de esta empresa; si no hay, la de Jalisco (3) y la fecha de pago."""
        memoria = perfiles.obtener_memoria_empresa(servidor, base_de_datos)
        criterio = memoria.get("ultimo_criterio_isn")
        self._isn_criterio_var.set(criterio if criterio in dict(CRITERIOS_ISN) else CRITERIOS_ISN[0][0])
        tasa = memoria.get("tasa_isn")
        self.isn_tasa_entry.delete(0, tk.END)
        self.isn_tasa_entry.insert(0, f"{tasa:g}" if tasa is not None else TASA_ISN_INICIAL)

    def _memoria_de_isn(self, opciones):
        """La tasa ISN se recuerda por empresa (si el campo quedó vacío se usó la de Jalisco: nada que recordar)."""
        memoria = {"ultimo_criterio_isn": opciones["criterio"]}
        if opciones.get("tasa_isn") is not None:
            memoria["tasa_isn"] = opciones["tasa_isn"]
        return memoria

    def _habilitar_criterio_mes_contpaqi(self, habilitado):
        """Sin la columna 'mes' en los periodos, el criterio "Mes asignado por ContpaqI" no se puede calcular (ni en el ISN ni en la cobertura)."""
        for radios, variable, criterios in (
                (self._radios_de_criterio, self._isn_criterio_var, CRITERIOS_ISN),
                (self._radios_de_criterio_cobertura, self._cobertura_criterio_var, CRITERIOS_DEL_MES)):
            radios["mes_contpaqi"].configure(state="normal" if habilitado else "disabled")
            if not habilitado and variable.get() == "mes_contpaqi":
                variable.set(criterios[0][0])

    def _llenar_ejercicios_isn(self, ejercicios):
        """Años disponibles para el ISN; siempre incluye el que está elegido para no perder el default."""
        elegido = self.isn_ejercicio_combo.get().strip()
        valores = [str(e) for e in ejercicios]
        if elegido and elegido not in valores:
            valores.insert(0, elegido)
        self.isn_ejercicio_combo["values"] = valores

    # ---- ISN: ejercicio + mes -> tipos de periodo que tienen periodos ese mes ----
    def _mes_isn_elegido(self):
        """Número de mes (1-12) del combo del ISN."""
        return max(self.isn_mes_combo.current(), 0) + 1

    def _al_cambiar_mes_isn(self):
        self._cargar_tipos_del_mes()
        self._update_default_filename()

    def _cargar_tipos_del_mes(self):
        """Marca en la lista los tipos de periodo que tienen periodos en el ejercicio+mes (default del ISN)."""
        ejercicio = self.isn_ejercicio_combo.get().strip()
        if self._tipos_periodo is None or not ejercicio:
            return
        datos, base_de_datos, mes = self._construir_datos_conexion(), self._obtener_base_de_datos_elegida(), self._mes_isn_elegido()
        numero = self._nueva_solicitud("tipos_del_mes")
        self._ejecutar_en_hilo(
            lambda: catalogos_nomina.listar_tipos_periodo_del_mes(datos, base_de_datos, int(ejercicio), mes),
            lambda ids_tipos: self._tipos_del_mes_listos(numero, ids_tipos),
            "buscar los tipos de periodo del mes",
        )

    def _tipos_del_mes_listos(self, numero, ids_tipos):
        if not self._solicitud_vigente("tipos_del_mes", numero):
            return
        self.isn_tipos_listbox.selection_clear(0, tk.END)
        ids_del_mes = {str(i) for i in ids_tipos}
        for posicion, id_tipo in enumerate(self._tipos_periodo["Id"]):
            if str(self._id_para_json(id_tipo)) in ids_del_mes:
                self.isn_tipos_listbox.selection_set(posicion)
