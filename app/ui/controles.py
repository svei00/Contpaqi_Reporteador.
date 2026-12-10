"""Botones, tarjetas, tooltips y los campos de los paneles de filtros."""

import tkinter as tk
from tkinter import ttk

from reportes.datasets.fechas_laborales import convertir_a_fecha
from ui.constantes import OpcionesInvalidasError
from ui.tema import C


class Controles:
    """Parte de App; no se usa por separado."""

    def _poner_tooltip(self, widget, texto, wraplength=0):
        """Globo de ayuda mínimo: Tkinter no trae tooltips, así que se crea uno al pasar el mouse."""
        globo = {"ventana": None}

        def ocultar(evento=None):
            if globo["ventana"] is not None:
                globo["ventana"].destroy()
                globo["ventana"] = None

        def puntero_sigue_encima() -> bool:
            """True si el mouse está sobre el widget (o sobre algo dentro de él)."""
            try:
                encima = widget.winfo_containing(*widget.winfo_pointerxy())
            except (tk.TclError, KeyError):
                return False
            return encima is not None and str(encima).startswith(str(widget))

        def vigilar():
            """Tkinter a veces no avisa que el mouse salió (al hacer clic, al cambiar el panel, al
            reaparecer el globo bajo el puntero); sin esto el globo se quedaba pegado en pantalla."""
            if globo["ventana"] is None:
                return
            if not widget.winfo_exists() or not widget.winfo_viewable() or not puntero_sigue_encima():
                ocultar()
                return
            widget.after(150, vigilar)

        def mostrar(evento):
            ocultar()  # uno solo a la vez: un globo olvidado ya no se podría cerrar
            ventana = tk.Toplevel(widget)
            ventana.wm_overrideredirect(True)
            ventana.wm_geometry(f"+{evento.x_root + 12}+{evento.y_root + 12}")
            tk.Label(ventana, text=texto, bg=C["card"], fg=C["text"], font=("Segoe UI", 8), relief="solid", bd=1, padx=6, pady=3,
                     wraplength=wraplength, justify="left").pack()
            globo["ventana"] = ventana
            widget.after(150, vigilar)

        widget.bind("<Enter>", mostrar, add="+")
        # Salir, hacer clic y ocultarse o destruirse el widget: en todos esos casos el globo se va.
        for secuencia in ("<Leave>", "<ButtonPress>", "<Unmap>", "<Destroy>"):
            widget.bind(secuencia, ocultar, add="+")

    def _mk_btn(self, parent, text, command, kind="primary"):
        """Fábrica para crear botones consistentes."""
        cfg = {
            "primary": (C["accent"], C["white"], "#255EAA"), 
            "secondary": (C["surface"], C["accent2"], C["border"]), 
            "ghost": (C["card"], C["text_dim"], C["border"])
        }
        return tk.Button(parent, text=text, command=command, bg=cfg[kind][0], fg=cfg[kind][1], 
                         activebackground=cfg[kind][2], activeforeground=C["white"], 
                         font=("Segoe UI", 9, "bold" if kind == "primary" else "normal"), 
                         relief="flat", cursor="hand2", padx=10, pady=5)

    def _mk_toggle(self, parent, label, sublabel, selected, command):
        """Fábrica para crear las tarjetas clicables de los filtros."""
        frame = tk.Frame(parent, bg=C["card"], cursor="hand2", highlightthickness=2, highlightbackground=C["accent"] if selected else C["border"])
        t = tk.Label(frame, text=label, bg=C["card"], fg=C["accent2"] if selected else C["text_dim"], font=("Segoe UI", 11, "bold"), anchor="w", padx=10)
        t.pack(fill="x", pady=(8, 1))
        s = tk.Label(frame, text=sublabel, bg=C["card"], fg=C["text_dim"] if selected else C["text_mute"], font=("Segoe UI", 8), anchor="w", padx=12)
        # Sin subtítulo (tarjetas compactas del selector de reportes) la etiqueta existe pero no ocupa lugar.
        if sublabel:
            s.pack(fill="x", pady=(0, 8))
        else:
            t.pack_configure(pady=(8, 8))
        frame._title_lbl = t
        frame._sub_lbl = s
        for w in (frame, t, s): 
            w.bind("<Button-1>", lambda e: command())
        return frame

    @staticmethod
    def _pintar_tarjeta(tarjeta, seleccionada):
        """Resalta (o apaga) una tarjeta creada con _mk_toggle."""
        tarjeta.configure(highlightbackground=C["accent"] if seleccionada else C["border"])
        tarjeta._title_lbl.configure(fg=C["accent2"] if seleccionada else C["text_dim"])
        tarjeta._sub_lbl.configure(fg=C["text_dim"] if seleccionada else C["text_mute"])

    def _crear_etiqueta_de_filtro(self, padre, texto, fila):
        tk.Label(padre, text=texto, bg=C["card"], fg=C["text_dim"], font=("Segoe UI", 9)).grid(row=fila, column=0, sticky="w", padx=(0, 8), pady=3)

    def _crear_combo_de_filtro(self, padre, fila, al_elegir, ancho=34, valores=()):
        """Combo de solo lectura en la columna 1 de la fila indicada."""
        combo = ttk.Combobox(padre, width=ancho, state="readonly", font=("Segoe UI", 10), values=list(valores))
        combo.grid(row=fila, column=1, sticky="w", pady=3)
        combo.bind("<<ComboboxSelected>>", lambda e: al_elegir())
        return combo

    def _crear_entrada_de_filtro(self, padre, ancho, variable=None):
        """Campo de texto con el estilo de la ventana (opcionalmente ligado a una variable de Tk)."""
        return tk.Entry(padre, width=ancho, textvariable=variable, font=("Segoe UI", 10), bg=C["surface"], fg=C["text"],
                        insertbackground=C["white"], relief="flat", highlightthickness=1, highlightcolor=C["accent"],
                        highlightbackground=C["border"])

    def _crear_casilla_de_filtro(self, padre, texto, variable, fila, al_cambiar=None):
        """Casilla (Checkbutton) en la columna 1 de la fila indicada."""
        casilla = tk.Checkbutton(padre, text=texto, variable=variable, command=al_cambiar, bg=C["card"], fg=C["text"],
                                 activebackground=C["card"], selectcolor=C["surface"], font=("Segoe UI", 9), relief="flat")
        casilla.grid(row=fila, column=1, columnspan=2, sticky="w")
        return casilla

    def _crear_nota_de_filtro(self, padre, texto, fila, columna=1):
        """Texto chico de ayuda debajo (o junto) a un campo."""
        etiqueta = tk.Label(padre, text=texto, bg=C["card"], fg=C["text_mute"], font=("Segoe UI", 8), anchor="w", justify="left")
        etiqueta.grid(row=fila, column=columna, columnspan=2, sticky="w")
        return etiqueta

    def _crear_variable_que_define_el_nombre(self, valor_inicial):
        """Variable de texto que, al cambiar (por el usuario o por código), vuelve a sugerir el nombre del archivo."""
        variable = tk.StringVar(value=valor_inicial)
        variable.trace_add("write", lambda *_: self._al_cambiar_texto_que_define_el_nombre())
        return variable

    def _al_cambiar_texto_que_define_el_nombre(self):
        # La caja de ruta se crea después de los paneles; antes de eso no hay nombre que actualizar.
        if hasattr(self, "file_entry"):
            self._update_default_filename()

    def _crear_radios_de_filtro(self, padre, fila, etiqueta, opciones, variable, al_elegir):
        """Fila 'Etiqueta: (•) opción 1  ( ) opción 2' en vertical; devuelve el marco que contiene los radios."""
        self._crear_etiqueta_de_filtro(padre, etiqueta, fila)
        marco = tk.Frame(padre, bg=C["card"])
        marco.grid(row=fila, column=1, columnspan=2, sticky="w")
        for valor, texto in opciones:
            self._crear_radio(marco, texto, valor, variable, al_elegir).pack(anchor="w")
        return marco

    def _leer_numero_de_filtro(self, entrada, nombre, minimo, maximo, ejemplo, minimo_incluido=True):
        """Número de un campo de texto (acepta coma decimal). Mensaje claro si no es número o se sale del rango.
        La comparación se escribe 'minimo <= x <= maximo' a propósito: un NaN ('nan') la hace falsa y se rechaza."""
        texto = entrada.get().strip().replace(",", ".")
        if not texto:
            raise OpcionesInvalidasError(f"Escribe {nombre} (Paso 4), por ejemplo {ejemplo}.")
        try:
            valor = float(texto)
        except ValueError:
            raise OpcionesInvalidasError(f"No entiendo {nombre}: '{texto}'. Escribe un número, por ejemplo {ejemplo}.") from None
        dentro_del_minimo = minimo <= valor if minimo_incluido else minimo < valor
        if not (dentro_del_minimo and valor <= maximo):
            rango = (f"entre {minimo:g} y {maximo:g}" if minimo_incluido
                     else f"mayor que {minimo:g} y, como máximo, {maximo:g}")
            raise OpcionesInvalidasError(f"Revisa {nombre}: debe estar {rango} (escribiste {texto}).")
        return valor

    @staticmethod
    def _leer_fecha_de_filtro(texto, nombre):
        """Fecha tecleada como DD/MM/AAAA; mensaje claro si falta o no existe (p. ej. 31/02/2026)."""
        texto = texto.strip()
        if not texto:
            raise OpcionesInvalidasError(f"Escribe {nombre} (Paso 4) con el formato DD/MM/AAAA.")
        try:
            return convertir_a_fecha(texto)
        except ValueError:
            raise OpcionesInvalidasError(
                f"{nombre[0].upper() + nombre[1:]} '{texto}' no es una fecha válida; usa el formato DD/MM/AAAA, "
                f"por ejemplo 31/12/2026.") from None

    # ---- panel de COBERTURA: un periodo / rango / mes completo / ejercicio a la fecha ----
    def _crear_radio(self, padre, texto, valor, variable, al_elegir):
        """Botón de opción con el estilo de la ventana."""
        return tk.Radiobutton(padre, text=texto, value=valor, variable=variable, command=al_elegir, bg=C["card"], fg=C["text"],
                              activebackground=C["card"], activeforeground=C["white"], selectcolor=C["surface"],
                              disabledforeground=C["text_mute"], font=("Segoe UI", 9), relief="flat", anchor="w")
