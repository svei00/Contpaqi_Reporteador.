"""Panel de la dispersion bancaria."""

import tkinter as tk

from config import perfiles
from reportes.datasets.contexto_de_generacion import CoberturaResuelta
from reportes.dispersion.layouts_banco import listar_bancos_disponibles
from reportes.predefinidos.dispersion_bancaria import (
    LONGITUD_MAXIMA_CONCEPTO_POR_OMISION,
    concepto_de_pago_por_omision)
from ui.constantes import NOMBRES_DE_BANCO_EN_PANTALLA, OpcionesInvalidasError
from ui.tema import C


class FiltroDispersion:
    """Parte de App; no se usa por separado."""

    # ---- panel de DISPERSIÓN BANCARIA: concepto de pago, qué incluir y banco/layout ----
    def _construir_panel_dispersion(self, padre):
        panel = tk.Frame(padre, bg=C["card"])
        self._crear_etiqueta_de_filtro(panel, "Concepto de pago:", 0)
        marco_concepto = tk.Frame(panel, bg=C["card"])
        marco_concepto.grid(row=0, column=1, columnspan=2, sticky="w", pady=3)
        self._concepto_pago_var = tk.StringVar()
        self.concepto_pago_entry = self._crear_entrada_de_filtro(marco_concepto, 38, self._concepto_pago_var)
        self.concepto_pago_entry.pack(side="left")
        self._mk_btn(marco_concepto, "Automático", self._poner_concepto_de_pago_automatico, "ghost").pack(side="left", padx=(6, 0))
        self._crear_nota_de_filtro(
            panel, f"Es lo que el trabajador ve en su banco. Se arma solo con el periodo (NOMINA ...); puedes editarlo "
                   f"(máximo {LONGITUD_MAXIMA_CONCEPTO_POR_OMISION} caracteres).", 1)

        self._dispersion_solo_neto_positivo_var = tk.BooleanVar(value=True)
        self._crear_casilla_de_filtro(panel, "Incluir solo trabajadores con neto mayor a 0", self._dispersion_solo_neto_positivo_var, 2)
        self._dispersion_incluir_efectivo_var = tk.BooleanVar(value=True)
        self._crear_casilla_de_filtro(panel, "Incluir hoja de efectivo (reparto de billetes y monedas de quien no tiene CLABE)",
                                      self._dispersion_incluir_efectivo_var, 3)
        self._dispersion_generar_csv_var = tk.BooleanVar(value=True)
        self._crear_casilla_de_filtro(panel, "Generar también el archivo CSV para subir a la banca electrónica",
                                      self._dispersion_generar_csv_var, 4, self._al_cambiar_generar_csv)

        self._crear_etiqueta_de_filtro(panel, "Banco / layout:", 5)
        self._claves_de_banco_por_texto = {NOMBRES_DE_BANCO_EN_PANTALLA.get(clave, clave.capitalize()): clave
                                           for clave in listar_bancos_disponibles()}
        self.dispersion_banco_combo = self._crear_combo_de_filtro(panel, 5, lambda: None, ancho=38,
                                                                  valores=list(self._claves_de_banco_por_texto))
        self.dispersion_banco_combo.current(0)
        self._crear_nota_de_filtro(panel, "Los layouts de cada banco se agregan cuando se tiene su formato oficial.", 6)
        return panel

    def _al_cambiar_generar_csv(self):
        """Sin CSV no hay layout que elegir: el combo de banco se apaga."""
        self.dispersion_banco_combo.configure(state="readonly" if self._dispersion_generar_csv_var.get() else "disabled")

    def _concepto_de_pago_automatico(self):
        """'NOMINA SEMANAL 48-2026' con lo que ya esté elegido en la cobertura; solo 'NOMINA' si aún no hay periodo."""
        etiqueta = self._etiqueta_de_cobertura_para_archivo()
        if not etiqueta:
            return "NOMINA"
        return concepto_de_pago_por_omision(CoberturaResuelta(descripcion="", etiqueta_archivo=etiqueta))

    def _actualizar_concepto_de_pago_sugerido(self):
        """Pone el concepto sugerido salvo que el usuario ya lo haya editado (distinto del último sugerido)."""
        if not hasattr(self, "_concepto_pago_var"):
            return
        actual = self._concepto_pago_var.get().strip()
        if actual and actual != self._concepto_pago_automatico:
            return
        self._concepto_pago_automatico = self._concepto_de_pago_automatico()
        self._concepto_pago_var.set(self._concepto_pago_automatico)

    def _poner_concepto_de_pago_automatico(self):
        """Botón 'Automático': descarta lo escrito y vuelve a armar el concepto con el periodo."""
        self._concepto_pago_automatico = ""
        self._concepto_pago_var.set("")
        self._actualizar_concepto_de_pago_sugerido()

    def _clave_de_banco_elegida(self):
        return self._claves_de_banco_por_texto.get(self.dispersion_banco_combo.get())

    def _opciones_de_dispersion(self):
        concepto = self._concepto_pago_var.get().strip()
        if len(concepto) > LONGITUD_MAXIMA_CONCEPTO_POR_OMISION:
            raise OpcionesInvalidasError(
                f"El concepto de pago tiene {len(concepto)} caracteres y muchos bancos rechazan más de "
                f"{LONGITUD_MAXIMA_CONCEPTO_POR_OMISION}. Acórtalo o usa el botón 'Automático' (Paso 4).")
        banco = self._clave_de_banco_elegida()
        if banco is None:
            raise OpcionesInvalidasError("Elige el banco / layout del archivo de dispersión (Paso 4).")
        return {
            "concepto_pago": concepto,
            "solo_neto_positivo": bool(self._dispersion_solo_neto_positivo_var.get()),
            "incluir_efectivo": bool(self._dispersion_incluir_efectivo_var.get()),
            "generar_csv": bool(self._dispersion_generar_csv_var.get()),
            "banco_layout": banco,
        }

    def _memoria_de_dispersion(self, opciones):
        """Se recuerda el concepto solo si el usuario lo personalizó (uno automático cambia con cada periodo)."""
        concepto_personalizado = "" if opciones["concepto_pago"] == self._concepto_pago_automatico else opciones["concepto_pago"]
        return {
            "dispersion_concepto_pago": concepto_personalizado,
            "dispersion_solo_neto_positivo": opciones["solo_neto_positivo"],
            "dispersion_incluir_efectivo": opciones["incluir_efectivo"],
            "dispersion_generar_csv": opciones["generar_csv"],
            "dispersion_banco_layout": opciones["banco_layout"],
        }

    def _restaurar_memoria_de_dispersion(self, servidor, base_de_datos):
        memoria = perfiles.obtener_memoria_empresa(servidor, base_de_datos)
        self._concepto_pago_automatico = ""
        self._concepto_pago_var.set(str(memoria.get("dispersion_concepto_pago") or ""))
        self._dispersion_solo_neto_positivo_var.set(bool(memoria.get("dispersion_solo_neto_positivo", True)))
        self._dispersion_incluir_efectivo_var.set(bool(memoria.get("dispersion_incluir_efectivo", True)))
        self._dispersion_generar_csv_var.set(bool(memoria.get("dispersion_generar_csv", True)))
        for texto, clave in self._claves_de_banco_por_texto.items():
            if clave == memoria.get("dispersion_banco_layout"):
                self.dispersion_banco_combo.set(texto)
        self._al_cambiar_generar_csv()
