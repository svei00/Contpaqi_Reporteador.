"""Paso 5: nombre y carpeta sugeridos para cada reporte."""

import datetime
import os
import re
import tkinter as tk
from tkinter import filedialog

from config import perfiles
from reportes.catalogos_nomina import NOMBRES_MESES
from reportes.datasets.auxiliar import es_cuenta_completa
from reportes.datasets.cobertura import COBERTURA_MES
from reportes.datasets.fechas_laborales import convertir_a_fecha
from reportes.predefinidos.altas_bajas import TIPO_ALTAS, TIPO_AMBAS, TIPO_BAJAS
from reportes.predefinidos.auxiliar_cuentas import nombre_de_archivo_de_auxiliar
from reportes.predefinidos.balanza_comprobacion import nombre_de_archivo_de_balanza
from reportes.predefinidos.catalogo_cuentas import nombre_de_archivo_del_catalogo
from reportes.predefinidos.polizas_del_periodo import nombre_de_archivo_de_polizas
from reportes.predefinidos.para_el_papel import nombre_de_archivo_para_el_papel
from reportes.predefinidos.paquete_de_cierre import nombre_de_archivo_del_paquete, ruta_sugerida_del_paquete
from ui.constantes import FORMATO_DE_FECHA_EN_NOMBRE_DE_ARCHIVO, PATRONES_DE_NOMBRE_SUGERIDO


class NombresDeArchivo:
    """Parte de App; no se usa por separado."""

    # ──────────────────────────────────────────────
    # NOMBRE DE ARCHIVO SUGERIDO (uno por reporte)
    # ──────────────────────────────────────────────
    def _nombre_archivo_sugerido(self):
        """Nombre de archivo del reporte elegido: cada reporte arma el suyo (ver _nombres_sugeridos_por_reporte)."""
        construir_nombre = self._nombres_sugeridos_por_reporte().get(self._reporte_id, self._nombre_sugerido_trabajadores)
        return construir_nombre()

    def _nombres_sugeridos_por_reporte(self):
        """id de reporte -> función que arma su nombre. Un reporte nuevo agrega aquí su línea
        (y su patrón en PATRONES_DE_NOMBRE_SUGERIDO). Si usa la cobertura, su función puede apoyarse
        en _nombre_con_cobertura("Prefijo")."""
        return {
            "trabajadores": self._nombre_sugerido_trabajadores,
            "lista_de_raya": self._nombre_sugerido_lista_de_raya,
            "isn_mensual": self._nombre_sugerido_isn_mensual,
            "validacion_datos": self._nombre_sugerido_validacion_datos,
            "dispersion_bancaria": self._nombre_sugerido_dispersion,
            "comparativo_periodos": self._nombre_sugerido_comparativo,
            "acumulado_conceptos": self._nombre_sugerido_acumulado,
            "altas_bajas": self._nombre_sugerido_altas_bajas,
            "obligaciones_patronales": self._nombre_sugerido_obligaciones,
            "provision_aguinaldo_vacaciones": self._nombre_sugerido_provision,
            "balanza_comprobacion": self._nombre_sugerido_balanza,
            "auxiliar_cuentas": self._nombre_sugerido_auxiliar,
            "paquete_de_cierre": self._nombre_sugerido_cierre,
            "polizas_del_periodo": self._nombre_sugerido_polizas,
            "para_el_papel": self._nombre_sugerido_papel,
            "catalogo_cuentas": nombre_de_archivo_del_catalogo,
        }

    def _nombre_sugerido_balanza(self):
        """'Balanza de Comprobacion 10-2026.xlsx', el mismo nombre que usa CONTPAQi."""
        return nombre_de_archivo_de_balanza(*self._periodo_de_balanza_elegido())

    def _nombre_sugerido_polizas(self):
        """'Polizas 11-2026.xlsx'"""
        return nombre_de_archivo_de_polizas(*self._periodo_de_polizas_elegido())

    def _nombre_sugerido_papel(self):
        """'Para el papel 11-2026.xlsx'"""
        return nombre_de_archivo_para_el_papel(*self._periodo_del_papel_elegido())

    def _nombre_sugerido_cierre(self):
        """'Paquete de cierre 11-2026.xlsx' (la carpeta la arma _update_default_filename)."""
        return nombre_de_archivo_del_paquete(*self._periodo_de_cierre_elegido())

    def _nombre_sugerido_auxiliar(self):
        """'Auxiliar de bancos 01-10-2026 al 31-10-2026.xlsx'; con una fecha mal escrita, sin fechas."""
        try:
            desde = convertir_a_fecha(self._auxiliar_del_var.get())
            hasta = convertir_a_fecha(self._auxiliar_al_var.get())
        except ValueError:
            desde = hasta = None
        # Una cuenta a medio teclear no entra al nombre: dejaría de reconocerse como sugerido.
        cuentas = (texto if es_cuenta_completa(texto) else "" for texto in self._cuentas_de_auxiliar_elegidas())
        return nombre_de_archivo_de_auxiliar(*cuentas, desde, hasta)

    @staticmethod
    def _fecha_de_hoy_para_nombre():
        return datetime.datetime.now().strftime("%d-%m-%Y")

    def _nombre_sugerido_trabajadores(self):
        estado = "Trabajadores Activos" if self._filter_active else "Todos los Trabajadores"
        return f"{estado} al {self._fecha_de_hoy_para_nombre()}.xlsx"

    def _nombre_con_cobertura(self, prefijo):
        """'<prefijo> Semanal 44-48-2026.xlsx' (rango), '... Semanal Noviembre 2026.xlsx' (mes); sin cobertura completa, '<prefijo>.xlsx'."""
        etiqueta = self._etiqueta_de_cobertura_para_archivo()
        return f"{prefijo} {etiqueta}.xlsx" if etiqueta else f"{prefijo}.xlsx"

    def _nombre_sugerido_lista_de_raya(self):
        """'Lista de raya Semanal 48-2026.xlsx'; sin periodo elegido todavía, solo 'Lista de raya.xlsx'."""
        return self._nombre_con_cobertura("Lista de raya")

    def _nombre_sugerido_isn_mensual(self):
        """'ISN Noviembre 2026.xlsx'"""
        mes, ejercicio = self._mes_isn_elegido(), self.isn_ejercicio_combo.get().strip()
        return f"ISN {NOMBRES_MESES[mes - 1]} {ejercicio}.xlsx".replace("  ", " ")

    def _nombre_sugerido_validacion_datos(self):
        return f"Validacion de datos al {self._fecha_de_hoy_para_nombre()}.xlsx"

    def _nombre_sugerido_dispersion(self):
        """'Dispersion Semanal 48-2026.xlsx' (el CSV de la dispersión lleva el mismo nombre con extensión .csv)."""
        return self._nombre_con_cobertura("Dispersion")

    def _nombre_sugerido_obligaciones(self):
        """'Obligaciones patronales Semanal Noviembre 2026.xlsx'"""
        return self._nombre_con_cobertura("Obligaciones patronales")

    def _nombre_sugerido_comparativo(self):
        """'Comparativo periodos 47 vs 48 2026.xlsx'; sin los dos periodos elegidos todavía, solo 'Comparativo periodos.xlsx'."""
        periodo_a = self._periodo_del_combo(self.comparativo_periodo_a_combo, self._periodos_comparativo)
        periodo_b = self._periodo_del_combo(self.comparativo_periodo_b_combo, self._periodos_comparativo)
        ejercicio = self.comparativo_ejercicio_combo.get().strip()
        if periodo_a is None or periodo_b is None or not ejercicio.isdigit():
            return "Comparativo periodos.xlsx"
        return f"Comparativo periodos {int(periodo_a['Numero'])} vs {int(periodo_b['Numero'])} {ejercicio}.xlsx"

    def _nombre_sugerido_acumulado(self):
        """'Acumulado por concepto Noviembre 2026.xlsx' (mes completo, sin el tipo de periodo) o
        'Acumulado por trabajador Semanal 44-48-2026.xlsx' (rango o ejercicio a la fecha)."""
        prefijo = f"Acumulado por {self._acumulado_ver_por_var.get()}"
        ejercicio = self.periodo_ejercicio_combo.get().strip()
        if self._cobertura_modo_var.get() == COBERTURA_MES and ejercicio.isdigit():
            return f"{prefijo} {NOMBRES_MESES[self._mes_cobertura_elegido() - 1]} {ejercicio}.xlsx"
        return self._nombre_con_cobertura(prefijo)

    def _nombre_sugerido_altas_bajas(self):
        """'Altas y bajas 01-11-2026 al 30-11-2026.xlsx'; con una fecha mal escrita, solo 'Altas y bajas.xlsx' (el aviso sale al generar)."""
        prefijo = {TIPO_AMBAS: "Altas y bajas", TIPO_ALTAS: "Altas", TIPO_BAJAS: "Bajas"}[self._tipo_movimiento_var.get()]
        try:
            desde = convertir_a_fecha(self._fecha_desde_var.get())
            hasta = convertir_a_fecha(self._fecha_hasta_var.get())
        except ValueError:
            return f"{prefijo}.xlsx"
        formato = FORMATO_DE_FECHA_EN_NOMBRE_DE_ARCHIVO
        return f"{prefijo} {desde.strftime(formato)} al {hasta.strftime(formato)}.xlsx"

    def _nombre_sugerido_provision(self):
        """'Provision aguinaldo y vacaciones al 03-12-2026.xlsx' (la fecha de corte)."""
        try:
            corte = convertir_a_fecha(self._fecha_corte_var.get())
        except ValueError:
            return "Provision aguinaldo y vacaciones.xlsx"
        return f"Provision aguinaldo y vacaciones al {corte.strftime(FORMATO_DE_FECHA_EN_NOMBRE_DE_ARCHIVO)}.xlsx"

    @staticmethod
    def _es_nombre_sugerido(ruta_actual):
        """
        True si el archivo de la caja de ruta tiene la forma de alguno de los nombres
        que sugiere la aplicación (de cualquier reporte o fecha). Así, cambiar de
        reporte o de periodo reemplaza el nombre, pero uno que el usuario escribió o
        editó a mano se respeta.
        """
        nombre_de_archivo = os.path.basename(ruta_actual)
        return any(re.match(patron, nombre_de_archivo) for patron in PATRONES_DE_NOMBRE_SUGERIDO)

    def _carpeta_sugerida_de_salida(self):
        """
        Carpeta propuesta para guardar: la recordada de la empresa activa o, si ya no
        existe, Documentos/Escritorio/directorio actual (con aviso en el log, sin modal).
        """
        servidor = self.server_combo.get().strip()
        base_de_datos = self._obtener_base_de_datos_elegida()
        carpeta, mensaje = perfiles.carpeta_sugerida(servidor, base_de_datos)
        if mensaje:
            self._log(mensaje, "warning")
        return carpeta

    def _update_default_filename(self, reemplazar_carpeta=False):
        """
        Asigna un nombre de archivo dinámico basándose en la fecha actual y el filtro.
        Con reemplazar_carpeta=True (al elegir otra empresa) también cambia la carpeta
        a la recordada de ESA empresa; solo si el nombre sigue siendo uno sugerido.
        """
        # Cualquier cambio de cobertura/periodo pasa por aquí; aprovecha para refrescar el concepto de pago
        # de la dispersión, que se arma con esa misma cobertura.
        self._actualizar_concepto_de_pago_sugerido()
        sug_name = self._nombre_archivo_sugerido()
        
        current_path = self.file_entry.get().strip()
        
        # Sobrescribe sólo si está vacío o si ya es un nombre sugerido previamente
        if not current_path or self._es_nombre_sugerido(current_path):
            dir_name = os.path.dirname(current_path) if current_path else ""
            # La carpeta del mes del paquete de cierre no se hereda a los demás reportes.
            venia_del_cierre = os.path.basename(current_path).startswith("Paquete de cierre ")
            if reemplazar_carpeta or venia_del_cierre or not dir_name:
                dir_name = self._carpeta_sugerida_de_salida()
            ruta = os.path.join(dir_name, sug_name) if dir_name else sug_name
            # El paquete de cierre va en la carpeta del cliente, dentro de la del mes.
            if self._reporte_id == "paquete_de_cierre" and self._cierre_carpeta_var.get().strip():
                ruta = ruta_sugerida_del_paquete(self._cierre_carpeta_var.get().strip(),
                                                 *self._periodo_de_cierre_elegido())
            self.file_entry.delete(0, tk.END)
            self.file_entry.insert(0, ruta)

    def _select_file(self):
        """Abre el diálogo de guardar archivo, inyectando el nombre dinámico."""
        current_path = self.file_entry.get().strip()
        sug_name = os.path.basename(current_path) if current_path else "Reporte_Empleados.xlsx"
        
        carpeta_inicial = os.path.dirname(current_path) if current_path else ""
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx", 
            filetypes=[("Excel", "*.xlsx")],
            initialfile=sug_name, 
            initialdir=carpeta_inicial if os.path.isdir(carpeta_inicial) else None,
            title="Guardar reporte como..."
        )
        if path: 
            self.file_entry.delete(0, tk.END)
            self.file_entry.insert(0, path)
