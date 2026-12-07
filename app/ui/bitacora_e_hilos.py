"""Log de actividad y trabajo en hilos sin congelar la ventana."""

import datetime
import threading
import tkinter as tk


class BitacoraEHilos:
    """Parte de App; no se usa por separado."""

    # ──────────────────────────────────────────────
    # METODOS DE LOG Y ASISTENCIA UI
    # ──────────────────────────────────────────────
    def _copy_log(self):
        """Copia el contenido del recuadro de texto al portapapeles."""
        self.root.clipboard_clear()
        self.root.clipboard_append(self.log_box.get("1.0", "end"))

    def _clear_log(self):
        """Limpia todo el texto del recuadro de actividad."""
        self.log_box.configure(state="normal")
        self.log_box.delete("1.0", "end")
        self.log_box.configure(state="disabled")

    def _log(self, msg, level="default"):
        """Imprime un mensaje formateado en el recuadro negro de Actividad."""
        ts = datetime.datetime.now().strftime("%H:%M:%S")
        prefix = {"info": "[INFO]", "success": "[OK]  ", "warning": "[WARN]", "error": "[ERR] "}.get(level, "[LOG] ")
        
        self.log_box.configure(state="normal")
        self.log_box.insert("end", f"{ts}  ", "ts")
        self.log_box.insert("end", f"{prefix}  ", level)
        self.log_box.insert("end", msg + "\n", level)
        self.log_box.configure(state="disabled")
        self.log_box.see("end")

    # ──────────────────────────────────────────────
    # HILOS: ayudantes comunes (captura de errores + aislamiento)
    # ──────────────────────────────────────────────
    def _publicar_en_ui(self, funcion, *argumentos):
        """Manda una función al hilo de la interfaz; si la ventana ya se cerró, no hace nada."""
        try:
            self.root.after(0, funcion, *argumentos)
        except (RuntimeError, tk.TclError):
            pass

    def _ejecutar_en_hilo(self, trabajo, al_terminar, descripcion, al_fallar=None, depende_del_contexto=True,
                          al_fallar_con_error=None):
        """
        Corre 'trabajo' en un hilo para no congelar la ventana.

        - Si lanza excepción, NO muere en silencio: se escribe en el log (sin modal)
          como "Error al <descripcion>: ..." y se llama a 'al_fallar' si existe
          (o a 'al_fallar_con_error(error)' si quien llama necesita el detalle).
        - Si el servidor o la empresa cambiaron mientras el hilo trabajaba, su
          resultado se descarta (depende_del_contexto): nunca se mezclan empresas.
        """
        generacion = self._generacion_contexto if depende_del_contexto else None

        def _hilo():
            try:
                resultado = trabajo()
            except Exception as error:
                self._publicar_en_ui(self._reportar_error_de_hilo, generacion, descripcion, error, al_fallar, al_fallar_con_error)
                return
            self._publicar_en_ui(self._entregar_resultado_de_hilo, generacion, resultado, al_terminar)

        threading.Thread(target=_hilo, daemon=True).start()

    def _contexto_sigue_vigente(self, generacion):
        """True si el resultado de un hilo todavía corresponde al servidor/empresa en pantalla."""
        return generacion is None or generacion == self._generacion_contexto

    def _entregar_resultado_de_hilo(self, generacion, resultado, al_terminar):
        if self._contexto_sigue_vigente(generacion):
            al_terminar(resultado)

    def _reportar_error_de_hilo(self, generacion, descripcion, error, al_fallar, al_fallar_con_error=None):
        if not self._contexto_sigue_vigente(generacion):
            return
        self._log(f"Error al {descripcion}: {error}", "error")
        if al_fallar:
            al_fallar()
        if al_fallar_con_error:
            al_fallar_con_error(error)
