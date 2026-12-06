@echo off
rem Lanzador: abre la aplicacion SIN dejar una ventana de consola.
rem Todo el trabajo (comprobar Python y librerias, abrir la app) lo hace Reporteador.vbs,
rem que usa pythonw.exe. "start" suelta el script y este .bat se cierra al instante.
start "" wscript.exe //nologo "%~dp0Reporteador.vbs"
exit /b 0
