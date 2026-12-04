@echo off
cd /d %~dp0

rem Lanzador de la aplicacion. Antes de abrirla comprueba, de forma amable, que Python y las
rem librerias que necesita esten instaladas; si algo falta lo dice en claro (y ofrece instalarlo)
rem en lugar de dejar que la ventana se cierre con un error de "ModuleNotFoundError".
rem Este archivo va sin acentos a proposito: la consola de Windows los muestra mal.

where python >nul 2>&1
if errorlevel 1 goto sin_python

rem pyodbc / pandas / openpyxl / keyring / Pillow (que se importa como PIL): ver requirements.txt
python -c "import pyodbc, pandas, openpyxl, keyring, PIL" >nul 2>&1
if errorlevel 1 goto faltan_librerias

:lanzar
python contpaqi_exporter.py
pause
exit /b 0

:sin_python
echo.
echo No se encontro Python. Instalalo desde https://www.python.org/downloads/
echo y marca la casilla "Add python.exe to PATH" durante la instalacion.
echo.
pause
exit /b 1

:faltan_librerias
echo.
echo Faltan librerias de Python que la aplicacion necesita (pyodbc, pandas, openpyxl, keyring, Pillow).
echo Para instalarlas se ejecuta este comando:
echo.
echo     pip install -r requirements.txt
echo.
choice /c SN /n /m "Quieres instalarlas ahora? (S/N): "
if errorlevel 2 goto sin_instalar
python -m pip install -r requirements.txt
if errorlevel 1 goto fallo_la_instalacion
echo.
echo Listo, librerias instaladas. Abriendo la aplicacion...
goto lanzar

:sin_instalar
echo.
echo Sin esas librerias la aplicacion no puede abrir. Ejecuta el comando de arriba y vuelve a abrir run.bat.
echo.
pause
exit /b 1

:fallo_la_instalacion
echo.
echo No se pudieron instalar las librerias. Revisa tu conexion a internet y vuelve a intentarlo con:
echo     pip install -r requirements.txt
echo.
pause
exit /b 1
