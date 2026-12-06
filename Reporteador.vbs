' ====================================================================
' Reporteador.vbs - lanzador SIN ventana de consola
'
' Abre la aplicacion con pythonw.exe (Python "sin consola") para que no se
' quede una ventana negra de Command Prompt abierta mientras usas el programa.
' Lo llama run.bat, pero tambien se puede abrir con doble clic.
'
' Antes de abrir comprueba, de forma amable, que Python y las librerias esten
' instalados; si falta algo lo dice en un cuadro de dialogo (y ofrece instalar).
' Este archivo va SIN acentos a proposito: VBScript lee el archivo en ANSI y
' los acentos se verian mal.
' ====================================================================
Option Explicit

Dim shell, fso, carpeta, pythonw, resultado
Set shell = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
carpeta = fso.GetParentFolderName(WScript.ScriptFullName)
shell.CurrentDirectory = carpeta

' 0 = ventana oculta. El ultimo parametro True = esperar a que termine.
Const VENTANA_OCULTA = 0
Const VENTANA_NORMAL = 1

' Devuelve "pythonw", "pyw" o "" segun lo que exista en el PATH de Windows.
Function BuscarPythonSinConsola()
    Dim candidato, codigo
    On Error Resume Next
    For Each candidato In Array("pythonw", "pyw")
        Err.Clear
        codigo = shell.Run(candidato & " -c ""pass""", VENTANA_OCULTA, True)
        If Err.Number = 0 And codigo = 0 Then
            BuscarPythonSinConsola = candidato
            Exit Function
        End If
    Next
    BuscarPythonSinConsola = ""
End Function

' True si todas las librerias de requirements.txt se pueden importar.
Function LibreriasCompletas(interprete)
    Dim codigo
    On Error Resume Next
    codigo = shell.Run(interprete & " -c ""import pyodbc, pandas, openpyxl, keyring, PIL""", VENTANA_OCULTA, True)
    LibreriasCompletas = (Err.Number = 0 And codigo = 0)
End Function

pythonw = BuscarPythonSinConsola()
If pythonw = "" Then
    MsgBox "No se encontro Python en este equipo." & vbCrLf & vbCrLf & _
           "Instalalo desde https://www.python.org/downloads/ y marca la casilla " & _
           """Add python.exe to PATH"" durante la instalacion.", vbExclamation, "Reporteador de Nominas"
    WScript.Quit 1
End If

If Not LibreriasCompletas(pythonw) Then
    resultado = MsgBox("Faltan librerias de Python que la aplicacion necesita " & _
                       "(pyodbc, pandas, openpyxl, keyring, Pillow)." & vbCrLf & vbCrLf & _
                       "Quieres instalarlas ahora? Se abrira una ventana mientras se instalan.", _
                       vbYesNo + vbQuestion, "Reporteador de Nominas")
    If resultado <> vbYes Then WScript.Quit 1
    ' Esta es la UNICA ventana visible: el usuario ve el avance de la instalacion.
    shell.Run "cmd /c python -m pip install -r requirements.txt & pause", VENTANA_NORMAL, True
    If Not LibreriasCompletas(pythonw) Then
        MsgBox "No se pudieron instalar las librerias. Prueba manualmente con:" & vbCrLf & _
               "pip install -r requirements.txt", vbCritical, "Reporteador de Nominas"
        WScript.Quit 1
    End If
End If

' Lanzar la aplicacion y NO esperar: este script termina y no deja nada abierto.
shell.Run pythonw & " contpaqi_exporter.py", VENTANA_OCULTA, False
