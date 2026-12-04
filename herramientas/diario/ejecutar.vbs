' Gestion de Cargas - Excel diario.
' Abre Excel sin mostrarlo, corre la macro EjecutarProgramado de CargasDiarias.xlsm (misma carpeta) y cierra.
' Con el argumento hrmanuales corre ActualizarHRManualesProgramado (completa HR_manuales.xlsx desde el sistema).
' Lo usa la tarea programada (lunes a viernes 23:00, sabados 16:15). Tambien se puede correr con doble clic para probar.
Option Explicit
Dim fso, carpeta, libro, xl, wb, msg, macro

Set fso = CreateObject("Scripting.FileSystemObject")
carpeta = fso.GetParentFolderName(WScript.ScriptFullName)
libro = carpeta & "\CargasDiarias.xlsm"
macro = "EjecutarProgramado"
If WScript.Arguments.Count > 0 Then
    If LCase(WScript.Arguments(0)) = "hrmanuales" Then macro = "ActualizarHRManualesProgramado"
End If

Sub Anotar(texto)
    Dim f
    Set f = fso.OpenTextFile(carpeta & "\excel-diario.log", 8, True)
    f.WriteLine FormatDateTime(Now, 2) & " " & FormatDateTime(Now, 4) & " - " & texto
    f.Close
End Sub

If Not fso.FileExists(libro) Then
    Anotar "ERROR: no encuentro " & libro
    WScript.Quit 1
End If

On Error Resume Next
Set xl = CreateObject("Excel.Application")
If Err.Number <> 0 Then Anotar "ERROR: no se pudo abrir Excel: " & Err.Description : WScript.Quit 1
xl.Visible = False
xl.DisplayAlerts = False
xl.AutomationSecurity = 1           ' deja correr la macro de este libro
Set wb = xl.Workbooks.Open(libro, 0, True)
If Err.Number <> 0 Then
    msg = Err.Description : Err.Clear
    Anotar "ERROR: no se pudo abrir " & libro & ": " & msg
Else
    xl.Run "'" & wb.Name & "'!" & macro
    If Err.Number <> 0 Then msg = Err.Description : Err.Clear : Anotar "ERROR al correr la macro " & macro & ": " & msg
    wb.Close False
End If
xl.Quit
Set xl = Nothing
