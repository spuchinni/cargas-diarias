Attribute VB_Name = "DiagnosticoHR"
' ============================================================================================
'  Diagnostico: donde estan en la base del sistema las HR que hoy se cargan a mano en
'  HR_manuales.xlsx (embarques de reparto ADA). SOLO LEE (consultas SELECT), no cambia nada.
'  Usa la conexion de planilla_hr_recibidas.vbs, asi no hay que escribir ninguna clave.
'  Uso: importar este modulo en CargasDiarias.xlsm, Alt+F8 -> DiagnosticoHRManuales -> Ejecutar.
'  Deja un Excel "Diagnostico HR manuales" abierto con lo que encontro. Despues se puede quitar el modulo.
' ============================================================================================
Option Explicit

Private Const CARPETA As String = "E:\Usuario\Desktop\DAVID"

Public Sub DiagnosticoHRManuales()
    Dim con As String, nums As Collection, wb As Workbook, ws As Worksheet, f As Long, n As Variant
    con = ConexionDelScript()
    If Len(con) = 0 Then MsgBox "No encontre la linea CONEXION en planilla_hr_recibidas.vbs.", vbExclamation: Exit Sub
    Set nums = NumerosManuales()
    Application.ScreenUpdating = False
    Set wb = Workbooks.Add(xlWBATWorksheet)
    Set ws = wb.Worksheets(1)
    ws.Name = "Diagnostico"
    ws.Range("A1").Value = "Diagnostico HR manuales - " & Format$(Now, "dd/mm/yyyy hh:nn")
    ws.Range("A1").Font.Bold = True: ws.Range("A1").Font.Size = 14
    ws.Range("A2").Value = "Numeros buscados (de HR_manuales.xlsx): " & Unidos(nums)
    f = 4

    f = Bloque(ws, f, con, "1) Emisores de HR recibidas desde noviembre (el script usa solo 0034)", _
        "SELECT LEFT(RHR_NROHRU,4) AS emisor, COUNT(*) AS cant_hr, MIN(RHR_FERECE) AS desde, MAX(RHR_FERECE) AS hasta " & _
        "FROM RECHRCA WHERE RHR_FERECE >= '20261101' GROUP BY LEFT(RHR_NROHRU,4) ORDER BY 1")
    f = Bloque(ws, f, con, "2) Tablas con columnas parecidas (N de HR, HM, fecha de recepcion)", _
        "SELECT TABLE_NAME, COLUMN_NAME, DATA_TYPE FROM INFORMATION_SCHEMA.COLUMNS " & _
        "WHERE COLUMN_NAME LIKE '%NROHRU%' OR COLUMN_NAME LIKE '%DESCR2%' OR COLUMN_NAME LIKE '%FERECE%' ORDER BY 1, 2")
    For Each n In nums
        f = Bloque(ws, f, con, "3) Numero " & n & " como HR (cabecera RECHRCA)", _
            "SELECT TOP 20 RHR_NROHRU, RHR_FERECE FROM RECHRCA WHERE RHR_NROHRU LIKE '%" & n & "'")
        f = Bloque(ws, f, con, "   Numero " & n & " en el detalle (RECHRDE: HM, comprobante o N de HR)", _
            "SELECT TOP 20 d.CBT_NROHRU, LTRIM(RTRIM(ISNULL(d.CBT_DESCR2,''))) AS hm, d.CBT_LETCBT, d.CBT_CENEMI, d.CBT_NROCBT, " & _
            "d.RHD_NROCLI, LTRIM(RTRIM(ISNULL(d.CBT_ADIC1,''))) AS fletero FROM RECHRDE d " & _
            "WHERE LTRIM(RTRIM(d.CBT_DESCR2)) = '" & n & "' OR d.CBT_NROHRU LIKE '%" & n & "' OR CAST(d.CBT_NROCBT AS varchar(20)) = '" & n & "'")
    Next
    ws.Columns("A:J").AutoFit
    Application.ScreenUpdating = True
    MsgBox "Listo. Revisa el Excel ""Diagnostico"" que quedo abierto: mandame una captura o guardalo y subilo.", vbInformation
End Sub

' Corre una consulta (como el script, a traves de Excel) y copia el resultado; si falla, anota el error.
Private Function Bloque(ByVal ws As Worksheet, ByVal f As Long, ByVal con As String, ByVal titulo As String, ByVal sql As String) As Long
    Dim wbq As Workbook, qt As Object, datos As Variant
    ws.Cells(f, 1).Value = titulo: ws.Cells(f, 1).Font.Bold = True: ws.Cells(f, 1).Font.Color = RGB(33, 80, 150)
    f = f + 1
    On Error Resume Next
    Set wbq = Workbooks.Add(xlWBATWorksheet)
    Set qt = wbq.Worksheets(1).QueryTables.Add("OLEDB;" & con, wbq.Worksheets(1).Range("A1"), sql)
    qt.BackgroundQuery = False: qt.FieldNames = True: qt.RefreshStyle = 1
    qt.Refresh False
    If Err.Number <> 0 Then
        ws.Cells(f, 1).Value = "Error: " & Err.Description: Err.Clear
    ElseIf qt.ResultRange.Rows.Count < 2 Then
        ws.Cells(f, 1).Value = "(sin resultados)"
    Else
        datos = qt.ResultRange.Value
        ws.Cells(f, 1).Resize(UBound(datos, 1), UBound(datos, 2)).Value = datos
        ws.Cells(f, 1).Resize(1, UBound(datos, 2)).Font.Bold = True
        f = f + UBound(datos, 1) - 1
    End If
    wbq.Close SaveChanges:=False
    On Error GoTo 0
    Bloque = f + 2
End Function

' La cadena de conexion de planilla_hr_recibidas.vbs (linea Const CONEXION = "...").
Private Function ConexionDelScript() As String
    Dim n As Integer, l As String, a As Long
    n = FreeFile
    Open CARPETA & "\planilla_hr_recibidas.vbs" For Input As #n
    Do While Not EOF(n)
        Line Input #n, l
        If Left$(LTrim$(l), 14) = "Const CONEXION" Then
            a = InStr(l, """")
            If a > 0 Then ConexionDelScript = Mid$(l, a + 1, InStrRev(l, """") - a - 1)
            Exit Do
        End If
    Loop
    Close #n
End Function

' Hasta 8 numeros distintos de la columna C (N de HR) de HR_manuales.xlsx, los mas recientes primero.
' Solo digitos ("7644/273" -> 7644 y 273), asi la consulta no puede llevar otra cosa.
Private Function NumerosManuales() As Collection
    Dim res As New Collection, wb As Workbook, ws As Worksheet, ultima As Long, i As Long, p As Variant, s As String
    Set wb = Workbooks.Open(CARPETA & "\HR_manuales.xlsx", 0, True)
    Set ws = wb.Worksheets(1)
    ultima = ws.Cells(ws.Rows.Count, 3).End(xlUp).Row
    For i = ultima To 2 Step -1
        For Each p In Split(Replace(CStr(ws.Cells(i, 3).Value & ""), "-", "/"), "/")
            s = SoloDigitos(CStr(p))
            If Len(s) >= 3 And res.Count < 8 Then
                If Not Esta(res, s) Then res.Add s
            End If
        Next
        If res.Count >= 8 Then Exit For
    Next
    wb.Close SaveChanges:=False
    Set NumerosManuales = res
End Function

Private Function SoloDigitos(ByVal s As String) As String
    Dim i As Long, ch As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch >= "0" And ch <= "9" Then SoloDigitos = SoloDigitos & ch
    Next
End Function

Private Function Esta(ByVal c As Collection, ByVal s As String) As Boolean
    Dim x As Variant
    For Each x In c
        If x = s Then Esta = True: Exit Function
    Next
End Function

Private Function Unidos(ByVal c As Collection) As String
    Dim x As Variant
    For Each x In c
        Unidos = Unidos & IIf(Len(Unidos) > 0, ", ", "") & x
    Next
End Function
