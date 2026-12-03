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

    ' --- vuelta 3: las ultimas filas de HR_manuales contra los comprobantes "V" (viaje completo) ---
    f = FilasManuales(ws, f, "1) Ultimas 15 filas de HR_manuales.xlsx (para comparar)")
    f = Bloque(ws, f, con, "2) Tipos de comprobante desde el 01/11 (letra, centro emisor, tipo de pedido, cantidad)", _
        "SELECT CBT_LETCBT, CBT_CENEMI, Cbt_TIPPED, COUNT(*) AS cant, SUM(CASE WHEN ISNULL(CBT_ADIC1,'') <> '' THEN 1 ELSE 0 END) AS con_transporte " & _
        "FROM COMPROB WHERE CBT_FECCBT >= '20261101' GROUP BY CBT_LETCBT, CBT_CENEMI, Cbt_TIPPED ORDER BY COUNT(*) DESC")
    f = Bloque(ws, f, con, "3) Comprobantes letra V desde el 01/10 (como el 5097 de Cepas con TTE DACOS)", _
        "SELECT TOP 80 CBT_LETCBT, CBT_CENEMI, CBT_NROCBT, CBT_FECCBT, CBT_FEENTR, CBT_NROCLI, CBT_NOMRTE, CBT_NOMDES, CBT_LOCDES, CBT_BULTOS, CBT_KILOSA, " & _
        "CBT_FLETE, CBT_VADESE, CBT_NROHRU, 'n' + LTRIM(RTRIM(ISNULL(CBT_DESCR2,''))) AS descr2, LTRIM(RTRIM(ISNULL(CBT_ADIC1,''))) AS adic1, " & _
        "LTRIM(RTRIM(ISNULL(CBT_ADIC2,''))) AS adic2, CBT_ESTADO, Cbt_TIPPED, CBT_USUARI " & _
        "FROM COMPROB WHERE CBT_LETCBT = 'V' AND CBT_FECCBT >= '20261001' ORDER BY CBT_FECCBT DESC")
    f = Bloque(ws, f, con, "4) Comprobantes desde el 01/11 con transporte escrito (ADIC1), que no sean letra V", _
        "SELECT TOP 40 CBT_LETCBT, CBT_CENEMI, CBT_NROCBT, CBT_FECCBT, CBT_NROCLI, CBT_NOMRTE, CBT_NOMDES, CBT_LOCDES, CBT_FLETE, CBT_NROHRU, " & _
        "'n' + LTRIM(RTRIM(ISNULL(CBT_DESCR2,''))) AS descr2, LTRIM(RTRIM(ISNULL(CBT_ADIC1,''))) AS adic1, Cbt_TIPPED " & _
        "FROM COMPROB WHERE CBT_LETCBT <> 'V' AND ISNULL(CBT_ADIC1,'') <> '' AND CBT_FECCBT >= '20261101' ORDER BY CBT_FECCBT DESC")
    f = Bloque(ws, f, con, "5) HR del emisor 9999 desde el 12/11 (resumen por HR)", _
        "SELECT 'n' + c.RHR_NROHRU AS hr, c.RHR_FERECE, d.RHD_NROCLI, COUNT(*) AS remitos, SUM(ISNULL(d.CBT_BULTOS,0)) AS bultos, " & _
        "MIN(ISNULL(d.CBT_LOCDES,'')) AS una_localidad FROM RECHRCA c INNER JOIN RECHRDE d ON d.CBT_NROHRU = c.RHR_NROHRU " & _
        "WHERE LEFT(c.RHR_NROHRU,4) = '9999' AND c.RHR_FERECE >= '20261112' GROUP BY c.RHR_NROHRU, c.RHR_FERECE, d.RHD_NROCLI ORDER BY c.RHR_FERECE")
    ws.Columns("A:N").AutoFit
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

' Copia las ultimas 15 filas (columnas A a J) de HR_manuales.xlsx.
Private Function FilasManuales(ByVal ws As Worksheet, ByVal f As Long, ByVal titulo As String) As Long
    Dim wb As Workbook, h As Worksheet, ultima As Long, desde As Long
    ws.Cells(f, 1).Value = titulo: ws.Cells(f, 1).Font.Bold = True: ws.Cells(f, 1).Font.Color = RGB(33, 80, 150)
    f = f + 1
    On Error Resume Next
    Set wb = Workbooks.Open(CARPETA & "\HR_manuales.xlsx", 0, True)
    If wb Is Nothing Then ws.Cells(f, 1).Value = "Error: no pude abrir HR_manuales.xlsx": FilasManuales = f + 2: Exit Function
    Set h = wb.Worksheets(1)
    ultima = h.Cells(h.Rows.Count, 3).End(xlUp).Row
    desde = ultima - 14: If desde < 2 Then desde = 2
    ws.Range(ws.Cells(f, 1), ws.Cells(f + ultima - desde + 1, 10)).NumberFormat = "@"
    h.Range(h.Cells(1, 1), h.Cells(1, 10)).Copy
    ws.Cells(f, 1).PasteSpecial xlPasteValues
    ws.Cells(f, 1).Resize(1, 10).Font.Bold = True
    h.Range(h.Cells(desde, 1), h.Cells(ultima, 10)).Copy
    ws.Cells(f + 1, 1).PasteSpecial xlPasteValuesAndNumberFormats
    Application.CutCopyMode = False
    wb.Close SaveChanges:=False
    On Error GoTo 0
    FilasManuales = f + ultima - desde + 3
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
