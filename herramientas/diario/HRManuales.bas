Attribute VB_Name = "HRManuales"
' ============================================================================================
'  HR manuales automaticas: completa HR_manuales.xlsx con los embarques cargados DIRECTO en el
'  sistema (comprobantes tipo de pedido "RSV": Cepas, Loginter), asi no hay que pasarlos a mano.
'  Los que entran por interface (tipo "INT") ya salen en la planilla de HR del sistema.
'
'  - Solo LEE la base del sistema (SELECT) con la conexion de planilla_hr_recibidas.vbs.
'  - Del cliente 0 (los que no son cuenta corriente) trae solo los que coinciden con un viaje entregado de la app sin HR:
'    N de embarque, transporte (Adicional 1) y destinatario.
'  - Agrega a HR_manuales.xlsx los embarques que falten (uno por embarque) y, en los que ya estan,
'    solo completa celdas vacias: fecha de recepcion, transporte ("SIN TRANSPORTE") y valor.
'    Nunca borra ni cambia lo que se cargo a mano.
'  - La corre la tarea programada antes de que se arme la planilla de HR (lun a vie 21:45, sab 15:45):
'    ejecutar.vbs hrmanuales. A mano: Alt+F8 -> ActualizarHRManuales.
'  config.ini (opcional): carpetaHR, rsvClientes (codigos de cliente, por defecto 85,66), rsvDias (45), desdeHR.
' ============================================================================================
Option Explicit

Private Const CARPETA_DEF As String = "E:\Usuario\Desktop\DAVID"
Private conf As Object
Private avisos As String                ' viajes de la app que no se encontraron en el cliente 0 (salen en el cartel)

Public Sub ActualizarHRManuales()
    Dim r As String
    r = Actualizar()
    MsgBox r, IIf(Left$(r, 5) = "ERROR", vbExclamation, vbInformation), "HR manuales"
End Sub

Public Sub ActualizarHRManualesProgramado()
    Actualizar
End Sub

' Devuelve el resumen (tambien queda en excel-diario.log).
Private Function Actualizar() As String
    Dim carpeta As String, con As String, grupos As Object, res As String
    On Error GoTo Fallo
    avisos = ""
    LeerConf
    carpeta = conf("carpetaHR")
    con = ConexionHR(carpeta & "\planilla_hr_recibidas.vbs")
    If Len(con) = 0 Then Err.Raise vbObjectError + 11, , "no encontre la linea CONEXION en " & carpeta & "\planilla_hr_recibidas.vbs"
    Set grupos = EmbarquesRSV(con)
    res = Volcar(carpeta & "\HR_manuales.xlsx", grupos)
    Anotar "HR manuales: " & res
    Actualizar = res & avisos
    Exit Function
Fallo:
    res = "ERROR: " & Err.Description
    On Error Resume Next
    Dim w As Workbook
    For Each w In Workbooks
        If StrComp(w.Name, "HR_manuales.xlsx", vbTextCompare) = 0 Then w.Close SaveChanges:=False
    Next
    Application.DisplayAlerts = True
    Anotar "HR manuales: " & res
    Actualizar = res
End Function

' ------------------------------------------------------------------ base del sistema
' Los comprobantes RSV de los ultimos dias, agrupados por embarque, mas los del cliente 0 que son de un viaje de la app.
Private Function EmbarquesRSV(ByVal con As String) As Object
    Dim res As Object, f As Variant
    Set res = CreateObject("Scripting.Dictionary")
    For Each f In Comprobantes(con, "Cbt_TIPPED = 'RSV' AND CBT_NROCLI IN (" & conf("rsvClientes") & ")")
        Agrupar res, Embarque(f("emb"), f("nro")), f
    Next
    AgregarCliente0 con, res
    Set EmbarquesRSV = res
End Function

' Cliente 0 = todos los que no son cuenta corriente: traerlos enteros mezclaria cualquier cosa. Solo entra el comprobante que
' corresponde a un viaje entregado de la app que todavia no tiene HR (ver Corresponde). Si algo falla, sigue sin ellos.
Private Sub AgregarCliente0(ByVal con As String, ByVal grupos As Object)
    Dim viajes As Collection
    On Error GoTo Fallo0
    Set viajes = Application.Run("'" & ThisWorkbook.Name & "'!ViajesParaBuscar")
    If viajes.Count = 0 Then Exit Sub
    ElegirCliente0 viajes, Comprobantes(con, "CBT_NROCLI = 0 AND ISNULL(Cbt_TIPPED,'') <> 'INT' AND LTRIM(RTRIM(ISNULL(CBT_DESCR2,''))) <> ''"), grupos
    Exit Sub
Fallo0:
    Avisar "no se pudieron buscar los del cliente 0 (" & Err.Description & ")."
End Sub

Private Sub Avisar(ByVal msg As String)
    Anotar "HR manuales: aviso, " & msg
    avisos = avisos & vbCrLf & vbCrLf & "Aviso: " & msg
End Sub

' Los comprobantes del cliente 0 que son de alguno de esos viajes. Si coincide el embarque pero no el resto, queda en el log.
Private Sub ElegirCliente0(ByVal viajes As Collection, ByVal filas As Collection, ByVal grupos As Object)
    Dim v As Variant, f As Variant, nn As Variant, falta As String, motivo As String, ok As Boolean, deCero As Object, g As Object
    Set deCero = CreateObject("Scripting.Dictionary")
    For Each v In viajes
        motivo = "": ok = v("enManual")              ' ya esta en HR_manuales: si no aparece en el cliente 0, no se avisa
        For Each f In filas
            For Each nn In v("nums")
                If TieneNumero(Embarque(f("emb"), f("nro")), CStr(nn)) Then
                    falta = NoCoincide(v, f)
                    If Len(falta) > 0 Then
                        motivo = "comprobante " & f("nro") & ": no coincide " & falta
                    ElseIf Not grupos.Exists(CStr(nn)) Or deCero.Exists(CStr(nn)) Then
                        ok = True
                        deCero(CStr(nn)) = True
                        Agrupar grupos, CStr(nn), f
                        Set g = grupos(CStr(nn))
                        g("origen") = v("origen"): g("destino") = v("destino")    ' el remitente es CONTADO: el recorrido, de la app
                        If IsEmpty(g("recep")) Then g("recep") = v("entrega")     ' sin recepcion en el sistema: la entrega de la app
                    End If
                    Exit For
                End If
            Next
        Next
        For Each nn In v("nums")
            If grupos.Exists(CStr(nn)) Then ok = True
        Next
        If Not ok Then
            If Len(motivo) = 0 Then motivo = "no hay comprobante con ese N en el campo Embarque"
            Avisar "embarque " & v("nums")(1) & " (cliente 0) no se agrego, " & motivo & "."
        End If
    Next
End Sub

' "" si el comprobante es de ese viaje; si no, que es lo que no coincide: fecha (30 dias), transporte (Adicional 1)
' o destinatario (nombre o localidad contra el origen o el destino del viaje). El remitente no se mira: en el cliente 0 dice
' CONTADO y la empresa va como destinatario (p. ej. 209: destinatario ROMANEO SRL, viaje ROMANEO SRL - OBERA -> MAIPU).
Private Function NoCoincide(ByVal v As Object, ByVal f As Object) As String
    Dim t As Variant, tte As Boolean
    For Each t In v("transportes")
        If MismaPalabra(CStr(t), f("tte")) Then tte = True
    Next
    If Not IsDate(f("carga")) Then
        NoCoincide = "la fecha"
    ElseIf Abs(DateValue(f("carga")) - v("fecha")) > 30 Then
        NoCoincide = "la fecha (" & Format$(f("carga"), "dd/mm/yyyy") & ")"
    ElseIf Not tte Then
        NoCoincide = "el transporte (Adicional 1: '" & f("tte") & "')"
    ElseIf Not MismaPalabra(v("origen") & " " & v("destino"), f("des") & " " & f("loc")) Then
        NoCoincide = "el destinatario ('" & f("des") & " - " & f("loc") & "' contra '" & v("origen") & " -> " & v("destino") & "')"
    End If
End Function

' Tienen alguna palabra en comun (3 letras o mas, sin contar las genericas)?
Private Function MismaPalabra(ByVal a As String, ByVal b As String) As Boolean
    Dim p As Variant
    Const GENERICAS As String = "|TTE|TRANSPORTE|TRANSPORTES|SRL|DEL|DON|LAS|LOS|SAN|SANTA|EST|CIA|HNOS|"
    b = " " & Palabras(b) & " "
    For Each p In Split(Palabras(a), " ")
        If Len(p) >= 3 And InStr(GENERICAS, "|" & p & "|") = 0 And InStr(b, " " & p & " ") > 0 Then MismaPalabra = True: Exit Function
    Next
End Function

' Mayusculas, sin tildes ni puntos ("S.R.L." = "SRL"), y espacios en lugar de otros signos.
Private Function Palabras(ByVal s As String) As String
    Dim i As Long, ch As String
    s = UCase$(Replace(s, ".", ""))
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        Select Case AscW(ch)
            Case 192 To 197: ch = "A"
            Case 200 To 203: ch = "E"
            Case 204 To 207: ch = "I"
            Case 209: ch = "N"
            Case 210 To 214: ch = "O"
            Case 217 To 220: ch = "U"
            Case 48 To 57, 65 To 90
            Case Else: ch = " "
        End Select
        Palabras = Palabras & ch
    Next
End Function

' El N esta entre los numeros del campo embarque ("278/5682" tiene 278 y 5682)?
Private Function TieneNumero(ByVal emb As String, ByVal n As String) As Boolean
    Dim p As Variant
    For Each p In Split(Palabras(emb), " ")
        If Len(p) > 0 Then If Clave(CStr(p)) = Clave(n) Then TieneNumero = True: Exit Function
    Next
End Function

' Los comprobantes desde Desde() que cumplen la condicion, como lista de Dictionary.
' colBultos y colKilos: columnas de COMPROB de donde salen ("" = no hacen falta).
Private Function Comprobantes(ByVal con As String, ByVal donde As String, Optional ByVal colBultos As String = "", _
                              Optional ByVal colKilos As String = "") As Collection
    Dim cn As Object, rs As Object, sql As String, res As New Collection, f As Object
    sql = "SELECT CBT_NROCBT, CBT_FECCBT, CBT_FECREC, CBT_NROCLI, LTRIM(RTRIM(ISNULL(CBT_NOMRTE,''))) AS rte, " & _
          "LTRIM(RTRIM(ISNULL(CBT_NOMDES,''))) AS des, LTRIM(RTRIM(ISNULL(CBT_LOCDES,''))) AS loc, ISNULL(CBT_FLETE,0) AS flete, " & _
          "LTRIM(RTRIM(ISNULL(CBT_DESCR2,''))) AS emb, LTRIM(RTRIM(ISNULL(CBT_ADIC1,''))) AS tte, " & _
          "CBT_LETCBT, CBT_CENEMI" & IIf(Len(colBultos) > 0, ", [" & colBultos & "] AS bultos", "") & IIf(Len(colKilos) > 0, ", [" & colKilos & "] AS kilos", "") & " " & _
          "FROM COMPROB WHERE " & donde & " " & _
          "AND CBT_FECCBT >= '" & Format$(Desde(), "yyyymmdd") & "' ORDER BY CBT_FECCBT, CBT_NROCBT"
    Set cn = CreateObject("ADODB.Connection")
    cn.ConnectionTimeout = 30
    cn.CommandTimeout = 180
    cn.Open con
    Set rs = cn.Execute(sql)
    Do While Not rs.EOF
        Set f = CreateObject("Scripting.Dictionary")
        f("nro") = CStr(rs.Fields("CBT_NROCBT").Value)
        f("carga") = rs.Fields("CBT_FECCBT").Value
        f("recep") = rs.Fields("CBT_FECREC").Value
        f("cli") = CLng(rs.Fields("CBT_NROCLI").Value)
        f("rte") = CStr(rs.Fields("rte").Value)
        f("des") = CStr(rs.Fields("des").Value)
        f("loc") = CStr(rs.Fields("loc").Value)
        f("flete") = CDbl(rs.Fields("flete").Value)
        f("emb") = CStr(rs.Fields("emb").Value)
        f("tte") = CStr(rs.Fields("tte").Value)
        f("remito") = Trim$(rs.Fields("CBT_LETCBT").Value & "") & " " & Val(rs.Fields("CBT_CENEMI").Value & "") & "-" & Val(f("nro"))
        f("bultos") = Empty: f("kilos") = Empty
        If Len(colBultos) > 0 Then If Not IsNull(rs.Fields("bultos").Value) Then f("bultos") = CDbl(rs.Fields("bultos").Value)
        If Len(colKilos) > 0 Then If Not IsNull(rs.Fields("kilos").Value) Then f("kilos") = CDbl(rs.Fields("kilos").Value)
        res.Add f
        rs.MoveNext
    Loop
    rs.Close
    cn.Close
    Set Comprobantes = res
End Function

' ------------------------------------------------------------------ remitos para la pestana Detalle costclie
' La usa CargasDiarias.bas: para cada HR manual (nums, carga, fletero, origen, destino, valor) devuelve sus remitos del sistema
' (remito, des, loc, bultos, kilos, flete), en el mismo orden; una lista vacia si no se encontraron.
' detalle: la hoja Detalle costclie de la planilla, para saber de que columnas salen los bultos y los kilos.
Public Function RemitosDeManuales(ByVal manuales As Collection, ByVal detalle As Variant) As Collection
    Dim res As New Collection, m As Variant, con As String, colB As String, colK As String, filas As Collection, sinDatos As String, r As Collection
    On Error GoTo FalloR
    If manuales.Count > 0 Then
        LeerConf
        con = ConexionHR(conf("carpetaHR") & "\planilla_hr_recibidas.vbs")
        If Len(con) = 0 Then Err.Raise vbObjectError + 11, , "no encontre la linea CONEXION en planilla_hr_recibidas.vbs"
        BuscarColumnas con, detalle, colB, colK
        Set filas = Comprobantes(con, "((Cbt_TIPPED = 'RSV' AND CBT_NROCLI IN (" & conf("rsvClientes") & ")) OR " & _
            "(CBT_NROCLI = 0 AND ISNULL(Cbt_TIPPED,'') <> 'INT' AND LTRIM(RTRIM(ISNULL(CBT_DESCR2,''))) <> ''))", colB, colK)
        For Each m In manuales
            Set r = RemitosDe(m, filas)
            If r.Count = 0 Then sinDatos = sinDatos & IIf(Len(sinDatos) > 0, ", ", "") & m("embarque")
            res.Add r
        Next
        If Len(sinDatos) > 0 Then Anotar "Aviso: Detalle costclie, HR manuales sin remito en el sistema: " & sinDatos & "."
    End If
    Set RemitosDeManuales = res
    Exit Function
FalloR:
    Anotar "Aviso: Detalle costclie, no se pudieron buscar los remitos de las HR manuales (" & Err.Description & ")."
    Do While res.Count < manuales.Count: res.Add New Collection: Loop
    Set RemitosDeManuales = res
End Function

' Por N (embarque o comprobante) y cliente. Si no hay (el N se escribio a mano y no esta en el sistema): mismo cliente, mismo
' valor (+-1 peso), destino parecido y fecha a 10 dias o menos, solo si hay uno solo.
Private Function RemitosDe(ByVal m As Object, ByVal filas As Collection) As Collection
    Dim res As New Collection, f As Variant, nn As Variant, ok As Boolean
    For Each f In filas
        ok = False
        For Each nn In m("_nums")
            If TieneNumero(Embarque(f("emb"), f("nro")), CStr(nn)) Or Clave(f("nro")) = Clave(CStr(nn)) Then ok = True
        Next
        If ok Then If Cerca(m("carga"), f("carga"), 30) And MismoCliente(m, f) Then res.Add f
    Next
    If res.Count = 0 And Not IsNull(m("valor")) Then
        For Each f In filas
            If f("cli") <> 0 And f("flete") > 0 And Abs(f("flete") - m("valor")) <= 1 Then
                If Cerca(m("carga"), f("carga"), 10) And MismoCliente(m, f) Then
                    If MismaPalabra(m("destino"), Destino(f("des"), f("loc"))) Then res.Add f
                End If
            End If
        Next
        If res.Count > 1 Then Set res = New Collection
    End If
    Set RemitosDe = res
End Function

' Cliente 0: el remitente es CONTADO; se compara el destinatario con el recorrido y, si estan los dos, el transporte.
Private Function MismoCliente(ByVal m As Object, ByVal f As Object) As Boolean
    If f("cli") <> 0 Then
        MismoCliente = MismaPalabra(m("origen"), Origen(f("rte"), f("cli")))
    ElseIf Len(f("tte")) = 0 Or Len(m("fletero")) = 0 Or UCase$(m("fletero")) = "SIN TRANSPORTE" Or MismaPalabra(m("fletero"), f("tte")) Then
        MismoCliente = MismaPalabra(m("origen") & " " & m("destino"), f("des") & " " & f("loc"))
    End If
End Function

Private Function Cerca(ByVal a As Variant, ByVal b As Variant, ByVal dias As Long) As Boolean
    If IsDate(a) And IsDate(b) Then Cerca = Abs(DateValue(a) - DateValue(b)) <= dias
End Function

' En que columnas de COMPROB estan los bultos y los kilos: las que dan lo mismo que la hoja Detalle costclie en remitos que ya
' estan ahi. Queda anotado en el log.
Private Sub BuscarColumnas(ByVal con As String, ByVal detalle As Variant, ByRef colB As String, ByRef colK As String)
    Dim muestras As Object, i As Long, c As Long, cR As Long, cB As Long, cK As Long, p() As String, lista As String
    Dim cn As Object, rs As Object, fd As Object, k As String, s As Object, aB As Object, aK As Object, n As Long, parecidas As String
    Set muestras = CreateObject("Scripting.Dictionary"): Set aB = CreateObject("Scripting.Dictionary"): Set aK = CreateObject("Scripting.Dictionary")
    For c = 1 To UBound(detalle, 2)
        Select Case UCase$(Trim$(detalle(1, c) & ""))
            Case "REMITO": cR = c
            Case "BULTOS": cB = c
            Case "KILOS": cK = c
        End Select
    Next
    If cR = 0 Or cB = 0 Or cK = 0 Then Exit Sub
    For i = UBound(detalle, 1) To 2 Step -1          ' remitos "V 61-7978" con bultos y kilos distintos
        p = Split(Replace(Trim$(detalle(i, cR) & ""), "-", " "), " ")
        If UBound(p) = 2 And muestras.Count < 8 Then
            If IsNumeric(p(1)) And IsNumeric(p(2)) And Val(detalle(i, cB) & "") > 1 And Val(detalle(i, cK) & "") > 1 And Len(p(2)) <= 8 Then
                k = UCase$(p(0)) & "|" & Val(p(1)) & "|" & Val(p(2))
                If Not muestras.Exists(k) Then
                    Set s = CreateObject("Scripting.Dictionary")
                    s("b") = CDbl(detalle(i, cB)): s("k") = CDbl(detalle(i, cK))
                    muestras.Add k, s
                    lista = lista & IIf(Len(lista) > 0, ",", "") & "'" & Right$("00000000" & Val(p(2)), 8) & "'"
                End If
            End If
        End If
    Next
    If muestras.Count > 0 Then
        Set cn = CreateObject("ADODB.Connection")
        cn.ConnectionTimeout = 30: cn.CommandTimeout = 180
        cn.Open con
        Set rs = cn.Execute("SELECT * FROM COMPROB WHERE CBT_NROCBT IN (" & lista & ") AND CBT_FECCBT >= '" & Format$(Date - 120, "yyyymmdd") & "'")
        For Each fd In rs.Fields
            If UCase$(fd.Name) Like "*BUL*" Or UCase$(fd.Name) Like "*KIL*" Or UCase$(fd.Name) Like "*KG*" Then parecidas = parecidas & " " & fd.Name
        Next
        Do While Not rs.EOF
            k = UCase$(Trim$(rs.Fields("CBT_LETCBT").Value & "")) & "|" & Val(rs.Fields("CBT_CENEMI").Value & "") & "|" & Val(rs.Fields("CBT_NROCBT").Value & "")
            If muestras.Exists(k) Then
                n = n + 1
                For Each fd In rs.Fields
                    If VarType(fd.Value) <> vbString And VarType(fd.Value) <> vbDate And IsNumeric(fd.Value) Then
                        If Abs(CDbl(fd.Value) - muestras(k)("b")) < 0.01 Then aB(fd.Name) = aB(fd.Name) + 1
                        If Abs(CDbl(fd.Value) - muestras(k)("k")) < 0.01 Then aK(fd.Name) = aK(fd.Name) + 1
                    End If
                Next
            End If
            rs.MoveNext
        Loop
        rs.Close
        cn.Close
    End If
    colB = MasVeces(aB, n): colK = MasVeces(aK, n)
    If Len(colB) = 0 Or Len(colK) = 0 Then
        Anotar "Aviso: Detalle costclie, no pude ubicar la columna de " & IIf(Len(colB) = 0, "bultos ", "") & IIf(Len(colK) = 0, "kilos ", "") & _
               "en COMPROB (" & n & " remitos comparados; columnas parecidas:" & parecidas & ")."
    Else
        Anotar "Detalle costclie: bultos de " & colB & ", kilos de " & colK & " (" & n & " remitos comparados)."
    End If
End Sub

' La columna que mas veces coincidio, si fue en 2 remitos o mas y en mas de la mitad.
Private Function MasVeces(ByVal d As Object, ByVal n As Long) As String
    Dim k As Variant, m As Long
    For Each k In d.Keys
        If d(k) >= 2 And d(k) * 2 > n And d(k) > m Then m = d(k): MasVeces = k
    Next
End Function

' Suma un comprobante a su embarque k (un embarque puede tener varios remitos).
Private Sub Agrupar(ByVal grupos As Object, ByVal k As String, ByVal f As Object)
    Dim g As Object, fe As Variant
    If grupos.Exists(k) Then
        Set g = grupos(k)
    Else
        Set g = CreateObject("Scripting.Dictionary")
        g("hr") = k: g("nro") = f("nro"): g("carga") = Empty: g("recep") = Empty
        g("valor") = 0#: g("remitos") = 0: g("tte") = ""
        g("origen") = Origen(f("rte"), f("cli"))
        g("destino") = Destino(f("des"), f("loc"))
        grupos.Add k, g
    End If
    g("remitos") = g("remitos") + 1
    g("valor") = g("valor") + f("flete")
    If Len(g("tte")) = 0 Then g("tte") = f("tte")
    fe = f("carga")
    If IsDate(fe) Then
        If IsEmpty(g("carga")) Then
            g("carga") = DateValue(fe)
        ElseIf DateValue(fe) < g("carga") Then
            g("carga") = DateValue(fe)
        End If
    End If
    fe = f("recep")                             ' recepcion (vacia = 01/01/1900)
    If IsDate(fe) Then
        If Year(fe) >= 2000 Then
            If IsEmpty(g("recep")) Then
                g("recep") = DateValue(fe)
            ElseIf DateValue(fe) > g("recep") Then
                g("recep") = DateValue(fe)
            End If
        End If
    End If
End Sub

' Desde cuando se buscan: los ultimos rsvDias dias, pero nunca antes de desdeHR (cuando se empezo a usar la app).
Private Function Desde() As Date
    Dim d As Date, p() As String
    d = Date - CLng(conf("rsvDias"))
    p = Split(conf("desdeHR"), "-")
    If UBound(p) = 2 Then
        If IsNumeric(p(0)) And IsNumeric(p(1)) And IsNumeric(p(2)) Then
            If DateSerial(CInt(p(0)), CInt(p(1)), CInt(p(2))) > d Then d = DateSerial(CInt(p(0)), CInt(p(1)), CInt(p(2)))
        End If
    End If
    Desde = d
End Function

' N de embarque: el campo Embarque/Planilla/Hoja del remito (CBT_DESCR2); si no tiene uno valido, el N de comprobante.
Private Function Embarque(ByVal emb As String, ByVal nro As String) As String
    Dim d As String
    d = Digitos(emb)
    ' Formato del sistema: Embarque/Planilla/Hoja en un solo campo, 10 digitos cada uno ("0000005097000..." -> 5097)
    If Len(emb) > 15 And d = emb Then emb = Left$(emb, 10): d = emb
    If Len(emb) > 0 And Len(emb) <= 15 And Len(d) > 0 Then
        If Val(d) > 0 Then
            If d = emb Then Embarque = Clave(d) Else Embarque = emb
            Exit Function
        End If
    End If
    Embarque = nro
End Function

Private Function Origen(ByVal rte As String, ByVal cli As Long) As String
    If InStr(1, rte, "LOGINTER", vbTextCompare) > 0 Or cli = 66 Then
        Origen = "LOGINTER"
    ElseIf InStr(1, rte, "CEPAS", vbTextCompare) > 0 Or cli = 85 Then
        Origen = "CEPAS"
    Else
        Origen = Trim$(Replace(rte, "*", ""))
    End If
End Function

Private Function Destino(ByVal des As String, ByVal loc As String) As String
    If UCase$(des) Like "ADA S*" Then
        Destino = "ADA CTES"
    ElseIf Len(loc) > 0 Then
        Destino = des & " - " & loc
    Else
        Destino = des
    End If
End Function

' ------------------------------------------------------------------ HR_manuales.xlsx
Private Function Volcar(ByVal archivo As String, ByVal grupos As Object) As String
    Dim wb As Workbook, ws As Worksheet, ultima As Long, i As Long, fila As Long, k As Variant, g As Object
    Dim hay As Object, nuevas As Long, completadas As Long, c As Boolean, lista As String, cargadas As Long, usadas As Object
    If Dir(archivo) = "" Then Err.Raise vbObjectError + 12, , "no existe " & archivo
    Application.DisplayAlerts = False
    Set wb = Workbooks.Open(archivo, 0, False)
    If wb.ReadOnly Then
        wb.Close SaveChanges:=False
        Application.DisplayAlerts = True
        Err.Raise vbObjectError + 13, , "HR_manuales.xlsx esta abierto por otra persona; no se pudo actualizar"
    End If
    Set ws = wb.Worksheets(1)
    ultima = ws.Cells(ws.Rows.Count, 3).End(xlUp).Row

    ' N de HR que ya estan (columna C) -> fila
    Set hay = CreateObject("Scripting.Dictionary")
    For i = 2 To ultima
        k = Clave(CStr(ws.Cells(i, 3).Value & ""))
        If Len(k) > 0 And Not hay.Exists(k) Then hay.Add k, i
    Next

    cargadas = ultima                       ' filas que ya estaban (para buscar parecidas)
    Set usadas = CreateObject("Scripting.Dictionary")
    For Each k In grupos.Keys
        Set g = grupos(k)
        fila = 0
        If hay.Exists(Clave(g("hr"))) Then
            fila = hay(Clave(g("hr")))
        ElseIf hay.Exists(Clave(g("nro"))) Then
            fila = hay(Clave(g("nro")))
        Else
            fila = Parecida(ws, cargadas, g, usadas)   ' cargada a mano con otro numero
        End If
        If fila > 0 Then usadas(fila) = True
        If fila > 0 Then
            ' ya estaba: solo se completan celdas vacias
            c = False
            If IsEmpty(ws.Cells(fila, 2).Value) And Not IsEmpty(g("recep")) Then ws.Cells(fila, 2).Value = g("recep"): c = True
            If Len(g("tte")) > 0 And (Len(Trim$(ws.Cells(fila, 4).Value & "")) = 0 Or UCase$(Trim$(ws.Cells(fila, 4).Value & "")) = "SIN TRANSPORTE") Then
                ws.Cells(fila, 4).Value = g("tte"): c = True
            End If
            If g("valor") > 0 And Val(ws.Cells(fila, 7).Value & "") = 0 Then ws.Cells(fila, 7).Value = g("valor"): c = True
            If c Then completadas = completadas + 1
        Else
            ultima = ultima + 1
            If ultima > 2 Then
                ws.Rows(ultima - 1).Copy
                ws.Rows(ultima).PasteSpecial xlPasteFormats
                Application.CutCopyMode = False
            End If
            ws.Cells(ultima, 1).Value = g("carga")
            If Not IsEmpty(g("recep")) Then ws.Cells(ultima, 2).Value = g("recep")
            If g("hr") Like "*[!0-9]*" Then ws.Cells(ultima, 3).Value = "'" & g("hr") Else ws.Cells(ultima, 3).Value = CDbl(g("hr"))
            ws.Cells(ultima, 4).Value = IIf(Len(g("tte")) > 0, g("tte"), "SIN TRANSPORTE")
            ws.Cells(ultima, 5).Value = g("origen")
            ws.Cells(ultima, 6).Value = g("destino")
            ws.Cells(ultima, 7).Value = g("valor")
            ws.Cells(ultima, 8).Value = g("remitos")
            hay(Clave(g("hr"))) = ultima
            nuevas = nuevas + 1
            lista = lista & IIf(Len(lista) > 0, ", ", "") & g("hr")
        End If
    Next

    If nuevas + completadas > 0 Then wb.Save
    wb.Close SaveChanges:=False
    Application.DisplayAlerts = True
    Volcar = grupos.Count & " embarques RSV en el sistema; " & nuevas & " agregados" & _
             IIf(nuevas > 0, " (" & lista & ")", "") & "; " & completadas & " completados."
End Function

'Una fila ya cargada (a mano, con otro N de HR) del mismo embarque: mismo origen, mismo valor (+-1 peso),
' fecha de carga a 10 dias o menos y la primera palabra del destino (4 letras o mas) dentro del destino del sistema.
Private Function Parecida(ByVal ws As Worksheet, ByVal hasta As Long, ByVal g As Object, ByVal usadas As Object) As Long
    Dim i As Long, w As String, d As Variant
    For i = 2 To hasta
        If Not usadas.Exists(i) Then
            If StrComp(Trim$(ws.Cells(i, 5).Value & ""), g("origen"), vbTextCompare) = 0 And IsNumeric(ws.Cells(i, 7).Value) Then
                If Abs(CDbl(ws.Cells(i, 7).Value) - g("valor")) <= 1 Then
                    d = ws.Cells(i, 1).Value
                    If IsDate(d) And Not IsEmpty(g("carga")) Then
                        If Abs(CDate(d) - g("carga")) <= 10 Then
                            w = PrimeraPalabra(ws.Cells(i, 6).Value & "")
                            If Len(w) >= 4 And InStr(1, g("destino"), w, vbTextCompare) > 0 Then Parecida = i: Exit Function
                        End If
                    End If
                End If
            End If
        End If
    Next
End Function

Private Function PrimeraPalabra(ByVal s As String) As String
    Dim p As Variant
    For Each p In Split(Replace(Replace(UCase$(Trim$(s)), "-", " "), ".", " "), " ")
        If Len(p) >= 4 Then PrimeraPalabra = p: Exit Function
    Next
End Function

' ------------------------------------------------------------------ auxiliares
' Para comparar numeros de HR: solo digitos y sin ceros adelante ("0006709" = "6709"); si tiene letras, tal cual.
Private Function Clave(ByVal s As String) As String
    s = Trim$(s)
    If Len(s) > 0 And Digitos(s) = s Then
        Do While Len(s) > 1 And Left$(s, 1) = "0": s = Mid$(s, 2): Loop
    End If
    Clave = UCase$(s)
End Function

Private Function Digitos(ByVal s As String) As String
    Dim i As Long, ch As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch >= "0" And ch <= "9" Then Digitos = Digitos & ch
    Next
End Function

' La cadena de conexion de planilla_hr_recibidas.vbs (linea Const CONEXION = "...").
Private Function ConexionHR(ByVal archivo As String) As String
    Dim n As Integer, l As String, a As Long
    If Dir(archivo) = "" Then Exit Function
    n = FreeFile
    Open archivo For Input As #n
    Do While Not EOF(n)
        Line Input #n, l
        If Left$(LTrim$(l), 14) = "Const CONEXION" Then
            a = InStr(l, """")
            If a > 0 Then ConexionHR = Replace(Mid$(l, a + 1, InStrRev(l, """") - a - 1), """""", """")
            Exit Do
        End If
    Loop
    Close #n
End Function

' config.ini (el mismo del Excel diario); todo es opcional para esta macro.
Private Sub LeerConf()
    Dim f As String, st As Object, txt As String, lineas() As String, i As Long, l As String, p As Long
    Set conf = CreateObject("Scripting.Dictionary")
    conf.CompareMode = 1
    conf("carpetaHR") = CARPETA_DEF
    conf("rsvClientes") = "85,66"          ' 85 = Cepas, 66 = Fratelli Branca (Loginter)
    conf("rsvDias") = "45"
    conf("desdeHR") = "2026-11-23"         ' igual que el Excel diario y la app
    f = ThisWorkbook.Path & "\config.ini"
    If Dir(f) <> "" Then
        Set st = CreateObject("ADODB.Stream")
        st.Type = 2: st.Charset = "utf-8": st.Open: st.LoadFromFile f
        txt = st.ReadText: st.Close
        lineas = Split(Replace(txt, vbCr, ""), vbLf)
        For i = 0 To UBound(lineas)
            l = Trim$(lineas(i))
            If Len(l) > 0 And Left$(l, 1) <> "#" And Left$(l, 1) <> ";" Then
                p = InStr(l, "=")
                If p > 1 Then
                    If Len(Trim$(Mid$(l, p + 1))) > 0 Then conf(Trim$(Left$(l, p - 1))) = Trim$(Mid$(l, p + 1))
                End If
            End If
        Next
    End If
    ' solo digitos y comas (va dentro de la consulta)
    If Len(conf("rsvClientes")) = 0 Or conf("rsvClientes") Like "*[!0-9,]*" Then conf("rsvClientes") = "85,66"
    If Not IsNumeric(conf("rsvDias")) Then conf("rsvDias") = "45"
End Sub

Private Sub Anotar(ByVal msg As String)
    Dim n As Integer
    Debug.Print msg
    On Error Resume Next
    n = FreeFile
    Open ThisWorkbook.Path & "\excel-diario.log" For Append As #n
    Print #n, Format$(Now, "dd/mm/yyyy hh:nn:ss") & " - " & msg
    Close #n
End Sub
