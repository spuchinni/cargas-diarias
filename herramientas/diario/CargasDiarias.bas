Attribute VB_Name = "CargasDiarias"
' ============================================================================================
'  Gestion de Cargas - Excel diario (macro VBA, sin Node ni nada para instalar)
'
'  1) Entra a Firebase con el usuario robot (API REST).
'  2) Si en carpetaHR esta la planilla de HR recibidas de las ultimas horas, la sube a la app
'     (igual que el boton "HR recibidas").
'  3) Baja los viajes de los ultimos "dias" dias mas los abiertos y guarda "salida"
'     (CARGAS DIARIAS.xlsx) con las mismas columnas que "Exportar a Excel" de la app
'     y la hoja "HR sin viaje".
'
'  Configuracion: config.ini en la misma carpeta que este libro (ver config.ejemplo.ini).
'  A mano: Alt+F8 -> GenerarCargasDiarias. Programado: ejecutar.vbs llama a EjecutarProgramado.
'  El cruce es una copia de js/cruce.js y js/reporte.js de la app: si se cambia alla, cambiarlo aca.
' ============================================================================================
Option Explicit

Private Const API_KEY As String = "AIzaSyDoccc5XBlrXND_U5uSBBrLRHE2DWl0tdQ"   ' js/config.js (no es secreta)
Private Const PROYECTO As String = "cargas-diarias-f8a9a"
Private Const DOMINIO As String = "gestion-cargas.ada"                       ' js/datos.js
Private Const LIMITE_HS As Long = 24
Private Const DIAS_SIN_RECEP As Long = 7
Private Const VENTANA_FLETERO As Long = 10
Private Const VENTANA_EMBARQUE As Long = 30

Private cfg As Object                 ' configuracion (config.ini)
Private hrManuales As Collection     ' filas de HR_manuales.xlsx (los embarques cargados directo en el sistema)
Private silencioso As Boolean         ' True = corre desde la tarea programada (sin carteles)
Private mailKPIs As String, mailSecciones As String, mailHTML As String, mailAlertas As Long   ' cuerpo del mail (lo arma el Resumen)
Private jsS As String, jsP As Long, jsBarra As Long   ' lector de JSON

' ------------------------------------------------------------------ entradas
Public Sub GenerarCargasDiarias()
    Correr False
End Sub

Public Sub EjecutarProgramado()
    Correr True
End Sub

Private Sub Correr(ByVal sinCarteles As Boolean)
    Dim hoyS As String, desde As String, desdeDatos As String, token As String, subidas As Long
    Dim fleteros As Collection, lugaresCol As Collection, choferes As Collection, viajes As Collection, recs As Collection
    Dim cruce As Object, filas As Long, libroHR As Object, facturas As Collection
    silencioso = sinCarteles
    On Error GoTo Fallo
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    LeerConfig
    hoyS = Format$(Date, "yyyy-mm-dd")
    desde = SumarDias(hoyS, -CLng(cfg("dias")))
    Escribir "Inicio. Viajes desde " & desde & " -> " & cfg("salida")

    token = Entrar(cfg("usuario"), cfg("clave"))
    Set libroHR = CargarPlanillaHR(token, subidas)
    Set hrManuales = LeerHRManuales()
    ' para el cruce y las alertas se bajan todos los viajes desde desdeHR (una alerta sin resolver no desaparece a los
    ' "dias" dias); la pestana Viajes sigue mostrando solo los ultimos "dias"
    desdeDatos = desde
    If Len(cfg("desdeHR")) = 10 And cfg("desdeHR") < desdeDatos Then desdeDatos = cfg("desdeHR")

    Set fleteros = Consultar(token, "fleteros", "")
    Set lugaresCol = Consultar(token, "lugares", "")
    Set choferes = Consultar(token, "choferes", "")
    Set viajes = UnirPorId(Consultar(token, "viajes", Filtro("ultima", "GREATER_THAN_OR_EQUAL", FsTexto(desdeDatos))), _
                           Consultar(token, "viajes", Filtro("cerrado", "EQUAL", "{""booleanValue"":false}")))
    Set recs = Consultar(token, "recepciones", Filtro("fecha", "GREATER_THAN_OR_EQUAL", FsTexto(SumarDias(desdeDatos, -5))))
    Set recs = Vigentes(recs)
    Set facturas = Consultar(token, "facturas", "")     ' facturas de los transportes (pantalla Facturacion de la app)

    Set cruce = CalcularCruce(viajes, recs, fleteros, lugaresCol, hoyS)
    filas = GuardarExcel(viajes, cruce, fleteros, lugaresCol, choferes, desde, cfg("salida"), libroHR, hoyS, facturas)

    Escribir "OK Guardado " & cfg("salida") & " (" & filas & " tramos, " & viajes.Count & " viajes" & _
             IIf(subidas >= 0, ", HR subida: " & subidas & " recepciones", "") & ")."

    ' mail del reporte (Outlook): programado, siempre; a mano, solo si se confirma
    Dim estadoMail As String
    If Len(cfg("mailPara")) > 0 Then
        If silencioso Then
            estadoMail = EnviarMail(cfg("salida"), hoyS)
        ElseIf MsgBox("Excel listo. " & ChrW(191) & "Mando tambi" & ChrW(233) & "n el mail del reporte a " & cfg("mailPara") & "?", vbYesNo + vbQuestion, "Gestion de Cargas") = vbYes Then
            estadoMail = EnviarMail(cfg("salida"), hoyS)
        Else
            estadoMail = "Mail no enviado (se eligio no mandarlo)."
        End If
    End If
    Terminar
    If Not silencioso Then MsgBox "Listo: se guardo " & cfg("salida") & vbCrLf & filas & " tramos." & IIf(Len(estadoMail) > 0, vbCrLf & estadoMail, ""), vbInformation, "Gestion de Cargas"
    Exit Sub
Fallo:
    Dim msg As String: msg = Err.Description
    On Error Resume Next
    Escribir "ERROR: " & msg
    Terminar
    If Not silencioso Then MsgBox "No se pudo generar el Excel:" & vbCrLf & msg, vbExclamation, "Gestion de Cargas"
End Sub

' La usa HRManuales.bas (cliente 0): los tramos entregados en la app que no estan en la planilla de HR, con los datos para
' buscar su comprobante en el sistema: nums (N de embarque), fecha, entrega, transportes (nombre, alias y chofer), origen, destino, enManual.
Public Function ViajesParaBuscar() As Collection
    Dim res As New Collection, token As String, fleteros As Collection, lugaresCol As Collection, choferes As Collection
    Dim viajes As Collection, recs As Collection, cruce As Object, s As Variant, x As Object, d As Object, f As Variant
    Dim nomL As Object, nomC As Object, trans As Collection
    LeerConfig
    token = Entrar(cfg("usuario"), cfg("clave"))
    Set fleteros = Consultar(token, "fleteros", "")
    Set lugaresCol = Consultar(token, "lugares", "")
    Set choferes = Consultar(token, "choferes", "")
    Set viajes = UnirPorId(Consultar(token, "viajes", Filtro("ultima", "GREATER_THAN_OR_EQUAL", FsTexto(cfg("desdeHR")))), _
                           Consultar(token, "viajes", Filtro("cerrado", "EQUAL", "{""booleanValue"":false}")))
    Set recs = Consultar(token, "recepciones", Filtro("fecha", "GREATER_THAN_OR_EQUAL", FsTexto(SumarDias(cfg("desdeHR"), -5))))
    Set recs = Vigentes(recs)
    Set hrManuales = LeerHRManuales()
    Set nomL = Nombres(TodosLugares(lugaresCol)): Set nomC = Nombres(choferes)
    Set cruce = CalcularCruce(viajes, recs, fleteros, lugaresCol, Format$(Date, "yyyy-mm-dd"))
    For Each s In ViajesSinHR(cruce, TramosPlanos(viajes))
        Set x = s("x")
        If NumerosEmbarque(x("embarque")).Count > 0 Then
            Set trans = New Collection
            For Each f In fleteros
                If f("id") = x("fletero") Then Set trans = NombresDe(f)
            Next
            If Len(Nombre(nomC, Txt(x("viaje"), "chofer"))) > 0 Then trans.Add Nombre(nomC, Txt(x("viaje"), "chofer"))
            Set d = NuevoDict()
            Set d("nums") = NumerosEmbarque(x("embarque"))
            Set d("transportes") = trans
            d("enManual") = s("enManual")              ' ya esta en HR_manuales
            d("fecha") = FechaDe(x("fecha")): d("entrega") = FechaDe(s("fecha"))
            d("origen") = Unir(nomL, Lista(x("tramo"), "origenes")): d("destino") = Unir(nomL, Lista(x("tramo"), "destinos"))
            res.Add d
        End If
    Next
    Set ViajesParaBuscar = res
End Function

Private Sub Terminar()
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
End Sub

' ------------------------------------------------------------------ configuracion y log
Private Sub LeerConfig()
    Dim f As String, st As Object, txt As String, lineas() As String, i As Long, l As String, p As Long
    Set cfg = CreateObject("Scripting.Dictionary")
    cfg.CompareMode = 1
    cfg("dias") = "30"
    cfg("salida") = "\\192.168.10.105\ada s.a\CARGAS DIARIAS.xlsx"
    cfg("carpetaHR") = ""
    cfg("horasHR") = "36"
    cfg("desdeHR") = "2026-11-23"          ' cruce con HR desde la ultima semana de noviembre (igual que la app)
    cfg("ignorarHR") = "824509, 6709"      ' HR que no salen en las alertas (de noviembre, antes de usar la app)
    cfg("mailPara") = ""                   ' sin destinatarios no se manda mail
    cfg("mailCC") = ""
    f = ThisWorkbook.Path & "\config.ini"
    If Dir(f) = "" Then Err.Raise vbObjectError + 1, , "Falta config.ini al lado de este libro (copiar config.ejemplo.ini y completarlo)."
    Set st = CreateObject("ADODB.Stream")          ' lee UTF-8 (lo que guarda el Bloc de notas)
    st.Type = 2: st.Charset = "utf-8": st.Open: st.LoadFromFile f
    txt = st.ReadText: st.Close
    lineas = Split(Replace(txt, vbCr, ""), vbLf)
    For i = 0 To UBound(lineas)
        l = Trim$(lineas(i))
        If Len(l) > 0 And Left$(l, 1) <> "#" And Left$(l, 1) <> ";" Then
            p = InStr(l, "=")
            If p > 1 Then cfg(Trim$(Left$(l, p - 1))) = Trim$(Mid$(l, p + 1))
        End If
    Next
    If Len(cfg("usuario")) = 0 Or Len(cfg("clave")) = 0 Then Err.Raise vbObjectError + 2, , "En config.ini faltan usuario o clave del robot."
End Sub

Private Sub Escribir(ByVal msg As String)
    Dim n As Integer
    Debug.Print msg
    On Error Resume Next
    n = FreeFile
    Open ThisWorkbook.Path & "\excel-diario.log" For Append As #n
    Print #n, Format$(Now, "dd/mm/yyyy hh:nn:ss") & " - " & msg
    Close #n
End Sub

' ------------------------------------------------------------------ Firebase (REST)
Private Function DocsUrl() As String
    DocsUrl = "https://firestore.googleapis.com/v1/projects/" & PROYECTO & "/databases/(default)/documents"
End Function

Private Function Pedir(ByVal metodo As String, ByVal url As String, ByVal cuerpo As String, ByVal token As String, ByRef estado As Long) As String
    Dim x As Object
    Set x = CreateObject("MSXML2.XMLHTTP.6.0")       ' usa el proxy de Windows, como el navegador
    x.Open metodo, url, False
    x.setRequestHeader "Content-Type", "application/json; charset=utf-8"
    x.setRequestHeader "Cache-Control", "no-cache"
    x.setRequestHeader "Pragma", "no-cache"
    If Len(token) > 0 Then x.setRequestHeader "Authorization", "Bearer " & token
    If Len(cuerpo) > 0 Then x.send cuerpo Else x.send
    estado = x.Status
    Pedir = x.responseText
End Function

Private Function PedirOk(ByVal metodo As String, ByVal url As String, ByVal cuerpo As String, ByVal token As String) As String
    Dim st As Long, r As String, j As Variant, m As String
    r = Pedir(metodo, url, cuerpo, token, st)
    If st < 200 Or st >= 300 Then
        m = Left$(r, 300)
        On Error Resume Next
        Set j = ParseJson(r)
        If IsObject(j) Then If j.Exists("error") Then m = j("error")("message")
        On Error GoTo 0
        Err.Raise vbObjectError + 10, , "Firebase respondio " & st & ": " & m
    End If
    PedirOk = r
End Function

' Inicia sesion: "robot" -> logins/robot dice con que cuenta entra; devuelve el token.
Private Function Entrar(ByVal usuario As String, ByVal clave As String) As String
    Dim mail As String, st As Long, r As String, j As Object
    usuario = LCase$(Trim$(usuario))
    If InStr(usuario, "@") > 0 Then mail = usuario Else mail = usuario & "@" & DOMINIO
    r = Pedir("GET", DocsUrl() & "/logins/" & usuario, "", "", st)
    If st = 200 Then
        Set j = ParseJson(r)
        If j.Exists("fields") Then If j("fields").Exists("email") Then mail = j("fields")("email")("stringValue")
    End If
    r = PedirOk("POST", "https://identitytoolkit.googleapis.com/v1/accounts:signInWithPassword?key=" & API_KEY, _
                "{""email"":" & JStr(LCase$(mail)) & ",""password"":" & JStr(clave) & ",""returnSecureToken"":true}", "")
    Set j = ParseJson(r)
    Entrar = j("idToken")
End Function

Private Function Filtro(ByVal campo As String, ByVal op As String, ByVal valorJson As String) As String
    Filtro = "{""fieldFilter"":{""field"":{""fieldPath"":""" & campo & """},""op"":""" & op & """,""value"":" & valorJson & "}}"
End Function

' Todos los documentos de una coleccion (con filtro opcional), ya convertidos a Dictionary con "id".
Private Function Consultar(ByVal token As String, ByVal coleccion As String, ByVal donde As String) As Collection
    Dim cuerpo As String, r As String, resp As Variant, it As Variant, doc As Object, d As Object, nom As String
    Dim res As New Collection
    cuerpo = "{""structuredQuery"":{""from"":[{""collectionId"":""" & coleccion & """}]"
    If Len(donde) > 0 Then cuerpo = cuerpo & ",""where"":" & donde
    cuerpo = cuerpo & "}}"
    r = PedirOk("POST", DocsUrl() & ":runQuery", cuerpo, token)
    Set resp = ParseJson(r)
    For Each it In resp
        If it.Exists("document") Then
            Set doc = it("document")
            If doc.Exists("fields") Then Set d = FsCampos(doc("fields")) Else Set d = NuevoDict()
            nom = doc("name")
            Poner d, "id", Mid$(nom, InStrRev(nom, "/") + 1)
            res.Add d
        End If
    Next
    Set Consultar = res
End Function

Private Function UnirPorId(ByVal a As Collection, ByVal b As Collection) As Collection
    Dim vistos As Object, res As New Collection, x As Variant
    Set vistos = NuevoDict()
    For Each x In a
        If Not vistos.Exists(x("id")) Then vistos.Add x("id"), True: res.Add x
    Next
    For Each x In b
        If Not vistos.Exists(x("id")) Then vistos.Add x("id"), True: res.Add x
    Next
    Set UnirPorId = res
End Function

' Valores de Firestore -> VBA (texto, numero, booleano, Null, Dictionary, Collection).
Private Function FsCampos(ByVal campos As Object) As Object
    Dim d As Object, k As Variant
    Set d = NuevoDict()
    For Each k In campos.Keys
        Poner d, CStr(k), FsValor(campos(k))
    Next
    Set FsCampos = d
End Function

Private Function FsValor(ByVal v As Object) As Variant
    Dim c As Collection, e As Variant
    If v.Exists("stringValue") Then
        FsValor = v("stringValue")
    ElseIf v.Exists("integerValue") Then
        FsValor = CDbl(Val(v("integerValue")))
    ElseIf v.Exists("doubleValue") Then
        FsValor = CDbl(v("doubleValue"))
    ElseIf v.Exists("booleanValue") Then
        FsValor = CBool(v("booleanValue"))
    ElseIf v.Exists("timestampValue") Then
        FsValor = MsDesdeIso(v("timestampValue"))
    ElseIf v.Exists("mapValue") Then
        If v("mapValue").Exists("fields") Then Set FsValor = FsCampos(v("mapValue")("fields")) Else Set FsValor = NuevoDict()
    ElseIf v.Exists("arrayValue") Then
        Set c = New Collection
        If v("arrayValue").Exists("values") Then
            For Each e In v("arrayValue")("values")
                c.Add FsValor(e)
            Next
        End If
        Set FsValor = c
    Else
        FsValor = Null
    End If
End Function

Private Function MsDesdeIso(ByVal s As String) As Double   ' "2026-12-02T15:04:05.123Z" -> milisegundos
    Dim f As Date
    f = DateSerial(CInt(Left$(s, 4)), CInt(Mid$(s, 6, 2)), CInt(Mid$(s, 9, 2))) + _
        TimeSerial(CInt(Mid$(s, 12, 2)), CInt(Mid$(s, 15, 2)), CInt(Mid$(s, 18, 2)))
    MsDesdeIso = Round((f - DateSerial(1970, 1, 1)) * 86400000#, 0)
End Function

Private Function FsDoble(ByVal v As Variant) As String
    If IsNull(v) Then FsDoble = "{""nullValue"":null}" Else FsDoble = "{""doubleValue"":" & NumJson(CDbl(v)) & "}"
End Function

Private Function FsEntero(ByVal v As Variant) As String
    If IsNull(v) Then FsEntero = "{""nullValue"":null}" Else FsEntero = "{""integerValue"":""" & Format$(v, "0") & """}"
End Function

Private Function FsTexto(ByVal s As String) As String
    FsTexto = "{""stringValue"":" & JStr(s) & "}"
End Function

' ------------------------------------------------------------------ planilla de HR recibidas
' Busca la planilla de HR mas nueva de carpetaHR y lee sus hojas "Planilla" y "Detalle costclie" (para las
' pestanas del Excel). Si es de las ultimas horasHR horas, ademas la sube a la app (subidas = cuantas; -1 = ninguna).
' Devuelve Dictionary (archivo, planilla, detalle, nombreDetalle, recs) o Nothing si no hay planilla.
Private Function CargarPlanillaHR(ByVal token As String, ByRef subidas As Long) As Object
    Dim carpeta As String, n As String, mejor As String, t As Date, tMejor As Date
    Dim wb As Workbook, ws As Worksheet, res As Object, recs As Collection
    subidas = -1
    On Error GoTo FalloHR
    carpeta = cfg("carpetaHR")
    If Len(carpeta) = 0 Then Exit Function
    If Right$(carpeta, 1) = "\" Then carpeta = Left$(carpeta, Len(carpeta) - 1)
    If Dir(carpeta, vbDirectory) = "" Then Escribir "Aviso: no encuentro la carpeta de HR " & carpeta: Exit Function
    n = Dir(carpeta & "\Planilla_HR_recibidas*.xlsx")
    Do While Len(n) > 0
        If Left$(n, 2) <> "~$" Then
            ' la del mes mas reciente por el nombre (Planilla_HR_recibidas_AAAA-MM): los dias 1 a 3 el sistema
            ' tambien reescribe la del mes anterior y podria quedar "mas nueva" por fecha de guardado
            t = FileDateTime(carpeta & "\" & n)
            If mejor = "" Or StrComp(n, mejor, vbTextCompare) > 0 Then mejor = n: tMejor = t
        End If
        n = Dir()
    Loop
    If mejor = "" Then Escribir "Aviso: no hay ninguna Planilla_HR_recibidas*.xlsx en " & carpeta: Exit Function

    Set wb = Workbooks.Open(Filename:=carpeta & "\" & mejor, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False)
    Set res = NuevoDict()
    res("archivo") = mejor
    On Error Resume Next
    Set ws = wb.Worksheets("Planilla")
    On Error GoTo FalloHR
    If ws Is Nothing Then Set ws = wb.Worksheets(1)
    res("planilla") = HojaComoArray(ws)
    For Each ws In wb.Worksheets
        If InStr(Norm(ws.Name), "DETALLE") > 0 Then res("detalle") = HojaComoArray(ws): res("nombreDetalle") = ws.Name: Exit For
    Next
    wb.Close SaveChanges:=False: Set wb = Nothing
    Set recs = LeerPlanillaHR(res("planilla"))
    Set res("recs") = recs
    Set CargarPlanillaHR = res

    If (Now - tMejor) * 24 > CDbl(cfg("horasHR")) Then
        Escribir "Aviso: " & mejor & " no cambio en las ultimas " & cfg("horasHR") & " hs: no se vuelve a subir (se usa igual para las pestanas de HR)."
        Exit Function
    End If
    SubirRecepciones token, recs
    subidas = recs.Count
    Escribir "HR subida: " & mejor & " (" & recs.Count & " recepciones)."
    Exit Function
FalloHR:
    Escribir "Aviso: problema con la planilla de HR (" & Err.Description & "). Se genera el Excel igual."
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    If Not res Is Nothing Then
        If res.Exists("recs") Then Set CargarPlanillaHR = res
    End If
End Function

' HR_manuales.xlsx (misma carpeta que la planilla de HR; la completa HRManuales.bas). Columnas: fecha de carga, fecha de
' recepcion, N de HR, transporte, origen, destino, valor, remitos. Si no se puede leer, sigue sin ellas (queda en el log).
Private Function LeerHRManuales() As Collection
    Dim res As New Collection, carpeta As String, wb As Workbook, datos As Variant, i As Long, d As Object, emb As String
    Set LeerHRManuales = res
    On Error GoTo FalloManuales
    carpeta = cfg("carpetaHR")
    If Len(carpeta) = 0 Then Exit Function
    If Right$(carpeta, 1) = "\" Then carpeta = Left$(carpeta, Len(carpeta) - 1)
    If Dir(carpeta & "\HR_manuales.xlsx") = "" Then Escribir "Aviso: no encuentro HR_manuales.xlsx en " & carpeta & ".": Exit Function
    Set wb = Workbooks.Open(Filename:=carpeta & "\HR_manuales.xlsx", UpdateLinks:=0, ReadOnly:=True, AddToMru:=False)
    datos = HojaComoArray(wb.Worksheets(1))
    wb.Close SaveChanges:=False: Set wb = Nothing
    If UBound(datos, 2) < 8 Then Escribir "Aviso: HR_manuales.xlsx no tiene las 8 columnas esperadas; no se usa.": Exit Function
    For i = 2 To UBound(datos, 1)
        emb = Trim$(CStr(datos(i, 3) & ""))
        If Len(emb) > 0 Then
            Set d = NuevoDict()
            d("embarque") = emb
            Set d("_nums") = NumerosEmbarque(emb)
            d("recep") = AFecha(datos(i, 2))
            d("carga") = datos(i, 1)
            d("fecha") = d("recep")
            If Len(d("fecha")) = 0 Then d("fecha") = AFecha(datos(i, 1))
            d("fletero") = Trim$(CStr(datos(i, 4) & ""))
            d("origen") = Trim$(CStr(datos(i, 5) & ""))
            d("destino") = Trim$(CStr(datos(i, 6) & ""))
            d("valor") = Null: d("remitos") = Null
            If EsNumero(datos(i, 7)) Then d("valor") = CDbl(datos(i, 7))
            If EsNumero(datos(i, 8)) Then d("remitos") = CDbl(datos(i, 8))
            If Len(d("fecha")) > 0 And d("_nums").Count > 0 Then res.Add d
        End If
    Next
    Exit Function
FalloManuales:
    Escribir "Aviso: problema con HR_manuales.xlsx (" & Err.Description & "). Se genera el Excel sin las HR manuales."
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
End Function

' La HR manual que tiene alguno de esos numeros, con fecha a VENTANA_EMBARQUE dias o menos. Nothing si no hay.
Private Function ManualDe(ByVal nums As Collection, ByVal fecha As String) As Object
    Dim m As Variant
    Set ManualDe = Nothing
    If nums.Count = 0 Then Exit Function
    For Each m In hrManuales
        If Abs(Dias(fecha, m("fecha"))) <= VENTANA_EMBARQUE Then
            If Interseca(m("_nums"), nums) Then Set ManualDe = m: Exit Function
        End If
    Next
End Function

' El tramo de la app que tiene ese numero de embarque, con fecha a VENTANA_EMBARQUE dias o menos. Nothing si no hay.
Private Function TramoDe(ByVal nums As Collection, ByVal fecha As String, ByVal tramos As Collection) As Object
    Dim x As Variant
    Set TramoDe = Nothing
    If nums.Count = 0 Then Exit Function
    For Each x In tramos
        If Abs(Dias(fecha, x("fecha"))) <= VENTANA_EMBARQUE Then
            If Interseca(NumerosEmbarque(x("embarque")), nums) Then Set TramoDe = x: Exit Function
        End If
    Next
End Function

' Lo que esta en el sistema o en HR_manuales y no en la app: las HR de la planilla sin viaje (sobrantes del cruce) y las
' HR manuales que no estan en la planilla ni en ningun viaje. "fuente" dice de donde sale cada una. Las de ignorarHR (config.ini) no se avisan.
Private Function FaltanEnLaApp(ByVal cruce As Object, ByVal tramos As Collection) As Collection
    Dim res As New Collection, r As Variant, m As Variant, esta As Boolean, d As Object, ignorar As Collection
    Set ignorar = NumerosEmbarque(CStr(cfg("ignorarHR")))
    For Each r In cruce("sobrantes")
        If r("fecha") >= cfg("desdeHR") And Not Interseca(r("_nums"), ignorar) Then
            Set d = r
            If ManualDe(d("_nums"), d("fecha")) Is Nothing Then d("fuente") = "Saadis" Else d("fuente") = "HR manual"
            res.Add d
        End If
    Next
    For Each m In hrManuales
        If m("fecha") >= cfg("desdeHR") And Not Interseca(m("_nums"), ignorar) Then
            esta = False
            For Each r In cruce("recs")
                If Abs(Dias(m("fecha"), r("fecha"))) <= VENTANA_EMBARQUE Then
                    If Interseca(r("_nums"), m("_nums")) Then esta = True: Exit For
                End If
            Next
            If Not esta Then
                If TramoDe(m("_nums"), m("fecha"), tramos) Is Nothing Then
                    Set d = m: d("fuente") = "HR manual"
                    res.Add d
                End If
            End If
        End If
    Next
    Set FaltanEnLaApp = res
End Function

' Tramos entregados (al cliente, o el viaje cerrado a mano) que no tienen HR en la planilla del sistema: lo mismo que la
' app muestra en Facturacion como "Sin HR en la planilla" (sinHR en js/app.js). "enManual" = si esta en HR_manuales.
Private Function ViajesSinHR(ByVal cruce As Object, ByVal tramos As Collection) As Collection
    Dim res As New Collection, x As Variant, f As String, o As Object, r As Variant, tiene As Boolean, d As Object
    Set ViajesSinHR = res
    If cruce("recs").Count = 0 Then Exit Function
    For Each x In tramos
        If x("fecha") >= cfg("desdeHR") Then
            f = ""
            Set o = Obj(x("tramo"), "entrega")
            If Not o Is Nothing Then f = Txt(o, "fecha")
            If Len(f) = 0 And x("n") = x("viaje")("tramos").Count - 1 Then
                Set o = Obj(x("viaje"), "recepcion")
                If Not o Is Nothing Then f = Txt(o, "fecha")
            End If
            If Len(f) > 0 Then
                tiene = False
                For Each r In EstadoDe(cruce("porCarga"), x("id"))("recepciones")
                    If r.Exists("id") Then tiene = True
                Next
                If Not tiene Then
                    Set d = NuevoDict()
                    d("id") = x("id"): d("fecha") = f
                    Set d("x") = x
                    Set d("manual") = ManualDe(NumerosEmbarque(x("embarque")), x("fecha"))
                    d("enManual") = Not (d("manual") Is Nothing)
                    res.Add d
                End If
            End If
        End If
    Next
End Function

' Todas las celdas usadas de una hoja, desde A1, como matriz.
Private Function HojaComoArray(ByVal ws As Worksheet) As Variant
    Dim d(1 To 1, 1 To 1) As Variant
    With ws.UsedRange
        If .Row + .Rows.Count - 1 = 1 And .Column + .Columns.Count - 1 = 1 Then
            d(1, 1) = ws.Cells(1, 1).Value: HojaComoArray = d
        Else
            HojaComoArray = ws.Range(ws.Cells(1, 1), ws.Cells(.Row + .Rows.Count - 1, .Column + .Columns.Count - 1)).Value
        End If
    End With
End Function

' Sube las recepciones a la app (commit de a 400 escrituras; Firestore acepta hasta 500).
' subida va en hora UTC (Argentina + 3 hs), como la que guarda la app.
Private Sub SubirRecepciones(ByVal token As String, ByVal recs As Collection)
    Dim r As Variant, cuerpo As String, lote As Long
    For Each r In recs
        If lote = 0 Then cuerpo = "{""writes"":[" Else cuerpo = cuerpo & ","
        cuerpo = cuerpo & "{""update"":{""name"":""projects/" & PROYECTO & "/databases/(default)/documents/recepciones/" & r("id") & """,""fields"":{" & _
            """fecha"":" & FsTexto(r("fecha")) & ",""embarque"":" & FsTexto(r("embarque")) & ",""fletero"":" & FsTexto(r("fletero")) & _
            ",""valor"":" & FsDoble(r("valor")) & ",""remitos"":" & FsEntero(r("remitos")) & _
            ",""subida"":{""integerValue"":""" & Format$((Now + 3 / 24 - DateSerial(1970, 1, 1)) * 86400000#, "0") & """}}}}"
        lote = lote + 1
        If lote = 400 Then PedirOk "POST", DocsUrl() & ":commit", cuerpo & "]}", token: lote = 0
    Next
    If lote > 0 Then PedirOk "POST", DocsUrl() & ":commit", cuerpo & "]}", token
End Sub

' Copia de leerPlanillaHR (js/cruce.js): columnas Fecha / N EMBARQUE / Fletero / Valor / Cant. remitos.
Private Function LeerPlanillaHR(ByVal datos As Variant) As Collection
    Dim res As New Collection, r As Long
    Dim cFe As Long, cEm As Long, cFl As Long, cVa As Long, cRe As Long
    Dim fecha As String, emb As String, d As Object
    cFe = Columna(datos, Array("FECHA")): cEm = Columna(datos, Array("EMBARQUE", "HM"))
    cFl = Columna(datos, Array("FLETERO")): cVa = Columna(datos, Array("VALOR")): cRe = Columna(datos, Array("REMITO"))
    If cFe = 0 Or cEm = 0 Or cFl = 0 Then Err.Raise vbObjectError + 20, , "La planilla de HR no tiene las columnas Fecha / N EMBARQUE / Fletero."
    For r = LBound(datos, 1) + 1 To UBound(datos, 1)
        fecha = AFecha(datos(r, cFe))
        emb = Trim$(CStr(datos(r, cEm) & ""))
        If Len(fecha) > 0 And Len(emb) > 0 Then
            Set d = NuevoDict()
            d("id") = Replace(Norm(emb), " ", "-")
            d("fecha") = fecha
            d("embarque") = emb
            d("fletero") = Trim$(CStr(datos(r, cFl) & ""))
            d("valor") = Null: d("remitos") = Null
            If cVa > 0 Then If EsNumero(datos(r, cVa)) Then d("valor") = CDbl(datos(r, cVa))
            If cRe > 0 Then If EsNumero(datos(r, cRe)) Then d("remitos") = CDbl(datos(r, cRe))
            res.Add d
        End If
    Next
    Set LeerPlanillaHR = res
End Function

Private Function Columna(ByVal datos As Variant, ByVal claves As Variant) As Long
    Dim c As Long, k As Variant, h As String
    For c = LBound(datos, 2) To UBound(datos, 2)
        h = Norm(CStr(datos(LBound(datos, 1), c) & ""))
        For Each k In claves
            If InStr(h, k) > 0 Then Columna = c: Exit Function
        Next
    Next
End Function

Private Function EsNumero(ByVal v As Variant) As Boolean
    Select Case VarType(v)
        Case vbDouble, vbSingle, vbInteger, vbLong, vbCurrency, vbDecimal: EsNumero = True
    End Select
End Function

' Fecha de una celda (fecha, numero de serie o texto dd/mm/aaaa) -> "aaaa-mm-dd".
Private Function AFecha(ByVal v As Variant) As String
    Dim s As String, p() As String
    If VarType(v) = vbDate Then AFecha = Format$(v, "yyyy-mm-dd"): Exit Function
    If EsNumero(v) Then
        If v > 20000 And v < 80000 Then AFecha = Format$(CDate(Round(v, 0)), "yyyy-mm-dd")
        Exit Function
    End If
    s = Trim$(CStr(v & ""))
    If s Like "####-##-##*" Then AFecha = Left$(s, 10): Exit Function
    p = Split(Replace(s, "-", "/"), "/")
    If UBound(p) >= 2 Then
        If IsNumeric(p(0)) And IsNumeric(p(1)) And IsNumeric(Left$(p(2), 4)) Then
            If Len(Left$(p(2), 4)) = 2 Then p(2) = "20" & p(2)
            AFecha = Format$(DateSerial(CInt(Left$(p(2), 4)), CInt(p(1)), CInt(p(0))), "yyyy-mm-dd")
        End If
    End If
End Function

' ------------------------------------------------------------------ cruce (copia de js/cruce.js + js/reporte.js)
' Lugares: los dos fijos + los de la base. Se cruza con la planilla de HR: ADA CTES y los de zona "cli".
Private Function TodosLugares(ByVal lugaresCol As Collection) As Collection
    Dim res As New Collection, l As Variant, d As Object
    Set d = NuevoDict(): d("id") = "repartoada": d("nombre") = "REPARTO ADA": d("cruza") = False: res.Add d
    Set d = NuevoDict(): d("id") = "adactes": d("nombre") = "ADA CTES": d("cruza") = True: res.Add d
    For Each l In lugaresCol
        Set d = NuevoDict(): d("id") = l("id"): d("nombre") = Txt(l, "nombre"): d("cruza") = (Txt(l, "zona") = "cli"): res.Add d
    Next
    Set TodosLugares = res
End Function

' Un renglon por tramo: id, viaje, tramo, n, fecha, fletero, destinos, embarque, creada.
Private Function TramosPlanos(ByVal viajes As Collection) As Collection
    Dim res As New Collection, v As Variant, t As Variant, n As Long, x As Object
    For Each v In viajes
        n = 0
        If Not Obj(v, "tramos") Is Nothing Then
            For Each t In v("tramos")
                Set x = NuevoDict()
                x("id") = Txt(v, "id") & ":" & Txt(t, "id")
                Set x("viaje") = v: Set x("tramo") = t
                x("n") = n: x("fecha") = Txt(t, "fecha"): x("fletero") = Txt(v, "fletero")
                Set x("destinos") = Lista(t, "destinos")
                x("embarque") = Txt(t, "embarque")
                ' el ultimo tramo, si no tiene N de embarque, usa el N de HR que se puso al cerrar el viaje
                If Len(x("embarque")) = 0 And n = v("tramos").Count - 1 Then
                    If Not Obj(v, "recepcion") Is Nothing Then x("embarque") = Txt(v("recepcion"), "hr")
                End If
                x("creada") = Num(v, "creada") + n
                res.Add x
                n = n + 1
            Next
        End If
    Next
    Set TramosPlanos = res
End Function

Private Function DesdeCuando(ByVal t As Object) As String
    Dim e As Object
    DesdeCuando = Txt(t, "fecha")
    Set e = Obj(t, "entrega")
    If Not e Is Nothing Then If Txt(e, "fecha") > Txt(t, "fecha") Then DesdeCuando = Txt(e, "fecha")
End Function

' Copia de vigentes (js/cruce.js): descarta las HR a las que se les corrigio el N en el sistema (hay otra con la misma fecha y
' fletero que comparte un numero y se subio mas de 5 minutos despues). La que queda guarda en "reemplaza" los ids de las viejas.
Private Function Vigentes(ByVal recs As Collection) As Collection
    Dim res As New Collection, viejas As Object, a As Variant, b As Variant, mejor As Object
    Dim k As Long, kMejor As Long
    Set viejas = NuevoDict()
    For Each a In recs
        For Each b In recs
            If Corrige(a, b) > 0 Then viejas(a("id")) = True: Exit For
        Next
    Next
    For Each a In recs
        If viejas.Exists(a("id")) Then
            Set mejor = Nothing: kMejor = 0
            For Each b In recs
                If Not viejas.Exists(b("id")) Then
                    k = Corrige(a, b)
                    If k > kMejor Then kMejor = k: Set mejor = b
                End If
            Next
            If Not mejor Is Nothing Then
                If Not mejor.Exists("reemplaza") Then Set mejor("reemplaza") = New Collection
                mejor("reemplaza").Add CStr(a("id"))
            End If
        Else
            res.Add a
        End If
    Next
    Set Vigentes = res
End Function

' Cuantos numeros comparte la HR vieja con la nueva, si la nueva la corrige (0 = no la corrige).
Private Function Corrige(ByVal vieja As Object, ByVal nueva As Object) As Long
    Dim n As Variant, nums As Collection
    If vieja("id") = nueva("id") Or Txt(vieja, "fecha") <> Txt(nueva, "fecha") Then Exit Function
    If Num(nueva, "subida") - Num(vieja, "subida") <= 300000# Then Exit Function
    If ClaveNombre(Txt(vieja, "fletero")) <> ClaveNombre(Txt(nueva, "fletero")) Then Exit Function
    Set nums = NumerosEmbarque(Txt(nueva, "embarque"))
    For Each n In NumerosEmbarque(Txt(vieja, "embarque"))
        If Contiene(nums, CStr(n)) Then Corrige = Corrige + 1
    Next
End Function

' Devuelve Dictionary: porCarga (id de tramo -> estado...) y sobrantes (HR sin viaje).
Private Function CalcularCruce(ByVal viajes As Collection, ByVal recsIn As Collection, ByVal fleteros As Collection, _
                               ByVal lugaresCol As Collection, ByVal hoyS As String) As Object
    Dim destCruza As Object, l As Variant, recs As New Collection, r As Variant, rr As Object
    Dim hasta As String, desde As String, ref As String, porCarga As Object, usadas As Object
    Dim cargas As Collection, aCruzar() As Object, nA As Long, c As Variant, ds As Collection, todoNo As Boolean, dd As Variant
    Dim i As Long, j As Long, tmp As Object, d As Long, md As Long, mejor As Object, ok As Boolean, p As Object
    Dim res As Object, sob As New Collection, v As Variant, t As Object, rec As Object, e As Object
    Dim fuera As New Collection, reales As Object, pasada As Long

    Set destCruza = NuevoDict()
    For Each l In TodosLugares(lugaresCol)
        destCruza(l("id")) = l("cruza")
    Next
    hasta = "": desde = "9999-99-99"
    For Each r In recsIn
        If Len(Txt(r, "fecha")) > 0 Then
            Set rr = r
            Set rr("_nums") = NumerosEmbarque(Txt(r, "embarque"))
            rr("_flet") = FleteroDe(Txt(r, "fletero"), fleteros)
            recs.Add rr
            If rr("fecha") > hasta Then hasta = rr("fecha")
            If rr("fecha") < desde Then desde = rr("fecha")
        End If
    Next
    If Len(hasta) > 0 And hasta < hoyS Then ref = hasta Else ref = hoyS

    Set porCarga = NuevoDict(): Set usadas = NuevoDict()
    Set cargas = TramosPlanos(viajes)
    ReDim aCruzar(1 To cargas.Count + 1)
    For Each c In cargas
        Set ds = c("destinos")
        todoNo = ds.Count > 0
        For Each dd In ds
            If Not destCruza.Exists(dd) Then
                todoNo = False
            ElseIf destCruza(dd) <> False Then
                todoNo = False
            End If
        Next
        If todoNo Then
            Set p = NuevoDict(): p("estado") = "noaplica": Set p("recepciones") = New Collection
            Set porCarga(c("id")) = p
            If Len(Txt(c, "embarque")) > 0 Then
                Set c("_nums") = NumerosEmbarque(c("embarque"))
                fuera.Add c
            End If
        Else
            Set c("_nums") = NumerosEmbarque(c("embarque"))
            nA = nA + 1: Set aCruzar(nA) = c
        End If
    Next
    ' orden por fecha + creada (como la app)
    For i = 2 To nA
        Set tmp = aCruzar(i): j = i - 1
        Do While j >= 1
            If StrComp(aCruzar(j)("fecha") & CStr(aCruzar(j)("creada")), tmp("fecha") & CStr(tmp("creada")), vbBinaryCompare) <= 0 Then Exit Do
            Set aCruzar(j + 1) = aCruzar(j): j = j - 1
        Loop
        Set aCruzar(j + 1) = tmp
    Next

    ' 1) por numero de embarque (exacto): primero los viajes del mismo transporte que la HR (una HR puede traer
    '    embarques de dos viajes) y despues el resto
    For pasada = 1 To 2
        For i = 1 To nA
            Set c = aCruzar(i)
            If c("_nums").Count > 0 Then
                For Each r In recs
                    ok = Not usadas.Exists(r("id"))
                    If ok And pasada = 1 Then ok = Len(r("_flet")) > 0 And r("_flet") = Txt(c, "fletero")
                    If ok Then
                        d = Dias(c("fecha"), r("fecha"))
                        If d >= -1 And d <= VENTANA_EMBARQUE Then
                            If Interseca(r("_nums"), c("_nums")) Then Asignar porCarga, usadas, c, r, "embarque"
                        End If
                    End If
                Next
            End If
        Next
    Next
    ' 2) por transporte + fecha: la recepcion mas cercana posterior a la carga
    For i = 1 To nA
        Set c = aCruzar(i)
        If Not porCarga.Exists(c("id")) And Len(c("fletero")) > 0 Then
            Set mejor = Nothing: md = 1000000000
            For Each r In recs
                If Not usadas.Exists(r("id")) And r("_flet") = c("fletero") Then
                    d = Dias(c("fecha"), r("fecha"))
                    If d >= 0 And d <= VENTANA_FLETERO Then
                        ok = True
                        If c("_nums").Count > 0 And r("_nums").Count > 0 Then ok = Interseca(r("_nums"), c("_nums"))
                        If ok And d < md Then md = d: Set mejor = r
                    End If
                End If
            Next
            If Not mejor Is Nothing Then Asignar porCarga, usadas, c, mejor, "fletero"
        End If
    Next
    ' 3) tramos que no van a ADA (directos de reparto a Bs As) con HR en el sistema: solo por N de embarque,
    '    para que la HR no quede "sin viaje" (el estado sigue "No va a ADA")
    For Each c In fuera
        For Each r In recs
            If Not usadas.Exists(r("id")) Then
                d = Dias(c("fecha"), r("fecha"))
                If d >= -1 And d <= VENTANA_EMBARQUE Then
                    If Interseca(r("_nums"), c("_nums")) Then
                        usadas(r("id")) = True
                        Set p = porCarga(c("id"))
                        p("recepciones").Add r
                        p("via") = "embarque"
                    End If
                End If
            End If
        Next
    Next
    ' estados
    For i = 1 To nA
        Set c = aCruzar(i)
        If porCarga.Exists(c("id")) Then
            Set p = porCarga(c("id"))
            md = 1000000000
            For Each r In p("recepciones")
                d = DiasHabiles(c("fecha"), r("fecha")): If d < md Then md = d
            Next
            p("dias") = md
            p("estado") = IIf(md * 24 <= LIMITE_HS, "visado", "demora")
        Else
            Set p = NuevoDict(): Set p("recepciones") = New Collection
            If recs.Count > 0 And c("fecha") < desde Then
                p("estado") = "sindatos"
            Else
                d = DiasHabiles(c("fecha"), ref): p("dias") = d
                If d * 24 <= LIMITE_HS Then
                    p("estado") = "pendiente"
                ElseIf d <= DIAS_SIN_RECEP Then
                    p("estado") = "demorado"
                Else
                    p("estado") = "sinrecepcion"
                End If
            End If
            Set porCarga(c("id")) = p
        End If
    Next
    For Each r In recs
        If Not usadas.Exists(r("id")) Then sob.Add r
    Next

    ' "Cerrar viaje" (recepcion en ADA a mano) y "Entregado" (entrega directa a cliente)
    For Each v In viajes
        Set rec = Obj(v, "recepcion")
        If Not rec Is Nothing And Not Obj(v, "tramos") Is Nothing Then
            If Len(Txt(rec, "fecha")) > 0 And v("tramos").Count > 0 Then
                Set t = v("tramos")(v("tramos").Count)
                ok = True
                If porCarga.Exists(Txt(v, "id") & ":" & Txt(t, "id")) Then
                    Set p = porCarga(Txt(v, "id") & ":" & Txt(t, "id"))
                    If p("estado") = "visado" Or p("estado") = "demora" Then ok = False
                End If
                If ok Then
                    d = DiasHabiles(DesdeCuando(t), Txt(rec, "fecha")): If d < 0 Then d = 0
                    ' si ya cruzo con una HR de la planilla (p. ej. un tramo que no va a ADA), se queda con esa HR
                    Set reales = Nothing
                    If porCarga.Exists(Txt(v, "id") & ":" & Txt(t, "id")) Then
                        Set p = porCarga(Txt(v, "id") & ":" & Txt(t, "id"))
                        If p("recepciones").Count > 0 Then Set reales = p
                    End If
                    If reales Is Nothing Then
                        Set p = NuevoDict(): p("via") = "manual"
                        Set p("recepciones") = New Collection
                        Set rr = NuevoDict(): rr("embarque") = IIf(Len(Txt(rec, "hr")) > 0, Txt(rec, "hr"), "s/n"): rr("fecha") = Txt(rec, "fecha")
                        p("recepciones").Add rr
                    End If
                    p("estado") = IIf(d * 24 <= LIMITE_HS, "visado", "demora"): p("dias") = d
                    Set porCarga(Txt(v, "id") & ":" & Txt(t, "id")) = p
                End If
            End If
        End If
    Next
    For Each v In viajes
        If Not Obj(v, "tramos") Is Nothing Then
            For Each t In v("tramos")
                Set e = Obj(t, "entrega")
                If Not e Is Nothing Then
                    If Len(Txt(e, "fecha")) > 0 Then
                        If porCarga.Exists(Txt(v, "id") & ":" & Txt(t, "id")) Then
                            Set p = porCarga(Txt(v, "id") & ":" & Txt(t, "id"))
                        Else
                            Set p = NuevoDict(): Set p("recepciones") = New Collection
                            Set porCarga(Txt(v, "id") & ":" & Txt(t, "id")) = p
                        End If
                        d = Dias(Txt(t, "fecha"), Txt(e, "fecha")): If d < 0 Then d = 0
                        p("estado") = "entregado": p("dias") = d: Set p("entrega") = e
                    End If
                End If
            Next
        End If
    Next

    Set res = NuevoDict()
    Set res("porCarga") = porCarga
    Set res("sobrantes") = sob
    Set res("recs") = recs
    Set CalcularCruce = res
End Function

Private Sub Asignar(ByVal porCarga As Object, ByVal usadas As Object, ByVal c As Object, ByVal r As Object, ByVal via As String)
    Dim p As Object
    usadas(r("id")) = True
    If Not porCarga.Exists(c("id")) Then
        Set p = NuevoDict(): Set p("recepciones") = New Collection: p("via") = via
        Set porCarga(c("id")) = p
    End If
    porCarga(c("id"))("recepciones").Add r
End Sub

' Transporte del catalogo que corresponde a un nombre escrito de cualquier forma (copia de fleteroDe).
Private Function FleteroDe(ByVal texto As String, ByVal fleteros As Collection) As String
    Dim k As String, f As Variant, nombres As Collection, n As Variant, pal As Object, ps() As String
    Dim w As Variant, todas As Boolean, largo As Long, cn As String
    k = ClaveNombre(texto)
    If Len(k) = 0 Then Exit Function
    For Each f In fleteros
        Set nombres = NombresDe(f)
        For Each n In nombres
            If ClaveNombre(CStr(n)) = k Then FleteroDe = f("id"): Exit Function
        Next
    Next
    Set pal = NuevoDict()
    For Each w In Split(k, " ")
        pal(w) = True
    Next
    For Each f In fleteros
        For Each n In NombresDe(f)
            cn = ClaveNombre(CStr(n))
            If Len(cn) > 0 Then
                ps = Split(cn, " ")
                todas = True
                For Each w In ps
                    If Not pal.Exists(w) Then todas = False: Exit For
                Next
                If todas And Len(cn) > largo Then FleteroDe = f("id"): largo = Len(cn)
            End If
        Next
    Next
End Function

Private Function NombresDe(ByVal f As Object) As Collection
    Dim c As New Collection, a As Variant
    c.Add Txt(f, "nombre")
    If Not Obj(f, "alias") Is Nothing Then
        For Each a In f("alias")
            c.Add CStr(a)
        Next
    End If
    Set NombresDe = c
End Function

' ------------------------------------------------------------------ Excel de salida
' Hoja "Viajes": un viaje de un solo tramo va en una fila; uno de varios tramos lleva una fila resumen en negrita
' (fecha del primer tramo, transporte, chofer, "N tramos", estado del ultimo tramo) y debajo sus tramos agrupados
' (contraidos, boton +/- arriba). Formato de tabla hecho a mano (encabezado fijo, autofiltro, bordes, filas
' alternadas por viaje): una tabla de Excel (ListObject) no convive bien con las filas resumen y el agrupado.
' Hoja "HR sin viaje": tabla de Excel (ListObject). Igual que "Exportar a Excel" de la app (js/reporte.js).
Private Function GuardarExcel(ByVal viajes As Collection, ByVal cruce As Object, ByVal fleteros As Collection, ByVal lugaresCol As Collection, _
                              ByVal choferes As Collection, ByVal desde As String, ByVal destino As String, _
                              ByVal libroHR As Object, ByVal hoyS As String, ByVal facturas As Collection) As Long
    Dim nomF As Object, nomC As Object, nomL As Object, porCarga As Object, x As Variant, kv As Variant
    Dim porViaje As Object, grupos() As Collection, nG As Long, g As Collection, tmp As Collection
    Dim n As Long, i As Long, j As Long, k As Long, filas As Long, fila As Long, ini As Long
    Dim datos() As Variant, tipoF() As Long, bloqueF() As Long, r As Variant
    Dim prim As Object, ult As Object, v As Object, ctx As Object, wsR As Worksheet
    Dim wb As Workbook, ws As Worksheet, ws2 As Worksheet, sob As Collection, lo As ListObject, tmpF As String
    Dim planos As Collection, sinHR As Collection

    Set nomF = Nombres(fleteros): Set nomC = Nombres(choferes): Set nomL = Nombres(TodosLugares(lugaresCol))
    Set porCarga = cruce("porCarga")

    ' tramos desde "desde", juntos por viaje (en el orden de sus tramos)
    Set porViaje = NuevoDict()
    ReDim grupos(1 To 1)
    For Each x In TramosPlanos(viajes)
        If x("fecha") >= desde Then
            n = n + 1
            If Not porViaje.Exists(x("viaje")("id")) Then
                nG = nG + 1: ReDim Preserve grupos(1 To nG): Set grupos(nG) = New Collection
                porViaje.Add x("viaje")("id"), nG
            End If
            grupos(porViaje(x("viaje")("id"))).Add x
        End If
    Next
    ' viajes de mas viejo a mas nuevo, por su primer tramo (fecha y despues orden de carga)
    For i = 2 To nG
        Set tmp = grupos(i): j = i - 1
        Do While j >= 1
            If grupos(j)(1)("fecha") < tmp(1)("fecha") Then Exit Do
            If grupos(j)(1)("fecha") = tmp(1)("fecha") And grupos(j)(1)("creada") <= tmp(1)("creada") Then Exit Do
            Set grupos(j + 1) = grupos(j): j = j - 1
        Loop
        Set grupos(j + 1) = tmp
    Next
    For i = 1 To nG
        If grupos(i).Count = 1 Then filas = filas + 1 Else filas = filas + grupos(i).Count + 1
    Next

    ' valores: fila 0 = encabezado; tipoF 0 = viaje de un tramo, 1 = resumen del viaje, 2 = tramo agrupado
    ReDim datos(0 To filas, 1 To 14): ReDim tipoF(0 To filas): ReDim bloqueF(0 To filas)
    r = Array("FECHA", "TIPO", "TRANSPORTE", "CHOFER", "TRAMO", "ORIGEN", "DESTINO", "N" & ChrW(176) & " EMBARQUE", "OBSERVACION", _
              "VISADO", "HR RECIBIDA", "FECHA RECEP.", "D" & ChrW(205) & "AS", "CARG" & ChrW(211))
    For k = 1 To 14: datos(0, k) = r(k - 1): Next
    fila = 0
    For i = 1 To nG
        Set g = grupos(i)
        If g.Count = 1 Then
            fila = fila + 1: tipoF(fila) = 0: bloqueF(fila) = i
            FilaTramo datos, fila, g(1), porCarga, nomF, nomC, nomL
        Else
            Set prim = g(1): Set ult = g(g.Count): Set v = prim("viaje")
            fila = fila + 1: tipoF(fila) = 1: bloqueF(fila) = i
            datos(fila, 1) = AFechaExcel(prim("fecha"))
            datos(fila, 2) = TextoTipo(Txt(v, "tipo"))
            datos(fila, 3) = Nombre(nomF, Txt(v, "fletero"))
            datos(fila, 4) = Nombre(nomC, Txt(v, "chofer"))
            datos(fila, 5) = g.Count & " tramos"
            datos(fila, 6) = Unir(nomL, Lista(prim("tramo"), "origenes"))
            datos(fila, 7) = Unir(nomL, Lista(ult("tramo"), "destinos"))
            datos(fila, 10) = TextoEstado(Txt(EstadoDe(porCarga, ult("id")), "estado"))
            If Not Obj(v, "usuario") Is Nothing Then datos(fila, 14) = Txt(v("usuario"), "nombre")
            For Each x In g
                fila = fila + 1: tipoF(fila) = 2: bloqueF(fila) = i
                FilaTramo datos, fila, x, porCarga, nomF, nomC, nomL
            Next
        End If
    Next

    Set wb = Workbooks.Add(xlWBATWorksheet)
    Set ws = wb.Worksheets(1)
    ws.Name = "Viajes"
    ' columnas de texto ANTES de cargar: TRAMO "1/4" no se vuelve fecha, N EMBARQUE no se vuelve numero
    For Each kv In Array(2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 14)
        ws.Columns(kv).NumberFormat = "@"
    Next
    ws.Columns(1).NumberFormat = "dd/mm/yyyy"
    ws.Columns(12).NumberFormat = "dd/mm/yyyy"
    ws.Range("A1").Resize(filas + 1, 14).Value = datos
    ws.Cells.Font.Name = "Calibri": ws.Cells.Font.Size = 11
    FormatoTabla ws.Range("A1").Resize(filas + 1, 14)
    For fila = 1 To filas
        If bloqueF(fila) Mod 2 = 0 Then ws.Range(ws.Cells(fila + 1, 1), ws.Cells(fila + 1, 14)).Interior.Color = RGB(238, 243, 249)
        If tipoF(fila) = 1 Then ws.Range(ws.Cells(fila + 1, 1), ws.Cells(fila + 1, 14)).Font.Bold = True
        If tipoF(fila) = 2 Then ws.Cells(fila + 1, 5).IndentLevel = 1
    Next
    Autoajustar ws.Range("A1").Resize(filas + 1, 14)

    ' agrupado: cada viaje de varios tramos, con el boton +/- en su fila resumen (arriba), contraido
    ws.Outline.SummaryRow = xlAbove
    fila = 1
    Do While fila <= filas
        If tipoF(fila) = 2 Then
            ini = fila
            Do While fila < filas
                If tipoF(fila + 1) <> 2 Or bloqueF(fila + 1) <> bloqueF(ini) Then Exit Do
                fila = fila + 1
            Loop
            ws.Rows((ini + 1) & ":" & (fila + 1)).Group
        End If
        fila = fila + 1
    Loop
    ws.Outline.ShowLevels RowLevels:=1

    Set planos = TramosPlanos(viajes)
    Set sob = FaltanEnLaApp(cruce, planos)  ' en Saadis o HR manuales y no en la app, desde desdeHR
    Set sinHR = ViajesSinHR(cruce, planos)  ' al reves: entregados en la app y sin HR en el sistema
    If sob.Count > 0 Then
        Set ws2 = wb.Worksheets.Add(After:=ws)
        ws2.Name = "HR sin viaje"
        ReDim datos(0 To sob.Count, 1 To 6)
        datos(0, 1) = "FECHA RECEP.": datos(0, 2) = "N" & ChrW(176) & " EMBARQUE": datos(0, 3) = "TRANSPORTE": datos(0, 4) = "VALOR": datos(0, 5) = "REMITOS": datos(0, 6) = "FUENTE"
        i = 0
        For Each x In sob
            i = i + 1
            datos(i, 1) = AFechaExcel(Txt(x, "fecha")): datos(i, 2) = Txt(x, "embarque"): datos(i, 3) = Txt(x, "fletero")
            If EsNumero(x("valor")) Then datos(i, 4) = x("valor")
            If EsNumero(x("remitos")) Then datos(i, 5) = x("remitos")
            datos(i, 6) = Txt(x, "fuente")
        Next
        ws2.Columns(2).NumberFormat = "@"
        ws2.Columns(3).NumberFormat = "@"
        ws2.Columns(1).NumberFormat = "dd/mm/yyyy"
        ws2.Columns(4).NumberFormat = "#,##0.00"
        ws2.Range("A1").Resize(sob.Count + 1, 6).Value = datos
        ws2.Cells.Font.Name = "Calibri": ws2.Cells.Font.Size = 11
        Set lo = ws2.ListObjects.Add(xlSrcRange, ws2.Range("A1").Resize(sob.Count + 1, 6), , xlYes)
        lo.Name = "HRSinViaje"
        lo.TableStyle = "TableStyleMedium2"
        Autoajustar ws2.Range("A1").Resize(sob.Count + 1, 6)
        FijarEncabezado ws2
    End If
    FijarEncabezado ws

    ' pestanas de la planilla de HR (con su viaje de la app) y resumen del dia (va primera)
    Set ctx = ContextoCruce(viajes, porCarga, nomF, nomL, facturas, cruce("recs"))
    Set ctx("nomC") = nomC: Set ctx("sistema") = NuevoDict()
    If Not libroHR Is Nothing Then
        HojaHRRecibidas wb, libroHR("planilla"), ctx, porCarga, sinHR
        If libroHR.Exists("detalle") Then HojaDetalle wb, libroHR("detalle"), libroHR("nombreDetalle"), libroHR("recs"), ctx, porCarga, planos, MesDePlanilla(libroHR("archivo"))
    End If
    Set wsR = wb.Worksheets.Add(Before:=wb.Worksheets(1))
    HojaResumen wsR, viajes, porCarga, sob, sinHR, cruce("recs"), libroHR, hoyS, ctx, nomF, nomC, nomL

    ' se guarda al lado y despues se reemplaza: nunca queda un Excel a medias en la carpeta compartida
    tmpF = Left$(destino, Len(destino) - 5) & " (guardando).xlsx"
    On Error Resume Next
    If Dir(tmpF) <> "" Then Kill tmpF
    On Error GoTo 0
    wb.SaveAs Filename:=tmpF, FileFormat:=51     ' xlOpenXMLWorkbook
    wb.Close SaveChanges:=False
    On Error Resume Next
    If Dir(destino) <> "" Then Kill destino
    If Err.Number <> 0 Then
        Err.Clear: Kill tmpF
        On Error GoTo 0
        Err.Raise vbObjectError + 30, , "No se pudo reemplazar """ & destino & """ (" & ChrW(191) & "est" & ChrW(225) & " abierto en Excel?)."
    End If
    On Error GoTo 0
    Name tmpF As destino
    GuardarExcel = n
End Function

' ------------------------------------------------------------------ pestanas de HR y resumen
' Mapas para saber a que viaje de la app corresponde cada HR: tramos por id, recepcion -> tramo, numero -> recepcion.
Private Function ContextoCruce(ByVal viajes As Collection, ByVal porCarga As Object, ByVal nomF As Object, ByVal nomL As Object, _
                               ByVal facturas As Collection, ByVal recs As Collection) As Object
    Dim c As Object, tramos As Object, recA As Object, x As Variant, k As Variant, r As Variant, primera As String
    Set c = NuevoDict(): Set tramos = NuevoDict(): Set recA = NuevoDict()
    primera = "9999-99-99"
    For Each x In TramosPlanos(viajes)
        Set tramos(x("id")) = x
        If x("fecha") < primera Then primera = x("fecha")
    Next
    For Each k In porCarga.Keys
        For Each r In porCarga(k)("recepciones")
            If r.Exists("id") Then recA(r("id")) = k
        Next
    Next
    Set c("tramos") = tramos: Set c("recA") = recA
    c("primera") = primera                  ' primer tramo cargado en la app (las HR anteriores no tienen viaje)
    c("desdeHR") = cfg("desdeHR")           ' las pestanas de HR y sus alertas van desde esta fecha
    Set c("nomF") = nomF: Set c("nomL") = nomL
    ' facturas: HR (id de recepcion) -> factura; y el valor de cada HR segun la planilla (para la diferencia)
    Dim fd As Object, vr As Object, corregidas As Object, fa As Variant, idH As Variant
    Set fd = NuevoDict(): Set vr = NuevoDict(): Set corregidas = NuevoDict()
    For Each fa In facturas
        For Each idH In Lista(fa, "hrs")
            Set fd(CStr(idH)) = fa
        Next
    Next
    For Each r In recs
        If EsNumero(r("valor")) Then vr(r("id")) = r("valor")
        ' HR facturada a la que despues le corrigieron el N: la corregida ya esta facturada
        For Each idH In Lista(r, "reemplaza")
            If fd.Exists(CStr(idH)) And Not fd.Exists(r("id")) Then Set fd(r("id")) = fd(CStr(idH))
            If EsNumero(r("valor")) Then vr(CStr(idH)) = r("valor")
            corregidas(CStr(idH)) = r("id")
        Next
    Next
    Set c("corregidas") = corregidas        ' id viejo -> id de la HR corregida
    ' viaje facturado cuando todavia no tenia HR (id "viaje:<tramo>" en la app): si la HR llego despues, ya esta facturada
    For Each k In porCarga.Keys
        If fd.Exists("viaje:" & k) Then
            vr("viaje:" & k) = 0#
            For Each r In porCarga(k)("recepciones")
                If r.Exists("id") Then
                    If Not fd.Exists(r("id")) Then Set fd(r("id")) = fd("viaje:" & k)
                    If vr.Exists(r("id")) Then vr("viaje:" & k) = vr("viaje:" & k) + vr(r("id"))
                End If
            Next
        End If
    Next
    Set c("facturaDe") = fd: Set c("valorHR") = vr
    Set ContextoCruce = c
End Function

' Columnas que se agregan a cada HR: transporte, fecha de carga, tramo y estado del viaje en la app.
Private Sub DatosViaje(ByRef salida() As Variant, ByVal i As Long, ByVal c0 As Long, ByVal idRec As String, ByVal fechaHR As String, _
                       ByVal ctx As Object, ByVal porCarga As Object, ByVal conFecha As Boolean)
    Dim x As Object, t As Object, k As Long
    If ctx("recA").Exists(idRec) Then
        Set x = ctx("tramos")(ctx("recA")(idRec)): Set t = x("tramo")
        salida(i, c0) = Nombre(ctx("nomF"), Txt(x("viaje"), "fletero"))
        k = c0 + 1
        If conFecha Then salida(i, k) = AFechaExcel(x("fecha")): k = k + 1
        salida(i, k) = Unir(ctx("nomL"), Lista(t, "origenes")) & " -> " & Unir(ctx("nomL"), Lista(t, "destinos"))
        salida(i, k + 1) = TextoEstado(Txt(EstadoDe(porCarga, x("id")), "estado"))
    ElseIf Len(fechaHR) > 0 Then
        salida(i, c0) = IIf(fechaHR < ctx("primera"), "Anterior a la app", "Sin viaje registrado")
    End If
End Sub

' Factura de una HR: N, su neto y la diferencia contra su valor. Si la factura cubre varias HR, el neto de cada una es el que se
' cargo en la app (asi las columnas se pueden sumar) y al lado del N va cuantas HR cubre y el neto total. En las facturas viejas,
' sin neto por HR: PROPIO (servicios de ADA, van por embarque) en partes iguales; las demas, segun el valor de cada HR.
Private Sub DatosFactura(ByRef salida() As Variant, ByVal i As Long, ByVal c0 As Long, ByVal idRec As String, ByVal ctx As Object)
    Dim f As Object, n As Long, total As Double, valor As Double, parte As Double, d As Variant, conNeto As Boolean, viaje As String, idD As String
    If Not ctx("facturaDe").Exists(idRec) Then salida(i, c0) = "Pendiente": Exit Sub
    Set f = ctx("facturaDe")(idRec)
    n = Lista(f, "hrs").Count
    salida(i, c0) = Txt(f, "numero") & IIf(n > 1, " (" & n & " HR, neto total " & Format$(Num(f, "neto"), "#,##0.00") & ")", "")
    total = ValorFactura(f, ctx)
    If ctx("valorHR").Exists(idRec) Then valor = ctx("valorHR")(idRec)
    If ctx("recA").Exists(idRec) Then viaje = "viaje:" & ctx("recA")(idRec)     ' facturada como viaje, antes de llegar la HR
    If n > 1 Then
        For Each d In Lista(f, "detalle")
            idD = Txt(d, "id")
            If ctx("corregidas").Exists(idD) Then idD = ctx("corregidas")(idD)
            If idD = idRec Or idD = viaje Then
                If d.Exists("neto") Then If IsNumeric(d("neto")) Then conNeto = True: parte = Num(d, "neto")
            End If
        Next
    End If
    If n <= 1 Then
        valor = total: parte = Num(f, "neto")
    ElseIf conNeto Then
        ' ya esta: es el neto cargado en la app para esa HR
    ElseIf total <> 0 And UCase$(Left$(Txt(f, "numero"), 6)) <> "PROPIO" Then
        parte = Num(f, "neto") * valor / total
    Else
        parte = Num(f, "neto") / n
    End If
    salida(i, c0 + 1) = parte
    If valor <> 0 Then salida(i, c0 + 2) = parte - valor   ' sin valor de HR no hay contra que comparar
End Sub

' Valor de las HR de una factura: el de la planilla si esta; si no, el que se guardo al facturar.
Private Function ValorFactura(ByVal f As Object, ByVal ctx As Object) As Double
    Dim d As Variant
    For Each d In Lista(f, "detalle")
        If ctx("valorHR").Exists(Txt(d, "id")) Then
            ValorFactura = ValorFactura + ctx("valorHR")(Txt(d, "id"))
        Else
            ValorFactura = ValorFactura + Num(d, "valor")
        End If
    Next
End Function

' La HR no dice quien la llevo: vacio, SIN TRANSPORTE o solo ADA.
Private Function SinFletero(ByVal v As Variant) As Boolean
    Select Case UCase$(Trim$(v & ""))
        Case "", "SIN TRANSPORTE", "ADA": SinFletero = True
    End Select
End Function

' Fletero de un viaje de la app como lo pone el sistema: el transporte o, si es ADA, el chofer (asi se filtra junto con sus otras
' HR), escrito como en la planilla: JUAN MAIDANA -> MAIDANA JUAN.
Private Function FleteroApp(ByVal x As Object, ByVal ctx As Object) As String
    Dim ch As String
    FleteroApp = Nombre(ctx("nomF"), Txt(x("viaje"), "fletero"))
    If UCase$(Trim$(FleteroApp)) <> "ADA" Then Exit Function
    ch = Nombre(ctx("nomC"), Txt(x("viaje"), "chofer"))
    If Len(ch) = 0 Then Exit Function
    FleteroApp = ch
    If ctx("sistema").Exists(ClaveNombre(ch)) Then FleteroApp = ctx("sistema")(ClaveNombre(ch))
End Function

' Pestana "HR recibidas": la hoja Planilla de la planilla del sistema + el viaje de la app de cada HR.
Private Sub HojaHRRecibidas(ByVal wb As Workbook, ByVal datos As Variant, ByVal ctx As Object, ByVal porCarga As Object, ByVal sinHR As Collection)
    Dim ws As Worksheet, salida() As Variant, f As Variant, c As Long, i As Long, nF As Long, nC As Long, cFe As Long, cEm As Long
    Dim fe As String, emb As String, filas As Collection
    Dim k As Variant, p As Object, x As Object, cFl As Long, cVa As Long, cRe As Long
    nF = UBound(datos, 1): nC = UBound(datos, 2)
    cFe = Columna(datos, Array("FECHA")): cEm = Columna(datos, Array("EMBARQUE", "HM"))
    cFl = Columna(datos, Array("FLETERO", "TRANSPORTE")): cVa = Columna(datos, Array("VALOR")): cRe = Columna(datos, Array("REMITOS"))
    Set filas = FilasDesde(datos, cFe, ctx("desdeHR"))  ' solo las HR desde desdeHR (sin la fila TOTAL)
    If cFl > 0 Then                          ' como escribe el sistema a cada fletero (para FleteroApp)
        For Each f In filas
            If Not SinFletero(datos(f, cFl)) Then ctx("sistema")(ClaveNombre(datos(f, cFl) & "")) = Trim$(datos(f, cFl) & "")
        Next
    End If
    ' los viajes entregados que todavia no estan en la planilla del sistema (sinHR) van al final: con el valor de HR_manuales o pendiente
    ReDim salida(1 To filas.Count + sinHR.Count + 1, 1 To nC + 7)
    For c = 1 To nC: salida(1, c) = datos(1, c): Next
    salida(1, nC + 1) = "TRANSPORTE (APP)": salida(1, nC + 2) = "FECHA CARGA": salida(1, nC + 3) = "TRAMO (APP)": salida(1, nC + 4) = "ESTADO (APP)"
    salida(1, nC + 5) = "FACTURA": salida(1, nC + 6) = "NETO DE LA HR": salida(1, nC + 7) = "DIFERENCIA (NETO - HR)"
    i = 1
    For Each f In filas
        i = i + 1
        For c = 1 To nC: salida(i, c) = datos(f, c): Next
        If cFe > 0 Then fe = AFecha(datos(f, cFe)) Else fe = ""
        If cEm > 0 Then emb = Trim$(CStr(datos(f, cEm) & "")) Else emb = ""
        If Len(emb) > 0 Then
            DatosViaje salida, i, nC + 1, Replace(Norm(emb), " ", "-"), fe, ctx, porCarga, True
            DatosFactura salida, i, nC + 5, Replace(Norm(emb), " ", "-"), ctx
            ' HR cargada a mano en el sistema (sin transporte): si cruzo con un viaje, va el de la app
            If cFl > 0 And ctx("recA").Exists(Replace(Norm(emb), " ", "-")) Then
                If SinFletero(salida(i, cFl)) Then salida(i, cFl) = FleteroApp(ctx("tramos")(ctx("recA")(Replace(Norm(emb), " ", "-"))), ctx)
            End If
        End If
    Next
    For Each k In sinHR
        i = i + 1
        Set x = k("x"): Set p = EstadoDe(porCarga, k("id"))
        If cFe > 0 Then salida(i, cFe) = AFechaExcel(k("fecha"))
        If cEm > 0 Then salida(i, cEm) = IIf(Len(x("embarque")) > 0, x("embarque"), "s/n")
        If cFl > 0 Then salida(i, cFl) = FleteroApp(x, ctx)
        If cVa > 0 Then salida(i, cVa) = "Pendiente (falta en la planilla del sistema)"
        salida(i, nC + 1) = Nombre(ctx("nomF"), Txt(x("viaje"), "fletero"))
        salida(i, nC + 2) = AFechaExcel(x("fecha"))
        salida(i, nC + 3) = Unir(ctx("nomL"), Lista(x("tramo"), "origenes")) & " -> " & Unir(ctx("nomL"), Lista(x("tramo"), "destinos"))
        salida(i, nC + 4) = TextoEstado(Txt(p, "estado")) & IIf(Txt(p, "via") = "manual" And Txt(p, "estado") <> "entregado", " (cerrado a mano)", "")
        If k("enManual") Then       ' ya esta en HR_manuales.xlsx: va con el valor y los remitos de ahi
            salida(i, nC + 4) = salida(i, nC + 4) & " (HR manual)"
            If cRe > 0 And Not IsNull(k("manual")("remitos")) Then salida(i, cRe) = k("manual")("remitos")
            If IsNull(k("manual")("valor")) Then
                If cVa > 0 Then salida(i, cVa) = "Pendiente (HR manual sin valor)"
            Else
                If cVa > 0 Then salida(i, cVa) = k("manual")("valor")
                ctx("valorHR")("viaje:" & k("id")) = k("manual")("valor")
            End If
        End If
        DatosFactura salida, i, nC + 5, "viaje:" & k("id"), ctx
    Next
    Set ws = wb.Worksheets.Add(After:=wb.Worksheets("Viajes"))      ' orden: Viajes, HR recibidas, Detalle, HR sin viaje
    ws.Name = "HR recibidas"
    HojaComoTabla ws, salida, "HRRecibidas"
End Sub

' "Planilla_HR_recibidas_AAAA-MM.xlsx" -> "AAAA-MM-01"; "" si el nombre no trae el mes.
Private Function MesDePlanilla(ByVal archivo As String) As String
    Dim i As Long
    For i = 1 To Len(archivo) - 6
        If Mid$(archivo, i, 7) Like "20##-##" Then MesDePlanilla = Mid$(archivo, i, 7) & "-01": Exit Function
    Next
End Function

' Pestana "Detalle costclie": el detalle de remitos de la planilla + el viaje de la app de su HM. Al final van las HR
' manuales del mes que no estan en ese detalle (una fila por remito, con "HR manual" en la columna del N de HR).
Private Sub HojaDetalle(ByVal wb As Workbook, ByVal datos As Variant, ByVal nomHoja As String, ByVal recs As Collection, _
                        ByVal ctx As Object, ByVal porCarga As Object, ByVal tramos As Collection, ByVal mes As String)
    Dim ws As Worksheet, salida() As Variant, f As Variant, c As Long, i As Long, nF As Long, nC As Long, cHM As Long, cFe As Long
    Dim numA As Object, r As Variant, nn As Variant, hm As Collection, idR As String, filas As Collection
    Dim enDetalle As Object, agregar As New Collection, m As Variant, esta As Boolean, x As Object, cNro As Long, cFl As Long, cCl As Long, cDe As Long, cVa As Long
    Dim cRe As Long, cLo As Long, cBu As Long, cKi As Long, remitos As Collection, j As Long, n As Long, nR As Long, i0 As Long, suma As Double, q As Object
    Set numA = NuevoDict()                  ' numero de embarque / HM -> recepcion
    For Each r In recs
        For Each nn In NumerosEmbarque(r("embarque"))
            If Not numA.Exists(nn) Then numA(nn) = r("id")
        Next
    Next
    nF = UBound(datos, 1): nC = UBound(datos, 2)
    cHM = Columna(datos, Array("HM")): cFe = Columna(datos, Array("FECHA"))
    Set filas = FilasDesde(datos, cFe, ctx("desdeHR"))
    ' HR manuales que no estan en el detalle del sistema
    Set enDetalle = NuevoDict()
    If cHM > 0 Then
        For i = 2 To nF
            For Each nn In NumerosEmbarque(CStr(datos(i, cHM) & ""))
                enDetalle(nn) = True
            Next
        Next
        For Each m In hrManuales
            If m("fecha") >= ctx("desdeHR") And m("fecha") >= mes Then
                esta = False
                For Each nn In m("_nums")
                    If enDetalle.Exists(nn) Then esta = True
                Next
                If Not esta Then agregar.Add m
            End If
        Next
    End If
    cNro = Columna(datos, Array("N HR")): cFl = Columna(datos, Array("FLETERO", "TRANSPORTE")): cCl = Columna(datos, Array("CLIENTE"))
    cDe = Columna(datos, Array("DESTINATARIO")): cVa = Columna(datos, Array("VALOR"))
    cRe = Columna(datos, Array("REMITO")): cLo = Columna(datos, Array("LOCALIDAD")): cBu = Columna(datos, Array("BULTOS")): cKi = Columna(datos, Array("KILOS"))
    ' los remitos de esas HR en el sistema (HRManuales.bas): una fila por remito, como el resto del detalle
    Set remitos = RemitosDeManuales(agregar, datos)
    For j = 1 To remitos.Count
        If remitos(j).Count > 1 Then n = n + remitos(j).Count Else n = n + 1
    Next
    ReDim salida(1 To filas.Count + n + 1, 1 To nC + 3)
    For c = 1 To nC: salida(1, c) = datos(1, c): Next
    salida(1, nC + 1) = "TRANSPORTE (APP)": salida(1, nC + 2) = "TRAMO (APP)": salida(1, nC + 3) = "ESTADO (APP)"
    i = 1
    For Each f In filas
        i = i + 1
        For c = 1 To nC: salida(i, c) = datos(f, c): Next
        If cHM > 0 Then
            Set hm = NumerosEmbarque(CStr(datos(f, cHM) & ""))
            If hm.Count > 0 Then
                If numA.Exists(hm(1)) Then idR = numA(hm(1)) Else idR = ""
                If cFe > 0 Then DatosViaje salida, i, nC + 1, idR, AFecha(datos(f, cFe)), ctx, porCarga, False
            End If
        End If
    Next
    j = 0
    For Each m In agregar
        j = j + 1: i = i + 1: i0 = i
        If cNro > 0 Then salida(i, cNro) = "HR manual"
        If cFe > 0 Then salida(i, cFe) = AFechaExcel(m("recep"))
        If cFl > 0 Then salida(i, cFl) = m("fletero")
        If cCl > 0 Then salida(i, cCl) = m("origen")
        If cDe > 0 Then salida(i, cDe) = m("destino")
        If cVa > 0 Then If Not IsNull(m("valor")) Then salida(i, cVa) = m("valor")
        If IsNumeric(m("embarque")) Then salida(i, cHM) = CDbl(m("embarque")) Else salida(i, cHM) = m("embarque")
        ' el viaje: por la HR de la planilla si la hay; si no, por el N de embarque
        idR = ""
        For Each nn In m("_nums")
            If Len(idR) = 0 And numA.Exists(nn) Then idR = numA(nn)
        Next
        If ctx("recA").Exists(idR) Then
            Set x = ctx("tramos")(ctx("recA")(idR))
        Else
            Set x = TramoDe(m("_nums"), m("fecha"), tramos)
            If Not x Is Nothing Then
                salida(i, nC + 1) = Nombre(ctx("nomF"), Txt(x("viaje"), "fletero"))
                salida(i, nC + 2) = Unir(ctx("nomL"), Lista(x("tramo"), "origenes")) & " -> " & Unir(ctx("nomL"), Lista(x("tramo"), "destinos"))
                salida(i, nC + 3) = TextoEstado(Txt(EstadoDe(porCarga, x("id")), "estado"))
            End If
        End If
        If Len(CStr(salida(i, nC + 1) & "")) = 0 Then DatosViaje salida, i, nC + 1, idR, m("fecha"), ctx, porCarga, False
        If cFl > 0 And Not x Is Nothing Then
            If SinFletero(m("fletero")) Then salida(i, cFl) = FleteroApp(x, ctx)
        End If
        suma = 0
        For nR = 1 To remitos(j).Count
            suma = suma + remitos(j)(nR)("flete")
        Next
        For nR = 1 To remitos(j).Count
            Set q = remitos(j)(nR)
            If nR > 1 Then
                i = i + 1
                For c = 1 To nC + 3: salida(i, c) = salida(i0, c): Next
                If cVa > 0 Then salida(i, cVa) = Empty
            End If
            If cRe > 0 Then salida(i, cRe) = q("remito")
            If cDe > 0 And Len(q("des")) > 0 Then salida(i, cDe) = q("des")
            If cLo > 0 Then salida(i, cLo) = q("loc")
            If cBu > 0 Then salida(i, cBu) = q("bultos")
            If cKi > 0 Then salida(i, cKi) = q("kilos")
        Next
        ' varios remitos: el valor de cada uno si suman el de la HR; si no, queda el total en el primero
        If cVa > 0 And remitos(j).Count > 1 And Not IsNull(m("valor")) Then
            If Abs(suma - m("valor")) <= 1 Then
                For nR = 1 To remitos(j).Count: salida(i0 + nR - 1, cVa) = remitos(j)(nR)("flete"): Next
            End If
        End If
    Next
    Set ws = wb.Worksheets.Add(After:=wb.Worksheets("HR recibidas"))
    ws.Name = Left$(nomHoja, 31)
    HojaComoTabla ws, salida, "DetalleCostclie"
End Sub

' Numeros de fila (sin el encabezado) cuya fecha es desde "desde". Sin columna de fecha: todas las que tienen datos.
Private Function FilasDesde(ByVal datos As Variant, ByVal cFe As Long, ByVal desde As String) As Collection
    Dim res As New Collection, f As Long, fe As String
    For f = LBound(datos, 1) + 1 To UBound(datos, 1)
        If cFe > 0 Then
            fe = AFecha(datos(f, cFe))
            If Len(fe) > 0 And fe >= desde Then res.Add f
        Else
            res.Add f
        End If
    Next
    Set FilasDesde = res
End Function

' Escribe una matriz (fila 1 = encabezado) como tabla de Excel con encabezado fijo.
Private Sub HojaComoTabla(ByVal ws As Worksheet, ByRef salida() As Variant, ByVal nombreTabla As String)
    Dim c As Long, h As String, lo As ListObject, nF As Long, nC As Long
    nF = UBound(salida, 1): nC = UBound(salida, 2)
    For c = 1 To nC                         ' formatos antes de cargar
        h = Norm(CStr(salida(1, c) & ""))
        If InStr(h, "FECHA") > 0 Then
            ws.Columns(c).NumberFormat = "dd/mm/yyyy"
        ElseIf InStr(h, "EMBARQUE") > 0 Or InStr(h, "REMITO") > 0 And InStr(h, "CANT") = 0 Or InStr(h, "APP") > 0 Then
            ws.Columns(c).NumberFormat = "@"
        ElseIf InStr(h, "VALOR") > 0 Or InStr(h, "NETO") > 0 Or InStr(h, "DIFERENCIA") > 0 Then
            ws.Columns(c).NumberFormat = "#,##0.00"
        End If
    Next
    ws.Range("A1").Resize(nF, nC).Value = salida
    ws.Cells.Font.Name = "Calibri": ws.Cells.Font.Size = 11
    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A1").Resize(nF, nC), , xlYes)
    On Error Resume Next
    lo.Name = nombreTabla
    On Error GoTo 0
    lo.TableStyle = "TableStyleMedium2"
    Autoajustar ws.Range("A1").Resize(nF, nC)
    FijarEncabezado ws
End Sub

' Estado del viaje (copia de estadoViaje de js/app.js).
Private Function EstadoViaje(ByVal v As Object, ByVal porCarga As Object) As String
    Dim t As Object, e As String, rec As Object
    If Lista(v, "tramos").Count = 0 Then EstadoViaje = "enruta": Exit Function
    Set t = v("tramos")(v("tramos").Count)
    e = Txt(EstadoDe(porCarga, Txt(v, "id") & ":" & Txt(t, "id")), "estado")
    ' terceros: la entrega directa del ultimo tramo cierra el viaje (no se agregan tramos)
    Set rec = Obj(v, "recepcion")
    If Txt(v, "tipo") = "tercero" And Not Obj(t, "entrega") Is Nothing Then
        Dim recibido As Boolean
        If Not rec Is Nothing Then recibido = Len(Txt(rec, "fecha")) > 0
        If Len(Txt(t("entrega"), "fecha")) > 0 And Not recibido Then EstadoViaje = "entregado": Exit Function
    End If
    If EsVerdad(v, "cerrado") Then
        Set rec = Obj(v, "recepcion")
        If Not rec Is Nothing Then
            If Len(Txt(rec, "fecha")) > 0 Then
                EstadoViaje = IIf(DiasHabiles(DesdeCuando(t), Txt(rec, "fecha")) * 24 <= LIMITE_HS, "visado", "demora"): Exit Function
            End If
        End If
        If e = "visado" Or e = "demora" Then EstadoViaje = e Else EstadoViaje = "terminado"
    ElseIf Not Contiene(Lista(t, "destinos"), "adactes") Or e = "noaplica" Then
        EstadoViaje = "enruta"
    Else
        EstadoViaje = e
    End If
End Function

' Fecha en que el viaje llego a ADA (cierre a mano o HR), o "".
Private Function FechaLlegada(ByVal v As Object, ByVal porCarga As Object) As String
    Dim t As Object, rec As Object, p As Object
    Set rec = Obj(v, "recepcion")
    If Not rec Is Nothing Then
        FechaLlegada = Txt(rec, "fecha")
        If Len(FechaLlegada) > 0 Then Exit Function
    End If
    If Lista(v, "tramos").Count = 0 Then Exit Function
    Set t = v("tramos")(v("tramos").Count)
    Set p = EstadoDe(porCarga, Txt(v, "id") & ":" & Txt(t, "id"))
    If (Txt(p, "estado") = "visado" Or Txt(p, "estado") = "demora") And p("recepciones").Count > 0 Then FechaLlegada = Txt(p("recepciones")(1), "fecha")
End Function

' Pestana "Resumen": numeros del dia y alertas (viajes demorados o sin recepcion, HR recibidas sin viaje).
Private Sub HojaResumen(ByVal ws As Worksheet, ByVal viajes As Collection, ByVal porCarga As Object, ByVal sob As Collection, _
                        ByVal sinHR As Collection, ByVal recs As Collection, ByVal libroHR As Object, ByVal hoyS As String, ByVal ctx As Object, ByVal nomF As Object, ByVal nomC As Object, ByVal nomL As Object)
    Dim v As Variant, t As Variant, e As String, f As Long, i As Long, r As Variant, p As Object, ult As Object
    Dim cargados As Long, tramosHoy As Long, llegaron As Long, entregas As Long, pend As Long, ruta As Long, alertas As Long
    Dim hrHoy As Long, valorHoy As Double, hayHoy As Boolean, cab As Variant, tabla() As Variant, n As Long
    Dim pendFac As Long, valorPendFac As Double, k As Variant, x As Object, nS As Long

    ws.Name = "Resumen"
    ws.Cells.Font.Name = "Calibri": ws.Cells.Font.Size = 11
    mailKPIs = "": mailSecciones = ""
    For Each v In viajes
        hayHoy = False
        For Each t In Lista(v, "tramos")
            If Txt(t, "fecha") = hoyS Then tramosHoy = tramosHoy + 1: hayHoy = True
            If Not Obj(t, "entrega") Is Nothing Then
                If Txt(t("entrega"), "fecha") = hoyS Then entregas = entregas + 1
            End If
        Next
        If hayHoy Then cargados = cargados + 1
        e = EstadoViaje(v, porCarga)
        If (e = "visado" Or e = "demora") And FechaLlegada(v, porCarga) = hoyS Then llegaron = llegaron + 1
        If e = "enruta" Then ruta = ruta + 1
        If e = "pendiente" Or e = "demorado" Or e = "sinrecepcion" Or e = "sindatos" Then pend = pend + 1
        If e = "demorado" Or e = "sinrecepcion" Then alertas = alertas + 1
    Next
    If Not libroHR Is Nothing Then
        For Each r In libroHR("recs")
            If r("fecha") = hoyS Then
                hrHoy = hrHoy + 1
                If Not IsNull(r("valor")) Then valorHoy = valorHoy + r("valor")
            End If
        Next
    End If

    ws.Range("A1").Value = "Resumen del d" & ChrW(237) & "a " & Format$(FechaDe(hoyS), "dd/mm/yyyy")
    ws.Range("A1").Font.Size = 16: ws.Range("A1").Font.Bold = True: ws.Range("A1").Font.Color = RGB(33, 80, 150)
    If libroHR Is Nothing Then
        ws.Range("A2").Value = "Generado el " & Format$(Now, "dd/mm/yyyy hh:nn") & "  (sin planilla de HR)"
    Else
        ws.Range("A2").Value = "Generado el " & Format$(Now, "dd/mm/yyyy hh:nn") & "  (planilla de HR: " & libroHR("archivo") & ")"
    End If
    ws.Range("A2").Font.Color = RGB(95, 107, 122)
    f = 4
    FilaDato ws, f, "Viajes cargados hoy", cargados
    FilaDato ws, f, "Tramos cargados hoy", tramosHoy
    FilaDato ws, f, "Viajes entregados en ADA hoy", llegaron
    FilaDato ws, f, "Entregas al cliente hoy", entregas
    If Not libroHR Is Nothing Then
        FilaDato ws, f, "HR recibidas hoy (planilla)", hrHoy
        FilaDato ws, f, "Valor de las HR de hoy", valorHoy, "[$$-2C0A] #,##0.00"   ' pesos argentinos (2C0A = es-AR), sin depender de la PC
        For Each r In recs                   ' todas las de la app desde desdeHR, no solo las del mes de la planilla
            If r("fecha") >= ctx("desdeHR") And Not ctx("facturaDe").Exists(r("id")) Then
                pendFac = pendFac + 1
                If EsNumero(r("valor")) Then valorPendFac = valorPendFac + r("valor")
            End If
        Next
        For Each k In sinHR                  ' y los viajes entregados sin HR (como la pantalla Facturacion)
            If Not ctx("facturaDe").Exists("viaje:" & k("id")) Then
                pendFac = pendFac + 1
                If k("enManual") Then       ' con el valor de HR_manuales, como en la pestana HR recibidas
                    If EsNumero(k("manual")("valor")) Then valorPendFac = valorPendFac + k("manual")("valor")
                End If
            End If
        Next
        FilaDato ws, f, "HR pendientes de facturaci" & ChrW(243) & "n", pendFac
        FilaDato ws, f, "Valor HR pendiente de facturar", valorPendFac, "[$$-2C0A] #,##0.00"
    End If
    FilaDato ws, f, "Pendientes por recibir en ADA", pend
    FilaDato ws, f, "En ruta (todav" & ChrW(237) & "a no vuelven a base)", ruta
    FilaDato ws, f, "Demorados o sin recepci" & ChrW(243) & "n", alertas, , alertas > 0

    ' alertas: viajes demorados o sin recepcion
    f = f + 1
    Titulo ws, f, "Alertas: viajes demorados o sin recepci" & ChrW(243) & "n (m" & ChrW(225) & "s de 24 hs)"
    ReDim tabla(0 To alertas, 1 To 9)
    cab = Array("TRANSPORTE", "CHOFER", "TIPO", ChrW(218) & "LTIMO TRAMO", "ORIGEN", "DESTINO", "D" & ChrW(205) & "AS", "ESTADO", "CARG" & ChrW(211))
    For i = 1 To 9: tabla(0, i) = cab(i - 1): Next
    n = 0
    For Each v In viajes
        e = EstadoViaje(v, porCarga)
        If e = "demorado" Or e = "sinrecepcion" Then
            n = n + 1: Set ult = v("tramos")(v("tramos").Count)
            Set p = EstadoDe(porCarga, Txt(v, "id") & ":" & Txt(ult, "id"))
            tabla(n, 1) = Nombre(nomF, Txt(v, "fletero")): tabla(n, 2) = Nombre(nomC, Txt(v, "chofer"))
            tabla(n, 3) = TextoTipo(Txt(v, "tipo")): tabla(n, 4) = AFechaExcel(Txt(ult, "fecha"))
            tabla(n, 5) = Unir(nomL, Lista(ult, "origenes")): tabla(n, 6) = Unir(nomL, Lista(ult, "destinos"))
            tabla(n, 7) = Num(p, "dias"): tabla(n, 8) = TextoEstado(e)
            If Not Obj(v, "usuario") Is Nothing Then tabla(n, 9) = Txt(v("usuario"), "nombre")
        End If
    Next
    f = TablaResumen(ws, f, tabla, n, 9, Array(4), Array(1, 2, 3, 5, 6, 8, 9), "Sin alertas: no hay viajes demorados.")

    ' alertas: en el sistema y no en la app
    f = f + 1
    Titulo ws, f, "Alertas: est" & ChrW(225) & "n en Saadis o en HR manuales y no en la app (desde el " & Format$(FechaDe(ctx("desdeHR")), "dd/mm/yyyy") & ")"
    n = sob.Count
    ReDim tabla(0 To n, 1 To 6)
    tabla(0, 1) = "FECHA RECEP.": tabla(0, 2) = "N" & ChrW(176) & " EMBARQUE": tabla(0, 3) = "TRANSPORTE": tabla(0, 4) = "VALOR": tabla(0, 5) = "REMITOS": tabla(0, 6) = "FUENTE"
    i = 0
    For Each r In sob
        i = i + 1
        tabla(i, 1) = AFechaExcel(Txt(r, "fecha")): tabla(i, 2) = Txt(r, "embarque"): tabla(i, 3) = Txt(r, "fletero")
        If EsNumero(r("valor")) Then tabla(i, 4) = r("valor")
        If EsNumero(r("remitos")) Then tabla(i, 5) = r("remitos")
        tabla(i, 6) = Txt(r, "fuente")
    Next
    f = TablaResumen(ws, f, tabla, n, 6, Array(1), Array(2, 3, 6), "Ninguna: todas las HR tienen su viaje en la app.")

    ' alertas al reves: entregados en la app y sin HR en el sistema ni en HR manuales
    For Each k In sinHR
        If Not k("enManual") Then nS = nS + 1
    Next
    f = f + 1
    Titulo ws, f, "Alertas: entregados en la app y no est" & ChrW(225) & "n en Saadis ni en HR manuales (falta cargarlos)"
    ReDim tabla(0 To nS, 1 To 8)
    cab = Array("FECHA ENTREGA", "N" & ChrW(176) & " EMBARQUE", "TRANSPORTE", "CHOFER", "ORIGEN", "DESTINO", "D" & ChrW(205) & "AS SIN CARGAR", "CARG" & ChrW(211))
    For i = 1 To 8: tabla(0, i) = cab(i - 1): Next
    i = 0
    For Each k In sinHR
        If Not k("enManual") Then
            i = i + 1: Set x = k("x")
            tabla(i, 1) = AFechaExcel(k("fecha"))
            tabla(i, 2) = IIf(Len(x("embarque")) > 0, x("embarque"), "Sin N" & ChrW(176))
            tabla(i, 3) = Nombre(nomF, Txt(x("viaje"), "fletero")): tabla(i, 4) = Nombre(nomC, Txt(x("viaje"), "chofer"))
            tabla(i, 5) = Unir(nomL, Lista(x("tramo"), "origenes")): tabla(i, 6) = Unir(nomL, Lista(x("tramo"), "destinos"))
            tabla(i, 7) = Dias(k("fecha"), hoyS)
            If Not Obj(x("viaje"), "usuario") Is Nothing Then tabla(i, 8) = Txt(x("viaje")("usuario"), "nombre")
        End If
    Next
    f = TablaResumen(ws, f, tabla, nS, 8, Array(1), Array(2, 3, 4, 5, 6, 8), "Ninguno: todo lo entregado est" & ChrW(225) & " en el sistema.")
    ws.Columns(1).ColumnWidth = 34

    mailAlertas = alertas + n + nS
    mailHTML = "<div style=""font-family:Calibri,Arial,sans-serif;font-size:11pt;color:#1b2430"">" & _
        "<h2 style=""color:#215096;margin:0 0 4px"">" & Hx(ws.Range("A1").Value) & "</h2>" & _
        "<p style=""color:#5f6b7a;margin:0 0 12px"">" & Hx(ws.Range("A2").Value) & "</p>" & _
        "<table style=""border-collapse:collapse"">" & mailKPIs & "</table>" & mailSecciones & _
        "<p style=""color:#5f6b7a;margin-top:16px"">Adjunto: CARGAS DIARIAS.xlsx (pesta" & ChrW(241) & "as Resumen, Viajes, HR recibidas, Detalle costclie y HR sin viaje).<br>" & _
        "Mail autom" & ChrW(225) & "tico de Gesti" & ChrW(243) & "n de Cargas.</p></div>"
    ws.Activate
End Sub

Private Sub FilaDato(ByVal ws As Worksheet, ByRef f As Long, ByVal texto As String, ByVal valor As Variant, _
                     Optional ByVal formato As String = "0", Optional ByVal alerta As Boolean = False)
    ws.Cells(f, 1).Value = texto
    ws.Cells(f, 2).Value = valor
    ws.Cells(f, 2).NumberFormat = formato
    mailKPIs = mailKPIs & "<tr><td style=""padding:3px 18px 3px 0;border-bottom:1px solid #d9dee6" & IIf(alerta, ";color:#b42318", "") & """>" & Hx(texto) & _
        "</td><td style=""padding:3px 0;border-bottom:1px solid #d9dee6;text-align:right;font-weight:bold" & IIf(alerta, ";color:#b42318", "") & """>" & _
        Hx(TextoValor(valor, formato)) & "</td></tr>"
    ws.Cells(f, 2).Font.Bold = True
    ws.Cells(f, 2).HorizontalAlignment = xlRight
    If alerta Then ws.Range(ws.Cells(f, 1), ws.Cells(f, 2)).Font.Color = RGB(180, 35, 24)
    With ws.Range(ws.Cells(f, 1), ws.Cells(f, 2)).Borders(xlEdgeBottom)
        .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(217, 222, 230)
    End With
    f = f + 1
End Sub

' Valor como texto para el mail: los importes en pesos ($ 1.234,56); el resto con su formato.
Private Function TextoValor(ByVal valor As Variant, ByVal formato As String) As String
    If InStr(formato, "2C0A") > 0 Then TextoValor = "$ " & Format$(valor, "#,##0.00") Else TextoValor = Format$(valor, formato)
End Function

Private Sub Titulo(ByVal ws As Worksheet, ByRef f As Long, ByVal texto As String)
    ws.Cells(f, 1).Value = texto
    ws.Cells(f, 1).Font.Bold = True: ws.Cells(f, 1).Font.Size = 12: ws.Cells(f, 1).Font.Color = RGB(33, 80, 150)
    mailSecciones = mailSecciones & "<h3 style=""color:#215096;margin:18px 0 6px"">" & Hx(texto) & "</h3>"
    f = f + 1
End Sub

' Escribe una tabla chica (encabezado azul, bordes) en la fila f; devuelve la fila siguiente libre.
Private Function TablaResumen(ByVal ws As Worksheet, ByVal f As Long, ByRef tabla() As Variant, ByVal n As Long, ByVal nC As Long, _
                              ByVal colsFecha As Variant, ByVal colsTexto As Variant, ByVal vacio As String) As Long
    Dim c As Variant, i As Long, k As Long, html As String, v As Variant
    If n = 0 Then
        ws.Cells(f, 1).Value = vacio: ws.Cells(f, 1).Font.Italic = True: ws.Cells(f, 1).Font.Color = RGB(95, 107, 122)
        mailSecciones = mailSecciones & "<p style=""font-style:italic;color:#5f6b7a;margin:0"">" & Hx(vacio) & "</p>"
        TablaResumen = f + 2: Exit Function
    End If
    ' la misma tabla para el mail
    html = "<table style=""border-collapse:collapse;font-size:10pt"">"
    For i = 0 To n
        html = html & "<tr>"
        For k = 1 To nC
            v = tabla(i, k)
            If VarType(v) = vbDate Then
                v = Format$(v, "dd/mm/yyyy")
            ElseIf EsNumero(v) Then
                If v <> Int(v) Then v = Format$(v, "#,##0.00")
            End If
            If i = 0 Then
                html = html & "<th style=""background:#215096;color:#fff;padding:4px 8px;text-align:left"">" & Hx(v) & "</th>"
            Else
                html = html & "<td style=""padding:4px 8px;border:1px solid #d9dee6" & IIf(i Mod 2 = 0, ";background:#eef3f9", "") & """>" & Hx(v) & "</td>"
            End If
        Next
        html = html & "</tr>"
    Next
    mailSecciones = mailSecciones & html & "</table>"
    For Each c In colsTexto: ws.Cells(f, c).Resize(n + 1, 1).NumberFormat = "@": Next
    For Each c In colsFecha: ws.Cells(f, c).Resize(n + 1, 1).NumberFormat = "dd/mm/yyyy": Next
    ws.Cells(f, 1).Resize(n + 1, nC).Value = tabla
    FormatoTabla ws.Cells(f, 1).Resize(n + 1, nC), False
    ws.Cells(f, 1).Resize(n + 1, nC).Columns.AutoFit
    TablaResumen = f + n + 2
End Function

' Una fila de tramo (mismas columnas que la app).
Private Sub FilaTramo(ByRef datos() As Variant, ByVal i As Long, ByVal x As Object, ByVal porCarga As Object, _
                      ByVal nomF As Object, ByVal nomC As Object, ByVal nomL As Object)
    Dim v As Object, t As Object, p As Object, r As Variant, s As String
    Set v = x("viaje"): Set t = x("tramo"): Set p = EstadoDe(porCarga, x("id"))
    datos(i, 1) = AFechaExcel(x("fecha"))
    datos(i, 2) = TextoTipo(Txt(v, "tipo"))
    datos(i, 3) = Nombre(nomF, Txt(v, "fletero"))
    datos(i, 4) = Nombre(nomC, Txt(v, "chofer"))
    datos(i, 5) = (x("n") + 1) & "/" & v("tramos").Count
    datos(i, 6) = Unir(nomL, Lista(t, "origenes"))
    datos(i, 7) = Unir(nomL, Lista(t, "destinos"))
    datos(i, 8) = Txt(t, "embarque")
    datos(i, 9) = Txt(t, "aclaracion")
    datos(i, 10) = TextoEstado(Txt(p, "estado"))
    For Each r In p("recepciones")
        s = s & IIf(Len(s) > 0, " / ", "") & Txt(r, "embarque")
    Next
    datos(i, 11) = s
    If Not Obj(p, "entrega") Is Nothing Then
        datos(i, 12) = AFechaExcel(Txt(p("entrega"), "fecha"))
    ElseIf p("recepciones").Count > 0 Then
        datos(i, 12) = AFechaExcel(Txt(p("recepciones")(1), "fecha"))
    End If
    If Not Obj(p, "entrega") Is Nothing Or p("recepciones").Count > 0 Then datos(i, 13) = Num(p, "dias")
    If Not Obj(v, "usuario") Is Nothing Then datos(i, 14) = Txt(v("usuario"), "nombre")
End Sub

Private Function EstadoDe(ByVal porCarga As Object, ByVal id As String) As Object
    Dim d As Object
    If porCarga.Exists(id) Then
        Set d = porCarga(id)
    Else
        Set d = NuevoDict(): Set d("recepciones") = New Collection
    End If
    Set EstadoDe = d
End Function

Private Function TextoTipo(ByVal t As String) As String
    Select Case t
        Case "ada": TextoTipo = "ADA"
        Case "tercero": TextoTipo = "Tercero"
    End Select
End Function

' Encabezado azul con letra blanca, bordes finos grises y autofiltro.
Private Sub FormatoTabla(ByVal rng As Range, Optional ByVal conFiltro As Boolean = True)
    Dim b As Variant
    With rng.Rows(1)
        .Interior.Color = RGB(33, 80, 150)
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
    End With
    On Error Resume Next                 ' los bordes "inside" no existen si hay una sola fila
    For Each b In Array(xlEdgeLeft, xlEdgeTop, xlEdgeBottom, xlEdgeRight, xlInsideVertical, xlInsideHorizontal)
        With rng.Borders(b)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .Color = RGB(217, 222, 230)
        End With
    Next
    On Error GoTo 0
    If conFiltro Then rng.AutoFilter
End Sub

' Autoajusta el ancho de las columnas al contenido, con tope de 60.
Private Sub Autoajustar(ByVal rng As Range)
    Dim c As Range
    rng.Columns.AutoFit
    For Each c In rng.Columns
        If c.ColumnWidth > 60 Then c.ColumnWidth = 60
        If c.ColumnWidth < 8 Then c.ColumnWidth = 8
    Next
End Sub

' Inmoviliza la fila 1 (encabezado fijo).
Private Sub FijarEncabezado(ByVal ws As Worksheet)
    On Error Resume Next                 ' si Excel corre oculto y no puede, el Excel se guarda igual
    ws.Parent.Activate
    ws.Activate
    With ws.Parent.Windows(1)
        .FreezePanes = False
        .SplitColumn = 0
        .SplitRow = 1
        .FreezePanes = True
    End With
    ws.Range("A1").Select
End Sub

Private Function TextoEstado(ByVal e As String) As String
    Select Case e
        Case "visado": TextoEstado = "Entregado en ADA"
        Case "demora": TextoEstado = "Entregado en ADA con demora"
        Case "pendiente": TextoEstado = "En viaje"
        Case "demorado": TextoEstado = "Demorado"
        Case "sinrecepcion": TextoEstado = "Sin recepci" & ChrW(243) & "n"
        Case "entregado": TextoEstado = "Entregado al cliente"
        Case "sindatos": TextoEstado = "Falta planilla HR"
        Case "noaplica": TextoEstado = "No va a ADA"
    End Select
End Function

Private Function Nombres(ByVal c As Collection) As Object
    Dim d As Object, x As Variant
    Set d = NuevoDict()
    For Each x In c
        d(Txt(x, "id")) = Txt(x, "nombre")
    Next
    Set Nombres = d
End Function

Private Function Nombre(ByVal d As Object, ByVal id As String) As String
    If d.Exists(id) Then Nombre = d(id)
End Function

Private Function Unir(ByVal d As Object, ByVal ids As Collection) As String
    Dim i As Variant, s As String
    For Each i In ids
        If Len(Nombre(d, CStr(i))) > 0 Then s = s & IIf(Len(s) > 0, " + ", "") & Nombre(d, CStr(i))
    Next
    Unir = s
End Function

Private Function AFechaExcel(ByVal s As String) As Variant
    If Len(s) >= 10 Then AFechaExcel = DateSerial(CInt(Left$(s, 4)), CInt(Mid$(s, 6, 2)), CInt(Mid$(s, 9, 2))) Else AFechaExcel = Empty
End Function

' ------------------------------------------------------------------ mail del reporte (Outlook)
' Manda el resumen del dia (el mismo de la pestana Resumen) con el Excel adjunto. Devuelve como salio.
Private Function EnviarMail(ByVal adjunto As String, ByVal hoyS As String) As String
    Dim ol As Object, ns As Object, m As Object, nuevo As Boolean, asunto As String
    On Error GoTo FalloMail
    On Error Resume Next
    Set ol = GetObject(, "Outlook.Application")          ' Outlook abierto: se usa ese
    On Error GoTo FalloMail
    If ol Is Nothing Then Set ol = CreateObject("Outlook.Application"): nuevo = True
    Set ns = ol.GetNamespace("MAPI")
    ns.Logon
    asunto = "Cargas diarias " & Format$(FechaDe(hoyS), "dd/mm/yyyy")
    If mailAlertas > 0 Then asunto = asunto & " - " & mailAlertas & " alerta" & IIf(mailAlertas > 1, "s", "")
    Set m = ol.CreateItem(0)                              ' olMailItem
    m.To = cfg("mailPara")
    m.CC = cfg("mailCC")
    m.Subject = asunto
    m.HTMLBody = mailHTML
    m.Attachments.Add adjunto
    m.Send
    If nuevo Then                                         ' Outlook estaba cerrado: que salga antes de que se cierre
        ns.SendAndReceive False
        Application.Wait Now + TimeSerial(0, 0, 20)
    End If
    EnviarMail = "Mail enviado a " & cfg("mailPara") & IIf(Len(cfg("mailCC")) > 0, " (CC: " & cfg("mailCC") & ")", "") & "."
    Escribir EnviarMail
    Exit Function
FalloMail:
    EnviarMail = "ERROR: no se pudo mandar el mail (" & Err.Description & "). El Excel quedo guardado."
    Escribir EnviarMail
End Function

Private Function Hx(ByVal v As Variant) As String
    Dim s As String
    s = CStr(v & "")
    s = Replace(s, "&", "&amp;"): s = Replace(s, "<", "&lt;"): s = Replace(s, ">", "&gt;"): s = Replace(s, """", "&quot;")
    Hx = s
End Function

' ------------------------------------------------------------------ texto y fechas (copia de js/util.js)
' Mayusculas, sin tildes, solo letras y numeros separados por un espacio.
Private Function Norm(ByVal s As String) As String
    Dim i As Long, c As Long, ch As String, r As String, prev As Boolean
    For i = 1 To Len(s)
        c = AscW(Mid$(s, i, 1)): If c < 0 Then c = c + 65536
        Select Case c
            Case 192 To 197, 224 To 229: ch = "A"
            Case 200 To 203, 232 To 235: ch = "E"
            Case 204 To 207, 236 To 239: ch = "I"
            Case 210 To 214, 242 To 246: ch = "O"
            Case 217 To 220, 249 To 252: ch = "U"
            Case 209, 241: ch = "N"
            Case 199, 231: ch = "C"
            Case 221, 253, 255: ch = "Y"
            Case 48 To 57: ch = ChrW(c)
            Case 65 To 90: ch = ChrW(c)
            Case 97 To 122: ch = ChrW(c - 32)
            Case Else: ch = " "
        End Select
        If ch = " " Then
            If Not prev And Len(r) > 0 Then r = r & " "
            prev = True
        Else
            r = r & ch: prev = False
        End If
    Next
    Norm = RTrim$(r)
End Function

' Clave de un nombre de transporte: palabras ordenadas, sin "TTE" ni relleno.
Private Function ClaveNombre(ByVal s As String) As String
    Dim w As Variant, ps() As String, n As Long, i As Long, j As Long, t As String
    Const RELLENO As String = "|TTE|TRANSPORTE|TRANSP|EN|EL|DE|CAMION|FE|ERRATAS|"
    s = Norm(s)
    If Len(s) = 0 Then Exit Function
    ReDim ps(1 To 1)
    For Each w In Split(s, " ")
        If Len(w) > 0 And InStr(RELLENO, "|" & w & "|") = 0 Then n = n + 1: ReDim Preserve ps(1 To n): ps(n) = w
    Next
    If n = 0 Then Exit Function
    For i = 2 To n
        t = ps(i): j = i - 1
        Do While j >= 1
            If StrComp(ps(j), t, vbBinaryCompare) <= 0 Then Exit Do
            ps(j + 1) = ps(j): j = j - 1
        Loop
        ps(j + 1) = t
    Next
    ClaveNombre = Join(ps, " ")
End Function

' Numeros de embarque dentro de un texto ("278/5682", "CEPAS 6100005530"): los de CEPAS 61xxxxxxxx sin el 61.
Private Function NumerosEmbarque(ByVal s As String) As Collection
    Dim res As New Collection, i As Long, n As String, ch As String
    s = s & " "
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch >= "0" And ch <= "9" Then
            n = n & ch
        Else
            If Len(n) >= 3 Then
                If Len(n) = 10 And Left$(n, 2) = "61" Then n = Mid$(n, 3)
                Do While Left$(n, 1) = "0": n = Mid$(n, 2): Loop
                If Len(n) >= 3 Then If Not Contiene(res, n) Then res.Add n
            End If
            n = ""
        End If
    Next
    Set NumerosEmbarque = res
End Function

Private Function Contiene(ByVal c As Collection, ByVal s As String) As Boolean
    Dim x As Variant
    For Each x In c
        If x = s Then Contiene = True: Exit Function
    Next
End Function

Private Function Interseca(ByVal a As Collection, ByVal b As Collection) As Boolean
    Dim x As Variant
    For Each x In a
        If Contiene(b, CStr(x)) Then Interseca = True: Exit Function
    Next
End Function

Private Function FechaDe(ByVal s As String) As Date
    FechaDe = DateSerial(CInt(Left$(s, 4)), CInt(Mid$(s, 6, 2)), CInt(Mid$(s, 9, 2)))
End Function

Private Function Dias(ByVal a As String, ByVal b As String) As Long
    If Len(a) < 10 Or Len(b) < 10 Then Dias = 100000: Exit Function
    Dias = CLng(FechaDe(b) - FechaDe(a))
End Function

' Feriados nacionales: copia de FERIADOS en js/util.js (si se cambia uno, cambiar el otro).
' Los dias no laborables (turisticos, Jueves Santo) no van: para el deposito son dias normales.
Private Function EsFeriado(ByVal f As String) As Boolean
    Dim FERIADOS_2026 As String, FERIADOS_2027 As String
    FERIADOS_2026 = "2026-01-01,2026-02-16,2026-02-17,2026-03-24,2026-04-02,2026-04-03,2026-05-01,2026-05-25,2026-06-15,2026-06-20,2026-07-09,2026-08-17,2026-10-12,2026-11-09,2026-11-23,2026-12-08,2026-12-25"
    FERIADOS_2027 = "2027-01-01,2027-02-08,2027-02-09,2027-03-24,2027-03-26,2027-04-02,2027-05-01,2027-05-25,2027-06-20,2027-06-21,2027-07-09,2027-08-16,2027-10-11,2027-12-08,2027-12-25"
    EsFeriado = InStr(1, FERIADOS_2026 & "," & FERIADOS_2027, f) > 0
End Function

' Dias de demora: de a+1 hasta b, sin domingos ni feriados (copia de diasHabiles en js/util.js).
Private Function DiasHabiles(ByVal a As String, ByVal b As String) As Long
    Dim total As Long, i As Long, n As Long, f As Date
    total = Dias(a, b)
    If total <= 0 Or total >= 100000 Then DiasHabiles = total: Exit Function
    For i = 1 To total
        f = FechaDe(a) + i
        If Weekday(f, vbSunday) <> 1 And Not EsFeriado(Format$(f, "yyyy-mm-dd")) Then n = n + 1
    Next
    DiasHabiles = n
End Function

Private Function SumarDias(ByVal s As String, ByVal n As Long) As String
    SumarDias = Format$(FechaDe(s) + n, "yyyy-mm-dd")
End Function

' ------------------------------------------------------------------ ayudas para Dictionary
Private Function NuevoDict() As Object
    Set NuevoDict = CreateObject("Scripting.Dictionary")
End Function

Private Sub Poner(ByVal d As Object, ByVal k As String, ByVal v As Variant)
    If d.Exists(k) Then d.Remove k
    d.Add k, v
End Sub

Private Function Txt(ByVal d As Object, ByVal k As String) As String
    If d.Exists(k) Then
        If Not IsObject(d(k)) Then If Not IsNull(d(k)) Then Txt = CStr(d(k))
    End If
End Function

Private Function Num(ByVal d As Object, ByVal k As String) As Double
    If d.Exists(k) Then
        If Not IsObject(d(k)) Then If IsNumeric(d(k)) Then Num = CDbl(d(k))
    End If
End Function

Private Function Obj(ByVal d As Object, ByVal k As String) As Object
    If d.Exists(k) Then If IsObject(d(k)) Then Set Obj = d(k)
End Function

Private Function EsVerdad(ByVal d As Object, ByVal k As String) As Boolean
    If d.Exists(k) Then
        If VarType(d(k)) = vbBoolean Then EsVerdad = d(k)
    End If
End Function

Private Function Lista(ByVal d As Object, ByVal k As String) As Collection
    Set Lista = Nothing
    If d.Exists(k) Then If IsObject(d(k)) Then If TypeName(d(k)) = "Collection" Then Set Lista = d(k)
    If Lista Is Nothing Then Set Lista = New Collection
End Function

' ------------------------------------------------------------------ JSON
Private Function JStr(ByVal s As String) As String
    Dim i As Long, c As Long, r As String
    r = """"
    For i = 1 To Len(s)
        c = AscW(Mid$(s, i, 1)): If c < 0 Then c = c + 65536
        Select Case c
            Case 34: r = r & "\"""
            Case 92: r = r & "\\"
            Case 32 To 126: r = r & ChrW(c)
            Case Else: r = r & "\u" & Right$("000" & Hex$(c), 4)
        End Select
    Next
    JStr = r & """"
End Function

Private Function NumJson(ByVal x As Double) As String
    NumJson = Trim$(Str$(x))      ' Str$ siempre usa punto decimal
    If Left$(NumJson, 1) = "." Then NumJson = "0" & NumJson
    If Left$(NumJson, 2) = "-." Then NumJson = "-0" & Mid$(NumJson, 2)
End Function

Private Function ParseJson(ByVal s As String) As Variant
    Dim v As Variant
    jsS = s: jsP = 1: jsBarra = 0
    LeerValor v
    If IsObject(v) Then Set ParseJson = v Else ParseJson = v
End Function

Private Sub Espacios()
    Do While jsP <= Len(jsS)
        Select Case Mid$(jsS, jsP, 1)
            Case " ", vbTab, vbCr, vbLf: jsP = jsP + 1
            Case Else: Exit Do
        End Select
    Loop
End Sub

Private Sub LeerValor(ByRef v As Variant)
    Espacios
    Select Case Mid$(jsS, jsP, 1)
        Case "{": Set v = LeerObjeto()
        Case "[": Set v = LeerLista()
        Case """": v = LeerTexto()
        Case "t": jsP = jsP + 4: v = True
        Case "f": jsP = jsP + 5: v = False
        Case "n": jsP = jsP + 4: v = Null
        Case Else: v = LeerNumero()
    End Select
End Sub

Private Function LeerObjeto() As Object
    Dim d As Object, k As String, v As Variant, ch As String
    Set d = NuevoDict()
    jsP = jsP + 1: Espacios
    If Mid$(jsS, jsP, 1) = "}" Then jsP = jsP + 1: Set LeerObjeto = d: Exit Function
    Do
        Espacios
        k = LeerTexto()
        Espacios: jsP = jsP + 1          ' :
        LeerValor v
        If d.Exists(k) Then d.Remove k
        d.Add k, v
        Espacios
        ch = Mid$(jsS, jsP, 1): jsP = jsP + 1
        If ch <> "," Then Exit Do
    Loop
    Set LeerObjeto = d
End Function

Private Function LeerLista() As Collection
    Dim c As New Collection, v As Variant, ch As String
    jsP = jsP + 1: Espacios
    If Mid$(jsS, jsP, 1) = "]" Then jsP = jsP + 1: Set LeerLista = c: Exit Function
    Do
        LeerValor v
        c.Add v
        Espacios
        ch = Mid$(jsS, jsP, 1): jsP = jsP + 1
        If ch <> "," Then Exit Do
    Loop
    Set LeerLista = c
End Function

Private Function LeerTexto() As String
    Dim r As String, q As Long
    jsP = jsP + 1                        ' comilla de apertura
    Do
        q = InStr(jsP, jsS, """")
        If jsBarra < jsP And jsBarra <> -1 Then
            jsBarra = InStr(jsP, jsS, "\")
            If jsBarra = 0 Then jsBarra = -1
        End If
        If jsBarra > 0 And jsBarra < q Then
            r = r & Mid$(jsS, jsP, jsBarra - jsP)
            Select Case Mid$(jsS, jsBarra + 1, 1)
                Case "n": r = r & vbLf
                Case "t": r = r & vbTab
                Case "r": r = r & vbCr
                Case "b": r = r & Chr$(8)
                Case "f": r = r & Chr$(12)
                Case "u": r = r & ChrW(CLng("&H" & Mid$(jsS, jsBarra + 2, 4))): jsBarra = jsBarra + 4
                Case Else: r = r & Mid$(jsS, jsBarra + 1, 1)      ' \" \\ \/
            End Select
            jsP = jsBarra + 2
        Else
            r = r & Mid$(jsS, jsP, q - jsP)
            jsP = q + 1
            Exit Do
        End If
    Loop
    LeerTexto = r
End Function

Private Function LeerNumero() As Double
    Dim i As Long
    i = jsP
    Do While i <= Len(jsS)
        If InStr("+-0123456789.eE", Mid$(jsS, i, 1)) = 0 Then Exit Do
        i = i + 1
    Loop
    LeerNumero = Val(Mid$(jsS, jsP, i - jsP))
    jsP = i
End Function
