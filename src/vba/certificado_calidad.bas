Option Explicit
' VERSION 7 (ajustado a las 2 filas nuevas en la carta: productos en J24:P33, parrafos extra en filas 20 y 21; no cambia el alto de las filas de espacio; incluye todo lo de la V6: renglones mas altos para que la carta ocupe mas la hoja al imprimir: productos, parrafos y datos del cliente; incluye todo lo de la V5: nueva macro CambiarCarpetaCarta: elige la carpeta donde se guardan los PDF; incluye todo lo de la V4: datos del cliente como en las demas cartas: razon social, RFC y direccion fiscal salen de la lista de clientes (si el nombre de pila tiene varias razones sociales pregunta cual usar), Dictamen y Remision en el mismo bloque; se quito Lugar y fecha; la garantia y los casos de no aplicacion van arriba, bajo CERTIFICACION; ya no se agrega el vencimiento a los productos (se quitaron del panel Periodo y Mes de vencimiento); panel: K3 fecha, K4 nombre del cliente, K5 dictamen, K6 garantia (meses), K7 no. de remision, K8 y K9 parrafos extra; productos en J22:P31)

' =====================================================================
'  CERTIFICADO DE CALIDAD (EQUIPOS NUEVOS)
'  Pegar en: Alt+F11 > doble clic en "Modulo2" (reemplaza TODO su contenido).
'  Hojas: "Carta" (la carta a la izquierda A:H y el panel de captura J:P a la derecha; lo que se imprime es A:H),
'         "Listas" (clientes) y "TextosCarta" (textos y listas editables).
' =====================================================================

Private Const HL As String = "Carta"
Private Const FILA_PROD_INI As Long = 24
Private Const FILA_PROD_FIN As Long = 33
Private Const FILA_EXTRA_INI As Long = 20
Private Const FILA_EXTRA_FIN As Long = 21

' ---------------------------------------------------------------------
'  Evento de cambios (lo llama ThisWorkbook)
' ---------------------------------------------------------------------
Public Sub ProcesarCambioCarta(ByVal Sh As Object, ByVal Target As Range)
    Dim ws As Worksheet
    If Sh.Name = "TextosCarta" Then
        If Not Intersect(Target, Sh.Range("B3:B16")) Is Nothing Then
            On Error Resume Next
            Application.EnableEvents = False
            Worksheets(HL).Calculate
            AjustarAlturasCarta
            Application.EnableEvents = True
            On Error GoTo 0
        End If
        Exit Sub
    End If
    If Sh.Name <> HL Then Exit Sub
    Set ws = Sh
    On Error GoTo Fin
    Application.EnableEvents = False
    MayusculasCarta ws, Target
    AplicarAmericanoCarta ws, Target
    If Not Intersect(Target, ws.Range("K3")) Is Nothing Then FormatearFechaCarta ws
    If Not Intersect(Target, ws.Range("K4")) Is Nothing Then ElegirRazonSocial ws
    If Not Intersect(Target, ws.Range("K7")) Is Nothing Then FormatearRemisionCarta ws
    If Not Intersect(Target, ws.Range("K3:K9,J24:P33")) Is Nothing Then AjustarFilasCarta False
Fin:
    Application.EnableEvents = True
End Sub

' Agentes que siempre son Americano con UL (Tipo K, Tipo D, CO2): se marcan con SI en TextosCarta fila 70
Private Sub AplicarAmericanoCarta(ByVal ws As Worksheet, ByVal Target As Range)
    Dim rng As Range, c As Range, r As Long, v As Variant
    Set rng = Intersect(Target, ws.Range("K24:K33,M24:M33"))
    If rng Is Nothing Then Exit Sub
    Application.Calculate
    For Each c In rng.Cells
        r = c.Row
        v = ws.Cells(r, 19).Value
        If VarType(v) = vbBoolean Then
            If v Then
                If CStr(ws.Cells(r, 13).Value) <> "Americano" Then ws.Cells(r, 13).Value = "Americano"
                If Trim(CStr(ws.Cells(r, 14).Value)) = "" Then ws.Cells(r, 14).Value = "Certificado con UL"
            End If
        End If
    Next c
End Sub

Private Sub MayusculasCarta(ByVal ws As Worksheet, ByVal Target As Range)
    Dim rng As Range, c As Range, v As String
    Set rng = Intersect(Target, ws.Range("K4:K5,K8:K9"))
    If rng Is Nothing Then Exit Sub
    For Each c In rng.Cells
        If Not c.HasFormula Then
            If VarType(c.Value) = vbString Then
                v = UCase(c.Value)
                If v <> c.Value Then c.Value = v
            End If
        End If
    Next c
End Sub

' ---------------------------------------------------------------------
'  Formatos de captura
' ---------------------------------------------------------------------
Private Sub FormatearFechaCarta(ByVal ws As Worksheet)
    Dim t As String, d As Long, m As Long, a As Long, i As Long, ch As String, solo As String
    Dim p() As String
    t = Trim(CStr(ws.Range("K3").Value))
    If t = "" Then Exit Sub
    For i = 1 To Len(t)
        ch = Mid(t, i, 1)
        If ch = "-" Or ch = "." Or ch = " " Then ch = "/"
        solo = solo & ch
    Next i
    If InStr(solo, "/") > 0 Then
        p = Split(solo, "/")
        If UBound(p) <> 2 Then Exit Sub
        If Not (IsNumeric(p(0)) And IsNumeric(p(1)) And IsNumeric(p(2))) Then Exit Sub
        d = CLng(p(0)): m = CLng(p(1)): a = CLng(p(2))
    Else
        For i = 1 To Len(solo)
            If Mid(solo, i, 1) < "0" Or Mid(solo, i, 1) > "9" Then Exit Sub
        Next i
        If Len(solo) = 6 Or Len(solo) = 8 Then
            d = CLng(Left(solo, 2)): m = CLng(Mid(solo, 3, 2)): a = CLng(Mid(solo, 5))
        Else
            Exit Sub
        End If
    End If
    If a < 100 Then a = a + 2000
    If a < 1900 Or a > 2200 Or m < 1 Or m > 12 Or d < 1 Then Exit Sub
    If d > Day(DateSerial(a, m + 1, 0)) Then Exit Sub
    ws.Range("K3").NumberFormat = "@"
    ws.Range("K3").Value = Format(d, "00") & "/" & Format(m, "00") & "/" & Format(a, "0000")
End Sub

Private Sub FormatearRemisionCarta(ByVal ws As Worksheet)
    Dim t As String, i As Long, ch As String, p() As String, r As String, tok As String, j As Long
    If ws.Range("K7").HasFormula Then Exit Sub
    t = Trim(CStr(ws.Range("K7").Value))
    If t = "" Then Exit Sub
    For i = 1 To Len(t)
        ch = Mid(t, i, 1)
        If Not (ch Like "[0-9]" Or ch = " " Or ch = "," Or ch = ";") Then Exit Sub
    Next i
    t = Replace(Replace(t, ",", " "), ";", " ")
    Do While InStr(t, "  ") > 0
        t = Replace(t, "  ", " ")
    Loop
    p = Split(Trim(t), " ")
    For i = LBound(p) To UBound(p)
        tok = p(i)
        If Len(tok) > 4 And Len(tok) Mod 4 = 0 Then
            For j = 1 To Len(tok) Step 4
                If r <> "" Then r = r & ", "
                r = r & Mid(tok, j, 4)
            Next j
        Else
            If r <> "" Then r = r & ", "
            r = r & tok
        End If
    Next i
    ws.Range("K7").NumberFormat = "@"
    If r <> CStr(ws.Range("K7").Value) Then ws.Range("K7").Value = r
End Sub

' ---------------------------------------------------------------------
'  Filas y alturas de la carta
' ---------------------------------------------------------------------
' Muestra los renglones de producto usados (y uno libre para seguir capturando; al imprimir, solo los usados)
Public Sub AjustarFilasCarta(ByVal paraImprimir As Boolean)
    Dim ws As Worksheet, r As Long, ultima As Long, hasta As Long, ev As Boolean
    Set ws = Worksheets(HL)
    ev = Application.ScreenUpdating
    Application.ScreenUpdating = False
    Application.Calculate
    ultima = FILA_PROD_INI - 1
    For r = FILA_PROD_INI To FILA_PROD_FIN
        If Len(CStr(ws.Cells(r, 1).Value)) > 0 Then ultima = r
    Next r
    If paraImprimir Then hasta = ultima Else hasta = ultima + 1
    If hasta < FILA_PROD_INI Then hasta = FILA_PROD_INI
    If hasta > FILA_PROD_FIN Then hasta = FILA_PROD_FIN
    For r = FILA_PROD_INI To FILA_PROD_FIN
        ws.Rows(r).Hidden = (r > hasta)
    Next r
    For r = FILA_EXTRA_INI To FILA_EXTRA_FIN
        ws.Rows(r).Hidden = (Len(CStr(ws.Cells(r, 1).Value)) = 0)
    Next r
    AjustarAlturasCarta
    Application.ScreenUpdating = ev
End Sub

Private Function LineasCarta(ByVal txt As String, ByVal ancho As Long) As Long
    Dim partes() As String, i As Long, n As Long
    If ancho < 1 Then ancho = 1
    partes = Split(txt, vbLf)
    For i = LBound(partes) To UBound(partes)
        n = n + (Len(partes(i)) + ancho - 1) \ ancho
        If Len(partes(i)) = 0 Then n = n + 1
    Next i
    If n < 1 Then n = 1
    LineasCarta = n
End Function

Private Function MaxL(ByVal a As Long, ByVal b As Long) As Long
    If a > b Then MaxL = a Else MaxL = b
End Function

Private Function LinC(ByVal ws As Worksheet, ByVal celda As Variant, ByVal ptsPorCar As Double) As Long
    Dim c As Range
    Set c = ws.Range(celda)
    LinC = LineasCarta(CStr(c.Text), CLng(c.MergeArea.Width / ptsPorCar))
End Function

' Ajusta el alto de cada fila segun su texto (usa el ancho real de la casilla)
Public Sub AjustarAlturasCarta()
    Dim ws As Worksheet, r As Long, n As Long, ev As Boolean
    Const PM As Double = 9.5     ' puntos por caracter (mayusculas, negrita)
    Const PP As Double = 7.6     ' puntos por caracter (parrafos)
    Set ws = Worksheets(HL)
    ev = Application.ScreenUpdating
    Application.ScreenUpdating = False
    Application.Calculate
    For r = 8 To 10
        n = MaxL(LinC(ws, "A" & r, PM), LinC(ws, "B" & r, PM))
        If r < 10 Then n = MaxL(n, MaxL(LinC(ws, "D" & r, PM), LinC(ws, "E" & r, PM)))
        ws.Rows(r).RowHeight = MaxD(36, 15.5 * n + 20)
    Next r
    For r = 13 To 34
        Select Case r
        Case 22, 23
            ' espacio y barra PRODUCTO(S)
        Case Else
            If Not ws.Rows(r).Hidden Then
                n = LinC(ws, "A" & r, PP)
                If r >= FILA_PROD_INI And r <= FILA_PROD_FIN Then n = MaxL(n, LinC(ws, "P" & r, 7.5))
                If r >= FILA_PROD_INI And r <= FILA_PROD_FIN Then
                    ws.Rows(r).RowHeight = MaxD(48, 14.5 * n + 14)
                Else
                    ws.Rows(r).RowHeight = MaxD(34, 14.5 * n + 14)
                End If
            End If
        End Select
    Next r
    Application.ScreenUpdating = ev
End Sub

Private Function MaxD(ByVal a As Double, ByVal b As Double) As Double
    If a > b Then MaxD = a Else MaxD = b
End Function

' ---------------------------------------------------------------------
'  Guardar PDF y limpiar
' ---------------------------------------------------------------------
Private Function CarpetaCartas() As String
    Dim wsL As Worksheet, ruta As String, fd As Object
    Set wsL = ThisWorkbook.Sheets("Listas")
    wsL.Range("Q1").Value = "Carpeta de constancias"
    ruta = Trim(CStr(wsL.Range("Q2").Value))
    On Error Resume Next
    If ruta <> "" Then
        If dir(ruta, vbDirectory) = "" Then ruta = ""
    End If
    On Error GoTo 0
    If ruta = "" Then
        Set fd = Application.FileDialog(4)
        fd.Title = "Elige la carpeta donde se guardaran los PDF"
        If fd.Show = -1 Then ruta = fd.SelectedItems(1)
        If ruta <> "" Then wsL.Range("Q2").Value = ruta
    End If
    If Right(ruta, 1) = "\" Then ruta = Left(ruta, Len(ruta) - 1)
    CarpetaCartas = ruta
End Function

' Macro para cambiar la carpeta donde se guardan los PDF (Alt+F8 > CambiarCarpetaCarta)
Public Sub CambiarCarpetaCarta()
    Dim wsL As Worksheet, ruta As String, fd As Object
    Set wsL = ThisWorkbook.Sheets("Listas")
    wsL.Range("Q1").Value = "Carpeta de constancias"
    ruta = Trim(CStr(wsL.Range("Q2").Value))
    Set fd = Application.FileDialog(4)
    fd.Title = "Elige la carpeta donde se guardaran los PDF"
    On Error Resume Next
    If ruta <> "" Then If dir(ruta, vbDirectory) <> "" Then fd.InitialFileName = ruta & "\"
    On Error GoTo 0
    If fd.Show <> -1 Then Exit Sub
    ruta = fd.SelectedItems(1)
    If Right(ruta, 1) = "\" Then ruta = Left(ruta, Len(ruta) - 1)
    wsL.Range("Q2").Value = ruta
    MsgBox "Los PDF se guardaran en:" & vbCrLf & ruta, vbInformation, "Certificado de calidad"
End Sub

Private Function NombreSeguroCarta(ByVal t As String) As String
    Dim c As Variant
    For Each c In Array("\", "/", ":", "*", "?", """", "<", ">", "|")
        t = Replace(t, c, "")
    Next c
    NombreSeguroCarta = Trim(t)
End Function

Public Sub GuardarPDFCarta()
    Dim wsL As Worksheet, cliente As String, rm As String, nombre As String
    Dim base As String, carpeta As String, ruta As String, n As Long
    Set wsL = Worksheets(HL)
    If MsgBox(ChrW(191) & "Guardar el certificado de calidad como PDF?", vbOKCancel + vbQuestion, "Certificado de calidad") = vbCancel Then Exit Sub
    cliente = Trim(CStr(wsL.Range("K4").Value))
    If cliente = "" Then
        If MsgBox("No has escrito el nombre del cliente. " & ChrW(191) & "Continuar de todos modos?", vbYesNo + vbQuestion) = vbNo Then Exit Sub
    End If
    On Error GoTo Fallo
    Application.Calculate
    AjustarAlturasCarta
    AjustarFilasCarta True

    base = CarpetaCartas()
    If base = "" Then GoTo Restaurar
    cliente = NombreSeguroCarta(cliente)
    If cliente = "" Then cliente = "SIN CLIENTE"
    If Len(cliente) > 60 Then cliente = Trim(Left(cliente, 60))
    carpeta = base & "\" & cliente
    If dir(carpeta, vbDirectory) = "" Then MkDir carpeta
    rm = NombreSeguroCarta(Replace(CStr(wsL.Range("K7").Value), ",", ""))
    nombre = "CERTIFICADO " & cliente
    If rm <> "" Then nombre = nombre & " REM " & rm
    nombre = nombre & " " & Format(Date, "yyyy-mm-dd")
    ruta = carpeta & "\" & nombre & ".pdf"
    n = 1
    Do While dir(ruta) <> ""
        n = n + 1
        ruta = carpeta & "\" & nombre & " (" & n & ").pdf"
    Loop

    wsL.ExportAsFixedFormat Type:=xlTypePDF, Filename:=ruta, Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, IgnorePrintAreas:=False, OpenAfterPublish:=False
    MsgBox "Certificado guardado en:" & vbCrLf & ruta, vbInformation
    LimpiarCarta
    On Error Resume Next
    ThisWorkbook.Save
    Exit Sub
Restaurar:
    AjustarFilasCarta False
    Exit Sub
Fallo:
    On Error Resume Next
    AjustarFilasCarta False
    MsgBox "No se pudo guardar el PDF:" & vbCrLf & Err.Description & vbCrLf & vbCrLf & _
           "La carta sigue en pantalla.", vbExclamation
End Sub

Private Sub LimpiaCeldaCarta(ByVal ws As Worksheet, ByVal dir As String, ByRef fallos As String, Optional ByVal valor As Variant)
    Dim c As Range
    On Error Resume Next
    Err.Clear
    Set c = ws.Range(dir).MergeArea
    If IsMissing(valor) Then
        c.ClearContents
    Else
        c.Cells(1, 1).Value = valor
    End If
    If Err.Number <> 0 Then fallos = fallos & dir & " "
    Err.Clear
End Sub

Public Sub LimpiarCarta()
    Dim wsL As Worksheet, ev As Boolean, r As Long, c As Long, fallos As String
    Set wsL = Worksheets(HL)
    ev = Application.EnableEvents
    Application.EnableEvents = False
    LimpiaCeldaCarta wsL, "K3", fallos
    LimpiaCeldaCarta wsL, "K4", fallos
    LimpiaCeldaCarta wsL, "K5", fallos
    LimpiaCeldaCarta wsL, "K6", fallos, 12
    LimpiaCeldaCarta wsL, "K7", fallos
    LimpiaCeldaCarta wsL, "K8", fallos
    LimpiaCeldaCarta wsL, "K9", fallos
    On Error Resume Next
    ThisWorkbook.Sheets("Listas").Range("Q8").ClearContents
    On Error GoTo 0
    For r = FILA_PROD_INI To FILA_PROD_FIN
        For c = 10 To 16
            wsL.Cells(r, c).ClearContents
        Next c
    Next r
    On Error Resume Next
    Application.Calculate
    AjustarFilasCarta False
    wsL.Activate
    wsL.Range("K3").Select
    On Error GoTo 0
    Application.EnableEvents = ev
    If fallos <> "" Then MsgBox "No se pudieron limpiar estas casillas: " & fallos, vbExclamation, "Certificado de calidad"
End Sub

' ---------------------------------------------------------------------
'  Botones y listas
' ---------------------------------------------------------------------
Public Sub CrearBotonesCarta()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets(HL)
    CrearUnBotonCarta ws, "btnPdfCarta", "Guardar PDF y limpiar", "GuardarPDFCarta", ws.Range("N2"), 0
    On Error Resume Next
    ws.Buttons("btnFotoCarta").Delete
    ws.Buttons("btnActClientes").Delete
    ws.Buttons("btnCarpetaCarta").Delete
    On Error GoTo 0
End Sub

Private Sub CrearUnBotonCarta(ByVal ws As Worksheet, ByVal nombre As String, ByVal texto As String, _
                              ByVal macro As String, ByVal donde As Range, ByVal dy As Double)
    Dim b As Object
    On Error Resume Next
    Set b = ws.Buttons(nombre)
    On Error GoTo 0
    If Not b Is Nothing Then
        b.Left = donde.Left
        b.Top = donde.Top + dy
        b.Caption = texto
        b.OnAction = macro
        Exit Sub
    End If
    Set b = ws.Buttons.Add(donde.Left, donde.Top + dy, 160, 40)
    b.Name = nombre
    b.Caption = texto
    b.OnAction = macro
End Sub

' ---------------------------------------------------------------------
'  Nombre de pila con varias razones sociales: pregunta cual usar (la eleccion queda en Listas!Q8 y la carta la toma de ahi)
' ---------------------------------------------------------------------
Private Sub ElegirRazonSocial(ByVal ws As Worksheet)
    Dim wsL As Worksheet, v As String, r As Long, n As Long
    Dim fil(1 To 30) As Long, msg As String, resp As String, k As Long, ok As Boolean
    Set wsL = ThisWorkbook.Sheets("Listas")
    wsL.Range("Q8").ClearContents
    v = Trim(CStr(ws.Range("K4").Value))
    If v = "" Then Exit Sub
    For r = 2 To 621
        If StrComp(Trim(CStr(wsL.Cells(r, 4).Value)), v, vbTextCompare) = 0 Then
            If n < 30 Then
                n = n + 1
                fil(n) = r
            End If
        End If
    Next r
    If n < 2 Then Exit Sub
    msg = "El nombre de pila " & v & " tiene " & n & " razones sociales:" & vbLf & vbLf
    For k = 1 To n
        msg = msg & k & " = " & wsL.Cells(fil(k), 1).Value & "   (RFC " & wsL.Cells(fil(k), 2).Value & ")" & vbLf
    Next k
    msg = msg & vbLf & "Escribe el numero de la razon social que usaras en la carta:"
    Do
        resp = Trim(InputBox(msg, "Elige la razon social", "1"))
        If resp = "" Then Exit Do
        If IsNumeric(resp) Then
            k = CLng(resp)
            If k >= 1 And k <= n Then
                ok = True
                Exit Do
            End If
        End If
    Loop
    If Not ok Then k = 1
    wsL.Range("Q8").Value = wsL.Cells(fil(k), 1).Value
End Sub
