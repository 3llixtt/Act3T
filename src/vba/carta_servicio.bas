Option Explicit
' VERSION 34 (quita tambien el boton Insertar foto que dejaron las versiones viejas; nombre comercial en fila 9: la altura considera D9/E9; Periodo de garantia K4: 20262027 / 2026-2027 / 2026-27 -> 2026 - 2027; No. de pedido K5: 774377447748 -> 7743, 7744, 7748 (cada 4 digitos, con coma y espacio); si lo escrito es igual a una razon social se elige directo; los parrafos de TextosCarta se reflejan en la carta al escribirlos; hasta 35 parrafos de cierre (TextosCarta B4:B38), los vacios se ocultan; aviso si BAJA + GARANTIA pasan del total; aviso Warning! al poner recarga en Halon/Halotron; fecha K2: 111226 -> 11/12/2026; parrafos en mayusculas ajustan altura; listas hasta fila 200; Halon/Halotron permiten baja y garantia; hasta 20 agentes con 30 capacidades c/u; buscador por nombre comercial en K9; vista fija A:H; todo en mayusculas; panel: REC, MTTO, capacidad, agente, baja, garantia; baja/garantia salen del total)

' =====================================================================
'  CARTA DE SERVICIO - RECARGA / MANTENIMIENTO DE EQUIPOS
'  Hoja "Carta": la informacion se captura en el panel de la derecha (columnas J a W)
'         y la carta (columnas A a H, la que se imprime) se arma sola.
'  Hojas: "Carta", "Listas" (clientes y
'         direcciones) y "TextosCarta" (oculta, textos y listas).
' =====================================================================

Private Const HL As String = "Carta"
Private Const FILA_HDR As Long = 18           ' encabezado de la tabla
Private Const FILA_TAB As Long = 19           ' primera fila de equipos
Private Const MAX_EQ As Long = 150
Private Const FILA_PARR_INI As Long = 16      ' primer renglon de la descripcion
Private Const FILA_PARR_FIN As Long = 16      ' ultimo renglon de la descripcion (arriba de la tabla)
Private Const FILA_CIERRE_INI As Long = 169   ' parrafos de cierre (debajo de la tabla)
Private Const FILA_CIERRE_FIN As Long = 203

' ---------------------------------------------------------------
' BUSCADOR DE CLIENTE POR NOMBRE COMERCIAL (celda K9)
' Escribe o elige el nombre comercial (ej. "coca"): se pone la razon social en K8.
' Si hay varios parecidos se muestra una lista para elegir por numero.
' Usa Listas!A (razon social) y Listas!D (nombre de pila / comercial).
' ---------------------------------------------------------------
Private Function NormBuscaCarta(ByVal s As String) As String
    Dim a As String, b As String, i As Long
    s = UCase(Trim(s))
    a = ChrW(193) & ChrW(201) & ChrW(205) & ChrW(211) & ChrW(218) & ChrW(220) & ChrW(209)
    b = "AEIOUUN"
    For i = 1 To Len(a)
        s = Replace(s, Mid(a, i, 1), Mid(b, i, 1))
    Next i
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    NormBuscaCarta = s
End Function

Private Sub BuscarClienteCarta(ByVal ws As Worksheet)
    Dim wsL As Worksheet, txt As String, ult As Long, r As Long
    Dim hits(1 To 40) As Long, n As Long, msg As String, resp As String, k As Long, extra As Boolean
    Dim nm As String, rz As String

    On Error GoTo Fin
    txt = NormBuscaCarta(CStr(ws.Range("K9").Value))
    If txt = "" Then GoTo Fin
    Set wsL = ThisWorkbook.Sheets("Listas")
    ult = wsL.Cells(wsL.Rows.Count, 1).End(xlUp).Row
    For r = 2 To ult
        rz = CStr(wsL.Cells(r, 1).Value)
        nm = CStr(wsL.Cells(r, 4).Value)
        If rz <> "" Then
            If InStr(NormBuscaCarta(rz) & "|" & NormBuscaCarta(nm), txt) > 0 Then
                If n < 40 Then
                    n = n + 1
                    hits(n) = r
                Else
                    extra = True
                End If
            End If
        End If
    Next r

    If n = 0 Then
        MsgBox "No encontre ningun cliente con " & Chr(34) & CStr(ws.Range("K9").Value) & Chr(34) & ".", vbInformation, "Buscar cliente"
        GoTo Fin
    End If

    ' Si lo escrito es igual a una razon social, se elige esa directamente (sin preguntar)
    For r = 1 To n
        If NormBuscaCarta(CStr(wsL.Cells(hits(r), 1).Value)) = txt Then
            hits(1) = hits(r)
            n = 1
            Exit For
        End If
    Next r

    k = 1
    If n > 1 Then
        For r = 1 To n
            nm = CStr(wsL.Cells(hits(r), 4).Value)
            If nm = "" Then nm = "(sin nombre comercial)"
            msg = msg & r & ")  " & nm & "  >>  " & wsL.Cells(hits(r), 1).Value & vbLf
        Next r
        If extra Then msg = msg & vbLf & "Hay mas coincidencias: escribe mas letras para acotar."
        resp = InputBox("Hay " & n & " clientes parecidos. Escribe el numero del que quieres:" & vbLf & vbLf & msg, "Buscar cliente", "1")
        If Trim(resp) = "" Then GoTo Fin
        k = CLng(Val(resp))
        If k < 1 Or k > n Then
            MsgBox "Numero no valido.", vbExclamation, "Buscar cliente"
            GoTo Fin
        End If
    End If

    ws.Range("K8").Value = CStr(wsL.Cells(hits(k), 1).Value)     ' dispara el ajuste de la carta
Fin:
    On Error Resume Next
    Application.EnableEvents = False
    ws.Range("K9").MergeArea.ClearContents      ' K9:M9 esta combinada
    Application.EnableEvents = True
End Sub

' No. de pedido (K5): numeros de 4 digitos separados por coma y espacio
'  774377447748 / 7743 7744 7748 / 7743,7744,7748  ->  7743, 7744, 7748
Private Sub FormatearPedidoCarta(ByVal ws As Worksheet)
    Dim t As String, i As Long, ch As String, p() As String, r As String, tok As String, j As Long
    If ws.Range("K5").HasFormula Then Exit Sub
    t = Trim(CStr(ws.Range("K5").Value))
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
    If r <> CStr(ws.Range("K5").Value) Then ws.Range("K5").Value = r
End Sub

' Periodo escrito junto o con otro separador -> "2026 - 2027"
'   20262027, 2026-2027, 2026/2027, 2026 2027, 2026-27, 202627
Private Sub FormatearPeriodoCarta(ByVal ws As Worksheet)
    Dim t As String, i As Long, ch As String, solo As String, a As String, b As String
    Dim p() As String, n As Long, ult As String
    t = Trim(CStr(ws.Range("K4").Value))
    If t = "" Then Exit Sub
    ' separar en grupos de digitos
    For i = 1 To Len(t)
        ch = Mid(t, i, 1)
        If ch >= "0" And ch <= "9" Then
            ult = ult & ch
        Else
            If ult <> "" Then solo = solo & ult & "|": ult = ""
        End If
    Next i
    If ult <> "" Then solo = solo & ult & "|"
    If solo = "" Then Exit Sub
    p = Split(Left(solo, Len(solo) - 1), "|")
    n = UBound(p) + 1
    If n = 1 Then
        If Len(p(0)) = 8 Then
            a = Left(p(0), 4): b = Mid(p(0), 5, 4)
        ElseIf Len(p(0)) = 6 Then
            a = Left(p(0), 4): b = Left(p(0), 2) & Mid(p(0), 5, 2)
        Else
            Exit Sub
        End If
    ElseIf n = 2 Then
        If Len(p(0)) <> 4 Then Exit Sub
        a = p(0)
        If Len(p(1)) = 4 Then
            b = p(1)
        ElseIf Len(p(1)) = 2 Then
            b = Left(a, 2) & p(1)
        Else
            Exit Sub
        End If
    Else
        Exit Sub
    End If
    ws.Range("K4").NumberFormat = "@"
    ws.Range("K4").Value = a & " - " & b
End Sub

' Fecha escrita corta (111226, 11122026, 11-12-26, 11.12.2026) -> dd/mm/aaaa (se guarda como texto)
Private Sub FormatearFechaCarta(ByVal ws As Worksheet)
    Dim t As String, d As Long, m As Long, a As Long, i As Long, ch As String, solo As String
    Dim p() As String, ok As Boolean
    t = Trim(CStr(ws.Range("K2").Value))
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
    ws.Range("K2").NumberFormat = "@"
    ws.Range("K2").Value = Format(d, "00") & "/" & Format(m, "00") & "/" & Format(a, "0000")
End Sub

' BAJA + GARANTIA no pueden pasar del total (REC + MTTO) de la fila
Private Sub ValidarBajaGarantiaCarta(ByVal ws As Worksheet, ByVal Target As Range)
    Dim rng As Range, c As Range, r As Long, tot As Double, bg As Double, msg As String
    Set rng = Intersect(Target, ws.Range("O3:T18"))
    If rng Is Nothing Then Exit Sub
    For r = 3 To 18
        If Not Intersect(ws.Range(ws.Cells(r, 15), ws.Cells(r, 20)), rng) Is Nothing Then
            tot = NumCarta(ws.Cells(r, 15).Value) + NumCarta(ws.Cells(r, 16).Value)
            bg = NumCarta(ws.Cells(r, 19).Value) + NumCarta(ws.Cells(r, 20).Value)
            If bg > tot Then
                Set c = Intersect(ws.Range(ws.Cells(r, 19), ws.Cells(r, 20)), rng)
                If c Is Nothing Then
                    ws.Range(ws.Cells(r, 19), ws.Cells(r, 20)).ClearContents
                Else
                    c.ClearContents
                End If
                msg = "No se puede hacer eso: BAJA + GARANTIA (" & bg & ") no puede ser mayor que el total de equipos (" & tot & ")." & vbCrLf & vbCrLf & _
                      "Si quieres 1 de baja y 1 de garantia, tienes que agregar minimo 2 en CANTIDAD EXT REC o CANTIDAD EXT MTTO."
                MsgBox msg, vbExclamation, "Warning!"
            End If
        End If
    Next r
End Sub

Public Sub ProcesarCambioCarta(ByVal Sh As Object, ByVal Target As Range)
    Dim ws As Worksheet
    ' Si cambia un texto de la hoja TextosCarta (intro o parrafos), se actualiza la carta al momento
    If Sh.Name = "TextosCarta" Then
        If Not Intersect(Target, Sh.Range("B3:B38")) Is Nothing Then
            On Error Resume Next
            AjustarAlturasCarta
            On Error GoTo 0
        End If
        Exit Sub
    End If
    If Sh.Name <> HL Then Exit Sub
    Set ws = Sh
    If Not Intersect(Target, ws.Range("K9")) Is Nothing Then
        BuscarClienteCarta ws
        Exit Sub
    End If
    On Error GoTo Fin
    Application.EnableEvents = False
    If Not Intersect(Target, ws.Range("K2")) Is Nothing Then FormatearFechaCarta ws
    If Not Intersect(Target, ws.Range("K5")) Is Nothing Then FormatearPedidoCarta ws
    If Not Intersect(Target, ws.Range("K4")) Is Nothing Then FormatearPeriodoCarta ws
    MayusculasCarta ws, Target
    SucursalesCarta ws, Target
    ValidarBajaGarantiaCarta ws, Target
    ReglasAgentesCarta ws, Target
    If Not Intersect(Target, ws.Range("K2:K8,O3:W18")) Is Nothing Then
        AjustarFilasCarta False
        AjustarAlturasCarta
    End If
Fin:
    Application.EnableEvents = True
End Sub

' Lista de capacidades de la fila r segun el agente de esa fila
Public Sub ConfigurarCapacidadFila(ByVal ws As Worksheet, ByVal r As Long)
    Dim wsT As Worksheet, n As Variant, nombre As String
    On Error Resume Next
    Set wsT = ThisWorkbook.Sheets("TextosCarta")
    n = Application.Match(UCase(Trim(CStr(ws.Cells(r, 18).Value))), wsT.Range("I1:AB1"), 0)
    If IsError(n) Then
        nombre = "ListaCapacidadesCarta"
    Else
        nombre = "Capac_" & CStr(n)
    End If
    With ws.Cells(r, 17).Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="=" & nombre
        .IgnoreBlank = True
        .InCellDropdown = True
        .ShowInput = False
        .ShowError = True
        .ErrorTitle = "Capacidad"
        .ErrorMessage = "Elige una capacidad de la lista de este agente. Si falta alguna, agregala en la hoja oculta TextosCarta."
    End With
    On Error GoTo 0
End Sub

Public Sub ConfigurarCapacidadesCarta()
    Dim r As Long
    ' REC y MTTO (O:P) solo aceptan numeros enteros
    On Error Resume Next
    With Worksheets(HL).Range("O3:P18").Validation
        .Delete
        .Add Type:=xlValidateWholeNumber, AlertStyle:=xlValidAlertStop, Operator:=xlGreaterEqual, Formula1:="0"
        .IgnoreBlank = True
        .ShowError = True
        .ErrorTitle = "Cantidad"
        .ErrorMessage = "Escribe un numero entero (0 o mas)."
    End With
    On Error GoTo 0
    ' la columna AGENTE (R) siempre usa la lista de agentes
    On Error Resume Next
    With Worksheets(HL).Range("R3:R18").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="=ListaAgentesCarta"
        .IgnoreBlank = True
        .InCellDropdown = True
        .ShowInput = False
        .ShowError = True
        .ErrorTitle = "Agente"
        .ErrorMessage = "Elige un agente de la lista."
    End With
    On Error GoTo 0
    For r = 3 To 18
        ConfigurarCapacidadFila Worksheets(HL), r
    Next r
End Sub

Private Function EsHalonCarta(ByVal agente As String) As Boolean
    agente = UCase(Trim(agente))
    EsHalonCarta = (Left(agente, 6) = "HALOTR" Or agente = "HALON")
End Function

Private Function NumCarta(ByVal v As Variant) As Double
    If IsNumeric(v) Then NumCarta = CDbl(v)
End Function

' Capacidades que corresponden a cada agente y regla de Halon / Halotron (siempre mantenimiento)
Private Sub ReglasAgentesCarta(ByVal ws As Worksheet, ByVal Target As Range)
    ' Columnas: O=REC, P=MTTO, Q=CAPACIDAD, R=AGENTE, S=BAJA, T=GARANTIA
    Dim rng As Range, r As Long, tot As Double
    Dim wsT As Worksheet, col As Variant, cap As String, n As Long
    Set rng = Intersect(Target, ws.Range("O3:T18"))
    If rng Is Nothing Then Exit Sub
    Set wsT = ThisWorkbook.Sheets("TextosCarta")
    For r = 3 To 18
        If Not Intersect(ws.Range(ws.Cells(r, 15), ws.Cells(r, 20)), rng) Is Nothing Then
            ' si cambio el agente y la capacidad (columna Q) ya no le corresponde, se borra
            If Not Intersect(ws.Cells(r, 18), rng) Is Nothing Then
                ConfigurarCapacidadFila ws, r
                cap = Trim(CStr(ws.Cells(r, 17).Value))
                If cap <> "" Then
                    col = Application.Match(UCase(Trim(CStr(ws.Cells(r, 18).Value))), wsT.Range("I1:AB1"), 0)
                    If IsError(col) Then
                        ws.Cells(r, 17).ClearContents
                    Else
                        n = Application.WorksheetFunction.CountIf(wsT.Range(wsT.Cells(2, 8 + col), wsT.Cells(200, 8 + col)), cap)
                        If n = 0 Then ws.Cells(r, 17).ClearContents
                    End If
                End If
            End If
            ' Halon y Halotron: todo el total va a MANTENIMIENTO (columna P); BAJA y GARANTIA se conservan
            If EsHalonCarta(CStr(ws.Cells(r, 18).Value)) Then
                If NumCarta(ws.Cells(r, 15).Value) > 0 Then
                    MsgBox "No hay recargas para " & Trim(CStr(ws.Cells(r, 18).Value)) & "." & vbCrLf & vbCrLf & _
                           "Este agente quimico solo lleva MANTENIMIENTO, asi que la cantidad se paso a la columna CANTIDAD EXT MTTO.", _
                           vbExclamation, "Warning!"
                End If
                tot = NumCarta(ws.Cells(r, 15).Value) + NumCarta(ws.Cells(r, 16).Value)
                ws.Cells(r, 15).ClearContents
                If tot > 0 Then ws.Cells(r, 16).Value = tot
            End If
        End If
    Next r
End Sub

' Clientes con varias sucursales: muestra / oculta la columna SUCURSAL del panel.
' La lista de clientes esta en la hoja oculta TextosCarta, columna T.
Public Sub MostrarSucursalCarta()
    Dim ws As Worksheet, multi As Boolean
    Set ws = Worksheets(HL)
    On Error Resume Next
    ws.Calculate
    multi = (CLng(ws.Range("X1").Value) = 1)
    ws.Columns("W").Hidden = Not multi
    On Error GoTo 0
End Sub

Private Sub SucursalesCarta(ByVal ws As Worksheet, ByVal Target As Range)
    If Intersect(Target, ws.Range("K8")) Is Nothing Then Exit Sub
    MostrarSucursalCarta
    ' si el cliente elegido no maneja sucursales, se borran las que hubiera capturadas
    If ws.Columns("W").Hidden Then ws.Range("W3:W18").ClearContents
End Sub

Private Sub MayusculasCarta(ByVal ws As Worksheet, ByVal Target As Range)
    Dim rng As Range, c As Range, v As String
    Set rng = Intersect(Target, ws.Range("K3:K5,K7,Q3:R18,W3:W18"))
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

' Muestra las filas usadas (y una libre para seguir capturando; al imprimir, solo las usadas)
Public Sub AjustarFilasCarta(ByVal paraImprimir As Boolean)
    Dim wsL As Worksheet, i As Long, total As Long
    Set wsL = Worksheets(HL)
    Application.Calculate
    total = 0
    On Error Resume Next
    total = CLng(wsL.Range("AA18").Value)   ' equipos + renglones de titulo de sucursal
    On Error GoTo 0
    If total < 1 Then total = 1
    If total > MAX_EQ Then
        total = MAX_EQ
        MsgBox "La carta solo tiene espacio para " & MAX_EQ & " renglones (equipos + titulos de sucursal). Reduce la captura.", vbExclamation, "Carta de servicio"
    End If
    For i = 1 To MAX_EQ
        wsL.Rows(FILA_TAB + i - 1).Hidden = (i > total)
    Next i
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

' Ajusta el alto de cada fila segun el texto de sus casillas (usa el ancho real de la casilla)
Public Sub AjustarAlturasCarta()
    Dim ws As Worksheet, r As Long, n As Long, ev As Boolean
    Const PM As Double = 9.5     ' puntos por caracter (mayusculas, negrita)
    Const PP As Double = 7.6     ' puntos por caracter (parrafos, en mayusculas)
    Set ws = Worksheets(HL)
    ev = Application.ScreenUpdating
    Application.ScreenUpdating = False
    Application.Calculate
    ws.Rows(8).RowHeight = 15.5 * MaxL(MaxL(LinC(ws, "A8", PM), LinC(ws, "B8", PM)), MaxL(LinC(ws, "D8", PM), LinC(ws, "E8", PM))) + 7.6
    For r = 9 To 14
        Select Case r
        Case 11
        Case 9
            n = MaxL(MaxL(LinC(ws, "A9", PM), LinC(ws, "B9", PM)), MaxL(LinC(ws, "D9", PM), LinC(ws, "E9", PM)))
            ws.Rows(r).RowHeight = 15.5 * n + 7.6
        Case 13
            n = MaxL(MaxL(LinC(ws, "A13", PM), LinC(ws, "B13", PM)), MaxL(LinC(ws, "E13", PM), LinC(ws, "F13", PM)))
            ws.Rows(r).RowHeight = 15.5 * n + 7.6
        Case Else
            n = MaxL(LinC(ws, "A" & r, PM), LinC(ws, "B" & r, PM))
            ws.Rows(r).RowHeight = 15.5 * n + 7.6
        End Select
    Next r
    For r = FILA_HDR To FILA_TAB + MAX_EQ - 1
        If Not ws.Rows(r).Hidden Then
            n = MaxL(MaxL(LinC(ws, "A" & r, PM), LinC(ws, "C" & r, PM)), MaxL(LinC(ws, "E" & r, PM), LinC(ws, "G" & r, PM)))
            If r = FILA_HDR Then
                ws.Rows(r).RowHeight = 15.5 * n + 16
            Else
                ws.Rows(r).RowHeight = 15.5 * n + 7.6
            End If
        End If
    Next r
    For r = FILA_PARR_INI To FILA_PARR_FIN
        ws.Rows(r).RowHeight = 14.5 * LinC(ws, "A" & r, PP) + 8
    Next r
    ' Parrafos de cierre (TextosCarta B4:B38): los vacios se ocultan; la linea inferior va en el ultimo visible
    Dim ult As Long
    For r = FILA_CIERRE_INI To FILA_CIERRE_FIN
        If Trim(CStr(ws.Cells(r, 1).Text)) = "" Then
            ws.Rows(r).Hidden = True
        Else
            ws.Rows(r).Hidden = False
            ws.Rows(r).RowHeight = 14.5 * LinC(ws, "A" & r, PP) + 8
            ult = r
        End If
    Next r
    On Error Resume Next
    For r = FILA_CIERRE_INI To FILA_CIERRE_FIN
        If Not ws.Rows(r).Hidden Then
            With ws.Range(ws.Cells(r, 1), ws.Cells(r, 8)).Borders(xlEdgeBottom)
                If r = ult Then
                    .LineStyle = xlContinuous
                    .Weight = xlThin
                    .Color = RGB(200, 205, 210)
                Else
                    .LineStyle = xlNone
                End If
            End With
        End If
    Next r
    On Error GoTo 0
    Application.ScreenUpdating = ev
End Sub

Private Function NombreSeguroCarta(ByVal t As String) As String
    Dim c As Variant
    For Each c In Array("\", "/", ":", "*", "?", """", "<", ">", "|")
        t = Replace(t, c, "")
    Next c
    NombreSeguroCarta = Trim(t)
End Function

Private Function CarpetaCartas() As String
    Dim wsL As Worksheet, ruta As String, fd As Object
    Set wsL = ThisWorkbook.Sheets("Listas")
    wsL.Range("Q1").Value = "Carpeta de cartas de servicio"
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

' Deja la carta (columnas A a H) siempre del mismo tamano: ancho = 1 pagina, vista en A1 y sin lineas de salto de pagina.
Public Sub FijarVistaCarta()
    Dim ws As Worksheet
    Set ws = Worksheets(HL)
    On Error Resume Next
    With ws.PageSetup
        .Orientation = xlPortrait
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
    End With
    If ActiveSheet.Name = ws.Name Then
        With ActiveWindow
            .DisplayPageBreaks = False
            .View = xlNormalView
            .Zoom = 85
            .ScrollRow = 1
            .ScrollColumn = 1
        End With
        ws.Range("K8").Select
    End If
    On Error GoTo 0
End Sub

Public Sub GuardarPDFCarta()
    Dim wsL As Worksheet, resp As VbMsgBoxResult
    Dim base As String, carpeta As String, cliente As String, nombre As String, ruta As String, n As Long
    Dim sinCliente As Boolean
    Set wsL = Worksheets(HL)

    resp = MsgBox(ChrW(191) & "Guardar la carta de servicio como PDF?", vbOKCancel + vbQuestion, "Carta de servicio")
    If resp = vbCancel Then Exit Sub
    cliente = Trim(CStr(wsL.Range("K8").Value))
    sinCliente = (cliente = "")
    If sinCliente Then
        If MsgBox("No has elegido cliente. " & ChrW(191) & "Continuar de todos modos?", vbYesNo + vbQuestion) = vbNo Then Exit Sub
    End If

    On Error GoTo Fallo
    Application.Calculate
    AjustarAlturasCarta
    AjustarFilasCarta True

    base = CarpetaCartas()
    If base = "" Then GoTo Restaurar
    FijarVistaCarta
    cliente = NombreSeguroCarta(cliente)
    If cliente = "" Then cliente = "SIN CLIENTE"
    If Len(cliente) > 60 Then cliente = Trim(Left(cliente, 60))
    carpeta = base & "\" & cliente
    If dir(carpeta, vbDirectory) = "" Then MkDir carpeta
    nombre = "CARTA SERVICIO " & cliente & " " & Format(Date, "yyyy-mm-dd")
    ruta = carpeta & "\" & nombre & ".pdf"
    n = 1
    Do While dir(ruta) <> ""
        n = n + 1
        ruta = carpeta & "\" & nombre & " (" & n & ").pdf"
    Loop

    wsL.ExportAsFixedFormat Type:=xlTypePDF, Filename:=ruta, Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, IgnorePrintAreas:=False, OpenAfterPublish:=False
    MsgBox "Carta guardada en:" & vbCrLf & ruta, vbInformation
    LimpiarCarta
    FijarVistaCarta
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
    Dim wsL As Worksheet, ev As Boolean, fallos As String, r As Long, c As Long
    Set wsL = Worksheets(HL)
    ev = Application.EnableEvents
    Application.EnableEvents = False
    LimpiaCeldaCarta wsL, "K2", fallos
    LimpiaCeldaCarta wsL, "K3", fallos, "NUEVO LAREDO"
    LimpiaCeldaCarta wsL, "K4", fallos
    LimpiaCeldaCarta wsL, "K5", fallos
    LimpiaCeldaCarta wsL, "K6", fallos
    LimpiaCeldaCarta wsL, "K7", fallos, "GABRIELA SERRANO"
    LimpiaCeldaCarta wsL, "K8", fallos
    LimpiaCeldaCarta wsL, "K9", fallos
    For r = 3 To 18
        For c = 15 To 20
            LimpiaCeldaCarta wsL, wsL.Cells(r, c).Address(False, False), fallos
        Next c
    Next r
    wsL.Range("W3:W18").ClearContents
    On Error Resume Next
    ConfigurarCapacidadesCarta
    Application.Calculate
    MostrarSucursalCarta
    AjustarFilasCarta False
    AjustarAlturasCarta
    wsL.Activate
    wsL.Range("K8").Select
    On Error GoTo 0
    Application.EnableEvents = ev
    If fallos <> "" Then MsgBox "No se pudieron limpiar estas casillas: " & fallos, vbExclamation, "Carta de servicio"
End Sub

' ---------------------------------------------------------------------
'  Botones (a la derecha de la carta, fuera del area de impresion)
' ---------------------------------------------------------------------
Public Sub CrearBotonesCarta()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets(HL)
    ConfigurarCapacidadesCarta
    MostrarSucursalCarta
    FijarVistaCarta
    CrearUnBotonCarta ws, "btnPdfCarta", "GUARDAR PDF Y LIMPIAR", "GuardarPDFCarta", ws.Range("J10"), 4
    ' los botones "Actualizar clientes" y "Cambiar carpeta PDF" se quitaron (sus macros siguen: Alt+F8)
    On Error Resume Next
    ws.Buttons("btnActClientes").Delete
    ws.Buttons("btnCarpetaCarta").Delete
    ws.Buttons("btnFotoCarta").Delete
    Dim sh As Object
    For Each sh In ws.Buttons
        If sh.Name <> "btnPdfCarta" Then sh.Delete
    Next sh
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

' Cambiar la carpeta donde se guardan los PDF (boton "CAMBIAR CARPETA PDF" o Alt+F8)
Public Sub CambiarCarpetaCarta()
    Dim r As String
    ThisWorkbook.Sheets("Listas").Range("Q2").ClearContents
    r = CarpetaCartas()
    If r <> "" Then MsgBox "Las cartas se guardaran en:" & vbCrLf & r, vbInformation, "Carta de servicio"
End Sub


