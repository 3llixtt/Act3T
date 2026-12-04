Option Explicit
' VERSION 50 (pocos equipos, hasta 6: encabezado, equipos, descripcion y firma en la hoja 1 (se achica la escala si hace falta) y las fotos en la hoja 2; mas de 6 equipos: DESCRIPCION + firma + fotos pasan juntas a la hoja siguiente; el limite se cambia en EQ_UMBRAL_HOJA; incluye todo lo de la V49: sin linea sobre la firma, tabla de baja presion sin litros, PDF sin hoja en blanco, escala al ancho, nombre comercial)

' =====================================================================
'  CARTA DE SERVICIO (PRUEBA HIDROSTATICA)
'  Pegar en: Alt+F11 > Insertar > Modulo (modulo nuevo).
'  Hojas: "Carta" (la carta a la izquierda A:H y el panel de captura J:L a la derecha; lo que se imprime es A:H), "Listas" (clientes y
'         direcciones) y "TextosCarta" (oculta, textos de cada tipo).
' =====================================================================

Private Const HL As String = "Carta"
Private Const MAX_EQ As Long = 50
Private Const EQ_UMBRAL_HOJA As Long = 6       ' hasta este numero de equipos: descripcion y firma en la hoja 1 (se achica si hace falta)
Private Const ZOOM_MINIMO As Long = 44         ' escala minima permitida para que todo quepa en la hoja 1
Private zTopeCarta As Long                      ' tope de escala (0 = sin tope)
Private Const MAX_BANDAS As Long = 12         ' 4 fotos por banda = 48 fotos


' ---------------------------------------------------------------------
'  Filas de la carta: se localizan por el texto de sus barras (columna A)
' ---------------------------------------------------------------------
Private cFilaPres As Long, cFilaEquipos As Long, cFilaDesc As Long, cFilaAnexo As Long

Private Function BuscaTituloCarta(ByVal clave As String, ByVal defecto As Long) As Long
    Dim ws As Worksheet, r As Long
    Set ws = Worksheets(HL)
    BuscaTituloCarta = defecto
    For r = 1 To 220
        If UCase(Trim(CStr(ws.Cells(r, 1).Value))) = clave Then
            BuscaTituloCarta = r
            Exit Function
        End If
    Next r
End Function

Public Sub ReiniciarFilasCarta()
    cFilaPres = 0: cFilaEquipos = 0: cFilaDesc = 0: cFilaAnexo = 0
End Sub

Private Function FILA_PRES_INI() As Long
    If cFilaPres = 0 Then cFilaPres = BuscaTituloCarta("PRESI" & ChrW(211) & "N EMPLEADA", 17)
    FILA_PRES_INI = cFilaPres
End Function
Private Function FILA_PRES_FIN() As Long
    FILA_PRES_FIN = FILA_PRES_INI() + 13
End Function
Private Function FILA_HDR() As Long
    If cFilaEquipos = 0 Then cFilaEquipos = BuscaTituloCarta("EQUIPOS PROBADOS", 31)
    FILA_HDR = cFilaEquipos + 1
End Function
Private Function FILA_TAB() As Long
    FILA_TAB = FILA_HDR() + 1
End Function
Private Function FILA_PARR_INI() As Long
    If cFilaDesc = 0 Then cFilaDesc = BuscaTituloCarta("DESCRIPCI" & ChrW(211) & "N", 83)
    FILA_PARR_INI = cFilaDesc + 4
End Function
Private Function FILA_PARR_FIN() As Long
    FILA_PARR_FIN = FILA_PARR_INI() + 32
End Function
Private Function FILA_ANEXO() As Long
    If cFilaAnexo = 0 Then cFilaAnexo = BuscaTituloCarta("EVIDENCIA FOTOGR" & ChrW(193) & "FICA", 126)
    FILA_ANEXO = cFilaAnexo
End Function
Private Function FILA_BANDA() As Long
    FILA_BANDA = FILA_ANEXO() + 2
End Function

Private Function IndiceTipo() As Long
    On Error Resume Next
    IndiceTipo = CLng(Worksheets("TextosCarta").Range("B1").Value)
    On Error GoTo 0
    If IndiceTipo < 1 Or IndiceTipo > 8 Then IndiceTipo = 1
End Function

' Comportamiento del tipo elegido (TextosCarta filas 51 y 52: SI / NO)
Private Function BanderaTipo(ByVal fila As Long) As Boolean
    On Error Resume Next
    BanderaTipo = (UCase(Trim(CStr(Worksheets("TextosCarta").Cells(fila, 1 + IndiceTipo()).Value))) = "SI")
    On Error GoTo 0
End Function

' Modo de la tabla PRESION EMPLEADA del tipo elegido (TextosCarta fila 51): SI, BAJA o NO
Private Function ModoTablaPresion() As String
    Dim t As String
    On Error Resume Next
    t = UCase(Trim(CStr(Worksheets("TextosCarta").Cells(51, 1 + IndiceTipo()).Value)))
    On Error GoTo 0
    If t = "SI" Or t = "BAJA" Then ModoTablaPresion = t Else ModoTablaPresion = "NO"
End Function

' ---------------------------------------------------------------------
'  Evento de cambios (lo llama ThisWorkbook)
' ---------------------------------------------------------------------
Public Sub ProcesarCambioCarta(ByVal Sh As Object, ByVal Target As Range)
    Dim ws As Worksheet
    If Sh.Name = "TextosCarta" Then
        If Not Intersect(Target, Sh.Range("B3:I53")) Is Nothing Then
            On Error Resume Next
            Application.EnableEvents = False
            RefrescarParrafosCarta
            Application.EnableEvents = True
            On Error GoTo 0
        End If
        Exit Sub
    End If
    If Sh.Name = "Listas" Then
        If Not Intersect(Target, Sh.Range("Q4:Q6")) Is Nothing Then
            On Error Resume Next
            Application.EnableEvents = False
            Worksheets(HL).Calculate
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
    If Not Intersect(Target, ws.Range("K4")) Is Nothing Then ElegirRazonSocial ws
    If Not Intersect(Target, ws.Range("K3")) Is Nothing Then FormatearFechaCarta ws
    If Not Intersect(Target, ws.Range("K7")) Is Nothing Then FormatearPeriodoCarta ws
    If Not Intersect(Target, ws.Range("K8")) Is Nothing Then FormatearPedidoCarta ws
    If Not Intersect(Target, ws.Range("K6")) Is Nothing Then ActualizarTipoCarta
    If Not Intersect(Target, ws.Range(ws.Cells(FILA_TAB, 10), ws.Cells(FILA_TAB + MAX_EQ - 1, 13))) Is Nothing Then
        AjustarFilasCarta False
        AjustarAlturasCarta
    End If
    If Not Intersect(Target, ws.Range("K3:L12")) Is Nothing Then AjustarAlturasCarta
    If Not Intersect(Target, ws.Range("K14:L16")) Is Nothing Then RefrescarParrafosCarta
Fin:
    Application.EnableEvents = True
End Sub

' ---------------------------------------------------------------------
'  Nombre de pila con varias razones sociales: pregunta cual usar.
'  La eleccion queda en Listas!Q8 y la carta (B8) la toma de ahi.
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

' No. de pedido (K8): numeros de 4 digitos separados por coma y espacio
'  774377447748 / 7743 7744 7748 / 7743,7744,7748  ->  7743, 7744, 7748
Private Sub FormatearPedidoCarta(ByVal ws As Worksheet)
    Dim t As String, i As Long, ch As String, p() As String, r As String, tok As String, j As Long
    If ws.Range("K8").HasFormula Then Exit Sub
    t = Trim(CStr(ws.Range("K8").Value))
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
    ws.Range("K8").NumberFormat = "@"
    If r <> CStr(ws.Range("K8").Value) Then ws.Range("K8").Value = r
End Sub

' ---------------------------------------------------------------------
'  Folio automatico: prefijo en Listas!Q4 ("PH-") y ultimo numero usado en Listas!Q6
'  El folio es automatico: la carta muestra Listas!Q4 + (Q6 + 1); al guardar el PDF Q6 sube 1.
' ---------------------------------------------------------------------
Private Function SiguienteFolio() As String
    Dim wsL As Worksheet, pref As String, n As Long
    Set wsL = ThisWorkbook.Sheets("Listas")
    wsL.Range("Q3").Value = "Prefijo del folio"
    wsL.Range("Q5").Value = "Ultimo folio usado (numero)"
    If Trim(CStr(wsL.Range("Q4").Value)) = "" Then wsL.Range("Q4").Value = "PH-"
    pref = CStr(wsL.Range("Q4").Value)
    n = 0
    If IsNumeric(wsL.Range("Q6").Value) Then n = CLng(Val(wsL.Range("Q6").Value))
    SiguienteFolio = pref & Format(n + 1, "0000")
End Function

Public Sub PonerFolioAuto()
    ' El folio ya no se escribe en el panel: la carta lo calcula sola (Listas!Q4 + Q6 + 1).
    Dim wsL As Worksheet
    Set wsL = ThisWorkbook.Sheets("Listas")
    wsL.Range("Q3").Value = "Prefijo del folio"
    wsL.Range("Q5").Value = "Ultimo folio usado (numero)"
    If Trim(CStr(wsL.Range("Q4").Value)) = "" Then wsL.Range("Q4").Value = "PH-"
    If Not IsNumeric(wsL.Range("Q6").Value) Then wsL.Range("Q6").Value = 0
End Sub

' Al guardar el PDF: el folio usado pasa a ser el "ultimo usado" (Q6 + 1) y la carta muestra el siguiente
Private Sub ConsumirFolio()
    Dim wsL As Worksheet, act As Long
    Set wsL = ThisWorkbook.Sheets("Listas")
    If IsNumeric(wsL.Range("Q6").Value) Then act = CLng(Val(wsL.Range("Q6").Value))
    wsL.Range("Q6").Value = act + 1
End Sub

' Periodo escrito junto o con otro separador -> "2026 - 2027"
'   20262027, 2026-2027, 2026/2027, 2026 2027, 2026-27, 202627
Private Sub FormatearPeriodoCarta(ByVal ws As Worksheet)
    Dim t As String, i As Long, ch As String, solo As String, a As String, b As String
    Dim p() As String, n As Long, ult As String
    t = Trim(CStr(ws.Range("K7").Value))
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
    ws.Range("K7").NumberFormat = "@"
    ws.Range("K7").Value = a & " - " & b
End Sub

' Fecha escrita corta (111226, 11122026, 11-12-26, 11.12.2026) -> dd/mm/aaaa (se guarda como texto)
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

Private Sub MayusculasCarta(ByVal ws As Worksheet, ByVal Target As Range)
    Dim rng As Range, c As Range, v As String
    Set rng = Intersect(Target, ws.Range("K4:K5,K7:K8,K10:K12,K14:K16,J33:K82"))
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

' Cambia el tipo de carta: presion por defecto, parrafos, tabla y alturas
Public Sub ActualizarTipoCarta()
    Dim idx As Long, wsL As Worksheet, wsT As Worksheet
    Dim r As Long, modoP As String
    idx = IndiceTipo()
    Set wsL = Worksheets(HL): Set wsT = Worksheets("TextosCarta")

    Application.Calculate
    ' Agente por equipo (columna M): solo en baja presion; en los demas tipos se vacia
    If Not BanderaTipo(53) Then
        wsL.Range(wsL.Cells(FILA_TAB, 13), wsL.Cells(FILA_TAB + MAX_EQ - 1, 13)).ClearContents
    End If
    Application.Calculate
    modoP = ModoTablaPresion()                    ' TextosCarta fila 51: SI / BAJA / NO
    For r = FILA_PRES_INI To FILA_PRES_FIN
        Select Case modoP
            Case "SI": wsL.Rows(r).Hidden = (r > FILA_PRES_INI + 8)   ' tabla de PSI: 7 renglones
            Case "BAJA": wsL.Rows(r).Hidden = (r > FILA_PRES_INI + 10)  ' tabla capacidad / presion: 9 renglones (1 a 70 KG)
            Case Else: wsL.Rows(r).Hidden = True
        End Select
    Next r
    ModoTablaCarta BanderaTipo(52)
    ModoPresionCarta True                       ' el renglon Presion empleada ya no se usa
    RefrescarParrafosCarta
    AjustarFilasCarta False
End Sub

' Muestra u oculta los parrafos (incluye los 3 extra del panel) y deja la linea de cierre en el ultimo visible
Public Sub RefrescarParrafosCarta()
    Dim wsL As Worksheet, r As Long, ult As Long, ev As Boolean
    Set wsL = Worksheets(HL)
    ev = Application.ScreenUpdating
    Application.ScreenUpdating = False
    Application.Calculate
    ult = FILA_PARR_INI
    For r = FILA_PARR_INI To FILA_PARR_FIN
        wsL.Rows(r).Hidden = (Len(CStr(wsL.Cells(r, 1).Value)) = 0)
        If Not wsL.Rows(r).Hidden Then ult = r
    Next r
    For r = FILA_PARR_INI + 7 To FILA_PARR_FIN
        With wsL.Range(wsL.Cells(r, 1), wsL.Cells(r, 8)).Borders(xlEdgeBottom)
            .LineStyle = xlNone                 ' ya no hay linea debajo del ultimo parrafo
        End With
    Next r
    AjustarAlturasCarta
    Application.ScreenUpdating = ev
End Sub

' Quita (o regresa) el renglon "Presion empleada:" de DATOS DE LA PRUEBA (E15:H15).
' Oculto: el Supervisor ocupa todo el ancho (B15:H15), como "Liquido de prueba".
Private Sub ModoPresionCarta(ByVal ocultar As Boolean)
    Dim ws As Worksheet, ancho As Long, da As Boolean
    Set ws = Worksheets(HL)
    ancho = ws.Range("B15").MergeArea.Columns.Count
    If ocultar And ancho = 7 Then Exit Sub
    If (Not ocultar) And ancho <> 7 Then Exit Sub
    da = Application.DisplayAlerts
    Application.DisplayAlerts = False
    On Error Resume Next
    ws.Range("B15:H15").UnMerge
    If ocultar Then
        ws.Range("E15:H15").ClearContents
        ws.Range("B16:H16").Copy
        ws.Range("B15:H15").PasteSpecial xlPasteFormats
    Else
        ws.Range("B14:H14").Copy
        ws.Range("B15:H15").PasteSpecial xlPasteFormats
        ws.Range("E15").Value = "Presi" & ChrW(243) & "n empleada:"
        ws.Range("F15").Formula = "=UPPER(IF(K11<>"""",K11,INDEX(TextosCarta!$B$11:$I$11,TextosCarta!$B$1))&"""")"
    End If
    Application.CutCopyMode = False
    On Error GoTo 0
    Application.DisplayAlerts = da
End Sub

' Tanque de respiracion: la tabla lleva 2 columnas (se unen A:D y E:H).
' Las casillas de la carta son formulas que leen el panel (J:L).
Private Sub ModoTablaCarta(ByVal scba As Boolean)
    Dim wsL As Worksheet, r As Long, dA As Boolean
    Set wsL = Worksheets(HL)
    dA = Application.DisplayAlerts
    Application.DisplayAlerts = False
    Application.ScreenUpdating = False
    On Error GoTo Fin
    For r = FILA_HDR To FILA_TAB + MAX_EQ - 1
        If scba Then
            If wsL.Cells(r, 1).MergeArea.Columns.Count < 4 Then
                wsL.Cells(r, 1).MergeArea.UnMerge
                wsL.Cells(r, 3).MergeArea.UnMerge
                wsL.Cells(r, 5).MergeArea.UnMerge
                wsL.Cells(r, 7).MergeArea.UnMerge
                If r > FILA_HDR Then
                    wsL.Cells(r, 3).ClearContents
                    wsL.Cells(r, 5).ClearContents
                    wsL.Cells(r, 7).ClearContents
                End If
                wsL.Range(wsL.Cells(r, 1), wsL.Cells(r, 4)).Merge
                wsL.Range(wsL.Cells(r, 5), wsL.Cells(r, 8)).Merge
                If r > FILA_HDR Then wsL.Cells(r, 5).Formula = "=UPPER($L" & r & "&"""")"
            End If
        Else
            If wsL.Cells(r, 1).MergeArea.Columns.Count > 2 Then
                wsL.Cells(r, 1).MergeArea.UnMerge
                wsL.Cells(r, 5).MergeArea.UnMerge
                wsL.Range(wsL.Cells(r, 1), wsL.Cells(r, 2)).Merge
                wsL.Range(wsL.Cells(r, 3), wsL.Cells(r, 4)).Merge
                wsL.Range(wsL.Cells(r, 5), wsL.Cells(r, 6)).Merge
                wsL.Range(wsL.Cells(r, 7), wsL.Cells(r, 8)).Merge
                If r = FILA_HDR Then
                    wsL.Cells(r, 3).Formula = "=INDEX(TextosCarta!$B$7:$I$7,TextosCarta!$B$1)&"""""
                    wsL.Cells(r, 5).Formula = "=IF(INDEX(TextosCarta!$B$52:$I$52,TextosCarta!$B$1)=""SI"",INDEX(TextosCarta!$B$9:$I$9,TextosCarta!$B$1),INDEX(TextosCarta!$B$8:$I$8,TextosCarta!$B$1))&"""""
                    wsL.Cells(r, 7).Formula = "=INDEX(TextosCarta!$B$9:$I$9,TextosCarta!$B$1)&"""""
                Else
                    wsL.Cells(r, 3).Formula = "=UPPER($K" & r & "&"""")"
                    wsL.Cells(r, 7).Formula = "=UPPER($L" & r & "&"""")"
                    wsL.Cells(r, 5).Formula = "=IF(AND(A" & r & "="""",C" & r & "="""",G" & r & "=""""),"""",$P" & r & ")"
                End If
            End If
        End If
    Next r
Fin:
    Application.ScreenUpdating = True
    Application.DisplayAlerts = dA
End Sub

' Muestra las filas usadas (y una libre para seguir capturando; al imprimir, solo las usadas)
Public Sub AjustarFilasCarta(ByVal paraImprimir As Boolean)
    Dim wsL As Worksheet, i As Long, r As Long, ultima As Long, vis As Long, scba As Boolean
    Set wsL = Worksheets(HL)
    scba = BanderaTipo(52)
    ultima = 0
    For i = 1 To MAX_EQ
        r = FILA_TAB + i - 1
        If Len(Trim(CStr(wsL.Cells(r, 10).Value))) + Len(Trim(CStr(wsL.Cells(r, 11).Value))) _
           + Len(Trim(CStr(wsL.Cells(r, 12).Value))) > 0 Then ultima = i
    Next i
    If ultima < 1 Then ultima = 1
    vis = ultima
    If Not paraImprimir Then vis = ultima + 1
    If Not paraImprimir And vis < 2 Then vis = 2
    If vis > MAX_EQ Then vis = MAX_EQ
    For i = 1 To MAX_EQ
        wsL.Rows(FILA_TAB + i - 1).Hidden = (i > vis)
    Next i
    AjustarAnexo
End Sub

' Lineas que ocupa un texto en una casilla de "ancho" caracteres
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

' Ajusta el alto de cada fila segun el texto de sus casillas
Private Function LinC(ByVal ws As Worksheet, ByVal celda As Variant, ByVal ptsPorCar As Double) As Long
    Dim c As Range
    Set c = ws.Range(celda)
    LinC = LineasCarta(CStr(c.Text), CLng(c.MergeArea.Width / ptsPorCar))
End Function

' Ajusta el alto de cada fila segun el texto de sus casillas (usa el ancho real de la casilla)
Public Sub AjustarAlturasCarta()
    Dim ws As Worksheet, r As Long, n As Long, ev As Boolean
    Const PM As Double = 9.5     ' puntos por caracter (mayusculas, negrita)
    Const PP As Double = 7.6     ' puntos por caracter (parrafos)
    Set ws = Worksheets(HL)
    ev = Application.ScreenUpdating
    Application.ScreenUpdating = False
    Application.Calculate
    ws.Rows(8).RowHeight = 15.5 * MaxL(MaxL(LinC(ws, "A8", PM), LinC(ws, "B8", PM)), MaxL(LinC(ws, "D8", PM), LinC(ws, "E8", PM))) + 7.6
    For r = 9 To 16
        Select Case r
        Case 11
        Case 9
            n = MaxL(MaxL(LinC(ws, "A9", PM), LinC(ws, "B9", PM)), MaxL(LinC(ws, "D9", PM), LinC(ws, "E9", PM)))
            ws.Rows(9).RowHeight = 15.5 * n + 7.6
        Case 14, 15
            n = MaxL(MaxL(LinC(ws, "A" & r, PM), LinC(ws, "B" & r, PM)), MaxL(LinC(ws, "E" & r, PM), LinC(ws, "F" & r, PM)))
            n = MaxL(n, LinC(ws, "K" & r, 7.5))
            ws.Rows(r).RowHeight = 15.5 * n + 7.6
        Case Else
            n = MaxL(LinC(ws, "A" & r, PM), LinC(ws, "B" & r, PM))
            If r = 16 Then n = MaxL(n, LinC(ws, "K16", 7.5))
            ws.Rows(r).RowHeight = 15.5 * n + 7.6
        End Select
    Next r
    For r = FILA_HDR To FILA_TAB + MAX_EQ - 1
        If Not ws.Rows(r).Hidden Then
            n = MaxL(LinC(ws, "A" & r, PM), LinC(ws, "E" & r, PM))
            If Not BanderaTipo(52) Then
                n = MaxL(n, MaxL(LinC(ws, "C" & r, PM), LinC(ws, "G" & r, PM)))
            End If
            If r = FILA_HDR Then
                ws.Rows(r).RowHeight = 15.5 * n + 16
            Else
                ws.Rows(r).RowHeight = 15.5 * n + 7.6
            End If
        End If
    Next r
    For r = FILA_PARR_INI - 1 To FILA_PARR_FIN
        If Not ws.Rows(r).Hidden Then
            ws.Rows(r).RowHeight = 14.5 * LinC(ws, "A" & r, PP) + 8
        End If
    Next r
    Application.ScreenUpdating = ev
End Sub

' ---------------------------------------------------------------------
'  Fotos del anexo
' ---------------------------------------------------------------------
Private Function NumeroFoto(ByVal nombre As String) As Long
    NumeroFoto = CLng(Val(Right(nombre, 3)))
End Function

Private Function CuentaFotos() As Long
    Dim s As Shape
    For Each s In Worksheets(HL).Shapes
        If s.Name Like "FotoCarta_*" Then CuentaFotos = CuentaFotos + 1
    Next s
End Function

' Fotos del anexo: cada fila tiene 2 mitades y cada mitad lleva hasta 2 fotos (4 por fila).
' 2 fotos -> 1 en cada mitad; 3 -> 2 y 1; 4 -> 2 y 2; 6 -> fila 1: 2 y 2, fila 2: 1 y 1. Una foto sola va centrada.
Private Function FilasFotos(ByVal n As Long) As Long
    FilasFotos = (n + 3) \ 4
    If FilasFotos < 1 Then FilasFotos = 1
End Function

Private Function FotosEnFilaN(ByVal n As Long, ByVal fila As Long) As Long
    FotosEnFilaN = n - 4 * (fila - 1)
    If FotosEnFilaN > 4 Then FotosEnFilaN = 4
    If FotosEnFilaN < 0 Then FotosEnFilaN = 0
End Function

' 2 = la fila lleva las dos mitades (con linea divisoria); 1 = foto sola centrada
Private Function FotosEnFila(ByVal n As Long, ByVal fila As Long) As Long
    If n = 0 Then
        FotosEnFila = 2
    ElseIf FotosEnFilaN(n, fila) >= 2 Then
        FotosEnFila = 2
    Else
        FotosEnFila = 1
    End If
End Function

Public Sub AjustarAnexo()
    Dim wsL As Worksheet, n As Long, bandas As Long, b As Long
    Set wsL = Worksheets(HL)
    n = CuentaFotos()
    bandas = FilasFotos(n)
    If bandas < 1 Then bandas = 1
    wsL.Rows(FILA_ANEXO).Hidden = False
    wsL.Rows(FILA_ANEXO + 1).Hidden = True
    For b = 1 To MAX_BANDAS
        wsL.Rows(FILA_BANDA + b - 1).Hidden = (b > bandas)
        wsL.Range(wsL.Cells(FILA_BANDA + b - 1, 1), wsL.Cells(FILA_BANDA + b - 1, 8)).Borders(xlEdgeBottom).LineStyle = _
            IIf(b = bandas, xlContinuous, xlNone)
        ' linea divisoria del centro: solo si la fila lleva 2 fotos
        With wsL.Cells(FILA_BANDA + b - 1, 4).Borders(xlEdgeRight)
            If FotosEnFila(n, b) = 2 Then
                .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(200, 205, 210)
            Else
                .LineStyle = xlNone
            End If
        End With
        With wsL.Cells(FILA_BANDA + b - 1, 5).Borders(xlEdgeLeft)
            If FotosEnFila(n, b) = 2 Then
                .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(200, 205, 210)
            Else
                .LineStyle = xlNone
            End If
        End With
    Next b
    On Error Resume Next
    wsL.PageSetup.PrintArea = "$A$1:$H$" & (FILA_BANDA + bandas - 1)
    On Error GoTo 0
    ColocarBotonFoto
End Sub

' El boton "Insertar foto" vive fuera de la carta (columna J), a la altura de la franja "Fotografias de los equipos probados"
Public Sub ColocarBotonFoto()
    Dim wsL As Worksheet, c As Range, b As Object
    On Error Resume Next
    Set wsL = Worksheets(HL)
    Set b = wsL.Buttons("btnFotoCarta")
    If b Is Nothing Then Exit Sub
    Set c = wsL.Cells(FILA_ANEXO, 10)
    b.Left = c.Left + 6
    b.Width = c.Width - 12
    b.Top = c.Top + 2
    b.Height = c.Height - 4
    b.PrintObject = False
    b.Placement = xlMove
End Sub

Public Sub AcomodarFotosCarta()
    Dim wsL As Worksheet, s As Shape, nombres() As String, n As Long, i As Long, j As Long, t As String
    Dim k As Long, banda As Long, idx As Long, m As Long, izq As Long, mitad As Long, pos As Long, cnt As Long, pw As Double
    Dim x0 As Double, ancho As Double, gap As Double, tw As Double, th As Double, tl As Double, tt As Double
    Set wsL = Worksheets(HL)
    n = CuentaFotos()
    If n = 0 Then Exit Sub
    ReDim nombres(1 To n)
    i = 0
    For Each s In wsL.Shapes
        If s.Name Like "FotoCarta_*" Then
            i = i + 1
            nombres(i) = s.Name
        End If
    Next s
    For i = 2 To n
        t = nombres(i)
        j = i - 1
        Do While j >= 1
            If StrComp(nombres(j), t, vbTextCompare) <= 0 Then Exit Do
            nombres(j + 1) = nombres(j)
            j = j - 1
        Loop
        nombres(j + 1) = t
    Next i

    x0 = wsL.Range("A1").Left
    ancho = wsL.Range("A1:H1").Width
    gap = 10
    tw = (ancho - gap) / 2                  ' ancho de cada mitad
    pw = (tw - gap) / 2                     ' ancho de la caja de cada foto
    th = wsL.Rows(FILA_BANDA).Height - 8
    For k = 0 To n - 1
        banda = k \ 4
        idx = k Mod 4
        m = FotosEnFilaN(n, banda + 1)
        If m = 1 Then
            tl = x0 + (ancho - pw) / 2      ' foto sola: centrada en la fila
        Else
            izq = (m + 1) \ 2
            If idx < izq Then
                mitad = 0: pos = idx: cnt = izq
            Else
                mitad = 1: pos = idx - izq: cnt = m - izq
            End If
            tl = x0 + mitad * (tw + gap)
            If cnt = 2 Then
                tl = tl + pos * (pw + gap)
            Else
                tl = tl + (tw - pw) / 2
            End If
        End If
        tt = wsL.Rows(FILA_BANDA + banda).Top + 4
        Set s = wsL.Shapes(nombres(k + 1))
        s.LockAspectRatio = msoTrue
        s.Width = pw
        If s.Height > th Then s.Height = th
        s.Left = tl + (pw - s.Width) / 2
        s.Top = tt + (th - s.Height) / 2
        s.Placement = xlMove
    Next k
End Sub

Public Sub InsertarFotoCarta()
    Dim wsL As Worksheet, f As Variant, i As Long, n As Long, sig As Long, s As Shape, agregadas As Long
    Set wsL = Worksheets(HL)
    On Error GoTo Fallo
    f = Application.GetOpenFilename("Imagenes (*.jpg;*.jpeg;*.png;*.bmp;*.gif),*.jpg;*.jpeg;*.png;*.bmp;*.gif", , _
                                    "Elige las fotos del equipo (puedes seleccionar varias)", , True)
    If Not IsArray(f) Then Exit Sub
    n = CuentaFotos()
    sig = 0
    For Each s In wsL.Shapes
        If s.Name Like "FotoCarta_*" Then
            If NumeroFoto(s.Name) > sig Then sig = NumeroFoto(s.Name)
        End If
    Next s
    For i = LBound(f) To UBound(f)
        If n >= MAX_BANDAS * 4 Then
            MsgBox "El anexo admite maximo " & (MAX_BANDAS * 4) & " fotos.", vbInformation
            Exit For
        End If
        sig = sig + 1
        Set s = wsL.Shapes.AddPicture(CStr(f(i)), msoFalse, msoTrue, 0, 0, -1, -1)
        s.Name = "FotoCarta_" & Format(sig, "000")
        n = n + 1
        agregadas = agregadas + 1
    Next i
    AjustarAnexo
    AcomodarFotosCarta
    Exit Sub
Fallo:
    MsgBox "No se pudo insertar la imagen:" & vbCrLf & Err.Description, vbExclamation
End Sub

Private Sub BorrarFotosCarta()
    Dim i As Long, wsL As Worksheet
    Set wsL = Worksheets(HL)
    For i = wsL.Shapes.Count To 1 Step -1
        If wsL.Shapes(i).Name Like "FotoCarta_*" Then wsL.Shapes(i).Delete
    Next i
End Sub

' ---------------------------------------------------------------------
'  Guardar PDF y limpiar
' ---------------------------------------------------------------------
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

' Acomoda los saltos de pagina: EVIDENCIA FOTOGRAFICA empieza pagina nueva, pero si el salto
' automatico cae dentro de la firma (ATENTAMENTE / firma / nombre) se pasa toda la firma a la
' pagina siguiente para que no quede partida
Private Sub ProtegerSaltosCarta(ByVal ws As Worksheet)
    Dim fAt As Long, fDes As Long, pb As Object, partida As Boolean, tot As Double, pagH As Double
    Dim n As Long, r As Long, zNec As Long
    On Error Resume Next
    zTopeCarta = 0
    RellenoCarta ws, True
    FijarEscalaCarta ws
    ws.ResetAllPageBreaks
    ws.HPageBreaks.Add Before:=ws.Rows(FILA_ANEXO)
    fDes = BuscaTituloCarta("DESCRIPCI" & ChrW(211) & "N", 83)
    fAt = BuscaTituloCarta("ATENTAMENTE", 0)
    ' cuantos equipos hay capturados
    For r = FILA_TAB To FILA_TAB + MAX_EQ - 1
        If Not ws.Rows(r).Hidden Then
            If Trim(CStr(ws.Cells(r, 1).Text)) <> "" Then n = n + 1
        End If
    Next r
    If fAt > 0 And fDes > 0 Then
        If n > EQ_UMBRAL_HOJA Then
            ' muchos equipos: DESCRIPCION + firma + EVIDENCIA FOTOGRAFICA pasan juntas a la hoja siguiente
            partida = True
        Else
            ' pocos equipos: encabezado, equipos, descripcion y firma en la hoja 1 (achicando la escala si hace falta)
            tot = ws.Range(ws.Rows(1), ws.Rows(fAt + 3)).Height
            pagH = 792 - ws.PageSetup.TopMargin - ws.PageSetup.BottomMargin
            If tot > pagH / (ws.PageSetup.Zoom / 100) * 0.97 Then
                zNec = Int(100 * pagH * 0.97 / tot)
                If zNec >= ZOOM_MINIMO Then
                    zTopeCarta = zNec
                    FijarEscalaCarta ws
                Else
                    partida = True
                End If
            End If
        End If
    End If
    If partida Then
        ws.ResetAllPageBreaks
        ws.HPageBreaks.Add Before:=ws.Rows(fDes)
        FijarEscalaCarta ws
        Exit Sub
    End If
    If fAt > 0 Then
        For Each pb In ws.HPageBreaks
            If pb.Type = xlPageBreakAutomatic Then
                If pb.Location.Row > fAt And pb.Location.Row <= fAt + 2 Then partida = True
            End If
        Next pb
        If partida Then
            ws.ResetAllPageBreaks
            ws.HPageBreaks.Add Before:=ws.Rows(fAt)
        End If
    End If
    FijarEscalaCarta ws
    On Error GoTo 0
End Sub

Private Sub RellenoCarta(ByVal ws As Worksheet, ByVal ocultar As Boolean)
    Dim fAt As Long, fAn As Long
    On Error Resume Next
    fAt = BuscaTituloCarta("ATENTAMENTE", 0)
    fAn = FILA_ANEXO
    If fAt > 0 And fAn > fAt + 3 Then ws.Range(ws.Rows(fAt + 3), ws.Rows(fAn - 1)).EntireRow.Hidden = ocultar
    On Error GoTo 0
End Sub

' Escala de impresion: la carta ocupa todo el ancho de la hoja (margenes laterales de 0.4")
Private Sub FijarEscalaCarta(ByVal ws As Worksheet)
    Dim dispAncho As Double, z As Long
    On Error Resume Next
    With ws.PageSetup
        .LeftMargin = Application.InchesToPoints(0.4)
        .RightMargin = Application.InchesToPoints(0.4)
        .CenterHorizontally = True
        .Orientation = xlPortrait
    End With
    dispAncho = 612 - ws.PageSetup.LeftMargin - ws.PageSetup.RightMargin
    z = 54
    If ws.Range("A1:H1").Width > 0 Then z = Int(100 * dispAncho / (ws.Range("A1:H1").Width * 1.19))   ' 1.19: lo impreso es mas ancho que lo medido en pantalla
    If z < 35 Then z = 35
    If z > 100 Then z = 100
    If zTopeCarta > 0 And z > zTopeCarta Then z = zTopeCarta
    With ws.PageSetup
        .FitToPagesWide = False
        .FitToPagesTall = False
        .Zoom = z
    End With
    On Error GoTo 0
End Sub

Public Sub GuardarPDFCarta()
    Dim wsL As Worksheet, resp As VbMsgBoxResult
    Dim base As String, carpeta As String, cliente As String, nombre As String, ruta As String, n As Long
    Dim abrev As String, sinCliente As Boolean
    Set wsL = Worksheets(HL)

    resp = MsgBox(ChrW(191) & "Guardar la carta de servicio como PDF?", vbOKCancel + vbQuestion, "Carta de servicio")
    If resp = vbCancel Then Exit Sub
    cliente = Trim(CStr(wsL.Range("B8").Value))
    sinCliente = (cliente = "" Or UCase(cliente) = "CLIENTE")
    If sinCliente Then
        If MsgBox("No has elegido cliente. " & ChrW(191) & "Continuar de todos modos?", vbYesNo + vbQuestion) = vbNo Then Exit Sub
        cliente = ""
    End If

    On Error GoTo Fallo
    Application.Calculate
    AjustarAlturasCarta
    AjustarFilasCarta True
    AcomodarFotosCarta

    base = CarpetaCartas()
    If base = "" Then GoTo Restaurar
    cliente = NombreSeguroCarta(cliente)
    If cliente = "" Then cliente = "SIN CLIENTE"
    If Len(cliente) > 60 Then cliente = Trim(Left(cliente, 60))
    carpeta = base & "\" & cliente
    If dir(carpeta, vbDirectory) = "" Then MkDir carpeta
    abrev = CStr(Worksheets("TextosCarta").Cells(12, 1 + IndiceTipo()).Value)
    If BanderaTipo(53) Then
        Dim pa As Variant, ab As String, rr As Long, wsT2 As Worksheet
        Set wsT2 = Worksheets("TextosCarta")
        For rr = 70 To 81                      ' agentes usados en la tabla (TextosCarta col. D, automatico)
            If Trim(CStr(wsT2.Cells(rr, 4).Value)) <> "" Then
                If Trim(CStr(wsT2.Cells(rr, 3).Value)) <> "" Then
                    ab = ab & IIf(ab = "", "", "-") & Trim(CStr(wsT2.Cells(rr, 3).Value))
                End If
            End If
        Next rr
        If ab <> "" Then
            abrev = ab
        Else
            pa = 1
            If Not IsError(pa) Then
                If Trim(CStr(wsT2.Cells(69 + CLng(pa), 3).Value)) <> "" Then abrev = CStr(wsT2.Cells(69 + CLng(pa), 3).Value)
            End If
        End If
    End If
    nombre = "CARTA PH " & abrev & " " & cliente & " " & Format(Date, "yyyy-mm-dd")
    ruta = carpeta & "\" & nombre & ".pdf"
    n = 1
    Do While dir(ruta) <> ""
        n = n + 1
        ruta = carpeta & "\" & nombre & " (" & n & ").pdf"
    Loop

    ProtegerSaltosCarta wsL
    wsL.ExportAsFixedFormat Type:=xlTypePDF, Filename:=ruta, Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, IgnorePrintAreas:=False, OpenAfterPublish:=False
    RellenoCarta wsL, False
    MsgBox "Carta guardada en:" & vbCrLf & ruta, vbInformation
    ConsumirFolio
    LimpiarCarta
    On Error Resume Next
    ThisWorkbook.Save
    Exit Sub
Restaurar:
    AjustarFilasCarta False
    Exit Sub
Fallo:
    On Error Resume Next
    RellenoCarta wsL, False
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
    Dim wsL As Worksheet, wsT As Worksheet, ev As Boolean, r As Long, fallos As String
    Set wsL = Worksheets(HL): Set wsT = Worksheets("TextosCarta")
    ev = Application.EnableEvents
    Application.EnableEvents = False
    PonerFolioAuto
    LimpiaCeldaCarta wsL, "K3", fallos
    LimpiaCeldaCarta wsL, "K4", fallos
    On Error Resume Next
    Worksheets("Listas").Range("Q8").ClearContents
    On Error GoTo 0
    LimpiaCeldaCarta wsL, "K5", fallos, "NUEVO LAREDO"
    LimpiaCeldaCarta wsL, "K6", fallos, CStr(wsT.Range("B26").Value)
    LimpiaCeldaCarta wsL, "K7", fallos
    LimpiaCeldaCarta wsL, "K8", fallos
    LimpiaCeldaCarta wsL, "K9", fallos
    LimpiaCeldaCarta wsL, "K10", fallos, "GABRIELA SERRANO"
    LimpiaCeldaCarta wsL, "K11", fallos, "H2O"
    LimpiaCeldaCarta wsL, "K14", fallos
    LimpiaCeldaCarta wsL, "K15", fallos
    LimpiaCeldaCarta wsL, "K16", fallos
    For r = FILA_TAB To FILA_TAB + MAX_EQ - 1
        LimpiaCeldaCarta wsL, "J" & r, fallos
        LimpiaCeldaCarta wsL, "K" & r, fallos
        LimpiaCeldaCarta wsL, "L" & r, fallos
        LimpiaCeldaCarta wsL, "M" & r, fallos
    Next r
    On Error Resume Next
    Application.Calculate
    ActualizarTipoCarta
    BorrarFotosCarta
    AjustarFilasCarta False
    AjustarAlturasCarta
    wsL.Activate
    wsL.Range("K3").Select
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
    ConfigurarMesesCarta
    PonerFolioAuto
    CrearUnBotonCarta ws, "btnPdfCarta", "Guardar PDF y limpiar", "GuardarPDFCarta", ws.Range("N2"), 0
    CrearUnBotonCarta ws, "btnFotoCarta", "Insertar foto", "InsertarFotoCarta", ws.Range("N2"), 50
    ColocarBotonFoto
    On Error Resume Next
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

' Lista desplegable con los 12 meses en "Mes de prueba" (K9 del panel)
Public Sub ConfigurarMesesCarta()
    Dim wsT As Worksheet, ws As Worksheet, meses As Variant, i As Long
    On Error Resume Next
    Set wsT = ThisWorkbook.Sheets("TextosCarta")
    Set ws = ThisWorkbook.Sheets(HL)
    meses = Array("ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO", "JULIO", "AGOSTO", _
                  "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE")
    wsT.Range("A54").Value = "MESES (lista de ""Mes de prueba"")"
    For i = 0 To 11
        wsT.Cells(55 + i, 1).Value = meses(i)
    Next i
    ThisWorkbook.Names.Add Name:="ListaMesesCarta", RefersTo:="=TextosCarta!$A$55:$A$66"
    With ws.Range("K9").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertInformation, Formula1:="=ListaMesesCarta"
        .IgnoreBlank = True
        .InCellDropdown = True
        .ShowError = False
        .InputTitle = "Mes de prueba"
        .InputMessage = "Elige el mes de la lista."
    End With
    On Error GoTo 0
End Sub

' Cambiar la carpeta donde se guardan los PDF (boton "Cambiar carpeta PDF" o Alt+F8)
Public Sub CambiarCarpetaCarta()
    Dim r As String
    ThisWorkbook.Sheets("Listas").Range("Q2").ClearContents
    r = CarpetaCartas()
    If r <> "" Then MsgBox "Las cartas se guardaran en:" & vbCrLf & r, vbInformation, "Carta de servicio"
End Sub



