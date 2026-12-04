Option Explicit
' VERSION 27 (al limpiar, la sucursal vuelve a NUEVO LAREDO (antes (MANUAL)); hasta 30 parrafos extra en la descripcion (Listas!U7:U36); fecha de fabricacion: 121126 -> 12/11/26; descripcion desde Listas!U3:U5; buscador por nombre comercial en K8; folio en Listas!P3:Q3; lista de capacidades segun Listas!H:M)

' =====================================================================
'  CONSTANCIA DE BAJAS - IMPRIMIR / PDF Y LIMPIAR
'  Pegar en: Alt+F11 > Insertar > Modulo (modulo NUEVO, vacio) > pegar todo.
'  (Tambien hay que reemplazar el codigo de ThisWorkbook con
'   ThisWorkbook_Constancia.bas)
'
'  Boton "Imprimir / PDF y limpiar" (aparece solo en la hoja Constancia,
'  a la derecha, fuera del area de impresion):
'   1. Pregunta: imprimir o guardar PDF.
'   2. Sube el folio e imprime (o guarda) la hoja completa (constancia + evidencias en 1 pagina).
'      PDF: <carpeta de constancias>\<cliente>\<folio> <cliente>.pdf
'   3. Limpia los datos y las fotos. Si cancelas o hay error, el folio
'      regresa y no se borra nada.
' =====================================================================

' La usa ThisWorkbook para no subir el folio dos veces
Public gImprimiendoDesdeMacro As Boolean

' Maximo de equipos (bloques de agente / capacidad / fecha de fabricacion / motivo) por constancia
Private Const MAX_EQUIPOS As Long = 6

' Equipos por columna (del 4 al 6 se acomodan a la derecha de los equipos 1 al 3)
Private Const POR_COLUMNA As Long = 3

Sub ImprimirConstancia()
    Dim ws As Worksheet, resp As VbMsgBoxResult
    Dim ok As Boolean, ruta As String

    Set ws = ThisWorkbook.Sheets("Constancia")

    resp = MsgBox(ChrW(191) & "Guardar la constancia como PDF?", _
                  vbOKCancel + vbQuestion, "Constancia de baja")
    If resp = vbCancel Then Exit Sub

    If Trim(CStr(ws.Range("B8").Value)) = "" Then
        If MsgBox("No has elegido razon social. " & ChrW(191) & "Continuar de todos modos?", _
                  vbYesNo + vbQuestion) = vbNo Then Exit Sub
    End If

    SubirFolio 1
    Application.Calculate
    gImprimiendoDesdeMacro = True
    On Error GoTo Fallo

    If True Then
        Dim base As String, carpeta As String, cliente As String
        Dim nombre As String, n As Long
        base = CarpetaConstancias()
        If base <> "" Then
            cliente = NombreSeguro(Trim(CStr(ws.Range("B8").Value)))
            If cliente = "" Then cliente = "SIN CLIENTE"
            If Len(cliente) > 60 Then cliente = Trim(Left(cliente, 60))
            carpeta = base & "\" & cliente
            If Dir(carpeta, vbDirectory) = "" Then MkDir carpeta

            nombre = NombreSeguro(CStr(ws.Range("H3").Value)) & " " & cliente
            ruta = carpeta & "\" & nombre & ".pdf"
            n = 1
            Do While Dir(ruta) <> ""
                n = n + 1
                ruta = carpeta & "\" & nombre & " (" & n & ").pdf"
            Loop

            ws.ExportAsFixedFormat Type:=xlTypePDF, Filename:=ruta, _
                Quality:=xlQualityStandard, IncludeDocProperties:=True, _
                IgnorePrintAreas:=False, OpenAfterPublish:=False
            ok = True
            MsgBox "Constancia guardada en:" & vbCrLf & ruta, vbInformation
        End If
    End If

    On Error GoTo 0
    gImprimiendoDesdeMacro = False

    If ok Then
        LimpiarConstancia
        On Error Resume Next
        ThisWorkbook.Save
        On Error GoTo 0
    Else
        SubirFolio -1
        Application.Calculate
    End If
    Exit Sub

Fallo:
    gImprimiendoDesdeMacro = False
    On Error Resume Next
    ws.Select
    On Error GoTo 0
    SubirFolio -1
    Application.Calculate
    MsgBox "No se pudo imprimir / guardar el PDF:" & vbCrLf & Err.Description & vbCrLf & vbCrLf & _
           "El folio no se gasto y la constancia sigue en pantalla.", vbExclamation
End Sub

' Sube (o baja) el consecutivo del folio. Si cambia el anio, reinicia en 0.
Public Sub SubirFolio(ByVal paso As Long)
    Dim wsL As Worksheet, actual As Long
    Set wsL = ThisWorkbook.Sheets("Listas")
    ' anio en Listas!P3 y ultimo consecutivo en Listas!Q3 (lo que muestra el Folio)
    If CLng(Val(wsL.Range("P3").Value)) <> Year(Date) Then
        wsL.Range("P3").Value = Year(Date)
        wsL.Range("Q3").Value = 0
    End If
    actual = CLng(Val(wsL.Range("Q3").Value)) + paso
    If actual < 0 Then actual = 0
    wsL.Range("Q3").Value = actual
End Sub

' Deja la constancia lista para la siguiente: borra los datos capturados
' y las fotos de la seccion de evidencias. NO borra el texto de DESCRIPCION.
Sub LimpiarConstancia()
    Dim ws As Worksheet, s As Shape, i As Long
    Set ws = ThisWorkbook.Sheets("Constancia")

    ' Primero deja un solo equipo (quita los bloques extra) para que todo vuelva a su lugar
    Application.EnableEvents = False
    ws.Range("B13").Value = 1
    AjustarEquipos
    Application.EnableEvents = True

    On Error Resume Next
    BorrarCelda ws.Range("B8")      ' Razon social (el RFC se borra solo)
    ws.Rows(8).RowHeight = 23       ' altura normal del renglon de razon social
    ws.Rows(10).RowHeight = 23      ' altura normal de la direccion fiscal
    ws.Range("B9").Value = "NUEVO LAREDO" ' Sucursal (por defecto)
    BorrarCelda ws.Range("B12")     ' Remision / pedido
    BorrarCelda ws.Range("B14")     ' Agente quimico
    BorrarCelda ws.Range("B15")     ' Capacidad
    BorrarCelda ws.Range("B16")     ' Fecha de fabricacion
    BorrarCelda ws.Range("B17")     ' Motivo de baja
    BorrarCelda ws.Range("A43")     ' Observaciones
    ws.Rows(16).Hidden = True       ' la fecha solo se muestra en equipos de bioxido

    ' Fotos pegadas en la seccion de evidencias
    For i = ws.Shapes.Count To 1 Step -1
        Set s = ws.Shapes(i)
        If s.Type = msoPicture Or s.Type = msoLinkedPicture Then
            If s.TopLeftCell.Row >= 30 Then s.Delete   ' el logo (arriba) no se toca
        End If
    Next i
    AjustarDescripcionConstancia
    ws.Activate
    ws.Range("B8").Select
    On Error GoTo 0
End Sub

' Fecha de fabricacion escrita corta (121126, 12112026, 12-11-26, 12.11.2026) -> dd/mm/aa (texto)
Private Sub FormatearFechaFab(ByVal ws As Worksheet, ByVal Target As Range)
    Dim c As Range, t As String, solo As String, i As Long, ch As String
    Dim d As Long, m As Long, a As Long, p() As String, esFecha As Boolean
    Dim ev As Boolean
    If Target.Cells.Count > 12 Then Exit Sub
    ev = Application.EnableEvents
    On Error GoTo Fin
    For Each c In Target.Cells
        esFecha = False
        If c.Row >= 14 And c.Row <= 60 Then
            If c.Column = 2 Then esFecha = (UCase(Left(CStr(ws.Cells(c.Row, 1).Value), 5)) = "FECHA")
            If c.Column = 6 Then esFecha = (UCase(Left(CStr(ws.Cells(c.Row, 5).Value), 5)) = "FECHA")
        End If
        If esFecha And Not c.HasFormula Then
            t = Trim(CStr(c.Value))
            If t <> "" Then
                solo = ""
                For i = 1 To Len(t)
                    ch = Mid(t, i, 1)
                    If ch = "-" Or ch = "." Or ch = " " Then ch = "/"
                    solo = solo & ch
                Next i
                d = 0
                If InStr(solo, "/") > 0 Then
                    p = Split(solo, "/")
                    If UBound(p) = 2 Then
                        If IsNumeric(p(0)) And IsNumeric(p(1)) And IsNumeric(p(2)) Then
                            d = CLng(p(0)): m = CLng(p(1)): a = CLng(p(2))
                        End If
                    End If
                Else
                    ch = "1"
                    For i = 1 To Len(solo)
                        If Mid(solo, i, 1) < "0" Or Mid(solo, i, 1) > "9" Then ch = "0"
                    Next i
                    If ch = "1" And (Len(solo) = 6 Or Len(solo) = 8) Then
                        d = CLng(Left(solo, 2)): m = CLng(Mid(solo, 3, 2)): a = CLng(Mid(solo, 5))
                    End If
                End If
                If d > 0 Then
                    If a < 100 Then a = a + 2000
                    If a >= 1900 And a <= 2200 And m >= 1 And m <= 12 Then
                        If d <= Day(DateSerial(a, m + 1, 0)) Then
                            Application.EnableEvents = False
                            c.MergeArea.NumberFormat = "@"
                            c.Value = Format(d, "00") & "/" & Format(m, "00") & "/" & Format(a Mod 100, "00")
                        End If
                    End If
                End If
            End If
        End If
    Next c
Fin:
    Application.EnableEvents = ev
End Sub

' TODA la logica de "cuando cambia una celda de la constancia" esta aqui, para que
' ThisWorkbook solo la llame (y no haya que volver a pegar ThisWorkbook cuando
' se agregue algo).
'   - Pasa a MAYUSCULAS lo capturado.
'   - Razon social (B8): ajusta la altura del renglon y de la direccion.
'   - Cantidad (B13): agrega / quita equipos.
'   - Agente quimico (B o F de cada equipo): muestra u oculta "Fecha de fabricacion".
Public Sub ProcesarCambioConstancia(ByVal Sh As Object, ByVal Target As Range)
    ' Parrafos extra de la descripcion (hoja Listas, U7:U36): se acomoda la altura de la descripcion
    If Sh.Name = "Listas" Then
        If Not Intersect(Target, Sh.Range("U3:U36")) Is Nothing Then
            On Error Resume Next
            Application.Calculate
            AjustarDescripcionConstancia
            On Error GoTo 0
        End If
        Exit Sub
    End If
    If Sh.Name <> "Constancia" Then Exit Sub
    On Error GoTo Fin
    FormatearFechaFab Sh, Target
    MayusculasEntrada Target
    If Not Intersect(Target, Sh.Range("K8")) Is Nothing Then
        BuscarClienteConstancia Sh
    ElseIf Not Intersect(Target, Sh.Range("B8:C8")) Is Nothing Then
        Application.EnableEvents = False
        AjustarRazonSocial
    ElseIf Not Intersect(Target, Sh.Range("B13")) Is Nothing Then
        AjustarEquipos
    ElseIf Not Intersect(Target, Sh.Range("B14:B33,F14:F33")) Is Nothing Then
        ActualizarFechasFabricacion
        AjustarDescripcionConstancia
    End If
Fin:
    Application.EnableEvents = True
End Sub

' ---------------------------------------------------------------
' BUSCADOR DE CLIENTE POR NOMBRE COMERCIAL
' Escribe en K8 parte del nombre comercial (ej. "coca") o de la razon social:
' si hay un solo cliente se pone en Razon social (B8); si hay varios se
' muestra una lista para elegir por numero. Usa Listas!A (razon social) y
' Listas!B (nombre comercial, se llena con ActualizarClientes).
' ---------------------------------------------------------------
Private Function NormBusca(ByVal s As String) As String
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
    NormBusca = s
End Function

Private Sub BuscarClienteConstancia(ByVal ws As Worksheet)
    Dim wsL As Worksheet, txt As String, ult As Long, r As Long
    Dim hits(1 To 40) As Long, n As Long, msg As String, resp As String, k As Long, extra As Boolean
    Dim nm As String, rz As String

    On Error GoTo Fin
    txt = NormBusca(CStr(ws.Range("K8").Value))
    If txt = "" Then GoTo Fin
    Set wsL = ThisWorkbook.Sheets("Listas")
    ult = wsL.Cells(wsL.Rows.Count, 1).End(xlUp).Row
    For r = 3 To ult
        rz = CStr(wsL.Cells(r, 1).Value)
        nm = CStr(wsL.Cells(r, 2).Value)
        If rz <> "" Then
            If InStr(NormBusca(rz) & "|" & NormBusca(nm), txt) > 0 Then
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
        MsgBox "No encontre ningun cliente con " & Chr(34) & CStr(ws.Range("K8").Value) & Chr(34) & ".", vbInformation, "Buscar cliente"
        GoTo Fin
    End If

    k = 1
    If n > 1 Then
        For r = 1 To n
            nm = CStr(wsL.Cells(hits(r), 2).Value)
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

    ws.Range("B8").Value = CStr(wsL.Cells(hits(k), 1).Value)     ' dispara el ajuste de altura
Fin:
    On Error Resume Next
    Application.EnableEvents = False
    ws.Range("K8").MergeArea.ClearContents      ' K8:L8 esta combinada
    Application.EnableEvents = True
End Sub

' Pasa a MAYUSCULAS lo que se captura en la constancia: razon social, sucursal,
' remision, agente quimico, capacidad, fecha de fabricacion, motivo de baja y
' observaciones (incluye los equipos adicionales). Las formulas no se tocan.
Public Sub MayusculasEntrada(ByVal Target As Range)
    Dim ws As Worksheet, c As Range, rDesc As Long, rObs As Long, r As Long
    Dim ev As Boolean, v As String, aplica As Boolean

    ev = Application.EnableEvents
    On Error GoTo Fin
    If Target.Cells.Count > 60 Then Exit Sub
    Set ws = ThisWorkbook.Sheets("Constancia")
    For r = 8 To 80
        Select Case UCase(Left(CStr(ws.Cells(r, 1).Value), 6))
            Case "DESCRI": If rDesc = 0 Then rDesc = r
            Case "OBSERV": If rObs = 0 Then rObs = r
        End Select
    Next r
    If rDesc = 0 Then Exit Sub

    Application.EnableEvents = False
    For Each c In Target.Cells
        aplica = False
        If c.Row >= 8 And c.Row < rDesc And c.Column = 2 Then aplica = True
        If c.Row >= 14 And c.Row < rDesc And c.Column = 6 Then aplica = True
        If rObs > 0 And c.Row > rObs And c.Column = 1 Then aplica = True
        If aplica And Not c.HasFormula Then
            If VarType(c.Value) = vbString Then
                v = CStr(c.Value)
                If v <> UCase(v) Then c.Value = UCase(v)
            End If
        End If
    Next c
Fin:
    Application.EnableEvents = ev
End Sub

' ---------------------------------------------------------------
' CANTIDAD DE EQUIPOS
' Con la celda B13 (Cantidad) se agregan o quitan bloques de
' "Agente quimico / Capacidad / Fecha de fabricacion / Motivo de baja".
'   - De 1 a 3 equipos: un bloque debajo del otro, a todo lo ancho.
'   - De 4 a 6 equipos: los equipos 4, 5 y 6 se acomodan a la DERECHA de los
'     equipos 1, 2 y 3 (dos columnas de hasta 3 equipos cada una).
' Cada bloque tiene sus propias listas. La fila "Fecha de fabricacion" solo
' se muestra cuando el agente de ese equipo es de bioxido de carbono.
' La descripcion usa el texto de bioxido si cualquiera de los equipos lo es.
' ---------------------------------------------------------------
' Filas por equipo: Agente, Capacidad, Fecha de fabricacion, Motivo
Private Function FILAS_BLOQUE() As Long
    FILAS_BLOQUE = 4
End Function

Private Function FilaAgente(ByVal ws As Worksheet) As Long
    Dim r As Long
    For r = 10 To 20
        If UCase(Left(CStr(ws.Cells(r, 1).Value), 6)) = "AGENTE" Then FilaAgente = r: Exit Function
    Next r
End Function

Private Function EsFilaAgente(ByVal ws As Worksheet, ByVal r As Long) As Boolean
    EsFilaAgente = (UCase(Left(CStr(ws.Cells(r, 1).Value), 6)) = "AGENTE")
End Function

' Cantidad de equipos pedida (1 a MAX_EQUIPOS)
Private Function Equipos(ByVal ws As Worksheet) As Long
    Dim n As Long
    n = CLng(Val(ws.Range("B13").Value))
    If n < 1 Then n = 1
    If n > MAX_EQUIPOS Then n = MAX_EQUIPOS
    Equipos = n
End Function

Private Function TextoFecha(ByVal idx As Long) As String
    If idx <= 1 Then
        TextoFecha = "Fecha de fabricaci" & ChrW(243) & "n:"
    Else
        TextoFecha = "Fecha de fabricaci" & ChrW(243) & "n " & idx & ":"
    End If
End Function

Public Sub AjustarEquipos()
    Dim ws As Worksheet, n As Long, nBlk As Long, nDer As Long
    Dim rA As Long, actual As Long, i As Long, r As Long, j As Long
    Dim eventos As Boolean

    Set ws = ThisWorkbook.Sheets("Constancia")
    eventos = Application.EnableEvents
    On Error GoTo Fin
    Application.EnableEvents = False
    Application.ScreenUpdating = False

    n = Equipos(ws)
    If ws.Range("B13").Value <> n Then ws.Range("B13").Value = n
    nBlk = n
    If nBlk > POR_COLUMNA Then nBlk = POR_COLUMNA
    nDer = n - nBlk                      ' equipos en la columna derecha

    rA = FilaAgente(ws)
    If rA = 0 Then GoTo Fin

    actual = 1
    Do While EsFilaAgente(ws, rA + FILAS_BLOQUE * actual)
        actual = actual + 1
    Loop

    ' Agrega bloques (renglones)
    For i = actual + 1 To nBlk
        r = rA + FILAS_BLOQUE * (i - 1)
        ws.Rows(r & ":" & r + FILAS_BLOQUE - 1).Insert Shift:=xlDown
        ws.Rows(rA & ":" & rA + FILAS_BLOQUE - 1).Copy
        ws.Rows(r & ":" & r + FILAS_BLOQUE - 1).PasteSpecial xlPasteAll
        Application.CutCopyMode = False
        ws.Cells(r, 1).Value = "Agente Quimico " & i & ":"
        ws.Cells(r + 1, 1).Value = "Capacidad " & i & ":"
        ws.Cells(r + 2, 1).Value = TextoFecha(i)
        ws.Cells(r + 3, 1).Value = "Motivo de baja " & i & ":"
        ws.Cells(r, 2).MergeArea.ClearContents
        ws.Cells(r + 1, 2).MergeArea.ClearContents
        ws.Cells(r + 2, 2).MergeArea.ClearContents
        ws.Cells(r + 3, 2).MergeArea.ClearContents
        PonerListaCapacidad ws.Cells(r + 1, 2), r
    Next i

    ' Quita bloques que sobran (desde el ultimo)
    For i = actual To nBlk + 1 Step -1
        r = rA + FILAS_BLOQUE * (i - 1)
        ws.Rows(r & ":" & r + FILAS_BLOQUE - 1).Delete
    Next i

    ' Acomoda cada bloque: a todo lo ancho (1 a 3 equipos) o en dos columnas (4 a 6)
    For j = 1 To nBlk
        r = rA + FILAS_BLOQUE * (j - 1)
        AcomodarBloque ws, r, j, (nDer > 0), (j <= nDer)
    Next j

    ActualizarDescripcion ws, rA, n
    MostrarFechasFabricacion ws, rA, n
    ws.Range("B13").Select
Fin:
    Application.CutCopyMode = False
    Application.ScreenUpdating = True
    Application.EnableEvents = eventos
    If Err.Number <> 0 Then MsgBox "No se pudo ajustar la cantidad de equipos: " & Err.Description, vbExclamation
End Sub

' Acomoda los 4 renglones del bloque que empieza en el renglon r.
'   dividir = False: valores combinados de B a H (un equipo por bloque).
'   dividir = True : valores en B:D (equipo j) y, si derActiva, en F:H el
'                    equipo j+3 con su etiqueta en la columna E.
Private Sub AcomodarBloque(ByVal ws As Worksheet, ByVal r As Long, ByVal j As Long, _
                           ByVal dividir As Boolean, ByVal derActiva As Boolean)
    Dim k As Long, f As Long, idx As Long, txt As Variant

    idx = j + POR_COLUMNA
    txt = Array("Agente Quimico " & idx & ":", "Capacidad " & idx & ":", TextoFecha(idx), "Motivo de baja " & idx & ":")

    For k = 0 To FILAS_BLOQUE - 1
        f = r + k
        ws.Range(ws.Cells(f, 2), ws.Cells(f, 8)).UnMerge
        If Not (dividir And derActiva) Then
            ws.Range(ws.Cells(f, 5), ws.Cells(f, 8)).ClearContents
            On Error Resume Next
            ws.Range(ws.Cells(f, 5), ws.Cells(f, 8)).Validation.Delete
            On Error GoTo 0
        End If

        If dividir Then
            ws.Cells(f, 8).Copy
            ws.Cells(f, 4).PasteSpecial xlPasteFormats           ' D = borde derecho
            If derActiva Then
                ws.Cells(f, 1).Copy
                ws.Cells(f, 5).PasteSpecial xlPasteFormats       ' E = etiqueta
                ws.Cells(f, 2).Copy
                ws.Cells(f, 6).PasteSpecial xlPasteFormats       ' F = valor
                ws.Cells(f, 3).Copy
                ws.Cells(f, 7).PasteSpecial xlPasteFormats       ' G
                If k <> 2 Then
                    ws.Cells(f, 2).Copy
                    ws.Cells(f, 6).PasteSpecial xlPasteValidation   ' lista del equipo de la derecha
                End If
                ws.Cells(f, 5).Value = txt(k)
                ws.Cells(f, 5).WrapText = True
            Else
                ws.Cells(f, 3).Copy
                ws.Range(ws.Cells(f, 5), ws.Cells(f, 7)).PasteSpecial xlPasteFormats
            End If
            Application.CutCopyMode = False
            ws.Range(ws.Cells(f, 2), ws.Cells(f, 4)).Merge
            If derActiva Then ws.Range(ws.Cells(f, 6), ws.Cells(f, 8)).Merge
        Else
            ws.Cells(f, 3).Copy
            ws.Range(ws.Cells(f, 4), ws.Cells(f, 7)).PasteSpecial xlPasteFormats
            Application.CutCopyMode = False
            ws.Range(ws.Cells(f, 2), ws.Cells(f, 8)).Merge
        End If
    Next k
End Sub

' Une (o separa) verticalmente la CAPACIDAD y la fila de FECHA de un lado del renglon.
' Se usa cuando la fila de fecha se muestra por el equipo del otro lado: asi este lado
' no se queda con un hueco, su casilla de capacidad simplemente se hace mas alta.
'   cap = renglon de la capacidad;  lado 1 = izquierda (A, B:D);  lado 2 = derecha (E, F:H)
Private Sub UnirCapacidad(ByVal ws As Worksheet, ByVal cap As Long, ByVal lado As Long, ByVal unir As Boolean)
    Dim cLab As Long, c1 As Long, c2 As Long
    Dim dA As Boolean

    If lado = 1 Then
        cLab = 1: c1 = 2: c2 = 4
    Else
        cLab = 5: c1 = 6: c2 = 8
    End If
    dA = Application.DisplayAlerts
    Application.DisplayAlerts = False
    On Error GoTo Fin
    If unir Then
        If ws.Cells(cap, c1).MergeArea.Rows.Count > 1 Then GoTo Fin       ' ya esta unida
        ws.Cells(cap + 1, cLab).MergeArea.ClearContents
        ws.Cells(cap + 1, c1).MergeArea.ClearContents
        ws.Range(ws.Cells(cap, cLab), ws.Cells(cap + 1, cLab)).Merge
        ws.Range(ws.Cells(cap, c1), ws.Cells(cap + 1, c2)).Merge
    Else
        If ws.Cells(cap, c1).MergeArea.Rows.Count > 1 Then
            ws.Cells(cap, c1).MergeArea.UnMerge
            ws.Range(ws.Cells(cap, c1), ws.Cells(cap, c2)).Merge
            ws.Range(ws.Cells(cap + 1, c1), ws.Cells(cap + 1, c2)).Merge
        End If
        If ws.Cells(cap, cLab).MergeArea.Rows.Count > 1 Then ws.Cells(cap, cLab).MergeArea.UnMerge
    End If
Fin:
    Application.DisplayAlerts = dA
End Sub

' Dibuja la linea entre la fila de capacidad y la de fecha de fabricacion
Private Sub LineaDivision(ByVal ws As Worksheet, ByVal rCap As Long, ByVal c1 As Long, ByVal c2 As Long)
    Dim c As Long
    On Error Resume Next
    For c = c1 To c2
        With ws.Cells(rCap, c).Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .Color = RGB(200, 205, 210)
        End With
        With ws.Cells(rCap + 1, c).Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .Color = RGB(200, 205, 210)
        End With
    Next c
End Sub

' Muestra la fila "Fecha de fabricacion" de cada renglon solo si alguno de sus
' equipos (izquierda o derecha) es de bioxido. El lado que NO es de bioxido no deja
' hueco: su capacidad se extiende sobre la fila de fecha.
Private Sub MostrarFechasFabricacion(ByVal ws As Worksheet, ByVal rA As Long, ByVal n As Long)
    Dim j As Long, r As Long, nBlk As Long, nDer As Long
    Dim coL As Boolean, coR As Boolean, derActiva As Boolean, dividir As Boolean, visible As Boolean

    nBlk = n
    If nBlk > POR_COLUMNA Then nBlk = POR_COLUMNA
    nDer = n - nBlk
    dividir = (nDer > 0)
    For j = 1 To nBlk
        r = rA + FILAS_BLOQUE * (j - 1)
        derActiva = (j <= nDer)

        ' 1) Separa las uniones verticales para poder escribir en las celdas
        UnirCapacidad ws, r + 1, 1, False
        If dividir Then UnirCapacidad ws, r + 1, 2, False

        coL = (InStr(1, CStr(ws.Cells(r, 2).Value), "bioxido", vbTextCompare) > 0)
        coR = False
        If derActiva Then coR = (InStr(1, CStr(ws.Cells(r, 6).Value), "bioxido", vbTextCompare) > 0)
        visible = (coL Or coR)

        ' 2) Etiquetas y contenido de la fila de fecha
        ws.Cells(r + 2, 1).Value = TextoFecha(j)
        If Not coL Then ws.Cells(r + 2, 2).MergeArea.ClearContents
        If derActiva Then
            ws.Cells(r + 2, 5).Value = TextoFecha(j + POR_COLUMNA)
            If Not coR Then ws.Cells(r + 2, 6).MergeArea.ClearContents
        End If
        ws.Cells(r + 2, 1).WrapText = True

        ' 3) Muestra u oculta la fila y ajusta su altura
        If ws.Rows(r + 2).Hidden = visible Then ws.Rows(r + 2).Hidden = Not visible
        If visible Then
            ws.Rows(r + 2).RowHeight = 38
            If coL Then LineaDivision ws, r + 1, 1, 4
            If derActiva And coR Then LineaDivision ws, r + 1, 5, 8
        End If

        ' 4) El lado sin bioxido extiende su capacidad sobre la fila de fecha (sin hueco)
        If visible And dividir Then
            If Not coL Then UnirCapacidad ws, r + 1, 1, True
            If derActiva And Not coR Then UnirCapacidad ws, r + 1, 2, True
        End If
    Next j
End Sub

' La llama ThisWorkbook cuando cambia un agente quimico
Public Sub ActualizarFechasFabricacion()
    Dim ws As Worksheet, rA As Long, eventos As Boolean
    Set ws = ThisWorkbook.Sheets("Constancia")
    eventos = Application.EnableEvents
    On Error GoTo Fin
    Application.EnableEvents = False
    rA = FilaAgente(ws)
    If rA = 0 Then GoTo Fin
    MostrarFechasFabricacion ws, rA, Equipos(ws)
Fin:
    Application.EnableEvents = eventos
End Sub

' Lista de capacidades del bloque. La lista ya viene en la fila copiada (con
' referencia relativa al agente de su propio bloque), asi que solo se crea
' si por alguna razon la celda no la tiene.
Private Sub PonerListaCapacidad(ByVal celda As Range, ByVal rTipo As Long)
    Dim f As String, t As Long
    On Error Resume Next
    t = celda.Validation.Type
    If Err.Number = 0 Then Exit Sub      ' ya tiene lista
    Err.Clear
    ' Tipos de extintor en Listas!H, capacidades en Listas!I:M (misma fila del tipo)
    f = "=IF(ISNUMBER(MATCH($B$" & rTipo & ",Listas!$H:$H,0)),OFFSET(Listas!$I$1,MATCH($B$" & rTipo & ",Listas!$H:$H,0)-1,0,1," & _
        "COUNTA(OFFSET(Listas!$I$1,MATCH($B$" & rTipo & ",Listas!$H:$H,0)-1,0,1,5))),Listas!$AF$2)"
    With celda.Validation
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=f
        .IgnoreBlank = True
        .InCellDropdown = True
    End With
    If Err.Number <> 0 Then MsgBox "No se pudo crear la lista de capacidades: " & Err.Description, vbExclamation
    On Error GoTo 0
End Sub

' Reescribe las formulas de la descripcion para que revisen todos los equipos
Private Sub ActualizarDescripcion(ByVal ws As Worksheet, ByVal rA As Long, ByVal n As Long)
    Dim r As Long, k As Long, rd As Long, cc As String, nBlk As Long, nDer As Long
    nBlk = n
    If nBlk > POR_COLUMNA Then nBlk = POR_COLUMNA
    nDer = n - nBlk
    For k = 1 To nBlk
        If cc <> "" Then cc = cc & "&"
        cc = cc & "$B$" & (rA + FILAS_BLOQUE * (k - 1))
    Next k
    For k = 1 To nDer
        cc = cc & "&$F$" & (rA + FILAS_BLOQUE * (k - 1))
    Next k
    For r = rA To rA + FILAS_BLOQUE * nBlk + 4
        If UCase(Left(CStr(ws.Cells(r, 1).Value), 6)) = "DESCRI" Then rd = r: Exit For
    Next r
    If rd = 0 Then Exit Sub
    ws.Cells(rd + 1, 1).Formula = "=UPPER(IF(" & cc & "="""",""Por medio de la presente hacemos constar el ingreso de ""," & _
        "IF(ISNUMBER(SEARCH(""bioxido""," & cc & ")),Listas!$U$4,Listas!$U$3)&Listas!$AQ$2))"
    ws.Cells(rd + 5, 1).Formula = "=UPPER(IF(" & cc & "="""","""",Listas!$U$5))"
End Sub

' Ajusta la altura del bloque de DESCRIPCION (4 renglones combinados A:H) al largo del texto,
' incluidos los parrafos extra de Listas!U7:U36. Nunca baja de la altura original (4 x 44.1).
Public Sub AjustarDescripcionConstancia()
    Const BASE As Double = 44.1
    Dim ws As Worksheet, h As Worksheet, celda As Range, aux As Range
    Dim rd As Long, r As Long, c As Long, ancho As Double, alto As Double, por As Double

    On Error GoTo Fin
    Set ws = ThisWorkbook.Sheets("Constancia")
    Set h = ThisWorkbook.Sheets("Listas")
    For r = 10 To 80
        If UCase(Left(CStr(ws.Cells(r, 1).Value), 6)) = "DESCRI" Then rd = r: Exit For
    Next r
    If rd = 0 Then Exit Sub
    ws.Calculate
    Set celda = ws.Cells(rd + 1, 1)
    For c = 1 To 8
        ancho = ancho + ws.Columns(c).ColumnWidth
    Next c

    Set aux = h.Cells(1000, 30)          ' celda auxiliar libre (AD1000)
    h.Columns(30).ColumnWidth = ancho - 2
    aux.WrapText = True
    aux.Font.Name = celda.Font.Name
    aux.Font.Size = celda.Font.Size
    aux.VerticalAlignment = xlTop
    aux.Value = CStr(celda.Value)
    h.Rows(1000).AutoFit
    alto = h.Rows(1000).RowHeight + 8
    aux.ClearContents
    h.Rows(1000).AutoFit

    por = alto / 4
    If por < BASE Then por = BASE
    If por > 409 Then por = 409
    For r = rd + 1 To rd + 4
        If Abs(ws.Rows(r).RowHeight - por) > 0.5 Then ws.Rows(r).RowHeight = por
    Next r
Fin:
End Sub

' Ajusta la altura del renglon de RAZON SOCIAL (B8:C8, celdas combinadas) al
' tamano del nombre: si es largo se acomoda en varias lineas. Nunca baja de 23.
Public Sub AjustarRazonSocial()
    Const ALTURA_BASE As Double = 23
    Dim ws As Worksheet, h As Worksheet, celda As Range, aux As Range
    Dim ancho As Double, alto As Double

    On Error GoTo Fin
    Set ws = ThisWorkbook.Sheets("Constancia")
    Set h = ThisWorkbook.Sheets("Listas")
    Set celda = ws.Range("B8")
    ancho = ws.Columns(2).ColumnWidth + ws.Columns(3).ColumnWidth

    Set aux = h.Cells(1000, 30)          ' celda auxiliar libre (AD1000)
    h.Columns(30).ColumnWidth = ancho - 2
    aux.WrapText = True
    aux.Font.Name = celda.Font.Name
    aux.Font.Size = celda.Font.Size
    aux.VerticalAlignment = xlCenter
    aux.Value = CStr(celda.Value)
    h.Rows(1000).AutoFit
    alto = h.Rows(1000).RowHeight + 3
    aux.ClearContents
    h.Rows(1000).AutoFit

    If alto < ALTURA_BASE Then alto = ALTURA_BASE
    If alto > 120 Then alto = 120
    celda.MergeArea.WrapText = True
    celda.MergeArea.VerticalAlignment = xlCenter
    If Abs(ws.Rows(8).RowHeight - alto) > 0.5 Then ws.Rows(8).RowHeight = alto
Fin:
    AjustarDireccion
End Sub

' Ajusta la altura del renglon de DIRECCION FISCAL (B10:H10, celdas combinadas) al
' largo del domicilio: si es largo se acomoda en varias lineas. Nunca baja de 23.
Public Sub AjustarDireccion()
    Const ALTURA_BASE As Double = 23
    Dim ws As Worksheet, h As Worksheet, celda As Range, aux As Range
    Dim ancho As Double, alto As Double, c As Long

    On Error GoTo Fin
    Set ws = ThisWorkbook.Sheets("Constancia")
    Set h = ThisWorkbook.Sheets("Listas")
    ws.Calculate
    Set celda = ws.Range("B10")
    For c = 2 To 8
        ancho = ancho + ws.Columns(c).ColumnWidth
    Next c

    Set aux = h.Cells(1000, 30)          ' celda auxiliar libre (AD1000)
    h.Columns(30).ColumnWidth = ancho - 2
    aux.WrapText = True
    aux.Font.Name = celda.Font.Name
    aux.Font.Size = celda.Font.Size
    aux.VerticalAlignment = xlCenter
    aux.Value = CStr(celda.Value)
    h.Rows(1000).AutoFit
    alto = h.Rows(1000).RowHeight + 3
    aux.ClearContents
    h.Rows(1000).AutoFit

    If alto < ALTURA_BASE Then alto = ALTURA_BASE
    If alto > 120 Then alto = 120
    celda.MergeArea.WrapText = True
    celda.MergeArea.VerticalAlignment = xlCenter
    If Abs(ws.Rows(10).RowHeight - alto) > 0.5 Then ws.Rows(10).RowHeight = alto
Fin:
End Sub

' Borra el contenido aunque la celda este combinada (B8:C8, B12:H12, etc.)
Private Sub BorrarCelda(ByVal celda As Range)
    On Error Resume Next
    If celda.MergeCells Then
        celda.MergeArea.ClearContents
    Else
        celda.ClearContents
    End If
    On Error GoTo 0
End Sub

' Carpeta principal de los PDF (se pide la primera vez y se recuerda en Listas!Q2)
Private Function CarpetaConstancias() As String
    Dim wsL As Worksheet, ruta As String, fd As Object
    Set wsL = ThisWorkbook.Sheets("Listas")
    wsL.Range("Q1").Value = "Carpeta de constancias"
    ruta = Trim(CStr(wsL.Range("Q2").Value))

    On Error Resume Next
    If ruta <> "" Then
        If Dir(ruta, vbDirectory) = "" Then ruta = ""
    End If
    On Error GoTo 0

    If ruta = "" Then
        Set fd = Application.FileDialog(4)
        fd.Title = "Elige la carpeta donde se guardaran las constancias"
        If fd.Show = -1 Then ruta = fd.SelectedItems(1)
        If ruta <> "" Then wsL.Range("Q2").Value = ruta
    End If

    If Right(ruta, 1) = "\" Then ruta = Left(ruta, Len(ruta) - 1)
    CarpetaConstancias = ruta
End Function

' Para cambiar la carpeta: Alt+F8 > CambiarCarpetaConstancias
Sub CambiarCarpetaConstancias()
    ThisWorkbook.Sheets("Listas").Range("Q2").ClearContents
    Dim r As String
    r = CarpetaConstancias()
    If r <> "" Then MsgBox "Las constancias se guardaran en:" & vbCrLf & r, vbInformation
End Sub

Private Function NombreSeguro(ByVal t As String) As String
    Dim c As Variant
    For Each c In Array("\", "/", ":", "*", "?", """", "<", ">", "|")
        t = Replace(t, c, "")
    Next c
    NombreSeguro = Trim(t)
End Function

' Cuadro de la foto: el renglon (combinado) que esta justo debajo del titulo
' "FOTOGRAFIA DEL EQUIPO". Devuelve Nothing si no lo encuentra.
Private Function AreaFoto(ByVal ws As Worksheet) As Range
    Dim r As Long
    For r = 20 To 80
        If UCase(Trim(CStr(ws.Cells(r, 1).Value))) Like "FOTOGRAF* DEL EQUIPO" Then
            Set AreaFoto = ws.Cells(r + 1, 1).MergeArea
            Exit Function
        End If
    Next r
End Function

' Inserta fotos en el cuadro de evidencias (el cuadro gris debajo de FOTOGRAFIA DEL EQUIPO): abre el explorador de
' archivos y deja elegir UNA O VARIAS imagenes a la vez (Ctrl o Mayus para varias).
' Las fotos se acomodan una al lado de la otra, del mismo tamano de espacio, sin
' deformarse. Si ya habia fotos, las nuevas se agregan y todas se reacomodan.
' Para quitar una foto: seleccionala y presiona Supr; las demas se reacomodan al
' insertar de nuevo o al usar el macro AcomodarFotos.
Sub InsertarFoto()
    Dim ws As Worksheet, area As Range, rutas As Variant
    Dim i As Long, pic As Shape, nuevas As Long

    Set ws = ThisWorkbook.Sheets("Constancia")
    Set area = AreaFoto(ws)
    If area Is Nothing Then
        MsgBox "No encontre el cuadro de la foto (debajo del titulo FOTOGRAFIA DEL EQUIPO).", vbExclamation
        Exit Sub
    End If

    rutas = Application.GetOpenFilename( _
        "Imagenes (*.jpg;*.jpeg;*.png;*.bmp;*.gif),*.jpg;*.jpeg;*.png;*.bmp;*.gif", , _
        "Elige una o varias fotos del equipo", , True)
    If VarType(rutas) = vbBoolean Then Exit Sub

    On Error GoTo Fallo
    Application.ScreenUpdating = False
    For i = LBound(rutas) To UBound(rutas)
        Set pic = ws.Shapes.AddPicture(CStr(rutas(i)), msoFalse, msoTrue, _
                                       area.Left + area.Width + 10 * i, area.Top + 2, -1, -1)
        pic.LockAspectRatio = msoTrue
        pic.Name = "FotoEquipo_" & Format(Now, "hhmmss") & "_" & i
        pic.Placement = xlMove
        nuevas = nuevas + 1
    Next i
    AcomodarFotos
    Application.ScreenUpdating = True
    Exit Sub

Fallo:
    Application.ScreenUpdating = True
    MsgBox "No se pudo insertar la imagen:" & vbCrLf & Err.Description, vbExclamation
End Sub

' Acomoda todas las fotos del cuadro una al lado de la otra (en el orden de izquierda a derecha)
Sub AcomodarFotos()
    Dim ws As Worksheet, area As Range
    Dim fotos() As Shape, n As Long, i As Long, j As Long, tmp As Shape, s As Shape
    Dim slotW As Double, maxW As Double, maxH As Double, gap As Double

    Set ws = ThisWorkbook.Sheets("Constancia")
    Set area = AreaFoto(ws)
    If area Is Nothing Then Exit Sub
    gap = 6

    ReDim fotos(1 To 50)
    For Each s In ws.Shapes
        If s.Type = msoPicture Or s.Type = msoLinkedPicture Then
            If s.TopLeftCell.Row >= area.Row And s.TopLeftCell.Row < area.Row + area.Rows.Count And n < 50 Then
                n = n + 1
                Set fotos(n) = s
            End If
        End If
    Next s
    If n = 0 Then Exit Sub

    ' Ordena de izquierda a derecha
    For i = 1 To n - 1
        For j = i + 1 To n
            If fotos(j).Left < fotos(i).Left Then
                Set tmp = fotos(i): Set fotos(i) = fotos(j): Set fotos(j) = tmp
            End If
        Next j
    Next i

    slotW = area.Width / n
    maxW = slotW - 2 * gap
    maxH = area.Height - 2 * gap
    For i = 1 To n
        With fotos(i)
            .LockAspectRatio = msoTrue
            .Width = maxW
            If .Height > maxH Then .Height = maxH
            .Left = area.Left + (i - 1) * slotW + (slotW - .Width) / 2
            .Top = area.Top + (area.Height - .Height) / 2
            .Placement = xlMove
        End With
    Next i
End Sub

' Crea los botones de la hoja Constancia (columna J, fuera del area de impresion):
' "Imprimir / PDF y limpiar" y "Insertar foto". Se ejecuta solo al abrir el archivo
' y solo crea el que falte.
Sub CrearBotonConstancia()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("Constancia")
    CrearUnBoton ws, "btnImprimirConstancia", "Imprimir / PDF y limpiar", "ImprimirConstancia", ws.Range("J2")
    CrearUnBoton ws, "btnInsertarFoto", "Insertar foto", "InsertarFoto", ws.Range("J32")
End Sub

Private Sub CrearUnBoton(ByVal ws As Worksheet, ByVal nombre As String, ByVal texto As String, _
                         ByVal macro As String, ByVal donde As Range)
    Dim b As Object
    On Error Resume Next
    Set b = ws.Buttons(nombre)
    On Error GoTo 0
    If Not b Is Nothing Then Exit Sub
    Set b = ws.Buttons.Add(donde.Left, donde.Top, 160, 40)
    b.Name = nombre
    b.Caption = texto
    b.OnAction = macro
End Sub
