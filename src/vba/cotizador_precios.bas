Option Explicit

' =====================================================================
' v7 - MULTI-ANIO
'
' Este modulo reemplaza por completo el modulo donde tienes pegado
' "ActualizarPrecios" (borra todo el codigo viejo de ese modulo y pega
' este completo en su lugar). Incluye DOS macros:
'
'   1) AgregarColumnaAnio   <- NUEVA. Uso: una vez al año, cuando salgan
'      los precios nuevos. Abre el archivo "LISTA DE PRECIOS GENERALES",
'      y agrega automaticamente una columna de año nuevo en el bloque de
'      CADA cliente (en Hoja1 y Hoja2), copiando los precios del año
'      anterior como punto de partida (asi solo editas los que cambien).
'
'   2) ActualizarPrecios    <- Ya la conoces, se usa igual que antes
'      (boton en el Cotizador). Se actualizo para que ya NO asuma que
'      cada cliente tiene exactamente 2 columnas (año actual/anterior):
'      ahora lee cuantas columnas de año tiene cada cliente (las que
'      haya agregado "AgregarColumnaAnio" con el tiempo) y SIEMPRE usa,
'      para cada cliente y cada producto, el precio del año MAS
'      RECIENTE que tenga capturado. Si para un cliente no hay precio
'      en el año mas nuevo pero si en uno anterior, usa ese anterior.
'      Tambien se corrigio un detalle que traia desactualizado el rango
'      de los menus desplegables del Cotizador (cliente/descripcion/
'      identificador) despues de actualizar precios.
'
' IMPORTANTE - COMO SE LLEVA LA CUENTA DE CUANTAS COLUMNAS DE AÑO TIENE
' CADA CLIENTE:
' En la celda B2 de cada hoja de catalogo (Hoja1, Hoja2, etc.) se guarda
' un numero (por ejemplo 2, o 3 despues de agregar un año nuevo). NO
' BORRES esa celda. Si no existe (archivo viejo), el macro asume 2
' columnas por cliente (como ha sido siempre).
' =====================================================================


' =====================================================================
' 1) AGREGAR COLUMNA DE AÑO NUEVO
' =====================================================================
Sub AgregarColumnaAnio()
    Dim srcPath As Variant
    Dim wbSrc As Workbook
    Dim wsx As Worksheet

    srcPath = Application.GetOpenFilename( _
        "Archivos Excel (*.xlsx;*.xlsm),*.xlsx;*.xlsm", , _
        "Selecciona el archivo LISTA DE PRECIOS GENERALES donde se agregara el año nuevo")
    If srcPath = False Then Exit Sub

    Set wbSrc = Workbooks.Open(Filename:=srcPath, ReadOnly:=False, UpdateLinks:=0)

    ' ---- localizar TODAS las hojas de catalogo: cualquiera que tenga "IDENTIFICADOR" en col A ----
    Dim catSheets() As Worksheet, catHeaderRows() As Long
    Dim nCat As Long
    nCat = 0
    ReDim catSheets(1 To wbSrc.Worksheets.Count)
    ReDim catHeaderRows(1 To wbSrc.Worksheets.Count)

    Dim r As Long
    For Each wsx In wbSrc.Worksheets
        For r = 1 To 20
            If UCase(Trim(CStr(wsx.Cells(r, 1).Value))) = "IDENTIFICADOR" Then
                nCat = nCat + 1
                Set catSheets(nCat) = wsx
                catHeaderRows(nCat) = r
                Exit For
            End If
        Next r
    Next wsx

    If nCat = 0 Then
        MsgBox "No encontre ninguna hoja con el encabezado 'IDENTIFICADOR' (catalogo de productos) en ese archivo.", vbCritical
        wbSrc.Close False
        Exit Sub
    End If

    ' ---- detectar el año mas reciente que ya existe, para sugerir el siguiente ----
    Dim maxAnioActual As Long
    maxAnioActual = 0
    Dim iCat As Long
    For iCat = 1 To nCat
        Dim yy As Long
        yy = AnioMasRecienteEnHoja(catSheets(iCat), catHeaderRows(iCat))
        If yy > maxAnioActual Then maxAnioActual = yy
    Next iCat
    If maxAnioActual = 0 Then maxAnioActual = Year(Date) - 1

    Dim sugerido As Long
    sugerido = maxAnioActual + 1

    Dim respuesta As String
    respuesta = InputBox("Año mas reciente detectado actualmente en la base de datos: " & maxAnioActual & vbCrLf & vbCrLf & _
                          "¿Qué año nuevo quieres agregar?", "Agregar columna de año nuevo", CStr(sugerido))
    If Trim(respuesta) = "" Then
        wbSrc.Close False
        Exit Sub
    End If
    If Not IsNumeric(respuesta) Then
        MsgBox "Eso no es un año valido.", vbExclamation
        wbSrc.Close False
        Exit Sub
    End If
    Dim nuevoAnio As Long
    nuevoAnio = CLng(respuesta)

    Dim copiarPrecios As Boolean
    copiarPrecios = (MsgBox("¿Copiar los precios del año " & maxAnioActual & " como punto de partida para el año " & nuevoAnio & "?" & vbCrLf & vbCrLf & _
                            "(Despues solo tendrias que editar los precios de los clientes a los que les cambie el precio; los que no cambien ya quedan listos)", _
                            vbYesNo + vbQuestion, "Copiar precios del año anterior") = vbYes)

    Dim totalClientes As Long
    totalClientes = 0
    For iCat = 1 To nCat
        totalClientes = totalClientes + ContarClientesEnHoja(catSheets(iCat), catHeaderRows(iCat))
    Next iCat

    If MsgBox("Se va a agregar una columna del año " & nuevoAnio & " a " & totalClientes & " clientes en total, repartidos en " & nCat & " hoja(s)." & vbCrLf & vbCrLf & _
              "Esto modifica la estructura del archivo. Si no tienes un respaldo (copia) de este archivo, te recomiendo cancelar y hacer una copia primero." & vbCrLf & vbCrLf & _
              "¿Continuar?", vbYesNo + vbExclamation, "Confirmar") = vbNo Then
        wbSrc.Close False
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
    On Error GoTo ErrHandler

    Dim resumen As String
    resumen = ""
    For iCat = 1 To nCat
        Dim nAgregados As Long
        nAgregados = AgregarAnioEnHoja(catSheets(iCat), catHeaderRows(iCat), nuevoAnio, copiarPrecios)
        resumen = resumen & vbCrLf & "  - " & catSheets(iCat).Name & ": " & nAgregados & " clientes actualizados"
    Next iCat

    wbSrc.Close SaveChanges:=True

CleanExit:
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Columna del año " & nuevoAnio & " agregada correctamente." & resumen & vbCrLf & vbCrLf & _
           "Ya puedes abrir el archivo y editar los precios de " & nuevoAnio & " para los clientes que tengan un precio especial distinto al general." & vbCrLf & vbCrLf & _
           "Cuando termines, corre 'Actualizar Precios' en el Cotizador como siempre; ya va a usar automaticamente el año mas nuevo que tenga precio capturado.", _
           vbInformation, "Agregar columna de año"
    Exit Sub

ErrHandler:
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Ocurrio un error: " & Err.Description, vbCritical
    On Error Resume Next
    If Not wbSrc Is Nothing Then wbSrc.Close False
End Sub

Private Function ContarClientesEnHoja(ByVal ws As Worksheet, ByVal headerRow As Long) As Long
    Dim razonRow As Long
    razonRow = headerRow - 4
    Dim lastColRazon As Long
    lastColRazon = ws.Cells(razonRow, ws.Columns.Count).End(xlToLeft).Column
    Dim n As Long, col As Long
    n = 0
    For col = 2 To lastColRazon
        If Trim(CStr(ws.Cells(razonRow, col).Value)) <> "" Then n = n + 1
    Next col
    ContarClientesEnHoja = n
End Function

Private Function AnioMasRecienteEnHoja(ByVal ws As Worksheet, ByVal headerRow As Long) As Long
    Dim aniosRow As Long
    aniosRow = headerRow - 1
    Dim lastCol As Long
    lastCol = ws.Cells(aniosRow, ws.Columns.Count).End(xlToLeft).Column
    Dim maxY As Long
    maxY = 0
    Dim col As Long, y As Variant
    For col = 2 To lastCol
        y = ws.Cells(aniosRow, col).Value
        If IsNumeric(y) Then
            If CLng(y) > maxY Then maxY = CLng(y)
        End If
    Next col
    AnioMasRecienteEnHoja = maxY
End Function

' Inserta una columna nueva al inicio del bloque de CADA cliente de esta
' hoja (de derecha a izquierda, para no invalidar las posiciones de los
' clientes que faltan por procesar), le pone el año nuevo, y copia los
' precios del año anterior si se pidio. Al final actualiza el marcador
' de "cuantas columnas de año tiene cada cliente" en la celda B2.
Private Function AgregarAnioEnHoja(ByVal ws As Worksheet, ByVal headerRow As Long, ByVal nuevoAnio As Long, ByVal copiarPrecios As Boolean) As Long
    Dim razonRow As Long, rfcRow As Long, nombreRow As Long, aniosRow As Long
    razonRow = headerRow - 4
    rfcRow = headerRow - 3
    nombreRow = headerRow - 2
    aniosRow = headerRow - 1

    Dim lastColRazon As Long
    lastColRazon = ws.Cells(razonRow, ws.Columns.Count).End(xlToLeft).Column
    Dim lastProdRow As Long
    lastProdRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lastProdRow <= headerRow Then lastProdRow = headerRow

    ' recolectar las columnas donde empieza cada cliente (razonRow no vacio)
    Dim starts() As Long, n As Long, col As Long
    n = 0
    ReDim starts(1 To 1000)
    For col = 2 To lastColRazon
        If Trim(CStr(ws.Cells(razonRow, col).Value)) <> "" Then
            n = n + 1
            If n <= 1000 Then starts(n) = col
        End If
    Next col

    If n = 0 Then
        AgregarAnioEnHoja = 0
        Exit Function
    End If

    Dim i As Long
    For i = n To 1 Step -1
        Dim blockStart As Long
        blockStart = starts(i)

        Dim razonVal As String, rfcVal As String, nombreVal As String
        razonVal = CStr(ws.Cells(razonRow, blockStart).Value)
        rfcVal = CStr(ws.Cells(rfcRow, blockStart).Value)
        nombreVal = CStr(ws.Cells(nombreRow, blockStart).Value)

        ' 1) insertar columna nueva en blanco justo antes del bloque de este cliente
        ws.Columns(blockStart).Insert Shift:=xlToRight

        ' 2) copiar formato de la columna que era la mas reciente (quedo una posicion a la derecha)
        ws.Columns(blockStart + 1).Copy
        ws.Columns(blockStart).PasteSpecial Paste:=xlPasteFormats
        Application.CutCopyMode = False

        ' 3) poner los datos del cliente y el año nuevo en la columna nueva
        ws.Cells(razonRow, blockStart).Value = razonVal
        ws.Cells(rfcRow, blockStart).Value = rfcVal
        ws.Cells(nombreRow, blockStart).Value = nombreVal
        ws.Cells(aniosRow, blockStart).Value = nuevoAnio

        ' 4) quitar los datos de cliente duplicados que quedaron en la columna vieja
        '    (esa columna ya no es el inicio del bloque de este cliente, solo guarda
        '    su año y sus precios)
        ws.Cells(razonRow, blockStart + 1).Value = ""
        ws.Cells(rfcRow, blockStart + 1).Value = ""
        ws.Cells(nombreRow, blockStart + 1).Value = ""

        ' 5) copiar los precios del año anterior como punto de partida, si se pidio
        If copiarPrecios Then
            Dim pr As Long
            For pr = headerRow + 1 To lastProdRow
                ws.Cells(pr, blockStart).Value = ws.Cells(pr, blockStart + 1).Value
            Next pr
        End If
    Next i

    ' actualizar el marcador de "columnas de año por cliente" (fila 2, columna B)
    Dim anchoActual As Variant
    anchoActual = ws.Cells(2, 2).Value
    If Not IsNumeric(anchoActual) Then anchoActual = 2
    ws.Cells(2, 1).Value = "ANCHO_BLOQUE_POR_CLIENTE (no borrar):"
    ws.Cells(2, 2).Value = CLng(anchoActual) + 1

    AgregarAnioEnHoja = n
End Function


' =====================================================================
' 2) ACTUALIZAR PRECIOS (v7 - multi-año)
' =====================================================================
Sub ActualizarPrecios()
    Dim srcPath As Variant
    Dim wbSrc As Workbook, wbThis As Workbook
    Dim wsBP As Worksheet, wsListas As Worksheet, wsRev As Worksheet
    Dim wsx As Worksheet

    srcPath = Application.GetOpenFilename( _
        "Archivos Excel (*.xlsx;*.xlsm),*.xlsx;*.xlsm", , _
        "Selecciona el archivo LISTA DE PRECIOS GENERALES actualizado")
    If srcPath = False Then Exit Sub

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
    On Error GoTo ErrHandler

    Set wbThis = ThisWorkbook
    Set wbSrc = Workbooks.Open(Filename:=srcPath, ReadOnly:=True, UpdateLinks:=0)

    Dim catSheets() As Worksheet, catHeaderRows() As Long, catRep() As String, catNombres() As String
    Dim nCat As Long
    nCat = 0
    ReDim catSheets(1 To wbSrc.Worksheets.Count)
    ReDim catHeaderRows(1 To wbSrc.Worksheets.Count)
    ReDim catRep(1 To wbSrc.Worksheets.Count)
    ReDim catNombres(1 To wbSrc.Worksheets.Count)

    Dim r As Long
    For Each wsx In wbSrc.Worksheets
        For r = 1 To 20
            If UCase(Trim(CStr(wsx.Cells(r, 1).Value))) = "IDENTIFICADOR" Then
                nCat = nCat + 1
                Set catSheets(nCat) = wsx
                catHeaderRows(nCat) = r
                catNombres(nCat) = wsx.Name
                catRep(nCat) = ExtraerNombreEntreParentesis(CStr(wsx.Cells(1, 1).Value))
                If catRep(nCat) = "" Then catRep(nCat) = wsx.Name
                Exit For
            End If
        Next r
    Next wsx

    If nCat = 0 Then
        MsgBox "No encontre ninguna hoja con el encabezado 'IDENTIFICADOR' (catalogo de productos) en ese archivo.", vbCritical
        wbSrc.Close False
        GoTo CleanExit
    End If

    Set wsBP = wbThis.Sheets("Base de Precios")
    Set wsListas = wbThis.Sheets("Listas")
    On Error Resume Next
    Set wsRev = wbThis.Sheets("Revision Manual")
    On Error GoTo ErrHandler

    wsBP.Range("A2:G" & wsBP.Rows.Count).ClearContents
    wsListas.Range("A2:H" & wsListas.Rows.Count).ClearContents
    If Not wsRev Is Nothing Then wsRev.Range("A2:E" & wsRev.Rows.Count).ClearContents

    Dim clientesDict As Object, clienteOrigenDict As Object
    Dim rfcDict As Object, nombreComDict As Object
    Dim productosDict As Object, identDict As Object
    Set clientesDict = CreateObject("Scripting.Dictionary")
    Set clienteOrigenDict = CreateObject("Scripting.Dictionary")
    Set rfcDict = CreateObject("Scripting.Dictionary")
    Set nombreComDict = CreateObject("Scripting.Dictionary")
    Set productosDict = CreateObject("Scripting.Dictionary")
    Set identDict = CreateObject("Scripting.Dictionary")

    Dim MAXOUT As Long
    MAXOUT = 400000
    Dim outA() As Variant, outB() As Variant, outC() As Variant
    Dim outD() As Variant, outE() As Variant, outF() As Variant, outG() As Variant
    ReDim outA(1 To MAXOUT): ReDim outB(1 To MAXOUT): ReDim outC(1 To MAXOUT)
    ReDim outD(1 To MAXOUT): ReDim outE(1 To MAXOUT): ReDim outF(1 To MAXOUT): ReDim outG(1 To MAXOUT)
    Dim nOut As Long
    nOut = 0

    Dim MAXREV As Long
    MAXREV = 20000
    Dim revA() As Variant, revB() As Variant, revD() As Variant, revE() As Variant
    ReDim revA(1 To MAXREV): ReDim revB(1 To MAXREV): ReDim revD(1 To MAXREV): ReDim revE(1 To MAXREV)
    Dim nRev As Long
    nRev = 0

    Dim iCat As Long
    For iCat = 1 To nCat
        ProcesarHojaCatalogo catSheets(iCat), catHeaderRows(iCat), catRep(iCat), _
            clientesDict, clienteOrigenDict, rfcDict, nombreComDict, _
            productosDict, identDict, _
            outA, outB, outC, outD, outE, outF, outG, nOut, MAXOUT, _
            revA, revB, revD, revE, nRev, MAXREV
    Next iCat

    wbSrc.Close SaveChanges:=False
    Set wbSrc = Nothing

    If nOut > 0 Then
        Dim bpArr() As Variant
        ReDim bpArr(1 To nOut, 1 To 7)
        Dim i As Long
        For i = 1 To nOut
            bpArr(i, 1) = outA(i)
            bpArr(i, 2) = outB(i)
            bpArr(i, 3) = outC(i)
            bpArr(i, 4) = outD(i)
            bpArr(i, 5) = outE(i)
            bpArr(i, 6) = outA(i) & "|" & outG(i)
            bpArr(i, 7) = outG(i)
        Next i
        wsBP.Range(wsBP.Cells(2, 1), wsBP.Cells(1 + nOut, 7)).Value = bpArr
    End If

    If nRev > 0 And Not wsRev Is Nothing Then
        Dim revArr() As Variant
        ReDim revArr(1 To nRev, 1 To 5)
        Dim j As Long
        For j = 1 To nRev
            revArr(j, 1) = revA(j)
            revArr(j, 2) = revB(j)
            revArr(j, 3) = ""
            revArr(j, 4) = revD(j)
            revArr(j, 5) = revE(j)
        Next j
        wsRev.Range(wsRev.Cells(2, 1), wsRev.Cells(1 + nRev, 5)).Value = revArr
    End If

    wsListas.Cells(1, 1).Value = "Clientes"
    wsListas.Cells(1, 2).Value = "Productos"
    wsListas.Cells(1, 3).Value = "Tipos"
    wsListas.Cells(1, 4).Value = "Identificador"
    wsListas.Cells(1, 5).Value = "Producto (por Identificador)"
    wsListas.Cells(1, 6).Value = "RFC"
    wsListas.Cells(1, 7).Value = "Nombre Comercial"
    wsListas.Cells(1, 8).Value = "Origen"

    Dim nClientesUnicos As Long, nProductosUnicos As Long, nIdent As Long
    nClientesUnicos = clientesDict.Count
    nProductosUnicos = productosDict.Count
    nIdent = identDict.Count

    Dim nFilasListas As Long
    nFilasListas = nClientesUnicos
    If nProductosUnicos > nFilasListas Then nFilasListas = nProductosUnicos
    If nIdent > nFilasListas Then nFilasListas = nIdent
    If nFilasListas < 1 Then nFilasListas = 1

    Dim listasArr() As Variant
    ReDim listasArr(1 To nFilasListas, 1 To 8)

    Dim k As Variant, idx As Long

    idx = 0
    For Each k In clientesDict.Keys
        idx = idx + 1
        listasArr(idx, 1) = k
        listasArr(idx, 6) = rfcDict(k)
        listasArr(idx, 7) = nombreComDict(k)
        listasArr(idx, 8) = clienteOrigenDict(k)
    Next k

    idx = 0
    For Each k In productosDict.Keys
        idx = idx + 1
        listasArr(idx, 2) = k
    Next k

    If nFilasListas >= 1 Then listasArr(1, 3) = "General/Nuevo"

    idx = 0
    For Each k In identDict.Keys
        idx = idx + 1
        listasArr(idx, 4) = k
        listasArr(idx, 5) = identDict(k)
    Next k

    wsListas.Range(wsListas.Cells(2, 1), wsListas.Cells(1 + nFilasListas, 8)).Value = listasArr

    ' ---- actualizar los rangos de los menus desplegables del Cotizador ----
    ' (cliente en C9, descripcion en B15:B27, identificador en J15:J27)
    On Error Resume Next
    Dim wsCot As Worksheet
    Set wsCot = wbThis.Sheets("Cotizador")
    If Not wsCot Is Nothing Then
        wsCot.Range("C9").Validation.Modify Type:=xlValidateList, Formula1:= _
            "=Listas!$A$2:$A$" & (nClientesUnicos + 1)
        wsCot.Range("B15:B27").Validation.Modify Type:=xlValidateList, Formula1:= _
            "=Listas!$B$2:$B$" & (nProductosUnicos + 1)
        wsCot.Range("J15:J27").Validation.Modify Type:=xlValidateList, Formula1:= _
            "=Listas!$D$2:$D$" & (nIdent + 1)
    End If
    On Error GoTo ErrHandler

CleanExit:
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    If nOut > 0 Then
        Dim resumenHojas As String
        Dim iR As Long
        resumenHojas = ""
        For iR = 1 To nCat
            resumenHojas = resumenHojas & vbCrLf & "  - " & catNombres(iR) & " (" & catRep(iR) & ")"
        Next iR
        MsgBox "Base de Precios reconstruida desde LISTA DE PRECIOS GENERALES." & vbCrLf & _
               "Hojas leidas:" & resumenHojas & vbCrLf & _
               "Combinaciones cliente-producto con precio: " & nOut & vbCrLf & _
               "Clientes: " & nClientesUnicos & "   Productos: " & nProductosUnicos & vbCrLf & _
               "Casos para revisar a mano: " & nRev, _
               vbInformation, "Actualizar Precios"
    End If
    Exit Sub

ErrHandler:
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Ocurrio un error: " & Err.Description, vbCritical
    On Error Resume Next
    If Not wbSrc Is Nothing Then wbSrc.Close False
End Sub

' Procesa una hoja de catalogo (Hoja1, Hoja2, etc.): lee TODA la hoja de
' un jalon a un arreglo en memoria. Ya NO asume que cada cliente tiene
' exactamente 2 columnas de año: lee cuantas columnas de año tiene cada
' cliente del marcador en la celda B2 (lo mantiene "AgregarColumnaAnio";
' si no existe, por compatibilidad con archivos viejos asume 2). Para
' cada cliente y producto, usa el precio del año MAS RECIENTE que tenga
' capturado (de entre todas sus columnas de año); si ninguna columna de
' año tiene precio, usa el precio base del catalogo.
Private Sub ProcesarHojaCatalogo(ByVal wsSrc As Worksheet, ByVal headerRow As Long, ByVal rep As String, _
    ByVal clientesDict As Object, ByVal clienteOrigenDict As Object, _
    ByVal rfcDict As Object, ByVal nombreComDict As Object, _
    ByVal productosDict As Object, ByVal identDict As Object, _
    ByRef outA() As Variant, ByRef outB() As Variant, ByRef outC() As Variant, _
    ByRef outD() As Variant, ByRef outE() As Variant, ByRef outF() As Variant, ByRef outG() As Variant, _
    ByRef nOut As Long, ByVal MAXOUT As Long, _
    ByRef revA() As Variant, ByRef revB() As Variant, ByRef revD() As Variant, ByRef revE() As Variant, _
    ByRef nRev As Long, ByVal MAXREV As Long)

    Dim razonRow As Long, rfcRow As Long, nombreRow As Long, aniosRow As Long
    razonRow = headerRow - 4
    rfcRow = headerRow - 3
    nombreRow = headerRow - 2
    aniosRow = headerRow - 1

    ' cuantas columnas de año tiene cada cliente en esta hoja (ver AgregarColumnaAnio)
    Dim anchoBloque As Long
    If IsNumeric(wsSrc.Cells(2, 2).Value) Then
        anchoBloque = CLng(wsSrc.Cells(2, 2).Value)
    Else
        anchoBloque = 2
    End If
    If anchoBloque < 1 Then anchoBloque = 1

    Dim lastColRazon As Long, lastProdRow As Long
    lastColRazon = wsSrc.Cells(razonRow, wsSrc.Columns.Count).End(xlToLeft).Column
    lastProdRow = wsSrc.Cells(wsSrc.Rows.Count, 1).End(xlUp).Row
    If lastProdRow <= headerRow Then lastProdRow = headerRow

    ' el ultimo cliente ocupa columnas [lastColRazon, lastColRazon+anchoBloque-1]
    Dim lastCol As Long
    lastCol = lastColRazon + anchoBloque - 1

    Dim dat As Variant
    dat = wsSrc.Range(wsSrc.Cells(1, 1), wsSrc.Cells(lastProdRow, lastCol)).Value

    Dim nClientes As Long
    nClientes = 0
    Dim clColStart() As Long, clRazon() As String, clRFC() As String, clNombreCom() As String, clEsDueño() As Boolean
    ReDim clColStart(1 To 1000): ReDim clRazon(1 To 1000)
    ReDim clRFC(1 To 1000): ReDim clNombreCom(1 To 1000): ReDim clEsDueño(1 To 1000)

    Dim startCol As Long, col As Long
    startCol = 0
    For col = 2 To lastColRazon
        If Trim(CStr(dat(razonRow, col))) <> "" Then
            startCol = col
            Exit For
        End If
    Next col
    If startCol = 0 Then startCol = 4

    col = startCol
    Do While col <= lastColRazon
        Dim razonVal As String
        razonVal = Trim(CStr(dat(razonRow, col)))
        If razonVal <> "" Then
            nClientes = nClientes + 1
            If nClientes <= 1000 Then
                clColStart(nClientes) = col
                clRazon(nClientes) = razonVal
                clRFC(nClientes) = Trim(CStr(dat(rfcRow, col)))
                Dim nomVal As String
                nomVal = Trim(CStr(dat(nombreRow, col)))
                If nomVal = "" Then nomVal = razonVal
                clNombreCom(nClientes) = nomVal

                If Not clientesDict.Exists(razonVal) Then
                    clientesDict.Add razonVal, True
                    clienteOrigenDict.Add razonVal, rep
                    rfcDict.Add razonVal, clRFC(nClientes)
                    nombreComDict.Add razonVal, clNombreCom(nClientes)
                    clEsDueño(nClientes) = True
                Else
                    clEsDueño(nClientes) = (clienteOrigenDict(razonVal) = rep)
                End If
            End If

            col = col + anchoBloque
        Else
            col = col + 1
        End If
    Loop

    ' año base: el mas reciente visto en toda la hoja (para cuando no hay precio de cliente)
    Dim baseYear As Long
    baseYear = 0
    Dim ci As Long, cc As Long, yv As Variant
    For ci = 1 To nClientes
        For cc = 0 To anchoBloque - 1
            yv = dat(aniosRow, clColStart(ci) + cc)
            If IsNumeric(yv) Then
                If CLng(yv) > baseYear Then baseYear = CLng(yv)
            End If
        Next cc
    Next ci
    If baseYear = 0 Then baseYear = Year(Date)

    Dim pRow As Long
    Dim ident As String, descProd As String
    Dim rawBase As Variant

    For pRow = headerRow + 1 To lastProdRow
        ident = Trim(CStr(dat(pRow, 1)))
        descProd = Trim(CStr(dat(pRow, 2)))
        If ident <> "" Or descProd <> "" Then
            If Not productosDict.Exists(descProd) Then productosDict.Add descProd, True
            If ident <> "" And Not identDict.Exists(ident) Then identDict.Add ident, descProd

            rawBase = dat(pRow, 3)

            For ci = 1 To nClientes
                If clEsDueño(ci) Then

                    ' entre todas las columnas de año de este cliente, usar la de año
                    ' MAS RECIENTE que SI tenga un precio capturado
                    Dim mejorAnio As Long, mejorVal As Variant
                    mejorAnio = -1
                    mejorVal = Empty
                    Dim huboAlgoNoNumerico As Boolean, rawNoNumerico As Variant
                    huboAlgoNoNumerico = False

                    For cc = 0 To anchoBloque - 1
                        Dim colYear As Variant, rawV As Variant, parsedVal As Variant
                        colYear = dat(aniosRow, clColStart(ci) + cc)
                        rawV = dat(pRow, clColStart(ci) + cc)
                        If Not IsBlankOrEmpty(rawV) Then
                            If IsNumeric(colYear) And TryParsePrice(rawV, parsedVal) Then
                                If CLng(colYear) > mejorAnio Then
                                    mejorAnio = CLng(colYear)
                                    mejorVal = parsedVal
                                End If
                            Else
                                huboAlgoNoNumerico = True
                                rawNoNumerico = rawV
                            End If
                        End If
                    Next cc

                    Dim val As Variant, anio As Variant, origenVal As String
                    val = Empty: anio = Empty: origenVal = ""

                    If mejorAnio >= 0 Then
                        val = mejorVal
                        anio = mejorAnio
                        origenVal = "Cliente"
                    ElseIf Not IsBlankOrEmpty(rawBase) Then
                        Dim baseVal As Variant
                        If TryParsePrice(rawBase, baseVal) Then
                            val = baseVal
                            anio = baseYear
                            origenVal = "Base"
                        End If
                    End If

                    If Not IsEmpty(val) Then
                        If nOut < MAXOUT Then
                            nOut = nOut + 1
                            outA(nOut) = clRazon(ci)
                            outB(nOut) = descProd
                            outC(nOut) = val
                            outD(nOut) = anio
                            outE(nOut) = origenVal
                            outG(nOut) = ident
                        End If
                    ElseIf huboAlgoNoNumerico Then
                        If nRev < MAXREV Then
                            nRev = nRev + 1
                            revA(nRev) = clRazon(ci)
                            revB(nRev) = descProd
                            revD(nRev) = "No se pudo leer como numero"
                            revE(nRev) = rawNoNumerico
                        End If
                    End If
                End If
            Next ci
        End If
    Next pRow
End Sub

Private Function ExtraerNombreEntreParentesis(ByVal titulo As String) As String
    Dim pOpen As Long, pClose As Long
    pClose = InStrRev(titulo, ")")
    If pClose = 0 Then
        ExtraerNombreEntreParentesis = ""
        Exit Function
    End If
    pOpen = InStrRev(titulo, "(", pClose)
    If pOpen = 0 Then
        ExtraerNombreEntreParentesis = ""
        Exit Function
    End If
    ExtraerNombreEntreParentesis = Trim(Mid(titulo, pOpen + 1, pClose - pOpen - 1))
End Function

Private Function IsBlankOrEmpty(v As Variant) As Boolean
    If IsEmpty(v) Then
        IsBlankOrEmpty = True
    ElseIf VarType(v) = vbString Then
        IsBlankOrEmpty = (Trim(v) = "")
    Else
        IsBlankOrEmpty = False
    End If
End Function

Private Function TryParsePrice(raw As Variant, ByRef outVal As Variant) As Boolean
    outVal = Empty
    If IsBlankOrEmpty(raw) Then
        TryParsePrice = False
        Exit Function
    End If

    Select Case VarType(raw)
        Case vbDouble, vbSingle, vbInteger, vbLong, vbCurrency, vbByte
            outVal = CDbl(raw)
            TryParsePrice = True
            Exit Function
    End Select

    Dim s As String
    s = Trim(CStr(raw))
    If Left(s, 1) = "'" Then s = Mid(s, 2)
    s = Trim(s)
    s = Replace(s, ",", "")

    TryParsePrice = ParseDecimalPuntoFijo(s, outVal)
End Function

Private Function ParseDecimalPuntoFijo(ByVal s As String, ByRef outVal As Variant) As Boolean
    outVal = Empty
    If s = "" Then
        ParseDecimalPuntoFijo = False
        Exit Function
    End If

    Dim neg As Boolean
    neg = False
    If Left(s, 1) = "-" Then
        neg = True
        s = Mid(s, 2)
    ElseIf Left(s, 1) = "+" Then
        s = Mid(s, 2)
    End If

    Dim dotPos As Long
    dotPos = InStr(s, ".")
    Dim intPart As String, decPart As String
    If dotPos > 0 Then
        intPart = Left(s, dotPos - 1)
        decPart = Mid(s, dotPos + 1)
        If InStr(decPart, ".") > 0 Then
            ParseDecimalPuntoFijo = False
            Exit Function
        End If
    Else
        intPart = s
        decPart = ""
    End If

    If intPart = "" And decPart = "" Then
        ParseDecimalPuntoFijo = False
        Exit Function
    End If

    If Not SoloDigitos(intPart) Or Not SoloDigitos(decPart) Then
        ParseDecimalPuntoFijo = False
        Exit Function
    End If

    Dim intValue As Double, decValue As Double
    If intPart = "" Then
        intValue = 0
    Else
        intValue = CDbl(intPart)
    End If
    If decPart = "" Then
        decValue = 0
    Else
        decValue = CDbl(decPart) / (10 ^ Len(decPart))
    End If

    outVal = intValue + decValue
    If neg Then outVal = -outVal
    ParseDecimalPuntoFijo = True
End Function

Private Function SoloDigitos(ByVal s As String) As Boolean
    If s = "" Then
        SoloDigitos = True
        Exit Function
    End If
    Dim i As Long, code As Integer
    For i = 1 To Len(s)
        code = Asc(Mid(s, i, 1))
        If code < 48 Or code > 57 Then
            SoloDigitos = False
            Exit Function
        End If
    Next i
    SoloDigitos = True
End Function
