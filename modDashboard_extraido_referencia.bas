Attribute VB_Name = "modDashboard"
Option Explicit

'================================================================
'  DASHBOARD MANTENIMIENTO - Macro Final Validada
'  Hoja datos: WWK01_02  (o IW37N si no existe WWK01_02)
'    Col G (7)  = Revision     (ej: 2026WK27, 2026WK28)
'    Col J (10) = Area
'    Col O (15) = Especialidad
'    Col W (23) = HH
'  Headers en fila 4, datos desde fila 5
'  Escribe resultado completo en hoja LIBRO desde la fila 1
'================================================================

' ---------- Utilidades de color ----------
Private Function HEX2RGB(h As String) As Long
    Dim rr As Long, gg As Long, bb As Long
    rr = CLng("&H" & Mid(h, 1, 2))
    gg = CLng("&H" & Mid(h, 3, 2))
    bb = CLng("&H" & Mid(h, 5, 2))
    HEX2RGB = RGB(rr, gg, bb)
End Function

' ---------- Buscar texto en arreglo ----------
Private Function FindPos(arr() As String, target As String) As Long
    Dim k As Long
    FindPos = -1
    For k = 0 To UBound(arr)
        If arr(k) = target Then
            FindPos = k
            Exit Function
        End If
    Next k
End Function

' ---------- Ordenar arreglo alfabeticamente ----------
Private Function SortAsc(src As Variant) As String()
    Dim n As Long
    n = UBound(src) - LBound(src) + 1
    Dim out() As String
    ReDim out(n - 1)
    Dim idx As Long
    For idx = 0 To n - 1
        out(idx) = CStr(src(LBound(src) + idx))
    Next idx
    Dim a As Long, b As Long, hold As String
    For a = 0 To n - 2
        For b = 0 To n - 2 - a
            If out(b) > out(b + 1) Then
                hold = out(b)
                out(b) = out(b + 1)
                out(b + 1) = hold
            End If
        Next b
    Next a
    SortAsc = out
End Function

' ---------- Longitud de barra segura (nunca negativa) ----------
Private Function BarLen(valor As Double, maximo As Double, escala As Long) As Long
    Dim res As Long
    If maximo <= 0 Then
        BarLen = 0
        Exit Function
    End If
    res = CLng(Int((valor / maximo) * escala))
    If res < 0 Then res = 0
    If res > escala Then res = escala
    BarLen = res
End Function

' ---------- Pintar fondo de un rango de celdas en una fila ----------
Private Sub Fondo(ws As Worksheet, fila As Long, colIni As Long, colFin As Long, colorHex As String)
    Dim colVal As Long
    colVal = HEX2RGB(colorHex)
    Dim cc As Long
    For cc = colIni To colFin
        ws.Cells(fila, cc).Interior.Color = colVal
    Next cc
End Sub

' ---------- Escribir y formatear una celda ----------
Private Sub Celda(ws As Worksheet, fila As Long, colu As Long, texto As Variant, _
                  negrita As Boolean, tamano As Long, colorTexto As String, _
                  colorFondo As String, alinear As String)
    Dim cel As Range
    Set cel = ws.Cells(fila, colu)
    cel.value = texto
    cel.Font.Name = "Calibri"
    cel.Font.bold = negrita
    cel.Font.Size = tamano
    cel.Font.Color = HEX2RGB(colorTexto)
    cel.Interior.Color = HEX2RGB(colorFondo)
    If alinear = "L" Then
        cel.HorizontalAlignment = xlHAlignLeft
    ElseIf alinear = "R" Then
        cel.HorizontalAlignment = xlHAlignRight
    Else
        cel.HorizontalAlignment = xlHAlignCenter
    End If
    cel.VerticalAlignment = xlVAlignCenter
End Sub

' ---------- Combinar celdas en una fila ----------
Private Sub Combinar(ws As Worksheet, fila As Long, colIni As Long, colFin As Long)
    On Error Resume Next
    ws.Range(ws.Cells(fila, colIni), ws.Cells(fila, colFin)).Merge
    On Error GoTo 0
End Sub

' ---------- Tarjeta KPI (2 filas: valor grande + etiqueta) ----------
Private Sub TarjetaKPI(ws As Worksheet, fila As Long, colIni As Long, colFin As Long, _
                       etiqueta As String, valor As String, colorFondo As String)
    Dim colVal As Long
    colVal = HEX2RGB(colorFondo)
    Dim cc As Long
    For cc = colIni To colFin
        ws.Cells(fila, cc).Interior.Color = colVal
        ws.Cells(fila + 1, cc).Interior.Color = colVal
    Next cc
    Call Combinar(ws, fila, colIni, colFin)
    Call Combinar(ws, fila + 1, colIni, colFin)
    With ws.Cells(fila, colIni)
        .value = valor
        .Font.Name = "Calibri"
        .Font.bold = True
        .Font.Size = 14
        .Font.Color = HEX2RGB("FFFFFF")
        .HorizontalAlignment = xlHAlignCenter
        .VerticalAlignment = xlVAlignCenter
    End With
    With ws.Cells(fila + 1, colIni)
        .value = etiqueta
        .Font.Name = "Calibri"
        .Font.italic = True
        .Font.Size = 9
        .Font.Color = HEX2RGB("D6EAF8")
        .HorizontalAlignment = xlHAlignCenter
        .VerticalAlignment = xlVAlignCenter
    End With
End Sub


'================================================================
'  MACRO PRINCIPAL
'================================================================
Sub ActualizarDashboard()

    ' --------- Declaracion de TODAS las variables al inicio ---------
    Dim wsDatos As Worksheet
    Dim wsLibro As Worksheet

    Dim diccSemanas As Object
    Dim diccAreas   As Object
    Dim diccEspec   As Object

    Dim listaSemanas() As String
    Dim listaAreas()   As String
    Dim listaEspec()   As String

    Dim matrizArea()  As Double   ' [area][semana]
    Dim matrizEspec() As Double   ' [espec][semana]
    Dim totalPorArea()  As Double
    Dim totalPorSemana() As Double
    Dim totalPorEspec()  As Double

    Dim nombreEspec(5) As String
    Dim colorEspec(5)  As String
    Dim colorSemana(5) As String

    Dim filaUltima As Long
    Dim filaActual As Long
    Dim filaTmp    As Long
    Dim totalFilas As Long

    Dim cIdx As Long
    Dim idxA As Long
    Dim idxS As Long
    Dim idxE As Long
    Dim idxRow As Long
    Dim idxEi  As Long
    Dim aPos As Long, bPos As Long

    Dim numSemanas As Long
    Dim numAreas   As Long
    Dim numEspec   As Long
    Dim numFilas   As Long

    Dim baseCol  As Long
    Dim colCursor As Long
    Dim anchoTarjeta As Long
    Dim colBarra As Long

    Dim txtRevision As String
    Dim txtArea     As String
    Dim txtEspec    As String
    Dim valorHH     As Double

    Dim sumaTotal   As Double
    Dim maxAreaVal  As Double
    Dim maxEspecVal As Double

    Dim etiquetaEspec As String
    Dim colorValor As String
    Dim colorDelta As String
    Dim textoDelta As String
    Dim textoPorc  As String
    Dim valS1 As Double, valS2 As Double, diferencia As Double

    Dim colorFila As String
    Dim longBarra1 As Long, longBarra2 As Long
    Dim textoBarra As String

    Dim tituloPrincipal As String
    Dim subtitulo As String
    Dim piePagina As String

    Dim hold As Double
    Dim holdTxt As String
    Dim k As Long

    ' --------- Variables SECCION 6 (Matriz Area x Especialidad por semana) ---------
    Dim matrizAE() As Double
    Dim idxAE As Long
    Dim valorMatriz As Double
    Dim colorCeldaMat As String
    Dim filaInicioMatriz As Long
    Dim numAreasMatriz As Long
    Dim totalFilaMatriz As Double
    Dim totalColMatriz() As Double
    Dim etiquetaEspecCorta As String

    ' --------- Variables SECCION 7 (Criticidad, Estrategia, Top criticas) ---------
    Dim diccCrit As Object
    Dim diccPlan As Object
    Dim listaCrit() As String
    Dim listaPlan() As String
    Dim totalPorCrit() As Double
    Dim totalPorPlan() As Double
    Dim numCrit As Long
    Dim numPlan As Long
    Dim idxC As Long
    Dim idxP As Long
    Dim txtCrit As String
    Dim txtPlan As String
    Dim colorCrit As String
    Dim maxPlanVal As Double
    Dim longBarraPlan As Long
    Dim sumaCrit As Double
    Dim sumaPlan As Double

    Dim topHH(9) As Double
    Dim topOT(9) As String
    Dim topArea(9) As String
    Dim topEsp(9) As String
    Dim topTipo(9) As String
    Dim topDesc(9) As String
    Dim numTop As Long
    Dim insertPos As Long
    Dim moveIdx As Long
    Dim candHH As Double
    Dim candOT As String
    Dim candArea As String
    Dim candEsp As String
    Dim candTipo As String
    Dim candDesc As String

    ' --------- Colores del tema ---------
    Const COL_FONDO    As String = "1C2833"
    Const COL_PANEL    As String = "212F3D"
    Const COL_PANEL2   As String = "1A252F"
    Const COL_HEADER   As String = "1A5276"
    Const COL_AZUL     As String = "2E86C1"
    Const COL_ROJO     As String = "E74C3C"
    Const COL_VERDE    As String = "27AE60"
    Const COL_AMBAR    As String = "F39C12"
    Const COL_MORADO   As String = "8E44AD"
    Const COL_TEAL     As String = "16A085"
    Const COL_BLANCO   As String = "FFFFFF"
    Const COL_DORADO   As String = "F1C40F"
    Const COL_GRIS     As String = "AEB6BF"

    ' --------- Columnas y filas fijas en hoja de datos ---------
    Const COL_REVISION As Long = 7    ' G
    Const COL_AREA     As Long = 10   ' J
    Const COL_ESPEC    As Long = 15   ' O
    Const COL_HH       As Long = 23   ' W
    Const FILA_DATOS_INICIO As Long = 5
    Const COL_PLAN  As Long = 8    ' H - Plan / Estrategia
    Const COL_OT    As Long = 12   ' L - OT
    Const COL_CRIT  As Long = 13   ' M - Criticidad
    Const COL_DESC  As Long = 16   ' P - Descripcion Actividad
    Const COL_TIPO  As Long = 19   ' S - Tipo de actividad

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False

    ' --------- Localizar hoja de datos ---------
    Set wsDatos = Nothing
    On Error Resume Next
    Set wsDatos = ThisWorkbook.Worksheets("WWK01_02")
    On Error GoTo 0
    If wsDatos Is Nothing Then
        On Error Resume Next
        Set wsDatos = ThisWorkbook.Worksheets("IW37N")
        On Error GoTo 0
    End If
    If wsDatos Is Nothing Then
        MsgBox "No se encontro la hoja WWK01_02 ni IW37N en este libro.", vbCritical, "Error"
        GoTo Salida
    End If

    ' --------- Localizar hoja LIBRO ---------
    Set wsLibro = Nothing
    On Error Resume Next
    Set wsLibro = ThisWorkbook.Worksheets("LIBRO")
    On Error GoTo 0
    If wsLibro Is Nothing Then
        MsgBox "No se encontro la hoja LIBRO en este libro.", vbCritical, "Error"
        GoTo Salida
    End If

    ' --------- Determinar ultima fila con datos ---------
    filaUltima = wsDatos.Cells(wsDatos.Rows.Count, COL_AREA).End(xlUp).Row
    If filaUltima < FILA_DATOS_INICIO Then
        MsgBox "No hay datos en la hoja " & wsDatos.Name & " (columna J vacia).", vbExclamation
        GoTo Salida
    End If

    '================================================================
    ' PASO 1 - Identificar semanas, areas y especialidades unicas
    '================================================================
    Set diccSemanas = CreateObject("Scripting.Dictionary")
    Set diccAreas = CreateObject("Scripting.Dictionary")
    Set diccEspec = CreateObject("Scripting.Dictionary")
    Set diccCrit = CreateObject("Scripting.Dictionary")
    Set diccPlan = CreateObject("Scripting.Dictionary")
    numTop = 0

    For filaActual = FILA_DATOS_INICIO To filaUltima
        txtRevision = Trim(CStr(wsDatos.Cells(filaActual, COL_REVISION).value))
        txtArea = Trim(CStr(wsDatos.Cells(filaActual, COL_AREA).value))
        txtEspec = Trim(CStr(wsDatos.Cells(filaActual, COL_ESPEC).value))

        If txtRevision <> "" And txtRevision <> "False" And _
           txtArea <> "" And txtArea <> "False" And _
           txtEspec <> "" And txtEspec <> "False" Then
            If IsNumeric(wsDatos.Cells(filaActual, COL_HH).value) Then
                valorHH = CDbl(wsDatos.Cells(filaActual, COL_HH).value)
                If valorHH > 0 Then
                    If Not diccSemanas.Exists(txtRevision) Then diccSemanas.Add txtRevision, txtRevision
                    If Not diccAreas.Exists(txtArea) Then diccAreas.Add txtArea, txtArea
                    If Not diccEspec.Exists(txtEspec) Then diccEspec.Add txtEspec, txtEspec

                    ' --- Criticidad ---
                    txtCrit = Trim(CStr(wsDatos.Cells(filaActual, COL_CRIT).value))
                    If txtCrit = "" Or txtCrit = "False" Then txtCrit = "Sin clasificar"
                    If Not diccCrit.Exists(txtCrit) Then diccCrit.Add txtCrit, txtCrit

                    ' --- Plan / Estrategia ---
                    txtPlan = Trim(CStr(wsDatos.Cells(filaActual, COL_PLAN).value))
                    If txtPlan = "" Or txtPlan = "False" Then txtPlan = "Sin definir"
                    If Not diccPlan.Exists(txtPlan) Then diccPlan.Add txtPlan, txtPlan
                End If
            End If
        End If
    Next filaActual

    If diccSemanas.Count = 0 Then
        MsgBox "No se encontraron registros validos en " & wsDatos.Name & "." & Chr(10) & _
               "Verifica que las columnas G (Revision), J (Area), O (Especialidad) y W (HH) tengan datos.", vbExclamation
        GoTo Salida
    End If

    listaSemanas = SortAsc(diccSemanas.keys)
    listaAreas = SortAsc(diccAreas.keys)
    listaEspec = SortAsc(diccEspec.keys)
    listaCrit = SortAsc(diccCrit.keys)
    listaPlan = SortAsc(diccPlan.keys)

    numSemanas = UBound(listaSemanas) + 1
    numAreas = UBound(listaAreas) + 1
    numEspec = UBound(listaEspec) + 1
    numCrit = UBound(listaCrit) + 1
    numPlan = UBound(listaPlan) + 1

    '================================================================
    ' PASO 2 - Construir matrices de HH (area x semana) y (espec x semana)
    '================================================================
    ReDim matrizArea(numAreas - 1, numSemanas - 1)
    ReDim matrizEspec(numEspec - 1, numSemanas - 1)
    ReDim matrizAE(numAreas - 1, numEspec - 1, numSemanas - 1)
    ReDim totalPorCrit(numCrit - 1)
    ReDim totalPorPlan(numPlan - 1)

    For filaActual = FILA_DATOS_INICIO To filaUltima
        txtRevision = Trim(CStr(wsDatos.Cells(filaActual, COL_REVISION).value))
        txtArea = Trim(CStr(wsDatos.Cells(filaActual, COL_AREA).value))
        txtEspec = Trim(CStr(wsDatos.Cells(filaActual, COL_ESPEC).value))

        If txtRevision <> "" And txtRevision <> "False" And _
           txtArea <> "" And txtArea <> "False" And _
           txtEspec <> "" And txtEspec <> "False" Then
            If IsNumeric(wsDatos.Cells(filaActual, COL_HH).value) Then
                valorHH = CDbl(wsDatos.Cells(filaActual, COL_HH).value)
                If valorHH > 0 Then
                    idxA = FindPos(listaAreas, txtArea)
                    idxS = FindPos(listaSemanas, txtRevision)
                    idxE = FindPos(listaEspec, txtEspec)
                    If idxA >= 0 And idxS >= 0 Then
                        matrizArea(idxA, idxS) = matrizArea(idxA, idxS) + valorHH
                    End If
                    If idxE >= 0 And idxS >= 0 Then
                        matrizEspec(idxE, idxS) = matrizEspec(idxE, idxS) + valorHH
                    End If
                    If idxA >= 0 And idxE >= 0 And idxS >= 0 Then
                        matrizAE(idxA, idxE, idxS) = matrizAE(idxA, idxE, idxS) + valorHH
                    End If

                    ' --- Acumular Criticidad ---
                    txtCrit = Trim(CStr(wsDatos.Cells(filaActual, COL_CRIT).value))
                    If txtCrit = "" Or txtCrit = "False" Then txtCrit = "Sin clasificar"
                    idxC = FindPos(listaCrit, txtCrit)
                    If idxC >= 0 Then totalPorCrit(idxC) = totalPorCrit(idxC) + valorHH

                    ' --- Acumular Plan/Estrategia ---
                    txtPlan = Trim(CStr(wsDatos.Cells(filaActual, COL_PLAN).value))
                    If txtPlan = "" Or txtPlan = "False" Then txtPlan = "Sin definir"
                    idxP = FindPos(listaPlan, txtPlan)
                    If idxP >= 0 Then totalPorPlan(idxP) = totalPorPlan(idxP) + valorHH

                    ' --- Top 10 actividades criticas (Criticidad = A) ---
                    If txtCrit = "A" Then
                        candHH = valorHH
                        candOT = Trim(CStr(wsDatos.Cells(filaActual, COL_OT).value))
                        candArea = txtArea
                        candEsp = txtEspec
                        candTipo = Trim(CStr(wsDatos.Cells(filaActual, COL_TIPO).value))
                        candDesc = Trim(CStr(wsDatos.Cells(filaActual, COL_DESC).value))

                        If numTop < 10 Then
                            ' Insertar ordenado descendente
                            insertPos = numTop
                            For moveIdx = numTop - 1 To 0 Step -1
                                If topHH(moveIdx) < candHH Then
                                    topHH(moveIdx + 1) = topHH(moveIdx)
                                    topOT(moveIdx + 1) = topOT(moveIdx)
                                    topArea(moveIdx + 1) = topArea(moveIdx)
                                    topEsp(moveIdx + 1) = topEsp(moveIdx)
                                    topTipo(moveIdx + 1) = topTipo(moveIdx)
                                    topDesc(moveIdx + 1) = topDesc(moveIdx)
                                    insertPos = moveIdx
                                Else
                                    Exit For
                                End If
                            Next moveIdx
                            topHH(insertPos) = candHH
                            topOT(insertPos) = candOT
                            topArea(insertPos) = candArea
                            topEsp(insertPos) = candEsp
                            topTipo(insertPos) = candTipo
                            topDesc(insertPos) = candDesc
                            numTop = numTop + 1
                        ElseIf candHH > topHH(9) Then
                            insertPos = 9
                            For moveIdx = 8 To 0 Step -1
                                If topHH(moveIdx) < candHH Then
                                    topHH(moveIdx + 1) = topHH(moveIdx)
                                    topOT(moveIdx + 1) = topOT(moveIdx)
                                    topArea(moveIdx + 1) = topArea(moveIdx)
                                    topEsp(moveIdx + 1) = topEsp(moveIdx)
                                    topTipo(moveIdx + 1) = topTipo(moveIdx)
                                    topDesc(moveIdx + 1) = topDesc(moveIdx)
                                    insertPos = moveIdx
                                Else
                                    Exit For
                                End If
                            Next moveIdx
                            topHH(insertPos) = candHH
                            topOT(insertPos) = candOT
                            topArea(insertPos) = candArea
                            topEsp(insertPos) = candEsp
                            topTipo(insertPos) = candTipo
                            topDesc(insertPos) = candDesc
                        End If
                    End If
                End If
            End If
        End If
    Next filaActual

    '================================================================
    ' PASO 3 - Calcular totales
    '================================================================
    ReDim totalPorArea(numAreas - 1)
    ReDim totalPorSemana(numSemanas - 1)
    ReDim totalPorEspec(numEspec - 1)

    For idxA = 0 To numAreas - 1
        For idxS = 0 To numSemanas - 1
            totalPorArea(idxA) = totalPorArea(idxA) + matrizArea(idxA, idxS)
            totalPorSemana(idxS) = totalPorSemana(idxS) + matrizArea(idxA, idxS)
        Next idxS
    Next idxA

    For idxE = 0 To numEspec - 1
        For idxS = 0 To numSemanas - 1
            totalPorEspec(idxE) = totalPorEspec(idxE) + matrizEspec(idxE, idxS)
        Next idxS
    Next idxE

    ' Ordenar areas de mayor a menor HH total (burbuja simple)
    For aPos = 0 To numAreas - 2
        For bPos = 0 To numAreas - 2 - aPos
            If totalPorArea(bPos) < totalPorArea(bPos + 1) Then
                hold = totalPorArea(bPos)
                totalPorArea(bPos) = totalPorArea(bPos + 1)
                totalPorArea(bPos + 1) = hold

                holdTxt = listaAreas(bPos)
                listaAreas(bPos) = listaAreas(bPos + 1)
                listaAreas(bPos + 1) = holdTxt

                For k = 0 To numSemanas - 1
                    hold = matrizArea(bPos, k)
                    matrizArea(bPos, k) = matrizArea(bPos + 1, k)
                    matrizArea(bPos + 1, k) = hold
                Next k
            End If
        Next bPos
    Next aPos

    sumaTotal = 0
    For idxS = 0 To numSemanas - 1
        sumaTotal = sumaTotal + totalPorSemana(idxS)
    Next idxS

    maxAreaVal = 1
    If totalPorArea(0) > 1 Then maxAreaVal = totalPorArea(0)

    maxEspecVal = 1
    For idxE = 0 To numEspec - 1
        If totalPorEspec(idxE) > maxEspecVal Then maxEspecVal = totalPorEspec(idxE)
    Next idxE

    sumaCrit = 0
    For idxC = 0 To numCrit - 1
        sumaCrit = sumaCrit + totalPorCrit(idxC)
    Next idxC

    sumaPlan = 0
    maxPlanVal = 1
    For idxP = 0 To numPlan - 1
        sumaPlan = sumaPlan + totalPorPlan(idxP)
        If totalPorPlan(idxP) > maxPlanVal Then maxPlanVal = totalPorPlan(idxP)
    Next idxP

    ' Ordenar Criticidad desc por HH (burbuja simple, max 10 elementos tipicos)
    For aPos = 0 To numCrit - 2
        For bPos = 0 To numCrit - 2 - aPos
            If totalPorCrit(bPos) < totalPorCrit(bPos + 1) Then
                hold = totalPorCrit(bPos)
                totalPorCrit(bPos) = totalPorCrit(bPos + 1)
                totalPorCrit(bPos + 1) = hold
                holdTxt = listaCrit(bPos)
                listaCrit(bPos) = listaCrit(bPos + 1)
                listaCrit(bPos + 1) = holdTxt
            End If
        Next bPos
    Next aPos

    ' Ordenar Plan/Estrategia desc por HH
    For aPos = 0 To numPlan - 2
        For bPos = 0 To numPlan - 2 - aPos
            If totalPorPlan(bPos) < totalPorPlan(bPos + 1) Then
                hold = totalPorPlan(bPos)
                totalPorPlan(bPos) = totalPorPlan(bPos + 1)
                totalPorPlan(bPos + 1) = hold
                holdTxt = listaPlan(bPos)
                listaPlan(bPos) = listaPlan(bPos + 1)
                listaPlan(bPos + 1) = holdTxt
            End If
        Next bPos
    Next aPos

    '================================================================
    ' PASO 4 - Limpiar hoja LIBRO completa
    '================================================================
    totalFilas = 220

    On Error Resume Next
    wsLibro.Range(wsLibro.Cells(1, 1), wsLibro.Cells(totalFilas, 20)).UnMerge
    wsLibro.Range(wsLibro.Cells(1, 1), wsLibro.Cells(totalFilas, 20)).ClearContents
    wsLibro.Range(wsLibro.Cells(1, 1), wsLibro.Cells(totalFilas, 20)).ClearFormats
    On Error GoTo 0

    wsLibro.Columns("A").ColumnWidth = 2
    wsLibro.Columns("B").ColumnWidth = 18
    wsLibro.Columns("C").ColumnWidth = 13
    wsLibro.Columns("D").ColumnWidth = 13
    wsLibro.Columns("E").ColumnWidth = 13
    wsLibro.Columns("F").ColumnWidth = 13
    wsLibro.Columns("G").ColumnWidth = 13
    wsLibro.Columns("H").ColumnWidth = 13
    wsLibro.Columns("I").ColumnWidth = 13
    wsLibro.Columns("J").ColumnWidth = 13
    wsLibro.Columns("K").ColumnWidth = 13
    wsLibro.Columns("L").ColumnWidth = 2
    wsLibro.Cells.Font.Name = "Calibri"

    For filaTmp = 1 To totalFilas
        wsLibro.Rows(filaTmp).RowHeight = 18
        Call Fondo(wsLibro, filaTmp, 1, 12, COL_FONDO)
    Next filaTmp

    wsLibro.Activate
    ActiveWindow.DisplayGridlines = False

    ' Paletas auxiliares
    colorSemana(0) = COL_AZUL: colorSemana(1) = COL_ROJO: colorSemana(2) = COL_VERDE
    colorSemana(3) = COL_AMBAR: colorSemana(4) = COL_MORADO: colorSemana(5) = COL_TEAL

    nombreEspec(0) = "CNF - Confiab."
    nombreEspec(1) = "ELE - Electrica"
    nombreEspec(2) = "EXT - Externos"
    nombreEspec(3) = "LIF - Izaje"
    nombreEspec(4) = "LUB - Lubricac."
    nombreEspec(5) = "MEC - Mecanica"

    colorEspec(0) = COL_MORADO: colorEspec(1) = COL_AZUL: colorEspec(2) = COL_GRIS
    colorEspec(3) = COL_TEAL: colorEspec(4) = COL_AMBAR: colorEspec(5) = COL_ROJO

    filaActual = 1

    '================================================================
    ' SECCION 1 - Banner titulo
    '================================================================
    wsLibro.Rows(1).RowHeight = 8
    wsLibro.Rows(2).RowHeight = 30
    wsLibro.Rows(3).RowHeight = 20
    wsLibro.Rows(4).RowHeight = 8
    Call Fondo(wsLibro, 1, 1, 12, COL_HEADER)
    Call Fondo(wsLibro, 2, 1, 12, COL_HEADER)
    Call Fondo(wsLibro, 3, 1, 12, COL_HEADER)
    Call Fondo(wsLibro, 4, 1, 12, COL_HEADER)

    tituloPrincipal = "DASHBOARD MANTENIMIENTO  --  " & Join(listaSemanas, " | ")
    Call Celda(wsLibro, 2, 2, tituloPrincipal, True, 16, COL_BLANCO, COL_HEADER, "L")
    Call Combinar(wsLibro, 2, 2, 11)

    subtitulo = "Total HH: " & Format(sumaTotal, "#,##0") & "   |   Semanas: " & numSemanas & _
                "   |   Areas: " & numAreas & "   |   Actualizado: " & Format(Now(), "DD/MM/YYYY HH:MM")
    Call Celda(wsLibro, 3, 2, subtitulo, False, 9, COL_DORADO, COL_HEADER, "L")
    Call Combinar(wsLibro, 3, 2, 11)

    filaActual = 5

    '================================================================
    ' SECCION 2 - Tarjetas KPI (una por semana)
    '================================================================
    wsLibro.Rows(filaActual).RowHeight = 36
    wsLibro.Rows(filaActual + 1).RowHeight = 20
    wsLibro.Rows(filaActual + 2).RowHeight = 10

    If numSemanas = 1 Then
        anchoTarjeta = 10
    ElseIf numSemanas = 2 Then
        anchoTarjeta = 5
    ElseIf numSemanas = 3 Then
        anchoTarjeta = 3
    Else
        anchoTarjeta = 2
    End If

    colCursor = 2
    For idxS = 0 To numSemanas - 1
        If colCursor + anchoTarjeta - 1 <= 11 Then
            Call TarjetaKPI(wsLibro, filaActual, colCursor, colCursor + anchoTarjeta - 1, _
                            listaSemanas(idxS), Format(totalPorSemana(idxS), "#,##0") & " HH", _
                            colorSemana(idxS Mod 6))
        End If
        colCursor = colCursor + anchoTarjeta + 1
        If colCursor > 10 Then Exit For
    Next idxS
    filaActual = filaActual + 3

    '================================================================
    ' SECCION 3 - Tabla HH por Area | Tabla HH por Especialidad
    '================================================================
    wsLibro.Rows(filaActual).RowHeight = 20
    Call Celda(wsLibro, filaActual, 2, ">> HH POR AREA", True, 11, COL_DORADO, COL_FONDO, "L")
    Call Celda(wsLibro, filaActual, 7, ">> HH POR ESPECIALIDAD", True, 11, COL_DORADO, COL_FONDO, "L")
    filaActual = filaActual + 1

    wsLibro.Rows(filaActual).RowHeight = 18
    Call Fondo(wsLibro, filaActual, 1, 12, COL_HEADER)
    Call Celda(wsLibro, filaActual, 2, "AREA", True, 9, COL_BLANCO, COL_HEADER, "L")
    Call Celda(wsLibro, filaActual, 3, "HH TOTAL", True, 9, COL_DORADO, COL_HEADER, "C")
    Call Celda(wsLibro, filaActual, 4, "%", True, 9, COL_DORADO, COL_HEADER, "C")
    Call Celda(wsLibro, filaActual, 5, "BARRA", True, 9, COL_BLANCO, COL_HEADER, "C")
    Call Combinar(wsLibro, filaActual, 5, 6)
    Call Celda(wsLibro, filaActual, 7, "ESPECIALIDAD", True, 9, COL_BLANCO, COL_HEADER, "L")
    Call Celda(wsLibro, filaActual, 8, "HH TOTAL", True, 9, COL_DORADO, COL_HEADER, "C")
    Call Celda(wsLibro, filaActual, 9, "%", True, 9, COL_DORADO, COL_HEADER, "C")
    Call Celda(wsLibro, filaActual, 10, "BARRA", True, 9, COL_BLANCO, COL_HEADER, "C")
    Call Combinar(wsLibro, filaActual, 10, 11)
    filaActual = filaActual + 1

    numFilas = numAreas
    If numEspec > numFilas Then numFilas = numEspec

    For idxRow = 0 To numFilas - 1
        wsLibro.Rows(filaActual).RowHeight = 17
        If idxRow Mod 2 = 0 Then
            colorFila = COL_PANEL
        Else
            colorFila = COL_PANEL2
        End If
        Call Fondo(wsLibro, filaActual, 1, 12, colorFila)

        ' --- Columna Areas ---
        If idxRow <= numAreas - 1 Then
            Dim valorArea As Double
            Dim porcArea As Double
            valorArea = totalPorArea(idxRow)
            porcArea = 0
            If sumaTotal > 0 Then porcArea = valorArea / sumaTotal * 100

            If valorArea > 200 Then
                colorValor = COL_ROJO
            ElseIf valorArea > 100 Then
                colorValor = COL_AMBAR
            Else
                colorValor = COL_BLANCO
            End If

            Call Celda(wsLibro, filaActual, 2, listaAreas(idxRow), False, 9, COL_BLANCO, colorFila, "L")
            Call Celda(wsLibro, filaActual, 3, Format(valorArea, "0.0"), (valorArea > 150), 9, colorValor, colorFila, "C")
            Call Celda(wsLibro, filaActual, 4, Format(porcArea, "0.0") & "%", False, 9, COL_GRIS, colorFila, "C")

            longBarra1 = BarLen(valorArea, maxAreaVal, 10)
            textoBarra = String(longBarra1, ChrW(9608)) & String(10 - longBarra1, ChrW(9617))
            wsLibro.Cells(filaActual, 5).value = textoBarra
            wsLibro.Cells(filaActual, 5).Font.Color = HEX2RGB(colorValor)
            wsLibro.Cells(filaActual, 5).Interior.Color = HEX2RGB(colorFila)
            wsLibro.Cells(filaActual, 5).Font.Size = 8
            Call Combinar(wsLibro, filaActual, 5, 6)
        End If

        ' --- Columna Especialidades ---
        If idxRow <= numEspec - 1 Then
            etiquetaEspec = listaEspec(idxRow)
            For idxEi = 0 To 5
                If Left(nombreEspec(idxEi), 3) = listaEspec(idxRow) Then
                    etiquetaEspec = nombreEspec(idxEi)
                    Exit For
                End If
            Next idxEi

            Dim valorEspec As Double
            Dim porcEspec As Double
            valorEspec = totalPorEspec(idxRow)
            porcEspec = 0
            If sumaTotal > 0 Then porcEspec = valorEspec / sumaTotal * 100

            Call Celda(wsLibro, filaActual, 7, etiquetaEspec, False, 9, COL_BLANCO, colorFila, "L")
            Call Celda(wsLibro, filaActual, 8, Format(valorEspec, "0.0"), (valorEspec > 500), 9, colorEspec(idxRow Mod 6), colorFila, "C")
            Call Celda(wsLibro, filaActual, 9, Format(porcEspec, "0.0") & "%", False, 9, COL_GRIS, colorFila, "C")

            longBarra2 = BarLen(valorEspec, maxEspecVal, 10)
            textoBarra = String(longBarra2, ChrW(9608)) & String(10 - longBarra2, ChrW(9617))
            wsLibro.Cells(filaActual, 10).value = textoBarra
            wsLibro.Cells(filaActual, 10).Font.Color = HEX2RGB(colorEspec(idxRow Mod 6))
            wsLibro.Cells(filaActual, 10).Interior.Color = HEX2RGB(colorFila)
            wsLibro.Cells(filaActual, 10).Font.Size = 8
            Call Combinar(wsLibro, filaActual, 10, 11)
        End If

        filaActual = filaActual + 1
    Next idxRow

    ' Fila de totales seccion 3
    wsLibro.Rows(filaActual).RowHeight = 20
    Call Fondo(wsLibro, filaActual, 1, 12, COL_HEADER)
    Call Celda(wsLibro, filaActual, 2, "TOTAL", True, 10, COL_DORADO, COL_HEADER, "L")
    Call Celda(wsLibro, filaActual, 3, Format(sumaTotal, "0.0"), True, 10, COL_DORADO, COL_HEADER, "C")
    Call Celda(wsLibro, filaActual, 4, "100%", True, 10, COL_DORADO, COL_HEADER, "C")
    Call Celda(wsLibro, filaActual, 7, "TOTAL", True, 10, COL_DORADO, COL_HEADER, "L")
    Call Celda(wsLibro, filaActual, 8, Format(sumaTotal, "0.0"), True, 10, COL_DORADO, COL_HEADER, "C")
    Call Celda(wsLibro, filaActual, 9, "100%", True, 10, COL_DORADO, COL_HEADER, "C")
    filaActual = filaActual + 1

    '================================================================
    ' SECCION 4 - Comparativo HH por Area entre semanas
    '================================================================
    wsLibro.Rows(filaActual).RowHeight = 10
    filaActual = filaActual + 1

    wsLibro.Rows(filaActual).RowHeight = 20
    Call Celda(wsLibro, filaActual, 2, ">> COMPARATIVO HH POR AREA Y SEMANA", True, 11, COL_DORADO, COL_FONDO, "L")
    Call Combinar(wsLibro, filaActual, 2, 11)
    filaActual = filaActual + 1

    wsLibro.Rows(filaActual).RowHeight = 18
    Call Fondo(wsLibro, filaActual, 1, 12, COL_HEADER)
    Call Celda(wsLibro, filaActual, 2, "AREA", True, 9, COL_BLANCO, COL_HEADER, "L")

    baseCol = 3
    For idxS = 0 To numSemanas - 1
        Call Celda(wsLibro, filaActual, baseCol + idxS, listaSemanas(idxS), True, 9, COL_DORADO, COL_HEADER, "C")
    Next idxS

    If numSemanas >= 2 Then
        Call Celda(wsLibro, filaActual, baseCol + numSemanas, "DELTA HH", True, 9, COL_DORADO, COL_HEADER, "C")
        Call Celda(wsLibro, filaActual, baseCol + numSemanas + 1, "D%", True, 9, COL_DORADO, COL_HEADER, "C")
    End If

    If numSemanas >= 2 Then
        colBarra = baseCol + numSemanas + 2
    Else
        colBarra = baseCol + numSemanas
    End If
    If colBarra <= 11 Then
        Call Celda(wsLibro, filaActual, colBarra, "BARRA", True, 9, COL_BLANCO, COL_HEADER, "C")
    End If
    filaActual = filaActual + 1

    For idxA = 0 To numAreas - 1
        wsLibro.Rows(filaActual).RowHeight = 17
        If idxA Mod 2 = 0 Then
            colorFila = COL_PANEL
        Else
            colorFila = COL_PANEL2
        End If
        Call Fondo(wsLibro, filaActual, 1, 12, colorFila)
        Call Celda(wsLibro, filaActual, 2, listaAreas(idxA), False, 9, COL_BLANCO, colorFila, "L")

        valS1 = 0
        valS2 = 0
        For idxS = 0 To numSemanas - 1
            Dim valorCelda As Double
            valorCelda = matrizArea(idxA, idxS)
            If idxS = 0 Then valS1 = valorCelda
            If idxS = 1 Then valS2 = valorCelda

            If valorCelda > 150 Then
                colorValor = COL_ROJO
            ElseIf valorCelda > 80 Then
                colorValor = COL_AMBAR
            ElseIf valorCelda > 0 Then
                colorValor = COL_BLANCO
            Else
                colorValor = COL_GRIS
            End If

            If valorCelda > 0 Then
                Call Celda(wsLibro, filaActual, baseCol + idxS, Format(valorCelda, "0.0"), (valorCelda > 100), 9, colorValor, colorFila, "C")
            Else
                Call Celda(wsLibro, filaActual, baseCol + idxS, "-", False, 9, colorValor, colorFila, "C")
            End If
        Next idxS

        If numSemanas >= 2 Then
            diferencia = valS2 - valS1
            If diferencia > 0 Then
                textoDelta = "+" & Format(diferencia, "0.0")
                colorDelta = COL_ROJO
            ElseIf diferencia < 0 Then
                textoDelta = Format(diferencia, "0.0")
                colorDelta = COL_VERDE
            Else
                textoDelta = "-"
                colorDelta = COL_GRIS
            End If

            If valS1 > 0 Then
                textoPorc = Format((diferencia / valS1) * 100, "+0.0;-0.0;0") & "%"
            ElseIf valS2 > 0 Then
                textoPorc = "+100%"
            Else
                textoPorc = "-"
            End If

            Call Celda(wsLibro, filaActual, baseCol + numSemanas, textoDelta, (Abs(diferencia) > 20), 9, colorDelta, colorFila, "C")
            Call Celda(wsLibro, filaActual, baseCol + numSemanas + 1, textoPorc, False, 9, colorDelta, colorFila, "C")
        End If

        If colBarra <= 11 Then
            longBarra1 = BarLen(valS1, maxAreaVal, 8)
            longBarra2 = 0
            If numSemanas >= 2 Then longBarra2 = BarLen(valS2, maxAreaVal, 8)
            textoBarra = String(longBarra1, ChrW(9608)) & String(longBarra2, ChrW(9618))
            wsLibro.Cells(filaActual, colBarra).value = textoBarra
            wsLibro.Cells(filaActual, colBarra).Font.Color = HEX2RGB(COL_AZUL)
            wsLibro.Cells(filaActual, colBarra).Interior.Color = HEX2RGB(colorFila)
            wsLibro.Cells(filaActual, colBarra).Font.Size = 8
        End If

        filaActual = filaActual + 1
    Next idxA

    ' Total comparativo
    wsLibro.Rows(filaActual).RowHeight = 20
    Call Fondo(wsLibro, filaActual, 1, 12, COL_HEADER)
    Call Celda(wsLibro, filaActual, 2, "TOTAL", True, 10, COL_DORADO, COL_HEADER, "L")
    For idxS = 0 To numSemanas - 1
        Call Celda(wsLibro, filaActual, baseCol + idxS, Format(totalPorSemana(idxS), "0.0"), True, 10, COL_DORADO, COL_HEADER, "C")
    Next idxS
    If numSemanas >= 2 Then
        Dim deltaTotal As Double
        Dim textoDeltaTotal As String
        Dim colorDeltaTotal As String
        deltaTotal = totalPorSemana(1) - totalPorSemana(0)
        If deltaTotal >= 0 Then
            textoDeltaTotal = "+" & Format(deltaTotal, "0.0")
        Else
            textoDeltaTotal = Format(deltaTotal, "0.0")
        End If
        If deltaTotal > 0 Then
            colorDeltaTotal = COL_ROJO
        Else
            colorDeltaTotal = COL_VERDE
        End If
        Call Celda(wsLibro, filaActual, baseCol + numSemanas, textoDeltaTotal, True, 10, colorDeltaTotal, COL_HEADER, "C")

        Dim textoPorcTotal As String
        If totalPorSemana(0) > 0 Then
            textoPorcTotal = Format((deltaTotal / totalPorSemana(0)) * 100, "+0.0;-0.0") & "%"
        Else
            textoPorcTotal = "-"
        End If
        Call Celda(wsLibro, filaActual, baseCol + numSemanas + 1, textoPorcTotal, True, 10, colorDeltaTotal, COL_HEADER, "C")
    End If
    filaActual = filaActual + 1

    '================================================================
    ' SECCION 5 - HH por Especialidad y Semana
    '================================================================
    wsLibro.Rows(filaActual).RowHeight = 10
    filaActual = filaActual + 1

    wsLibro.Rows(filaActual).RowHeight = 20
    Call Celda(wsLibro, filaActual, 2, ">> HH POR ESPECIALIDAD Y SEMANA", True, 11, COL_DORADO, COL_FONDO, "L")
    Call Combinar(wsLibro, filaActual, 2, 11)
    filaActual = filaActual + 1

    wsLibro.Rows(filaActual).RowHeight = 18
    Call Fondo(wsLibro, filaActual, 1, 12, COL_HEADER)
    Call Celda(wsLibro, filaActual, 2, "ESPECIALIDAD", True, 9, COL_BLANCO, COL_HEADER, "L")
    For idxS = 0 To numSemanas - 1
        Call Celda(wsLibro, filaActual, baseCol + idxS, listaSemanas(idxS), True, 9, COL_DORADO, COL_HEADER, "C")
    Next idxS
    If numSemanas >= 2 Then
        Call Celda(wsLibro, filaActual, baseCol + numSemanas, "DELTA HH", True, 9, COL_DORADO, COL_HEADER, "C")
        Call Celda(wsLibro, filaActual, baseCol + numSemanas + 1, "D%", True, 9, COL_DORADO, COL_HEADER, "C")
    End If
    filaActual = filaActual + 1

    For idxE = 0 To numEspec - 1
        wsLibro.Rows(filaActual).RowHeight = 17
        If idxE Mod 2 = 0 Then
            colorFila = COL_PANEL
        Else
            colorFila = COL_PANEL2
        End If
        Call Fondo(wsLibro, filaActual, 1, 12, colorFila)

        etiquetaEspec = listaEspec(idxE)
        For idxEi = 0 To 5
            If Left(nombreEspec(idxEi), 3) = listaEspec(idxE) Then
                etiquetaEspec = nombreEspec(idxEi)
                Exit For
            End If
        Next idxEi
        Call Celda(wsLibro, filaActual, 2, etiquetaEspec, False, 9, COL_BLANCO, colorFila, "L")

        valS1 = 0
        valS2 = 0
        For idxS = 0 To numSemanas - 1
            Dim valorEC As Double
            valorEC = matrizEspec(idxE, idxS)
            If idxS = 0 Then valS1 = valorEC
            If idxS = 1 Then valS2 = valorEC
            If valorEC > 0 Then
                Call Celda(wsLibro, filaActual, baseCol + idxS, Format(valorEC, "0.0"), (valorEC > 400), 9, colorEspec(idxE Mod 6), colorFila, "C")
            Else
                Call Celda(wsLibro, filaActual, baseCol + idxS, "-", False, 9, COL_GRIS, colorFila, "C")
            End If
        Next idxS

        If numSemanas >= 2 Then
            diferencia = valS2 - valS1
            If diferencia > 0 Then
                textoDelta = "+" & Format(diferencia, "0.0")
                colorDelta = COL_ROJO
            ElseIf diferencia < 0 Then
                textoDelta = Format(diferencia, "0.0")
                colorDelta = COL_VERDE
            Else
                textoDelta = "-"
                colorDelta = COL_GRIS
            End If

            If valS1 > 0 Then
                textoPorc = Format((diferencia / valS1) * 100, "+0.0;-0.0") & "%"
            ElseIf valS2 > 0 Then
                textoPorc = "+100%"
            Else
                textoPorc = "-"
            End If

            Call Celda(wsLibro, filaActual, baseCol + numSemanas, textoDelta, False, 9, colorDelta, colorFila, "C")
            Call Celda(wsLibro, filaActual, baseCol + numSemanas + 1, textoPorc, False, 9, colorDelta, colorFila, "C")
        End If

        filaActual = filaActual + 1
    Next idxE

    ' Total especialidades
    wsLibro.Rows(filaActual).RowHeight = 20
    Call Fondo(wsLibro, filaActual, 1, 12, COL_HEADER)
    Call Celda(wsLibro, filaActual, 2, "TOTAL", True, 10, COL_DORADO, COL_HEADER, "L")
    For idxS = 0 To numSemanas - 1
        Call Celda(wsLibro, filaActual, baseCol + idxS, Format(totalPorSemana(idxS), "0.0"), True, 10, COL_DORADO, COL_HEADER, "C")
    Next idxS
    filaActual = filaActual + 1

    '================================================================
    ' SECCION 6 - Matriz Area x Especialidad POR CADA SEMANA
    '================================================================
    For idxS = 0 To numSemanas - 1
        wsLibro.Rows(filaActual).RowHeight = 10
        filaActual = filaActual + 1

        wsLibro.Rows(filaActual).RowHeight = 20
        Call Celda(wsLibro, filaActual, 2, ">> MATRIZ AREA x ESPECIALIDAD (HH) -- " & listaSemanas(idxS), True, 11, COL_DORADO, COL_FONDO, "L")
        Call Combinar(wsLibro, filaActual, 2, 11)
        filaActual = filaActual + 1

        ' Cabecera matriz
        wsLibro.Rows(filaActual).RowHeight = 18
        Call Fondo(wsLibro, filaActual, 1, 12, COL_HEADER)
        Call Celda(wsLibro, filaActual, 2, "AREA \ ESP.", True, 8, COL_BLANCO, COL_HEADER, "L")
        For idxE = 0 To numEspec - 1
            If 3 + idxE <= 10 Then
                Call Celda(wsLibro, filaActual, 3 + idxE, listaEspec(idxE), True, 9, COL_DORADO, COL_HEADER, "C")
            End If
        Next idxE
        Call Celda(wsLibro, filaActual, 11, "TOTAL", True, 9, COL_DORADO, COL_HEADER, "C")
        filaActual = filaActual + 1

        ' Calcular totales de area para ESTA semana especifica y ordenar top 10
        Dim totAreaSemana() As Double
        Dim ordenAreaSemana() As String
        ReDim totAreaSemana(numAreas - 1)
        ReDim ordenAreaSemana(numAreas - 1)
        For idxA = 0 To numAreas - 1
            ordenAreaSemana(idxA) = listaAreas(idxA)
            totAreaSemana(idxA) = 0
            For idxE = 0 To numEspec - 1
                totAreaSemana(idxA) = totAreaSemana(idxA) + matrizAE(idxA, idxE, idxS)
            Next idxE
        Next idxA
        ' Ordenar desc
        For aPos = 0 To numAreas - 2
            For bPos = 0 To numAreas - 2 - aPos
                If totAreaSemana(bPos) < totAreaSemana(bPos + 1) Then
                    hold = totAreaSemana(bPos)
                    totAreaSemana(bPos) = totAreaSemana(bPos + 1)
                    totAreaSemana(bPos + 1) = hold
                    holdTxt = ordenAreaSemana(bPos)
                    ordenAreaSemana(bPos) = ordenAreaSemana(bPos + 1)
                    ordenAreaSemana(bPos + 1) = holdTxt
                End If
            Next bPos
        Next aPos

        numAreasMatriz = numAreas
        If numAreasMatriz > 10 Then numAreasMatriz = 10

        For idxRow = 0 To numAreasMatriz - 1
            wsLibro.Rows(filaActual).RowHeight = 17
            If idxRow Mod 2 = 0 Then
                colorFila = COL_PANEL
            Else
                colorFila = COL_PANEL2
            End If
            Call Fondo(wsLibro, filaActual, 1, 12, colorFila)

            idxA = FindPos(listaAreas, ordenAreaSemana(idxRow))
            Call Celda(wsLibro, filaActual, 2, ordenAreaSemana(idxRow), False, 8, COL_BLANCO, colorFila, "L")

            totalFilaMatriz = 0
            For idxE = 0 To numEspec - 1
                If idxA >= 0 Then
                    valorMatriz = matrizAE(idxA, idxE, idxS)
                Else
                    valorMatriz = 0
                End If
                totalFilaMatriz = totalFilaMatriz + valorMatriz

                If valorMatriz > 80 Then
                    colorCeldaMat = COL_ROJO
                ElseIf valorMatriz > 30 Then
                    colorCeldaMat = COL_AMBAR
                ElseIf valorMatriz > 0 Then
                    colorCeldaMat = COL_BLANCO
                Else
                    colorCeldaMat = COL_GRIS
                End If

                If 3 + idxE <= 10 Then
                    If valorMatriz > 0 Then
                        Call Celda(wsLibro, filaActual, 3 + idxE, Format(valorMatriz, "0"), (valorMatriz > 80), 9, colorCeldaMat, colorFila, "C")
                    Else
                        Call Celda(wsLibro, filaActual, 3 + idxE, "-", False, 9, colorCeldaMat, colorFila, "C")
                    End If
                End If
            Next idxE
            Call Celda(wsLibro, filaActual, 11, Format(totalFilaMatriz, "0"), True, 9, COL_DORADO, colorFila, "C")
            filaActual = filaActual + 1
        Next idxRow

        ' Fila total matriz
        wsLibro.Rows(filaActual).RowHeight = 20
        Call Fondo(wsLibro, filaActual, 1, 12, COL_HEADER)
        Call Celda(wsLibro, filaActual, 2, "TOTAL", True, 10, COL_DORADO, COL_HEADER, "L")
        Dim totColE As Double
        Dim totMatrizGeneral As Double
        totMatrizGeneral = 0
        For idxE = 0 To numEspec - 1
            totColE = 0
            For idxA = 0 To numAreas - 1
                totColE = totColE + matrizAE(idxA, idxE, idxS)
            Next idxA
            totMatrizGeneral = totMatrizGeneral + totColE
            If 3 + idxE <= 10 Then
                Call Celda(wsLibro, filaActual, 3 + idxE, Format(totColE, "0"), True, 9, COL_DORADO, COL_HEADER, "C")
            End If
        Next idxE
        Call Celda(wsLibro, filaActual, 11, Format(totMatrizGeneral, "0"), True, 10, COL_DORADO, COL_HEADER, "C")
        filaActual = filaActual + 1
    Next idxS

    '================================================================
    ' SECCION 7A - Distribucion por Criticidad | HH por Tipo de Estrategia
    '================================================================
    wsLibro.Rows(filaActual).RowHeight = 10
    filaActual = filaActual + 1

    wsLibro.Rows(filaActual).RowHeight = 20
    Call Celda(wsLibro, filaActual, 2, ">> DISTRIBUCION POR CRITICIDAD", True, 11, COL_DORADO, COL_FONDO, "L")
    Call Celda(wsLibro, filaActual, 7, ">> HH POR TIPO DE ESTRATEGIA", True, 11, COL_DORADO, COL_FONDO, "L")
    filaActual = filaActual + 1

    wsLibro.Rows(filaActual).RowHeight = 18
    Call Fondo(wsLibro, filaActual, 1, 12, COL_HEADER)
    Call Celda(wsLibro, filaActual, 2, "CRITICIDAD", True, 9, COL_BLANCO, COL_HEADER, "L")
    Call Celda(wsLibro, filaActual, 3, "HH", True, 9, COL_DORADO, COL_HEADER, "C")
    Call Celda(wsLibro, filaActual, 4, "%", True, 9, COL_DORADO, COL_HEADER, "C")
    Call Celda(wsLibro, filaActual, 7, "ESTRATEGIA", True, 9, COL_BLANCO, COL_HEADER, "L")
    Call Celda(wsLibro, filaActual, 8, "HH", True, 9, COL_DORADO, COL_HEADER, "C")
    Call Celda(wsLibro, filaActual, 9, "%", True, 9, COL_DORADO, COL_HEADER, "C")
    Call Celda(wsLibro, filaActual, 10, "BARRA", True, 9, COL_BLANCO, COL_HEADER, "C")
    Call Combinar(wsLibro, filaActual, 10, 11)
    filaActual = filaActual + 1

    numFilas = numCrit
    If numPlan > numFilas Then numFilas = numPlan

    For idxRow = 0 To numFilas - 1
        wsLibro.Rows(filaActual).RowHeight = 17
        If idxRow Mod 2 = 0 Then
            colorFila = COL_PANEL
        Else
            colorFila = COL_PANEL2
        End If
        Call Fondo(wsLibro, filaActual, 1, 12, colorFila)

        ' --- Columna Criticidad ---
        If idxRow <= numCrit - 1 Then
            If listaCrit(idxRow) = "A" Then
                colorCrit = COL_ROJO
            ElseIf listaCrit(idxRow) = "B" Then
                colorCrit = COL_AMBAR
            ElseIf listaCrit(idxRow) = "C" Then
                colorCrit = COL_VERDE
            Else
                colorCrit = COL_GRIS
            End If
            Dim porcCrit As Double
            porcCrit = 0
            If sumaCrit > 0 Then porcCrit = totalPorCrit(idxRow) / sumaCrit * 100
            Call Celda(wsLibro, filaActual, 2, listaCrit(idxRow), False, 9, COL_BLANCO, colorFila, "L")
            Call Celda(wsLibro, filaActual, 3, Format(totalPorCrit(idxRow), "0.0"), True, 9, colorCrit, colorFila, "C")
            Call Celda(wsLibro, filaActual, 4, Format(porcCrit, "0.0") & "%", False, 9, COL_GRIS, colorFila, "C")
        End If

        ' --- Columna Plan/Estrategia ---
        If idxRow <= numPlan - 1 Then
            Dim porcPlan As Double
            porcPlan = 0
            If sumaPlan > 0 Then porcPlan = totalPorPlan(idxRow) / sumaPlan * 100
            Call Celda(wsLibro, filaActual, 7, listaPlan(idxRow), False, 9, COL_BLANCO, colorFila, "L")
            Call Celda(wsLibro, filaActual, 8, Format(totalPorPlan(idxRow), "0.0"), True, 9, COL_BLANCO, colorFila, "C")
            Call Celda(wsLibro, filaActual, 9, Format(porcPlan, "0.0") & "%", False, 9, COL_GRIS, colorFila, "C")

            longBarraPlan = BarLen(totalPorPlan(idxRow), maxPlanVal, 10)
            textoBarra = String(longBarraPlan, ChrW(9608)) & String(10 - longBarraPlan, ChrW(9617))
            wsLibro.Cells(filaActual, 10).value = textoBarra
            wsLibro.Cells(filaActual, 10).Font.Color = HEX2RGB(COL_AZUL)
            wsLibro.Cells(filaActual, 10).Interior.Color = HEX2RGB(colorFila)
            wsLibro.Cells(filaActual, 10).Font.Size = 8
            Call Combinar(wsLibro, filaActual, 10, 11)
        End If

        filaActual = filaActual + 1
    Next idxRow

    ' Totales
    wsLibro.Rows(filaActual).RowHeight = 20
    Call Fondo(wsLibro, filaActual, 1, 12, COL_HEADER)
    Call Celda(wsLibro, filaActual, 2, "TOTAL", True, 10, COL_DORADO, COL_HEADER, "L")
    Call Celda(wsLibro, filaActual, 3, Format(sumaCrit, "0.0"), True, 10, COL_DORADO, COL_HEADER, "C")
    Call Celda(wsLibro, filaActual, 4, "100%", True, 10, COL_DORADO, COL_HEADER, "C")
    Call Celda(wsLibro, filaActual, 7, "TOTAL", True, 10, COL_DORADO, COL_HEADER, "L")
    Call Celda(wsLibro, filaActual, 8, Format(sumaPlan, "0.0"), True, 10, COL_DORADO, COL_HEADER, "C")
    Call Celda(wsLibro, filaActual, 9, "100%", True, 10, COL_DORADO, COL_HEADER, "C")
    filaActual = filaActual + 1

    '================================================================
    ' SECCION 7B - Top 10 Actividades Criticas (Criticidad A)
    '================================================================
    wsLibro.Rows(filaActual).RowHeight = 10
    filaActual = filaActual + 1

    wsLibro.Rows(filaActual).RowHeight = 20
    Call Celda(wsLibro, filaActual, 2, ">> TOP 10 ACTIVIDADES CRITICAS (Mayor carga HH - Criticidad A)", True, 11, COL_DORADO, COL_FONDO, "L")
    Call Combinar(wsLibro, filaActual, 2, 11)
    filaActual = filaActual + 1

    wsLibro.Rows(filaActual).RowHeight = 18
    Call Fondo(wsLibro, filaActual, 1, 12, COL_HEADER)
    Call Celda(wsLibro, filaActual, 2, "#", True, 9, COL_BLANCO, COL_HEADER, "C")
    Call Celda(wsLibro, filaActual, 3, "OT", True, 9, COL_BLANCO, COL_HEADER, "C")
    Call Celda(wsLibro, filaActual, 4, "AREA", True, 9, COL_BLANCO, COL_HEADER, "L")
    Call Celda(wsLibro, filaActual, 5, "ESPEC.", True, 9, COL_BLANCO, COL_HEADER, "C")
    Call Celda(wsLibro, filaActual, 6, "HH", True, 9, COL_DORADO, COL_HEADER, "C")
    Call Celda(wsLibro, filaActual, 7, "TIPO ACTIVIDAD", True, 9, COL_BLANCO, COL_HEADER, "L")
    Call Celda(wsLibro, filaActual, 8, "DESCRIPCION", True, 9, COL_BLANCO, COL_HEADER, "L")
    Call Combinar(wsLibro, filaActual, 8, 11)
    filaActual = filaActual + 1

    For idxRow = 0 To numTop - 1
        wsLibro.Rows(filaActual).RowHeight = 17
        If idxRow Mod 2 = 0 Then
            colorFila = COL_PANEL
        Else
            colorFila = COL_PANEL2
        End If
        Call Fondo(wsLibro, filaActual, 1, 12, colorFila)

        If topHH(idxRow) >= 20 Then
            colorValor = COL_ROJO
        ElseIf topHH(idxRow) >= 10 Then
            colorValor = COL_AMBAR
        Else
            colorValor = COL_BLANCO
        End If

        Call Celda(wsLibro, filaActual, 2, idxRow + 1, False, 9, COL_GRIS, colorFila, "C")
        Call Celda(wsLibro, filaActual, 3, topOT(idxRow), False, 8, COL_BLANCO, colorFila, "C")
        Call Celda(wsLibro, filaActual, 4, topArea(idxRow), False, 8, COL_BLANCO, colorFila, "L")
        Call Celda(wsLibro, filaActual, 5, topEsp(idxRow), False, 9, COL_BLANCO, colorFila, "C")
        Call Celda(wsLibro, filaActual, 6, Format(topHH(idxRow), "0"), True, 9, colorValor, colorFila, "C")
        Call Celda(wsLibro, filaActual, 7, Left(topTipo(idxRow), 22), False, 8, COL_GRIS, colorFila, "L")

        Dim descCorta As String
        descCorta = topDesc(idxRow)
        If Len(descCorta) > 55 Then descCorta = Left(descCorta, 55) & "..."
        Call Celda(wsLibro, filaActual, 8, descCorta, False, 8, COL_BLANCO, colorFila, "L")
        Call Combinar(wsLibro, filaActual, 8, 11)

        filaActual = filaActual + 1
    Next idxRow

    '================================================================
    ' PIE DE PAGINA
    '================================================================
    wsLibro.Rows(filaActual).RowHeight = 10
    filaActual = filaActual + 1
    wsLibro.Rows(filaActual).RowHeight = 14

    piePagina = "Macro Dashboard  |  Fuente: " & wsDatos.Name & "  |  " & _
                (filaUltima - FILA_DATOS_INICIO + 1) & " filas  |  " & numAreas & " areas  |  " & _
                numSemanas & " semanas  |  " & Format(Now(), "DD/MM/YYYY HH:MM")
    Call Celda(wsLibro, filaActual, 2, piePagina, False, 8, COL_GRIS, COL_FONDO, "L")
    Call Combinar(wsLibro, filaActual, 2, 11)

    ' --------- Finalizar ---------
    wsLibro.Activate
    Application.Goto wsLibro.Cells(1, 1), True

    MsgBox "Dashboard actualizado correctamente." & Chr(10) & Chr(10) & _
           "Semanas detectadas: " & Join(listaSemanas, " | ") & Chr(10) & _
           "Total HH: " & Format(sumaTotal, "#,##0") & Chr(10) & _
           "Areas: " & numAreas & "    Especialidades: " & numEspec, _
           vbInformation, "Dashboard Mantenimiento"

Salida:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic

End Sub
