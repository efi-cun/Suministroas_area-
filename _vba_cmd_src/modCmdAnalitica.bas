Attribute VB_Name = "modCmdAnalitica"
Option Explicit

Public Sub GenerarMatrizSoftwareCalor(Optional ByVal mostrarMsg As Boolean = True)
    On Error GoTo EH
    Dim wsMat As Worksheet
    Dim loSW As ListObject
    Dim arrSW As Variant
    Dim r As Long, c As Long, rCur As Long, ultFila As Long

    Call OptInicio
    Application.StatusBar = "Construyendo Matriz de Calor Software x Área..."

    Set wsMat = ThisWorkbook.Worksheets("02_MATRIZ_SOFTWARE")
    Set loSW = ObtenerTbl("06_DATA_SOFTWARE", "tblCmdSoftware")
    arrSW = loSW.DataBodyRange.Value2

    Dim cArea As Long: cArea = ColIdx(loSW, "Área (Carpeta)")
    Dim cSWName As Long: cSWName = ColIdx(loSW, "Software_Estandar")
    Dim cCat As Long: cCat = ColIdx(loSW, "Categoría_Software")
    Dim cHrs As Long: cHrs = ColIdx(loSW, "Horas_Est")
    Dim cIDCargo As Long: cIDCargo = ColIdx(loSW, "ID_Cargo")

    ' Áreas únicas ordenadas
    Dim dictAreas As Object: Set dictAreas = CreateObject("Scripting.Dictionary")
    Dim dictSW As Object: Set dictSW = CreateObject("Scripting.Dictionary")
    Dim dictCat As Object: Set dictCat = CreateObject("Scripting.Dictionary")
    Dim dictHrs As Object: Set dictHrs = CreateObject("Scripting.Dictionary")
    Dim dictCelda As Object: Set dictCelda = CreateObject("Scripting.Dictionary")

    For r = 1 To UBound(arrSW, 1)
        Dim ar As String: ar = TxtSeg(arrSW(r, cArea))
        Dim sw As String: sw = TxtSeg(arrSW(r, cSWName))
        Dim cat As String: cat = TxtSeg(arrSW(r, cCat))
        Dim idC As String: idC = TxtSeg(arrSW(r, cIDCargo))
        Dim hrs As Double: hrs = NumSeg(arrSW(r, cHrs), 0#)
        If sw <> "" And ar <> "" Then
            If Not dictAreas.Exists(ar) Then dictAreas(ar) = dictAreas.Count + 1
            Dim kSC As String: kSC = sw & "|" & idC
            If Not dictSW.Exists(sw) Then
                Set dictSW(sw) = CreateObject("Scripting.Dictionary")
                dictCat(sw) = cat
                dictHrs(sw) = 0#
            End If
            dictSW(sw)(idC) = 1
            dictHrs(sw) = NumSeg(dictHrs(sw)) + hrs

            Dim kCel As String: kCel = sw & "||" & ar
            If Not dictCelda.Exists(kCel) Then Set dictCelda(kCel) = CreateObject("Scripting.Dictionary")
            dictCelda(kCel)(idC) = 1
        End If
    Next r

    Dim areasArr() As String
    Dim nAreas As Long: nAreas = dictAreas.Count
    ReDim areasArr(1 To nAreas)
    Dim k As Variant, idx As Long: idx = 0
    For Each k In dictAreas.Keys
        idx = idx + 1
        areasArr(idx) = CStr(k)
    Next k
    ' Orden alfabético áreas
    Dim i As Long, j As Long, tmp As String
    For i = 1 To nAreas - 1
        For j = i + 1 To nAreas
            If areasArr(i) > areasArr(j) Then
                tmp = areasArr(i): areasArr(i) = areasArr(j): areasArr(j) = tmp
            End If
        Next j
    Next i

    ' Ordenar softwares por cantidad de cargos únicos descendente
    Dim nSW As Long: nSW = dictSW.Count
    Dim swNames() As String, swCounts() As Long
    ReDim swNames(1 To nSW)
    ReDim swCounts(1 To nSW)
    idx = 0
    For Each k In dictSW.Keys
        idx = idx + 1
        swNames(idx) = CStr(k)
        swCounts(idx) = dictSW(k).Count
    Next k
    For i = 1 To nSW - 1
        For j = i + 1 To nSW
            If swCounts(j) > swCounts(i) Then
                Dim tmpN As Long: tmpN = swCounts(i): swCounts(i) = swCounts(j): swCounts(j) = tmpN
                tmp = swNames(i): swNames(i) = swNames(j): swNames(j) = tmp
            End If
        Next j
    Next i

    ' Limpiar matriz desde fila 8
    ultFila = wsMat.Cells(wsMat.Rows.Count, 2).End(xlUp).Row
    If ultFila < 8 Then ultFila = 8
    wsMat.Range("B8:R" & (ultFila + 20)).UnMerge
    wsMat.Range("B8:R" & (ultFila + 20)).Clear

    rCur = 8
    PintarBanda wsMat, rCur, 2, 6 + nAreas, "MATRIZ DE IMPACTO & MAPA DE CALOR: TOP 40 SOFTWARE ESTÁNDAR × ÁREA (CARGOS ÚNICOS)", RGB(15, 23, 42)
    rCur = rCur + 1

    wsMat.Cells(rCur, 2).Value = "#"
    wsMat.Cells(rCur, 3).Value = "Software Estándar"
    wsMat.Cells(rCur, 4).Value = "Categoría"
    wsMat.Cells(rCur, 5).Value = "Total Cargos"
    wsMat.Cells(rCur, 6).Value = "Horas Tot."
    For i = 1 To nAreas
        wsMat.Cells(rCur, 6 + i).Value = areasArr(i)
    Next i
    wsMat.Cells(rCur, 7 + nAreas).Value = "Estrategia EFI"

    With wsMat.Range(wsMat.Cells(rCur, 2), wsMat.Cells(rCur, 7 + nAreas))
        .Font.Name = "Segoe UI": .Font.Size = 9: .Font.Bold = True
        .Font.Color = RGB(255, 255, 255): .Interior.Color = RGB(30, 58, 138)
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter: .WrapText = True
    End With
    wsMat.Rows(rCur).RowHeight = 30
    rCur = rCur + 1

    Dim maxCelda As Double: maxCelda = 1#
    Dim limitSW As Long: limitSW = IIf(nSW > 40, 40, nSW)
    For i = 1 To limitSW
        For j = 1 To nAreas
            Dim kC As String: kC = swNames(i) & "||" & areasArr(j)
            If dictCelda.Exists(kC) Then
                If dictCelda(kC).Count > maxCelda Then maxCelda = dictCelda(kC).Count
            End If
        Next j
    Next i

    For i = 1 To limitSW
        Dim nm As String: nm = swNames(i)
        Dim cnt As Long: cnt = swCounts(i)
        Dim totH As Double: totH = NumSeg(dictHrs(nm))

        wsMat.Cells(rCur, 2).Value = i
        wsMat.Cells(rCur, 3).Value = nm
        wsMat.Cells(rCur, 4).Value = dictCat(nm)
        wsMat.Cells(rCur, 5).Value = cnt
        wsMat.Cells(rCur, 6).Value = Round(totH, 1)
        wsMat.Cells(rCur, 2).HorizontalAlignment = xlCenter
        wsMat.Cells(rCur, 5).HorizontalAlignment = xlCenter
        wsMat.Cells(rCur, 5).Font.Bold = True
        wsMat.Cells(rCur, 6).NumberFormat = "#,##0.0 ""h"""
        wsMat.Cells(rCur, 3).Font.Bold = True

        Dim areasConPresencia As Long: areasConPresencia = 0
        For j = 1 To nAreas
            Dim kC2 As String: kC2 = nm & "||" & areasArr(j)
            Dim valC As Long: valC = 0
            If dictCelda.Exists(kC2) Then valC = dictCelda(kC2).Count
            If valC > 0 Then areasConPresencia = areasConPresencia + 1
            With wsMat.Cells(rCur, 6 + j)
                .Value = IIf(valC > 0, valC, "")
                .HorizontalAlignment = xlCenter
                .Interior.Color = ColorCalor(valC, maxCelda)
                If valC >= (maxCelda * 0.6) Then .Font.Bold = True
            End With
        Next j

        Dim est As String
        If cnt >= 25 Or areasConPresencia >= 6 Then
            est = "Bootcamp Transversal"
            wsMat.Cells(rCur, 7 + nAreas).Interior.Color = RGB(209, 250, 229)
            wsMat.Cells(rCur, 7 + nAreas).Font.Color = RGB(6, 95, 70)
        ElseIf cnt >= 10 Or areasConPresencia >= 3 Then
            est = "Cápsula Multi-Área"
            wsMat.Cells(rCur, 7 + nAreas).Interior.Color = RGB(219, 234, 254)
            wsMat.Cells(rCur, 7 + nAreas).Font.Color = RGB(30, 64, 175)
        Else
            est = "Laboratorio Especializado"
            wsMat.Cells(rCur, 7 + nAreas).Interior.Color = RGB(241, 245, 249)
            wsMat.Cells(rCur, 7 + nAreas).Font.Color = RGB(71, 85, 105)
        End If
        wsMat.Cells(rCur, 7 + nAreas).Value = est
        wsMat.Cells(rCur, 7 + nAreas).Font.Bold = True
        wsMat.Cells(rCur, 7 + nAreas).HorizontalAlignment = xlCenter

        EstilarBordes wsMat.Range(wsMat.Cells(rCur, 2), wsMat.Cells(rCur, 7 + nAreas))
        wsMat.Rows(rCur).RowHeight = 20
        rCur = rCur + 1
    Next i

    ' Actualizar selector de software en C5 con los top softwares
    If limitSW > 0 And TxtSeg(wsMat.Range("C5").Value) = "" Then
        wsMat.Range("C5").Value = swNames(1)
    End If

    Call OptFin
    If mostrarMsg Then
        MsgBox "Matriz de calor generada con los Top " & limitSW & " softwares de " & nSW & " totales.", _
               vbInformation, "EFI Matriz Software"
    End If
    Exit Sub
EH:
    Call OptFin
    MsgBox "Error en GenerarMatrizSoftwareCalor: " & Err.Description, vbCritical, "EFI Matriz Software"
End Sub

Public Sub ConsultarCargosPorSoftware()
    On Error GoTo EH
    Dim wsMat As Worksheet
    Dim loSW As ListObject
    Dim swBuscado As String
    Dim arrSW As Variant
    Dim r As Long, rCur As Long, ultFila As Long

    Set wsMat = ThisWorkbook.Worksheets("02_MATRIZ_SOFTWARE")
    ' Si la celda activa está sobre la columna C de la matriz (filas 10..49), tomar ese software
    If ActiveSheet.Name = "02_MATRIZ_SOFTWARE" And ActiveCell.Row >= 10 And ActiveCell.Row <= 52 And ActiveCell.Column = 3 Then
        If TxtSeg(ActiveCell.Value) <> "" Then wsMat.Range("C5").Value = TxtSeg(ActiveCell.Value)
    End If

    swBuscado = TxtSeg(wsMat.Range("C5").Value)
    If swBuscado = "" Then
        swBuscado = InputBox("Escribe el nombre (o parte) del Software a consultar:", "Consultar Cargos por Software", "Power BI")
        If swBuscado = "" Then Exit Sub
        wsMat.Range("C5").Value = swBuscado
    End If

    Call OptInicio
    Set loSW = ObtenerTbl("06_DATA_SOFTWARE", "tblCmdSoftware")
    arrSW = loSW.DataBodyRange.Value2

    Dim cID As Long: cID = ColIdx(loSW, "ID_Cargo")
    Dim cArea As Long: cArea = ColIdx(loSW, "Área (Carpeta)")
    Dim cCargo As Long: cCargo = ColIdx(loSW, "Cargo")
    Dim cSW As Long: cSW = ColIdx(loSW, "Software_Estandar")
    Dim cMod As Long: cMod = ColIdx(loSW, "Módulo_Subherramienta")
    Dim cNiv As Long: cNiv = ColIdx(loSW, "Nivel_Dominio")
    Dim cHrs As Long: cHrs = ColIdx(loSW, "Horas_Est")

    ' Buscar fila donde termina la matriz o fila 53
    rCur = 53
    ultFila = wsMat.Cells(wsMat.Rows.Count, 2).End(xlUp).Row
    If ultFila >= rCur Then
        wsMat.Range("B53:I" & (ultFila + 20)).UnMerge
        wsMat.Range("B53:I" & (ultFila + 20)).Clear
    End If

    PintarBanda wsMat, rCur, 2, 9, "DRILL-DOWN DE CARGOS PARA SOFTWARE: " & UCase(swBuscado), RGB(16, 185, 129)
    rCur = rCur + 1
    wsMat.Cells(rCur, 2).Value = "ID_Cargo"
    wsMat.Cells(rCur, 3).Value = "Área"
    wsMat.Cells(rCur, 4).Value = "Cargo"
    wsMat.Cells(rCur, 5).Value = "Software"
    wsMat.Cells(rCur, 6).Value = "Módulo / Subherramienta"
    wsMat.Cells(rCur, 7).Value = "Nivel"
    wsMat.Cells(rCur, 8).Value = "Horas"
    With wsMat.Range("B" & rCur & ":H" & rCur)
        .Font.Bold = True: .Font.Color = RGB(255, 255, 255): .Interior.Color = RGB(15, 23, 42)
    End With
    rCur = rCur + 1

    Dim hits As Long: hits = 0
    For r = 1 To UBound(arrSW, 1)
        If InStr(1, TxtSeg(arrSW(r, cSW)), swBuscado, vbTextCompare) > 0 Then
            wsMat.Cells(rCur, 2).Value = TxtSeg(arrSW(r, cID))
            wsMat.Cells(rCur, 3).Value = TxtSeg(arrSW(r, cArea))
            wsMat.Cells(rCur, 4).Value = TxtSeg(arrSW(r, cCargo))
            wsMat.Cells(rCur, 5).Value = TxtSeg(arrSW(r, cSW))
            wsMat.Cells(rCur, 6).Value = TxtSeg(arrSW(r, cMod))
            wsMat.Cells(rCur, 7).Value = TxtSeg(arrSW(r, cNiv))
            wsMat.Cells(rCur, 8).Value = NumSeg(arrSW(r, cHrs))
            wsMat.Cells(rCur, 8).NumberFormat = "0.0 ""h"""
            EstilarBordes wsMat.Range("B" & rCur & ":H" & rCur)
            rCur = rCur + 1
            hits = hits + 1
        End If
    Next r

    Call OptFin
    MsgBox "Se encontraron " & hits & " asignaciones para '" & swBuscado & "' (ver fila 53 hacia abajo).", vbInformation, "EFI Drill-Down"
    wsMat.Range("B53").Select
    Exit Sub
EH:
    Call OptFin
    MsgBox "Error en ConsultarCargosPorSoftware: " & Err.Description, vbCritical, "EFI Drill-Down"
End Sub

Public Sub AbrirComparadorCargos()
    On Error GoTo EH
    frmComparadorCargos.Show
    Exit Sub
EH:
    MsgBox "No se pudo abrir frmComparadorCargos: " & Err.Description, vbExclamation, "EFI Comparador"
End Sub

Public Sub CompararDosCargosDesdeHoja()
    Dim wsComp As Worksheet
    Set wsComp = ThisWorkbook.Worksheets("03_COMPARADOR_CARGOS")
    Dim idA As String: idA = TxtSeg(wsComp.Range("C5").Value)
    Dim idB As String: idB = TxtSeg(wsComp.Range("F5").Value)
    If idA = "" Or idB = "" Then
        MsgBox "Ingresa un ID_Cargo válido en C5 y F5 (o usa el botón 'Selector Inteligente').", vbExclamation, "EFI Comparador"
        Exit Sub
    End If
    CompararDosCargos idA, idB, True
End Sub

Public Sub CompararDosCargos(ByVal idA As String, ByVal idB As String, Optional ByVal mostrarMsg As Boolean = False)
    On Error GoTo EH
    Dim wsComp As Worksheet
    Dim loCargos As ListObject, loSW As ListObject
    Dim arrC As Variant, arrSW As Variant
    Dim r As Long, rCur As Long, ultFila As Long

    Call OptInicio
    Set wsComp = ThisWorkbook.Worksheets("03_COMPARADOR_CARGOS")
    wsComp.Range("C5").Value = idA
    wsComp.Range("F5").Value = idB

    Set loCargos = ObtenerTbl("05_DATA_CARGOS", "tblCmdCargos")
    Set loSW = ObtenerTbl("06_DATA_SOFTWARE", "tblCmdSoftware")
    arrC = loCargos.DataBodyRange.Value2
    arrSW = loSW.DataBodyRange.Value2

    Dim cID As Long: cID = ColIdx(loCargos, "ID_Cargo")
    Dim cArea As Long: cArea = ColIdx(loCargos, "Área (Carpeta)")
    Dim cCargo As Long: cCargo = ColIdx(loCargos, "Cargo")
    Dim cHrs As Long: cHrs = ColIdx(loCargos, "Horas_Ruta_Total")
    Dim cItems As Long: cItems = ColIdx(loCargos, "Cant_Items_Ruta")

    Dim nomA As String, areaA As String, hrsA As Double, itA As Long
    Dim nomB As String, areaB As String, hrsB As Double, itB As Long
    For r = 1 To UBound(arrC, 1)
        If TxtSeg(arrC(r, cID)) = idA Then
            nomA = TxtSeg(arrC(r, cCargo)): areaA = TxtSeg(arrC(r, cArea))
            hrsA = NumSeg(arrC(r, cHrs)): itA = CLng(NumSeg(arrC(r, cItems)))
        End If
        If TxtSeg(arrC(r, cID)) = idB Then
            nomB = TxtSeg(arrC(r, cCargo)): areaB = TxtSeg(arrC(r, cArea))
            hrsB = NumSeg(arrC(r, cHrs)): itB = CLng(NumSeg(arrC(r, cItems)))
        End If
    Next r

    If nomA = "" Or nomB = "" Then
        Call OptFin
        MsgBox "No se encontró alguno de los IDs: " & idA & " / " & idB, vbExclamation, "EFI Comparador"
        Exit Sub
    End If

    Dim swA As Object: Set swA = CreateObject("Scripting.Dictionary")
    Dim swB As Object: Set swB = CreateObject("Scripting.Dictionary")
    Dim swHrsA As Object: Set swHrsA = CreateObject("Scripting.Dictionary")
    Dim swHrsB As Object: Set swHrsB = CreateObject("Scripting.Dictionary")

    Dim sID As Long: sID = ColIdx(loSW, "ID_Cargo")
    Dim sNom As Long: sNom = ColIdx(loSW, "Software_Estandar")
    Dim sHrs As Long: sHrs = ColIdx(loSW, "Horas_Est")

    For r = 1 To UBound(arrSW, 1)
        Dim cidRow As String: cidRow = TxtSeg(arrSW(r, sID))
        Dim sn As String: sn = TxtSeg(arrSW(r, sNom))
        Dim sh As Double: sh = NumSeg(arrSW(r, sHrs))
        If sn <> "" Then
            If cidRow = idA Then
                swA(sn) = 1
                swHrsA(sn) = NumSeg(swHrsA(sn)) + sh
            ElseIf cidRow = idB Then
                swB(sn) = 1
                swHrsB(sn) = NumSeg(swHrsB(sn)) + sh
            End If
        End If
    Next r

    Dim dictUnion As Object: Set dictUnion = CreateObject("Scripting.Dictionary")
    Dim k As Variant
    Dim nComun As Long: nComun = 0
    Dim hrsAhorro As Double: hrsAhorro = 0#
    For Each k In swA.Keys
        dictUnion(k) = 1
        If swB.Exists(k) Then
            nComun = nComun + 1
            hrsAhorro = hrsAhorro + NumSeg(swHrsA(k))
        End If
    Next k
    For Each k In swB.Keys
        dictUnion(k) = 1
    Next k

    Dim jaccard As Double
    If dictUnion.Count > 0 Then
        jaccard = (nComun / dictUnion.Count) * 100#
    Else
        jaccard = 0#
    End If

    ultFila = wsComp.Cells(wsComp.Rows.Count, 2).End(xlUp).Row
    If ultFila < 8 Then ultFila = 8
    wsComp.Range("B8:I" & (ultFila + 20)).UnMerge
    wsComp.Range("B8:I" & (ultFila + 20)).Clear

    rCur = 8
    PintarBanda wsComp, rCur, 2, 9, "ANÁLISIS GEMELO DIGITAL: [" & idA & "] " & nomA & "  vs.  [" & idB & "] " & nomB, RGB(15, 23, 42)
    rCur = rCur + 1

    ' Resumen comparativo
    wsComp.Cells(rCur, 2).Value = "Métrica Comparativa"
    wsComp.Cells(rCur, 3).Value = "Cargo A (" & idA & ")"
    wsComp.Cells(rCur, 5).Value = "Cargo B (" & idB & ")"
    wsComp.Cells(rCur, 7).Value = "Diagnóstico de Sinergia"
    wsComp.Range("C" & rCur & ":D" & rCur).Merge
    wsComp.Range("E" & rCur & ":F" & rCur).Merge
    wsComp.Range("G" & rCur & ":I" & rCur).Merge
    With wsComp.Range("B" & rCur & ":I" & rCur)
        .Font.Bold = True: .Font.Color = RGB(255, 255, 255): .Interior.Color = RGB(30, 58, 138)
        .HorizontalAlignment = xlCenter
    End With
    rCur = rCur + 1

    Dim metricas(1 To 4, 1 To 4) As String
    metricas(1, 1) = "Área / Cargo": metricas(1, 2) = areaA & " · " & nomA: metricas(1, 3) = areaB & " · " & nomB: metricas(1, 4) = IIf(areaA = areaB, "Misma Área (Alta sinergia logística)", "Cruce Inter-Áreas")
    metricas(2, 1) = "Carga Total & Ítems": metricas(2, 2) = Format(hrsA, "0.0") & " h (" & itA & " ítems)": metricas(2, 3) = Format(hrsB, "0.0") & " h (" & itB & " ítems)": metricas(2, 4) = "Delta: " & Format(Abs(hrsA - hrsB), "0.0") & " h"
    metricas(3, 1) = "Softwares Únicos": metricas(3, 2) = swA.Count & " herramientas": metricas(3, 3) = swB.Count & " herramientas": metricas(3, 4) = nComun & " compartidas de " & dictUnion.Count & " totales"
    metricas(4, 1) = "Similitud Tecnológica": metricas(4, 2) = Format(jaccard, "0.0") & "% Jaccard": metricas(4, 3) = "Ahorro co-formación: ~" & Format(hrsAhorro, "0.0") & " h": metricas(4, 4) = IIf(jaccard >= 50, "RECOMENDADO: Cohorte Conjunta", IIf(jaccard >= 25, "Sinergia Parcial (Módulos comunes)", "Rutas Especializadas Independientes"))

    Dim m As Long
    For m = 1 To 4
        wsComp.Range("C" & rCur & ":D" & rCur).Merge
        wsComp.Range("E" & rCur & ":F" & rCur).Merge
        wsComp.Range("G" & rCur & ":I" & rCur).Merge
        wsComp.Cells(rCur, 2).Value = metricas(m, 1): wsComp.Cells(rCur, 2).Font.Bold = True: wsComp.Cells(rCur, 2).Interior.Color = RGB(241, 245, 249)
        wsComp.Cells(rCur, 3).Value = metricas(m, 2)
        wsComp.Cells(rCur, 5).Value = metricas(m, 3)
        wsComp.Cells(rCur, 7).Value = metricas(m, 4)
        If m = 4 Then wsComp.Cells(rCur, 7).Font.Bold = True
        EstilarBordes wsComp.Range("B" & rCur & ":I" & rCur)
        wsComp.Rows(rCur).RowHeight = 22
        rCur = rCur + 1
    Next m

    rCur = rCur + 1
    PintarBanda wsComp, rCur, 2, 9, "MATRIZ DE COINCIDENCIA DE SOFTWARE (COMPARTIDO vs. EXCLUSIVO)", RGB(16, 185, 129)
    rCur = rCur + 1

    wsComp.Cells(rCur, 2).Value = "#"
    wsComp.Range("C" & rCur & ":D" & rCur).Merge: wsComp.Cells(rCur, 3).Value = "Software Estándar"
    wsComp.Cells(rCur, 5).Value = "En Cargo A (" & idA & ")"
    wsComp.Cells(rCur, 6).Value = "En Cargo B (" & idB & ")"
    wsComp.Cells(rCur, 7).Value = "Horas A"
    wsComp.Cells(rCur, 8).Value = "Horas B"
    wsComp.Cells(rCur, 9).Value = "Clasificación Sinergia"
    With wsComp.Range("B" & rCur & ":I" & rCur)
        .Font.Bold = True: .Font.Color = RGB(255, 255, 255): .Interior.Color = RGB(30, 58, 138): .HorizontalAlignment = xlCenter
    End With
    rCur = rCur + 1

    Dim idxU As Long: idxU = 0
    For Each k In dictUnion.Keys
        idxU = idxU + 1
        Dim enA As Boolean: enA = swA.Exists(k)
        Dim enB As Boolean: enB = swB.Exists(k)
        wsComp.Range("C" & rCur & ":D" & rCur).Merge
        wsComp.Cells(rCur, 2).Value = idxU: wsComp.Cells(rCur, 2).HorizontalAlignment = xlCenter
        wsComp.Cells(rCur, 3).Value = CStr(k): wsComp.Cells(rCur, 3).Font.Bold = True
        wsComp.Cells(rCur, 5).Value = IIf(enA, "SÍ", "—"): wsComp.Cells(rCur, 5).HorizontalAlignment = xlCenter
        wsComp.Cells(rCur, 6).Value = IIf(enB, "SÍ", "—"): wsComp.Cells(rCur, 6).HorizontalAlignment = xlCenter
        wsComp.Cells(rCur, 7).Value = IIf(enA, NumSeg(swHrsA(k)), 0): wsComp.Cells(rCur, 7).NumberFormat = "0.0 ""h"""
        wsComp.Cells(rCur, 8).Value = IIf(enB, NumSeg(swHrsB(k)), 0): wsComp.Cells(rCur, 8).NumberFormat = "0.0 ""h"""

        If enA And enB Then
            wsComp.Cells(rCur, 9).Value = "COMPARTIDO (Formación Conjunta)"
            wsComp.Cells(rCur, 9).Interior.Color = RGB(209, 250, 229)
            wsComp.Cells(rCur, 9).Font.Color = RGB(6, 95, 70)
        ElseIf enA Then
            wsComp.Cells(rCur, 9).Value = "Exclusivo Cargo A"
            wsComp.Cells(rCur, 9).Interior.Color = RGB(219, 234, 254)
        Else
            wsComp.Cells(rCur, 9).Value = "Exclusivo Cargo B"
            wsComp.Cells(rCur, 9).Interior.Color = RGB(254, 243, 199)
        End If
        wsComp.Cells(rCur, 9).Font.Bold = True
        EstilarBordes wsComp.Range("B" & rCur & ":I" & rCur)
        wsComp.Rows(rCur).RowHeight = 20
        rCur = rCur + 1
    Next k

    Call OptFin
    If mostrarMsg Then
        MsgBox "Comparación completada: Similitud tecnológica del " & Format(jaccard, "0.0") & "% (" & nComun & " herramientas compartidas).", _
               vbInformation, "EFI Comparador"
    End If
    Exit Sub
EH:
    Call OptFin
    MsgBox "Error en CompararDosCargos: " & Err.Description, vbCritical, "EFI Comparador"
End Sub

Public Sub ActualizarRadarBrechas(Optional ByVal mostrarMsg As Boolean = True)
    On Error GoTo EH
    Dim wsRad As Worksheet
    Dim loBr As ListObject, loKb As ListObject
    Dim arrBr As Variant, arrKb As Variant
    Dim r As Long, rCur As Long, ultFila As Long

    Call OptInicio
    Set wsRad = ThisWorkbook.Worksheets("04_RADAR_BRECHAS_KANBAN")
    Set loBr = ObtenerTbl("08_DATA_BRECHAS", "tblCmdBrechas")
    Set loKb = ObtenerTbl("09_DATA_KANBAN", "tblCmdKanban")
    arrBr = loBr.DataBodyRange.Value2
    arrKb = loKb.DataBodyRange.Value2

    ultFila = wsRad.Cells(wsRad.Rows.Count, 2).End(xlUp).Row
    If ultFila < 7 Then ultFila = 7
    wsRad.Range("B7:J" & (ultFila + 20)).UnMerge
    wsRad.Range("B7:J" & (ultFila + 20)).Clear

    ' Resumen de Brechas por Área y Severidad
    Dim dAlta As Object: Set dAlta = CreateObject("Scripting.Dictionary")
    Dim dMedia As Object: Set dMedia = CreateObject("Scripting.Dictionary")
    Dim dBaja As Object: Set dBaja = CreateObject("Scripting.Dictionary")
    Dim dAreas As Object: Set dAreas = CreateObject("Scripting.Dictionary")

    Dim cSev As Long: cSev = ColIdx(loBr, "Severidad")
    Dim cAr As Long: cAr = ColIdx(loBr, "Área (Carpeta)")
    For r = 1 To UBound(arrBr, 1)
        Dim ar As String: ar = TxtSeg(arrBr(r, cAr))
        Dim sv As String: sv = TxtSeg(arrBr(r, cSev))
        If ar <> "" Then
            dAreas(ar) = 1
            If sv = "Alta" Then dAlta(ar) = NumSeg(dAlta(ar)) + 1
            If sv = "Media" Then dMedia(ar) = NumSeg(dMedia(ar)) + 1
            If sv = "Baja" Then dBaja(ar) = NumSeg(dBaja(ar)) + 1
        End If
    Next r

    rCur = 7
    PintarBanda wsRad, rCur, 2, 8, "RADAR DE RIESGOS Y BRECHAS DE AUDITORÍA POR ÁREA", RGB(15, 23, 42)
    rCur = rCur + 1
    wsRad.Cells(rCur, 2).Value = "Área"
    wsRad.Cells(rCur, 3).Value = "Brechas Alta"
    wsRad.Cells(rCur, 4).Value = "Brechas Media"
    wsRad.Cells(rCur, 5).Value = "Brechas Baja"
    wsRad.Cells(rCur, 6).Value = "Total Brechas"
    wsRad.Cells(rCur, 7).Value = "Índice Riesgo"
    wsRad.Cells(rCur, 8).Value = "Prioridad de Intervención"
    With wsRad.Range("B" & rCur & ":H" & rCur)
        .Font.Bold = True: .Font.Color = RGB(255, 255, 255): .Interior.Color = RGB(30, 58, 138): .HorizontalAlignment = xlCenter
    End With
    rCur = rCur + 1

    Dim k As Variant
    For Each k In dAreas.Keys
        Dim nA As Long: nA = CLng(NumSeg(dAlta(k)))
        Dim nM As Long: nM = CLng(NumSeg(dMedia(k)))
        Dim nB As Long: nB = CLng(NumSeg(dBaja(k)))
        Dim tot As Long: tot = nA + nM + nB
        Dim score As Long: score = (nA * 5) + (nM * 3) + nB
        wsRad.Cells(rCur, 2).Value = CStr(k): wsRad.Cells(rCur, 2).Font.Bold = True
        wsRad.Cells(rCur, 3).Value = nA: wsRad.Cells(rCur, 3).HorizontalAlignment = xlCenter
        wsRad.Cells(rCur, 4).Value = nM: wsRad.Cells(rCur, 4).HorizontalAlignment = xlCenter
        wsRad.Cells(rCur, 5).Value = nB: wsRad.Cells(rCur, 5).HorizontalAlignment = xlCenter
        wsRad.Cells(rCur, 6).Value = tot: wsRad.Cells(rCur, 6).HorizontalAlignment = xlCenter: wsRad.Cells(rCur, 6).Font.Bold = True
        wsRad.Cells(rCur, 7).Value = score: wsRad.Cells(rCur, 7).HorizontalAlignment = xlCenter
        If score >= 35 Then
            wsRad.Cells(rCur, 8).Value = "CRÍTICA (Intervención Inmediata)"
            wsRad.Cells(rCur, 8).Interior.Color = RGB(254, 226, 226): wsRad.Cells(rCur, 8).Font.Color = RGB(153, 27, 27)
        ElseIf score >= 15 Then
            wsRad.Cells(rCur, 8).Value = "ALTA (Plan Semanal)"
            wsRad.Cells(rCur, 8).Interior.Color = RGB(254, 243, 199): wsRad.Cells(rCur, 8).Font.Color = RGB(146, 64, 14)
        Else
            wsRad.Cells(rCur, 8).Value = "CONTROLADA"
            wsRad.Cells(rCur, 8).Interior.Color = RGB(209, 250, 229): wsRad.Cells(rCur, 8).Font.Color = RGB(6, 95, 70)
        End If
        wsRad.Cells(rCur, 8).Font.Bold = True
        EstilarBordes wsRad.Range("B" & rCur & ":H" & rCur)
        rCur = rCur + 1
    Next k

    ' Monitor Kanban de Cohorte Activa
    rCur = rCur + 2
    PintarBanda wsRad, rCur, 2, 9, "MONITOR DE COHORTE KANBAN & ALERTAS TTP (TIME-TO-PRODUCTIVITY)", RGB(14, 165, 233)
    rCur = rCur + 1
    wsRad.Cells(rCur, 2).Value = "ID"
    wsRad.Cells(rCur, 3).Value = "Área"
    wsRad.Cells(rCur, 4).Value = "Cargo"
    wsRad.Cells(rCur, 5).Value = "Sprint Actual"
    wsRad.Cells(rCur, 6).Value = "% Avance"
    wsRad.Cells(rCur, 7).Value = "Desv. TTP"
    wsRad.Cells(rCur, 8).Value = "Semáforo"
    wsRad.Cells(rCur, 9).Value = "Bloqueo / Alerta"
    With wsRad.Range("B" & rCur & ":I" & rCur)
        .Font.Bold = True: .Font.Color = RGB(255, 255, 255): .Interior.Color = RGB(15, 23, 42): .HorizontalAlignment = xlCenter
    End With
    rCur = rCur + 1

    Dim kID As Long: kID = ColIdx(loKb, "ID_Colaborador")
    Dim kAr As Long: kAr = ColIdx(loKb, "Área (Carpeta)")
    Dim kCg As Long: kCg = ColIdx(loKb, "Cargo")
    Dim kSp As Long: kSp = ColIdx(loKb, "Sprint_Actual")
    Dim kAv As Long: kAv = ColIdx(loKb, "%_Avance")
    Dim kDv As Long: kDv = ColIdx(loKb, "Desviación_TTP")
    Dim kSm As Long: kSm = ColIdx(loKb, "Semáforo_Estado")
    Dim kBl As Long: kBl = ColIdx(loKb, "Bloqueos_Alertas")

    For r = 1 To UBound(arrKb, 1)
        wsRad.Cells(rCur, 2).Value = TxtSeg(arrKb(r, kID))
        wsRad.Cells(rCur, 3).Value = TxtSeg(arrKb(r, kAr))
        wsRad.Cells(rCur, 4).Value = TxtSeg(arrKb(r, kCg))
        wsRad.Cells(rCur, 5).Value = TxtSeg(arrKb(r, kSp))
        wsRad.Cells(rCur, 6).Value = NumSeg(arrKb(r, kAv)): wsRad.Cells(rCur, 6).NumberFormat = "0.0%"
        wsRad.Cells(rCur, 7).Value = NumSeg(arrKb(r, kDv))
        Dim sem As String: sem = TxtSeg(arrKb(r, kSm))
        wsRad.Cells(rCur, 8).Value = sem: wsRad.Cells(rCur, 8).Font.Bold = True: wsRad.Cells(rCur, 8).HorizontalAlignment = xlCenter
        If InStr(1, sem, "LIBERADO", vbTextCompare) > 0 Or InStr(1, sem, "EN TIEMPO", vbTextCompare) > 0 Then
            wsRad.Cells(rCur, 8).Interior.Color = RGB(209, 250, 229): wsRad.Cells(rCur, 8).Font.Color = RGB(6, 95, 70)
        ElseIf InStr(1, sem, "RETRASO", vbTextCompare) > 0 Or InStr(1, sem, "BLOQUE", vbTextCompare) > 0 Then
            wsRad.Cells(rCur, 8).Interior.Color = RGB(254, 226, 226): wsRad.Cells(rCur, 8).Font.Color = RGB(153, 27, 27)
        Else
            wsRad.Cells(rCur, 8).Interior.Color = RGB(254, 243, 199)
        End If
        wsRad.Cells(rCur, 9).Value = TxtSeg(arrKb(r, kBl))
        EstilarBordes wsRad.Range("B" & rCur & ":I" & rCur)
        rCur = rCur + 1
    Next r

    Call OptFin
    If mostrarMsg Then
        MsgBox "Radar de Brechas y Monitor Kanban actualizados correctamente.", vbInformation, "EFI Radar"
    End If
    Exit Sub
EH:
    Call OptFin
    MsgBox "Error en ActualizarRadarBrechas: " & Err.Description, vbCritical, "EFI Radar"
End Sub

Public Sub ExportarInformeComandoPDF()
    On Error GoTo EH
    Dim rutaPDF As String
    rutaPDF = ThisWorkbook.Path & "\Informe_Centro_Comando_EFI_" & Format(Date, "yyyymmdd") & ".pdf"
    Dim hojas As Variant
    hojas = Array("00_CENTRO_COMANDO", "01_SIMULADOR_COHORTE", "02_MATRIZ_SOFTWARE", "03_COMPARADOR_CARGOS", "04_RADAR_BRECHAS_KANBAN")
    Dim h As Variant
    For Each h In hojas
        With ThisWorkbook.Worksheets(CStr(h)).PageSetup
            .Orientation = xlLandscape
            .Zoom = False
            .FitToPagesWide = 1
            .FitToPagesTall = False
        End With
    Next h
    ThisWorkbook.Sheets(hojas).Select
    ActiveSheet.ExportAsFixedFormat Type:=xlTypePDF, Filename:=rutaPDF, Quality:=xlQualityStandard, OpenAfterPublish:=True
    ThisWorkbook.Worksheets("00_CENTRO_COMANDO").Select
    MsgBox "Informe Ejecutivo PDF generado en:" & vbCrLf & rutaPDF, vbInformation, "EFI PDF"
    Exit Sub
EH:
    ThisWorkbook.Worksheets("00_CENTRO_COMANDO").Select
    MsgBox "Error al exportar PDF: " & Err.Description, vbCritical, "EFI PDF"
End Sub