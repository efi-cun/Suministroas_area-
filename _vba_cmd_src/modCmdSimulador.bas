Attribute VB_Name = "modCmdSimulador"
Option Explicit

Public Sub AbrirSimuladorCohorte()
    On Error GoTo EH
    frmSimuladorCohorte.Show
    Exit Sub
EH:
    MsgBox "No se pudo abrir el Simulador de Cohorte: " & Err.Description, vbExclamation, "EFI Simulador"
End Sub

Public Sub SimularAreaCompletaRapida()
    On Error GoTo EH
    Dim wsSim As Worksheet
    Dim loCargos As ListObject
    Dim areaSel As String, fechaIni As Date, horasDia As Double, incTransv As Boolean
    Dim arr As Variant
    Dim r As Long, cID As Long, cArea As Long
    Dim ids As String, cants As String

    Set wsSim = ThisWorkbook.Worksheets("01_SIMULADOR_COHORTE")
    areaSel = TxtSeg(wsSim.Range("C5").Value)
    If areaSel = "" Then areaSel = "CAPITAL SOCIAL"
    If IsDate(wsSim.Range("C6").Value) Then
        fechaIni = CDate(wsSim.Range("C6").Value)
    Else
        fechaIni = Date
        wsSim.Range("C6").Value = fechaIni
    End If
    horasDia = NumSeg(wsSim.Range("E5").Value, 7.5)
    If horasDia <= 0 Then horasDia = 7.5
    incTransv = (UCase(Left(TxtSeg(wsSim.Range("E6").Value), 1)) <> "N")

    Set loCargos = ObtenerTbl("05_DATA_CARGOS", "tblCmdCargos")
    arr = loCargos.DataBodyRange.Value2
    cID = ColIdx(loCargos, "ID_Cargo")
    cArea = ColIdx(loCargos, "Área (Carpeta)")

    ids = "": cants = ""
    Dim cont As Long: cont = 0
    For r = 1 To UBound(arr, 1)
        If TxtSeg(arr(r, cArea)) = areaSel Or areaSel = "(Todas las Áreas)" Then
            ids = IIf(ids = "", TxtSeg(arr(r, cID)), ids & "," & TxtSeg(arr(r, cID)))
            cants = IIf(cants = "", "1", cants & ",1")
            cont = cont + 1
            If cont >= 30 Then Exit For
        End If
    Next r

    If ids = "" Then
        MsgBox "No se encontraron cargos para el área '" & areaSel & "'.", vbExclamation, "EFI Simulador"
        Exit Sub
    End If

    EjecutarSimulacionCohorte ids, cants, fechaIni, horasDia, incTransv, False
    Exit Sub
EH:
    MsgBox "Error en SimularAreaCompletaRapida: " & Err.Description, vbCritical, "EFI Simulador"
End Sub

Public Sub EjecutarSimulacionCohorte(ByVal idsCsv As String, ByVal cantsCsv As String, _
                                      ByVal fechaIni As Date, ByVal horasDia As Double, _
                                      ByVal incTransv As Boolean, Optional ByVal mostrarMsg As Boolean = True)
    On Error GoTo EH
    Dim wsSim As Worksheet
    Dim loCargos As ListObject, loRutas As ListObject
    Dim arrC As Variant, arrR As Variant
    Dim vIds() As String, vCants() As String
    Dim i As Long, r As Long, rCur As Long, ultFila As Long, dIdx As Long

    Call OptInicio
    Application.StatusBar = "Calculando simulación Gantt y capacidad de formadores..."

    Set wsSim = ThisWorkbook.Worksheets("01_SIMULADOR_COHORTE")
    Set loCargos = ObtenerTbl("05_DATA_CARGOS", "tblCmdCargos")
    Set loRutas = ObtenerTbl("07_DATA_RUTAS", "tblCmdRutas")
    arrC = loCargos.DataBodyRange.Value2
    arrR = loRutas.DataBodyRange.Value2

    Dim cID As Long: cID = ColIdx(loCargos, "ID_Cargo")
    Dim cArea As Long: cArea = ColIdx(loCargos, "Área (Carpeta)")
    Dim cCargo As Long: cCargo = ColIdx(loCargos, "Cargo")
    Dim cSub As Long: cSub = ColIdx(loCargos, "Sub_Rol")
    Dim cSW As Long: cSW = ColIdx(loCargos, "Cant_Software")

    Dim rtID As Long: rtID = ColIdx(loRutas, "ID_Cargo")
    Dim rtSp As Long: rtSp = ColIdx(loRutas, "Sprint_Ágil")
    Dim rtAlc As Long: rtAlc = ColIdx(loRutas, "Alcance")
    Dim rtHrs As Long: rtHrs = ColIdx(loRutas, "Duración_Horas")

    vIds = Split(idsCsv, ",")
    vCants = Split(cantsCsv, ",")
    Dim nCargos As Long: nCargos = UBound(vIds) - LBound(vIds) + 1

    ' Diccionarios de horas por cargo y sprint
    Dim dictS0 As Object, dictS1 As Object, dictS2 As Object, dictS3 As Object, dictS4 As Object, dictTI As Object
    Set dictS0 = CreateObject("Scripting.Dictionary")
    Set dictS1 = CreateObject("Scripting.Dictionary")
    Set dictS2 = CreateObject("Scripting.Dictionary")
    Set dictS3 = CreateObject("Scripting.Dictionary")
    Set dictS4 = CreateObject("Scripting.Dictionary")
    Set dictTI = CreateObject("Scripting.Dictionary")

    For r = 1 To UBound(arrR, 1)
        Dim rId As String: rId = TxtSeg(arrR(r, rtID))
        Dim sp As String: sp = TxtSeg(arrR(r, rtSp))
        Dim alc As String: alc = TxtSeg(arrR(r, rtAlc))
        Dim h As Double: h = NumSeg(arrR(r, rtHrs), 0#)
        If incTransv Or InStr(1, alc, "Transversal", vbTextCompare) = 0 Or Left(sp, 8) = "Sprint 0" Then
            If Left(sp, 8) = "Sprint 0" Then
                dictS0(rId) = NumSeg(dictS0(rId)) + h
                dictTI(rId) = NumSeg(dictTI(rId)) + 1
            ElseIf Left(sp, 8) = "Sprint 1" Then
                dictS1(rId) = NumSeg(dictS1(rId)) + h
            ElseIf Left(sp, 8) = "Sprint 2" Then
                dictS2(rId) = NumSeg(dictS2(rId)) + h
            ElseIf Left(sp, 8) = "Sprint 3" Then
                dictS3(rId) = NumSeg(dictS3(rId)) + h
            Else
                dictS4(rId) = NumSeg(dictS4(rId)) + h
            End If
        End If
    Next r

    ' Limpiar zona de resultados desde fila 10
    ultFila = wsSim.Cells(wsSim.Rows.Count, 2).End(xlUp).Row
    If ultFila < 10 Then ultFila = 10
    With wsSim.Range("B10:Z" & (ultFila + 25))
        .UnMerge
        .Clear
    End With

    ' Máximo días para Gantt (15 días hábiles: Día 0 .. Día 14)
    Const MAX_DIAS As Long = 15
    Dim cargaDia() As Double
    ReDim cargaDia(0 To MAX_DIAS - 1)
    Dim totalPersonas As Long: totalPersonas = 0
    Dim totalHorasCohorte As Double: totalHorasCohorte = 0#
    Dim totalTicketsTI As Long: totalTicketsTI = 0
    Dim maxFechaFin As Date: maxFechaFin = fechaIni

    rCur = 12
    PintarBanda wsSim, rCur, 2, 11 + MAX_DIAS, "CRONOGRAMA GANTT DE COHORTE & CARGA DIARIA DE FORMADORES (S0=Pre-boarding | S1=Cultura | S2=Core | S3=Tec | S4=OJT)", RGB(15, 23, 42)
    rCur = rCur + 1

    ' Cabeceras de tabla Gantt
    wsSim.Cells(rCur, 2).Value = "ID"
    wsSim.Cells(rCur, 3).Value = "Área"
    wsSim.Cells(rCur, 4).Value = "Cargo"
    wsSim.Cells(rCur, 5).Value = "Ingresos"
    wsSim.Cells(rCur, 6).Value = "Accesos TI"
    wsSim.Cells(rCur, 7).Value = "Horas/Pers"
    wsSim.Cells(rCur, 8).Value = "Horas Coh."
    wsSim.Cells(rCur, 9).Value = "Días Háb."
    wsSim.Cells(rCur, 10).Value = "Fin Estimado"
    wsSim.Cells(rCur, 11).Value = "Estado Carga"
    For dIdx = 0 To MAX_DIAS - 1
        Dim dtD As Date
        If dIdx = 0 Then
            wsSim.Cells(rCur, 12 + dIdx).Value = "Día 0" & vbLf & "TI"
        Else
            dtD = SumarDiasHabiles(fechaIni, dIdx - 1)
            wsSim.Cells(rCur, 12 + dIdx).Value = "D" & dIdx & vbLf & Format(dtD, "dd/mm")
        End If
    Next dIdx
    With wsSim.Range(wsSim.Cells(rCur, 2), wsSim.Cells(rCur, 11 + MAX_DIAS))
        .Font.Name = "Segoe UI": .Font.Size = 9: .Font.Bold = True
        .Font.Color = RGB(255, 255, 255): .Interior.Color = RGB(30, 58, 138)
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter: .WrapText = True
    End With
    wsSim.Rows(rCur).RowHeight = 28
    rCur = rCur + 1

    For i = LBound(vIds) To UBound(vIds)
        Dim idBusc As String: idBusc = Trim(vIds(i))
        Dim cantPers As Long: cantPers = CLng(NumSeg(vCants(i), 1))
        If cantPers < 1 Then cantPers = 1

        Dim nomArea As String, nomCargo As String, subRol As String
        nomArea = "": nomCargo = "": subRol = ""
        For r = 1 To UBound(arrC, 1)
            If TxtSeg(arrC(r, cID)) = idBusc Then
                nomArea = TxtSeg(arrC(r, cArea))
                nomCargo = TxtSeg(arrC(r, cCargo))
                subRol = TxtSeg(arrC(r, cSub))
                Exit For
            End If
        Next r

        If nomCargo <> "" Then
            Dim h0 As Double: h0 = NumSeg(dictS0(idBusc))
            Dim h1 As Double: h1 = NumSeg(dictS1(idBusc))
            Dim h2 As Double: h2 = NumSeg(dictS2(idBusc))
            Dim h3 As Double: h3 = NumSeg(dictS3(idBusc))
            Dim h4 As Double: h4 = NumSeg(dictS4(idBusc))
            Dim nTI As Long: nTI = CLng(NumSeg(dictTI(idBusc)))
            Dim hForm As Double: hForm = h1 + h2 + h3 + h4
            Dim hTotPers As Double: hTotPers = h0 + hForm
            Dim diasReq As Long: diasReq = Application.WorksheetFunction.RoundUp(IIf(hForm > 0, hForm / horasDia, 1), 0)
            Dim fFin As Date: fFin = SumarDiasHabiles(fechaIni, IIf(diasReq > 1, diasReq - 1, 0))
            If fFin > maxFechaFin Then maxFechaFin = fFin

            totalPersonas = totalPersonas + cantPers
            totalHorasCohorte = totalHorasCohorte + (hTotPers * cantPers)
            totalTicketsTI = totalTicketsTI + (nTI * cantPers)

            wsSim.Cells(rCur, 2).Value = idBusc
            wsSim.Cells(rCur, 3).Value = nomArea
            wsSim.Cells(rCur, 4).Value = IIf(subRol <> "", nomCargo & " [" & subRol & "]", nomCargo)
            wsSim.Cells(rCur, 5).Value = cantPers
            wsSim.Cells(rCur, 6).Value = nTI * cantPers
            wsSim.Cells(rCur, 7).Value = Round(hTotPers, 1)
            wsSim.Cells(rCur, 8).Value = Round(hTotPers * cantPers, 1)
            wsSim.Cells(rCur, 9).Value = diasReq
            wsSim.Cells(rCur, 10).Value = Format(fFin, "yyyy-mm-dd")
            wsSim.Cells(rCur, 11).Value = IIf(diasReq > 12, "Ruta Extensa", IIf(diasReq >= 8, "Estándar", "Ágil"))

            wsSim.Cells(rCur, 2).HorizontalAlignment = xlCenter
            wsSim.Cells(rCur, 5).HorizontalAlignment = xlCenter
            wsSim.Cells(rCur, 6).HorizontalAlignment = xlCenter
            wsSim.Cells(rCur, 7).NumberFormat = "0.0 ""h"""
            wsSim.Cells(rCur, 8).NumberFormat = "0.0 ""h"""
            wsSim.Cells(rCur, 9).HorizontalAlignment = xlCenter
            wsSim.Cells(rCur, 10).HorizontalAlignment = xlCenter
            wsSim.Cells(rCur, 11).HorizontalAlignment = xlCenter

            ' Pintar Gantt día por día según sprint acumulado
            If h0 > 0 Then
                wsSim.Cells(rCur, 12).Value = "S0"
                wsSim.Cells(rCur, 12).Interior.Color = RGB(100, 116, 139)
                wsSim.Cells(rCur, 12).Font.Color = RGB(255, 255, 255)
                wsSim.Cells(rCur, 12).Font.Bold = True
                wsSim.Cells(rCur, 12).HorizontalAlignment = xlCenter
                cargaDia(0) = cargaDia(0) + (h0 * cantPers)
            End If

            Dim hCum As Double: hCum = 0#
            For dIdx = 1 To MAX_DIAS - 1
                Dim cellG As Range: Set cellG = wsSim.Cells(rCur, 12 + dIdx)
                If dIdx <= diasReq Then
                    Dim hMid As Double: hMid = ((dIdx - 0.5) * horasDia)
                    If hMid > hForm Then hMid = hForm
                    Dim hEsteDia As Double: hEsteDia = IIf(dIdx < diasReq, horasDia, hForm - ((diasReq - 1) * horasDia))
                    If hEsteDia < 0 Then hEsteDia = 0
                    cargaDia(dIdx) = cargaDia(dIdx) + (hEsteDia * cantPers)

                    If hMid <= h1 Then
                        cellG.Value = "S1": cellG.Interior.Color = RGB(14, 165, 233)
                    ElseIf hMid <= h1 + h2 Then
                        cellG.Value = "S2": cellG.Interior.Color = RGB(79, 70, 229)
                    ElseIf hMid <= h1 + h2 + h3 Then
                        cellG.Value = "S3": cellG.Interior.Color = RGB(16, 185, 129)
                    Else
                        cellG.Value = "S4": cellG.Interior.Color = RGB(245, 158, 11)
                    End If
                    cellG.Font.Color = RGB(255, 255, 255)
                    cellG.Font.Bold = True
                    cellG.HorizontalAlignment = xlCenter
                Else
                    cellG.Value = ""
                    cellG.Interior.Color = RGB(248, 250, 252)
                End If
            Next dIdx

            EstilarBordes wsSim.Range(wsSim.Cells(rCur, 2), wsSim.Cells(rCur, 11 + MAX_DIAS))
            wsSim.Rows(rCur).RowHeight = 20
            rCur = rCur + 1
        End If
    Next i

    ' Fila resumen de Carga Diaria de Formadores / Mentores
    wsSim.Range(wsSim.Cells(rCur, 2), wsSim.Cells(rCur, 4)).Merge
    wsSim.Cells(rCur, 2).Value = "CARGA TOTAL HORAS-COHORTE POR DÍA"
    wsSim.Cells(rCur, 5).Value = totalPersonas
    wsSim.Cells(rCur, 6).Value = totalTicketsTI
    wsSim.Cells(rCur, 8).Value = Round(totalHorasCohorte, 1)
    wsSim.Cells(rCur, 10).Value = Format(maxFechaFin, "yyyy-mm-dd")

    Dim maxDiaCarga As Double: maxDiaCarga = 0#
    For dIdx = 0 To MAX_DIAS - 1
        If cargaDia(dIdx) > maxDiaCarga Then maxDiaCarga = cargaDia(dIdx)
    Next dIdx
    For dIdx = 0 To MAX_DIAS - 1
        wsSim.Cells(rCur, 12 + dIdx).Value = Round(cargaDia(dIdx), 1)
        wsSim.Cells(rCur, 12 + dIdx).NumberFormat = "0.0"
        wsSim.Cells(rCur, 12 + dIdx).HorizontalAlignment = xlCenter
        wsSim.Cells(rCur, 12 + dIdx).Interior.Color = ColorCalor(cargaDia(dIdx), maxDiaCarga)
    Next dIdx
    With wsSim.Range(wsSim.Cells(rCur, 2), wsSim.Cells(rCur, 11 + MAX_DIAS))
        .Font.Bold = True
        .VerticalAlignment = xlCenter
    End With
    wsSim.Range(wsSim.Cells(rCur, 2), wsSim.Cells(rCur, 11)).Interior.Color = RGB(226, 232, 240)
    EstilarBordes wsSim.Range(wsSim.Cells(rCur, 2), wsSim.Cells(rCur, 11 + MAX_DIAS))
    wsSim.Rows(rCur).RowHeight = 24

    ' Tarjetas Resumen en Fila 10
    wsSim.Range("B10").Value = "Total Ingresos Simulados:"
    wsSim.Range("C10").Value = totalPersonas & " personas"
    wsSim.Range("D10").Value = "Carga Total Cohorte:"
    wsSim.Range("E10").Value = Format(totalHorasCohorte, "#,##0.0") & " horas"
    wsSim.Range("F10").Value = "Tickets TI Pre-boarding:"
    wsSim.Range("G10").Value = totalTicketsTI & " accesos"
    wsSim.Range("H10").Value = "Pico Máximo Diario:"
    wsSim.Range("I10").Value = Format(maxDiaCarga, "#,##0.0") & " h/día"
    wsSim.Range("J10").Value = "Fecha Liberación Cohorte:"
    wsSim.Range("K10").Value = Format(maxFechaFin, "yyyy-mm-dd")
    With wsSim.Range("B10:K10")
        .Font.Name = "Segoe UI": .Font.Size = 9.5
        .Interior.Color = RGB(239, 246, 255)
        .VerticalAlignment = xlCenter
    End With
    wsSim.Range("B10").Font.Bold = True: wsSim.Range("D10").Font.Bold = True: wsSim.Range("F10").Font.Bold = True: wsSim.Range("H10").Font.Bold = True: wsSim.Range("J10").Font.Bold = True
    EstilarBordes wsSim.Range("B10:K10")
    wsSim.Rows(10).RowHeight = 22

    Call OptFin
    If mostrarMsg Then
        MsgBox "Simulación generada para " & totalPersonas & " personas (" & Format(totalHorasCohorte, "#,##0.0") & " horas totales)." & vbCrLf & _
               "Tickets TI Sprint 0 requeridos: " & totalTicketsTI & " | Pico diario: " & Format(maxDiaCarga, "0.0") & " h.", _
               vbInformation, "EFI Simulador de Cohorte"
    End If
    Exit Sub
EH:
    Call OptFin
    MsgBox "Error en EjecutarSimulacionCohorte: " & Err.Description, vbCritical, "EFI Simulador"
End Sub