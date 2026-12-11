Attribute VB_Name = "modCmdUtils"
Option Explicit

Private mPrevScreen As Boolean
Private mPrevEvents As Boolean
Private mPrevCalc As XlCalculation

Public Sub OptInicio()
    On Error Resume Next
    mPrevScreen = Application.ScreenUpdating
    mPrevEvents = Application.EnableEvents
    mPrevCalc = Application.Calculation
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    Application.DisplayAlerts = False
End Sub

Public Sub OptFin()
    On Error Resume Next
    Application.Calculation = mPrevCalc
    Application.EnableEvents = mPrevEvents
    Application.ScreenUpdating = mPrevScreen
    Application.DisplayAlerts = True
    Application.StatusBar = False
End Sub

Public Function TxtSeg(ByVal v As Variant) As String
    On Error GoTo EH
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then
        TxtSeg = ""
    Else
        TxtSeg = Trim(CStr(v))
    End If
    Exit Function
EH:
    TxtSeg = ""
End Function

Public Function NumSeg(ByVal v As Variant, Optional ByVal defVal As Double = 0#) As Double
    On Error GoTo EH
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then
        NumSeg = defVal
    ElseIf IsNumeric(v) Then
        NumSeg = CDbl(v)
    Else
        NumSeg = defVal
    End If
    Exit Function
EH:
    NumSeg = defVal
End Function

Public Function SumarDiasHabiles(ByVal fechaInicio As Date, ByVal diasHabiles As Long) As Date
    Dim d As Date
    Dim cont As Long
    d = fechaInicio
    Do While Weekday(d, vbMonday) > 5
        d = DateAdd("d", 1, d)
    Loop
    cont = 0
    Do While cont < diasHabiles
        d = DateAdd("d", 1, d)
        If Weekday(d, vbMonday) <= 5 Then
            cont = cont + 1
        End If
    Loop
    SumarDiasHabiles = d
End Function

Public Function ObtenerTbl(ByVal hoja As String, ByVal tbl As String) As ListObject
    On Error GoTo EH
    Set ObtenerTbl = ThisWorkbook.Worksheets(hoja).ListObjects(tbl)
    Exit Function
EH:
    Set ObtenerTbl = Nothing
End Function

Public Function ColIdx(ByVal lo As ListObject, ByVal nombreCol As String) As Long
    On Error GoTo EH
    ColIdx = lo.ListColumns(nombreCol).Index
    Exit Function
EH:
    ColIdx = 0
End Function

Public Function ColorCalor(ByVal valor As Double, ByVal maxVal As Double) As Long
    Dim ratio As Double
    Dim r As Long, g As Long, b As Long
    If maxVal <= 0 Or valor <= 0 Then
        ColorCalor = RGB(248, 250, 252)
        Exit Function
    End If
    ratio = valor / maxVal
    If ratio > 1 Then ratio = 1
    If ratio < 0.5 Then
        ' De azul muy claro (#EFF6FF) a cyan/teal (#67E8F9)
        Dim t1 As Double: t1 = ratio * 2#
        r = CLng(239 + (103 - 239) * t1)
        g = CLng(246 + (232 - 246) * t1)
        b = CLng(255 + (249 - 255) * t1)
    Else
        ' De cyan/teal (#67E8F9) a esmeralda intenso (#10B981)
        Dim t2 As Double: t2 = (ratio - 0.5) * 2#
        r = CLng(103 + (16 - 103) * t2)
        g = CLng(232 + (185 - 232) * t2)
        b = CLng(249 + (129 - 249) * t2)
    End If
    ColorCalor = RGB(r, g, b)
End Function

Public Sub EstilarBordes(ByVal rng As Range)
    With rng.Borders
        .LineStyle = xlContinuous
        .Color = RGB(203, 213, 225)
        .Weight = xlThin
    End With
End Sub

Public Sub PintarBanda(ByVal ws As Worksheet, ByVal fila As Long, ByVal colIni As Long, ByVal colFin As Long, ByVal titulo As String, ByVal bgColor As Long)
    Dim rng As Range
    Set rng = ws.Range(ws.Cells(fila, colIni), ws.Cells(fila, colFin))
    rng.Merge
    With ws.Cells(fila, colIni)
        .Value = titulo
        .Font.Name = "Segoe UI"
        .Font.Size = 11
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = bgColor
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .IndentLevel = 1
    End With
    ws.Rows(fila).RowHeight = 25
End Sub

Public Function JsonEscape(ByVal s As String) As String
    Dim res As String
    res = s
    res = Replace(res, "\", "\\")
    res = Replace(res, """", "\""")
    res = Replace(res, vbCrLf, "\n")
    res = Replace(res, vbCr, "\n")
    res = Replace(res, vbLf, "\n")
    res = Replace(res, vbTab, "\t")
    res = Replace(res, "</", "<\/")
    JsonEscape = res
End Function