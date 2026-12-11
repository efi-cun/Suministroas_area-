Attribute VB_Name = "modCmdSincronizacion"
Option Explicit

Public Sub IrAHojaCmd(ByVal nombreHoja As String)
    On Error Resume Next
    ThisWorkbook.Worksheets(nombreHoja).Activate
    ThisWorkbook.Worksheets(nombreHoja).Range("A1").Select
End Sub

Public Sub IrACentroComando(): IrAHojaCmd "00_CENTRO_COMANDO": End Sub
Public Sub IrASimulador(): IrAHojaCmd "01_SIMULADOR_COHORTE": End Sub
Public Sub IrAMatrizSW(): IrAHojaCmd "02_MATRIZ_SOFTWARE": End Sub
Public Sub IrAComparador(): IrAHojaCmd "03_COMPARADOR_CARGOS": End Sub
Public Sub IrARadar(): IrAHojaCmd "04_RADAR_BRECHAS_KANBAN": End Sub
Public Sub IrADataCargos(): IrAHojaCmd "05_DATA_CARGOS": End Sub

Public Sub AbrirPortalHTML()
    On Error GoTo EH
    Dim rutaHTML As String
    rutaHTML = ThisWorkbook.Path & "\EFI_Portal_Interactivo.html"
    If Dir(rutaHTML) = "" Then
        MsgBox "No se encontró el portal HTML en:" & vbCrLf & rutaHTML, vbExclamation, "EFI Portal Web"
        Exit Sub
    End If
    ThisWorkbook.FollowHyperlink Address:=rutaHTML, NewWindow:=True
    Exit Sub
EH:
    On Error Resume Next
    CreateObject("Shell.Application").ShellExecute rutaHTML
End Sub

Public Sub SincronizarDesdeMaestro()
    On Error GoTo EH
    Dim rutaMaestro As String
    Dim wbSrc As Workbook
    Dim yaAbierto As Boolean
    Dim wb As Workbook

    rutaMaestro = ThisWorkbook.Path & "\EFI_Planificador_Rutas_Formacion.xlsm"
    If Dir(rutaMaestro) = "" Then
        MsgBox "No se encontró el libro maestro en:" & vbCrLf & rutaMaestro, vbExclamation, "EFI Sincronización"
        Exit Sub
    End If

    Call OptInicio
    Application.StatusBar = "Sincronizando bases desde EFI_Planificador_Rutas_Formacion.xlsm..."

    yaAbierto = False
    For Each wb In Application.Workbooks
        If UCase(wb.Name) = "EFI_PLANIFICADOR_RUTAS_FORMACION.XLSM" Then
            Set wbSrc = wb
            yaAbierto = True
            Exit For
        End If
    Next wb

    If Not yaAbierto Then
        Set wbSrc = Application.Workbooks.Open(Filename:=rutaMaestro, ReadOnly:=True, UpdateLinks:=0)
    End If

    CopiarTablaMaestro wbSrc, "01_BD_CARGOS", "tblCargos", "05_DATA_CARGOS", "tblCmdCargos"
    CopiarTablaMaestro wbSrc, "02_SOFTWARE_POR_CARGO", "tblSoftwarePorCargo", "06_DATA_SOFTWARE", "tblCmdSoftware"
    CopiarTablaMaestro wbSrc, "03_RUTAS_APRENDIZAJE_CARGO", "tblRutasAprendizaje", "07_DATA_RUTAS", "tblCmdRutas"
    CopiarTablaMaestro wbSrc, "04_AUDITORIA_BRECHAS", "tblBrechas", "08_DATA_BRECHAS", "tblCmdBrechas"
    CopiarTablaMaestro wbSrc, "06_KANBAN_SEGUIMIENTO", "tblKanban", "09_DATA_KANBAN", "tblCmdKanban"

    If Not yaAbierto Then
        wbSrc.Close SaveChanges:=False
    End If

    ThisWorkbook.Worksheets("00_CENTRO_COMANDO").Cells(3, 12).Value = Format(Now, "yyyy-mm-dd hh:nn")
    Application.CalculateFullRebuild
    Call OptFin

    GenerarMatrizSoftwareCalor False
    ActualizarRadarBrechas False

    MsgBox "Sincronización completada con éxito desde EFI_Planificador_Rutas_Formacion.xlsm." & vbCrLf & _
           "Todas las métricas, matrices y brechas han sido actualizadas.", vbInformation, "EFI Centro de Comando"
    Exit Sub
EH:
    Call OptFin
    MsgBox "Error durante sincronización: " & Err.Description, vbCritical, "EFI Sincronización"
End Sub

Private Sub CopiarTablaMaestro(ByVal wbSrc As Workbook, ByVal wsSrcName As String, ByVal tblSrcName As String, _
                               ByVal wsDstName As String, ByVal tblDstName As String)
    Dim loSrc As ListObject, loDst As ListObject
    Dim wsDst As Worksheet
    Dim arrDatos As Variant, arrHeaders As Variant
    Dim nRows As Long, nCols As Long

    Set loSrc = wbSrc.Worksheets(wsSrcName).ListObjects(tblSrcName)
    Set wsDst = ThisWorkbook.Worksheets(wsDstName)
    Set loDst = wsDst.ListObjects(tblDstName)

    nRows = loSrc.ListRows.Count
    nCols = loSrc.ListColumns.Count
    arrHeaders = loSrc.HeaderRowRange.Value2
    arrDatos = loSrc.DataBodyRange.Value2

    If Not loDst.DataBodyRange Is Nothing Then
        loDst.DataBodyRange.Delete
    End If
    loDst.Resize wsDst.Range(wsDst.Cells(2, 1), wsDst.Cells(nRows + 2, nCols))
    wsDst.Range(wsDst.Cells(2, 1), wsDst.Cells(2, nCols)).Value2 = arrHeaders
    wsDst.Range(wsDst.Cells(3, 1), wsDst.Cells(nRows + 2, nCols)).Value2 = arrDatos
End Sub

Public Sub ExportarPortalHTML()
    On Error GoTo EH
    Dim rutaHTML As String
    Dim stmRead As Object, stmWrite As Object, stmBin As Object
    Dim htmlText As String
    Dim posIni As Long, posFin As Long
    Dim markerIni As String, markerFin As String
    Dim jsonPayload As String

    rutaHTML = ThisWorkbook.Path & "\EFI_Portal_Interactivo.html"
    If Dir(rutaHTML) = "" Then
        MsgBox "No se encontró EFI_Portal_Interactivo.html en la carpeta del libro.", vbExclamation, "EFI Exportar HTML"
        Exit Sub
    End If

    Call OptInicio
    Application.StatusBar = "Generando paquete JSON actualizado para EFI_Portal_Interactivo.html..."

    Set stmRead = CreateObject("ADODB.Stream")
    stmRead.Type = 2
    stmRead.Charset = "utf-8"
    stmRead.Open
    stmRead.LoadFromFile rutaHTML
    htmlText = stmRead.ReadText(-1)
    stmRead.Close

    markerIni = "/*__EFI_DATA_START__*/"
    markerFin = "/*__EFI_DATA_END__*/"
    posIni = InStr(1, htmlText, markerIni, vbBinaryCompare)
    posFin = InStr(1, htmlText, markerFin, vbBinaryCompare)

    If posIni = 0 Or posFin = 0 Or posFin <= posIni Then
        Call OptFin
        MsgBox "No se encontraron los marcadores de datos dentro de EFI_Portal_Interactivo.html.", vbExclamation, "EFI Exportar HTML"
        Exit Sub
    End If

    jsonPayload = ConstruirJSONCompleto()

    Dim nuevoHTML As String
    nuevoHTML = Left(htmlText, posIni + Len(markerIni) - 1) & vbLf & _
                "window.EFI_RAW_DATA = " & jsonPayload & ";" & vbLf & _
                Mid(htmlText, posFin)

    ' Escribir UTF-8 sin BOM
    Set stmWrite = CreateObject("ADODB.Stream")
    stmWrite.Type = 2
    stmWrite.Charset = "utf-8"
    stmWrite.Open
    stmWrite.WriteText nuevoHTML
    stmWrite.Position = 3 ' Saltar BOM UTF-8

    Set stmBin = CreateObject("ADODB.Stream")
    stmBin.Type = 1
    stmBin.Open
    stmWrite.CopyTo stmBin
    stmBin.SaveToFile rutaHTML, 2
    stmBin.Close
    stmWrite.Close

    Call OptFin
    If MsgBox("Portal HTML actualizado con los datos actuales del libro." & vbCrLf & _
              "¿Deseas abrir EFI_Portal_Interactivo.html ahora?", vbQuestion + vbYesNo, "EFI Portal Web") = vbYes Then
        AbrirPortalHTML
    End If
    Exit Sub
EH:
    Call OptFin
    MsgBox "Error al actualizar HTML: " & Err.Description, vbCritical, "EFI Exportar HTML"
End Sub

Private Function ConstruirJSONCompleto() As String
    Dim sb() As String
    Dim idx As Long
    ReDim sb(1 To 20)
    idx = 0

    idx = idx + 1: sb(idx) = "{""meta"":{""generatedAt"":""" & Format(Now, "yyyy-mm-dd hh:nn:ss") & """,""sourceFile"":""EFI_Centro_Comando_Analitico.xlsm""},"
    idx = idx + 1: sb(idx) = """cargos"":" & TablaAJsonCompacto("05_DATA_CARGOS", "tblCmdCargos") & ","
    idx = idx + 1: sb(idx) = """software"":" & TablaAJsonCompacto("06_DATA_SOFTWARE", "tblCmdSoftware") & ","
    idx = idx + 1: sb(idx) = """rutas"":" & TablaAJsonCompacto("07_DATA_RUTAS", "tblCmdRutas") & ","
    idx = idx + 1: sb(idx) = """brechas"":" & TablaAJsonCompacto("08_DATA_BRECHAS", "tblCmdBrechas") & ","
    idx = idx + 1: sb(idx) = """kanban"":" & TablaAJsonCompacto("09_DATA_KANBAN", "tblCmdKanban") & "}"
    ReDim Preserve sb(1 To idx)
    ConstruirJSONCompleto = Join(sb, "")
End Function

Private Function TablaAJsonCompacto(ByVal hoja As String, ByVal tblName As String) As String
    Dim lo As ListObject
    Dim arrH As Variant, arrD As Variant
    Dim nRows As Long, nCols As Long, r As Long, c As Long
    Dim colParts() As String
    Dim rowLines() As String
    Dim cellParts() As String

    Set lo = ObtenerTbl(hoja, tblName)
    nCols = lo.ListColumns.Count
    arrH = lo.HeaderRowRange.Value2
    ReDim colParts(1 To nCols)
    For c = 1 To nCols
        colParts(c) = """" & JsonEscape(TxtSeg(arrH(1, c))) & """"
    Next c

    If lo.ListRows.Count = 0 Then
        TablaAJsonCompacto = "{""cols"":[" & Join(colParts, ",") & "],""rows"":[]}"
        Exit Function
    End If

    arrD = lo.DataBodyRange.Value2
    nRows = UBound(arrD, 1)
    ReDim rowLines(1 To nRows)
    ReDim cellParts(1 To nCols)

    For r = 1 To nRows
        For c = 1 To nCols
            Dim v As Variant: v = arrD(r, c)
            If IsEmpty(v) Or IsNull(v) Or IsError(v) Then
                cellParts(c) = """"""
            ElseIf VarType(v) = vbDouble Or VarType(v) = vbLong Or VarType(v) = vbInteger Or VarType(v) = vbSingle Then
                cellParts(c) = Replace(CStr(v), ",", ".")
            Else
                cellParts(c) = """" & JsonEscape(CStr(v)) & """"
            End If
        Next c
        rowLines(r) = "[" & Join(cellParts, ",") & "]"
    Next r

    TablaAJsonCompacto = "{""cols"":[" & Join(colParts, ",") & "],""rows"":[" & Join(rowLines, ",") & "]}"
End Function