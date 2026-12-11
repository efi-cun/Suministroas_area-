VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmSimuladorCohorte 
   Caption         =   "EFI CUN · Simulador Avanzado de Cohortes y Gantt"
   ClientHeight    =   7600
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   11400
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmSimuladorCohorte"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private WithEvents cboArea As MSForms.ComboBox
Private WithEvents txtFiltro As MSForms.TextBox
Private WithEvents lstCargos As MSForms.ListBox
Private WithEvents cmdSimular As MSForms.CommandButton
Private WithEvents cmdSelTodos As MSForms.CommandButton
Private WithEvents cmdCerrar As MSForms.CommandButton

Private txtFecha As MSForms.TextBox
Private txtPersonas As MSForms.TextBox
Private cboHorasDia As MSForms.ComboBox
Private chkTransv As MSForms.CheckBox
Private lblInfo As MSForms.Label

Private mIds() As String, mAreas() As String, mCargos() As String, mHrs() As String
Private mTotal As Long

Private Sub UserForm_Initialize()
    On Error GoTo EH
    Me.BackColor = RGB(248, 250, 252)
    ConstruirUI
    CargarDatos
    CargarAreas
    RefrescarLista
    Exit Sub
EH:
    MsgBox "Error inicializando Simulador: " & Err.Description, vbCritical, "EFI Simulador"
End Sub

Private Sub ConstruirUI()
    Dim lbl As MSForms.Label
    Set lbl = Me.Controls.Add("Forms.Label.1", "lblTop")
    With lbl
        .Caption = "  SIMULADOR DE COHORTE & CAPACIDAD GANTT · Selecciona 1 o varios cargos"
        .Left = 0: .Top = 0: .Width = 570: .Height = 30
        .BackColor = RGB(15, 23, 42): .ForeColor = RGB(255, 255, 255)
        .Font.Name = "Calibri": .Font.Size = 11.5: .Font.Bold = True
    End With

    Set lbl = Me.Controls.Add("Forms.Label.1", "lblA")
    lbl.Caption = "Filtrar por Área:": lbl.Left = 14: lbl.Top = 38: lbl.Width = 120: lbl.Height = 14: lbl.Font.Bold = True: lbl.BackStyle = fmBackStyleTransparent
    Set cboArea = Me.Controls.Add("Forms.ComboBox.1", "cboArea")
    cboArea.Left = 14: cboArea.Top = 54: cboArea.Width = 210: cboArea.Height = 20: cboArea.Style = fmStyleDropDownList

    Set lbl = Me.Controls.Add("Forms.Label.1", "lblF")
    lbl.Caption = "Buscar Cargo o ID:": lbl.Left = 236: lbl.Top = 38: lbl.Width = 150: lbl.Height = 14: lbl.Font.Bold = True: lbl.BackStyle = fmBackStyleTransparent
    Set txtFiltro = Me.Controls.Add("Forms.TextBox.1", "txtFiltro")
    txtFiltro.Left = 236: txtFiltro.Top = 54: txtFiltro.Width = 318: txtFiltro.Height = 20

    Set lstCargos = Me.Controls.Add("Forms.ListBox.1", "lstCargos")
    With lstCargos
        .Left = 14: .Top = 82: .Width = 540: .Height = 185
        .MultiSelect = fmMultiSelectMulti
        .ColumnCount = 4
        .ColumnWidths = "55;135;275;55"
        .Font.Name = "Calibri": .Font.Size = 9.5
    End With

    Set lbl = Me.Controls.Add("Forms.Label.1", "lblP1")
    lbl.Caption = "Fecha Inicio (YYYY-MM-DD):": lbl.Left = 14: lbl.Top = 276: lbl.Width = 140: lbl.Height = 14: lbl.Font.Bold = True: lbl.BackStyle = fmBackStyleTransparent
    Set txtFecha = Me.Controls.Add("Forms.TextBox.1", "txtFecha")
    txtFecha.Left = 14: txtFecha.Top = 292: txtFecha.Width = 120: txtFecha.Height = 20
    txtFecha.Text = Format(Date, "yyyy-mm-dd")

    Set lbl = Me.Controls.Add("Forms.Label.1", "lblP2")
    lbl.Caption = "Ingresos x Cargo:": lbl.Left = 148: lbl.Top = 276: lbl.Width = 110: lbl.Height = 14: lbl.Font.Bold = True: lbl.BackStyle = fmBackStyleTransparent
    Set txtPersonas = Me.Controls.Add("Forms.TextBox.1", "txtPersonas")
    txtPersonas.Left = 148: txtPersonas.Top = 292: txtPersonas.Width = 85: txtPersonas.Height = 20: txtPersonas.Text = "2"

    Set lbl = Me.Controls.Add("Forms.Label.1", "lblP3")
    lbl.Caption = "Horas/Día:": lbl.Left = 248: lbl.Top = 276: lbl.Width = 80: lbl.Height = 14: lbl.Font.Bold = True: lbl.BackStyle = fmBackStyleTransparent
    Set cboHorasDia = Me.Controls.Add("Forms.ComboBox.1", "cboHorasDia")
    cboHorasDia.Left = 248: cboHorasDia.Top = 292: cboHorasDia.Width = 80: cboHorasDia.Height = 20
    cboHorasDia.AddItem "4": cboHorasDia.AddItem "6": cboHorasDia.AddItem "7.5": cboHorasDia.AddItem "8"
    cboHorasDia.Text = "7.5"

    Set chkTransv = Me.Controls.Add("Forms.CheckBox.1", "chkTransv")
    chkTransv.Left = 342: chkTransv.Top = 292: chkTransv.Width = 210: chkTransv.Height = 20
    chkTransv.Caption = "Incluir Sprint 1 Transversales": chkTransv.Value = True: chkTransv.BackStyle = fmBackStyleTransparent

    Set lblInfo = Me.Controls.Add("Forms.Label.1", "lblInfo")
    lblInfo.Left = 14: lblInfo.Top = 320: lblInfo.Width = 540: lblInfo.Height = 18
    lblInfo.Caption = "Tip: Haz clic para marcar múltiples cargos y presiona Simular Cohorte."
    lblInfo.ForeColor = RGB(30, 64, 175): lblInfo.BackStyle = fmBackStyleTransparent

    Set cmdSelTodos = Me.Controls.Add("Forms.CommandButton.1", "cmdSelTodos")
    cmdSelTodos.Left = 14: cmdSelTodos.Top = 344: cmdSelTodos.Width = 145: cmdSelTodos.Height = 28
    cmdSelTodos.Caption = "Marcar Visibles (máx 20)"

    Set cmdSimular = Me.Controls.Add("Forms.CommandButton.1", "cmdSimular")
    cmdSimular.Left = 172: cmdSimular.Top = 344: cmdSimular.Width = 250: cmdSimular.Height = 28
    cmdSimular.Caption = "GENERAR SIMULACIÓN GANTT"
    cmdSimular.BackColor = RGB(16, 185, 129): cmdSimular.ForeColor = RGB(255, 255, 255): cmdSimular.Font.Bold = True

    Set cmdCerrar = Me.Controls.Add("Forms.CommandButton.1", "cmdCerrar")
    cmdCerrar.Left = 434: cmdCerrar.Top = 344: cmdCerrar.Width = 120: cmdCerrar.Height = 28
    cmdCerrar.Caption = "Cerrar"
End Sub

Private Sub CargarDatos()
    Dim loC As ListObject: Set loC = ObtenerTbl("05_DATA_CARGOS", "tblCmdCargos")
    Dim arr As Variant: arr = loC.DataBodyRange.Value2
    Dim cID As Long: cID = ColIdx(loC, "ID_Cargo")
    Dim cAr As Long: cAr = ColIdx(loC, "Área (Carpeta)")
    Dim cCg As Long: cCg = ColIdx(loC, "Cargo")
    Dim cSb As Long: cSb = ColIdx(loC, "Sub_Rol")
    Dim cHr As Long: cHr = ColIdx(loC, "Horas_Ruta_Total")

    mTotal = UBound(arr, 1)
    ReDim mIds(1 To mTotal): ReDim mAreas(1 To mTotal): ReDim mCargos(1 To mTotal): ReDim mHrs(1 To mTotal)
    Dim r As Long
    For r = 1 To mTotal
        mIds(r) = TxtSeg(arr(r, cID))
        mAreas(r) = TxtSeg(arr(r, cAr))
        Dim s As String: s = TxtSeg(arr(r, cSb))
        mCargos(r) = IIf(s <> "", TxtSeg(arr(r, cCg)) & " [" & s & "]", TxtSeg(arr(r, cCg)))
        mHrs(r) = Format(NumSeg(arr(r, cHr)), "0.0") & " h"
    Next r
End Sub

Private Sub CargarAreas()
    Dim d As Object: Set d = CreateObject("Scripting.Dictionary")
    Dim r As Long
    cboArea.Clear: cboArea.AddItem "(Todas)"
    For r = 1 To mTotal
        If mAreas(r) <> "" And Not d.Exists(mAreas(r)) Then
            d(mAreas(r)) = 1
            cboArea.AddItem mAreas(r)
        End If
    Next r
    cboArea.ListIndex = 0
End Sub

Private Sub RefrescarLista()
    Dim ar As String: ar = TxtSeg(cboArea.Value)
    Dim q As String: q = LCase(Trim(txtFiltro.Text))
    Dim r As Long, idx As Long: idx = 0
    lstCargos.Clear
    For r = 1 To mTotal
        If ar = "(Todas)" Or ar = "" Or mAreas(r) = ar Then
            If q = "" Or InStr(1, LCase(mIds(r) & " " & mCargos(r)), q) > 0 Then
                lstCargos.AddItem mIds(r)
                lstCargos.List(idx, 1) = mAreas(r)
                lstCargos.List(idx, 2) = mCargos(r)
                lstCargos.List(idx, 3) = mHrs(r)
                idx = idx + 1
            End If
        End If
    Next r
End Sub

Private Sub cboArea_Change(): RefrescarLista: End Sub
Private Sub txtFiltro_Change(): RefrescarLista: End Sub
Private Sub cmdCerrar_Click(): Unload Me: End Sub

Private Sub cmdSelTodos_Click()
    Dim i As Long, lim As Long
    lim = IIf(lstCargos.ListCount > 20, 20, lstCargos.ListCount)
    For i = 0 To lim - 1
        lstCargos.Selected(i) = True
    Next i
End Sub

Private Sub cmdSimular_Click()
    Dim i As Long, ids As String, cants As String
    Dim cant As Long: cant = CLng(NumSeg(txtPersonas.Text, 1))
    If cant < 1 Then cant = 1
    ids = "": cants = ""
    For i = 0 To lstCargos.ListCount - 1
        If lstCargos.Selected(i) Then
            ids = IIf(ids = "", lstCargos.List(i, 0), ids & "," & lstCargos.List(i, 0))
            cants = IIf(cants = "", CStr(cant), cants & "," & CStr(cant))
        End If
    Next i
    If ids = "" Then
        MsgBox "Marca al menos 1 cargo en la lista.", vbExclamation, "EFI Simulador"
        Exit Sub
    End If
    Dim fIni As Date: fIni = IIf(IsDate(txtFecha.Text), CDate(txtFecha.Text), Date)
    Dim hDia As Double: hDia = NumSeg(cboHorasDia.Text, 7.5)
    Dim incT As Boolean: incT = CBool(chkTransv.Value)
    Unload Me
    ThisWorkbook.Worksheets("01_SIMULADOR_COHORTE").Activate
    EjecutarSimulacionCohorte ids, cants, fIni, hDia, incT, True
End Sub