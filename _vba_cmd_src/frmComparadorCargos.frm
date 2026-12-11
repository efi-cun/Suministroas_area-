VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmComparadorCargos 
   Caption         =   "EFI CUN · Comparador Gemelo Digital de Cargos"
   ClientHeight    =   6600
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   11000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmComparadorCargos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private WithEvents txtBuscar As MSForms.TextBox
Private WithEvents lstA As MSForms.ListBox
Private WithEvents lstB As MSForms.ListBox
Private WithEvents cmdComparar As MSForms.CommandButton
Private WithEvents cmdCerrar As MSForms.CommandButton

Private mIds() As String, mDisp() As String
Private mTotal As Long

Private Sub UserForm_Initialize()
    Me.BackColor = RGB(248, 250, 252)
    ConstruirUI
    CargarCargos
    Filtrar
End Sub

Private Sub ConstruirUI()
    Dim lbl As MSForms.Label
    Set lbl = Me.Controls.Add("Forms.Label.1", "lblTop")
    With lbl
        .Caption = "  COMPARADOR GEMELO DIGITAL · Selecciona Cargo A y Cargo B para medir sinergia"
        .Left = 0: .Top = 0: .Width = 550: .Height = 30
        .BackColor = RGB(15, 23, 42): .ForeColor = RGB(255, 255, 255)
        .Font.Name = "Calibri": .Font.Size = 11.5: .Font.Bold = True
    End With

    Set lbl = Me.Controls.Add("Forms.Label.1", "lblF")
    lbl.Caption = "Filtrar cargos (por nombre, área o ID):": lbl.Left = 14: lbl.Top = 38: lbl.Width = 260: lbl.Height = 14: lbl.Font.Bold = True: lbl.BackStyle = fmBackStyleTransparent
    Set txtBuscar = Me.Controls.Add("Forms.TextBox.1", "txtBuscar")
    txtBuscar.Left = 14: txtBuscar.Top = 54: txtBuscar.Width = 520: txtBuscar.Height = 20

    Set lbl = Me.Controls.Add("Forms.Label.1", "lblA")
    lbl.Caption = "CARGO A (Base):": lbl.Left = 14: lbl.Top = 82: lbl.Width = 200: lbl.Height = 14: lbl.Font.Bold = True: lbl.BackStyle = fmBackStyleTransparent
    Set lstA = Me.Controls.Add("Forms.ListBox.1", "lstA")
    lstA.Left = 14: lstA.Top = 98: lstA.Width = 252: lstA.Height = 175: lstA.ColumnCount = 2: lstA.ColumnWidths = "55;185"

    Set lbl = Me.Controls.Add("Forms.Label.1", "lblB")
    lbl.Caption = "CARGO B (A Comparar):": lbl.Left = 282: lbl.Top = 82: lbl.Width = 200: lbl.Height = 14: lbl.Font.Bold = True: lbl.BackStyle = fmBackStyleTransparent
    Set lstB = Me.Controls.Add("Forms.ListBox.1", "lstB")
    lstB.Left = 282: lstB.Top = 98: lstB.Width = 252: lstB.Height = 175: lstB.ColumnCount = 2: lstB.ColumnWidths = "55;185"

    Set cmdComparar = Me.Controls.Add("Forms.CommandButton.1", "cmdComparar")
    cmdComparar.Left = 14: cmdComparar.Top = 285: cmdComparar.Width = 380: cmdComparar.Height = 30
    cmdComparar.Caption = "COMPARAR GEMELOS DIGITALES"
    cmdComparar.BackColor = RGB(16, 185, 129): cmdComparar.ForeColor = RGB(255, 255, 255): cmdComparar.Font.Bold = True

    Set cmdCerrar = Me.Controls.Add("Forms.CommandButton.1", "cmdCerrar")
    cmdCerrar.Left = 410: cmdCerrar.Top = 285: cmdCerrar.Width = 124: cmdCerrar.Height = 30
    cmdCerrar.Caption = "Cerrar"
End Sub

Private Sub CargarCargos()
    Dim loC As ListObject: Set loC = ObtenerTbl("05_DATA_CARGOS", "tblCmdCargos")
    Dim arr As Variant: arr = loC.DataBodyRange.Value2
    Dim cID As Long: cID = ColIdx(loC, "ID_Cargo")
    Dim cAr As Long: cAr = ColIdx(loC, "Área (Carpeta)")
    Dim cCg As Long: cCg = ColIdx(loC, "Cargo")
    mTotal = UBound(arr, 1)
    ReDim mIds(1 To mTotal): ReDim mDisp(1 To mTotal)
    Dim r As Long
    For r = 1 To mTotal
        mIds(r) = TxtSeg(arr(r, cID))
        mDisp(r) = TxtSeg(arr(r, cCg)) & " (" & TxtSeg(arr(r, cAr)) & ")"
    Next r
End Sub

Private Sub Filtrar()
    Dim q As String: q = LCase(Trim(txtBuscar.Text))
    Dim r As Long, idx As Long: idx = 0
    lstA.Clear: lstB.Clear
    For r = 1 To mTotal
        If q = "" Or InStr(1, LCase(mIds(r) & " " & mDisp(r)), q) > 0 Then
            lstA.AddItem mIds(r): lstA.List(idx, 1) = mDisp(r)
            lstB.AddItem mIds(r): lstB.List(idx, 1) = mDisp(r)
            idx = idx + 1
        End If
    Next r
    If lstA.ListCount > 0 Then lstA.ListIndex = 0
    If lstB.ListCount > 1 Then lstB.ListIndex = 1 Else If lstB.ListCount > 0 Then lstB.ListIndex = 0
End Sub

Private Sub txtBuscar_Change(): Filtrar: End Sub
Private Sub cmdCerrar_Click(): Unload Me: End Sub

Private Sub cmdComparar_Click()
    If lstA.ListIndex < 0 Or lstB.ListIndex < 0 Then
        MsgBox "Selecciona un cargo en ambas listas.", vbExclamation, "EFI Comparador"
        Exit Sub
    End If
    Dim idA As String: idA = lstA.List(lstA.ListIndex, 0)
    Dim idB As String: idB = lstB.List(lstB.ListIndex, 0)
    Unload Me
    ThisWorkbook.Worksheets("03_COMPARADOR_CARGOS").Activate
    CompararDosCargos idA, idB, True
End Sub