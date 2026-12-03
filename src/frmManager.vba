Option Explicit

'==============================================================================
' Form: frmManager   (Setup > Manager)
' Purpose:
'   One list of every random input and tracked output in the workbook.
'   Go To a cell, Edit an input (opens the Add Input window on it), turn one
'   off without deleting it, or Remove it.
'
'   Controls are created in code; events arrive through clsUiEvents -> OnUi.
'==============================================================================

Private Const FW As Single = 700
Private Const FH As Single = 380
Private Const PAD As Single = 14

Private cBg As Long, cText As Long, cMuted As Long, cLine As Long, cBlue As Long

Private Hooks As Collection
Private lst As MSForms.ListBox
Private lblInfo As MSForms.Label
Private mWb As Workbook
Private mRows() As Long             ' setup-sheet row per list line
Private mIsOut() As Boolean
Private mN As Long
Private Busy As Boolean

Public GoToSheet As String          ' set when the user clicks Go To
Public GoToCell As String

' Builds the list and the buttons in code.
Private Sub UserForm_Initialize()
    cBg = RGB(255, 255, 255): cText = RGB(17, 24, 39): cMuted = RGB(107, 114, 128)
    cLine = RGB(209, 213, 219): cBlue = RGB(37, 99, 235)
    Set Hooks = New Collection
    Me.Caption = "ILLSim - Inputs and Outputs"
    Me.BackColor = cBg
    Me.Width = FW + 12: Me.Height = FH + 29
    Me.Font.Name = "Segoe UI": Me.Font.Size = 9

    Set lst = Me.Controls.Add("Forms.ListBox.1")
    With lst
        .Left = PAD: .Top = PAD: .Width = FW - 2 * PAD: .Height = 262
        .SpecialEffect = fmSpecialEffectFlat: .BorderStyle = fmBorderStyleSingle: .BorderColor = cLine
        .Font.Name = "Segoe UI": .Font.Size = 9.5: .ForeColor = cText
        .ColumnCount = 6: .ColumnWidths = "48 pt;150 pt;120 pt;76 pt;216 pt;36 pt"
    End With
    Hook lst, "lst"

    Set lblInfo = Me.Controls.Add("Forms.Label.1")
    With lblInfo
        .Left = PAD: .Top = 284: .Width = FW - 2 * PAD: .Height = 30
        .Font.Name = "Segoe UI": .Font.Size = 9: .ForeColor = cMuted: .WordWrap = True: .BackStyle = fmBackStyleTransparent
    End With

    NewButton "Go To", "btnGo", PAD, FH - 44, 80, 28, False
    NewButton "Edit", "btnEdit", PAD + 90, FH - 44, 80, 28, False
    NewButton "Turn On / Off", "btnToggle", PAD + 180, FH - 44, 100, 28, False
    NewButton "Remove", "btnRemove", PAD + 290, FH - 44, 80, 28, False
    NewButton "Close", "btnClose", FW - PAD - 90, FH - 44, 90, 28, True
End Sub

' Grow the window by the title bar / border so our layout fits exactly.
Private Sub UserForm_Activate()
    Me.Width = FW + (Me.Width - Me.InsideWidth)
    Me.Height = FH + (Me.Height - Me.InsideHeight)
End Sub

' The X hides the window instead of destroying it.
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then Cancel = True: Me.Hide
End Sub

' Make a flat button from two labels: a colored box and the caption on top.
Private Function NewButton(ByVal caption As String, ByVal id As String, ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single, ByVal primary As Boolean) As MSForms.Label
    ' Two labels: a flat box, and the caption on top of it (a Label cannot center its text vertically)
    Dim bg As MSForms.Label, c As MSForms.Label
    Set bg = Me.Controls.Add("Forms.Label.1")
    With bg
        .Caption = "": .Left = l: .Top = t: .Width = w: .Height = h
        .SpecialEffect = fmSpecialEffectFlat: .BorderStyle = fmBorderStyleSingle
        If primary Then
            .BackColor = cBlue: .BorderColor = cBlue
        Else
            .BackColor = RGB(243, 244, 246): .BorderColor = cLine
        End If
    End With
    Hook bg, id
    Set c = Me.Controls.Add("Forms.Label.1")
    With c
        .Caption = caption: .Left = l: .Width = w: .Height = 16: .Top = t + (h - 16) / 2
        .Font.Name = "Segoe UI": .Font.Size = 9.5: .TextAlign = fmTextAlignCenter: .BackStyle = fmBackStyleTransparent
        If primary Then
            .ForeColor = RGB(255, 255, 255): .Font.Bold = True
        Else
            .ForeColor = cText
        End If
    End With
    Hook c, id
    Set NewButton = c
End Function

' Route this control's events to OnUi through the clsUiEvents wrapper.
Private Sub Hook(ByVal c As Object, ByVal id As String)
    Dim h As New clsUiEvents
    Set h.Owner = Me: h.Id = id
    Select Case TypeName(c)
        Case "Label": Set h.Lbl = c
        Case "ListBox": Set h.Lst = c
    End Select
    Hooks.Add h
End Sub

' Show the setup of this workbook
Public Sub Begin(ByVal wb As Workbook)
    Set mWb = wb
    Me.Caption = "ILLSim - Inputs and Outputs  (" & wb.Name & ")"
    Reload -1
End Sub

' How many rows the list holds (test hook).
Public Function RowCount() As Long
    RowCount = mN
End Function

' Re-read every input and output from the setup sheet and refill the list; keepIndex re-selects a row
' afterward (-1 = none).
Private Sub Reload(ByVal keepIndex As Long)
    Dim t As Variant, i As Long, nIn As Long, nOut As Long
    Busy = True
    lst.Clear
    mN = 0
    t = Setup_List(mWb)
    If Not IsEmpty(t) Then
        mN = UBound(t, 1)
        ReDim mRows(1 To mN): ReDim mIsOut(1 To mN)
        For i = 1 To mN
            lst.AddItem CStr(t(i, 1))
            lst.List(i - 1, 1) = CStr(t(i, 2))
            lst.List(i - 1, 2) = CStr(t(i, 3))
            lst.List(i - 1, 3) = CStr(t(i, 4))
            lst.List(i - 1, 4) = CStr(t(i, 5))
            lst.List(i - 1, 5) = CStr(t(i, 6))
            mRows(i) = CLng(t(i, 7)): mIsOut(i) = (CLng(t(i, 8)) = 1)
            If mIsOut(i) Then nOut = nOut + 1 Else nIn = nIn + 1
        Next i
        If keepIndex >= 0 And keepIndex < mN Then lst.ListIndex = keepIndex
    End If
    lblInfo.Caption = nIn & " input(s), " & nOut & " output(s).  Purple cells are inputs, green cells are outputs." & _
                      IIf(mN = 0, vbCrLf & "Nothing set up yet. Select a cell and use Add Input / Add Output.", "")
    Busy = False
End Sub

' The selected row, 1-based.  0 means nothing is selected.
Private Function Picked() As Long
    Picked = lst.ListIndex + 1          ' 1-based; 0 = nothing
End Function

' The worksheet cell a list row points at, or Nothing if its sheet was renamed or deleted.
Private Function CellOfRow(ByVal i As Long) As Range
    Dim ws As Worksheet, c1 As Long
    Set ws = Setup_Sheet(mWb, False)
    If ws Is Nothing Then Exit Function
    c1 = IIf(mIsOut(i), COL_OUT, 1)
    On Error Resume Next
    Set CellOfRow = mWb.Worksheets(CStr(ws.Cells(mRows(i), c1).Value2)).Range(CStr(ws.Cells(mRows(i), c1 + 1).Value2))
End Function

'==============================================================================
' ACTIONS (public so the tests can call them without clicking)
'==============================================================================
Public Sub DoRemove(ByVal i As Long)
    If i < 1 Or i > mN Then Exit Sub
    Setup_RemoveRow mWb, mIsOut(i), mRows(i)
    Reload IIf(i - 2 >= 0, i - 2, -1)
End Sub

' Turn row i on if it is off, off if it is on (a turned-off input keeps its settings but is not randomized).
Public Sub DoToggle(ByVal i As Long)
    Dim t As Variant
    If i < 1 Or i > mN Then Exit Sub
    Setup_SetEnabled mWb, mIsOut(i), mRows(i), (lst.List(i - 1, 5) = "No")
    Reload i - 1
End Sub

' Edit row i: inputs reopen the Add Input window, outputs just ask for a new name.
Private Sub DoEdit(ByVal i As Long)
    Dim c As Range, f As frmInput, s As String
    If i < 1 Or i > mN Then Exit Sub
    Set c = CellOfRow(i)
    If c Is Nothing Then MsgBox "That cell could not be found (was the sheet renamed or deleted?).", vbExclamation, "ILLSim": Exit Sub
    If mIsOut(i) Then
        s = InputBox("Name for this output:", "ILLSim - Edit Output", CStr(lst.List(i - 1, 1)))
        If Len(Trim$(s)) > 0 Then Setup_SetLabel mWb, True, mRows(i), Trim$(s)
    Else
        Set f = New frmInput
        f.Begin c
        f.Show
        Unload f
    End If
    Reload i - 1
End Sub

' Remember where row i lives and close, so the caller can jump there once the window is gone.
Private Sub DoGo(ByVal i As Long)
    Dim ws As Worksheet, c1 As Long
    If i < 1 Or i > mN Then Exit Sub
    Set ws = Setup_Sheet(mWb, False)
    c1 = IIf(mIsOut(i), COL_OUT, 1)
    GoToSheet = CStr(ws.Cells(mRows(i), c1).Value2)
    GoToCell = CStr(ws.Cells(mRows(i), c1 + 1).Value2)
    Me.Hide
End Sub

'==============================================================================
' EVENTS  (called by clsUiEvents)
'==============================================================================
Public Sub OnUi(ByVal id As String, ByVal evt As String)
    If Busy Then Exit Sub
    Select Case id
        Case "lst"
            If evt = "DblClick" Then DoEdit Picked()
        Case "btnGo": DoGo Picked()
        Case "btnEdit": DoEdit Picked()
        Case "btnToggle": DoToggle Picked()
        Case "btnRemove": DoRemove Picked()
        Case "btnClose": Me.Hide
    End Select
End Sub

' Placeholder so every window has the same event surface.
Public Sub OnHover(ByVal id As String)
End Sub
