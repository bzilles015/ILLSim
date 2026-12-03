Option Explicit

'==============================================================================
' Form: frmCorrelation   (Setup > Correlations)
' Purpose:
'   Link pairs of random inputs so they move together (or against each other).
'   Pick two inputs, type a rank correlation between -1 and +1, Add.  The list
'   shows every pair; select one and Remove it, or Add the same pair again to
'   change it (0 removes it).  See modCorr for how the run uses them.
'   Test hooks: Begin, RowCount, DoAdd, DoRemove, PairText, InputCount.
'==============================================================================

Private Const FW As Single = 660
Private Const FH As Single = 430
Private Const PAD As Single = 14

Private cBg As Long, cText As Long, cMuted As Long, cLine As Long, cBlue As Long, cErr As Long
Private Hooks As Collection
Private lst As MSForms.ListBox
Private cboA As MSForms.ComboBox
Private cboB As MSForms.ComboBox
Private txtRho As MSForms.TextBox
Private lblErr As MSForms.Label
Private lblInfo As MSForms.Label
Private mWb As Workbook
Private mKeys() As String
Private mLabels() As String
Private mNIn As Long
Private mRows() As Long
Private mN As Long
Private Busy As Boolean

' Builds every control in code: the instructions, the list of pairs, the pair pickers and the buttons.
Private Sub UserForm_Initialize()
    cBg = RGB(255, 255, 255): cText = RGB(17, 24, 39): cMuted = RGB(107, 114, 128)
    cLine = RGB(209, 213, 219): cBlue = RGB(37, 99, 235): cErr = RGB(185, 28, 28)
    Set Hooks = New Collection
    Busy = True
    Me.Caption = "ILLSim - Correlations"
    Me.BackColor = cBg
    Me.Width = FW + 12: Me.Height = FH + 29
    Me.Font.Name = "Segoe UI": Me.Font.Size = 9

    NewLabel "Link two inputs so they move together. Positive: when one is high the other tends to be high. Negative: when one is high the other tends to be low. " & _
             "About 0.3 is weak, 0.6 is strong. Each input keeps its own distribution; only the pairing changes.", PAD, 12, FW - 2 * PAD, 44, cMuted, True
    Set lst = Me.Controls.Add("Forms.ListBox.1")
    With lst
        .Left = PAD: .Top = 62: .Width = FW - 2 * PAD: .Height = 150
        .SpecialEffect = fmSpecialEffectFlat: .BorderStyle = fmBorderStyleSingle: .BorderColor = cLine
        .Font.Name = "Segoe UI": .Font.Size = 9.5: .ForeColor = cText
        .ColumnCount = 3: .ColumnWidths = "250 pt;250 pt;110 pt"
    End With
    Hook lst, "lst"

    NewLabel "Input A", PAD, 226, 200, 14, cMuted, False
    NewLabel "Input B", PAD + 250, 226, 200, 14, cMuted, False
    NewLabel "Correlation", PAD + 500, 226, 120, 14, cMuted, False
    Set cboA = NewCombo(PAD, 242, 240)
    Set cboB = NewCombo(PAD + 250, 242, 240)
    Set txtRho = Me.Controls.Add("Forms.TextBox.1")
    With txtRho
        .Left = PAD + 500: .Top = 242: .Width = 110: .Height = 22
        .SpecialEffect = fmSpecialEffectFlat: .BorderStyle = fmBorderStyleSingle: .BorderColor = cLine
        .Font.Name = "Segoe UI": .Font.Size = 9.5: .ForeColor = cText: .TextAlign = fmTextAlignRight
        .Text = "0.5"
    End With
    NewButton "Add / Update", "btnAdd", PAD, 278, 120, 28, True
    NewButton "Remove Selected", "btnRemove", PAD + 130, 278, 130, 28, False
    Set lblInfo = NewLabel("", PAD, 318, FW - 2 * PAD, 30, cMuted, True)
    Set lblErr = NewLabel("", PAD, 352, FW - 2 * PAD, 30, cErr, True)
    NewButton "Close", "btnClose", FW - PAD - 90, FH - 44, 90, 28, False
    Busy = False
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

' Make a text label.
Private Function NewLabel(ByVal caption As String, ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single, _
                          ByVal fore As Long, ByVal wrap As Boolean) As MSForms.Label
    Dim c As MSForms.Label
    Set c = Me.Controls.Add("Forms.Label.1")
    With c
        .Caption = caption: .Left = l: .Top = t: .Width = w: .Height = h
        .Font.Name = "Segoe UI": .Font.Size = 9: .ForeColor = fore
        .WordWrap = wrap: .BackStyle = fmBackStyleTransparent
    End With
    Set NewLabel = c
End Function

' Make a drop-down list (choose-only, no typing).
Private Function NewCombo(ByVal l As Single, ByVal t As Single, ByVal w As Single) As MSForms.ComboBox
    Dim c As MSForms.ComboBox
    Set c = Me.Controls.Add("Forms.ComboBox.1")
    With c
        .Left = l: .Top = t: .Width = w: .Height = 22
        .Style = fmStyleDropDownList
        .Font.Name = "Segoe UI": .Font.Size = 9.5: .ForeColor = cText
    End With
    Set NewCombo = c
End Function

' Make a flat button from two labels: a colored box and the caption on top.
Private Function NewButton(ByVal caption As String, ByVal id As String, ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single, ByVal primary As Boolean) As MSForms.Label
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

' Route this control's events to OnUi through the clsUiEvents wrapper (VBA needs WithEvents for controls made
' in code).
Private Sub Hook(ByVal c As Object, ByVal id As String)
    Dim h As New clsUiEvents
    Set h.Owner = Me: h.Id = id
    Select Case TypeName(c)
        Case "Label": Set h.Lbl = c
        Case "ListBox": Set h.Lst = c
    End Select
    Hooks.Add h
End Sub

'==============================================================================
Public Sub Begin(ByVal wb As Workbook)
    Dim ws As Worksheet, r As Long, last As Long, i As Long
    Set mWb = wb
    Me.Caption = "ILLSim - Correlations  (" & wb.Name & ")"
    Busy = True
    cboA.Clear: cboB.Clear
    mNIn = 0
    Set ws = Setup_Sheet(wb, False)
    If Not ws Is Nothing Then
        last = Setup_LastRow(ws, 1)
        If last >= 2 Then
            ReDim mKeys(1 To last - 1): ReDim mLabels(1 To last - 1)
            For r = 2 To last
                mNIn = mNIn + 1
                mKeys(mNIn) = Corr_Key(CStr(ws.Cells(r, 1).Value2), CStr(ws.Cells(r, 2).Value2))
                mLabels(mNIn) = CStr(ws.Cells(r, 3).Value2 & "") & "  (" & mKeys(mNIn) & ")"
                cboA.AddItem mLabels(mNIn): cboB.AddItem mLabels(mNIn)
            Next r
            cboA.ListIndex = 0
            If mNIn > 1 Then cboB.ListIndex = 1 Else cboB.ListIndex = 0
        End If
    End If
    Busy = False
    If mNIn < 2 Then lblInfo.Caption = "Add at least two random inputs first (Add Input), then link them here."
    Reload
End Sub

' How many inputs can be paired (test hook).
Public Function InputCount() As Long
    InputCount = mNIn
End Function

' How many pairs are in the list (test hook).
Public Function RowCount() As Long
    RowCount = mN
End Function

' One list row as text, 'A | B | +0.60' (test hook).
Public Function PairText(ByVal i As Long) As String
    If i < 1 Or i > mN Then Exit Function
    PairText = lst.List(i - 1, 0) & " | " & lst.List(i - 1, 1) & " | " & lst.List(i - 1, 2)
End Function

' Re-read the pairs from the setup sheet and refill the list.
Private Sub Reload()
    Dim t As Variant, i As Long
    Busy = True
    lst.Clear: mN = 0
    t = Corr_List(mWb)
    If Not IsEmpty(t) Then
        mN = UBound(t, 1)
        ReDim mRows(1 To mN)
        For i = 1 To mN
            lst.AddItem CStr(t(i, 1))
            lst.List(i - 1, 1) = CStr(t(i, 2))
            lst.List(i - 1, 2) = Format$(CDbl(t(i, 3)), "+0.00;-0.00")
            mRows(i) = CLng(t(i, 4))
        Next i
    End If
    If mNIn >= 2 Then lblInfo.Caption = mN & " pair(s) linked." & IIf(mN = 0, " Pick two inputs and a correlation, then Add.", "")
    Busy = False
End Sub

' Add or change a pair by position in the combo lists (1-based).  "" when fine.
Public Function DoAdd(ByVal ia As Long, ByVal ib As Long, ByVal rho As Double) As String
    If ia < 1 Or ib < 1 Or ia > mNIn Or ib > mNIn Then DoAdd = "Pick two inputs.": Exit Function
    DoAdd = Corr_Set(mWb, mKeys(ia), mKeys(ib), rho)
    If Len(DoAdd) = 0 Then Reload
End Function

' Delete pair number i (1-based, as shown in the list) and refresh.
Public Sub DoRemove(ByVal i As Long)
    If i < 1 Or i > mN Then Exit Sub
    Corr_Remove mWb, mRows(i)
    Reload
End Sub

' The correlation box as a number.  False when it is empty or not numeric.
Private Function ReadRho(ByRef rho As Double) As Boolean
    Dim t As String
    t = Replace(Trim$(txtRho.Text), " ", "")
    If Len(t) = 0 Or Not IsNumeric(t) Then Exit Function
    rho = Val(t): ReadRho = True
End Function

' Every control event arrives here.  Add / Remove / Close do their work; the rest are ignored.
Public Sub OnUi(ByVal id As String, ByVal evt As String)
    Dim rho As Double, msg As String
    If Busy Then Exit Sub
    lblErr.Caption = ""
    Select Case id
        Case "btnAdd"
            If Not ReadRho(rho) Then lblErr.Caption = "Correlation needs a number between -1 and 1, like 0.5.": Exit Sub
            msg = DoAdd(cboA.ListIndex + 1, cboB.ListIndex + 1, rho)
            If Len(msg) > 0 Then lblErr.Caption = msg
        Case "btnRemove"
            If lst.ListIndex < 0 Then lblErr.Caption = "Select a pair in the list first." Else DoRemove lst.ListIndex + 1
        Case "btnClose": Me.Hide
    End Select
End Sub

' Placeholder so every window has the same event surface.
Public Sub OnHover(ByVal id As String)
End Sub
