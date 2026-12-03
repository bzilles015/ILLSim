Option Explicit

'==============================================================================
' Form: frmAttrition   (Tools > Attrition Helper)
' Purpose:
'   Headcount + annual attrition % -> Binomial inputs on the selected cells
'   (see modAttrition).  Controls are created in code; events arrive through
'   clsUiEvents -> OnUi.  Test hooks: Begin, SetValues, Describe, Commit.
'==============================================================================

Private Const FW As Single = 420
Private Const FH As Single = 330
Private Const PAD As Single = 14

Private cBg As Long, cText As Long, cMuted As Long, cLine As Long, cBlue As Long, cErr As Long
Private Hooks As Collection
Private txtHc As MSForms.TextBox
Private txtPct As MSForms.TextBox
Private lblInfo As MSForms.Label
Private lblErr As MSForms.Label
Private mCells As Range
Private Busy As Boolean

Public Accepted As Boolean

' Builds every control in code (no designer needed).  Runs once when the window is created.
Private Sub UserForm_Initialize()
    cBg = RGB(255, 255, 255): cText = RGB(17, 24, 39): cMuted = RGB(107, 114, 128)
    cLine = RGB(209, 213, 219): cBlue = RGB(37, 99, 235): cErr = RGB(185, 28, 28)
    Set Hooks = New Collection
    Busy = True
    Me.Caption = "ILLSim - Attrition Helper"
    Me.BackColor = cBg
    Me.Width = FW + 12: Me.Height = FH + 29
    Me.Font.Name = "Segoe UI": Me.Font.Size = 9

    NewLabel "Select 1 cell for the year's leavers, or 12 cells (a row or column) for each month's leavers.", PAD, 12, FW - 2 * PAD, 30, cMuted, True
    NewLabel "Starting headcount", PAD, 56, 170, 16, cText, False
    Set txtHc = NewText(PAD + 190, 52, 120, 22, "txtHc")
    NewLabel "Annual attrition %", PAD, 90, 170, 16, cText, False
    Set txtPct = NewText(PAD + 190, 86, 120, 22, "txtPct")
    txtHc.TextAlign = fmTextAlignRight: txtPct.TextAlign = fmTextAlignRight
    NewLabel "Type 12 or 12% for twelve percent.", PAD + 190, 110, 200, 14, cMuted, False

    Set lblInfo = NewLabel("", PAD, 140, FW - 2 * PAD, 60, cText, True)
    lblInfo.Font.Bold = True
    NewLabel "Each leaver count is a whole number. The headcount is held at its starting value every month, a small overstatement.", PAD, 206, FW - 2 * PAD, 42, cMuted, True
    Set lblErr = NewLabel("", PAD, FH - 76, FW - 2 * PAD, 30, cErr, True)
    NewButton "Set Up Inputs", "btnOk", FW - PAD - 200, FH - 38, 110, 26, True
    NewButton "Cancel", "btnCancel", FW - PAD - 80, FH - 38, 80, 26, False
    Busy = False
End Sub

' Runs each time the window opens.  Excel adds a title bar and border to the size we set, so grow the window
' by that amount to keep our layout intact.
Private Sub UserForm_Activate()
    Me.Width = FW + (Me.Width - Me.InsideWidth)
    Me.Height = FH + (Me.Height - Me.InsideHeight)
End Sub

' The X in the corner hides the window instead of destroying it, so the code that opened it can still read its
' answers.
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then Cancel = True: Accepted = False: Me.Hide
End Sub

' Make a text label.  wrap = True lets long text flow onto more lines.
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

' Make a text box and hook its events so typing refreshes the preview.
Private Function NewText(ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single, ByVal id As String) As MSForms.TextBox
    Dim c As MSForms.TextBox
    Set c = Me.Controls.Add("Forms.TextBox.1")
    With c
        .Left = l: .Top = t: .Width = w: .Height = h
        .SpecialEffect = fmSpecialEffectFlat: .BorderStyle = fmBorderStyleSingle: .BorderColor = cLine
        .Font.Name = "Segoe UI": .Font.Size = 9.5: .ForeColor = cText
    End With
    Hook c, id
    Set NewText = c
End Function

' Make a flat button from two labels: a colored box, and the caption on top (a label cannot center its text
' vertically on its own).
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

' VBA only delivers events from controls made in code through a WithEvents variable.  clsUiEvents is that
' wrapper; keep each in the Hooks collection so it stays alive.
Private Sub Hook(ByVal c As Object, ByVal id As String)
    Dim h As New clsUiEvents
    Set h.Owner = Me: h.Id = id
    Select Case TypeName(c)
        Case "Label": Set h.Lbl = c
        Case "TextBox": Set h.Txt = c
    End Select
    Hooks.Add h
End Sub

' Open the helper on the cells the user selected.
Public Sub Begin(ByVal target As Range)
    Set mCells = target
    Refresh
End Sub

' Fill both boxes (used by the tests, and by Begin when re-opening).
Public Sub SetValues(ByVal headcount As String, ByVal pct As String)
    Busy = True
    txtHc.Text = headcount: txtPct.Text = pct
    Busy = False
    Refresh
End Sub

' "12" and "12%" both mean 12 percent; "0.12" means 12% too.  Returns a fraction, or -1 when it is not a number.
Private Function ReadPct(ByVal t As String) As Double
    Dim x As Double, hadPct As Boolean
    hadPct = (InStr(t, "%") > 0)
    t = Replace(Replace(Replace(Trim$(t), ",", ""), "%", ""), " ", "")
    If Len(t) = 0 Or Not IsNumeric(t) Then ReadPct = -1: Exit Function
    x = Val(t)
    If x > 1 Or hadPct Then x = x / 100
    ReadPct = x
End Function

' The headcount box as a number, or -1 when it is empty or not a number.
Private Function ReadHc() As Double
    Dim t As String
    t = Replace(Replace(Trim$(txtHc.Text), ",", ""), " ", "")
    If Len(t) = 0 Or Not IsNumeric(t) Then ReadHc = -1 Else ReadHc = Val(t)
End Function

' Re-read the boxes and rewrite the plain-English preview (what the Binomial will do).
Private Sub Refresh()
    Dim hc As Double, a As Double
    lblErr.Caption = ""
    hc = ReadHc(): a = ReadPct(txtPct.Text)
    If mCells Is Nothing Then Exit Sub
    If hc < 1 Or a <= 0 Or a >= 1 Then
        lblInfo.Caption = "Type the headcount and the annual attrition %."
    Else
        lblInfo.Caption = Attr_Describe(mCells.Cells.Count, hc, a)
    End If
End Sub

' The preview text (test hook).
Public Function Describe() As String
    Describe = lblInfo.Caption
End Function

' Check the numbers and set up the Binomial inputs.  Returns '' when fine, otherwise a message to show the
' user.
Public Function Commit() As String
    Dim hc As Double, a As Double
    If mCells Is Nothing Then Commit = "Select the cell(s) first.": Exit Function
    hc = ReadHc(): a = ReadPct(txtPct.Text)
    If hc < 1 Then Commit = "Headcount needs a number.": Exit Function
    If a <= 0 Then Commit = "Annual attrition needs a number, like 12%.": Exit Function
    Commit = Attr_Apply(mCells, hc, a)
End Function

' Every control event arrives here (see clsUiEvents).  id says which control, evt what happened.
Public Sub OnUi(ByVal id As String, ByVal evt As String)
    Dim msg As String
    If Busy Then Exit Sub
    Select Case id
        Case "txtHc", "txtPct": Refresh
        Case "btnOk"
            msg = Commit()
            If Len(msg) > 0 Then
                lblErr.Caption = msg
            Else
                Accepted = True: Me.Hide
            End If
        Case "btnCancel"
            Accepted = False: Me.Hide
    End Select
End Sub

' Placeholder so every window has the same event surface; nothing to do here.
Public Sub OnHover(ByVal id As String)
End Sub
