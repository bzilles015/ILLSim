Option Explicit

'==============================================================================
' Form: frmInput   (Setup > Add Input)
' Purpose:
'   Make the selected cell(s) random.  Pick a distribution, type its numbers,
'   and watch the preview: a histogram of 2,000 draws with the mean / P10 /
'   P50 / P90 they imply, plus plain-English guidance on when to use it.
'   Opening it on a cell that is already an input edits that input.
'
'   Several cells at once: tick "Scale to each cell" and the numbers are scaled
'   by each cell's value relative to the first cell (so +/-10% stays +/-10%).
'
'   Controls are created in code; events arrive through clsUiEvents -> OnUi.
'   Test hooks: Begin, SetFields, StatsText, Commit (no window needed).
'==============================================================================

Private Const FW As Single = 660
Private Const FH As Single = 440
Private Const PAD As Single = 14
Private Const RX As Single = 332

Private cBg As Long, cText As Long, cMuted As Long, cLine As Long, cBlue As Long, cErr As Long

Private Hooks As Collection
Private lblCells As MSForms.Label
Private txtLabel As MSForms.TextBox
Private cboDist As MSForms.ComboBox
Private lblP(1 To 3) As MSForms.Label
Private txtP(1 To 3) As MSForms.TextBox
Private lblExtra As MSForms.Label
Private txtExtra As MSForms.TextBox
Private txtMin As MSForms.TextBox
Private txtMax As MSForms.TextBox
Private chkWhole As MSForms.CheckBox
Private chkScale As MSForms.CheckBox
Private imgPrev As MSForms.Image
Private lblStats As MSForms.Label
Private lblGuide As MSForms.Label
Private lblErr As MSForms.Label
Private lblOk As MSForms.Label

Private mCells As Range
Private mBase As Double
Private Busy As Boolean

Public Accepted As Boolean
Public AddedCount As Long

'==============================================================================
' BUILD
'==============================================================================
Private Sub UserForm_Initialize()
    Dim i As Long
    cBg = RGB(255, 255, 255): cText = RGB(17, 24, 39): cMuted = RGB(107, 114, 128)
    cLine = RGB(209, 213, 219): cBlue = RGB(37, 99, 235): cErr = RGB(185, 28, 28)
    Set Hooks = New Collection
    Busy = True

    Me.Caption = "ILLSim - Add Input"
    Me.BackColor = cBg
    Me.Width = FW + 12: Me.Height = FH + 29
    Me.Font.Name = "Segoe UI": Me.Font.Size = 9

    Set lblCells = NewLabel("", PAD, 12, 300, 30, cText, True)
    NewLabel "Name", PAD, 48, 120, 14, cMuted, False
    Set txtLabel = NewText(PAD, 64, 300, 22, "txtLabel")
    NewLabel "Distribution", PAD, 96, 120, 14, cMuted, False
    Set cboDist = Me.Controls.Add("Forms.ComboBox.1")
    With cboDist
        .Left = PAD: .Top = 112: .Width = 300: .Height = 22
        .Style = fmStyleDropDownList
        .Font.Name = "Segoe UI": .Font.Size = 9.5: .ForeColor = cText
        .AddItem "Normal": .AddItem "Lognormal": .AddItem "Triangular"
        .AddItem "PERT": .AddItem "Uniform": .AddItem "Discrete"
        .AddItem "Bernoulli": .AddItem "Binomial": .AddItem "Poisson": .AddItem "Beta"
    End With
    Hook cboDist, "cboDist"

    For i = 1 To 3
        Set lblP(i) = NewLabel("", PAD, 150 + (i - 1) * 30 + 4, 130, 16, cText, False)
        Set txtP(i) = NewText(PAD + 140, 150 + (i - 1) * 30, 160, 22, "txtP" & i)
        txtP(i).TextAlign = fmTextAlignRight
    Next i
    Set lblExtra = NewLabel("Values and probabilities (value:probability, separated by ;)", PAD, 150, 300, 28, cText, True)
    Set txtExtra = NewText(PAD, 182, 300, 54, "txtExtra")
    txtExtra.MultiLine = True: txtExtra.WordWrap = True

    NewLabel "Limits (optional)", PAD, 248, 120, 14, cMuted, False
    NewLabel "Minimum", PAD, 270, 60, 16, cText, False
    Set txtMin = NewText(PAD + 62, 266, 80, 22, "txtMin")
    NewLabel "Maximum", PAD + 156, 270, 60, 16, cText, False
    Set txtMax = NewText(PAD + 218, 266, 82, 22, "txtMax")
    txtMin.TextAlign = fmTextAlignRight: txtMax.TextAlign = fmTextAlignRight

    Set chkWhole = NewCheck("Round to whole numbers (headcount)", PAD, 300, 300, "chkWhole")
    Set chkScale = NewCheck("Scale the numbers to each selected cell's value", PAD, 324, 300, "chkScale")

    NewLabel "Preview (2,000 draws)", RX, 12, 200, 14, cMuted, False
    Set imgPrev = Me.Controls.Add("Forms.Image.1")
    With imgPrev
        .Left = RX: .Top = 30: .Width = PREVIEW_W: .Height = PREVIEW_H
        .BorderStyle = fmBorderStyleSingle: .BorderColor = cLine: .SpecialEffect = fmSpecialEffectFlat
        .PictureSizeMode = fmPictureSizeModeStretch
    End With
    Set lblStats = NewLabel("", RX, 148, 310, 16, cText, False)
    lblStats.Font.Bold = True
    NewLabel "Dark line = median.  Solid bars = the middle 80% of outcomes (P10 to P90).", RX, 166, 310, 28, cMuted, True
    NewLabel "When to use it", RX, 202, 200, 14, cMuted, False
    Set lblGuide = NewLabel("", RX, 220, 316, 170, cText, True)
    lblGuide.Font.Size = 8.5

    Set lblErr = NewLabel("", PAD, FH - 70, FW - 2 * PAD, 30, cErr, True)
    Set lblOk = NewButton("Add Input", "btnOk", FW - PAD - 190, FH - 38, 100, 26, True)
    NewButton "Cancel", "btnCancel", FW - PAD - 80, FH - 38, 80, 26, False
    Busy = False
End Sub

' Grow the window by the title bar / border so our layout fits exactly.
Private Sub UserForm_Activate()
    Me.Width = FW + (Me.Width - Me.InsideWidth)
    Me.Height = FH + (Me.Height - Me.InsideHeight)
End Sub

' The X counts as Cancel: hide the window, nothing saved.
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

' Make a tick box and hook its events.
Private Function NewCheck(ByVal caption As String, ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal id As String) As MSForms.CheckBox
    Dim c As MSForms.CheckBox
    Set c = Me.Controls.Add("Forms.CheckBox.1")
    With c
        .Caption = caption: .Left = l: .Top = t: .Width = w: .Height = 18
        .Font.Name = "Segoe UI": .Font.Size = 9: .ForeColor = cText: .BackStyle = fmBackStyleTransparent
    End With
    Hook c, id
    Set NewCheck = c
End Function

' Make a flat button from two labels: a colored box and the caption on top (a label cannot center its text
' vertically).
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

' Route this control's events to OnUi through the clsUiEvents wrapper (VBA needs WithEvents for controls made
' in code).
Private Sub Hook(ByVal c As Object, ByVal id As String)
    Dim h As New clsUiEvents
    Set h.Owner = Me: h.Id = id
    Select Case TypeName(c)
        Case "Label": Set h.Lbl = c
        Case "TextBox": Set h.Txt = c
        Case "ComboBox": Set h.Cbo = c
        Case "CheckBox": Set h.Chk = c
    End Select
    Hooks.Add h
End Sub

'==============================================================================
' OPEN ON A TARGET
'==============================================================================
Public Sub Begin(ByVal target As Range)
    Dim dist As String, p1 As Double, p2 As Double, p3 As Double, extra As String, lbl As String
    Dim hasMin As Boolean, minV As Double, hasMax As Boolean, maxV As Double, whole As Boolean, v As Variant
    Set mCells = target
    v = target.Cells(1, 1).Value2
    If IsNumeric(v) And Not IsEmpty(v) And VarType(v) <> vbString Then mBase = CDbl(v) Else mBase = 0
    lblCells.Caption = target.Worksheet.Name & "!" & target.Cells(1, 1).Address(False, False) & _
                       IIf(target.Cells.Count > 1, "  (+" & (target.Cells.Count - 1) & " more cells)", "") & _
                       vbCrLf & "Current value: " & Preview_FmtNum(mBase)
    chkScale.Visible = (target.Cells.Count > 1)
    chkScale.Value = (target.Cells.Count > 1)
    txtLabel.Enabled = (target.Cells.Count = 1)
    If target.Cells.Count = 1 Then
        txtLabel.Text = Setup_Label(target.Cells(1, 1))
    Else
        txtLabel.Text = "(each cell's own label)"
    End If
    If Setup_GetInput(target.Cells(1, 1), dist, p1, p2, p3, extra, lbl, hasMin, minV, hasMax, maxV, whole) Then
        If target.Cells.Count = 1 Then txtLabel.Text = lbl
        SetFields dist, p1, p2, p3, extra, IIf(hasMin, CStr(minV), ""), IIf(hasMax, CStr(maxV), ""), whole
        Me.Caption = "ILLSim - Edit Input"
        lblOk.Caption = "Save Input"
    Else
        SetDefaults "PERT"
    End If
End Sub

' Switch to a distribution and fill sensible starting numbers around the cell's current value (about +/-10%).
Private Sub SetDefaults(ByVal distName As String)
    Dim p1 As Double, p2 As Double, p3 As Double, extra As String
    Dist_Defaults Dist_Kind(distName), mBase, p1, p2, p3, extra
    SetFields distName, p1, p2, p3, extra
End Sub

' Fill the window (also used by the tests)
Public Sub SetFields(ByVal distName As String, ByVal p1 As Double, ByVal p2 As Double, ByVal p3 As Double, ByVal extra As String, _
                     Optional ByVal minClip As String = "", Optional ByVal maxClip As String = "", Optional ByVal whole As Boolean = False, _
                     Optional ByVal label As String = "")
    Busy = True
    Dim j As Long
    cboDist.ListIndex = -1
    For j = 0 To cboDist.ListCount - 1
        If cboDist.List(j) = Dist_Name(Dist_Kind(distName)) Then cboDist.ListIndex = j
    Next j
    txtP(1).Text = Fmt(p1): txtP(2).Text = Fmt(p2): txtP(3).Text = Fmt(p3)
    txtExtra.Text = extra
    txtMin.Text = minClip: txtMax.Text = maxClip
    chkWhole.Value = whole
    If Len(label) > 0 Then txtLabel.Text = label
    ShowRows
    Busy = False
    UpdatePreview
End Sub

' Tick or untick 'scale to each cell' (test hook).
Public Sub SetScale(ByVal on_ As Boolean)
    chkScale.Value = on_
End Sub

' A number as plain text for a box: no trailing '.' and no thousands separators.
Private Function Fmt(ByVal x As Double) As String
    Fmt = Format$(x, "General Number")
End Function

' Show only the number boxes this distribution uses, with the right captions
Private Sub ShowRows()
    Dim k As Long, i As Long, names As Variant, n As Long
    k = Dist_Kind(cboDist.Text)
    Select Case k
        Case DK_NORMAL, DK_LOGNORMAL: names = Array("Mean", "Standard deviation"): n = 2
        Case DK_TRIANGULAR, DK_PERT: names = Array("Minimum", "Most likely", "Maximum"): n = 3
        Case DK_UNIFORM: names = Array("Minimum", "Maximum"): n = 2
        Case DK_BERNOULLI: names = Array("Probability (0 to 1)"): n = 1
        Case DK_BINOMIAL: names = Array("Number of trials", "Probability each (0 to 1)"): n = 2
        Case DK_POISSON: names = Array("Average count"): n = 1
        Case DK_BETA: names = Array("Alpha (events + 1)", "Beta (non-events + 1)"): n = 2
        Case Else: n = 0
    End Select
    For i = 1 To 3
        lblP(i).Visible = (i <= n): txtP(i).Visible = (i <= n)
        If i <= n Then lblP(i).Caption = names(i - 1)
    Next i
    lblExtra.Visible = (k = DK_DISCRETE): txtExtra.Visible = (k = DK_DISCRETE)
    lblGuide.Caption = Guide_Text(k)
    If Not mCells Is Nothing Then chkScale.Visible = (mCells.Cells.Count > 1) And Not IsRateKind(k)
End Sub

' Probabilities and counts do not scale with a cell's size, so "scale to each cell" is hidden for them
Private Function IsRateKind(ByVal k As Long) As Boolean
    IsRateKind = (k = DK_BERNOULLI Or k = DK_BINOMIAL Or k = DK_POISSON Or k = DK_BETA)
End Function

'==============================================================================
' READ + PREVIEW
'==============================================================================
Private Function Num(ByVal t As String, ByRef ok As Boolean) As Double
    t = Replace(Replace(Trim$(t), ",", ""), " ", "")
    ok = (Len(t) > 0) And IsNumeric(t)
    If ok Then Num = Val(t)
End Function

' The distribution as typed.  False + a plain-English reason when something is off.
Private Function ReadSpec(ByRef s As DistSpec, ByRef msg As String) As Boolean
    Dim k As Long, p(1 To 3) As Double, i As Long, n As Long, ok As Boolean
    k = Dist_Kind(cboDist.Text)
    Select Case k
        Case DK_NORMAL, DK_LOGNORMAL, DK_UNIFORM, DK_BINOMIAL, DK_BETA: n = 2
        Case DK_BERNOULLI, DK_POISSON: n = 1
        Case DK_TRIANGULAR, DK_PERT: n = 3
        Case Else: n = 0
    End Select
    For i = 1 To n
        p(i) = Num(txtP(i).Text, ok)
        If Not ok Then msg = "'" & lblP(i).Caption & "' needs a number.": Exit Function
    Next i
    ReadSpec = Dist_Build(cboDist.Text, p(1), p(2), p(3), txtExtra.Text, s, msg)
End Function

' Read the optional minimum / maximum clip boxes.  False + a message when they make no sense.
Private Function ReadLimits(ByRef hasMin As Boolean, ByRef minV As Double, ByRef hasMax As Boolean, ByRef maxV As Double, ByRef msg As String) As Boolean
    Dim ok As Boolean
    hasMin = (Len(Trim$(txtMin.Text)) > 0): hasMax = (Len(Trim$(txtMax.Text)) > 0)
    If hasMin Then
        minV = Num(txtMin.Text, ok)
        If Not ok Then msg = "Minimum limit needs a number (or leave it blank).": Exit Function
    End If
    If hasMax Then
        maxV = Num(txtMax.Text, ok)
        If Not ok Then msg = "Maximum limit needs a number (or leave it blank).": Exit Function
    End If
    If hasMin And hasMax Then
        If minV > maxV Then msg = "The minimum limit is above the maximum limit.": Exit Function
    End If
    ReadLimits = True
End Function

' Redraw the histogram, stats line and error text from whatever is typed right now.  Runs on every keystroke,
' so it uses just 2,000 draws.
Private Sub UpdatePreview()
    Dim s As DistSpec, msg As String, hasMin As Boolean, minV As Double, hasMax As Boolean, maxV As Double
    Dim a() As Double
    If Busy Then Exit Sub
    lblErr.Caption = ""
    If Not ReadSpec(s, msg) Then lblStats.Caption = "": lblErr.Caption = msg: imgPrev.Picture = Nothing: Exit Sub
    If Not ReadLimits(hasMin, minV, hasMax, maxV, msg) Then lblErr.Caption = msg: Exit Sub
    a = Preview_Draws(s, hasMin, minV, hasMax, maxV, CBool(chkWhole.Value), 2000)
    lblStats.Caption = Preview_StatsText(a, 2000)
    If Preview_Bmp(a, 2000, Preview_Path()) Then imgPrev.Picture = LoadPicture(Preview_Path())
End Sub

' The stats line under the picture (test hook).
Public Function StatsText() As String
    StatsText = lblStats.Caption
End Function

' Distribution and its three numbers as 'Name|p1|p2|p3' (test hook).
Public Function FieldsText() As String
    FieldsText = cboDist.Text & "|" & txtP(1).Text & "|" & txtP(2).Text & "|" & txtP(3).Text
End Function

' The red error line (test hook).
Public Function ErrorText() As String
    ErrorText = lblErr.Caption
End Function

'==============================================================================
' SAVE
'==============================================================================

' Multiply the values in "v:p;v:p" by f (probabilities stay)
Private Function ScaleExtra(ByVal extra As String, ByVal f As Double) As String
    Dim parts() As String, kv() As String, i As Long, out As String
    If f = 1 Or Len(Trim$(extra)) = 0 Then ScaleExtra = extra: Exit Function
    parts = Split(extra, ";")
    For i = 0 To UBound(parts)
        kv = Split(parts(i), ":")
        If UBound(kv) = 1 Then
            If Len(out) > 0 Then out = out & ";"
            out = out & Trim$(Str$(Round(Val(kv(0)) * f, 6))) & ":" & Trim$(kv(1))
        End If
    Next i
    ScaleExtra = out
End Function

' Save the setup for every selected cell.  Returns "" when fine, otherwise why not.
Public Function Commit() As String
    Dim s As DistSpec, msg As String, hasMin As Boolean, minV As Double, hasMax As Boolean, maxV As Double
    Dim c As Range, f As Double, lbl As String, vMin As Variant, vMax As Variant, k As Long, v As Variant
    If Not ReadSpec(s, msg) Then Commit = msg: Exit Function
    If Not ReadLimits(hasMin, minV, hasMax, maxV, msg) Then Commit = msg: Exit Function
    AddedCount = 0
    For Each c In mCells.Cells
        f = 1
        If chkScale.Visible And CBool(chkScale.Value) And mBase <> 0 And Not IsRateKind(s.Kind) Then
            v = c.Value2
            If IsEmpty(v) Or Not IsNumeric(v) Or VarType(v) = vbString Then Commit = c.Address(False, False) & " is not a number.": Exit Function
            f = CDbl(v) / mBase
            If f <= 0 Then Commit = c.Address(False, False) & " has a different sign than the first cell, so it can't be scaled.": Exit Function
        End If
        If mCells.Cells.Count = 1 Then lbl = Trim$(txtLabel.Text) Else lbl = ""
        If hasMin Then vMin = minV * f Else vMin = Empty
        If hasMax Then vMax = maxV * f Else vMax = Empty
        msg = Setup_AddInput(c, cboDist.Text, s.P1 * f, s.P2 * f, s.P3 * f, ScaleExtra(txtExtra.Text, f), lbl, vMin, vMax, CBool(chkWhole.Value))
        If Len(msg) > 0 Then Commit = msg: Exit Function
        AddedCount = AddedCount + 1
    Next c
End Function

'==============================================================================
' EVENTS  (called by clsUiEvents)
'==============================================================================
Public Sub OnUi(ByVal id As String, ByVal evt As String)
    Dim msg As String
    If Busy Then Exit Sub
    Select Case id
        Case "cboDist"
            If Len(cboDist.Text) > 0 Then SetDefaults cboDist.Text
        Case "txtP1", "txtP2", "txtP3", "txtExtra", "txtMin", "txtMax", "chkWhole"
            UpdatePreview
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

' Placeholder so every window has the same event surface.
Public Sub OnHover(ByVal id As String)
End Sub
