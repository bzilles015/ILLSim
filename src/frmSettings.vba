Option Explicit

'==============================================================================
' Form: frmSettings   (Tools > Settings)
' Purpose:
'   Every ILLSim setting in one window, with three presets.  Saved to
'   %APPDATA%\ILLSim\settings.ini (see modSettings).
'   Test hooks: LoadCurrent, SetValues, Preset, Commit, ValuesText.
'==============================================================================

Private Const FW As Single = 520
Private Const FH As Single = 500
Private Const PAD As Single = 16

Private cBg As Long, cText As Long, cMuted As Long, cLine As Long, cBlue As Long, cErr As Long
Private Hooks As Collection
Private txtIter As MSForms.TextBox
Private txtSeed As MSForms.TextBox
Private chkFixed As MSForms.CheckBox
Private chkLhs As MSForms.CheckBox
Private chkMarkers As MSForms.CheckBox
Private chkHere As MSForms.CheckBox
Private lblErr As MSForms.Label
Private Busy As Boolean

Public Accepted As Boolean

' Builds the presets, the run options, the results option and the Save / Cancel buttons.
Private Sub UserForm_Initialize()
    cBg = RGB(255, 255, 255): cText = RGB(17, 24, 39): cMuted = RGB(107, 114, 128)
    cLine = RGB(209, 213, 219): cBlue = RGB(37, 99, 235): cErr = RGB(185, 28, 28)
    Set Hooks = New Collection
    Busy = True
    Me.Caption = "ILLSim - Settings"
    Me.BackColor = cBg
    Me.Width = FW + 12: Me.Height = FH + 29
    Me.Font.Name = "Segoe UI": Me.Font.Size = 9

    NewLabel "Presets", PAD, 12, 200, 14, cMuted, False, False
    NewButton "Quick  (1,000)", "pQuick", PAD, 30, 150, 28, False
    NewButton "Standard  (5,000)", "pStandard", PAD + 160, 30, 150, 28, False
    NewButton "Deep  (25,000, LHS)", "pDeep", PAD + 320, 30, 160, 28, False

    NewLabel "Run", PAD, 78, 200, 14, cMuted, False, False
    NewLabel "Iterations", PAD, 100, 150, 16, cText, False, False
    Set txtIter = NewText(PAD + 160, 96, 110, 22, "txtIter")
    NewLabel "How many times the model is recalculated. 5,000 is a good start; use more for smooth tails.", PAD, 122, FW - 2 * PAD, 14, cMuted, False, False
    Set chkFixed = NewCheck("Repeatable results (fixed seed)", PAD, 148, 260, "chkFixed")
    NewLabel "Seed", PAD + 290, 150, 40, 16, cText, False, False
    Set txtSeed = NewText(PAD + 330, 146, 110, 22, "txtSeed")
    Set chkLhs = NewCheck("Latin Hypercube sampling (steadier results with fewer iterations)", PAD, 176, 440, "chkLhs")

    NewLabel "Results", PAD, 214, 200, 14, cMuted, False, False
    Set chkHere = NewCheck("Put results in this workbook (adds sheets named ILLSim ..., replaced on every run)", PAD, 236, 470, "chkHere")
    NewLabel "Off = every run opens a new workbook, which is the safer default. On keeps the model and its results together but makes the file larger (the Raw Data sheet holds up to 100,000 rows).", PAD, 260, FW - 2 * PAD, 42, cMuted, False, True

    NewLabel "Look", PAD, 316, 200, 14, cMuted, False, False
    Set chkMarkers = NewCheck("Color input cells purple and output cells green", PAD, 338, 440, "chkMarkers")
    NewLabel "Done with conditional formatting, so your own formatting stays untouched.", PAD + 20, 358, FW - 2 * PAD, 14, cMuted, False, False

    Set lblErr = NewLabel("", PAD, FH - 78, FW - 2 * PAD, 30, cErr, False, True)
    NewButton "Save", "btnOk", FW - PAD - 190, FH - 40, 100, 28, True
    NewButton "Cancel", "btnCancel", FW - PAD - 80, FH - 40, 80, 28, False
    Busy = False
End Sub

' Grow the window by the title bar / border so our layout fits exactly.
Private Sub UserForm_Activate()
    Me.Width = FW + (Me.Width - Me.InsideWidth)
    Me.Height = FH + (Me.Height - Me.InsideHeight)
End Sub

' The X counts as Cancel: nothing is saved.
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then Cancel = True: Accepted = False: Me.Hide
End Sub

' Make a text label (bold and wrap are optional).
Private Function NewLabel(ByVal caption As String, ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single, _
                          ByVal fore As Long, ByVal bold As Boolean, ByVal wrap As Boolean) As MSForms.Label
    Dim c As MSForms.Label
    Set c = Me.Controls.Add("Forms.Label.1")
    With c
        .Caption = caption: .Left = l: .Top = t: .Width = w: .Height = h
        .Font.Name = "Segoe UI": .Font.Size = 9: .Font.Bold = bold: .ForeColor = fore
        .WordWrap = wrap: .BackStyle = fmBackStyleTransparent
    End With
    Set NewLabel = c
End Function

' Make a right-aligned text box (these boxes all hold numbers).
Private Function NewText(ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single, ByVal id As String) As MSForms.TextBox
    Dim c As MSForms.TextBox
    Set c = Me.Controls.Add("Forms.TextBox.1")
    With c
        .Left = l: .Top = t: .Width = w: .Height = h
        .SpecialEffect = fmSpecialEffectFlat: .BorderStyle = fmBorderStyleSingle: .BorderColor = cLine
        .Font.Name = "Segoe UI": .Font.Size = 9.5: .ForeColor = cText: .TextAlign = fmTextAlignRight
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

' Route this control's events to OnUi through the clsUiEvents wrapper.
Private Sub Hook(ByVal c As Object, ByVal id As String)
    Dim h As New clsUiEvents
    Set h.Owner = Me: h.Id = id
    Select Case TypeName(c)
        Case "Label": Set h.Lbl = c
        Case "TextBox": Set h.Txt = c
        Case "CheckBox": Set h.Chk = c
    End Select
    Hooks.Add h
End Sub

'==============================================================================
Public Sub LoadCurrent()
    SetValues Set_Iterations(), Set_SeedIsFixed(), Set_Seed(), (Set_Sampling() = "LHS"), Set_ShowMarkers(), Set_ResultsHere()
End Sub

' Put values into the window.  iter may be a number or text; text is kept exactly as typed so the tests can
' try bad input.
Public Sub SetValues(ByVal iter As Variant, ByVal fixedSeed As Boolean, ByVal seed As Double, ByVal lhs As Boolean, ByVal markers As Boolean, ByVal here As Boolean)
    Busy = True
    If VarType(iter) = vbString Then txtIter.Text = iter Else txtIter.Text = Format$(iter, "#,##0")      ' text is kept as typed
    chkFixed.Value = fixedSeed
    txtSeed.Text = Format$(seed, "0")
    chkLhs.Value = lhs
    chkMarkers.Value = markers
    chkHere.Value = here
    txtSeed.Enabled = fixedSeed
    Busy = False
End Sub

' Quick / Standard / Deep: change only the iterations and sampling; the other settings are left alone.
Public Sub Preset(ByVal which As String)
    Select Case LCase$(which)
        Case "quick": txtIter.Text = "1,000": chkLhs.Value = False
        Case "standard": txtIter.Text = "5,000": chkLhs.Value = False
        Case "deep": txtIter.Text = "25,000": chkLhs.Value = True
    End Select
End Sub

' Everything in the window as 'iterations|fixed|seed|lhs|markers|here' (test hook).
Public Function ValuesText() As String
    ValuesText = txtIter.Text & "|" & chkFixed.Value & "|" & txtSeed.Text & "|" & chkLhs.Value & "|" & chkMarkers.Value & "|" & chkHere.Value
End Function

' Validate and save.  "" when fine, otherwise why not.
Public Function Commit() As String
    Dim t As String, n As Double, sd As Double
    t = Replace(Replace(Trim$(txtIter.Text), ",", ""), " ", "")
    If Not IsNumeric(t) Or Len(t) = 0 Then Commit = "Iterations needs a whole number.": Exit Function
    n = Val(t)
    If n < 2 Or n > MAX_ITERATIONS Or n <> Int(n) Then Commit = "Iterations must be a whole number from 2 to " & Format$(MAX_ITERATIONS, "#,##0") & ".": Exit Function
    t = Replace(Replace(Trim$(txtSeed.Text), ",", ""), " ", "")
    If CBool(chkFixed.Value) Then
        If Not IsNumeric(t) Or Len(t) = 0 Then Commit = "The seed needs a whole number (for example 12345).": Exit Function
        sd = Val(t)
        If sd < 0 Or sd > 4294967295# Or sd <> Int(sd) Then Commit = "The seed must be a whole number from 0 to 4,294,967,295.": Exit Function
        SaveSetting "Seed", Format$(sd, "0")
    End If
    SaveSetting "Iterations", Format$(n, "0")
    SaveSetting "SeedMode", IIf(CBool(chkFixed.Value), "Fixed", "Random")
    SaveSetting "Sampling", IIf(CBool(chkLhs.Value), "LHS", "Simple")
    SaveSetting "ShowMarkers", IIf(CBool(chkMarkers.Value), "1", "0")
    SaveSetting "ResultsTarget", IIf(CBool(chkHere.Value), "This", "New")
End Function

' Every control event arrives here.  Presets fill the boxes; Save validates then closes.
Public Sub OnUi(ByVal id As String, ByVal evt As String)
    Dim msg As String
    If Busy Then Exit Sub
    Select Case id
        Case "chkFixed": txtSeed.Enabled = CBool(chkFixed.Value)
        Case "pQuick": Preset "quick"
        Case "pStandard": Preset "standard"
        Case "pDeep": Preset "deep"
        Case "btnOk"
            msg = Commit()
            If Len(msg) > 0 Then
                lblErr.Caption = msg
            Else
                Accepted = True: Me.Hide
            End If
        Case "btnCancel": Accepted = False: Me.Hide
    End Select
End Sub

' Placeholder so every window has the same event surface.
Public Sub OnHover(ByVal id As String)
End Sub
