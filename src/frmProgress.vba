Option Explicit

'==============================================================================
' Form: frmProgress   (shown while a simulation runs)
' Purpose:
'   Progress bar, iteration count, elapsed time and an estimate of the time
'   left, plus a Stop button (Esc also works).  Shown modeless by the engine,
'   which calls Update every so often and reads Stopped.
'==============================================================================

Private Const FW As Single = 420
Private Const FH As Single = 176
Private Const PAD As Single = 16
Private Const BAR_W As Single = 388

Private cBg As Long, cText As Long, cMuted As Long, cLine As Long, cBlue As Long
Private Hooks As Collection
Private lblCount As MSForms.Label
Private lblTime As MSForms.Label
Private barFill As MSForms.Label
Private mN As Long

Public Stopped As Boolean

' Builds the title text, the bar (a gray track with a blue fill on top) and the Stop button.
Private Sub UserForm_Initialize()
    cBg = RGB(255, 255, 255): cText = RGB(17, 24, 39): cMuted = RGB(107, 114, 128)
    cLine = RGB(209, 213, 219): cBlue = RGB(37, 99, 235)
    Set Hooks = New Collection
    Me.Caption = "ILLSim - Running"
    Me.BackColor = cBg
    Me.Width = FW + 12: Me.Height = FH + 29
    Me.Font.Name = "Segoe UI": Me.Font.Size = 9

    Set lblCount = NewLabel("Starting...", PAD, 16, FW - 2 * PAD, 22, cText, 12, True)
    Dim track As MSForms.Label
    Set track = Me.Controls.Add("Forms.Label.1")
    With track
        .Caption = "": .Left = PAD: .Top = 50: .Width = BAR_W: .Height = 16
        .BackColor = RGB(229, 231, 235): .BorderStyle = fmBorderStyleNone
    End With
    Set barFill = Me.Controls.Add("Forms.Label.1")
    With barFill
        .Caption = "": .Left = PAD: .Top = 50: .Width = 1: .Height = 16
        .BackColor = cBlue: .BorderStyle = fmBorderStyleNone
    End With
    Set lblTime = NewLabel("", PAD, 76, FW - 2 * PAD, 20, cMuted, 9.5, False)
    NewLabel "Press Esc or Stop to end early. Your inputs are put back either way.", PAD, 100, FW - 2 * PAD, 16, cMuted, 8.5, False

    Dim bg As MSForms.Label, c As MSForms.Label
    Set bg = Me.Controls.Add("Forms.Label.1")
    With bg
        .Caption = "": .Left = FW - PAD - 90: .Top = FH - 44: .Width = 90: .Height = 28
        .SpecialEffect = fmSpecialEffectFlat: .BorderStyle = fmBorderStyleSingle
        .BackColor = RGB(243, 244, 246): .BorderColor = cLine
    End With
    Hook bg, "btnStop"
    Set c = Me.Controls.Add("Forms.Label.1")
    With c
        .Caption = "Stop": .Left = FW - PAD - 90: .Width = 90: .Height = 16: .Top = FH - 44 + 6
        .Font.Name = "Segoe UI": .Font.Size = 9.5: .TextAlign = fmTextAlignCenter: .BackStyle = fmBackStyleTransparent: .ForeColor = cText
    End With
    Hook c, "btnStop"
End Sub

' Grow the window by the title bar / border so our layout fits exactly.
Private Sub UserForm_Activate()
    Me.Width = FW + (Me.Width - Me.InsideWidth)
    Me.Height = FH + (Me.Height - Me.InsideHeight)
End Sub

' The X does not close the window mid-run; it acts like Stop so the run can finish cleanly and put the inputs
' back.
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then Cancel = True: Stopped = True
End Sub

' Make a text label.
Private Function NewLabel(ByVal caption As String, ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single, _
                          ByVal fore As Long, ByVal size As Single, ByVal bold As Boolean) As MSForms.Label
    Dim c As MSForms.Label
    Set c = Me.Controls.Add("Forms.Label.1")
    With c
        .Caption = caption: .Left = l: .Top = t: .Width = w: .Height = h
        .Font.Name = "Segoe UI": .Font.Size = size: .Font.Bold = bold: .ForeColor = fore
        .BackStyle = fmBackStyleTransparent
    End With
    Set NewLabel = c
End Function

' Route this control's events to OnUi through the clsUiEvents wrapper.
Private Sub Hook(ByVal c As Object, ByVal id As String)
    Dim h As New clsUiEvents
    Set h.Owner = Me: h.Id = id
    Set h.Lbl = c
    Hooks.Add h
End Sub

' Get ready for a run of n iterations.
Public Sub Begin(ByVal n As Long)
    mN = n
    Stopped = False
    Update 0, 0
End Sub

' m:ss for a number of seconds
Public Function Clock(ByVal secs As Double) As String
    Dim s As Long
    If secs < 0 Then secs = 0
    s = CLng(secs)
    If s >= 3600 Then
        Clock = (s \ 3600) & ":" & Format$((s \ 60) Mod 60, "00") & ":" & Format$(s Mod 60, "00")
    Else
        Clock = (s \ 60) & ":" & Format$(s Mod 60, "00")
    End If
End Function

' Show 'it of n', move the bar, and estimate the time left from the average speed so far.  Needs 5 iterations
' before it trusts the speed.
Public Sub Update(ByVal it As Long, ByVal elapsed As Double)
    Dim frac As Double
    If mN > 0 Then frac = it / mN
    If frac > 1 Then frac = 1
    lblCount.Caption = Format$(it, "#,##0") & " of " & Format$(mN, "#,##0") & "   (" & Format$(frac, "0%") & ")"
    barFill.Width = IIf(frac * BAR_W < 1, 1, frac * BAR_W)
    If it >= 5 And elapsed > 0 Then
        lblTime.Caption = "Elapsed " & Clock(elapsed) & "     About " & Clock(elapsed / it * (mN - it)) & " left"
    Else
        lblTime.Caption = "Estimating time..."
    End If
    Me.Repaint
End Sub

' The two text lines as one string (test hook).
Public Function StatusText() As String
    StatusText = lblCount.Caption & " | " & lblTime.Caption
End Function

' The Stop button was clicked: set the flag the engine checks every iteration.
Public Sub OnUi(ByVal id As String, ByVal evt As String)
    If id = "btnStop" Then Stopped = True: lblTime.Caption = "Stopping..."
End Sub

' Placeholder so every window has the same event surface.
Public Sub OnHover(ByVal id As String)
End Sub
