Attribute VB_Name = "modSelfTest"
Option Explicit

Private mDemoIn As frmInput
Private mDemoMan As frmManager
Private mDemoAttr As frmAttrition
Private mDemoCorr As frmCorrelation
Private mDemoProg As frmProgress
Private mDemoSet As frmSettings

'==============================================================================
' Module: modSelfTest   (only built with  build.ps1 -Dev ; never shipped)
' Purpose: lets tests\run-tests.ps1 push a million draws through the engine
'          inside Excel (a million COM calls from PowerShell would take forever).
'==============================================================================

Public Sub ST_SetSilent(ByVal b As Boolean)
    Sim_Silent = b
End Sub

Public Function ST_LastError() As String
    ST_LastError = Sim_LastError
End Function

Public Function ST_LastDone() As Long
    ST_LastDone = Sim_LastDone
End Function

'------------------------------------------------------------------------------
' Phase 2 hooks: preview, Add Input window, Manager
'------------------------------------------------------------------------------
' Array(mean, P10, P50, P90, bmp file length)
Public Function ST_Preview(ByVal nm As String, ByVal p1 As Double, ByVal p2 As Double, ByVal p3 As Double, ByVal extra As String) As Variant
    Dim s As DistSpec, msg As String, a() As Double, len_ As Long
    If Not Dist_Build(nm, p1, p2, p3, extra, s, msg) Then ST_Preview = msg: Exit Function
    a = Preview_Draws(s, False, 0, False, 0, False, 4000)
    If Preview_Bmp(a, 4000, Preview_Path()) Then len_ = FileLen(Preview_Path())
    ST_Preview = Array(Preview_Mean(a, 4000), Pctl(a, 4000, 0.1), Pctl(a, 4000, 0.5), Pctl(a, 4000, 0.9), len_)
End Function

' Fill the Add Input window and save: returns "stats|commit message|error line"
Public Function ST_InputForm(ByVal target As Range, ByVal dist As String, ByVal p1 As Double, ByVal p2 As Double, _
                             ByVal p3 As Double, ByVal extra As String, ByVal scaleIt As Boolean) As String
    Dim f As frmInput
    Set f = New frmInput
    f.Begin target
    f.SetFields dist, p1, p2, p3, extra
    f.SetScale scaleIt
    ST_InputForm = f.StatsText() & "|" & f.Commit() & "|" & f.ErrorText()
    Unload f
End Function

' What the window shows when opened on a cell: "dist|p1|p2|p3"
Public Function ST_InputFormLoad(ByVal target As Range) As String
    Dim f As frmInput
    Set f = New frmInput
    f.Begin target
    ST_InputFormLoad = f.FieldsText()
    Unload f
End Function

Public Function ST_ClearAll(ByVal wb As Workbook) As String
    On Error GoTo Oops
    Setup_ClearAll wb
    ST_ClearAll = "ok"
    Exit Function
Oops:
    ST_ClearAll = "ERR " & Err.Number & ": " & Err.Description
End Function

Public Function ST_ManagerRows(ByVal wb As Workbook) As Long
    Dim f As frmManager
    Set f = New frmManager
    f.Begin wb
    ST_ManagerRows = f.RowCount()
    Unload f
End Function

Public Sub ST_ManagerRemove(ByVal wb As Workbook, ByVal i As Long)
    Dim f As frmManager
    Set f = New frmManager
    f.Begin wb
    f.DoRemove i
    Unload f
End Sub

Public Sub ST_ManagerToggle(ByVal wb As Workbook, ByVal i As Long)
    Dim f As frmManager
    Set f = New frmManager
    f.Begin wb
    f.DoToggle i
    Unload f
End Sub

' Windows left open (modeless) so a screenshot can be taken
Public Sub ST_DemoInput(ByVal target As Range, ByVal dist As String, ByVal p1 As Double, ByVal p2 As Double, ByVal p3 As Double, ByVal extra As String)
    Set mDemoIn = New frmInput
    mDemoIn.Begin target
    mDemoIn.SetFields dist, p1, p2, p3, extra
    mDemoIn.Show vbModeless
End Sub

Public Sub ST_DemoManager(ByVal wb As Workbook)
    Set mDemoMan = New frmManager
    mDemoMan.Begin wb
    mDemoMan.Show vbModeless
End Sub

Public Sub ST_DemoClose()
    On Error Resume Next
    If Not mDemoIn Is Nothing Then Unload mDemoIn
    If Not mDemoMan Is Nothing Then Unload mDemoMan
    If Not mDemoAttr Is Nothing Then Unload mDemoAttr: Set mDemoAttr = Nothing
    If Not mDemoCorr Is Nothing Then Unload mDemoCorr: Set mDemoCorr = Nothing
    If Not mDemoProg Is Nothing Then Unload mDemoProg: Set mDemoProg = Nothing
    If Not mDemoSet Is Nothing Then Unload mDemoSet: Set mDemoSet = Nothing
    Set mDemoIn = Nothing: Set mDemoMan = Nothing
End Sub

' First MT19937 output for a seed, as an unsigned number
Public Function ST_MTFirst(ByVal seed As Double) As Double
    MT_Seed seed
    ST_MTFirst = MT_U32D()
End Function

Public Function ST_NormInv(ByVal u As Double) As Double
    ST_NormInv = NormSInv(u)
End Function

Public Function ST_BetaInv(ByVal u As Double, ByVal a As Double, ByVal b As Double) As Double
    ST_BetaInv = BetaInv(u, a, b, LogGamma(a) + LogGamma(b) - LogGamma(a + b))
End Function

' Uniform draw check: returns Array(mean, sd) of n MT_Double() values
Public Function ST_Uniform(ByVal seed As Double, ByVal n As Long) As Variant
    Dim i As Long, s As Double, ss As Double, u As Double
    MT_Seed seed
    For i = 1 To n
        u = MT_Double()
        s = s + u: ss = ss + u * u
    Next i
    ST_Uniform = Array(s / n, Sqr(ss / n - (s / n) ^ 2))
End Function

' n draws from a distribution -> Array(mean, sd, p10, p50, p90, min, max)
Public Function ST_Stats(ByVal nm As String, ByVal p1 As Double, ByVal p2 As Double, ByVal p3 As Double, _
                         ByVal extra As String, ByVal n As Long, ByVal seed As Double) As Variant
    Dim s As DistSpec, msg As String, i As Long, a() As Double, sm As Double, ss As Double, m As Double
    If Not Dist_Build(nm, p1, p2, p3, extra, s, msg) Then ST_Stats = msg: Exit Function
    MT_Seed seed
    ReDim a(1 To n)
    For i = 1 To n
        a(i) = Dist_Inv(s, MT_Double())
        sm = sm + a(i)
    Next i
    m = sm / n
    For i = 1 To n: ss = ss + (a(i) - m) ^ 2: Next i
    Sort a, 1, n
    ST_Stats = Array(m, Sqr(ss / (n - 1)), a(Int(0.1 * n)), a(Int(0.5 * n)), a(Int(0.9 * n)), a(1), a(n))
End Function

Private Sub Sort(ByRef a() As Double, ByVal lo As Long, ByVal hi As Long)
    Dim i As Long, j As Long, p As Double, t As Double
    Do While lo < hi
        i = lo: j = hi: p = a((lo + hi) \ 2)
        Do
            Do While a(i) < p: i = i + 1: Loop
            Do While a(j) > p: j = j - 1: Loop
            If i <= j Then
                t = a(i): a(i) = a(j): a(j) = t
                i = i + 1: j = j - 1
            End If
        Loop While i <= j
        If j - lo < hi - i Then
            If lo < j Then Sort a, lo, j
            lo = i
        Else
            If i < hi Then Sort a, i, hi
            hi = j
        End If
    Loop
End Sub

' Does the same seed give the same draws?  (two runs of 1,000 values)
Public Function ST_Repeatable(ByVal seed As Double) As Boolean
    Dim a(1 To 1000) As Double, i As Long
    MT_Seed seed
    For i = 1 To 1000: a(i) = MT_Double(): Next i
    MT_Seed seed
    For i = 1 To 1000
        If a(i) <> MT_Double() Then Exit Function
    Next i
    ST_Repeatable = True
End Function

' One inverse-CDF value (new distributions)
Public Function ST_DistInv(ByVal nm As String, ByVal p1 As Double, ByVal p2 As Double, ByVal p3 As Double, ByVal u As Double) As Variant
    Dim s As DistSpec, msg As String
    If Not Dist_Build(nm, p1, p2, p3, "", s, msg) Then ST_DistInv = msg: Exit Function
    ST_DistInv = Dist_Inv(s, u)
End Function

' Spearman rank correlation of two 0-based arrays; also returns the ranks of x
Public Function ST_Spearman(ByVal x As Variant, ByVal y As Variant) As Variant
    Dim n As Long, i As Long, a() As Double, b() As Double, ra() As Double, rb() As Double, rk() As Variant
    n = UBound(x) - LBound(x) + 1
    ReDim a(1 To n): ReDim b(1 To n)
    For i = 1 To n: a(i) = x(LBound(x) + i - 1): b(i) = y(LBound(y) + i - 1): Next i
    Sens_Ranks a, n, ra: Sens_Ranks b, n, rb
    ReDim rk(0 To n - 1)
    For i = 1 To n: rk(i - 1) = ra(i): Next i
    ST_Spearman = Array(Sens_Pearson(ra, rb, n), rk)
End Function

' Attrition Helper window without clicking: returns Array(preview text, Commit result)
Public Function ST_Attrition(ByVal target As Range, ByVal hc As String, ByVal pct As String) As Variant
    Dim f As frmAttrition, d As String, r As String
    Set f = New frmAttrition
    f.Begin target
    f.SetValues hc, pct
    d = f.Describe()
    r = f.Commit()
    Unload f
    ST_Attrition = Array(d, r & " ")
End Function

Public Sub ST_DemoAttrition(ByVal target As Range, ByVal hc As String, ByVal pct As String)
    Set mDemoAttr = New frmAttrition
    mDemoAttr.Begin target
    mDemoAttr.SetValues hc, pct
    mDemoAttr.Show vbModeless
End Sub

'------------------------------------------------------------------------------
' Phase 5 hooks
'------------------------------------------------------------------------------
Public Function ST_NormCdf(ByVal x As Double) As Double
    ST_NormCdf = NormCdf(x)
End Function

' 3x3 matrix from three correlations: Array(positive definite?, biggest |L*L' - C|)
Public Function ST_Chol(ByVal r12 As Double, ByVal r13 As Double, ByVal r23 As Double) As Variant
    Dim C(1 To 3, 1 To 3) As Double, L() As Double, i As Long, j As Long, k As Long, s As Double, e As Double
    C(1, 1) = 1: C(2, 2) = 1: C(3, 3) = 1
    C(1, 2) = r12: C(2, 1) = r12: C(1, 3) = r13: C(3, 1) = r13: C(2, 3) = r23: C(3, 2) = r23
    If Not Corr_Cholesky(C, 3, L) Then ST_Chol = Array(False, 0#): Exit Function
    For i = 1 To 3
        For j = 1 To 3
            s = 0
            For k = 1 To 3: s = s + L(i, k) * L(j, k): Next k
            If Abs(s - C(i, j)) > e Then e = Abs(s - C(i, j))
        Next j
    Next i
    ST_Chol = Array(True, e)
End Function

' Correlations window without clicking.  Add a pair (positions in the input list) -> Array(message, rows, first row text, input count)
Public Function ST_CorrAdd(ByVal wb As Workbook, ByVal ia As Long, ByVal ib As Long, ByVal rho As Double) As Variant
    Dim f As frmCorrelation, m As String
    Set f = New frmCorrelation
    f.Begin wb
    m = f.DoAdd(ia, ib, rho)
    ST_CorrAdd = Array(m & " ", f.RowCount(), f.PairText(1) & " ", f.InputCount())
    Unload f
End Function

Public Function ST_CorrRemove(ByVal wb As Workbook, ByVal i As Long) As Long
    Dim f As frmCorrelation
    Set f = New frmCorrelation
    f.Begin wb
    f.DoRemove i
    ST_CorrRemove = f.RowCount()
    Unload f
End Function

Public Function ST_CorrCount(ByVal wb As Workbook) As Long
    ST_CorrCount = Corr_Count(wb)
End Function

' Progress window: Array(text after Update, stopped before, stopped after Stop, clock for 3725 s)
Public Function ST_Progress(ByVal n As Long, ByVal it As Long, ByVal el As Double) As Variant
    Dim f As frmProgress, t As String, s0 As Boolean
    Set f = New frmProgress
    f.Begin n
    f.Update it, el
    t = f.StatusText()
    s0 = f.Stopped
    f.OnUi "btnStop", "Click"
    ST_Progress = Array(t, s0, f.Stopped, f.Clock(3725))
    Unload f
End Function

Public Sub ST_SetProgress(ByVal show As Boolean, ByVal stopAt As Long)
    Sim_TestProgress = show
    Sim_TestStopAt = stopAt
End Sub

Public Function ST_FormCount() As Long
    ST_FormCount = VBA.UserForms.Count
End Function

Public Sub ST_DemoCorr(ByVal wb As Workbook)
    Set mDemoCorr = New frmCorrelation
    mDemoCorr.Begin wb
    mDemoCorr.Show vbModeless
End Sub

Public Sub ST_DemoProgress(ByVal n As Long, ByVal it As Long, ByVal el As Double)
    Set mDemoProg = New frmProgress
    mDemoProg.Begin n
    mDemoProg.Show vbModeless
    mDemoProg.Update it, el
End Sub

' Settings window without clicking: Array(values after load, message from Commit, values after preset)
Public Function ST_SettingsForm(ByVal presetName As String, ByVal iterText As String, ByVal seedText As String) As Variant
    Dim f As frmSettings, a As String, m As String
    Set f = New frmSettings
    f.LoadCurrent
    a = f.ValuesText()
    If Len(presetName) > 0 Then f.Preset presetName
    Dim b As String: b = f.ValuesText()
    If Len(iterText) > 0 Then f.SetValues iterText, True, Val(seedText), False, True, False
    m = f.Commit()
    Unload f
    ST_SettingsForm = Array(a, m & " ", b)
End Function

Public Sub ST_DemoSettings()
    Dim f As frmSettings
    Set f = New frmSettings
    f.LoadCurrent
    f.Show vbModeless
    Set mDemoSet = f
End Sub
