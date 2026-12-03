Attribute VB_Name = "modCorr"
Option Explicit

'==============================================================================
' Module: modCorr
' Purpose:
'   Correlation between random inputs (Gaussian copula).
'   The user gives a RANK (Spearman) correlation for a pair of inputs, such as
'   growth vs churn = -0.5.  Every iteration then draws correlated normals,
'   turns them into uniforms, and pushes those through each input's own
'   distribution, so every input keeps its own shape and only the pairing changes.
'
'   Stored on the very-hidden _ILLSim sheet, columns U:W (Input A, Input B, rank correlation).
'   An input is named "Sheet!Cell".  Pairs that mention a removed input are dropped.
'   A rank correlation r is turned into the normal-scale one with 2 * sin(pi * r / 6).
'==============================================================================

Public Const COL_CORR As Long = 21              ' column U
Private Const PI As Double = 3.14159265358979

' An input's name for correlation purposes: 'Sheet!Cell'.  Stable even if the label changes.
Public Function Corr_Key(ByVal sh As String, ByVal addr As String) As String
    Corr_Key = sh & "!" & addr
End Function

' Keys of every input on the setup sheet (enabled or not), row by row from row 2
Private Function InputKeys(ByVal ws As Worksheet, ByVal enabledOnly As Boolean) As Collection
    Dim r As Long, last As Long, c As New Collection
    last = Setup_LastRow(ws, 1)
    For r = 2 To last
        If Not enabledOnly Or CLng(Val(ws.Cells(r, 13).Value2 & "")) = 1 Then
            c.Add Corr_Key(CStr(ws.Cells(r, 1).Value2), CStr(ws.Cells(r, 2).Value2))
        End If
    Next r
    Set InputKeys = c
End Function

' True when the key is in the collection.
Private Function KeyExists(ByVal c As Collection, ByVal k As String) As Boolean
    Dim v As Variant
    For Each v In c
        If CStr(v) = k Then KeyExists = True: Exit Function
    Next v
End Function

' How many pairs are defined in this workbook.
Public Function Corr_Count(ByVal wb As Workbook) As Long
    Dim ws As Worksheet
    Set ws = Setup_Sheet(wb, False)
    If ws Is Nothing Then Exit Function
    Corr_Count = Setup_LastRow(ws, COL_CORR) - 1
    If Corr_Count < 0 Then Corr_Count = 0
End Function

' Row of a pair (either order), 0 when none
Private Function FindPair(ByVal ws As Worksheet, ByVal a As String, ByVal b As String) As Long
    Dim r As Long, last As Long, x As String, y As String
    last = Setup_LastRow(ws, COL_CORR)
    For r = 2 To last
        x = CStr(ws.Cells(r, COL_CORR).Value2): y = CStr(ws.Cells(r, COL_CORR + 1).Value2)
        If (x = a And y = b) Or (x = b And y = a) Then FindPair = r: Exit Function
    Next r
End Function

' Add, change or (rho = 0) remove a pair.  Returns "" when fine, otherwise why not.
Public Function Corr_Set(ByVal wb As Workbook, ByVal keyA As String, ByVal keyB As String, ByVal rho As Double) As String
    Dim ws As Worksheet, ks As Collection, r As Long
    Set ws = Setup_Sheet(wb, False)
    If ws Is Nothing Then Corr_Set = "Add some inputs first.": Exit Function
    Set ks = InputKeys(ws, False)
    If Not KeyExists(ks, keyA) Then Corr_Set = "'" & keyA & "' is not one of the inputs.": Exit Function
    If Not KeyExists(ks, keyB) Then Corr_Set = "'" & keyB & "' is not one of the inputs.": Exit Function
    If keyA = keyB Then Corr_Set = "Pick two different inputs.": Exit Function
    If rho <= -1 Or rho >= 1 Then Corr_Set = "The correlation must be above -1 and below +1 (for example 0.6 or -0.4).": Exit Function
    r = FindPair(ws, keyA, keyB)
    If rho = 0 Then
        If r > 0 Then ws.Range(ws.Cells(r, COL_CORR), ws.Cells(r, COL_CORR + 2)).Delete Shift:=xlUp
        Exit Function
    End If
    If r = 0 Then r = Setup_LastRow(ws, COL_CORR) + 1
    ws.Cells(r, COL_CORR).NumberFormat = "@": ws.Cells(r, COL_CORR + 1).NumberFormat = "@"
    ws.Cells(r, COL_CORR).Value2 = keyA
    ws.Cells(r, COL_CORR + 1).Value2 = keyB
    ws.Cells(r, COL_CORR + 2).Value2 = rho
End Function

' Delete one pair by its row on the setup sheet.
Public Sub Corr_Remove(ByVal wb As Workbook, ByVal row As Long)
    Dim ws As Worksheet
    Set ws = Setup_Sheet(wb, False)
    If ws Is Nothing Then Exit Sub
    If row < 2 Or row > Setup_LastRow(ws, COL_CORR) Then Exit Sub
    ws.Range(ws.Cells(row, COL_CORR), ws.Cells(row, COL_CORR + 2)).Delete Shift:=xlUp
End Sub

' Drop pairs that mention an input that no longer exists
Public Sub Corr_Purge(ByVal wb As Workbook)
    Dim ws As Worksheet, ks As Collection, r As Long
    Set ws = Setup_Sheet(wb, False)
    If ws Is Nothing Then Exit Sub
    Set ks = InputKeys(ws, False)
    For r = Setup_LastRow(ws, COL_CORR) To 2 Step -1
        If Not KeyExists(ks, CStr(ws.Cells(r, COL_CORR).Value2)) Or Not KeyExists(ks, CStr(ws.Cells(r, COL_CORR + 1).Value2)) Then
            ws.Range(ws.Cells(r, COL_CORR), ws.Cells(r, COL_CORR + 2)).Delete Shift:=xlUp
        End If
    Next r
End Sub

' Table for the window: Input A label, Input B label, rank correlation, sheet row (1-based rows).  Empty when none.
Public Function Corr_List(ByVal wb As Workbook) As Variant
    Dim ws As Worksheet, r As Long, last As Long, n As Long, k As Long, t() As Variant
    Set ws = Setup_Sheet(wb, False)
    If ws Is Nothing Then Exit Function
    last = Setup_LastRow(ws, COL_CORR)
    n = last - 1
    If n < 1 Then Exit Function
    ReDim t(1 To n, 1 To 4)
    For r = 2 To last
        k = k + 1
        t(k, 1) = LabelOfKey(ws, CStr(ws.Cells(r, COL_CORR).Value2))
        t(k, 2) = LabelOfKey(ws, CStr(ws.Cells(r, COL_CORR + 1).Value2))
        t(k, 3) = ws.Cells(r, COL_CORR + 2).Value2
        t(k, 4) = r
    Next r
    Corr_List = t
End Function

' The friendly label for an input key, or the key itself if the input is gone.
Public Function LabelOfKey(ByVal ws As Worksheet, ByVal key As String) As String
    Dim r As Long, last As Long
    last = Setup_LastRow(ws, 1)
    For r = 2 To last
        If Corr_Key(CStr(ws.Cells(r, 1).Value2), CStr(ws.Cells(r, 2).Value2)) = key Then
            LabelOfKey = CStr(ws.Cells(r, 3).Value2 & "")
            Exit Function
        End If
    Next r
    LabelOfKey = key
End Function

' ---------------------------------------------------------------------------
' For the run.  keys(1..nIn) = the keys of the enabled inputs in run order.
' Fills grp(1..nIn) = 0 for an independent input, else its slot 1..ng in the
' correlated group, plus L = Cholesky factor (ng x ng).  Returns False + msg
' when the pairs cannot all be true together.
' ---------------------------------------------------------------------------
Public Function Corr_Prepare(ByVal wb As Workbook, ByRef keys() As String, ByVal nIn As Long, _
                             ByRef grp() As Long, ByRef ng As Long, ByRef L() As Double, ByRef msg As String) As Boolean
    Dim ws As Worksheet, r As Long, last As Long, i As Long, j As Long, ia As Long, ib As Long
    Dim C() As Double, slot() As Long, rs As Double, pairs As Long
    Corr_Prepare = True
    ng = 0
    ReDim grp(1 To nIn)
    Set ws = Setup_Sheet(wb, False)
    If ws Is Nothing Then Exit Function
    last = Setup_LastRow(ws, COL_CORR)
    If last < 2 Then Exit Function
    ' which inputs take part (both ends enabled)
    For r = 2 To last
        ia = IndexOf(keys, nIn, CStr(ws.Cells(r, COL_CORR).Value2))
        ib = IndexOf(keys, nIn, CStr(ws.Cells(r, COL_CORR + 1).Value2))
        If ia > 0 And ib > 0 Then
            pairs = pairs + 1
            If grp(ia) = 0 Then ng = ng + 1: grp(ia) = ng
            If grp(ib) = 0 Then ng = ng + 1: grp(ib) = ng
        End If
    Next r
    If pairs = 0 Then ng = 0: Exit Function
    ReDim C(1 To ng, 1 To ng)
    For i = 1 To ng: C(i, i) = 1: Next i
    For r = 2 To last
        ia = IndexOf(keys, nIn, CStr(ws.Cells(r, COL_CORR).Value2))
        ib = IndexOf(keys, nIn, CStr(ws.Cells(r, COL_CORR + 1).Value2))
        If ia > 0 And ib > 0 Then
            rs = 2 * Sin(PI * Val(ws.Cells(r, COL_CORR + 2).Value2 & "") / 6)
            C(grp(ia), grp(ib)) = rs: C(grp(ib), grp(ia)) = rs
        End If
    Next r
    If Not Corr_Cholesky(C, ng, L) Then
        msg = "The correlations you entered can't all be true at the same time (for example A-B 0.9 and B-C 0.9 but A-C -0.9). Lower some of them in Correlations."
        Corr_Prepare = False
    End If
End Function

' Position of a key in the run's input list, 0 if it is not there (that pair is then skipped).
Private Function IndexOf(ByRef keys() As String, ByVal n As Long, ByVal k As String) As Long
    Dim i As Long
    For i = 1 To n
        If keys(i) = k Then IndexOf = i: Exit Function
    Next i
End Function

' Lower-triangular L with L * L' = C.  False when C is not positive definite.
Public Function Corr_Cholesky(ByRef C() As Double, ByVal n As Long, ByRef L() As Double) As Boolean
    Dim i As Long, j As Long, k As Long, s As Double
    ReDim L(1 To n, 1 To n)
    For i = 1 To n
        For j = 1 To i
            s = C(i, j)
            For k = 1 To j - 1: s = s - L(i, k) * L(j, k): Next k
            If i = j Then
                If s <= 0.000000000001 Then Exit Function
                L(i, i) = Sqr(s)
            Else
                L(i, j) = s / L(j, j)
            End If
        Next j
    Next i
    Corr_Cholesky = True
End Function
