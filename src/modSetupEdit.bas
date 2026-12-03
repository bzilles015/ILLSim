Attribute VB_Name = "modSetupEdit"
Option Explicit

'==============================================================================
' Module: modSetupEdit
' Purpose:
'   Reading and editing the saved setup (used by the Add Input window and the
'   Manager), plus the cell markers.
'
'   Markers: purple (input) / green (output) fill, done as conditional formats so
'   the user's own formatting is never touched.  A rule is ours if its formula
'   contains "ILLSimIn" / "ILLSimOut".  Marker code never fails the caller
'   (protected sheets and so on are skipped quietly).
'==============================================================================

Private Const MARK_IN As String = "=LEN(""ILLSimIn"")=8"
Private Const MARK_OUT As String = "=LEN(""ILLSimOut"")=9"

' Remove ILLSim's purple / green rule from one cell, leaving the user's own formats alone.
Public Sub Setup_UnmarkCell(ByVal c As Range)
    Dim i As Long, fc As Object, f As String
    On Error Resume Next
    For i = c.FormatConditions.Count To 1 Step -1
        Set fc = c.FormatConditions(i)
        f = fc.Formula1
        If InStr(f, "ILLSimIn") > 0 Or InStr(f, "ILLSimOut") > 0 Then fc.Delete
    Next i
End Sub

' Give a cell its purple (input) or green (output) rule.  It is a conditional format with a signature formula,
' set to first priority.
Public Sub Setup_MarkCell(ByVal c As Range, ByVal isOut As Boolean)
    Dim fc As Object
    On Error Resume Next
    Setup_UnmarkCell c
    Set fc = c.FormatConditions.Add(Type:=xlExpression, Formula1:=IIf(isOut, MARK_OUT, MARK_IN))
    If fc Is Nothing Then Exit Sub
    fc.Interior.Color = IIf(isOut, RGB(214, 240, 220), RGB(228, 214, 246))
    fc.StopIfTrue = False
    fc.SetFirstPriority
End Sub

' The worksheet cell for a sheet name + address, or Nothing if the sheet is gone.
Private Function CellOf(ByVal wb As Workbook, ByVal sh As Variant, ByVal addr As Variant) As Range
    On Error Resume Next
    Set CellOf = wb.Worksheets(CStr(sh)).Range(CStr(addr))
End Function

' Mark every enabled input / output, unmark the disabled ones
Public Sub Setup_ApplyMarkers(ByVal wb As Workbook)
    Dim ws As Worksheet, r As Long, c As Range
    Set ws = Setup_Sheet(wb, False)
    If ws Is Nothing Then Exit Sub
    For r = 2 To Setup_LastRow(ws, 1)
        Set c = CellOf(wb, ws.Cells(r, 1).Value2, ws.Cells(r, 2).Value2)
        If Not c Is Nothing Then
            If CLng(Val(ws.Cells(r, 13).Value2 & "")) = 1 Then Setup_MarkCell c, False Else Setup_UnmarkCell c
        End If
    Next r
    For r = 2 To Setup_LastRow(ws, COL_OUT)
        Set c = CellOf(wb, ws.Cells(r, COL_OUT).Value2, ws.Cells(r, COL_OUT + 1).Value2)
        If Not c Is Nothing Then
            If CLng(Val(ws.Cells(r, COL_OUT + 3).Value2 & "")) = 1 Then Setup_MarkCell c, True Else Setup_UnmarkCell c
        End If
    Next r
End Sub

' Strip every ILLSim marker from the workbook (used when Markers is switched off).
Public Sub Setup_RemoveMarkers(ByVal wb As Workbook)
    Dim ws As Worksheet, r As Long, c As Range
    Set ws = Setup_Sheet(wb, False)
    If ws Is Nothing Then Exit Sub
    For r = 2 To Setup_LastRow(ws, 1)
        Set c = CellOf(wb, ws.Cells(r, 1).Value2, ws.Cells(r, 2).Value2)
        If Not c Is Nothing Then Setup_UnmarkCell c
    Next r
    For r = 2 To Setup_LastRow(ws, COL_OUT)
        Set c = CellOf(wb, ws.Cells(r, COL_OUT).Value2, ws.Cells(r, COL_OUT + 1).Value2)
        If Not c Is Nothing Then Setup_UnmarkCell c
    Next r
End Sub

' The saved setup for one cell, if it is already an input
Public Function Setup_GetInput(ByVal c As Range, ByRef dist As String, ByRef p1 As Double, ByRef p2 As Double, ByRef p3 As Double, _
                               ByRef extra As String, ByRef label As String, ByRef hasMin As Boolean, ByRef minV As Double, _
                               ByRef hasMax As Boolean, ByRef maxV As Double, ByRef whole As Boolean) As Boolean
    Dim ws As Worksheet, r As Long
    Set ws = Setup_Sheet(c.Worksheet.Parent, False)
    If ws Is Nothing Then Exit Function
    r = Setup_FindRow(ws, 1, c.Worksheet.Name, c.Address(False, False))
    If r = 0 Then Exit Function
    dist = CStr(ws.Cells(r, 4).Value2)
    p1 = Val(ws.Cells(r, 5).Value2 & ""): p2 = Val(ws.Cells(r, 6).Value2 & ""): p3 = Val(ws.Cells(r, 7).Value2 & "")
    extra = CStr(ws.Cells(r, 8).Value2 & "")
    label = CStr(ws.Cells(r, 3).Value2 & "")
    hasMin = Not IsEmpty(ws.Cells(r, 9).Value2)
    If hasMin Then minV = Val(ws.Cells(r, 9).Value2 & "")
    hasMax = Not IsEmpty(ws.Cells(r, 10).Value2)
    If hasMax Then maxV = Val(ws.Cells(r, 10).Value2 & "")
    whole = (CLng(Val(ws.Cells(r, 11).Value2 & "")) = 1)
    Setup_GetInput = True
End Function

' Everything in the setup as a table: Type, Name, Cell, Distribution, Parameters, On, row, isOutput (1/0).
' Returns Empty when nothing is set up.
Public Function Setup_List(ByVal wb As Workbook) As Variant
    Dim ws As Worksheet, lastIn As Long, lastOut As Long, n As Long, k As Long, r As Long
    Dim t() As Variant, spec As DistSpec, msg As String
    Set ws = Setup_Sheet(wb, False)
    If ws Is Nothing Then Exit Function
    lastIn = Setup_LastRow(ws, 1): lastOut = Setup_LastRow(ws, COL_OUT)
    n = (lastIn - 1) + (lastOut - 1)
    If n <= 0 Then Exit Function
    ReDim t(1 To n, 1 To 8)
    For r = 2 To lastIn
        k = k + 1
        t(k, 1) = "Input"
        t(k, 2) = CStr(ws.Cells(r, 3).Value2 & "")
        t(k, 3) = CStr(ws.Cells(r, 1).Value2) & "!" & CStr(ws.Cells(r, 2).Value2)
        t(k, 4) = CStr(ws.Cells(r, 4).Value2)
        If Dist_Build(CStr(ws.Cells(r, 4).Value2), Val(ws.Cells(r, 5).Value2 & ""), Val(ws.Cells(r, 6).Value2 & ""), _
                      Val(ws.Cells(r, 7).Value2 & ""), CStr(ws.Cells(r, 8).Value2 & ""), spec, msg) Then
            t(k, 5) = Dist_ParamText(spec)
        Else
            t(k, 5) = "(invalid: " & msg & ")"
        End If
        t(k, 6) = IIf(CLng(Val(ws.Cells(r, 13).Value2 & "")) = 1, "Yes", "No")
        t(k, 7) = r: t(k, 8) = 0
    Next r
    For r = 2 To lastOut
        k = k + 1
        t(k, 1) = "Output"
        t(k, 2) = CStr(ws.Cells(r, COL_OUT + 2).Value2 & "")
        t(k, 3) = CStr(ws.Cells(r, COL_OUT).Value2) & "!" & CStr(ws.Cells(r, COL_OUT + 1).Value2)
        t(k, 4) = "": t(k, 5) = ""
        t(k, 6) = IIf(CLng(Val(ws.Cells(r, COL_OUT + 3).Value2 & "")) = 1, "Yes", "No")
        t(k, 7) = r: t(k, 8) = 1
    Next r
    Setup_List = t
End Function

' Which setup-sheet columns hold the inputs table (A:N) or the outputs table (P:S).
Private Sub TableCols(ByVal isOut As Boolean, ByRef c1 As Long, ByRef c2 As Long, ByRef cEn As Long, ByRef cLabel As Long)
    If isOut Then
        c1 = COL_OUT: c2 = COL_OUT + 3: cEn = COL_OUT + 3: cLabel = COL_OUT + 2
    Else
        c1 = 1: c2 = 14: cEn = 13: cLabel = 3
    End If
End Sub

' Delete one input or output.  Removing an input also drops its correlation pairs.
Public Sub Setup_RemoveRow(ByVal wb As Workbook, ByVal isOut As Boolean, ByVal row As Long)
    Dim ws As Worksheet, c1 As Long, c2 As Long, cEn As Long, cLabel As Long, c As Range
    Set ws = Setup_Sheet(wb, False)
    If ws Is Nothing Then Exit Sub
    TableCols isOut, c1, c2, cEn, cLabel
    If row < 2 Or row > Setup_LastRow(ws, c1) Then Exit Sub
    Set c = CellOf(wb, ws.Cells(row, c1).Value2, ws.Cells(row, c1 + 1).Value2)
    If Not c Is Nothing Then Setup_UnmarkCell c
    ws.Range(ws.Cells(row, c1), ws.Cells(row, c2)).Delete Shift:=xlUp
    If Not isOut Then Corr_Purge wb
End Sub

' Turn an input or output on or off without deleting it; the marker follows.
Public Sub Setup_SetEnabled(ByVal wb As Workbook, ByVal isOut As Boolean, ByVal row As Long, ByVal enabled As Boolean)
    Dim ws As Worksheet, c1 As Long, c2 As Long, cEn As Long, cLabel As Long, c As Range
    Set ws = Setup_Sheet(wb, False)
    If ws Is Nothing Then Exit Sub
    TableCols isOut, c1, c2, cEn, cLabel
    If row < 2 Or row > Setup_LastRow(ws, c1) Then Exit Sub
    ws.Cells(row, cEn).Value2 = IIf(enabled, 1, 0)
    Set c = CellOf(wb, ws.Cells(row, c1).Value2, ws.Cells(row, c1 + 1).Value2)
    If Not c Is Nothing Then
        If enabled And Set_ShowMarkers() Then Setup_MarkCell c, isOut Else Setup_UnmarkCell c
    End If
End Sub

' Rename an input or output.
Public Sub Setup_SetLabel(ByVal wb As Workbook, ByVal isOut As Boolean, ByVal row As Long, ByVal label As String)
    Dim ws As Worksheet, c1 As Long, c2 As Long, cEn As Long, cLabel As Long
    Set ws = Setup_Sheet(wb, False)
    If ws Is Nothing Then Exit Sub
    TableCols isOut, c1, c2, cEn, cLabel
    If row < 2 Or row > Setup_LastRow(ws, c1) Then Exit Sub
    ws.Cells(row, cLabel).Value2 = label
End Sub
