Attribute VB_Name = "modSetup"
Option Explicit

'==============================================================================
' Module: modSetup
' Purpose:
'   The simulation setup (which cells are random inputs, which are outputs)
'   lives INSIDE the user's workbook on a very-hidden sheet "_ILLSim", so it
'   travels with the model.  No named ranges.
'
'   Inputs  - columns A:N, header row 1, data from row 2
'     A Sheet  B Cell  C Label  D Distribution  E P1  F P2  G P3  H Extra
'     I Min clip  J Max clip  K Whole numbers (1/0)  L Corr group  M Enabled (1/0)
'     N Original value (saved at the start of every run, so Restore Inputs works after a crash)
'   Outputs - columns P:S
'     P Sheet  Q Cell  R Label  S Enabled (1/0)
'   Correlations - columns U:W (see modCorr)
'     U Input A (Sheet!Cell)  V Input B  W rank correlation
'==============================================================================

Public Const SETUP_SHEET_NAME As String = "_ILLSim"
Public Const COL_OUT As Long = 16               ' column P

' The hidden setup sheet of a workbook; creates it (very hidden) when createIt is True.  Reactivates the sheet
' the user was on.
Public Function Setup_Sheet(ByVal wb As Workbook, ByVal createIt As Boolean) As Worksheet
    Dim ws As Worksheet, wasProt As Boolean
    For Each ws In wb.Worksheets
        If ws.Name = SETUP_SHEET_NAME Then Set Setup_Sheet = ws: Exit Function
    Next ws
    If Not createIt Then Exit Function
    Dim prevActive As Object
    Set prevActive = wb.ActiveSheet
    Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    ws.Name = SETUP_SHEET_NAME
    ws.Range("A1:N1").Value2 = Array("Sheet", "Cell", "Label", "Distribution", "P1", "P2", "P3", "Extra", _
                                     "Min clip", "Max clip", "Whole numbers", "Corr group", "Enabled", "Original")
    ws.Cells(1, COL_OUT).Resize(1, 4).Value2 = Array("Sheet", "Cell", "Label", "Enabled")
    ws.Cells(1, 21).Resize(1, 3).Value2 = Array("Corr input A", "Corr input B", "Rank correlation")
    ws.Visible = xlSheetVeryHidden
    On Error Resume Next
    prevActive.Activate
    On Error GoTo 0
    Set Setup_Sheet = ws
End Function

' Last used row of a column on the setup sheet (1 = just the header).
Public Function Setup_LastRow(ByVal ws As Worksheet, ByVal col As Long) As Long
    Setup_LastRow = ws.Cells(ws.Rows.Count, col).End(xlUp).Row
    If Setup_LastRow < 1 Then Setup_LastRow = 1
End Function

' How many inputs are set up (enabled or not).
Public Function Setup_InputCount(ByVal wb As Workbook) As Long
    Dim ws As Worksheet
    Set ws = Setup_Sheet(wb, False)
    If ws Is Nothing Then Exit Function
    Setup_InputCount = Setup_LastRow(ws, 1) - 1
End Function

' How many outputs are set up (enabled or not).
Public Function Setup_OutputCount(ByVal wb As Workbook) As Long
    Dim ws As Worksheet
    Set ws = Setup_Sheet(wb, False)
    If ws Is Nothing Then Exit Function
    Setup_OutputCount = Setup_LastRow(ws, COL_OUT) - 1
End Function

' Row of this cell in a table (0 if not there)
Public Function Setup_FindRow(ByVal ws As Worksheet, ByVal col As Long, ByVal sh As String, ByVal addr As String) As Long
    Dim r As Long, last As Long
    last = Setup_LastRow(ws, col)
    For r = 2 To last
        If ws.Cells(r, col).Value2 = sh And ws.Cells(r, col + 1).Value2 = addr Then Setup_FindRow = r: Exit Function
    Next r
End Function

' A name for a cell: the text just to its left, otherwise 'Sheet!Cell'.
Public Function Setup_Label(ByVal c As Range) As String
    On Error Resume Next
    Dim t As Variant
    t = c.Offset(0, -1).Value2
    If Not IsError(t) Then
        If VarType(t) = vbString Then If Len(Trim$(t)) > 0 Then Setup_Label = Trim$(t): Exit Function
    End If
    Setup_Label = c.Worksheet.Name & "!" & c.Address(False, False)
End Function

' Add (or update) one random input.  Returns "" when fine, otherwise the reason it was refused.
Public Function Setup_AddInput(ByVal c As Range, ByVal dist As String, ByVal p1 As Double, ByVal p2 As Double, _
                               ByVal p3 As Double, Optional ByVal extra As String = "", Optional ByVal label As String = "", _
                               Optional ByVal minClip As Variant, Optional ByVal maxClip As Variant, _
                               Optional ByVal wholeNumbers As Boolean = False) As String
    Dim ws As Worksheet, wb As Workbook, r As Long, spec As DistSpec, msg As String
    If c.Cells.Count <> 1 Then Setup_AddInput = "Pick one cell at a time.": Exit Function
    Set wb = c.Worksheet.Parent
    If c.HasFormula Then Setup_AddInput = c.Address(False, False) & " is a formula. Inputs must be typed-in numbers.": Exit Function
    If Not IsNumeric(c.Value2) Or IsEmpty(c.Value2) Then Setup_AddInput = c.Address(False, False) & " is not a number.": Exit Function
    If Not Dist_Build(dist, p1, p2, p3, extra, spec, msg) Then Setup_AddInput = msg: Exit Function
    Set ws = Setup_Sheet(wb, True)
    r = Setup_FindRow(ws, 1, c.Worksheet.Name, c.Address(False, False))
    If r = 0 Then r = Setup_LastRow(ws, 1) + 1
    If Len(label) = 0 Then label = Setup_Label(c)
    ws.Cells(r, 1).Value2 = c.Worksheet.Name
    ws.Cells(r, 2).NumberFormat = "@"
    ws.Cells(r, 2).Value2 = c.Address(False, False)
    ws.Cells(r, 3).Value2 = label
    ws.Cells(r, 4).Value2 = Dist_Name(spec.Kind)
    ws.Cells(r, 5).Value2 = p1
    ws.Cells(r, 6).Value2 = p2
    ws.Cells(r, 7).Value2 = p3
    ws.Cells(r, 8).NumberFormat = "@"
    ws.Cells(r, 8).Value2 = extra
    If IsMissing(minClip) Then
        ws.Cells(r, 9).ClearContents
    ElseIf IsEmpty(minClip) Then
        ws.Cells(r, 9).ClearContents
    Else
        ws.Cells(r, 9).Value2 = minClip
    End If
    If IsMissing(maxClip) Then
        ws.Cells(r, 10).ClearContents
    ElseIf IsEmpty(maxClip) Then
        ws.Cells(r, 10).ClearContents
    Else
        ws.Cells(r, 10).Value2 = maxClip
    End If
    ws.Cells(r, 11).Value2 = IIf(wholeNumbers, 1, 0)
    ws.Cells(r, 13).Value2 = 1
    ws.Cells(r, 14).Value2 = c.Value2
    If Set_ShowMarkers() Then Setup_MarkCell c, False
End Function

' Track one result cell.  Refuses non-numeric constants; formulas are the normal case.  Adding the same cell
' again updates it.
Public Function Setup_AddOutput(ByVal c As Range, Optional ByVal label As String = "") As String
    Dim ws As Worksheet, wb As Workbook, r As Long
    If c.Cells.Count <> 1 Then Setup_AddOutput = "Pick one cell at a time.": Exit Function
    Set wb = c.Worksheet.Parent
    Set ws = Setup_Sheet(wb, True)
    r = Setup_FindRow(ws, COL_OUT, c.Worksheet.Name, c.Address(False, False))
    If r = 0 Then r = Setup_LastRow(ws, COL_OUT) + 1
    If Len(label) = 0 Then label = Setup_Label(c)
    ws.Cells(r, COL_OUT).Value2 = c.Worksheet.Name
    ws.Cells(r, COL_OUT + 1).NumberFormat = "@"
    ws.Cells(r, COL_OUT + 1).Value2 = c.Address(False, False)
    ws.Cells(r, COL_OUT + 2).Value2 = label
    ws.Cells(r, COL_OUT + 3).Value2 = 1
    If Set_ShowMarkers() Then Setup_MarkCell c, True
End Function

' Remove all ILLSim setup from a workbook: markers first (they live in the user's sheets), then the hidden
' sheet.  The user's own numbers are untouched.
Public Sub Setup_ClearAll(ByVal wb As Workbook)
    Dim ws As Worksheet
    Set ws = Setup_Sheet(wb, False)
    If ws Is Nothing Then Exit Sub
    Setup_RemoveMarkers wb
    Application.DisplayAlerts = False
    ws.Visible = xlSheetVisible
    ws.Delete
    Application.DisplayAlerts = True
End Sub

' Put every input back to the value it had before the last run (crash recovery)
Public Function Setup_RestoreInputs(ByVal wb As Workbook) As Long
    Dim ws As Worksheet, r As Long, last As Long, n As Long
    Set ws = Setup_Sheet(wb, False)
    If ws Is Nothing Then Exit Function
    last = Setup_LastRow(ws, 1)
    On Error Resume Next
    For r = 2 To last
        If Not IsEmpty(ws.Cells(r, 14).Value2) Then
            wb.Worksheets(CStr(ws.Cells(r, 1).Value2)).Range(CStr(ws.Cells(r, 2).Value2)).Value2 = ws.Cells(r, 14).Value2
            n = n + 1
        End If
    Next r
    Setup_RestoreInputs = n
End Function
