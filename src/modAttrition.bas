Attribute VB_Name = "modAttrition"
Option Explicit

'==============================================================================
' Module: modAttrition
' Purpose:
'   Attrition Helper.  Turns a headcount and an annual attrition % into
'   Binomial inputs on the selected cells:
'     1 cell    leavers for the year          Binomial(headcount, annual %)
'     12 cells  leavers in each month         Binomial(headcount, monthly %)
'               monthly % = 1 - (1 - annual %) ^ (1 / 12)
'   Each leaver count is a whole number.  The headcount is held at its starting
'   value every month (a small overstatement; model the shrinking headcount in
'   your own sheet if it matters).
'==============================================================================

Public Function Attr_MonthlyRate(ByVal annual As Double) As Double
    Attr_MonthlyRate = 1 - (1 - annual) ^ (1 / 12)
End Function

' Plain-English preview line for the window
Public Function Attr_Describe(ByVal cells As Long, ByVal headcount As Double, ByVal annual As Double) As String
    Dim p As Double, m As Double, sd As Double
    If cells = 1 Then
        p = annual: m = headcount * p: sd = Sqr(headcount * p * (1 - p))
        Attr_Describe = "1 cell = leavers for the year." & vbCrLf & "Binomial(" & Format$(headcount, "#,##0") & ", " & Format$(p, "0.0%") & _
                        "): about " & Format$(m, "#,##0.0") & " leavers, give or take " & Format$(sd, "0.0") & "."
    ElseIf cells = 12 Then
        p = Attr_MonthlyRate(annual): m = headcount * p: sd = Sqr(headcount * p * (1 - p))
        Attr_Describe = "12 cells = leavers in each month." & vbCrLf & "Each month Binomial(" & Format$(headcount, "#,##0") & ", " & Format$(p, "0.00%") & _
                        "): about " & Format$(m, "#,##0.0") & " leavers, give or take " & Format$(sd, "0.0") & "."
    Else
        Attr_Describe = "Select 1 cell (leavers for the year) or 12 cells in a row or column (leavers for each month)."
    End If
End Function

' Set up the selected cells.  annual is a fraction (0.12 = 12%).  Returns "" when fine, otherwise why not.
Public Function Attr_Apply(ByVal sel As Range, ByVal headcount As Double, ByVal annual As Double) As String
    Dim c As Range, p As Double, msg As String, i As Long, lbl As String, n As Long
    n = sel.Cells.Count
    If n <> 1 And n <> 12 Then Attr_Apply = "Select 1 cell (leavers for the year) or 12 cells (leavers for each month).": Exit Function
    If sel.Areas.Count > 1 Then Attr_Apply = "Select one block of cells.": Exit Function
    If headcount < 1 Or Abs(headcount - Int(headcount)) > 0.0000001 Then Attr_Apply = "Headcount needs a whole number of 1 or more.": Exit Function
    If annual <= 0 Or annual >= 1 Then Attr_Apply = "Annual attrition needs a rate between 0% and 100%.": Exit Function
    For Each c In sel.Cells
        If c.HasFormula Then Attr_Apply = c.Address(False, False) & " is a formula. Pick typed-in (or empty) cells.": Exit Function
    Next c
    If n = 1 Then p = annual Else p = Attr_MonthlyRate(annual)
    i = 0
    For Each c In sel.Cells
        i = i + 1
        If IsEmpty(c.Value2) Then c.Value2 = Round(headcount * p, 0)      ' a starting value so the model has something to show
        If n = 1 Then lbl = "" Else lbl = "Leavers, month " & i
        msg = Setup_AddInput(c, "Binomial", headcount, p, 0, "", lbl, Empty, Empty, True)
        If Len(msg) > 0 Then Attr_Apply = msg: Exit Function
    Next c
End Function
