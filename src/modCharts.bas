Attribute VB_Name = "modCharts"
Option Explicit

'==============================================================================
' Module: modCharts
' Purpose:
'   Native Excel charts in the results workbook, one histogram and one S-curve
'   per output.  The numbers behind them sit on the "Chart Data" sheet so the
'   charts stay editable.  Style follows storytelling-with-data: one color,
'   no gridlines, no legend, direct labels, a title that says the takeaway.
'
'   Histogram: columns = bins; vertical lines = P10 / P50 / P90 and the target.
'   The lines are XY series sharing the column chart's axes (x = bin position,
'   where 1 is the center of the first bin).
'   S-curve: chance of landing at or below each value, with the target line.
'
'   The target is typed on the Summary sheet (column P); the lines and the
'   chances next to it are formulas, so changing it updates everything.
'==============================================================================

Public Const CD_BINS As Long = 40
Public Const CD_BLOCK As Long = 12          ' columns per output on Chart Data
Public Const CD_SCURVE_N As Long = 101

Private wsCD As Worksheet
Private wsCh As Worksheet

' Create the two chart sheets (Charts and Chart Data) in the results workbook before the first output is
' drawn.
Public Sub Charts_Begin(ByVal rb As Workbook, ByVal after1 As Worksheet, ByVal after2 As Worksheet)
    Set wsCh = rb.Worksheets.Add(After:=after1): wsCh.Name = Res_Name("Charts")
    Set wsCD = rb.Worksheets.Add(After:=after2): wsCD.Name = Res_Name("Chart Data")
    wsCD.Range("A1").Value2 = "ILLSim - Chart Data (the numbers behind the Charts sheet)"
    wsCD.Range("A1").Font.Bold = True: wsCD.Range("A1").Font.Size = 14: wsCD.Range("A1").Font.Color = RGB(0, 112, 192)
End Sub

' The Charts sheet, so other modules can place sheets next to it.
Public Function Charts_Sheet() As Worksheet
    Set Charts_Sheet = wsCh
End Function

' Bin counts of a sorted array: lo = min, width = (max-min)/nb; the max goes in the last bin.
Public Sub Charts_Bins(ByRef a() As Double, ByVal cnt As Long, ByVal nb As Long, ByRef lo As Double, ByRef w As Double, ByRef counts() As Long)
    Dim k As Long, b As Long, hi As Double
    lo = a(1): hi = a(cnt)
    If hi > lo Then w = (hi - lo) / nb Else w = 1
    ReDim counts(0 To nb - 1)
    For k = 1 To cnt
        b = Int((a(k) - lo) / w)
        If b > nb - 1 Then b = nb - 1
        If b < 0 Then b = 0
        counts(b) = counts(b) + 1
    Next k
End Sub

' Absolute address of a Chart Data cell, for use inside formulas.
Private Function CdAddr(ByVal r As Long, ByVal c As Long) As String
    CdAddr = wsCD.Cells(r, c).Address(True, True)
End Function

' Build the data block and both charts for output j (a = sorted draws, 1..cnt).
' summaryRow = row of this output on Summary.
Public Sub Charts_Add(ByVal j As Long, ByVal label As String, ByRef a() As Double, ByVal cnt As Long, ByVal summaryRow As Long)
    Dim c0 As Long, nb As Long, lo As Double, w As Double, counts() As Long
    Dim i As Long, mx As Long, ymax As Double
    Dim p10 As Double, p50 As Double, p90 As Double
    Dim d() As Variant, s() As Variant
    Dim tgtRef As String

    If cnt < 2 Then Exit Sub
    c0 = 1 + (j - 1) * CD_BLOCK
    nb = CD_BINS
    If cnt < 400 Then nb = 20
    Charts_Bins a, cnt, nb, lo, w, counts
    p10 = Pctl(a, cnt, 0.1): p50 = Pctl(a, cnt, 0.5): p90 = Pctl(a, cnt, 0.9)
    For i = 0 To nb - 1
        If counts(i) > mx Then mx = counts(i)
    Next i
    ymax = mx * 1.1

    ' ---- block header -----------------------------------------------------------
    wsCD.Cells(3, c0).Value2 = label
    wsCD.Cells(3, c0).Font.Bold = True
    wsCD.Cells(4, c0).Resize(1, 3).Value2 = Array("Bin start", "Bin middle", "Count")
    wsCD.Cells(4, c0 + 4).Resize(1, 2).Value2 = Array("Value", "Chance at or below")
    wsCD.Cells(4, c0 + 7).Resize(1, 3).Value2 = Array("Line", "x (bin position)", "y")
    wsCD.Range(wsCD.Cells(4, c0), wsCD.Cells(4, c0 + 9)).Font.Bold = True

    ' ---- histogram table --------------------------------------------------------
    ReDim d(1 To nb, 1 To 3)
    For i = 0 To nb - 1
        d(i + 1, 1) = lo + i * w
        d(i + 1, 2) = lo + (i + 0.5) * w
        d(i + 1, 3) = counts(i)
    Next i
    wsCD.Cells(5, c0).Resize(nb, 3).Value2 = d
    wsCD.Cells(5, c0).Resize(nb, 2).NumberFormat = "#,##0.0"

    ' ---- S-curve table (101 points = every percentile) ------------------------------
    ReDim s(1 To CD_SCURVE_N, 1 To 2)
    For i = 0 To CD_SCURVE_N - 1
        s(i + 1, 1) = Pctl(a, cnt, i / (CD_SCURVE_N - 1))
        s(i + 1, 2) = i / (CD_SCURVE_N - 1)
    Next i
    wsCD.Cells(5, c0 + 4).Resize(CD_SCURVE_N, 2).Value2 = s
    wsCD.Cells(5, c0 + 4).Resize(CD_SCURVE_N, 1).NumberFormat = "#,##0.0"
    wsCD.Cells(5, c0 + 5).Resize(CD_SCURVE_N, 1).NumberFormat = "0%"

    ' ---- vertical lines (rows 5-6 P10, 8-9 P50, 11-12 P90, 14-15 target) ---------------
    Dim names As Variant, vals As Variant, r As Long
    names = Array("P10", "P50", "P90")
    vals = Array(p10, p50, p90)
    For i = 0 To 2
        r = 5 + i * 3
        wsCD.Cells(r, c0 + 7).Value2 = names(i)
        wsCD.Cells(r, c0 + 8).Value2 = (vals(i) - lo) / w + 0.5
        wsCD.Cells(r, c0 + 9).Value2 = 0
        wsCD.Cells(r + 1, c0 + 7).Value2 = names(i)
        wsCD.Cells(r + 1, c0 + 8).Value2 = (vals(i) - lo) / w + 0.5
        wsCD.Cells(r + 1, c0 + 9).Value2 = ymax
    Next i
    tgtRef = "'" & Res_Name("Summary") & "'!$P$" & summaryRow
    wsCD.Cells(14, c0 + 7).Value2 = "Target"
    wsCD.Cells(15, c0 + 7).Value2 = "Target"
    wsCD.Cells(14, c0 + 8).Formula = "=IF(ISNUMBER(" & tgtRef & "),(" & tgtRef & "-" & CdAddr(5, c0) & ")/" & CStr(w) & "+0.5,NA())"
    wsCD.Cells(15, c0 + 8).Formula = "=" & CdAddr(14, c0 + 8)
    wsCD.Cells(14, c0 + 9).Value2 = 0
    wsCD.Cells(15, c0 + 9).Value2 = ymax * 0.86          ' a little shorter than P10/P50/P90 so its label never sits on theirs
    ' target line for the S-curve (x = the value itself)
    wsCD.Cells(17, c0 + 7).Resize(1, 3).Value2 = Array("Target (S-curve)", "x (value)", "y")
    wsCD.Cells(17, c0 + 7).Resize(1, 3).Font.Bold = True
    wsCD.Cells(18, c0 + 8).Formula = "=IF(ISNUMBER(" & tgtRef & ")," & tgtRef & ",NA())"
    wsCD.Cells(19, c0 + 8).Formula = "=" & CdAddr(18, c0 + 8)
    wsCD.Cells(18, c0 + 9).Value2 = 0
    wsCD.Cells(19, c0 + 9).Value2 = 1
    wsCD.Cells(18, c0 + 7).Value2 = "Target": wsCD.Cells(19, c0 + 7).Value2 = "Target"
    wsCD.Columns(c0).Resize(, CD_BLOCK - 1).ColumnWidth = 14

    ' ---- charts -------------------------------------------------------------------------
    Dim topPx As Double
    topPx = 10 + (j - 1) * 310
    MakeHistogram j, label, c0, nb, lo, w, ymax, p10, p90, topPx
    MakeSCurve j, label, c0, a(1), a(cnt), topPx
End Sub

' The takeaway title: 'Total cost: 80% chance between 32,984 and 70,562'.
Private Function Title(ByVal label As String, ByVal p10 As Double, ByVal p90 As Double) As String
    Title = label & ": 80% chance between " & Preview_FmtNum(p10) & " and " & Preview_FmtNum(p90)
End Function

' Quiet axis: no gridlines, light gray line, small gray labels (less ink, per storytelling-with-data).
Private Sub StyleAxis(ByVal ax As Object)
    ax.HasMajorGridlines = False
    ax.HasMinorGridlines = False
    ax.Format.Line.ForeColor.RGB = RGB(190, 190, 190)
    ax.TickLabels.Font.Size = 9
    ax.TickLabels.Font.Color = RGB(90, 90, 90)
End Sub

' Style a vertical marker line (P10 / P50 / P90 / Target) and label its top end directly instead of using a
' legend.
Private Sub StyleLine(ByVal sr As Object, ByVal clr As Long, ByVal dashed As Boolean, ByVal wt As Single, ByVal tag As String)
    With sr
        .ChartType = xlXYScatterLinesNoMarkers
        .Format.Line.ForeColor.RGB = clr
        .Format.Line.Weight = wt
        If dashed Then .Format.Line.DashStyle = msoLineDash
        .MarkerStyle = xlMarkerStyleNone
        .Points(2).HasDataLabel = True
        .Points(2).DataLabel.Text = tag
        .Points(2).DataLabel.Position = IIf(tag = "P10" Or tag = "P50", xlLabelPositionLeft, xlLabelPositionRight)
        .Points(2).DataLabel.Font.Size = 9
        .Points(2).DataLabel.Font.Color = clr
        .Points(2).DataLabel.Font.Bold = True
    End With
End Sub

' Columns for the bins, plus four vertical lines.  The lines are scatter series that share the column chart's
' axes, where x = 1 is the middle of the first bin.
Private Sub MakeHistogram(ByVal j As Long, ByVal label As String, ByVal c0 As Long, ByVal nb As Long, ByVal lo As Double, ByVal w As Double, _
                          ByVal ymax As Double, ByVal p10 As Double, ByVal p90 As Double, ByVal topPx As Double)
    Dim shp As Shape, ch As Chart, sr As Series, i As Long
    Set shp = wsCh.Shapes.AddChart2(-1, xlColumnClustered, 10, topPx, 520, 296)
    shp.Name = "Hist_" & j
    Set ch = shp.Chart
    Do While ch.SeriesCollection.Count > 0: ch.SeriesCollection(1).Delete: Loop

    Set sr = ch.SeriesCollection.NewSeries
    sr.Name = "Count"
    sr.Values = wsCD.Range(wsCD.Cells(5, c0 + 2), wsCD.Cells(4 + nb, c0 + 2))
    sr.XValues = wsCD.Range(wsCD.Cells(5, c0 + 1), wsCD.Cells(4 + nb, c0 + 1))
    sr.Format.Fill.ForeColor.RGB = RGB(0, 112, 192)
    ch.ChartGroups(1).GapWidth = 8

    AddLineSeries ch, "P10", wsCD, 5, c0, RGB(120, 120, 120), True, 1.25
    AddLineSeries ch, "P50", wsCD, 8, c0, RGB(31, 56, 100), False, 2.25
    AddLineSeries ch, "P90", wsCD, 11, c0, RGB(120, 120, 120), True, 1.25
    AddLineSeries ch, "Target", wsCD, 14, c0, RGB(192, 0, 0), False, 2

    ch.HasLegend = False
    ch.HasTitle = True
    ch.ChartTitle.Text = Title(label, p10, p90)
    ch.ChartTitle.Font.Size = 12: ch.ChartTitle.Font.Bold = True: ch.ChartTitle.Font.Color = RGB(31, 56, 100)
    StyleAxis ch.Axes(xlCategory)
    StyleAxis ch.Axes(xlValue)
    ch.Axes(xlValue).MinimumScale = 0
    ch.Axes(xlValue).MaximumScale = ymax
    ch.Axes(xlValue).TickLabels.NumberFormat = "#,##0"
    ch.Axes(xlValue).HasTitle = True
    ch.Axes(xlValue).AxisTitle.Text = "Iterations"
    ch.Axes(xlValue).AxisTitle.Font.Size = 9
    ch.Axes(xlCategory).TickLabels.NumberFormat = "#,##0"
    ch.Axes(xlCategory).TickLabelSpacing = IIf(nb > 20, 8, 4)
    ch.Axes(xlCategory).TickMarkSpacing = IIf(nb > 20, 8, 4)
    ch.ChartArea.Format.Line.Visible = msoFalse
End Sub

' Add one two-point vertical line (x from a Chart Data row, y from 0 up to the top of the chart).
Private Sub AddLineSeries(ByVal ch As Chart, ByVal nm As String, ByVal ws As Worksheet, ByVal r As Long, ByVal c0 As Long, _
                          ByVal clr As Long, ByVal dashed As Boolean, ByVal wt As Single)
    Dim sr As Series
    Set sr = ch.SeriesCollection.NewSeries
    sr.Name = nm
    sr.ChartType = xlXYScatterLinesNoMarkers
    sr.XValues = ws.Range(ws.Cells(r, c0 + 8), ws.Cells(r + 1, c0 + 8))
    sr.Values = ws.Range(ws.Cells(r, c0 + 9), ws.Cells(r + 1, c0 + 9))
    StyleLine sr, clr, dashed, wt, nm
End Sub

' Line chart of 'chance of landing at or below this value' with the target as a vertical line.
Private Sub MakeSCurve(ByVal j As Long, ByVal label As String, ByVal c0 As Long, ByVal mn As Double, ByVal mx As Double, ByVal topPx As Double)
    Dim shp As Shape, ch As Chart, sr As Series
    Set shp = wsCh.Shapes.AddChart2(-1, xlXYScatterLinesNoMarkers, 540, topPx, 440, 296)
    shp.Name = "SCurve_" & j
    Set ch = shp.Chart
    Do While ch.SeriesCollection.Count > 0: ch.SeriesCollection(1).Delete: Loop

    Set sr = ch.SeriesCollection.NewSeries
    sr.Name = "Chance at or below"
    sr.XValues = wsCD.Range(wsCD.Cells(5, c0 + 4), wsCD.Cells(4 + CD_SCURVE_N, c0 + 4))
    sr.Values = wsCD.Range(wsCD.Cells(5, c0 + 5), wsCD.Cells(4 + CD_SCURVE_N, c0 + 5))
    sr.ChartType = xlXYScatterLinesNoMarkers
    sr.Format.Line.ForeColor.RGB = RGB(0, 112, 192)
    sr.Format.Line.Weight = 2.5
    sr.MarkerStyle = xlMarkerStyleNone

    Set sr = ch.SeriesCollection.NewSeries
    sr.Name = "Target"
    sr.ChartType = xlXYScatterLinesNoMarkers
    sr.XValues = wsCD.Range(wsCD.Cells(18, c0 + 8), wsCD.Cells(19, c0 + 8))
    sr.Values = wsCD.Range(wsCD.Cells(18, c0 + 9), wsCD.Cells(19, c0 + 9))
    StyleLine sr, RGB(192, 0, 0), False, 2, "Target"

    ch.HasLegend = False
    ch.HasTitle = True
    ch.ChartTitle.Text = "Chance of landing at or below a value"
    ch.ChartTitle.Font.Size = 12: ch.ChartTitle.Font.Bold = True: ch.ChartTitle.Font.Color = RGB(31, 56, 100)
    StyleAxis ch.Axes(xlCategory)
    StyleAxis ch.Axes(xlValue)
    ch.Axes(xlValue).MinimumScale = 0
    ch.Axes(xlValue).MaximumScale = 1
    ch.Axes(xlValue).MajorUnit = 0.25
    ch.Axes(xlValue).TickLabels.NumberFormat = "0%"
    ch.Axes(xlCategory).MinimumScale = mn
    ch.Axes(xlCategory).MaximumScale = mx
    ch.Axes(xlCategory).TickLabels.NumberFormat = "#,##0"
    ch.ChartArea.Format.Line.Visible = msoFalse
End Sub

' Finishing touches once every output has its charts
Public Sub Charts_Finish(ByVal nOut As Long)
    wsCh.Range("A1").Value2 = ""
    wsCh.Range("A1").Font.Bold = True
    On Error Resume Next
    wsCh.Activate
    ActiveWindow.DisplayGridlines = False
    wsCD.Activate
    ActiveWindow.DisplayGridlines = False
    On Error GoTo 0
End Sub
