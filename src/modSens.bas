Attribute VB_Name = "modSens"
Option Explicit

'==============================================================================
' Module: modSens
' Purpose:
'   "What drives the result?"  For each output, the Spearman rank correlation
'   of every random input with that output, sorted by strength, with a
'   tornado-style bar chart of the top ten.  "Share of influence" is each
'   input's squared rank correlation as a share of the total (a rough guide to
'   who drives the variance, not an exact variance split).
'
'   Spearman = Pearson correlation of the ranks (ties share their average rank).
'   Errors in an output drop that iteration for that output only.
'==============================================================================

Public Const SENS_TOP As Long = 10

' Average ranks (1 = smallest) of v(1..n)
Public Sub Sens_Ranks(ByRef v() As Double, ByVal n As Long, ByRef r() As Double)
    Dim idx() As Long, i As Long, j As Long, k As Long, avg As Double
    ReDim idx(1 To n): ReDim r(1 To n)
    For i = 1 To n: idx(i) = i: Next i
    IdxSort v, idx, 1, n
    i = 1
    Do While i <= n
        j = i
        Do While j < n
            If v(idx(j + 1)) = v(idx(i)) Then j = j + 1 Else Exit Do
        Loop
        avg = (i + j) / 2
        For k = i To j: r(idx(k)) = avg: Next k
        i = j + 1
    Loop
End Sub

' Quicksort an index list by the values it points at, so the data itself never moves.  Always recurses on the
' smaller half, which keeps the call depth small.
Private Sub IdxSort(ByRef v() As Double, ByRef idx() As Long, ByVal lo As Long, ByVal hi As Long)
    Dim i As Long, j As Long, p As Double, t As Long
    Do While lo < hi
        i = lo: j = hi: p = v(idx((lo + hi) \ 2))
        Do
            Do While v(idx(i)) < p: i = i + 1: Loop
            Do While v(idx(j)) > p: j = j - 1: Loop
            If i <= j Then
                t = idx(i): idx(i) = idx(j): idx(j) = t
                i = i + 1: j = j - 1
            End If
        Loop While i <= j
        If j - lo < hi - i Then
            If lo < j Then IdxSort v, idx, lo, j
            lo = i
        Else
            If i < hi Then IdxSort v, idx, i, hi
            hi = j
        End If
    Loop
End Sub

' Pearson correlation of a(1..n) and b(1..n); 0 when either has no spread
Public Function Sens_Pearson(ByRef a() As Double, ByRef b() As Double, ByVal n As Long) As Double
    Dim i As Long, ma As Double, mb As Double, sa As Double, sb As Double, sab As Double
    If n < 2 Then Exit Function
    For i = 1 To n: ma = ma + a(i): mb = mb + b(i): Next i
    ma = ma / n: mb = mb / n
    For i = 1 To n
        sa = sa + (a(i) - ma) ^ 2: sb = sb + (b(i) - mb) ^ 2: sab = sab + (a(i) - ma) * (b(i) - mb)
    Next i
    If sa <= 0 Or sb <= 0 Then Exit Function
    Sens_Pearson = sab / Sqr(sa * sb)
End Function

' Build the Sensitivity sheet after "afterWs".  inLabels(1..nIn), outLabels(1..nOut).
Public Sub Sens_Build(ByVal rb As Workbook, ByVal afterWs As Worksheet, ByRef inLabels() As String, ByRef outLabels() As String, _
                      ByRef din() As Double, ByRef dout() As Variant, ByVal nIn As Long, ByVal nOut As Long, ByVal done As Long)
    Dim ws As Worksheet, j As Long, i As Long, k As Long, m As Long
    Dim y() As Double, ry() As Double, x() As Double, rx() As Double, rall() As Double, useCache As Boolean, have() As Boolean
    Dim rho() As Double, ord() As Long, t As Long, sumSq As Double, tbl() As Variant
    Dim r0 As Long, blk As Long, nTop As Long
    Dim navy As Long, blue As Long
    navy = RGB(31, 56, 100): blue = RGB(0, 112, 192)

    Set ws = rb.Worksheets.Add(After:=afterWs): ws.Name = Res_Name("Sensitivity")
    ws.Range("A1").Value2 = "ILLSim - What Drives Each Output (rank correlation)"
    ws.Range("A1").Font.Bold = True: ws.Range("A1").Font.Size = 14: ws.Range("A1").Font.Color = blue
    ws.Range("A2").Value2 = "Rank correlation runs from -1 to +1: positive means the output rises when the input rises. Share of influence = each input's squared correlation as a share of the total."
    ws.Range("A2").Font.Italic = True

    blk = nIn + 5
    If blk < 22 Then blk = 22
    ReDim rho(1 To nIn): ReDim ord(1 To nIn)
    useCache = (CDbl(done) * nIn <= 4000000#)
    If useCache Then ReDim rall(1 To done, 1 To nIn)
    ReDim have(1 To nIn)

    r0 = 4
    For j = 1 To nOut
        ' valid rows for this output
        m = 0
        ReDim y(1 To done)
        ReDim x(1 To done)
        For k = 1 To done
            If Not IsEmpty(dout(k, j)) Then m = m + 1: y(m) = dout(k, j)
        Next k
        If m >= 3 Then
            Sens_Ranks y, m, ry
            For i = 1 To nIn
                If useCache And m = done Then
                    ' ranks of this input over every iteration are the same for every error-free output
                    If Not have(i) Then
                        ReDim x(1 To done)
                        For k = 1 To done: x(k) = din(k, i): Next k
                        Sens_Ranks x, done, rx
                        For k = 1 To done: rall(k, i) = rx(k): Next k
                        have(i) = True
                    End If
                    ReDim rx(1 To done)
                    For k = 1 To done: rx(k) = rall(k, i): Next k
                Else
                    ReDim x(1 To m)
                    t = 0
                    For k = 1 To done
                        If Not IsEmpty(dout(k, j)) Then t = t + 1: x(t) = din(k, i)
                    Next k
                    Sens_Ranks x, m, rx
                End If
                rho(i) = Sens_Pearson(rx, ry, m)
            Next i
        Else
            For i = 1 To nIn: rho(i) = 0: Next i
        End If

        ' sort by |rho|, strongest first
        For i = 1 To nIn: ord(i) = i: Next i
        For i = 2 To nIn
            t = ord(i): k = i - 1
            Do While k >= 1
                If Abs(rho(ord(k))) < Abs(rho(t)) Then ord(k + 1) = ord(k): k = k - 1 Else Exit Do
            Loop
            ord(k + 1) = t
        Next i
        sumSq = 0
        For i = 1 To nIn: sumSq = sumSq + rho(i) ^ 2: Next i

        ws.Cells(r0, 1).Value2 = outLabels(j)
        ws.Cells(r0, 1).Font.Bold = True: ws.Cells(r0, 1).Font.Color = navy: ws.Cells(r0, 1).Font.Size = 12
        ws.Cells(r0 + 1, 1).Resize(1, 6).Value2 = Array("Input", "Rank correlation", "Share of influence", "Reads as", "Chart: up", "Chart: down")
        With ws.Cells(r0 + 1, 1).Resize(1, 6)
            .Interior.Color = navy: .Font.Color = RGB(255, 255, 255): .Font.Bold = True
        End With
        ReDim tbl(1 To nIn, 1 To 6)
        For i = 1 To nIn
            t = ord(i)
            tbl(i, 1) = inLabels(t)
            tbl(i, 2) = rho(t)
            If sumSq > 0 Then tbl(i, 3) = rho(t) ^ 2 / sumSq Else tbl(i, 3) = 0
            If Abs(rho(t)) < 0.05 Then
                tbl(i, 4) = "little effect"
            ElseIf rho(t) > 0 Then
                tbl(i, 4) = "higher input, higher output"
            Else
                tbl(i, 4) = "higher input, lower output"
            End If
            tbl(i, 5) = IIf(rho(t) > 0, rho(t), 0)
            tbl(i, 6) = IIf(rho(t) < 0, rho(t), 0)
        Next i
        ws.Cells(r0 + 2, 1).Resize(nIn, 6).Value2 = tbl
        ws.Cells(r0 + 2, 2).Resize(nIn, 1).NumberFormat = "0.00"
        ws.Cells(r0 + 2, 3).Resize(nIn, 1).NumberFormat = "0%"
        ws.Cells(r0 + 2, 5).Resize(nIn, 2).NumberFormat = "0.00"
        ws.Cells(r0 + 2, 5).Resize(nIn, 2).Font.Color = RGB(150, 150, 150)

        nTop = nIn: If nTop > SENS_TOP Then nTop = SENS_TOP
        If sumSq > 0 Then SensChart ws, j, outLabels(j), r0, nTop, tbl(1, 1), tbl(1, 3), Abs(rho(ord(1)))
        r0 = r0 + blk
    Next j
    ws.Columns("A").ColumnWidth = 32
    ws.Columns("B:C").ColumnWidth = 18
    ws.Columns("D").ColumnWidth = 28
    ws.Columns("E:F").ColumnWidth = 11
    On Error Resume Next
    ws.Activate
    ActiveWindow.DisplayGridlines = False
    On Error GoTo 0
End Sub

' The tornado: horizontal bars sorted strongest first.  Blue = higher input gives higher output, orange =
' lower.  Title names the top driver.
Private Sub SensChart(ByVal ws As Worksheet, ByVal j As Long, ByVal label As String, ByVal r0 As Long, ByVal nTop As Long, _
                      ByVal topName As Variant, ByVal topShare As Variant, ByVal maxAbs As Double)
    Dim shp As Shape, ch As Chart, sr As Series, rA As Long, rB As Long, lim As Double, anyNeg As Boolean, i As Long
    rA = r0 + 2: rB = r0 + 1 + nTop
    For i = rA To rB
        If ws.Cells(i, 2).Value2 < 0 Then anyNeg = True
    Next i
    Set shp = ws.Shapes.AddChart2(-1, xlBarClustered, ws.Cells(r0, 8).Left, ws.Cells(r0, 8).Top, 520, 300)
    shp.Name = "Tornado_" & j
    Set ch = shp.Chart
    Do While ch.SeriesCollection.Count > 0: ch.SeriesCollection(1).Delete: Loop

    Set sr = ch.SeriesCollection.NewSeries
    sr.Name = "Higher input, higher output"
    sr.XValues = ws.Range(ws.Cells(rA, 1), ws.Cells(rB, 1))
    sr.Values = ws.Range(ws.Cells(rA, 5), ws.Cells(rB, 5))
    sr.Format.Fill.ForeColor.RGB = RGB(0, 112, 192)
    Set sr = ch.SeriesCollection.NewSeries
    sr.Name = "Higher input, lower output"
    sr.XValues = ws.Range(ws.Cells(rA, 1), ws.Cells(rB, 1))
    sr.Values = ws.Range(ws.Cells(rA, 6), ws.Cells(rB, 6))
    sr.Format.Fill.ForeColor.RGB = RGB(237, 125, 49)
    ch.ChartGroups(1).Overlap = 100
    ch.ChartGroups(1).GapWidth = 45

    ch.HasLegend = True
    ch.Legend.Position = xlLegendPositionBottom
    ch.Legend.Font.Size = 9
    ch.HasTitle = True
    ch.ChartTitle.Text = label & ": " & CStr(topName) & " matters most (" & Format$(topShare, "0%") & " of the influence)"
    ch.ChartTitle.Font.Size = 12: ch.ChartTitle.Font.Bold = True: ch.ChartTitle.Font.Color = RGB(31, 56, 100)

    ch.Axes(xlCategory).ReversePlotOrder = True
    ch.Axes(xlCategory).TickLabelPosition = xlLow
    ch.Axes(xlCategory).TickLabels.Font.Size = 9
    ch.Axes(xlCategory).Format.Line.ForeColor.RGB = RGB(190, 190, 190)
    ch.Axes(xlValue).HasMajorGridlines = False
    lim = maxAbs * 1.25: If lim > 1 Then lim = 1
    ch.Axes(xlValue).MaximumScale = lim
    ch.Axes(xlValue).MinimumScale = IIf(anyNeg, -lim, 0)
    ch.Axes(xlValue).TickLabels.NumberFormat = "0.0"
    ch.Axes(xlValue).TickLabels.Font.Size = 9
    ch.ChartArea.Format.Line.Visible = msoFalse
End Sub
