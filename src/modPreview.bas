Attribute VB_Name = "modPreview"
Option Explicit

'==============================================================================
' Module: modPreview
' Purpose:
'   The little shape preview in the Add Input window: draws a few thousand
'   values from the distribution, builds a histogram, and writes it as a
'   24-bit .bmp that the form loads with LoadPicture.  Also gives the
'   mean / P10 / P50 / P90 line shown under the picture.
'   Uses a fixed seed so the preview does not shimmer while you type.
'==============================================================================

Public Const PREVIEW_W As Long = 300            ' must be a multiple of 4
Public Const PREVIEW_H As Long = 112
Private Const NBINS As Long = 50

' n sorted draws (1..n) after clipping / rounding, exactly as a run would produce them
Public Function Preview_Draws(ByRef s As DistSpec, ByVal hasMin As Boolean, ByVal minV As Double, _
                              ByVal hasMax As Boolean, ByVal maxV As Double, ByVal whole As Boolean, ByVal n As Long) As Double()
    Dim a() As Double, i As Long, v As Double
    ReDim a(1 To n)
    MT_Seed 4242
    For i = 1 To n
        v = Dist_Inv(s, MT_Double())
        If hasMin Then If v < minV Then v = minV
        If hasMax Then If v > maxV Then v = maxV
        If whole Then v = Sgn(v) * Int(Abs(v) + 0.5)
        a(i) = v
    Next i
    QSort a, 1, n
    Preview_Draws = a
End Function

' A number as short text: thousands separators for big ones, one decimal for mid-size, up to three for small.
Public Function Preview_FmtNum(ByVal x As Double) As String
    If Abs(x) >= 1000 Then
        Preview_FmtNum = Format$(x, "#,##0")
    ElseIf Abs(x) >= 10 Then
        Preview_FmtNum = Format$(x, "#,##0.0")
    Else
        Preview_FmtNum = Format$(x, "0.00#")
    End If
End Function

' Average of the first n values.
Public Function Preview_Mean(ByRef a() As Double, ByVal n As Long) As Double
    Dim i As Long, s As Double
    For i = 1 To n: s = s + a(i): Next i
    Preview_Mean = s / n
End Function

' The bold line under the preview: 'Mean 48.3   P10 40.0   P50 48.0   P90 57.0'.
Public Function Preview_StatsText(ByRef a() As Double, ByVal n As Long) As String
    Preview_StatsText = "Mean " & Preview_FmtNum(Preview_Mean(a, n)) & "     P10 " & Preview_FmtNum(Pctl(a, n, 0.1)) & _
                        "     P50 " & Preview_FmtNum(Pctl(a, n, 0.5)) & "     P90 " & Preview_FmtNum(Pctl(a, n, 0.9))
End Function

' Write a 4-byte number into the BMP byte array (least significant byte first).
Private Sub PutLong(ByRef b() As Byte, ByVal pos As Long, ByVal v As Long)
    b(pos) = v And &HFF&
    b(pos + 1) = (v \ &H100&) And &HFF&
    b(pos + 2) = (v \ &H10000) And &HFF&
    b(pos + 3) = (v \ &H1000000) And &HFF&
End Sub

' Paint one pixel of the BMP (blue, green, red order; rows are stored bottom to top).
Private Sub PutPx(ByRef px() As Byte, ByVal rowBytes As Long, ByVal h As Long, ByVal x As Long, ByVal y As Long, ByVal r As Long, ByVal g As Long, ByVal bl As Long)
    Dim o As Long
    o = (h - 1 - y) * rowBytes + x * 3
    px(o) = bl: px(o + 1) = g: px(o + 2) = r
End Sub

' Histogram picture of the sorted draws a(1..n).  Bars between P10 and P90 are solid blue,
' the tails are pale, and a dark line marks the median.  Returns True when the file was written.
Public Function Preview_Bmp(ByRef a() As Double, ByVal n As Long, ByVal path As String) As Boolean
    Dim W As Long, H As Long, rowBytes As Long, px() As Byte, hdr() As Byte, out() As Byte
    Dim lo As Double, hi As Double, cnt(0 To NBINS - 1) As Long, maxc As Long
    Dim i As Long, bi As Long, x As Long, y As Long, bw As Long, hb As Long
    Dim p10 As Double, p90 As Double, med As Double, mid As Double, solid As Boolean, f As Integer
    W = PREVIEW_W: H = PREVIEW_H: rowBytes = W * 3
    ReDim px(0 To rowBytes * H - 1)
    For i = 0 To UBound(px) Step 3
        px(i) = 250: px(i + 1) = 246: px(i + 2) = 244                  ' background (BGR): light blue-grey
    Next i
    If n < 20 Then Exit Function
    lo = a(Int(0.005 * n) + 1): hi = a(Int(0.995 * n))
    If hi <= lo Then lo = lo - 0.5: hi = hi + 0.5
    For i = 1 To n
        If a(i) >= lo And a(i) <= hi Then
            bi = Int((a(i) - lo) / (hi - lo) * NBINS)
            If bi > NBINS - 1 Then bi = NBINS - 1
            cnt(bi) = cnt(bi) + 1
        End If
    Next i
    For bi = 0 To NBINS - 1
        If cnt(bi) > maxc Then maxc = cnt(bi)
    Next bi
    If maxc = 0 Then Exit Function
    p10 = Pctl(a, n, 0.1): p90 = Pctl(a, n, 0.9): med = Pctl(a, n, 0.5)
    bw = W \ NBINS
    For bi = 0 To NBINS - 1
        mid = lo + (bi + 0.5) / NBINS * (hi - lo)
        solid = (mid >= p10 And mid <= p90)
        hb = CLng(cnt(bi) / maxc * (H - 14))
        If cnt(bi) > 0 And hb < 1 Then hb = 1
        For y = H - 7 - hb + 1 To H - 7
            For x = bi * bw To bi * bw + bw - 2
                If solid Then PutPx px, rowBytes, H, x, y, 59, 130, 246 Else PutPx px, rowBytes, H, x, y, 174, 200, 250
            Next x
        Next y
    Next bi
    For x = 0 To W - 1                                                  ' baseline
        PutPx px, rowBytes, H, x, H - 6, 156, 163, 175
    Next x
    x = CLng((med - lo) / (hi - lo) * W)                                ' median line
    If x < 1 Then x = 1
    If x > W - 3 Then x = W - 3
    For y = 3 To H - 7
        PutPx px, rowBytes, H, x, y, 17, 24, 39
        PutPx px, rowBytes, H, x + 1, y, 17, 24, 39
    Next y

    ReDim hdr(0 To 53)
    hdr(0) = 66: hdr(1) = 77                                            ' "BM"
    PutLong hdr, 2, 54 + UBound(px) + 1
    PutLong hdr, 10, 54
    PutLong hdr, 14, 40
    PutLong hdr, 18, W
    PutLong hdr, 22, H
    hdr(26) = 1: hdr(28) = 24
    PutLong hdr, 34, UBound(px) + 1
    On Error GoTo Fail
    If Len(Dir$(path)) > 0 Then Kill path
    f = FreeFile
    Open path For Binary Access Write As #f
    Put #f, , hdr
    Put #f, , px
    Close #f
    Preview_Bmp = True
    Exit Function
Fail:
    On Error Resume Next
    Close #f
End Function

' Where the preview picture is written: a temp file the window loads back as a picture.
Public Function Preview_Path() As String
    Preview_Path = Environ$("TEMP") & "\illsim_preview.bmp"
End Function
