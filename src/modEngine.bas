Attribute VB_Name = "modEngine"
Option Explicit

'==============================================================================
' Module: modEngine
' Purpose:
'   The simulation loop.  For every iteration it draws a value for each random
'   input, writes it into the model, recalculates, and records the outputs.
'   Original input values are ALWAYS put back (finish, Esc, or error).
'
'   Excel only recalculates dirty cells (the ones downstream of the inputs we
'   just changed), so Application.Calculate in manual mode is already a
'   dependency-limited recalc.
'
'   Sim_Run is the one entry point; the ribbon and the tests both call it.
'==============================================================================

Public Sim_Silent As Boolean                   ' tests: never show a message box
Public Sim_LastError As String                 ' why the last run was refused / failed ("" = fine)
Public Sim_LastDone As Long                    ' iterations completed in the last run
Public Sim_TestProgress As Boolean             ' tests: show the progress window even when silent
Public Sim_TestStopAt As Long                  ' tests: press the progress window's Stop at this iteration (0 = never)

Private mResultsName As String
Private mSampling As String                    ' text for the Run Log
Private mCorrPairs As Long
Private mPfx As String                         ' "" = results in a new workbook; "ILLSim " = sheets added to the model
Private mHere As Boolean

Private Type InputRow
    Rng As Range
    Sheet As String
    Addr As String
    Label As String
    DistName As String
    Spec As DistSpec
    HasMin As Boolean
    MinV As Double
    HasMax As Boolean
    MaxV As Double
    Whole As Boolean
    Original As Variant
End Type

Private Type OutRow
    Rng As Range
    Sheet As String
    Addr As String
    Label As String
End Type

' Name of a results sheet for the current run (prefixed when results go into the model workbook)
Public Function Res_Name(ByVal base As String) As String
    Res_Name = mPfx & base
End Function

' Remove the sheets a previous run left in the model workbook
Private Sub Res_DeleteOld(ByVal wb As Workbook)
    Dim base As Variant, ws As Worksheet, oldAlerts As Boolean
    oldAlerts = Application.DisplayAlerts
    Application.DisplayAlerts = False
    For Each base In Array("Summary", "Charts", "Sensitivity", "Raw Data", "Chart Data", "Run Log")
        Set ws = Nothing
        On Error Resume Next
        Set ws = wb.Worksheets("ILLSim " & base)
        On Error GoTo 0
        If Not ws Is Nothing Then ws.Delete
    Next base
    Application.DisplayAlerts = oldAlerts
End Sub

' Show a message unless we are running silently (the tests).
Private Sub Say(ByVal msg As String)
    If Not Sim_Silent Then MsgBox msg, vbInformation, "ILLSim"
End Sub

' Record why the run could not start, show it, and return False so Sim_Run can exit in one line.
Private Function Refuse(ByVal msg As String) As Boolean
    Sim_LastError = msg
    Say msg
    Refuse = False
End Function

'------------------------------------------------------------------------------
' Run the simulation on the active workbook.  Iterations = 0 uses the Settings value.
'------------------------------------------------------------------------------
Public Function Sim_Run(Optional ByVal Iterations As Long = 0) As Boolean
    Dim wb As Workbook, ws As Worksheet, sht As Worksheet
    Dim data As Variant, data2 As Variant
    Dim nIn As Long, nOut As Long, lastIn As Long, lastOut As Long
    Dim ins() As InputRow, outs() As OutRow
    Dim din() As Double, dout() As Variant
    Dim n As Long, it As Long, i As Long, j As Long, r As Long, done As Long
    Dim seed As Double, v As Double, x As Variant, msg As String
    Dim t0 As Double, el As Double, cancelled As Boolean, failed As Boolean, failText As String
    Dim oldCalc As Long, oldScreen As Boolean, oldEvents As Boolean, oldStatus As Variant
    Dim inputsWritten As Boolean
    Dim keys() As String, grp() As Long, ng As Long, Lc() As Double, zv() As Double, yv() As Double, vv() As Double
    Dim perm() As Long, lhs As Boolean, u As Double, k As Long, kk As Long, tmp As Long, g As Long
    Dim prog As frmProgress, showProg As Boolean, lastUpd As Double, nowT As Double

    Sim_LastError = "": Sim_LastDone = 0
    Set wb = ActiveWorkbook
    If wb Is Nothing Then Sim_Run = Refuse("Open the model you want to simulate first."): Exit Function
    If wb Is ThisWorkbook Then Sim_Run = Refuse("Switch to your model workbook first. ILLSim cannot simulate itself."): Exit Function

    Set ws = Setup_Sheet(wb, False)
    If ws Is Nothing Then Sim_Run = Refuse("No inputs yet. Select a typed-in number, click Add Input, then pick an output cell with Add Output."): Exit Function
    lastIn = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    lastOut = ws.Cells(ws.Rows.Count, COL_OUT).End(xlUp).Row

    ' ---- read the setup -------------------------------------------------------
    ReDim ins(1 To 1)
    If lastIn >= 2 Then
        data = ws.Range(ws.Cells(1, 1), ws.Cells(lastIn, 14)).Value2
        ReDim ins(1 To lastIn - 1)
        For r = 2 To lastIn
            If CLng(Val(data(r, 13) & "")) = 1 Then
                nIn = nIn + 1
                Set sht = Nothing
                On Error Resume Next
                Set sht = wb.Worksheets(CStr(data(r, 1)))
                On Error GoTo 0
                If sht Is Nothing Then Sim_Run = Refuse("Sheet '" & data(r, 1) & "' was not found. Remove or fix that input."): Exit Function
                Set ins(nIn).Rng = sht.Range(CStr(data(r, 2)))
                ins(nIn).Sheet = CStr(data(r, 1)): ins(nIn).Addr = CStr(data(r, 2))
                ins(nIn).Label = CStr(data(r, 3) & "")
                If ins(nIn).Rng.HasFormula Then Sim_Run = Refuse(ins(nIn).Label & " (" & ins(nIn).Addr & ") now contains a formula. Inputs must be typed-in numbers."): Exit Function
                If IsEmpty(ins(nIn).Rng.Value2) Then Sim_Run = Refuse(ins(nIn).Label & " (" & ins(nIn).Addr & ") is empty."): Exit Function
                If Not IsNumeric(ins(nIn).Rng.Value2) Or VarType(ins(nIn).Rng.Value2) = vbString Then Sim_Run = Refuse(ins(nIn).Label & " (" & ins(nIn).Addr & ") is not a number."): Exit Function
                ins(nIn).Original = ins(nIn).Rng.Value2
                ins(nIn).DistName = CStr(data(r, 4))
                If Not Dist_Build(ins(nIn).DistName, Val(data(r, 5) & ""), Val(data(r, 6) & ""), Val(data(r, 7) & ""), _
                                  CStr(data(r, 8) & ""), ins(nIn).Spec, msg) Then
                    Sim_Run = Refuse(ins(nIn).Label & ": " & msg): Exit Function
                End If
                If Not IsEmpty(data(r, 9)) Then ins(nIn).HasMin = True: ins(nIn).MinV = Val(data(r, 9) & "")
                If Not IsEmpty(data(r, 10)) Then ins(nIn).HasMax = True: ins(nIn).MaxV = Val(data(r, 10) & "")
                ins(nIn).Whole = (CLng(Val(data(r, 11) & "")) = 1)
            End If
        Next r
    End If
    If nIn = 0 Then Sim_Run = Refuse("No enabled inputs. Select a typed-in number and click Add Input."): Exit Function

    ReDim outs(1 To 1)
    If lastOut >= 2 Then
        data2 = ws.Range(ws.Cells(1, COL_OUT), ws.Cells(lastOut, COL_OUT + 3)).Value2
        ReDim outs(1 To lastOut - 1)
        For r = 2 To lastOut
            If CLng(Val(data2(r, 4) & "")) = 1 Then
                nOut = nOut + 1
                Set sht = Nothing
                On Error Resume Next
                Set sht = wb.Worksheets(CStr(data2(r, 1)))
                On Error GoTo 0
                If sht Is Nothing Then Sim_Run = Refuse("Sheet '" & data2(r, 1) & "' was not found. Remove or fix that output."): Exit Function
                Set outs(nOut).Rng = sht.Range(CStr(data2(r, 2)))
                outs(nOut).Sheet = CStr(data2(r, 1)): outs(nOut).Addr = CStr(data2(r, 2))
                outs(nOut).Label = CStr(data2(r, 3) & "")
            End If
        Next r
    End If
    If nOut = 0 Then Sim_Run = Refuse("No outputs yet. Select the result cell you care about and click Add Output."): Exit Function

    ' ---- correlations -----------------------------------------------------------
    ReDim keys(1 To nIn)
    For i = 1 To nIn: keys(i) = Corr_Key(ins(i).Sheet, ins(i).Addr): Next i
    If Not Corr_Prepare(wb, keys, nIn, grp, ng, Lc, msg) Then Sim_Run = Refuse(msg): Exit Function
    mCorrPairs = Corr_Count(wb)

    ' ---- settings ------------------------------------------------------------
    n = Iterations
    If n <= 0 Then n = Set_Iterations()
    If n < 2 Then n = 2
    If Set_SeedIsFixed() Then
        seed = Set_Seed()
    Else
        seed = Int((Now - Int(Now)) * 86400# * 1000#)
    End If
    MT_Seed seed

    ' sampling method: Latin Hypercube needs a table of strata (n x inputs)
    lhs = (Set_Sampling() = "LHS")
    mSampling = "Simple Monte Carlo (Mersenne Twister)"
    If lhs Then
        If CDbl(n) * nIn > 40000000# Then
            lhs = False
            mSampling = "Simple Monte Carlo (Latin Hypercube skipped: too many iterations x inputs)"
        Else
            ReDim perm(1 To n, 1 To nIn)
            For i = 1 To nIn
                For it = 1 To n: perm(it, i) = it: Next it
                For it = n To 2 Step -1                         ' Fisher-Yates shuffle of the strata
                    k = Int(MT_Double() * it) + 1
                    tmp = perm(it, i): perm(it, i) = perm(k, i): perm(k, i) = tmp
                Next it
            Next i
            mSampling = "Latin Hypercube (Mersenne Twister)"
        End If
    End If
    If ng > 0 Then mSampling = mSampling & ", correlated inputs (Gaussian copula, " & ng & " inputs)"
    If ng > 0 Then ReDim zv(1 To ng): ReDim yv(1 To ng)
    ReDim vv(1 To nIn)

    ' din = every value drawn for every input; dout = every output value.  Kept in memory, then written to Raw Data.
    ReDim din(1 To n, 1 To nIn)
    ReDim dout(1 To n, 1 To nOut)

    ' (Restore Inputs reads these if Excel dies in the middle of a run.)
    ' save the original values on the setup sheet (crash recovery)
    Dim rr As Long
    For i = 1 To nIn
        For rr = 2 To lastIn
            If CStr(data(rr, 1)) = ins(i).Sheet And CStr(data(rr, 2)) = ins(i).Addr Then ws.Cells(rr, 14).Value2 = ins(i).Original: Exit For
        Next rr
    Next i

    ' ---- the loop ------------------------------------------------------------
    oldCalc = Application.Calculation
    oldScreen = Application.ScreenUpdating
    oldEvents = Application.EnableEvents
    oldStatus = Application.StatusBar
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    ' From here any error (or Esc, which is error 18) jumps to Fail, then Cleanup puts everything back.
    On Error GoTo Fail
    ' Turn Esc into a trappable error instead of a hard stop, so we can restore the user's workbook.
    Application.EnableCancelKey = xlErrorHandler
    showProg = (Not Sim_Silent) Or Sim_TestProgress
    If showProg Then
        Set prog = New frmProgress
        prog.Begin n
        prog.Show vbModeless
    End If
    t0 = Timer
    lastUpd = t0
    inputsWritten = True
    ' ONE ITERATION: draw a value for every input, write them into the model, recalculate, read every output.
    For it = 1 To n
        For i = 1 To nIn
            ' u is the uniform random number for this input.  Latin Hypercube: take this iteration's stratum (a 1/n slice of 0..1) and draw a random spot inside it.
            If lhs Then u = (perm(it, i) - 1 + MT_Double()) / n Else u = MT_Double()
            ' Independent input: go straight from u to a value.  Correlated input: keep the normal score for now; the correlated values are made below.
            If grp(i) = 0 Then
                v = Dist_Inv(ins(i).Spec, u)
            Else
                zv(grp(i)) = NormSInv(u)                      ' independent normal; correlated below
            End If
            vv(i) = v
        Next i
        If ng > 0 Then
            For g = 1 To ng                                   ' y = L z  (correlated normals)
                yv(g) = 0
                For kk = 1 To g: yv(g) = yv(g) + Lc(g, kk) * zv(kk): Next kk
            Next g
            For i = 1 To nIn
                If grp(i) > 0 Then
                    u = NormCdf(yv(grp(i)))
                    If u < 0.000000000001 Then u = 0.000000000001
                    If u > 1 - 0.000000000001 Then u = 1 - 0.000000000001
                    vv(i) = Dist_Inv(ins(i).Spec, u)
                End If
            Next i
        End If
        For i = 1 To nIn
            v = vv(i)
            If ins(i).HasMin Then If v < ins(i).MinV Then v = ins(i).MinV
            If ins(i).HasMax Then If v > ins(i).MaxV Then v = ins(i).MaxV
            If ins(i).Whole Then v = Sgn(v) * Int(Abs(v) + 0.5)
            din(it, i) = v
            ins(i).Rng.Value2 = v
        Next i
        ' Recalculate (manual mode): Excel only redoes cells downstream of the inputs we just changed.
        Application.Calculate
        For j = 1 To nOut
            ' Read the output; errors and text are recorded as blank so they are counted but do not stop the run.
            x = outs(j).Rng.Value2
            If IsError(x) Then
                dout(it, j) = Empty
            ElseIf VarType(x) = vbDouble Or VarType(x) = vbInteger Or VarType(x) = vbLong Or VarType(x) = vbCurrency Or VarType(x) = vbSingle Then
                dout(it, j) = CDbl(x)
            Else
                dout(it, j) = Empty
            End If
        Next j
        done = it
        If it = 20 And n > 20 Then
            el = Timer - t0: If el < 0 Then el = el + 86400
            If el / 20 * n > 300 And Not Sim_Silent Then
                If MsgBox("At this speed " & Format$(n, "#,##0") & " iterations will take about " & Format$(Int(el / 20 * n / 60), "0") & _
                          " minutes." & vbCrLf & vbCrLf & "Continue? (You can stop any time with Esc.)", vbYesNo + vbQuestion, "ILLSim") = vbNo Then
                    cancelled = True: Exit For
                End If
            End If
        End If
        If Sim_TestStopAt > 0 And it = Sim_TestStopAt And Not prog Is Nothing Then prog.OnUi "btnStop", "Click"
        If Not prog Is Nothing Then
            If prog.Stopped Then cancelled = True: Exit For
        End If
        nowT = Timer: If nowT < lastUpd Then lastUpd = nowT
        If it = n Or (it Mod 5 = 0 And nowT - lastUpd >= 0.25) Or (Not prog Is Nothing And it Mod 5 = 0 And it <= 50) Then
            lastUpd = nowT
            el = nowT - t0: If el < 0 Then el = el + 86400
            Application.StatusBar = "ILLSim: " & Format$(it, "#,##0") & " / " & Format$(n, "#,##0") & " (" & Format$(it / n, "0%") & ")" & _
                                   "  ~" & Format$(el / it * (n - it), "0") & " s left  -  press Esc to stop"
            If Not prog Is Nothing Then prog.Update it, el
            DoEvents
            If Not prog Is Nothing Then
                If prog.Stopped Then cancelled = True: Exit For
            End If
        End If
    Next it
    GoTo Cleanup

Fail:
    If Err.Number = 18 Then
        cancelled = True
    Else
        failed = True
        failText = Err.Description
    End If
    Resume Cleanup

' ALWAYS runs: put the user's original numbers back, then Excel's calculation mode, screen updating, events and status bar.
Cleanup:
    On Error Resume Next
    If Not prog Is Nothing Then Unload prog: Set prog = Nothing
    el = Timer - t0: If el < 0 Then el = el + 86400
    For i = 1 To nIn
        ins(i).Rng.Value2 = ins(i).Original
    Next i
    Application.Calculation = oldCalc
    If oldCalc = xlCalculationAutomatic Then Application.Calculate
    Application.EnableEvents = oldEvents
    Application.ScreenUpdating = oldScreen
    Application.StatusBar = oldStatus
    On Error GoTo 0

    Sim_LastDone = done
    If failed Then Sim_Run = Refuse("The run stopped with an error: " & failText & vbCrLf & "Your inputs were put back to their original values."): Exit Function
    If done < 2 Then Sim_Run = Refuse("Stopped before enough iterations to report (" & done & ")."): Exit Function

    ' The model is back to normal, so now it is safe to build the results (partial results are kept if the run was stopped).
    WriteResults wb, ins, nIn, outs, nOut, din, dout, done, n, seed, el, cancelled
    Application.StatusBar = "ILLSim: " & Format$(done, "#,##0") & " iterations in " & Format$(el, "0.0") & " s" & IIf(cancelled, " (stopped early)", "")
    Sim_Run = True
End Function

'------------------------------------------------------------------------------
' Results
'------------------------------------------------------------------------------
Public Sub QSort(ByRef a() As Double, ByVal lo As Long, ByVal hi As Long)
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
            If lo < j Then QSort a, lo, j
            lo = i
        Else
            If i < hi Then QSort a, i, hi
            hi = j
        End If
    Loop
End Sub

' Same method as Excel's PERCENTILE.INC (a is sorted, 1..cnt)
Public Function Pctl(ByRef a() As Double, ByVal cnt As Long, ByVal p As Double) As Double
    Dim pos As Double, lo As Long
    pos = p * (cnt - 1) + 1
    lo = Int(pos)
    If lo >= cnt Then Pctl = a(cnt): Exit Function
    Pctl = a(lo) + (pos - lo) * (a(lo + 1) - a(lo))
End Function

' Build the results: Summary (statistics + typed-in target), Charts, Sensitivity, Raw Data, Chart Data and Run
' Log, in a new workbook or in the model workbook.
Private Sub WriteResults(ByVal src As Workbook, ByRef ins() As InputRow, ByVal nIn As Long, ByRef outs() As OutRow, ByVal nOut As Long, _
                         ByRef din() As Double, ByRef dout() As Variant, ByVal done As Long, ByVal nReq As Long, _
                         ByVal seed As Double, ByVal secs As Double, ByVal cancelled As Boolean)
    Dim rb As Workbook, wsS As Worksheet, wsR As Worksheet, wsL As Worksheet
    Dim i As Long, j As Long, k As Long, cnt As Long, errs As Long
    Dim vals() As Double, sm As Double, mean As Double, ss As Double
    Dim arr() As Variant, hdr As Variant, rawN As Long, raw() As Variant, rowN As Long
    Const NF As String = "#,##0.0_);(#,##0.0);""-""_)"
    Dim navy As Long, blue As Long
    navy = RGB(31, 56, 100): blue = RGB(0, 112, 192)

    mHere = Set_ResultsHere()
    If mHere Then
        mPfx = "ILLSim "
        Set rb = src
        Res_DeleteOld rb
        Set wsS = rb.Worksheets.Add(After:=rb.Worksheets(rb.Worksheets.Count)): wsS.Name = Res_Name("Summary")
    Else
        mPfx = ""
        Set rb = Application.Workbooks.Add(xlWBATWorksheet)
        Set wsS = rb.Worksheets(1): wsS.Name = Res_Name("Summary")
    End If
    Set wsR = rb.Worksheets.Add(After:=rb.Worksheets(rb.Worksheets.Count)): wsR.Name = Res_Name("Raw Data")
    Set wsL = rb.Worksheets.Add(After:=rb.Worksheets(rb.Worksheets.Count)): wsL.Name = Res_Name("Run Log")
    Charts_Begin rb, wsS, wsR

    ' ---- Summary: outputs ------------------------------------------------------
    wsS.Range("A1").Value2 = "ILLSim - Simulation Summary"
    wsS.Range("A1").Font.Bold = True: wsS.Range("A1").Font.Size = 14: wsS.Range("A1").Font.Color = blue
    wsS.Range("A2").Value2 = Format$(done, "#,##0") & " iterations" & IIf(cancelled, " (stopped early of " & Format$(nReq, "#,##0") & ")", "") & _
                             "  |  seed " & Format$(seed, "0") & "  |  model: " & src.Name
    wsS.Range("A2").Font.Italic = True
    hdr = Array("Output", "Source", "Iterations", "Errors", "Mean", "Std Dev", "Min", "P5", "P10", "P25", "P50", "P75", "P90", "P95", "Max")
    wsS.Range("A4").Resize(1, 15).Value2 = hdr
    ReDim arr(1 To nOut, 1 To 15)
    For j = 1 To nOut
        ReDim vals(1 To done)
        cnt = 0: errs = 0: sm = 0
        For k = 1 To done
            If IsEmpty(dout(k, j)) Then
                errs = errs + 1
            Else
                cnt = cnt + 1: vals(cnt) = dout(k, j): sm = sm + vals(cnt)
            End If
        Next k
        arr(j, 1) = outs(j).Label
        arr(j, 2) = outs(j).Sheet & "!" & outs(j).Addr
        arr(j, 3) = cnt
        arr(j, 4) = errs
        If cnt >= 1 Then
            mean = sm / cnt
            ss = 0
            For k = 1 To cnt: ss = ss + (vals(k) - mean) ^ 2: Next k
            QSort vals, 1, cnt
            arr(j, 5) = mean
            If cnt > 1 Then arr(j, 6) = Sqr(ss / (cnt - 1)) Else arr(j, 6) = 0
            arr(j, 7) = vals(1)
            arr(j, 8) = Pctl(vals, cnt, 0.05): arr(j, 9) = Pctl(vals, cnt, 0.1): arr(j, 10) = Pctl(vals, cnt, 0.25)
            arr(j, 11) = Pctl(vals, cnt, 0.5): arr(j, 12) = Pctl(vals, cnt, 0.75): arr(j, 13) = Pctl(vals, cnt, 0.9)
            arr(j, 14) = Pctl(vals, cnt, 0.95)
            arr(j, 15) = vals(cnt)
            Charts_Add j, outs(j).Label, vals, cnt, 4 + j
        End If
    Next j
    Charts_Finish nOut
    Dim inLbl() As String, outLbl() As String
    ReDim inLbl(1 To nIn): ReDim outLbl(1 To nOut)
    For i = 1 To nIn: inLbl(i) = ins(i).Label: Next i
    For j = 1 To nOut: outLbl(j) = outs(j).Label: Next j
    Sens_Build rb, Charts_Sheet(), inLbl, outLbl, din, dout, nIn, nOut, done
    wsS.Range("A5").Resize(nOut, 15).Value2 = arr
    ' Target (type a number) and the chances next to it; the Charts sheet lines follow it
    wsS.Range("P4:R4").Value2 = Array("Target (type one)", "Chance at or below", "Chance above")
    Dim colL As String, rg As String
    For j = 1 To nOut
        colL = Split(wsR.Cells(1, 1 + nIn + j).Address(True, False), "$")(0)
        rg = "'" & Res_Name("Raw Data") & "'!" & colL & ":" & colL
        wsS.Cells(4 + j, 17).Formula = "=IF(ISNUMBER(P" & (4 + j) & "),COUNTIF(" & rg & ",""<=""&P" & (4 + j) & ")/COUNT(" & rg & "),"""")"
        wsS.Cells(4 + j, 18).Formula = "=IF(ISNUMBER(P" & (4 + j) & "),1-Q" & (4 + j) & ","""")"
    Next j
    With wsS.Range("P4:R4")
        .Interior.Color = navy: .Font.Color = RGB(255, 255, 255): .Font.Bold = True: .HorizontalAlignment = xlCenter
    End With
    wsS.Range("P5").Resize(nOut, 1).Interior.Color = RGB(221, 235, 247)
    wsS.Range("P5").Resize(nOut, 1).NumberFormat = NF
    wsS.Range("Q5").Resize(nOut, 2).NumberFormat = "0.0%"
    wsS.Range("E5").Resize(nOut, 11).NumberFormat = NF
    wsS.Range("C5").Resize(nOut, 2).NumberFormat = "#,##0"
    With wsS.Range("A4").Resize(1, 15)
        .Interior.Color = navy: .Font.Color = RGB(255, 255, 255): .Font.Bold = True
        .HorizontalAlignment = xlCenter
    End With
    wsS.Range("A4:B4").HorizontalAlignment = xlLeft

    ' ---- Summary: inputs -------------------------------------------------------
    Dim top As Long
    top = 5 + nOut + 2
    wsS.Cells(top, 1).Value2 = "Random inputs"
    wsS.Cells(top, 1).Font.Bold = True: wsS.Cells(top, 1).Font.Color = blue
    wsS.Cells(top + 1, 1).Resize(1, 8).Value2 = Array("Input", "Source", "Distribution", "Parameters", "Original", "Drawn mean", "Drawn min", "Drawn max")
    ReDim arr(1 To nIn, 1 To 8)
    For i = 1 To nIn
        sm = 0
        Dim mn As Double, mx As Double
        mn = din(1, i): mx = din(1, i)
        For k = 1 To done
            sm = sm + din(k, i)
            If din(k, i) < mn Then mn = din(k, i)
            If din(k, i) > mx Then mx = din(k, i)
        Next k
        arr(i, 1) = ins(i).Label
        arr(i, 2) = ins(i).Sheet & "!" & ins(i).Addr
        arr(i, 3) = Dist_Name(ins(i).Spec.Kind)
        arr(i, 4) = Dist_ParamText(ins(i).Spec)
        arr(i, 5) = ins(i).Original
        arr(i, 6) = sm / done
        arr(i, 7) = mn
        arr(i, 8) = mx
    Next i
    wsS.Cells(top + 2, 1).Resize(nIn, 8).Value2 = arr
    wsS.Cells(top + 2, 5).Resize(nIn, 4).NumberFormat = NF
    With wsS.Cells(top + 1, 1).Resize(1, 8)
        .Interior.Color = navy: .Font.Color = RGB(255, 255, 255): .Font.Bold = True
    End With
    wsS.Columns("A").ColumnWidth = 34
    wsS.Columns("B").ColumnWidth = 22
    wsS.Columns("C:R").ColumnWidth = 13
    wsS.Columns("D").ColumnWidth = 24

    ' ---- Raw Data (capped at 100,000 rows) ---------------------------------------
    rawN = done
    If rawN > 100000 Then rawN = 100000
    ReDim raw(1 To rawN + 1, 1 To 1 + nIn + nOut)
    raw(1, 1) = "Iteration"
    For i = 1 To nIn: raw(1, 1 + i) = "IN: " & ins(i).Label: Next i
    For j = 1 To nOut: raw(1, 1 + nIn + j) = "OUT: " & outs(j).Label: Next j
    For k = 1 To rawN
        raw(k + 1, 1) = k
        For i = 1 To nIn: raw(k + 1, 1 + i) = din(k, i): Next i
        For j = 1 To nOut: raw(k + 1, 1 + nIn + j) = dout(k, j): Next j
    Next k
    wsR.Range("A1").Resize(rawN + 1, 1 + nIn + nOut).Value2 = raw
    With wsR.Range("A1").Resize(1, 1 + nIn + nOut)
        .Interior.Color = navy: .Font.Color = RGB(255, 255, 255): .Font.Bold = True
    End With
    wsR.Range("B2").Resize(rawN, nIn + nOut).NumberFormat = NF
    wsR.Columns.ColumnWidth = 16

    ' ---- Run Log -------------------------------------------------------------------
    wsL.Range("A1").Value2 = "ILLSim - Run Log"
    wsL.Range("A1").Font.Bold = True: wsL.Range("A1").Font.Size = 14: wsL.Range("A1").Font.Color = blue
    rowN = 3
    Dim kv As Variant
    For Each kv In Array( _
        Array("Run date", Format$(Now, "yyyy-mm-dd hh:nn:ss")), _
        Array("ILLSim version", ILLSIM_VERSION), _
        Array("Model workbook", src.Name), _
        Array("Iterations requested", nReq), _
        Array("Iterations completed", done), _
        Array("Stopped early", IIf(cancelled, "Yes", "No")), _
        Array("Seed", seed), _
        Array("Sampling", mSampling), _
        Array("Results", IIf(mHere, "Added to the model workbook (sheets named ILLSim ...)", "New workbook")), _
        Array("Correlated pairs", mCorrPairs), _
        Array("Run time (seconds)", Round(secs, 2)), _
        Array("Raw Data rows kept", rawN))
        wsL.Cells(rowN, 1).Value2 = kv(0)
        wsL.Cells(rowN, 2).Value2 = kv(1)
        wsL.Cells(rowN, 2).HorizontalAlignment = xlLeft
        rowN = rowN + 1
    Next kv
    wsL.Columns("A").ColumnWidth = 24: wsL.Columns("B").ColumnWidth = 40
    wsL.Range("A3").Resize(rowN - 3, 1).Font.Bold = True

    On Error Resume Next
    For Each kv In Array(wsS, wsR, wsL)
        kv.Activate
        ActiveWindow.DisplayGridlines = False
    Next kv
    wsR.Activate
    ActiveWindow.FreezePanes = False
    wsR.Range("A2").Select
    ActiveWindow.FreezePanes = True
    wsS.Activate
    wsS.Range("A1").Select
    On Error GoTo 0
    mResultsName = rb.Name
End Sub

' Name of the workbook that holds the last run's results.
Public Function Sim_LastResultsName() As String
    Sim_LastResultsName = mResultsName
End Function

' Jump to the last results (the Summary sheet).
Public Sub Sim_OpenResults()
    Dim wb As Workbook
    On Error Resume Next
    Set wb = Application.Workbooks(mResultsName)
    On Error GoTo 0
    If wb Is Nothing Then
        Say "No results yet. Run a simulation first."
    Else
        wb.Activate
        On Error Resume Next
        wb.Worksheets(Res_Name("Summary")).Activate
        On Error GoTo 0
    End If
End Sub
