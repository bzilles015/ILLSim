Attribute VB_Name = "modDist"
Option Explicit

'==============================================================================
' Module: modDist
' Purpose:
'   Turns a uniform random number u (0..1) into a draw from a distribution
'   (inverse CDF method).  Dist_Build checks the parameters and prepares a
'   DistSpec once per input; Dist_Inv is then called once per iteration.
'
'   v0.1 distributions: Normal, Lognormal, Triangular, PERT, Uniform, Discrete
'   Parameters:
'     Normal      P1 = mean        P2 = standard deviation
'     Lognormal   P1 = mean        P2 = standard deviation (of the value itself)
'     Triangular  P1 = min         P2 = most likely   P3 = max
'     PERT        P1 = min         P2 = most likely   P3 = max
'     Uniform     P1 = min         P2 = max
'     Discrete    Extra = "10:0.2;20:0.5;30:0.3"  (value:probability pairs)
'     Bernoulli   P1 = probability of 1 (event happens), else 0
'     Binomial    P1 = number of trials n (whole)   P2 = probability each
'     Poisson     P1 = average count (lambda)
'     Beta        P1 = alpha   P2 = beta   (a rate between 0 and 1)
'==============================================================================

Public Const DK_NORMAL As Long = 1
Public Const DK_LOGNORMAL As Long = 2
Public Const DK_TRIANGULAR As Long = 3
Public Const DK_PERT As Long = 4
Public Const DK_UNIFORM As Long = 5
Public Const DK_DISCRETE As Long = 6
Public Const DK_BERNOULLI As Long = 7
Public Const DK_BINOMIAL As Long = 8
Public Const DK_POISSON As Long = 9
Public Const DK_BETA As Long = 10

Public Type DistSpec
    Kind As Long
    P1 As Double
    P2 As Double
    P3 As Double
    Alpha As Double             ' PERT shape
    Beta As Double
    LBeta As Double             ' ln B(alpha, beta)
    Mu As Double                ' lognormal, of the underlying normal
    Sigma As Double
    DN As Long                  ' discrete: number of values
    DVal() As Double
    DCum() As Double            ' cumulative probability
End Type

' Turn a distribution's name (any case, common short forms) into its DK_ number; 0 = unknown.
Public Function Dist_Kind(ByVal nm As String) As Long
    Select Case LCase$(Trim$(nm))
        Case "normal", "norm": Dist_Kind = DK_NORMAL
        Case "lognormal", "logn": Dist_Kind = DK_LOGNORMAL
        Case "triangular", "tri", "triang": Dist_Kind = DK_TRIANGULAR
        Case "pert": Dist_Kind = DK_PERT
        Case "uniform", "uni": Dist_Kind = DK_UNIFORM
        Case "discrete", "disc", "custom": Dist_Kind = DK_DISCRETE
        Case "bernoulli", "bern": Dist_Kind = DK_BERNOULLI
        Case "binomial", "binom": Dist_Kind = DK_BINOMIAL
        Case "poisson", "pois": Dist_Kind = DK_POISSON
        Case "beta": Dist_Kind = DK_BETA
        Case Else: Dist_Kind = 0
    End Select
End Function

' The standard display name for a DK_ number.
Public Function Dist_Name(ByVal kind As Long) As String
    Select Case kind
        Case DK_NORMAL: Dist_Name = "Normal"
        Case DK_LOGNORMAL: Dist_Name = "Lognormal"
        Case DK_TRIANGULAR: Dist_Name = "Triangular"
        Case DK_PERT: Dist_Name = "PERT"
        Case DK_UNIFORM: Dist_Name = "Uniform"
        Case DK_DISCRETE: Dist_Name = "Discrete"
        Case DK_BERNOULLI: Dist_Name = "Bernoulli"
        Case DK_BINOMIAL: Dist_Name = "Binomial"
        Case DK_POISSON: Dist_Name = "Poisson"
        Case DK_BETA: Dist_Name = "Beta"
    End Select
End Function

' Check the parameters and fill in s.  Returns False and a plain-English reason in errMsg.
Public Function Dist_Build(ByVal nm As String, ByVal p1 As Double, ByVal p2 As Double, ByVal p3 As Double, _
                          ByVal extra As String, ByRef s As DistSpec, ByRef errMsg As String) As Boolean
    Dim k As Long, sig2 As Double, rng As Double
    errMsg = ""
    k = Dist_Kind(nm)
    s.Kind = k: s.P1 = p1: s.P2 = p2: s.P3 = p3
    Select Case k
        Case DK_NORMAL
            If p2 < 0 Then errMsg = "Normal needs a standard deviation of 0 or more."
        Case DK_LOGNORMAL
            If p1 <= 0 Or p2 <= 0 Then
                errMsg = "Lognormal needs a mean and standard deviation above 0."
            Else
                sig2 = Log(1 + (p2 * p2) / (p1 * p1))
                s.Sigma = Sqr(sig2)
                s.Mu = Log(p1) - sig2 / 2
            End If
        Case DK_TRIANGULAR, DK_PERT
            If Not (p1 <= p2 And p2 <= p3 And p1 < p3) Then
                errMsg = Dist_Name(k) & " needs min <= most likely <= max, and min below max."
            ElseIf k = DK_PERT Then
                rng = p3 - p1
                s.Alpha = 1 + 4 * (p2 - p1) / rng
                s.Beta = 1 + 4 * (p3 - p2) / rng
                s.LBeta = LogGamma(s.Alpha) + LogGamma(s.Beta) - LogGamma(s.Alpha + s.Beta)
            End If
        Case DK_UNIFORM
            If Not (p1 < p2) Then errMsg = "Uniform needs min below max."
        Case DK_DISCRETE
            If Not ParseDiscrete(extra, s, errMsg) Then
                If Len(errMsg) = 0 Then errMsg = "Discrete needs value:probability pairs, e.g. 10:0.2;20:0.8"
            End If
        Case DK_BERNOULLI
            If p1 < 0 Or p1 > 1 Then errMsg = "Bernoulli needs a probability between 0 and 1 (0.15 = 15%)."
        Case DK_BINOMIAL
            If p1 < 1 Or p1 > 1000000 Or Abs(p1 - Int(p1)) > 0.0000001 Then
                errMsg = "Binomial needs a whole number of trials from 1 to 1,000,000 (for attrition: the headcount)."
            ElseIf p2 < 0 Or p2 > 1 Then
                errMsg = "Binomial needs a probability between 0 and 1 (0.12 = 12%)."
            End If
        Case DK_POISSON
            If p1 <= 0 Or p1 > 1000000 Then errMsg = "Poisson needs an average count above 0 (and at most 1,000,000)."
        Case DK_BETA
            If p1 <= 0 Or p2 <= 0 Then
                errMsg = "Beta needs alpha and beta above 0."
            Else
                s.Alpha = p1: s.Beta = p2
                s.LBeta = LogGamma(p1) + LogGamma(p2) - LogGamma(p1 + p2)
            End If
        Case Else
            errMsg = "Unknown distribution '" & nm & "'."
    End Select
    Dist_Build = (Len(errMsg) = 0)
End Function

' Read 'value:probability;value:probability' into a cumulative table.  Probabilities must add to 1 (within
' 0.001) and be above 0.
Private Function ParseDiscrete(ByVal extra As String, ByRef s As DistSpec, ByRef errMsg As String) As Boolean
    Dim parts() As String, kv() As String, i As Long, n As Long, tot As Double, pr As Double
    extra = Trim$(extra)
    If Len(extra) = 0 Then Exit Function
    parts = Split(extra, ";")
    n = UBound(parts) + 1
    ReDim s.DVal(1 To n): ReDim s.DCum(1 To n)
    s.DN = n
    For i = 1 To n
        kv = Split(parts(i - 1), ":")
        If UBound(kv) <> 1 Then Exit Function
        If Not IsNumeric(Trim$(kv(0))) Or Not IsNumeric(Trim$(kv(1))) Then Exit Function
        s.DVal(i) = Val(Trim$(kv(0)))
        pr = Val(Trim$(kv(1)))
        If pr <= 0 Then errMsg = "Discrete probabilities must be above 0.": Exit Function
        tot = tot + pr
        s.DCum(i) = tot
    Next i
    If Abs(tot - 1) > 0.001 Then errMsg = "Discrete probabilities add to " & Format$(tot, "0.####") & ", not 1.": Exit Function
    For i = 1 To n
        s.DCum(i) = s.DCum(i) / tot
    Next i
    s.DCum(n) = 1
    ParseDiscrete = True
End Function

' Short text for tables: "mean 100, sd 10"
Public Function Dist_ParamText(ByRef s As DistSpec) As String
    Select Case s.Kind
        Case DK_NORMAL, DK_LOGNORMAL: Dist_ParamText = "mean " & s.P1 & ", sd " & s.P2
        Case DK_TRIANGULAR, DK_PERT: Dist_ParamText = "min " & s.P1 & ", likely " & s.P2 & ", max " & s.P3
        Case DK_UNIFORM: Dist_ParamText = "min " & s.P1 & ", max " & s.P2
        Case DK_DISCRETE: Dist_ParamText = s.DN & " values"
        Case DK_BERNOULLI: Dist_ParamText = "p " & s.P1
        Case DK_BINOMIAL: Dist_ParamText = "n " & s.P1 & ", p " & s.P2
        Case DK_POISSON: Dist_ParamText = "lambda " & s.P1
        Case DK_BETA: Dist_ParamText = "alpha " & s.P1 & ", beta " & s.P2
    End Select
End Function

' Sensible starting numbers for a distribution around a base value v (+/-10%)
Public Sub Dist_Defaults(ByVal kind As Long, ByVal v As Double, ByRef p1 As Double, ByRef p2 As Double, ByRef p3 As Double, ByRef extra As String)
    Dim d As Double
    d = Abs(v) * 0.1
    If d = 0 Then d = 1
    p1 = 0: p2 = 0: p3 = 0: extra = ""
    Select Case kind
        Case DK_NORMAL: p1 = v: p2 = d
        Case DK_LOGNORMAL
            If v > 0 Then p1 = v: p2 = v * 0.25 Else p1 = 1: p2 = 0.25
        Case DK_TRIANGULAR, DK_PERT: p1 = v - d: p2 = v: p3 = v + d
        Case DK_UNIFORM: p1 = v - d: p2 = v + d
        Case DK_BERNOULLI: p1 = 0.1
        Case DK_BINOMIAL: p1 = 100: p2 = 0.12
        Case DK_POISSON
            If Abs(v) >= 1 Then p1 = Abs(v) Else p1 = 5
        Case DK_BETA
            If v > 0 And v < 1 Then p1 = Round(v * 100, 2): p2 = Round((1 - v) * 100, 2) Else p1 = 12: p2 = 88
        Case DK_DISCRETE
            extra = Trim$(Str$(Round(v - d, 4))) & ":0.25;" & Trim$(Str$(Round(v, 4))) & ":0.5;" & Trim$(Str$(Round(v + d, 4))) & ":0.25"
    End Select
End Sub

' The draw for uniform u (0 < u < 1)
Public Function Dist_Inv(ByRef s As DistSpec, ByVal u As Double) As Double
    Dim fc As Double, i As Long
    Select Case s.Kind
        ' Draw = mean + sd * (standard normal score of u).
        Case DK_NORMAL
            Dist_Inv = s.P1 + s.P2 * NormSInv(u)
        Case DK_LOGNORMAL
            ' exp of a normal draw; Mu / Sigma were worked out from the mean and sd in Dist_Build
            Dist_Inv = Exp(s.Mu + s.Sigma * NormSInv(u))
        Case DK_TRIANGULAR
            ' fc = how far along the range the peak sits; below it use the rising side of the triangle, above it the falling side
            fc = (s.P2 - s.P1) / (s.P3 - s.P1)
            If u < fc Then
                Dist_Inv = s.P1 + Sqr(u * (s.P3 - s.P1) * (s.P2 - s.P1))
            Else
                Dist_Inv = s.P3 - Sqr((1 - u) * (s.P3 - s.P1) * (s.P3 - s.P2))
            End If
        Case DK_PERT
            ' PERT is a scaled Beta distribution (alpha / beta set up in Dist_Build)
            Dist_Inv = s.P1 + (s.P3 - s.P1) * BetaInv(u, s.Alpha, s.Beta, s.LBeta)
        Case DK_UNIFORM
            Dist_Inv = s.P1 + u * (s.P2 - s.P1)
        Case DK_DISCRETE
            ' walk the cumulative table until it passes u
            For i = 1 To s.DN - 1
                If u <= s.DCum(i) Then Dist_Inv = s.DVal(i): Exit Function
            Next i
            Dist_Inv = s.DVal(s.DN)
        Case DK_BERNOULLI
            ' 1 for the top p slice of 0..1, else 0 (so a higher u always means a higher or equal draw)
            If u > 1 - s.P1 Then Dist_Inv = 1 Else Dist_Inv = 0
        Case DK_BINOMIAL
            Dist_Inv = BinomInv(u, s.P1, s.P2)
        Case DK_POISSON
            Dist_Inv = PoisInv(u, s.P1)
        Case DK_BETA
            Dist_Inv = BetaInv(u, s.Alpha, s.Beta, s.LBeta)
    End Select
End Function

'------------------------------------------------------------------------------
' Standard normal inverse CDF (Acklam's rational approximation, relative error ~1e-9)
'------------------------------------------------------------------------------
Public Function NormSInv(ByVal p As Double) As Double
    Const A1 As Double = -39.6968302866538
    Const A2 As Double = 220.946098424521
    Const A3 As Double = -275.928510446969
    Const A4 As Double = 138.357751867269
    Const A5 As Double = -30.6647980661472
    Const A6 As Double = 2.50662827745924
    Const B1 As Double = -54.4760987982241
    Const B2 As Double = 161.585836858041
    Const B3 As Double = -155.698979859887
    Const B4 As Double = 66.8013118877197
    Const B5 As Double = -13.2806815528857
    Const C1 As Double = -0.00778489400243029
    Const C2 As Double = -0.322396458041136
    Const C3 As Double = -2.40075827716184
    Const C4 As Double = -2.54973253934373
    Const C5 As Double = 4.37466414146497
    Const C6 As Double = 2.93816398269878
    Const D1 As Double = 0.00778469570904146
    Const D2 As Double = 0.32246712907004
    Const D3 As Double = 2.445134137143
    Const D4 As Double = 3.75440866190742
    Const PLOW As Double = 0.02425
    Dim q As Double, r As Double
    If p <= 0 Then p = 1E-300
    If p >= 1 Then p = 1 - 1E-16
    If p < PLOW Then
        q = Sqr(-2 * Log(p))
        NormSInv = (((((C1 * q + C2) * q + C3) * q + C4) * q + C5) * q + C6) / ((((D1 * q + D2) * q + D3) * q + D4) * q + 1)
    ElseIf p <= 1 - PLOW Then
        q = p - 0.5
        r = q * q
        NormSInv = (((((A1 * r + A2) * r + A3) * r + A4) * r + A5) * r + A6) * q / (((((B1 * r + B2) * r + B3) * r + B4) * r + B5) * r + 1)
    Else
        q = Sqr(-2 * Log(1 - p))
        NormSInv = -(((((C1 * q + C2) * q + C3) * q + C4) * q + C5) * q + C6) / ((((D1 * q + D2) * q + D3) * q + D4) * q + 1)
    End If
End Function

'------------------------------------------------------------------------------
' Beta distribution helpers (for PERT)
'------------------------------------------------------------------------------
Public Function LogGamma(ByVal x As Double) As Double       ' Lanczos
    Dim c As Variant, a As Double, t As Double, i As Long
    c = Array(0.99999999999981, 676.520368121885, -1259.1392167224, 771.323428777653, _
              -176.615029162141, 12.5073432786869, -0.13857109526572, 0.00000998436957801957, 0.000000150563273514931)
    If x < 0.5 Then
        LogGamma = Log(3.14159265358979 / Abs(Sin(3.14159265358979 * x))) - LogGamma(1 - x)
        Exit Function
    End If
    x = x - 1
    a = c(0)
    t = x + 7.5
    For i = 1 To 8
        a = a + c(i) / (x + i)
    Next i
    LogGamma = 0.5 * Log(2 * 3.14159265358979) + (x + 0.5) * Log(t) - t + Log(a)
End Function

' Continued fraction for the incomplete beta (modified Lentz)
Private Function BetaCF(ByVal x As Double, ByVal a As Double, ByVal b As Double) As Double
    Const TINY As Double = 1E-300
    Dim m As Long, m2 As Long, aa As Double, c As Double, d As Double, del As Double, h As Double
    Dim qab As Double, qap As Double, qam As Double
    qab = a + b: qap = a + 1: qam = a - 1
    c = 1
    d = 1 - qab * x / qap
    If Abs(d) < TINY Then d = TINY
    d = 1 / d
    h = d
    For m = 1 To 3000
        m2 = 2 * m
        aa = m * (b - m) * x / ((qam + m2) * (a + m2))
        d = 1 + aa * d: If Abs(d) < TINY Then d = TINY
        c = 1 + aa / c: If Abs(c) < TINY Then c = TINY
        d = 1 / d
        h = h * d * c
        aa = -(a + m) * (qab + m) * x / ((a + m2) * (qap + m2))
        d = 1 + aa * d: If Abs(d) < TINY Then d = TINY
        c = 1 + aa / c: If Abs(c) < TINY Then c = TINY
        d = 1 / d
        del = d * c
        h = h * del
        If Abs(del - 1) < 0.00000000000003 Then Exit For
    Next m
    BetaCF = h
End Function

' Regularized incomplete beta I_x(a, b)
Public Function BetaCdf(ByVal x As Double, ByVal a As Double, ByVal b As Double, ByVal lbeta As Double) As Double
    Dim bt As Double
    If x <= 0 Then BetaCdf = 0: Exit Function
    If x >= 1 Then BetaCdf = 1: Exit Function
    bt = Exp(a * Log(x) + b * Log(1 - x) - lbeta)
    If x < (a + 1) / (a + b + 2) Then
        BetaCdf = bt * BetaCF(x, a, b) / a
    Else
        BetaCdf = 1 - bt * BetaCF(1 - x, b, a) / b
    End If
End Function

' Beta inverse CDF: safeguarded Newton (falls back to bisection)
Public Function BetaInv(ByVal u As Double, ByVal a As Double, ByVal b As Double, ByVal lbeta As Double) As Double
    Dim x As Double, lo As Double, hi As Double, f As Double, pdf As Double, xn As Double, i As Long
    lo = 0: hi = 1
    x = a / (a + b)
    For i = 1 To 60
        f = BetaCdf(x, a, b, lbeta) - u
        If f > 0 Then hi = x Else lo = x
        pdf = Exp((a - 1) * Log(x) + (b - 1) * Log(1 - x) - lbeta)
        If pdf > 0 Then xn = x - f / pdf Else xn = lo - 1
        If xn <= lo Or xn >= hi Then xn = (lo + hi) / 2
        If Abs(xn - x) < 0.000000000000001 Then x = xn: Exit For
        x = xn
    Next i
    BetaInv = x
End Function

'------------------------------------------------------------------------------
' Count distributions by inverse CDF (smallest k whose cumulative probability >= u)
'------------------------------------------------------------------------------
' P(X <= k) for Binomial(n, p) = 1 - I_p(k+1, n-k)
Public Function BinomCdf(ByVal k As Double, ByVal n As Double, ByVal p As Double) As Double
    If k >= n Then BinomCdf = 1: Exit Function
    If k < 0 Then BinomCdf = 0: Exit Function
    If p <= 0 Then BinomCdf = 1: Exit Function
    If p >= 1 Then BinomCdf = 0: Exit Function
    BinomCdf = 1 - BetaCdf(p, k + 1, n - k, LogGamma(k + 1) + LogGamma(n - k) - LogGamma(n + 1))
End Function

' Binomial draw by inverse CDF: binary search for the smallest k whose cumulative probability reaches u. 
' Exact, and fast because each step is one incomplete-beta evaluation.
Public Function BinomInv(ByVal u As Double, ByVal n As Double, ByVal p As Double) As Double
    Dim lo As Double, hi As Double, mid As Double
    If p <= 0 Then BinomInv = 0: Exit Function
    If p >= 1 Then BinomInv = n: Exit Function
    lo = 0: hi = n
    Do While lo < hi
        mid = Int((lo + hi) / 2)
        If BinomCdf(mid, n, p) >= u Then hi = mid Else lo = mid + 1
    Loop
    BinomInv = lo
End Function

' Regularized upper incomplete gamma Q(a, x) (series below a+1, continued fraction above)
Public Function GammaQ(ByVal a As Double, ByVal x As Double) As Double
    Dim ap As Double, sm As Double, del As Double, n As Long, lg As Double
    Dim b As Double, c As Double, d As Double, h As Double, an As Double
    If x <= 0 Then GammaQ = 1: Exit Function
    lg = LogGamma(a)
    If x < a + 1 Then
        ap = a: del = 1 / a: sm = del
        For n = 1 To 20000
            ap = ap + 1: del = del * x / ap: sm = sm + del
            If Abs(del) < Abs(sm) * 0.00000000000001 Then Exit For
        Next n
        GammaQ = 1 - sm * Exp(-x + a * Log(x) - lg)
    Else
        b = x + 1 - a: c = 1 / 1E-300: d = 1 / b: h = d
        For n = 1 To 20000
            an = -n * (n - a): b = b + 2
            d = an * d + b: If Abs(d) < 1E-300 Then d = 1E-300
            c = b + an / c: If Abs(c) < 1E-300 Then c = 1E-300
            d = 1 / d: del = d * c: h = h * del
            If Abs(del - 1) < 0.00000000000001 Then Exit For
        Next n
        GammaQ = Exp(-x + a * Log(x) - lg) * h
    End If
End Function

' P(X <= k) for Poisson(lambda) = Q(k+1, lambda)
Public Function PoisCdf(ByVal k As Double, ByVal lambda As Double) As Double
    If k < 0 Then PoisCdf = 0: Exit Function
    PoisCdf = GammaQ(k + 1, lambda)
End Function

' Poisson draw by inverse CDF: widen an upper bound until it covers u, then binary search for the smallest k.
Public Function PoisInv(ByVal u As Double, ByVal lambda As Double) As Double
    Dim lo As Double, hi As Double, mid As Double
    lo = 0: hi = lambda + 12 * Sqr(lambda) + 30
    Do While PoisCdf(hi, lambda) < u And hi < 100000000#
        hi = hi * 2
    Loop
    Do While lo < hi
        mid = Int((lo + hi) / 2)
        If PoisCdf(mid, lambda) >= u Then hi = mid Else lo = mid + 1
    Loop
    PoisInv = lo
End Function

'------------------------------------------------------------------------------
' Standard normal CDF (Hart's double-precision algorithm as published by West, 2005; about 1e-15)
'------------------------------------------------------------------------------
Public Function NormCdf(ByVal x As Double) As Double
    Dim xa As Double, e As Double, b As Double, c As Double
    xa = Abs(x)
    If xa > 37 Then
        c = 0
    Else
        e = Exp(-xa * xa / 2)
        If xa < 7.07106781186547 Then
            b = 0.0352624965998911 * xa + 0.700383064443688
            b = b * xa + 6.37396220353165
            b = b * xa + 33.912866078383
            b = b * xa + 112.079291497871
            b = b * xa + 221.213596169931
            b = b * xa + 220.206867912376
            c = e * b
            b = 0.0883883476483184 * xa + 1.75566716318264
            b = b * xa + 16.064177579207
            b = b * xa + 86.7807322029461
            b = b * xa + 296.564248779674
            b = b * xa + 637.333633378831
            b = b * xa + 793.826512519948
            b = b * xa + 440.413735824752
            c = c / b
        Else
            b = xa + 0.65
            b = xa + 4 / b
            b = xa + 3 / b
            b = xa + 2 / b
            b = xa + 1 / b
            c = e / b / 2.506628274631
        End If
    End If
    If x > 0 Then c = 1 - c
    NormCdf = c
End Function
