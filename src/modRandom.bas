Attribute VB_Name = "modRandom"
Option Explicit

'==============================================================================
' Module: modRandom
' Purpose:
'   Mersenne Twister MT19937 (the generator behind Python, R, NumPy...).
'   VBA's own Rnd repeats after ~16.7M values and is low quality, so ILLSim
'   brings its own.  Seeded runs are exactly reproducible.
'
'   VBA has no unsigned 32-bit type.  Words are held as signed Longs (the
'   same 32 bits); ShR / ShL / Mul32 do unsigned shifts and multiplication.
'   Known answer: MT_Seed 5489 then MT_U32D = 3499211612.
'==============================================================================

Private Const NN As Long = 624
Private Const MM As Long = 397

Private mt(0 To 623) As Long
Private mti As Long
Private P2(0 To 30) As Long
Private ready As Boolean

' Fill the table of powers of two once.  VBA has no unsigned 32-bit type, so the shift helpers use these
' instead of bit-shift operators.
Private Sub InitPow2()
    Dim i As Long
    P2(0) = 1
    For i = 1 To 30
        P2(i) = P2(i - 1) * 2
    Next i
End Sub

' d (any whole Double) wrapped to 32 bits, returned as a signed Long
Private Function WrapToLong(ByVal d As Double) As Long
    d = d - Int(d / 4294967296#) * 4294967296#            ' 0 .. 2^32-1
    If d >= 2147483648# Then d = d - 4294967296#
    WrapToLong = CLng(d)
End Function

' unsigned shift right (n = 1..31)
Private Function ShR(ByVal x As Long, ByVal n As Long) As Long
    If x >= 0 Then
        ShR = x \ P2(n)
    Else
        ShR = ((x And &H7FFFFFFF) \ P2(n)) Or P2(31 - n)
    End If
End Function

' shift left (n = 1..30), bits shifted out are dropped
Private Function ShL(ByVal x As Long, ByVal n As Long) As Long
    Dim r As Long
    r = (x And (P2(31 - n) - 1)) * P2(n)
    If (x And P2(31 - n)) <> 0 Then r = r Or &H80000000
    ShL = r
End Function

' a * b modulo 2^32
Private Function Mul32(ByVal a As Long, ByVal b As Long) As Long
    Dim al As Double, ah As Double, bl As Double, bh As Double, mid As Double
    al = CDbl(a And &HFFFF&)
    ah = CDbl(ShR(a, 16))
    bl = CDbl(b And &HFFFF&)
    bh = CDbl(ShR(b, 16))
    mid = ah * bl + al * bh
    mid = mid - Int(mid / 65536#) * 65536#
    Mul32 = WrapToLong(al * bl + mid * 65536#)
End Function

'------------------------------------------------------------------------------
' Seed the generator (any whole number 0 .. 4,294,967,295)
'------------------------------------------------------------------------------
Public Sub MT_Seed(ByVal seed As Double)
    Dim prev As Long
    If Not ready Then InitPow2: ready = True
    mt(0) = WrapToLong(seed)
    For mti = 1 To NN - 1
        prev = mt(mti - 1)
        mt(mti) = WrapToLong(CDbl(Mul32(&H6C078965, prev Xor ShR(prev, 30))) + CDbl(mti))
    Next mti
    mti = NN
End Sub

' Regenerate all 624 numbers of the Mersenne Twister state (the 'twist' step of the algorithm).  Called
' whenever the state is used up.
Private Sub Twist()
    Dim kk As Long, y As Long, v As Long
    For kk = 0 To NN - 1
        y = (mt(kk) And &H80000000) Or (mt((kk + 1) Mod NN) And &H7FFFFFFF)
        v = mt((kk + MM) Mod NN) Xor ShR(y, 1)
        If (y And 1) <> 0 Then v = v Xor &H9908B0DF
        mt(kk) = v
    Next kk
    mti = 0
End Sub

' Next 32 random bits (signed representation)
Public Function MT_U32() As Long
    Dim y As Long
    If mti >= NN Then
        If Not ready Then MT_Seed 5489
        Twist
    End If
    y = mt(mti)
    mti = mti + 1
    y = y Xor ShR(y, 11)
    y = y Xor (ShL(y, 7) And &H9D2C5680)
    y = y Xor (ShL(y, 15) And &HEFC60000)
    y = y Xor ShR(y, 18)
    MT_U32 = y
End Function

' Same 32 bits as an unsigned number 0 .. 4,294,967,295 (for tests)
Public Function MT_U32D() As Double
    Dim y As Long
    y = MT_U32()
    If y < 0 Then MT_U32D = CDbl(y) + 4294967296# Else MT_U32D = CDbl(y)
End Function

' Uniform random number strictly between 0 and 1 (53-bit resolution)
Public Function MT_Double() As Double
    Dim a As Long, b As Long, r As Double
    a = ShR(MT_U32(), 5)
    b = ShR(MT_U32(), 6)
    r = (CDbl(a) * 67108864# + CDbl(b)) / 9007199254740992#
    If r <= 0 Then r = 1# / 9007199254740992#
    MT_Double = r
End Function
