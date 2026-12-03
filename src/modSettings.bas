Attribute VB_Name = "modSettings"
Option Explicit

'==============================================================================
' Module: modSettings
' Purpose:
'   Per-user settings in %APPDATA%\ILLSim\settings.ini (plain text, [Section] / Key=Value).
'   Nothing is stored inside the add-in.  Tests point SetSettingsRoot at a temp folder.
'   Keys (all in [General]):  Iterations=5000   Seed=12345   SeedMode=Fixed|Random   ShowMarkers=1|0   Sampling=Simple|LHS   ResultsTarget=New|This
'==============================================================================

Public Const ILLSIM_VERSION As String = "dev"

Public Const DEFAULT_ITERATIONS As Long = 5000
Public Const DEFAULT_SEED As Double = 12345
Public Const MAX_ITERATIONS As Long = 1000000

Private mRoot As String

' Point settings at another folder (the tests do this so they never touch your real settings).
Public Sub SetSettingsRoot(ByVal path As String)
    mRoot = path
End Sub

' Folder holding settings.ini; defaults to %APPDATA%\ILLSim.
Public Function SettingsRoot() As String
    If Len(mRoot) = 0 Then mRoot = Environ$("APPDATA") & "\ILLSim"
    SettingsRoot = mRoot
End Function

' Full path of settings.ini.
Private Function IniPath() As String
    IniPath = SettingsRoot() & "\settings.ini"
End Function

' The whole ini file as text ('' when there is none yet).
Private Function ReadAll() As String
    Dim f As Integer, p As String
    p = IniPath()
    If Len(Dir$(p)) = 0 Then Exit Function
    f = FreeFile
    Open p For Input As #f
    If LOF(f) > 0 Then ReadAll = Input$(LOF(f), #f)
    Close #f
End Function

' Read one setting by name, or the default when it is missing.
Public Function GetSetting(ByVal key As String, ByVal dflt As String) As String
    Dim lines() As String, i As Long, ln As String, p As Long
    GetSetting = dflt
    lines = Split(Replace(ReadAll(), vbCrLf, vbLf), vbLf)
    For i = 0 To UBound(lines)
        ln = Trim$(lines(i))
        p = InStr(ln, "=")
        If p > 1 Then
            If LCase$(Trim$(Left$(ln, p - 1))) = LCase$(key) Then GetSetting = Trim$(Mid$(ln, p + 1)): Exit Function
        End If
    Next i
End Function

' Write one setting: rewrite the file, replacing that key or adding it at the end.
Public Sub SaveSetting(ByVal key As String, ByVal value As String)
    Dim lines() As String, out As String, i As Long, ln As String, p As Long, done As Boolean, f As Integer
    If Len(Dir$(SettingsRoot(), vbDirectory)) = 0 Then MkDir SettingsRoot()
    lines = Split(Replace(ReadAll(), vbCrLf, vbLf), vbLf)
    out = "[General]" & vbCrLf
    For i = 0 To UBound(lines)
        ln = Trim$(lines(i))
        If Len(ln) > 0 And ln <> "[General]" Then
            p = InStr(ln, "=")
            If p > 1 And LCase$(Trim$(Left$(ln, p - 1))) = LCase$(key) Then
                out = out & key & "=" & value & vbCrLf: done = True
            Else
                out = out & ln & vbCrLf
            End If
        End If
    Next i
    If Not done Then out = out & key & "=" & value & vbCrLf
    f = FreeFile
    Open IniPath() For Output As #f
    Print #f, out;
    Close #f
End Sub

' Saved iteration count, forced into a sensible range.
Public Function Set_Iterations() As Long
    Dim n As Long
    n = CLng(Val(GetSetting("Iterations", CStr(DEFAULT_ITERATIONS))))
    If n < 2 Or n > MAX_ITERATIONS Then n = DEFAULT_ITERATIONS
    Set_Iterations = n
End Function

' Saved seed (a whole number from 0 to 4,294,967,295).
Public Function Set_Seed() As Double
    Dim s As Double
    s = Val(GetSetting("Seed", CStr(DEFAULT_SEED)))
    If s < 0 Or s > 4294967295# Then s = DEFAULT_SEED
    Set_Seed = Int(s)
End Function

' True when runs should repeat exactly (the default); False picks a new seed every run.
Public Function Set_SeedIsFixed() As Boolean
    Set_SeedIsFixed = (LCase$(GetSetting("SeedMode", "Fixed")) <> "random")
End Function

' Purple / green fill markers on input / output cells (conditional formats, so the user's own formatting is untouched)
Public Function Set_ShowMarkers() As Boolean
    Set_ShowMarkers = (GetSetting("ShowMarkers", "1") <> "0")
End Function

' True when results should be added to the model workbook instead of a new workbook
Public Function Set_ResultsHere() As Boolean
    Set_ResultsHere = (LCase$(GetSetting("ResultsTarget", "New")) = "this")
End Function

' "LHS" (Latin Hypercube) or "Simple"
Public Function Set_Sampling() As String
    If UCase$(GetSetting("Sampling", "Simple")) = "LHS" Then Set_Sampling = "LHS" Else Set_Sampling = "Simple"
End Function
