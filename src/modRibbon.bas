Attribute VB_Name = "modRibbon"
Option Explicit

'==============================================================================
' Module: modRibbon
' Purpose:  Callbacks for the ILLSim ribbon tab (src\ribbon.xml).
'   Buttons carry the command in their tag; SimRib_Action runs it via SimCmd.
'   The Iterations box reads and saves the Iterations setting.
'==============================================================================

Private Rib As IRibbonUI

' Excel calls this when the ribbon loads; keep the handle so we can refresh controls later.
Public Sub SimRib_OnLoad(ribbon As IRibbonUI)
    Set Rib = ribbon
End Sub

' Every ribbon button lands here; its tag in ribbon.xml says which command to run.
Public Sub SimRib_Action(control As IRibbonControl)
    SimCmd control.Tag
End Sub

' Fill the Iterations box with the saved setting.
Public Sub SimRib_GetIter(control As IRibbonControl, ByRef text)
    text = Format$(Set_Iterations(), "#,##0")
End Sub

' The user typed in the Iterations box.  Accept a whole number from 2 up to the maximum; otherwise explain and
' put the old value back.
Public Sub SimRib_SetIter(control As IRibbonControl, text As String)
    Dim n As Double, t As String
    t = Replace(Replace(Trim$(text), ",", ""), " ", "")
    If IsNumeric(t) Then n = Int(Val(t)) Else n = 0
    If n < 2 Or n > MAX_ITERATIONS Then
        MsgBox "Iterations must be a whole number from 2 to " & Format$(MAX_ITERATIONS, "#,##0") & ".", vbExclamation, "ILLSim"
    Else
        SaveSetting "Iterations", CStr(n)
    End If
    If Not Rib Is Nothing Then Rib.InvalidateControl "edtIter"
End Sub

' Toggle buttons and tick boxes run the same command path as buttons.
Public Sub SimRib_Toggle(control As IRibbonControl, pressed As Boolean)
    SimCmd control.Tag
End Sub

' Tell the Markers button whether it should look pressed.
Public Sub SimRib_Pressed(control As IRibbonControl, ByRef returnedVal)
    returnedVal = Set_ShowMarkers()
End Sub

' Tell the Latin Hypercube tick box whether it should be ticked.
Public Sub SimRib_PressedLhs(control As IRibbonControl, ByRef returnedVal)
    returnedVal = (Set_Sampling() = "LHS")
End Sub

' Ask Excel to redraw one ribbon control (after a setting changed elsewhere).
Public Sub SimRib_Invalidate(ByVal id As String)
    On Error Resume Next
    If Not Rib Is Nothing Then Rib.InvalidateControl id
End Sub

' True once the ribbon has loaded (test hook).
Public Function RibbonLoaded() As Boolean                 ' test hook
    RibbonLoaded = Not Rib Is Nothing
End Function

' Switch Excel to the ILLSim tab (used for screenshots).
Public Sub ShowRibbonTab()                                ' test hook (screenshots)
    On Error Resume Next
    Rib.ActivateTab "tabILLSim"
End Sub
