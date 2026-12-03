VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsUiEvents"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'==============================================================================
' Class: clsUiEvents
' Purpose:
'   ILLSim's windows build their controls in code. VBA only delivers events
'   from such controls through a WithEvents variable, so each control gets one
'   of these wrappers. Every event is forwarded to the window with the
'   control's Id, and the window decides what to do (its OnUi routine).
'==============================================================================

Public Owner As Object                      ' the form instance
Public Id As String                         ' e.g. "btnOk", "cboDist"

Public WithEvents Lbl As MSForms.Label      ' flat buttons
Attribute Lbl.VB_VarHelpID = -1
Public WithEvents Lst As MSForms.ListBox
Attribute Lst.VB_VarHelpID = -1
Public WithEvents Cbo As MSForms.ComboBox
Attribute Cbo.VB_VarHelpID = -1
Public WithEvents Txt As MSForms.TextBox
Attribute Txt.VB_VarHelpID = -1
Public WithEvents Chk As MSForms.CheckBox
Attribute Chk.VB_VarHelpID = -1

' A flat label used as a button was clicked.  Tell the window which control it was.
Private Sub Lbl_Click()
    Owner.OnUi Id, "Click"
End Sub

' A list row was clicked.
Private Sub Lst_Click()
    Owner.OnUi Id, "Click"
End Sub

' A list row was double-clicked (the Manager uses this to open Edit).
Private Sub Lst_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Owner.OnUi Id, "DblClick"
End Sub

' The drop-down choice changed.
Private Sub Cbo_Change()
    Owner.OnUi Id, "Change"
End Sub

' Text was typed in a box (the window re-reads its fields and refreshes its preview).
Private Sub Txt_Change()
    Owner.OnUi Id, "Change"
End Sub

' A tick box was ticked or unticked.
Private Sub Chk_Click()
    Owner.OnUi Id, "Click"
End Sub
