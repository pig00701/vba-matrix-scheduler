VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cFormControlHandler"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==============================================================================
' Class: cFormControlHandler
' Description: WithEvents dynamic CommandButton dispatcher for pure-text
'              UserForms created without .frx binary designers.
' ==============================================================================

Public WithEvents Btn As MSForms.CommandButton
Private mHost As Object
Private mActionKey As String

Public Sub Init(ByVal HostForm As Object, ByVal ButtonCtrl As Object, ByVal ActionKey As String)
    Set mHost = HostForm
    Set Btn = ButtonCtrl
    mActionKey = ActionKey
End Sub

Private Sub Btn_Click()
    On Error Resume Next
    If Not mHost Is Nothing Then
        mHost.ExecuteAction mActionKey
    End If
    On Error GoTo 0
End Sub
