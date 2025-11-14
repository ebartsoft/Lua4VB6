VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Class1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'================================================
' Class_Initialize
'================================================
Private Sub Class_Initialize()
    Debug.Print "Class_Initialize::0x" & Hex(ObjPtr(Me))
End Sub

'================================================
' Class_Terminate
'================================================
Private Sub Class_Terminate()
    Debug.Print "Class_Terminate::0x" & Hex(ObjPtr(Me))
End Sub

'================================================
' Hello
'================================================
Public Sub Hello(ByVal pState As Long)
    Debug.Print Ptr2Str(lua_tolstring(pState, -1, 0)) & " from VB6"
End Sub
