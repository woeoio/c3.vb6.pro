VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ClsBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private mObject As Object
Public Property Get Object() As Object
    Set Object = mObject
End Property
Public Property Set Object(ByVal v As Object)
    Set mObject = v
End Property
