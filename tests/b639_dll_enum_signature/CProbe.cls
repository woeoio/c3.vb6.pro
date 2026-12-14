VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CProbe"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

' 第399格: 枚举参与方法签名必须保真 (VT_USERDEFINED + hreftype)。
Public Function EchoState(ByVal s As EState) As EState
    EchoState = s
End Function

Public Property Get CurrentState() As EState
    CurrentState = stIdle
End Property
