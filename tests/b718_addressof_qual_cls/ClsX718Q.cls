VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "ClsX718Q"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' b718 跨模块限定档的引用方: 类模块里写 AddressOf Mod.Proc。
Private Declare Function EnumWindows Lib "user32" (ByVal lpEnumFunc As LongPtr, ByVal lParam As LongPtr) As Long

Public Sub UseQualified()
    EnumWindows AddressOf ModX718Q.CbQual, 0
End Sub

Public Sub UseQualifiedSub()
    EnumWindows AddressOf ModX718Q.SbQual, 0
End Sub