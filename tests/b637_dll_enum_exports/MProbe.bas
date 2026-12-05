Attribute VB_Name = "MProbe"
Option Explicit

' 第397格: Public Enum in a standard module is exposed by VB6's ActiveX DLL TypeLib too.
Public Enum ProbeFlags
    pfA = 1
    pfB = 4
End Enum

Private Enum HiddenFlags
    hfX = 1
End Enum

' 第402格 (真 VB6 实测): 标准模块里的裸 Enum 默认 Private, 不得进库。
Enum BareHidden
    bhA = 1
End Enum

Public Function Flag() As Long
    Flag = pfB
End Function
