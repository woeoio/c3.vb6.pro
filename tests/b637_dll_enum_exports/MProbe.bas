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

Public Function Flag() As Long
    Flag = pfB
End Function
