VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CProbe"
Option Explicit

' 第397格: class-level Public Enum must land in the DLL TypeLib as TKIND_ENUM
' (VB6 Object Browser shows it next to the coclasses). Private ones must stay out.
Public Enum ProbeMode
    pmFirst = 1
    pmSecond
    pmThird
End Enum

Private Enum ProbeHidden
    phSecret = 7
End Enum

Public Function Mode() As Long
    Mode = pmSecond
End Function
