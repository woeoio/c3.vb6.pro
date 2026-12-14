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

' 第400格 (真 VB6 口径): 标准模块的 Public Enum 只有被暴露类公开面引用到才进类型库。
' ProbeFlags 在这里被公开返回一次, 与 archive\vbman\VBMAN.dll 的实证口径一致。
Public Function Flags() As ProbeFlags
    Flags = pfB
End Function
