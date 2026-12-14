Attribute VB_Name = "ModX718Q"
Option Explicit

' b718 (其二): **跨模块限定**的 AddressOf —— 引用方在类模块里。
' PhotoDemon 现场同形: pdVisualThemes.cls:998
'   EnumChildWindows(hWnd, AddressOf VBHacks.StandInEnumChildWndProc, ObjPtr(Me))
' 解析器 parseAddressOfExpr 只吃一个名字 token ⇒ `Mod.Proc` 被拆成
' AddressOfExpr("Mod") + MemberAccessExpr("Proc"); 旧收集器只读 funcName ⇒ 拿到
' 模块名 ⇒ addressOfCallback 从不置位 ⇒ 交出裸 cdecl 本体给 stdcall 回调位。
' ⚠ 只有 x86 可观测 (x64 单一约定)。

Private Declare Function EnumWindows Lib "user32" (ByVal lpEnumFunc As LongPtr, ByVal lParam As LongPtr) As Long

Public hitQual As Long
Public hitQualSub As Long

' 被 .cls 跨模块限定取址的 Function
Public Function CbQual(ByVal h As LongPtr, ByVal l As LongPtr) As Long
    hitQual = hitQual + 1
    CbQual = 1
End Function

' 同上, Sub 那条腿
Public Sub SbQual(ByVal h As LongPtr, ByVal l As LongPtr)
    hitQualSub = hitQualSub + 1
End Sub

Sub Main()
    Debug.Print "B718Q-A=start"
    Dim c As ClsX718Q
    Set c = New ClsX718Q
    c.UseQualified
    Debug.Print "B718Q-QUAL=" & CStr(hitQual > 0)
    c.UseQualifiedSub
    Debug.Print "B718Q-QUALSUB=" & CStr(hitQualSub > 0)
    Debug.Print "B718Q-DONE"
End Sub