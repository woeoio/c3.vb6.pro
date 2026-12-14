Attribute VB_Name = "Mod688"
Option Explicit
' 账 §56.68 夹具: PhotoDemon `OS.IsProgramCompiled() = (App.LogMode = 1)` 那一形。
'   VB6/MSDN: App.LogMode 在 IDE 里恒为 0 (vbLogAuto); 编译成独立 EXE 后交回工程
'   属性那一档, 默认 1 (vbLogOff). 本仓此前硬编码 0 ⇒ PD 全程按 IDE 分支跑
'   (Form_Resize 里的 `Message "Window size: ..."`), 冒烟起窗即崩。
' 判据走 If 分支 (与 PD 用法同形), 不依赖 CStr(Boolean) 的文本形态。

Private Function IsProgramCompiled() As Boolean
    IsProgramCompiled = (App.LogMode = 1)
End Function

Sub Main()
    Debug.Print "B688-LOGMODE=" & CStr(App.LogMode)

    If IsProgramCompiled() Then
        Debug.Print "B688-COMPILED=1"
    Else
        Debug.Print "B688-COMPILED=0"
    End If

    ' VBFlexGridDemo VisualStyles.bas:205 的口径 —— 独立 EXE 里 `App.LogMode <> 0` 为真
    If (App.LogMode <> 0) Then
        Debug.Print "B688-NONZERO=1"
    Else
        Debug.Print "B688-NONZERO=0"
    End If

    Debug.Print "B688-DONE"
End Sub
