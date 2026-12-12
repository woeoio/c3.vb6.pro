Attribute VB_Name = "Mod790"
Option Explicit

' 判据都在 Uc790.ctl 里 (Declare 必须写在**调用它的那个模块**: 跨模块的 Private
' Declare 看不见, 而看不见原型时发码是隐式 int —— ImageList_Create 的返回值会被
' 截成 32 位, 见 Uc790.ctl 头注释)。
Sub Main()
    Dim n As Long
    XF790.Show
    Debug.Print "B790-TYPE=" & CStr(XF790.PicType())
    Debug.Print "B790-HANDLE=" & CStr(XF790.PicHandleNonZero())
    Debug.Print "B790-IML=" & CStr(XF790.IconToImageList())
    n = XF790.TransparentPixels()
    Debug.Print "B790-TRANSP-RAW=" & CStr(n)
    If n > 0 And n < 256 Then
        Debug.Print "B790-TRANSP=ok"
    Else
        Debug.Print "B790-TRANSP=bad"
    End If
    Debug.Print "B790-DONE"
    Unload XF790
End Sub
