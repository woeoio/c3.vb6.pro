Option Explicit

' b986/b987: VBRUN type library enums (C:\Windows\SysWOW64\msvbvm60.dll TYPELIB resource #3).
' Exercises the newly registered enum symbols + 236 missing bare constants.
' Qualified Enum.Member uses the per-enum value map. Since b987 the bare constants also
' carry the typelib values (V986-bare2), except bare vbCancel which stays 2: in VB6 the
' bare name resolves to VBA.VbMsgBoxResult.vbCancel=2, while VBRUN.DragConstants.vbCancel=0
' is reachable only as DragConstants.vbCancel / VBRUN.DragConstants.vbCancel.
Sub Main()
    Debug.Print "V986-bare=" & CStr(vbPaletteModeCustom) & "," & CStr(vbAsyncReadGetFromCacheIfNetFail) & "," & CStr(vbSrcCopy) & "," & CStr(vbMenuAccelCtrlA) & "," & CStr(vbLogThreadID)
    Debug.Print "V986-bare2=" & CStr(vbAsyncReadForceUpdate) & "," & CStr(vbWindowText) & "," & CStr(vbFixedToolWindow) & "," & CStr(vbSizableToolWindow) & "," & CStr(vbBlackness) & "," & CStr(vbWhiteness) & "," & CStr(vbDot) & "," & CStr(vbSrcInvert) & "," & CStr(vbNoExtender) & "," & CStr(vbHitResultHit) & "," & CStr(vbDropEffectScroll) & "," & CStr(vbCancel)
    Debug.Print "V986-q=" & CStr(ColorConstants.vbRed) & "," & CStr(KeyCodeConstants.vbKeyA) & "," & CStr(DrawStyleConstants.vbDot) & "," & CStr(DragConstants.vbCancel) & "," & CStr(FormBorderStyleConstants.vbFixedToolWindow) & "," & CStr(FormBorderStyleConstants.vbSizableToolWindow) & "," & CStr(ParentControlsType.vbNoExtender) & "," & CStr(SystemColorConstants.vbWindowText)
    Debug.Print "V986-vbrun=" & CStr(VBRUN.ColorConstants.vbBlue) & "," & CStr(VBRUN.KeyCodeConstants.vbKeyF1) & "," & CStr(VBRUN.AsyncReadConstants.vbAsyncReadForceUpdate) & "," & CStr(VBRUN.RasterOpConstants.vbSrcCopy)
    Dim c As ColorConstants
    c = ColorConstants.vbGreen
    Debug.Print "V986-ty=" & CStr(c) & "," & CStr(PassKey(KeyCodeConstants.vbKeyF5))
End Sub

Private Function PassKey(ByVal k As KeyCodeConstants) As Long
    PassKey = k
End Function
