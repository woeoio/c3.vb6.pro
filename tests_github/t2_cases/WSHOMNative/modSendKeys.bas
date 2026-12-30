Attribute VB_Name = "modSendKeys"
'=====================================================================
' WSHOMNative - modSendKeys.bas
' 原生 SendKeys 实现（keybd_event），对齐 WshShell.SendKeys 语法：
'   + = Shift, ^ = Ctrl, % = Alt, ~ = ENTER
'   +(abc) / ^(abc) / %(abc) = 修饰组合
'   {TAB 3} = 重复, {ENTER} {BS} {LEFT 42} {F5} ... {SHIFT} {CONTROL} {ALT}
'=====================================================================
Option Explicit

Private Const VK_SHIFT As Long = 16
Private Const VK_CONTROL As Long = 17
Private Const VK_MENU As Long = 18
Private Const KEYEVENTF_KEYUP As Long = &H2

Private mShift As Boolean
Private mCtrl As Boolean
Private mAlt As Boolean

Public Sub WshSendKeys(ByVal s As String, Optional ByVal bWait As Boolean = True)
    ParseKeys s
    ReleaseMods
End Sub

Private Sub ParseKeys(ByVal s As String)
    Dim i As Long, c As String
    Dim j As Long
    i = 1
    Do While i <= Len(s)
        c = Mid(s, i, 1)
        Select Case c
            Case "+", "^", "%"
                If Mid(s, i + 1, 1) = "(" Then
                    j = MatchParen(s, i + 1)
                    If j = 0 Then Err.Raise wshErr_Invalid, "WshShell.SendKeys", "括号不匹配：" & s
                    PressMod c, True
                    ParseKeys Mid(s, i + 2, j - i - 2)
                    PressMod c, False
                    i = j + 1
                Else
                    PressMod c, True
                    i = i + 1
                End If
            Case "{"
                Dim k As Long
                k = InStr(i + 1, s, "}")
                If k = 0 Then Err.Raise wshErr_Invalid, "WshShell.SendKeys", "未闭合的 '{'：" & s
                SendBrace Mid(s, i + 1, k - i - 1)
                i = k + 1
            Case "~"
                TapVK 13
                i = i + 1
            Case Else
                SendChar c
                i = i + 1
        End Select
    Loop
End Sub

Private Function MatchParen(ByVal s As String, ByVal openPos As Long) As Long
    Dim depth As Long, i As Long
    depth = 1
    For i = openPos + 1 To Len(s)
        Select Case Mid(s, i, 1)
            Case "(": depth = depth + 1
            Case ")": depth = depth - 1
        End Select
        If depth = 0 Then
            MatchParen = i
            Exit Function
        End If
    Next
End Function

Private Sub PressMod(ByVal c As String, ByVal down As Boolean)
    Dim vk As Long
    Select Case c
        Case "+": vk = VK_SHIFT
        Case "^": vk = VK_CONTROL
        Case "%": vk = VK_MENU
    End Select
    If down Then
        If c = "+" Then mShift = True
        If c = "^" Then mCtrl = True
        If c = "%" Then mAlt = True
        keybd_event CByte(vk), CByte(MapVirtualKeyA(vk, 0)), 0, 0
    Else
        If c = "+" Then mShift = False
        If c = "^" Then mCtrl = False
        If c = "%" Then mAlt = False
        keybd_event CByte(vk), CByte(MapVirtualKeyA(vk, 0)), KEYEVENTF_KEYUP, 0
    End If
End Sub

Private Sub ReleaseMods()
    If mShift Then PressMod "+", False
    If mCtrl Then PressMod "^", False
    If mAlt Then PressMod "%", False
End Sub

Private Sub SendChar(ByVal c As String)
    If Len(c) = 0 Then Exit Sub
    Dim r As Integer
    r = VkKeyScanA(CByte(Asc(c) And &HFF))
    If r = -1 Then Exit Sub
    Dim vk As Long, fl As Long
    vk = r And &HFF
    fl = (r \ &H100) And &HFF
    Dim needShift As Boolean, needCtrl As Boolean, needAlt As Boolean
    needShift = (fl And 1) <> 0
    needCtrl = (fl And 2) <> 0
    needAlt = (fl And 4) <> 0
    If needShift And Not mShift Then keybd_event CByte(VK_SHIFT), CByte(MapVirtualKeyA(VK_SHIFT, 0)), 0, 0
    If needCtrl And Not mCtrl Then keybd_event CByte(VK_CONTROL), CByte(MapVirtualKeyA(VK_CONTROL, 0)), 0, 0
    If needAlt And Not mAlt Then keybd_event CByte(VK_MENU), CByte(MapVirtualKeyA(VK_MENU, 0)), 0, 0
    TapVK vk
    If needShift And Not mShift Then keybd_event CByte(VK_SHIFT), CByte(MapVirtualKeyA(VK_SHIFT, 0)), KEYEVENTF_KEYUP, 0
    If needCtrl And Not mCtrl Then keybd_event CByte(VK_CONTROL), CByte(MapVirtualKeyA(VK_CONTROL, 0)), KEYEVENTF_KEYUP, 0
    If needAlt And Not mAlt Then keybd_event CByte(VK_MENU), CByte(MapVirtualKeyA(VK_MENU, 0)), KEYEVENTF_KEYUP, 0
End Sub

Private Sub TapVK(ByVal vk As Long)
    Dim sc As Byte
    sc = CByte(MapVirtualKeyA(vk, 0) And &HFF)
    keybd_event CByte(vk And &HFF), sc, 0, 0
    keybd_event CByte(vk And &HFF), sc, KEYEVENTF_KEYUP, 0
End Sub

Private Sub SendBrace(ByVal inner As String)
    Dim nm As String, cnt As Long, p As Long
    inner = Trim(inner)
    p = InStr(inner, " ")
    If p > 0 Then
        nm = UCase(Left(inner, p - 1))
        If IsNumeric(Trim(Mid(inner, p + 1))) Then
            cnt = CLng(Trim(Mid(inner, p + 1)))
        Else
            cnt = 1
        End If
    Else
        nm = UCase(inner)
        cnt = 1
    End If
    If cnt < 1 Then cnt = 1
    If cnt > 10000 Then cnt = 10000

    Dim vk As Long, i As Long
    Select Case nm
        Case "ENTER", "RETURN", "~": vk = 13
        Case "TAB": vk = 9
        Case "ESC", "ESCAPE": vk = 27
        Case "BS", "BACKSPACE", "BKSP": vk = 8
        Case "DEL", "DELETE": vk = 46
        Case "INS", "INSERT": vk = 45
        Case "HOME": vk = 36
        Case "END": vk = 35
        Case "LEFT": vk = 37
        Case "UP": vk = 38
        Case "RIGHT": vk = 39
        Case "DOWN": vk = 40
        Case "PGUP": vk = 33
        Case "PGDN": vk = 34
        Case "SPACE", "SP": vk = 32
        Case "HELP": vk = 47
        Case "BREAK": vk = 3
        Case "PRTSC": vk = 44
        Case "SCROLLLOCK": vk = 145
        Case "NUMLOCK": vk = 144
        Case "CAPSLOCK": vk = 20
        Case "SHIFT": vk = VK_SHIFT
        Case "CONTROL", "CTRL": vk = VK_CONTROL
        Case "ALT": vk = VK_MENU
        Case Else
            If Left(nm, 1) = "F" And IsNumeric(Mid(nm, 2)) Then
                Dim fn As Long
                fn = CLng(Mid(nm, 2))
                If fn >= 1 And fn <= 16 Then
                    vk = &H70 + fn - 1
                Else
                    Err.Raise wshErr_Invalid, "WshShell.SendKeys", "未知按键 {" & inner & "}"
                End If
            Else
                Err.Raise wshErr_Invalid, "WshShell.SendKeys", "未知按键 {" & inner & "}"
            End If
    End Select
    For i = 1 To cnt
        TapVK vk
    Next
End Sub
