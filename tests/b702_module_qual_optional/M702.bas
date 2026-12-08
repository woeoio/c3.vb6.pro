Attribute VB_Name = "M702"
Option Explicit

' b702: **模块限定 + 无括号零实参** 的隐式调用 (VB6 语义 = 调用并取返回值,
' 未给出的 Optional 取默认值)。
' 旧 C3 在这条路上只给"形参表为空"的函数补 `()`, 带 Optional 形参的既不补括号
' 也不补默认值 ⇒ 值上下文拿到 `vb6_M702_ThemePath` **函数指针**当 BSTR 用, 实测空串。
' PhotoDemon 的 `UserPrefs.GetThemePath & themeFilename` 因此得到空路径, 初始主题
' 文件定位失败 (冒烟 47982636404)。
Public Function ThemePath(Optional ByVal userInstead As Boolean = False) As String
    If userInstead Then
        ThemePath = "USER\"
    Else
        ThemePath = "APP\"
    End If
End Function

Public Function Join2(ByVal a As String, Optional ByVal b As String = "-") As String
    Join2 = a & b
End Function

' 同模块自限定 (`M702.ThemePath`) —— sourceMod 应为空, 不能拼成 vb6_M702_M702_*.
Public Function SelfQualified() As String
    SelfQualified = M702.ThemePath & "self"
End Function
