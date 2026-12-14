Attribute VB_Name = "M"
Option Explicit

' 第403格附2: Variant/字符串 × 数值 的比较口径.
' 真机 (VB6Mini /make, .temp/vcmp6/out2.txt) 读数:
'   能完整转成数的字符串按数值比 ("42"/"42.0"/" 42 " = 42 → True);
'   不能转数的退回「数值 < 字符串」("abc" = 42 False, "abc" > 42 True);
'   空串不当作 0 ("" = 0 → False).
' 修前 C3 对这七条统一按「数值恒小于字符串」判, 前三条静默错成 False.
Sub Main()
    Dim v As Variant
    Dim n As Variant
    Dim s As String
    On Error Resume Next

    v = "42"
    Debug.Print "B643-1="; CStr(v = 42)
    v = "42.0"
    Debug.Print "B643-2="; CStr(v = 42)
    v = " 42 "
    Debug.Print "B643-3="; CStr(v = 42)
    v = "abc"
    Debug.Print "B643-4="; CStr(v = 42)
    v = ""
    Debug.Print "B643-5="; CStr(v = 0)
    v = "True"
    Debug.Print "B643-6="; CStr(v = -1)
    v = "42abc"
    Debug.Print "B643-7="; CStr(v = 42)
    v = "abc"
    Debug.Print "B643-8="; CStr(v > 42)
    v = "abc"
    Debug.Print "B643-9="; CStr(v < 42)
    s = "42"
    Debug.Print "B643-10="; CStr(s = 42)
    s = "abc"
    Debug.Print "B643-11="; CStr(s = 42)
    ' Variant × Variant 是另一条口径: 数值恒小于字符串 (真机 v="42": n=42: v=n → False)
    n = 42
    v = "42"
    Debug.Print "B643-12="; CStr(v = n)
    Debug.Print "B643-13="; CStr(v > n)
    n = 0
    v = "0"
    Debug.Print "B643-14="; CStr(v = n)
    Debug.Print "B643-DONE"
End Sub
