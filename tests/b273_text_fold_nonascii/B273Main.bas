Attribute VB_Name = "Module1"
' b273: Option Compare Text 的**非 ASCII 折叠**（§11.250, 第二百六十八刀）
' 真机读数 .temp/k250p P256..P258（本夹具只用 ChrW，不用非 ASCII 字面量：
' .bas 是 UTF-8 无 BOM，VB6 按 ANSI 读，非 ASCII 字面量会被拆成多字节）。
' 已知 ANSI 折叠族差异（本夹具不收）: P08 ChrW(&HFB01) vs "FI" 真机判等、
' P11 ChrW(&H1C5) vs ChrW(&H1C6)、O03 ChrW(&H130) vs "j" —— 都是 VB6 把不可映射字符
' 压成 ANSI 的副作用，Unicode 口径下应不等/按码位序（见 ai/039 §11.250）。
Option Compare Text
Option Explicit

Public Sub Main()
    Dim mix As String
    Dim ss As String
    ss = ChrW(&HDF)
    mix = "A" & ChrW(&HC4) & "BC"

    ' 比较面: 逐字符折大写 + 序数比较
    Debug.Print "K1=" & CStr(StrComp(ss, "SS", vbTextCompare))
    Debug.Print "K2=" & CStr(ss = "SS")
    Debug.Print "K3=" & CStr(StrComp(ChrW(&HE4), "z", vbTextCompare)) & "/" & CStr(StrComp("z", ChrW(&HE4), vbTextCompare))
    Debug.Print "K4=" & CStr(StrComp(ChrW(&H216B), ChrW(&H217B), vbTextCompare))
    Debug.Print "K5=" & CStr(StrComp("stra" & ss & "e", "STRASSE", vbTextCompare))

    ' 搜索面: InStr / InStrRev / Split 用同一条折叠
    Debug.Print "K6=" & CStr(InStr(1, mix, ChrW(&HE4)))
    Debug.Print "K7=" & CStr(InStr(1, mix, ChrW(&HE4), vbBinaryCompare))
    Debug.Print "K8=" & CStr(InStrRev(mix, ChrW(&HE4)))
    Debug.Print "K9=" & CStr(UBound(Split(mix, ChrW(&HE4), -1, vbTextCompare)))
    Debug.Print "K10=" & CStr(UBound(Split(mix, ChrW(&HE4), -1, vbBinaryCompare)))

    ' Replace 默认跟 Option Compare Text
    Debug.Print "K11=" & CStr(Replace(mix, ChrW(&HE4), "-") = "A-BC")
    Debug.Print "K12=" & CStr(Replace(mix, ChrW(&HE4), "-", 1, -1, vbBinaryCompare) = mix)

    ' 大小写面: UCase/LCase/StrConv 也折非 ASCII（用 AscW 断言，避开码页）
    Debug.Print "K13=" & CStr(AscW(UCase(ChrW(&HE4)))) & "/" & CStr(AscW(LCase(ChrW(&HC4))))
    Debug.Print "K14=" & CStr(AscW(UCase(ss)))
    Debug.Print "K15=" & CStr(AscW(StrConv("abc", vbUpperCase))) & "/" & CStr(AscW(StrConv("ABC", vbLowerCase)))

    ' Like 面: 文本档折叠
    Debug.Print "K16=" & CStr(ChrW(&HE4) Like ChrW(&HC4)) & "/" & CStr(ChrW(&H216B) Like ChrW(&H217B))

    ' 二进制档比较不折；Like 没有比较参数，一律跟模块的 Option Compare
    Debug.Print "K17=" & CStr(StrComp(ChrW(&HE4), ChrW(&HC4), vbBinaryCompare)) & "/" & CStr(ChrW(&HE4) Like ChrW(&HC4))
    Debug.Print "K18=done"
End Sub