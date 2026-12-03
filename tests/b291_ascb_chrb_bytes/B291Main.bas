Attribute VB_Name = "B291Main"
Option Explicit

' §11.268 (第二百八十六刀): AscB / ChrB 的字节串口径。
' 判据：两个参照实现（VB6Mini /make 与 twinBASIC BETA 1049）在**取值格**上逐格相同，
'   AscB(Chr(255))=245、AscB("€")=172、AscB("中")=45、AscB(Chr(129))=63；
'   越界格 ChrB(321/-1/70000/256) 两边都报 **6**（注意不是 Chr 的 5）。
' C3 的 String 是 UTF-16，没有字节串这一层，所以 ChrB(n) 落成**一个字符**：
'   0..255 与 Chr 同口径（CP_ACP），越界报 6 —— 与参照一致；
'   残留差异（账里已写明）：ChrB(255)/ChrB(0) 在 C3 是 Len 1，参照是字节串、Len 0。
' 夹具只钉**与代码页无关**的格：AscB 取的是宽字符低字节，ChrW(…& 0xFF) 天然便携；
'   ChrB(65)="A"、AscB(ChrB(65))=65 也与 ACP 无关。
' AscB("") 报 5 沿用第八十二刀的 Asc 族口径（空串 ⇒ Invalid procedure call）。

Private Sub Say(ByVal s As String)
    Debug.Print s
End Sub

Public Sub Main()
    On Error Resume Next
    Dim v As Variant

    Err.Clear
    v = AscB("A")
    Say "C01|AscB(A)=" & CStr(v) & "|" & CStr(Err.Number)

    Err.Clear
    v = AscB("ABC")
    Say "C02|AscB(ABC)=" & CStr(v) & "|" & CStr(Err.Number)

    Err.Clear: v = 0
    v = AscB("")
    Say "C03|AscB(empty)err|" & CStr(Err.Number)

    Err.Clear: v = "ZZZ"
    v = ChrB(65)
    Say "C04|ChrB(65)=" & CStr(v) & "|" & CStr(Err.Number)

    Err.Clear
    v = Len(ChrB(65))
    Say "C05|Len(ChrB(65))=" & CStr(v) & "|" & CStr(Err.Number)

    Err.Clear
    v = AscB(ChrB(65))
    Say "C06|AscB(ChrB(65))=" & CStr(v) & "|" & CStr(Err.Number)

    Err.Clear: v = 0
    v = Len(ChrB(300))
    Say "C07|ChrB(300)err|" & CStr(Err.Number)

    Err.Clear: v = 0
    v = Len(ChrB(-1))
    Say "C08|ChrB(-1)err|" & CStr(Err.Number)

    Err.Clear: v = 0
    v = Len(ChrB(256))
    Say "C09|ChrB(256)err|" & CStr(Err.Number)

    Err.Clear: v = 0
    v = Len(ChrB(70000))
    Say "C10|ChrB(70000)err|" & CStr(Err.Number)

    Err.Clear
    v = Len(ChrB(0))
    Say "C11|ChrB(0)len=" & CStr(v) & "|" & CStr(Err.Number)

    Err.Clear
    v = AscB(Chr(65))
    Say "C12|AscB(Chr(65))=" & CStr(v) & "|" & CStr(Err.Number)

    Err.Clear
    v = AscW(ChrW(&H4E2D))
    Say "C13|AscW(zhong)=" & CStr(v) & "|" & CStr(Err.Number)

    Err.Clear
    v = AscB(ChrW(&H4E2D))
    Say "C14|AscB(zhong)=" & CStr(v) & "|" & CStr(Err.Number)

    Err.Clear
    v = AscB(ChrW(&H20AC))
    Say "C15|AscB(euro)=" & CStr(v) & "|" & CStr(Err.Number)

    Err.Clear
    v = AscB(ChrW(&HFFFF))
    Say "C16|AscB(ffff)=" & CStr(v) & "|" & CStr(Err.Number)

    Debug.Print "B291-DONE"
End Sub