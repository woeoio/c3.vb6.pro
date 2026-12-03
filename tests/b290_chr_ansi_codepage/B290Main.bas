Attribute VB_Name = "B290Main"
Option Explicit

' §11.267 (第二百八十五刀): Chr / ChrW / Asc / AscW 的**代码页分工**。
' 判据族 = ANSI 代码页，按 MEMORY 的探针纪律走 twinBASIC（BETA 1049，本机 ACP=936）。
' 期望的取值格由 TB 本身量出（.temp/k266p/tb），只保留**与代码页无关**的那部分：
'   C09 ChrW(128)=128、C10 ChrW(255)=255、C12 ChrW(-1)=ChrW(65535)、C13 ChrW(0) 长 1、
'   C19 Asc(Chr(255))=255（Chr/Asc 互为逆）、C22 Asc(Chr(128))=128、C20 Asc("A")=65。
' 128..255 的**具体码位**随机器 ACP 变（本机 Chr(128)=€、Chr(255)=U+F8F5、Chr(165)='?'），
' 所以这几格只钉 len，不钉码位。
'
' 越界几格（C06/C07/C08/C17/C18）按手册的「0-255」域收成 Err 5。两个参照实现都不报：
'   TB 读数是 err=0（>255 时按字节拆成 2 个字符，Len 也跟着变），VB6Mini 也答 0。
' 这一档是**本刀按手册定的口径**，账里写明三家分歧，随时可回退。

Private Sub Say(ByVal s As String)
    Debug.Print s
End Sub

Public Sub Main()
    On Error Resume Next
    Dim v As Variant

    Err.Clear
    Say "C01|Chr(65)=" & Chr(65) & "|" & CStr(Err.Number)

    Err.Clear
    v = Len(Chr(0))
    Say "C02|Chr(0)len=" & CStr(v) & "|" & CStr(Err.Number)

    Err.Clear
    v = Len(Chr(255))
    Say "C03|Chr(255)len=" & CStr(v) & "|" & CStr(Err.Number)

    Err.Clear
    v = Len(Chr(128))
    Say "C04|Chr(128)len=" & CStr(v) & "|" & CStr(Err.Number)

    Err.Clear
    v = Len(Chr(165))
    Say "C05|Chr(165)len=" & CStr(v) & "|" & CStr(Err.Number)

    Err.Clear: v = 0
    v = Len(Chr(300))
    Say "C06|Chr(300)err|" & CStr(Err.Number)

    Err.Clear: v = 0
    v = Len(Chr(-1))
    Say "C07|Chr(-1)err|" & CStr(Err.Number)

    Err.Clear: v = 0
    v = Len(Chr(65536))
    Say "C08|Chr(65536)err|" & CStr(Err.Number)

    Err.Clear
    v = AscW(ChrW(128))
    Say "C09|ChrW(128)code=" & CStr(v) & "|" & CStr(Err.Number)

    Err.Clear
    v = AscW(ChrW(255))
    Say "C10|ChrW(255)code=" & CStr(v) & "|" & CStr(Err.Number)

    Err.Clear: v = 0
    v = AscW(ChrW(65536))
    Say "C11|ChrW(65536)err|" & CStr(Err.Number)

    Err.Clear
    v = (ChrW(-1) = ChrW(65535))
    Say "C12|ChrW(-1)eq65535=" & CStr(v) & "|" & CStr(Err.Number)

    Err.Clear
    v = Len(ChrW(0))
    Say "C13|ChrW(0)len=" & CStr(v) & "|" & CStr(Err.Number)

    Err.Clear: v = "ZZZ"
    v = String(3, 65)
    Say "C14|String(3,65)=" & CStr(v) & "|" & CStr(Err.Number)

    Err.Clear
    v = Len(String(3, 0))
    Say "C15|String(3,0)len=" & CStr(v) & "|" & CStr(Err.Number)

    Err.Clear
    v = Len(String(3, 255))
    Say "C16|String(3,255)len=" & CStr(v) & "|" & CStr(Err.Number)

    Err.Clear: v = 0
    v = Len(String(3, 300))
    Say "C17|String(3,300)err|" & CStr(Err.Number)

    Err.Clear: v = 0
    v = Len(String(3, -1))
    Say "C18|String(3,-1)err|" & CStr(Err.Number)

    Err.Clear
    v = Asc(Chr(255))
    Say "C19|Asc(Chr(255))=" & CStr(v) & "|" & CStr(Err.Number)

    Err.Clear
    v = Asc("A")
    Say "C20|Asc(A)=" & CStr(v) & "|" & CStr(Err.Number)

    Err.Clear
    v = AscW(ChrW(255))
    Say "C21|AscW(ChrW(255))=" & CStr(v) & "|" & CStr(Err.Number)

    Err.Clear
    v = Asc(Chr(128))
    Say "C22|Asc(Chr(128))=" & CStr(v) & "|" & CStr(Err.Number)

    Debug.Print "B290-DONE"
End Sub