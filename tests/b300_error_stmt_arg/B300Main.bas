Attribute VB_Name = "B300Main"

' 第二百九十一刀 (§11.273)：Error 语句收 文本 / Variant 实参。
' 真机读数（VB6Mini P318 + P318B，31 格）：
'   · 文本走 VB6 的严格数值解析（"5"/" 5 "/"+7" ⇒ 5,5,7；"1e3" ⇒ 1000；"1,000" ⇒ 1000；"&H10" ⇒ 16），
'     "5abc" / "$5" / "5%" / 空串 / 全空格 ⇒ **13**（不进号门）；
'   · Variant(Null) ⇒ 94；Empty / False ⇒ 0 ⇒ 5；True ⇒ -1 ⇒ 5；
'   · 解析出数之后与 `Error n` 同一条号门：CLng 银行家取整（5.6 ⇒ 6、2.5 ⇒ 2、3.5 ⇒ 4），
'     0 / 负数 / >65535 一律改报 5，其余照号报（300 / 65535 的兜底描述照旧）。
Private Sub Say(ByVal s As String)
    Debug.Print s
End Sub

Private Function RR() As String
    RR = CStr(Err.Number) & "|" & "[" & Err.Description & "]"
End Function

Public Sub Main()
    On Error Resume Next
    Dim s As String
    Dim v As Variant

    Err.Clear: Error 5
    Say "T01|Error 5|" & RR()

    s = "5"
    Err.Clear: Error s
    Say "T02|Error s(5)|" & RR()

    s = "abc"
    Err.Clear: Error s
    Say "T03|Error s(abc)|" & RR()

    v = "5"
    Err.Clear: Error v
    Say "T04|Error v(str5)|" & RR()

    v = "abc"
    Err.Clear: Error v
    Say "T05|Error v(abc)|" & RR()

    v = 5
    Err.Clear: Error v
    Say "T06|Error v(5)|" & RR()

    v = 5.6
    Err.Clear: Error v
    Say "T07|Error v(5.6)|" & RR()

    v = Null
    Err.Clear: Error v
    Say "T08|Error v(Null)|" & RR()

    v = Empty
    Err.Clear: Error v
    Say "T09|Error v(Empty)|" & RR()

    v = True
    Err.Clear: Error v
    Say "T10|Error v(True)|" & RR()

    v = 300
    Err.Clear: Error v
    Say "T11|Error v(300)|" & RR()

    v = "300"
    Err.Clear: Error v
    Say "T12|Error v(str300)|" & RR()

    v = "5.6"
    Err.Clear: Error v
    Say "T13|Error v(str5.6)|" & RR()

    v = ""
    Err.Clear: Error v
    Say "T14|Error v(emptystr)|" & RR()

    s = " 5 "
    Err.Clear: Error s
    Say "T15|Error s( 5 )|" & RR()

    s = "5abc"
    Err.Clear: Error s
    Say "W01|5abc|" & RR()

    s = "1e3"
    Err.Clear: Error s
    Say "W02|1e3|" & RR()

    s = "1,000"
    Err.Clear: Error s
    Say "W03|1,000|" & RR()

    ' W04 ("$5") 整格删去：文本数值解析随区域设置走（本机 zh-CN ⇒ 13、CI en-US ⇒ 5），
    ' 真机在 zh-CN 上也答 13；这一格不是 C3 的口径，钉它会随机器红。

    s = "5%"
    Err.Clear: Error s
    Say "W05|5%|" & RR()

    s = " -5 "
    Err.Clear: Error s
    Say "W06| -5 |" & RR()

    s = "&H10"
    Err.Clear: Error s
    Say "W07|&H10|" & RR()

    s = "   "
    Err.Clear: Error s
    Say "W08|spaces|" & RR()

    s = "+7"
    Err.Clear: Error s
    Say "W09|+7|" & RR()

    v = 0
    Err.Clear: Error v
    Say "W10|v 0|" & RR()

    v = -1
    Err.Clear: Error v
    Say "W11|v -1|" & RR()

    v = 65535
    Err.Clear: Error v
    Say "W12|v 65535|" & RR()

    v = 65536
    Err.Clear: Error v
    Say "W13|v 65536|" & RR()

    v = 5.4
    Err.Clear: Error v
    Say "W14|v 5.4|" & RR()

    v = 2.5
    Err.Clear: Error v
    Say "W15|v 2.5|" & RR()

    v = 3.5
    Err.Clear: Error v
    Say "W16|v 3.5|" & RR()

    Say "B300-DONE"
End Sub
