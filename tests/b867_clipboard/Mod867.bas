Attribute VB_Name = "Mod867"
Option Explicit
Private Declare Function IsClipboardFormatAvailable Lib "user32" (ByVal format As Long) As Long

Sub ErrShow(tag As String)
    Debug.Print "B867-" & tag & "-ERR=" & CStr(Err.Number)
    Err.Clear
End Sub

Sub Main()
    Dim s As String, v As Variant, o As Object
    Dim p As StdPicture, bmpPath As String

    On Error Resume Next
    Clipboard.Clear
    Debug.Print "B867-CLEAR=[" & Clipboard.GetText & "]|GF1=" & CStr(Clipboard.GetFormat(1))
    Err.Clear

    Clipboard.SetText "Hello"
    Debug.Print "B867-TXT=[" & Clipboard.GetText & "]|GT1=[" & Clipboard.GetText(1) & "]|TY=" & TypeName(Clipboard.GetText) & "|GFB=" & TypeName(Clipboard.GetFormat(1))
    Debug.Print "B867-FMT=" & CStr(Clipboard.GetFormat(1)) & "," & CStr(Clipboard.GetFormat(2)) & "," & CStr(Clipboard.GetFormat(3)) & "," & CStr(Clipboard.GetFormat(8)) & "," & CStr(Clipboard.GetFormat(9)) & "," & CStr(Clipboard.GetFormat(14)) & "," & CStr(Clipboard.GetFormat(15)) & "," & CStr(Clipboard.GetFormat(&HBF00)) & "," & CStr(Clipboard.GetFormat(&HBF01)) & "," & CStr(Clipboard.GetFormat(0)) & "," & CStr(Clipboard.GetFormat(999))
    Debug.Print "B867-CF13=" & CStr(IsClipboardFormatAvailable(13) <> 0)
    s = Clipboard.GetText(2)
    ErrShow "GT2"

    Clipboard.Clear
    Clipboard.SetText ChrW(&H4E2D) & ChrW(&H6587) & ChrW(&H3A9)
    s = Clipboard.GetText
    Debug.Print "B867-UNI=" & CStr(Len(s)) & "|" & CStr(AscW(Mid$(s, 1, 1))) & "," & CStr(AscW(Mid$(s, 2, 1))) & "," & CStr(AscW(Mid$(s, 3, 1)))
    Clipboard.SetText ""
    Debug.Print "B867-EMPTY=" & CStr(Len(Clipboard.GetText)) & "|GF1=" & CStr(Clipboard.GetFormat(1))

    Clipboard.SetText "X", 2
    ErrShow "ST2"
    Clipboard.SetText "X", 0
    ErrShow "ST0"
    Clipboard.SetText "X", -1
    ErrShow "STM1"
    Clipboard.SetText "X", &HBF00
    ErrShow "STLINK"

    Clipboard.Clear
    s = "A" & ChrW(&H4E2D) & "B"
    Clipboard.SetText s, &HBF01
    ErrShow "STRTF"
    Debug.Print "B867-RTF=" & CStr(Clipboard.GetFormat(1)) & "," & CStr(Clipboard.GetFormat(&HBF01)) & "|[" & Clipboard.GetText(&HBF01) & "]|[" & Clipboard.GetText & "]"

    Clipboard.Clear
    Clipboard.SetText "Hello"
    v = Clipboard.GetData(1)
    ErrShow "GD1"
    v = Clipboard.GetData(2)
    Debug.Print "B867-GDT2=" & CStr(v) & "|" & TypeName(v)
    v = Clipboard.GetData
    Debug.Print "B867-GDDEF=" & CStr(v) & "|" & TypeName(v)
    v = Clipboard.GetData(3)
    Debug.Print "B867-GD3=" & CStr(v) & "|" & TypeName(v)
    v = Clipboard.GetData(8)
    Debug.Print "B867-GD8=" & CStr(v) & "|" & TypeName(v)
    v = Clipboard.GetData(9)
    Debug.Print "B867-GD9=" & CStr(v) & "|" & TypeName(v)
    v = Clipboard.GetData(14)
    Debug.Print "B867-GD14=" & CStr(v) & "|" & TypeName(v)
    v = Clipboard.GetData(15)
    ErrShow "GD15"
    v = Clipboard.GetData(&HBF00)
    ErrShow "GDLINK"
    v = Clipboard.GetData(&HBF01)
    ErrShow "GDRTF"
    v = Clipboard.GetData(-1)
    ErrShow "GDM1"
    v = Clipboard.GetData(999)
    ErrShow "GD999"

    bmpPath = App.Path & "\..\tests\ctrlimagelist\il_red.bmp"
    If Dir(bmpPath) = "" Then bmpPath = App.Path & "\..\ctrlimagelist\il_red.bmp"
    If Dir(bmpPath) = "" Then bmpPath = App.Path & "\il_red.bmp"
    Set p = LoadPicture(bmpPath)
    ErrShow "LOADPIC"
    Clipboard.Clear
    Clipboard.SetData p, 2
    ErrShow "SD2"
    Debug.Print "B867-SD2=" & CStr(Clipboard.GetFormat(2)) & "," & CStr(Clipboard.GetFormat(8)) & "," & CStr(Clipboard.GetFormat(1))
    v = Clipboard.GetData(2)
    Debug.Print "B867-SD2-GD2=" & CStr(v <> 0) & "|" & TypeName(v)
    v = Clipboard.GetData(8)
    Debug.Print "B867-SD2-GD8=" & CStr(v <> 0) & "|" & TypeName(v)
    v = Clipboard.GetData
    Debug.Print "B867-SD2-GDDEF=" & CStr(v <> 0) & "|" & TypeName(v)
    Clipboard.SetData p
    ErrShow "SDDEF"
    Debug.Print "B867-SDDEF=" & CStr(Clipboard.GetFormat(2)) & "," & CStr(Clipboard.GetFormat(8))
    Clipboard.SetData p, 8
    ErrShow "SD8"
    Debug.Print "B867-SD8=" & CStr(Clipboard.GetFormat(2)) & "," & CStr(Clipboard.GetFormat(8))
    Clipboard.SetData p, 3
    ErrShow "SD3"
    Clipboard.SetData p, 14
    ErrShow "SD14"
    Clipboard.SetData p, 15
    ErrShow "SD15"
    Clipboard.SetData p, 1
    ErrShow "SD1"

    Set o = Clipboard
    ErrShow "SETO"
    Debug.Print "B867-LATE=" & TypeName(o)
    o.Clear
    o.SetText "A" & ChrW(&H4E2D) & "B"
    s = o.GetText
    Debug.Print "B867-LATE-TXT=[" & s & "]|LEN=" & CStr(Len(s)) & "|GF1=" & CStr(o.GetFormat(1)) & "|GF2=" & CStr(o.GetFormat(2))
    v = o.GetData(2)
    Debug.Print "B867-LATE-GDT=" & CStr(v) & "|" & TypeName(v)
    o.SetData p, 2
    ErrShow "LATE-SD2"
    v = o.GetData(2)
    Debug.Print "B867-LATE-GDP=" & CStr(v <> 0) & "|" & TypeName(v) & "|GF2=" & CStr(o.GetFormat(2))
    Debug.Print "B867-DONE"
End Sub
