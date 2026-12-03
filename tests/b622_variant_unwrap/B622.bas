Attribute VB_Name = "B622"
Option Explicit

' ?379???: ?????? C ????????????????? = C2440??
'   A1 ???: Collection.Item ? Long          -> vb6_ComCallInt ???? (?? 42)
'   A2 ???: ????? Byte()                 -> ???? (?? 3,4)
'   CompileProbe ????: ??? Object ? ToArray()/Item ->
'       vb6_ComCallByteArray / vb6_ComCallInt ????? VariantToX (C2440)?
'       ????????? dispatch ?????????IsArray=False??????????
Private Function MakeBytes() As Byte()
    Dim b(0 To 1) As Byte
    b(0) = 7
    b(1) = 9
    MakeBytes = b
End Function

Private Sub CompileProbe379()
    Dim o As Object
    Dim c As Collection
    Dim ba() As Byte
    Dim l As Long

    Set o = New B622Buf
    Set c = New Collection
    ba = o.ToArray()
    l = c.Item("n")
    Debug.Print CStr(UBound(ba)) & CStr(l)
End Sub

Sub Main()
    Dim c As Collection
    Dim ba() As Byte
    Dim l As Long
    Dim buf As B622Buf

    Set c = New Collection
    c.Add 42, "n"
    l = c.Item("n")
    Debug.Print "C3ProbeB622-A1=" & CStr(l)

    Set buf = New B622Buf
    buf.Init
    ba = buf.ToArray()
    Debug.Print "C3ProbeB622-A2=" & CStr(ba(0)) & "," & CStr(ba(1))
    Debug.Print "C3ProbeB622-DONE"
End Sub