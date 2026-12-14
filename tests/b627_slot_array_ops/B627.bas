Attribute VB_Name = "B627"
Option Explicit

' K384: runtime-index Variant slot write / ReDim bound via Variant arithmetic /
' For Each over a Variant array / project class method returning Byte().
Sub Main()
    Dim v As Variant, i As Long, x As Variant, total As Long
    v = Array(10, 20, 30)
    i = 0
    Do While i < 2
        v(i) = v(i + 1)
        i = i + 1
    Loop
    Debug.Print "B627A=" & v(0) & "/" & v(1) & "/" & v(2)

    Dim ba() As Byte, bound As Variant
    bound = 3
    ReDim ba(0 To bound - 1)
    ba(0) = 65
    Debug.Print "B627B=" & UBound(ba) & "/" & ba(0)

    ReDim Preserve ba(0 To bound)
    ba(3) = 66
    Debug.Print "B627C=" & UBound(ba) & "/" & ba(3)

    For Each x In v
        total = total + x
    Next
    Debug.Print "B627D=" & total

    Dim o As New B627Buf
    o.AddByte 1
    o.AddByte 2
    o.AddByte 3
    Dim got() As Byte
    got = o.ToArray
    Debug.Print "B627E=" & UBound(got) & "/" & got(0) & got(2)

    Debug.Print "B627-DONE"
End Sub