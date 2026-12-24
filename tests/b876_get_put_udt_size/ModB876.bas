Attribute VB_Name = "ModB876"
Option Explicit

Public Type float4
    x As Single
    y As Single
    z As Single
    w As Single
End Type

' b876: Get # / Put # on class-member UDT fields (float4, 16 bytes) must use the
' actual lvalue C type, not a hardcoded sizeof(int32_t). CompositionNodes reads
' classFrameBuffer.border and classNodeGradient.color1..4 this way; the old 4-byte
' read left the file pointer 60 bytes short and made project_read parse the next
' node's type as 1.0f, then crash on the null kernel.
Public Sub Main()
    Dim b As New clsUdtBuf
    b.Setup

    Dim path As String
    path = App.Path & "\b876_tmp.bin"
    Open path For Binary Access Write As #1
    b.WriteTo 1
    Put #1, , 12345
    Close #1

    Dim c As New clsUdtBuf
    Dim marker As Long
    Open path For Binary Access Read As #1
    c.ReadFrom 1
    Get #1, , marker
    Close #1
    Kill path

    Debug.Print "B876-FIELDS=" & CStr(c.FieldsOk())
    Debug.Print "B876-MARKER=" & CStr(marker = 12345)
    Debug.Print "B876-DONE"
End Sub