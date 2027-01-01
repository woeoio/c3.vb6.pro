Attribute VB_Name = "B981StrConvUdtFixed"
' b981 regression: StrConv(Byte array, vbUnicode) where the array is an inline
' fixed-size Byte field inside a UDT (CSInternetTools CIpHelper .bDescr/.wszName).
' C side field type is uint8_t[N], not a SafeArray1D*; passing the raw array
' address as BSTR crashed in MultiByteToWideChar (0xC0000005).
Option Explicit

Private Type TFixedBytes
    nLen As Long
    buf(0 To 7) As Byte
End Type

Sub Main()
    Dim t As TFixedBytes
    t.buf(0) = 65
    t.buf(1) = 66
    t.buf(2) = 67
    t.buf(3) = 0
    t.buf(4) = 68
    t.buf(5) = 69
    t.buf(6) = 70
    t.buf(7) = 71
    Debug.Print "B981-DIRECT=" & Left(StrConv(t.buf, vbUnicode), 3)
    With t
        Debug.Print "B981-WITH=" & Left(StrConv(.buf, vbUnicode), 3)
    End With
    Debug.Print "B981-DONE"
End Sub
