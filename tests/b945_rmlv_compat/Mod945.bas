Attribute VB_Name = "Mod945"
Option Explicit

Private Type RECTF
    Left As Single
    Top As Single
    Right As Single
    Bottom As Single
End Type

Public Type RGB
    r As Long
    g As Long
    b As Long
End Type

Public Type T945
    Params(0 To 3) As Long
End Type

Private Declare Function GetVersion Lib "kernel32" () As Long
Private Declare Function AlphaBlend Lib "msimg32" (ByVal hdcDest As LongPtr, ByVal nXOriginDest As Long, ByVal nYOriginDest As Long, ByVal nWidthDest As Long, ByVal nHeightDest As Long, ByVal hdcSrc As LongPtr, ByVal nXOriginSrc As Long, ByVal nYOriginSrc As Long, ByVal nWidthSrc As Long, ByVal nHeightSrc As Long, ByVal lBlendFunction As Long) As Long
Private Declare Function GdipGetImageBounds Lib "gdiplus" (ByVal nImage As LongPtr, srcRect As RECTF, srcUnit As Long) As Long

Public Sub Do945(ParamArray args() As Variant)
    Dim t As T945
    With t
        .Params(0) = args(0)
        .Params(1) = args(1)
    End With
    Debug.Print "B945-VARIANT=" & CStr(t.Params(0) + t.Params(1))
End Sub

Public Function RGBSum() As Long
    Dim c As RGB
    c.r = 1
    c.g = 2
    c.b = 4
    RGBSum = c.r + c.g + c.b
End Function

Public Function VbGlobalOK() As Boolean
    Dim g As VB.Global
    Set g = VB.Global
    VbGlobalOK = TypeOf g Is VB.Global
End Function

Public Function SysColorOK() As Boolean
    SysColorOK = (SystemColorConstants.vbWindowBackground = &H80000005)
End Function

Public Sub ProbeApi945()
    Dim r As RECTF
    Dim u As Long
    Dim v As Long
    v = GetVersion()
    v = v + AlphaBlend(0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0)
    v = v + GdipGetImageBounds(0, r, u)
    Debug.Print "B945-API=" & CStr(v)
End Sub

Public Sub Main()
    Dim c As Collection

    Debug.Print "B945-RGB=" & CStr(RGBSum())
    Do945 10, 32
    Debug.Print "B945-VBGLOBAL=" & CStr(Abs(CLng(VbGlobalOK())))
    Debug.Print "B945-SYSCOL=" & CStr(Abs(CLng(SysColorOK())))
    Debug.Print "B945-DECLARE=" & CStr(Abs(CLng(MakePen945(True) <> 0)))

    Set c = New Collection
    Set c = Nothing
    ModProps945.SortColumn = 77
    Debug.Print "B945-PROP=" & CStr(ModProps945.SortColumn)

    Load Form945
    Unload Form945

    If Command$ = "__probe_api__" Then ProbeApi945
    Debug.Print "B945-DONE"
End Sub