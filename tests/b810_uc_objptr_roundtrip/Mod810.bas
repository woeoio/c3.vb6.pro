Attribute VB_Name = "Mod810"
Option Explicit

' 账 #305 第四百x刀 夹具: ObjPtr(UC 实例) 必须能经 __vbaObjSetAddref 无损还原。
' 病: vb6_ObjPtr 对 UC 实例答的是"安全 scan 桩"(共享一枚)，而 VBFlexGridBase.FlexSubclassProc
'     正是用 `FlexObjSetAddRef This, uIdSubclass` 把 SetWindowSubclass 里存的 ObjPtr(Me)
'     反查回实例 —— 拿到桩后 `This` 的字段全 0，WM_PAINT 里 DrawGrid 读到 hWnd/Rows/Cols=0，
'     VBFlexGridDemo 表格整片空白(无网格线、无数据)。
' 判据: 夹具打 B810-TOKEN=4242 即为还原成功；旧 RTL 答 0。

#If VBA7 Then
Public Declare PtrSafe Function ObjSetAddRef Lib "msvbvm60" Alias "__vbaObjSetAddref" (ByRef oDest As Object, ByVal pSrc As LongPtr) As Long
#Else
Public Declare Function ObjSetAddRef Lib "msvbvm60" Alias "__vbaObjSetAddref" (ByRef oDest As Object, ByVal pSrc As Long) As Long
#End If

Public g_SelfPtr As LongPtr

Sub Main()
    Dim t1 As Variant, t2 As Variant
    GadgetHost.Show
    t1 = GadgetHost.G1.SelfToken()
    t2 = GadgetHost.G1.SelfTokenViaMethod()
    Debug.Print "B810-TOKEN=" & CStr(t1)
    Debug.Print "B810-GET=" & CStr(t2)
    Debug.Print "B810-DONE"
    End
End Sub
