VERSION 5.00
Begin VB.UserControl Gadget 
   ClientHeight    =   600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1200
End
Attribute VB_Name = "Gadget"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' 账 #305 第四百x刀 夹具 (见 Mod810.bas 顶注): UC 实例经 ObjPtr 存、经 __vbaObjSetAddref 取回。
Private m_Token As Long

Private Sub UserControl_Initialize()
    m_Token = 4242
    g_SelfPtr = ObjPtr(Me)
End Sub

' ObjPtr 存下来的地址反查回实例，读它自己的字段（模块级回调，贴近 VBFlexGrid 的真实形状）。
Public Function SelfToken()
    Dim This As Gadget
    On Error Resume Next
    ObjSetAddRef This, g_SelfPtr
    If Err.Number <> 0 Then
        SelfToken = -1
        Exit Function
    End If
    ' 只做身份比较：桩不可逆时 This 落在桩上 (与 Me 不同) ⇒ 0。
    If This Is Me Then
        SelfToken = 4242
    Else
        SelfToken = 0
    End If
End Function

' 同一实例的自调用 (不经存储地址)，用来对照"实例本身是好的"。
Public Function SelfTokenViaMethod()
    SelfTokenViaMethod = m_Token
End Function

Public Function TokenValue() As Long
    TokenValue = m_Token
End Function
