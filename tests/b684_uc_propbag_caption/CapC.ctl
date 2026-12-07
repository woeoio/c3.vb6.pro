VERSION 5.00
Begin VB.UserControl CapC 
   ClientHeight    =   600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1200
End
Attribute VB_Name = "CapC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' 账 §56.70 夹具: PhotoDemon pdTitle 那一形 ——
'   `Property Let Caption(ByRef s As String)` 体里 `InStr(1, s, "&", vbBinaryCompare)`,
'   并且设计期值经 UserControl_ReadProperties 从属性包读回。
Private m_Cap As String

Public Property Get Caption() As String
    Caption = m_Cap
End Property

Public Property Let Caption(ByRef newCaption As String)
    m_Cap = newCaption
    Dim ampPos As Long
    ampPos = InStr(1, newCaption, "&", vbBinaryCompare)
    m_AmpPos = ampPos
End Property

Public Property Get AmpPos() As Long
    AmpPos = m_AmpPos
End Property

Private m_AmpPos As Long

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
    Caption = PropBag.ReadProperty("Caption", "")
    Debug.Print "B684-RP=" & m_Cap
End Sub
