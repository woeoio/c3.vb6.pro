VERSION 5.00
Begin VB.UserControl B714DropUc
   ClientHeight    =   3000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4680
End
Attribute VB_Name = "B714DropUc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_Value As Double
Private m_Text As String
Private m_Sep As Boolean
Private m_Height As Long

Public Property Get Val() As Double
    Val = m_Value
End Property

Public Property Let Val(ByVal newValue As Double)
    m_Value = newValue
End Property

Public Sub AddItem(ByVal srcItemText As String, Optional ByVal dstItemIndex As Long = -1, Optional ByVal addSeparatorBefore As Boolean = False, Optional ByVal overrideHeightPx As Long = 0)
    m_Value = dstItemIndex
    m_Text = srcItemText
    m_Sep = addSeparatorBefore
    m_Height = overrideHeightPx
End Sub

Public Function Describe() As String
    Describe = m_Text & "/" & CStr(m_Value) & "/" & CStr(m_Sep) & "/" & CStr(m_Height)
End Function


