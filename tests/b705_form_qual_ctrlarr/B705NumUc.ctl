VERSION 5.00
Begin VB.UserControl B705NumUc
   ClientHeight    =   3000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4680
End
Attribute VB_Name = "B705NumUc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_Value As Double

Public Property Get Val() As Double
    Val = m_Value
End Property

Public Property Let Val(ByVal newValue As Double)
    m_Value = newValue
End Property

Public Sub SetVal(ByVal newValue As Double)
    m_Value = newValue
End Sub

Public Function Describe() As String
    Describe = "U" & CStr(m_Value)
End Function
