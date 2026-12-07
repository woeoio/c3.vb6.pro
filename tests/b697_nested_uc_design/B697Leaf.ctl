VERSION 5.00
Begin VB.UserControl B697Leaf 
   ClientHeight    =   300
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   600
End
Attribute VB_Name = "B697Leaf"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_V As Long

Public Property Get V() As Long
    V = m_V
End Property

Public Property Let V(ByVal newValue As Long)
    m_V = newValue
End Property
