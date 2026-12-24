VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "B911Bar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_Value As Double
Private m_Level As Integer
Private m_Caption As String

Public Property Get Value() As Double
    Value = m_Value
End Property

' ?? ByRef?? ByVal?? C ?? double*???????????
Public Property Let Value(NewValue As Double)
    m_Value = NewValue
End Property

Public Property Get Level() As Integer
    Level = m_Level
End Property

Public Property Let Level(ByRef NewLevel As Integer)
    m_Level = NewLevel
End Property

Public Property Get Caption() As String
    Caption = m_Caption
End Property

Public Property Let Caption(NewCaption As String)
    m_Caption = NewCaption
End Property

Public Sub BumpD(ByRef x As Double)
    x = x + 2
End Sub

Public Sub BumpI(ByRef x As Integer)
    x = x + 3
End Sub

Public Sub AddBang(ByRef s As String)
    s = s & "!"
End Sub
