VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "B622Buf"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_Data() As Byte

Public Sub Init()
    ReDim m_Data(0 To 1)
    m_Data(0) = 3
    m_Data(1) = 4
End Sub

Public Function ToArray() As Byte()
    ToArray = m_Data
End Function