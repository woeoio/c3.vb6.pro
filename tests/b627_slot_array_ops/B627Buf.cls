VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "B627Buf"
Option Explicit

Private m_Data() As Byte
Private m_N As Long

Public Sub AddByte(ByVal v As Byte)
    ReDim Preserve m_Data(0 To m_N)
    m_Data(m_N) = v
    m_N = m_N + 1
End Sub

Public Function ToArray() As Byte()
    ToArray = m_Data
End Function