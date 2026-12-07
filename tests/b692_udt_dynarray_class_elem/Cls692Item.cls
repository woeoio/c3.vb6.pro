VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Cls692Item"
Option Explicit

Private m_Value As Long

' Friend = project scope, NOT in the IDispatch dispatch table.
' A late-bound call (vb6_ComCall) can never find it (getDispid 0x80020006),
' so this method is the probe for "is the element call early-bound?".
Friend Sub SetValue(ByVal newValue As Long)
    m_Value = newValue
End Sub

Public Function GetValue() As Long
    GetValue = m_Value
End Function
