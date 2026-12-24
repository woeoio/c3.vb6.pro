VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "B449"
Attribute VB_GlobalNameSpace = False
Dim m_o As Object
Public Sub SetFlag(ByVal o As Object, ByVal bValue As Boolean)
    Set m_o = o
    m_o.IsEnabled = -bValue
    m_o.Visible = Not bValue
End Sub