VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Class984"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_Items As Collection

Private Sub Class_Initialize()
    Set m_Items = New Collection
    m_Items.Add "first"
    m_Items.Add "second"
End Sub

Public Property Get Items() As Collection
    Set Items = m_Items
End Property

Public Function GetFirst() As String
    GetFirst = CStr(Items.Item(1))
End Function

Public Sub RemoveFirst()
    Items.Remove 1
End Sub

Public Function GetCount() As Long
    GetCount = Items.Count
End Function

Public Sub CompileOnlyGetObjectChain()
    Dim x As Object
    Set x = GetObject("winmgmts:").ExecQuery("SELECT * FROM Win32_Process")
End Sub
