VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Helper"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_DefaultFolder As Variant

Public Property Let DefaultFolder(ByVal v As Variant)
    m_DefaultFolder = v
End Property

Public Function IsBraceGuid() As Boolean
    ' Regression (PhotoDemon cFileDialogVista):
    ' Left$(<Variant class field>) lowers to vb6_LeftV(me->m_DefaultFolder, 1).
    ' The numeric-arg detector mistook the '-' in C `me->` for subtraction and
    ' wrapped the Variant argument into vb6_CStr(...) -> vb6_LeftV(BSTR) C2440.
    If Left$(m_DefaultFolder, 1) = "{" Then
        IsBraceGuid = True
    Else
        IsBraceGuid = False
    End If
End Function
