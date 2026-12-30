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

Public Function IsBraceGuid(ByVal v As Variant) As Boolean
    m_DefaultFolder = v
    ' PhotoDemon shape: Left$(Variant class field) -> vb6_LeftV(me->field, 1)
    If Left$(m_DefaultFolder, 1) = "{" Then IsBraceGuid = True Else IsBraceGuid = False
End Function
