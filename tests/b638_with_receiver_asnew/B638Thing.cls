VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "B638Thing"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Public X As Long

' 398: deterministic probe for "a borrowed As New carrier must not be released".
Private Sub Class_Terminate()
    B638Shared.TermCount = B638Shared.TermCount + 1
End Sub
