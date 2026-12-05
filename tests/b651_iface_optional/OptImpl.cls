VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "OptImpl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements IOpt

Private Sub IOpt_DoIt(ByRef tag As String, Optional ByRef Cancel As Boolean = False)
    Cancel = True
End Sub
