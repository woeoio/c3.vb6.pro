VERSION 5.00
Begin VB.UserControl UC991
   ClientHeight = 300
   ClientWidth  = 300
End
Attribute VB_Name = "UC991"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Property Get Tw() As Long
    Tw = Width
End Property

Private Sub UserControl_Resize()
    Height = 510
    Width = 510
End Sub
