VERSION 5.00
Begin VB.Class X357 
End
Attribute VB_Name = "X357"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private mS As String
Public Property Get Def() As String
Attribute Def.VB_UserMemId = 0
    Def = mS
End Property
Public Property Let Def(ByVal s As String)
    mS = s
End Property
