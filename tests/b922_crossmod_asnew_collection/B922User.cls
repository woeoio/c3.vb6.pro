VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "B922User"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Sub AddItem(ByVal s As String)
    gItems.Add s
End Sub

Public Function ItemCount() As Long
    ItemCount = gItems.Count
End Function