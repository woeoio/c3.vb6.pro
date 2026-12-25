VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "B914Item"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private tIcon As Variant

Public Property Let Icon(ByRef Icon As Variant)
    tIcon = Icon
End Property

Public Property Get Icon() As Variant
    Icon = tIcon
End Property