VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "B636Inner"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public N As Long

' Bump() reads instance state, so a NULL receiver cannot silently pass.
Public Function Bump() As Long
    N = N + 1
    Bump = N
End Function