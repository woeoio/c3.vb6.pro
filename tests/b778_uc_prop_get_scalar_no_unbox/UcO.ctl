VERSION 5.00
Begin VB.UserControl UcO 
   ClientHeight    =   600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1200
End
Attribute VB_Name = "UcO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' Same property name P as UcS, but returns a CLASS instance. Its cross-module
' public symbol is injected with type=Variant, which is what collides in
' symTab_.lookupModule("P") and (before the fix) made UcS.P read as Variant too.
Public Property Get P() As clsD
    Set P = New clsD
End Property
