VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ClsLeak938"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' Leaks a Variant-typed public member named Picture from another class module.
' It must not turn bare Picture inside Uc938.ctl into an implicit Variant/Empty.
Public Property Get Picture() As Variant
    Picture = Empty
End Property