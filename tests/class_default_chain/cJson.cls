VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cJson"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
Private mRoot As Collection
Public Property Get Root() As Object
Attribute Root.VB_UserMemId = 0
    Set Root = mRoot
End Property
Private Sub Class_Initialize()
    Dim inner As Collection
    Dim entry As Collection
    Set mRoot = New Collection
    Set inner = New Collection
    Set entry = New Collection
    entry.Add "beta", "ID"
    inner.Add entry
    mRoot.Add inner, "LangList"
End Sub
