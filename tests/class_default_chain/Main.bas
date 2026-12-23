Attribute VB_Name = "Main"
Option Explicit
Public LangInfo As New cJson
Sub Main()
    Dim inner As Collection
    Debug.Print "cdc-begin"
    Set inner = LangInfo("LangList")
    Debug.Print "cdc-one-item=[" & inner.Item(1).Item("ID") & "]"
    With LangInfo("LangList")(1)
        Debug.Print "cdc-chain-with=[" & .Item("ID") & "]"
    End With
    Debug.Print "cdc-DONE"
End Sub
