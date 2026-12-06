Attribute VB_Name = "M"
Option Explicit

Sub Main()
    Dim fn As Integer
    Dim p As String
    p = "b668_probe.tmp"
    fn = FreeFile
    Open p For Output As #fn
    Print #fn, "x"
    ' VB6 FileAttr(filenumber[, returntype])：returntype 缺省 1 = vbFileSystem（打开模式）
    Debug.Print "FA1=[" & FileAttr(fn) & "]"
    Debug.Print "FA2=[" & FileAttr(fn, 1) & "]"
    Close #fn
    Kill p
    Debug.Print "B668-DONE"
End Sub