Attribute VB_Name = "Main"
Option Explicit

Sub Main()
    Dim sc As Object
    Dim d As Object
    On Error Resume Next
    Set sc = CreateObject("MSScriptControl.ScriptControl")
    Debug.Print "SC0="; TypeName(sc)
    sc.Language = "Whatever"
    Debug.Print "SC-LANG="; sc.Language
    sc.AddCode "function Add3(a, b, c) { return a + b + c; }"
    Debug.Print "SC1="; sc.Run("Add3", 1, 2, 3)
    Debug.Print "SC2="; sc.Run("Add3", Array(4, 5, 6))
    Debug.Print "SC3="; sc.Eval("6 * 7")
    sc.ExecuteStatement "var g = 100;"
    Debug.Print "SC4="; sc.Eval("g"); "/"; sc.CodeObject.g
    Debug.Print "SC5="; sc.Procedures.Count; "/"; sc.Procedures(1).Name; "/"; sc.Procedures(1).NumArgs
    Debug.Print "SC6="; sc.Modules.Count; "/"; sc.Modules(1).Name
    Set d = CreateObject("Scripting.Dictionary")
    d.Add "k", 99
    sc.AddObject "Host", d, True
    sc.ExecuteStatement "Host.Add('x', 7);"
    Debug.Print "SC7="; sc.Eval("Host('x')"); "/"; sc.Eval("Host.Item('k')")
    Err.Clear
    sc.AddCode "function broken("
    Debug.Print "SC8="; Err.Number; "/"; sc.Error.Line; "/"; (Len(sc.Error.Description) > 0)
    sc.Reset
    Debug.Print "SC9="; sc.Procedures.Count
    Debug.Print "SC-DONE"
End Sub
