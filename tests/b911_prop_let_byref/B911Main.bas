Option Explicit

' Regression fixture (? #305 ????): Property Let ???? VB6 ?? ByRef ??
' ????/?-?-???????? ABI ??? (???????? ? x86/x64 C2440)?
Public Sub Main()
    Dim b As B911Bar
    Set b = New B911Bar

    b.Value = 1.5
    Debug.Print "B911-1=" & b.Value

    b.Value = 7
    Debug.Print "B911-2=" & b.Value

    b.Level = 12
    Debug.Print "B911-3=" & b.Level

    b.Caption = "hi"
    Debug.Print "B911-4=" & b.Caption

    b.Value = 2.5
    b.BumpD b.Value
    Debug.Print "B911-5=" & b.Value

    b.Level = 40
    b.BumpI b.Level
    Debug.Print "B911-6=" & b.Level

    b.Caption = "ab"
    b.AddBang b.Caption
    Debug.Print "B911-7=" & b.Caption
    Debug.Print "B911-DONE"
End Sub
