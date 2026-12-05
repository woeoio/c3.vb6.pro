Attribute VB_Name = "B281Main"
Option Explicit

Public Sub Main()
    On Error Resume Next
    Dim v As Variant

    ' C 族: `Case Is <op> Null` 与 `Case a To Null` 在定型主语上的口径
    Err.Clear
    Select Case 1
    Case Is = Null
        Debug.Print "C1|is|" & CStr(Err.Number)
    Case Else
        Debug.Print "C1|E|" & CStr(Err.Number)
    End Select

    Err.Clear
    Select Case 1
    Case Is > Null
        Debug.Print "C2|is|" & CStr(Err.Number)
    Case Else
        Debug.Print "C2|E|" & CStr(Err.Number)
    End Select

    Err.Clear
    Select Case 1
    Case 0 To Null
        Debug.Print "C3|hit|" & CStr(Err.Number)
    Case Else
        Debug.Print "C3|E|" & CStr(Err.Number)
    End Select

    Err.Clear
    Select Case 1
    Case Null To 5
        Debug.Print "C4|hit|" & CStr(Err.Number)
    Case Else
        Debug.Print "C4|E|" & CStr(Err.Number)
    End Select

    Err.Clear
    Select Case "a"
    Case Is = Null
        Debug.Print "C5|is|" & CStr(Err.Number)
    Case Else
        Debug.Print "C5|E|" & CStr(Err.Number)
    End Select

    Err.Clear
    Select Case 1.5
    Case Is = Null
        Debug.Print "C6|is|" & CStr(Err.Number)
    Case Else
        Debug.Print "C6|E|" & CStr(Err.Number)
    End Select

    Err.Clear
    Select Case Null
    Case Is = Null
        Debug.Print "C7|is|" & CStr(Err.Number)
    Case Else
        Debug.Print "C7|E|" & CStr(Err.Number)
    End Select

    Err.Clear
    Select Case True
    Case Is = Null
        Debug.Print "C8|is|" & CStr(Err.Number)
    Case Else
        Debug.Print "C8|E|" & CStr(Err.Number)
    End Select

    v = Null
    Err.Clear
    Select Case v
    Case Is = Null
        Debug.Print "C9|is|" & CStr(Err.Number)
    Case Else
        Debug.Print "C9|E|" & CStr(Err.Number)
    End Select

    Err.Clear
    Select Case 1
    Case Is >= Null
        Debug.Print "C10|is|" & CStr(Err.Number)
    Case Else
        Debug.Print "C10|E|" & CStr(Err.Number)
    End Select

    ' D 族: 其余算子、多值标签、以及「先命中的支获胜」
    Err.Clear
    Select Case 1
    Case Is <> Null
        Debug.Print "D1|is|" & CStr(Err.Number)
    Case Else
        Debug.Print "D1|E|" & CStr(Err.Number)
    End Select

    Err.Clear
    Select Case "a"
    Case "a" To Null
        Debug.Print "D2|hit|" & CStr(Err.Number)
    Case Else
        Debug.Print "D2|E|" & CStr(Err.Number)
    End Select

    Err.Clear
    Select Case 1
    Case Is < Null, 99
        Debug.Print "D3|hit|" & CStr(Err.Number)
    Case Else
        Debug.Print "D3|E|" & CStr(Err.Number)
    End Select

    Err.Clear
    Select Case 1
    Case 5
        Debug.Print "D4|5|" & CStr(Err.Number)
    Case Is = Null
        Debug.Print "D4|is|" & CStr(Err.Number)
    Case Else
        Debug.Print "D4|E|" & CStr(Err.Number)
    End Select

    Err.Clear
    Select Case 2
    Case 2
        Debug.Print "D5|2|" & CStr(Err.Number)
    Case Is = Null
        Debug.Print "D5|is|" & CStr(Err.Number)
    Case Else
        Debug.Print "D5|E|" & CStr(Err.Number)
    End Select
End Sub
