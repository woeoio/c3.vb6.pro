Attribute VB_Name = "B638"
Option Explicit

' 398: With receiver itself is an As New variable / field.
'   - variable receivers (module-level / local / cross-module) keep the
'     identifier read path's auto-instantiate guard;
'   - an As New **field** read point emits a lazy ternary; that carrier is
'     borrowed, so End With must NOT release it (the field still points at it);
'   - an external COM As New field has no ternary, so the With receiver site
'     must emit its own guard.
' "No release" is probed by Class_Terminate counting (B638Shared.TermCount),
' not by reading freed memory.
Public GThing As New B638Thing

Sub Main()
    ' A: module-level As New variable as With receiver
    With GThing
        .X = 11
    End With
    Debug.Print "B638A=[" & GThing.X & "]"

    ' B: local As New variable as With receiver
    Dim loc As New B638Thing
    With loc
        .X = 22
        Debug.Print "B638B=[" & .X & "]"
    End With

    ' C: cross-module Public As New variable as With receiver
    With Shared
        .X = 44
    End With
    Debug.Print "B638C=[" & Shared.X & "]"

    ' D: As New field as bare receiver inside its own class
    Dim u As New B638User
    u.Run

    ' E/F: project-class As New field via member access; the ternary carrier is
    ' borrowed, so the field must survive End With (TermCount stays 0)
    Dim h As New B638Holder
    With h.Inner
        .X = 55
        Debug.Print "B638E=[" & .X & "]"
    End With
    Debug.Print "B638F=[" & TermCount & "]"

    ' G/H: nested With on the same borrowed As New field
    With h
        With .Inner
            .X = 66
            Debug.Print "B638G=[" & .X & "]"
        End With
    End With
    Debug.Print "B638H=[" & TermCount & "]"

    ' I: external COM As New field as With receiver (needs its own guard)
    With h.Dic
        .Add "k", 1
        Debug.Print "B638I=[" & .Count & "]"
    End With

    ' L (第400格续): 普通右值读点也必须惰性构造 —— 不经过 With 接收者那一道。
    Debug.Print "B638L=[" & h.Dic.Count & "]"

    ' J/K: With New still owns its carrier and releases it at End With
    With New B638Thing
        .X = 99
        Debug.Print "B638J=[" & .X & "]"
    End With
    Debug.Print "B638K=[" & TermCount & "]"

    Debug.Print "B638-DONE"
End Sub
