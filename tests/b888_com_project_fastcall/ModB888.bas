Attribute VB_Name = "ModB888"
Option Explicit

' b888: As Object ???????????????vb6_ComObject_TryInvokeFast??
' 0/1 ?????? get_* / buffer ????ByRef ????????????????
' ???????????????????? VB6 ???
Public Sub Main()
    Dim k As Object
    Dim b As Object
    Dim n As Long
    Dim d As Double
    Dim s As String
    Dim j As Long
    Dim t As Long
    Dim nm As String
    Set k = New clsKernel

    n = k.get_inputs()
    Debug.Print "B888-IN=" & CStr(n)
    d = k.get_output()
    Debug.Print "B888-OUT=" & CStr(CLng(d * 10))
    s = k.get_title()
    Debug.Print "B888-TITLE=" & s

    j = 2
    t = k.get_type(j)
    Debug.Print "B888-TYPE=" & CStr(t)
    nm = k.get_name(j)
    Debug.Print "B888-NAME=" & nm

    Set b = k.buffer
    Dim arr() As Long
    Dim w As Long
    Dim h As Long
    b.render_thumbnail arr(), w, h
    Debug.Print "B888-UB=" & CStr(UBound(arr, 1)) & "," & CStr(UBound(arr, 2))
    Debug.Print "B888-VAL=" & CStr(arr(1, 2))
    Debug.Print "B888-WH=" & CStr(w) & "," & CStr(h)

    Dim bumpVal As Long
    bumpVal = 5
    k.bump bumpVal
    Debug.Print "B888-BUMP=" & CStr(bumpVal)

    Dim sumv As Long
    sumv = k.sum3(1, 2, 3)
    Debug.Print "B888-SUM=" & CStr(sumv)
    Dim joinv As String
    joinv = k.join2("A", "B")
    Debug.Print "B888-JOIN=" & joinv

    On Error GoTo EH
    k.boom
    Debug.Print "B888-ERR=NONE"
    Exit Sub
EH:
    Debug.Print "B888-ERR=" & CStr(Err.Number)
    Debug.Print "B888-DONE"
End Sub
