Attribute VB_Name = "ModB881"
Option Explicit

' b881: late-bound COM call passing an array of project-class object pointers
' (vb6_sa_ptr) ByRef. Mirrors CompositionNodes windowRender.tickLauncher_Timer:
'   Dim refs() As classFrameBuffer
'   ReDim refs(0 To ...)
'   Set refs(k) = kernel.buffer
'   node(i).kernel.render refs()
' Object pointers must not be packed into a real SAFEARRAY (SafeArrayDestroy would
' treat them as IDispatch* and Release raw instances). The project-internal bridge
' borrows the caller's descriptor directly and writes the slot back after the call.
Public Sub Main()
    Dim w As Object
    Set w = New clsWorker
    Dim r As Long

    Dim refs() As clsBuffer
    ReDim refs(0 To 0) As clsBuffer
    Set refs(0) = w.buffer
    r = w.Render(refs())
    Debug.Print "B881-VAL=" & CStr(r)

    Dim mixed() As clsBuffer
    ReDim mixed(0 To 1) As clsBuffer
    Set mixed(0) = w.buffer
    Set mixed(1) = Nothing
    r = w.Render(mixed())
    Debug.Print "B881-MIXED=" & CStr(r)

    Dim emptyone() As clsBuffer
    ReDim emptyone(0 To 0) As clsBuffer
    Set emptyone(0) = Nothing
    r = w.Render(emptyone())
    Debug.Print "B881-NOTHING=" & CStr(r)

    r = w.Grow(refs())
    Debug.Print "B881-GROWUB=" & CStr(r)
    Debug.Print "B881-GROWVAL=" & CStr(refs(1).token)
    Debug.Print "B881-DONE"
End Sub