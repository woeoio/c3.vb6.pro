VERSION 5.00
Begin VB.UserControl Uc400 
   ClientHeight    =   600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1200
End
Attribute VB_Name = "Uc400"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Regression fixture (账 #305 第四百刀): minimal extraction of the VTableHandle.bas idiom that
' VBFlexGrid runs from UserControl_Initialize. On x64 the safe-vtable stub that vb6_ObjPtr hands
' back for a bare UC instance MUST be pointer-width: if a slot is stored as 32-bit, the
' "CopyMemory <vtable>, ByVal ObjPtr(Me), PTR_SIZE(=8)" below reads a pointer with the high dword
' lost, and the follow-on "CopyMemory <dst>, ByVal <that>, 3*PTR_SIZE(=24)" faults (read of
' 0x00000000_xxxxxxxx) -> 0xC000041D. x86 was always fine (32-bit pointers).
Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByRef Destination As Any, ByRef Source As Any, ByVal Length As Long)

Private OriginalVTableControl As LongPtr

Private Sub UserControl_Initialize()
    Dim vtbl As LongPtr
    ' ObjPtr(Me): Me is a registered UC instance whose first field is NULL, so vb6_ObjPtr
    ' returns the shared safe-vtable stub. Read it back at full pointer width.
    CopyMemory vtbl, ByVal ObjPtr(Me), Len(vtbl)
    If vtbl <> 0 Then
        ' Walk the stub as a vtable: read 3 entries at PTR_SIZE stride. Pre-fix this read faults
        ' on x64 because vtbl had its high dword zeroed.
        Dim q0 As LongPtr, q1 As LongPtr, q2 As LongPtr
        CopyMemory q0, ByVal vtbl, Len(q0)
        CopyMemory q1, ByVal (vtbl + Len(q0)), Len(q1)
        CopyMemory q2, ByVal (vtbl + Len(q0) + Len(q1)), Len(q2)
        Debug.Print "B400-VTBL-OK"
    Else
        Debug.Print "B400-VTBL-NULL"
    End If
End Sub
