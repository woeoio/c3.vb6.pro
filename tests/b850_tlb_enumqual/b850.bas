Attribute VB_Name = "b850"
Option Explicit

Sub Main()
    Dim a As Long
    Dim b As Long
    Dim c As Long
    ' b850: typelib ???????? Lib.EnumType.Member ????
    '   (WinSubHook.eWindowClass.PREDEFINED_BUTTON=1, .PREDEFINED_COMBOBOX=2)
    a = WinSubHook.eWindowClass.AS_WINDOWCLASS
    b = WinSubHook.eWindowClass.PREDEFINED_BUTTON
    c = WinSubHook.eWindowClass.PREDEFINED_COMBOBOX
    Debug.Print "B850=" & a & "/" & b & "/" & c
End Sub
