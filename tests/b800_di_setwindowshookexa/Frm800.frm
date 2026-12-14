VERSION 5.00
Begin VB.Form Frm800 
   ClientHeight    =   1200
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   1600
End
Attribute VB_Name = "Frm800"
Option Explicit
' Blade 384 (b800): a VB6 `Declare ... Alias "SetWindowsHookExA"` must reach a real RTL import
' stub. C3 turns this into vb6_di_SetWindowsHookExA + a vb6_lw_* forwarder (hand stub in
' src/rtl/core/di/vb6_di_stubs.c; the generated DI family only froze the W variant because the
' canonical full-corpus generation session never declared the A alias -> LNK2019 before this blade).
' Test-VbpBuild compiles AND links this project (does NOT run it, so no hook is ever installed).
Private Declare Function SetWindowsHookEx Lib "user32" Alias "SetWindowsHookExA" _
    (ByVal idHook As Long, ByVal lpfn As Long, ByVal hmod As Long, ByVal dwThreadId As Long) As Long
Private Sub Form_Load()
    Dim h As Long
    h = SetWindowsHookEx(2, 0, 0, 0)
    Unload Me
End Sub
