VERSION 5.00
Begin VB.Form FrmHidden 
   BorderStyle     =   0  'None
   Caption         =   "Hidden"
   ClientHeight    =   3000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4500
   LinkTopic       =   "Form1"
   ScaleHeight     =   3000
   ScaleWidth      =   4500
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
End
Attribute VB_Name = "FrmHidden"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Declare PtrSafe Function GetWindowLong Lib "user32" Alias "GetWindowLongW" _
    (ByVal hWnd As LongPtr, ByVal nIndex As Long) As Long

Private Function HasBit(ByVal v As Long, ByVal mask As Long) As Long
    If (v And mask) <> 0 Then HasBit = 1 Else HasBit = 0
End Function

Private Sub Form_Load()
    Dim exHide As Long, exDef As Long, exDlg As Long
    Load FrmDialog
    FrmDefault.Show
    exHide = GetWindowLong(Me.hwnd, -20)
    exDef = GetWindowLong(FrmDefault.hwnd, -20)
    exDlg = GetWindowLong(FrmDialog.hwnd, -20)
    Debug.Print "B863-HIDE-APPWIN=" & CStr(HasBit(exHide, &H40000))
    Debug.Print "B863-HIDE-TOOLWIN=" & CStr(HasBit(exHide, &H80))
    Debug.Print "B863-DEF-APPWIN=" & CStr(HasBit(exDef, &H40000))
    Debug.Print "B863-DEF-TOOLWIN=" & CStr(HasBit(exDef, &H80))
    Debug.Print "B863-DLG-APPWIN=" & CStr(HasBit(exDlg, &H40000))
    Debug.Print "B863-DLG-TOOLWIN=" & CStr(HasBit(exDlg, &H80))
    Debug.Print "B863-DONE"
    Unload FrmDialog
    Unload FrmDefault
    Unload Me
End Sub