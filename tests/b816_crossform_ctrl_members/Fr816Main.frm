VERSION 5.00
Begin VB.Form Fr816Main 
   Caption         =   "b816 main"
   ClientHeight    =   2400
   ClientLeft      =   120
   ClientTop       =   375
   ClientWidth     =   3600
   LinkTopic       =   "Form1"
   ScaleHeight     =   2400
   ScaleWidth      =   3600
   StartUpPosition =   3  'Windows Default
   Begin VB.ListBox List1 
      Height          =   900
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1500
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Left            =   1800
      TabIndex        =   1
      Text            =   "0"
      Top             =   120
      Width           =   1500
   End
End
Attribute VB_Name = "Fr816Main"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' b816 (ledger 305-NNN): AnimationForm demo flow.
' 1) Single-select ListBox: `Selected(0) = True` must set the current item (ListIndex=0,
'    Selected(0)=True, Selected(1)=False) and `Selected(0) = False` is a no-op.
'    Old RTL used LB_SETSEL/LB_GETSEL, which Win32 ignores on a single-select list.
' 2) Cross-form control reads from Fr816Test: `Fr816Main.List1.ListIndex/ListCount`
'    used to hit host GetProp 438; `Val(Fr816Main.Text1)` passed the raw HWND as BSTR.
' 3) Cross-form ListIndex write (`Fr816Main.List1.ListIndex = 1`) must stick.
Private Sub Form_Load()
    List1.AddItem "Alpha"
    List1.AddItem "Beta"
    Text1.Text = "11"
    List1.Selected(0) = True
    If List1.Selected(0) Then Debug.Print "B816-SEL0=1" Else Debug.Print "B816-SEL0=0"
    If List1.Selected(1) Then Debug.Print "B816-SEL1=1" Else Debug.Print "B816-SEL1=0"
    Debug.Print "B816-IDX0=" & CStr(List1.ListIndex)
    Debug.Print "B816-COUNT=" & CStr(List1.ListCount)
    List1.Selected(0) = False
    Debug.Print "B816-STILL=" & CStr(List1.ListIndex)
    Fr816Test.RunChecks
    Debug.Print "B816-DONE"
    Unload Me
End Sub
