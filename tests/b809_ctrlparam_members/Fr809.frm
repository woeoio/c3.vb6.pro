VERSION 5.00
Begin VB.Form Fr809 
   Caption         =   "b809 ctrl-typed param members"
   ClientHeight    =   2400
   ClientLeft      =   120
   ClientTop       =   375
   ClientWidth     =   3600
   Begin VB.ListBox List1 
      Height          =   900
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1500
   End
   Begin VB.ComboBox Combo1 
      Height          =   315
      Left            =   1800
      TabIndex        =   1
      Top             =   120
      Width           =   1500
   End
End
Attribute VB_Name = "Fr809"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' Blade 399 (b809): members of a control passed AS a param (ByVal lb As ListBox / As ComboBox).
' 387 fixed caller-side (HWND passed) + .hWnd in callee; the OTHER members (.ListCount/.List(i)/
' .ItemData(i)/.AddItem/.Clear) still fall to generic host COM -> #438 on a native ListBox.
' This fixture is the A/B target: base C3 = B809-* MISSING / app errors; fixed = all needles present.
Private Sub TakeLB(ByVal lb As ListBox)
    Dim n As Long, s As String
    n = lb.ListCount
    Debug.Print "B809-LC=" & n
    s = lb.List(1)
    Debug.Print "B809-L1=[" & s & "]"
    lb.AddItem "Added"
    Debug.Print "B809-AC=" & lb.ListCount
    lb.RemoveItem 0
    Debug.Print "B809-RM=" & lb.ListCount & "," & lb.List(0)
    lb.Clear
    Debug.Print "B809-CC=" & lb.ListCount
    If lb.hWnd <> 0 Then Debug.Print "B809-HWND-OK"
End Sub

Private Sub TakeCB(ByVal cb As ComboBox)
    cb.AddItem "X"
    cb.AddItem "Y"
    Debug.Print "B809-CBCOUNT=" & cb.ListCount
    Debug.Print "B809-CB0=[" & cb.List(0) & "]"
    cb.ItemData(cb.NewIndex) = 55
    Debug.Print "B809-CBID=" & cb.ItemData(cb.NewIndex)
End Sub

Private Sub Form_Load()
    List1.AddItem "Apple"
    List1.AddItem "Banana"
    List1.ItemData(0) = 7
    Combo1.AddItem "One"
    TakeLB List1
    TakeCB Combo1
    Debug.Print "B809-DONE"
    Unload Me
End Sub
