VERSION 5.00
Begin VB.Form Form945 
   Caption         =   "b945"
   ClientHeight    =   2000
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   3000
   Begin b945.Uc945 Uc9451 
      Height          =   600
      Left            =   120
      Top             =   120
      Width           =   1200
   End
End
Attribute VB_Name = "Form945"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Implements I945

Private Sub Form_Load()
    Dim h As New Holder945
    Uc9451.TriggerUp
    Set h.Cb = Me
    Debug.Print "B945-IFSET=" & CStr(h.Fire())
End Sub

Private Function I945_Value() As Long
    I945_Value = 4242
End Function

Private Sub Uc9451_Action(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Debug.Print "B945-EVENT=" & CStr(Button) & ":" & CStr(Shift) & ":" & CStr(CInt(X * 10)) & ":" & CStr(CInt(Y * 10))
End Sub