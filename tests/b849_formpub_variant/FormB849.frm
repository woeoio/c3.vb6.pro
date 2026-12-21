VERSION 5.00
Begin VB.Form FormB849 
   Caption         =   "FormB849"
   ClientHeight    =   3000
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4680
   Begin VB.CommandButton Command1 
      Caption         =   "Go"
      Height          =   495
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1215
   End
End
Attribute VB_Name = "FormB849"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' b849: a PUBLIC function returning Variant (an object) must dispatch as a direct
'   VARIANT handoff, not vb6_VariantFromValue((int32_t)(...)) (that C2440'd).
Public Function pv() As Variant
    Set pv = Command1
End Function

Private Sub Command1_Click()
    Debug.Print "B849-ok"
End Sub
