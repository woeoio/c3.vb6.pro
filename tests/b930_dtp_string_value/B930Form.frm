VERSION 5.00
Begin VB.Form B930Form 
   Caption         =   "B930Form"
   ClientHeight    =   2400
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4800
   LinkTopic       =   "Form1"
   ScaleHeight     =   2400
   ScaleWidth      =   4800
   Begin MSComCtl2.DTPicker dt1 
      Height          =   375
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   2400
   End
End
Attribute VB_Name = "B930Form"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Private Sub SetDate()
    dt1.Value = "2024-01-02"
End Sub