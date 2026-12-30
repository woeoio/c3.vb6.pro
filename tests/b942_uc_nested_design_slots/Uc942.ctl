VERSION 5.00
Begin VB.UserControl Uc942 
   ClientHeight    =   1200
   ClientWidth     =   1800
   Begin VB.PictureBox Panel1 
      Height          =   900
      Left            =   60
      Top             =   60
      Width           =   1500
      Begin VB.Label Lbl1 
         Caption         =   "init"
         Height          =   240
         Left            =   120
         Top             =   120
         Width           =   900
      End
      Begin VB.TextBox Txt 
         Height          =   240
         Index           =   0
         Left            =   120
         Top             =   420
         Width           =   1200
      End
   End
End
Attribute VB_Name = "Uc942"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' b942: APIBible MyMultiTextBox puts Combo1/TxtShow/mbnClose inside Panel.
' Nested designer children need per-instance design slots and control-array
' tables just like top-level children; otherwise multiple UserControl
' instances share file-level statics (last-created instance wins).
Public Sub SetAll(ByVal lbl As String, ByVal txt As String)
    Lbl1.Caption = lbl
    Txt(0).Text = txt
End Sub

Public Function GetLbl() As String
    GetLbl = Lbl1.Caption
End Function

Public Function GetTxt() As String
    GetTxt = Txt(0).Text
End Function
