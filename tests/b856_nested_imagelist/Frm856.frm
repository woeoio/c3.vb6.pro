VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form Frm856 
   BorderStyle     =   0  'None
   Caption         =   "B856"
   ClientHeight    =   2160
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4200
   LinkTopic       =   "Form1"
   ScaleHeight     =   144
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   280
   Begin VB.PictureBox picHolder 
      AutoRedraw      =   -1  'True
      Height          =   2160
      Left            =   0
      ScaleHeight     =   2160
      ScaleWidth      =   4200
      Top             =   0
      Visible         =   0   'False
      Width           =   4200
      Begin MSComctlLib.ImageList ImageList1 
         Left            =   120
         Top             =   4080
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         ImageWidth      =   9
         ImageHeight     =   9
         MaskColor       =   12632256
         _Version        =   393216
         BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
            NumListImages   =   1
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "Frm856.frx":0F63
               Key             =   "k"
            EndProperty
         EndProperty
      End
   End
End
Attribute VB_Name = "Frm856"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    Dim p As Object
    Set p = ImageList1.ListImages("k").Picture
End Sub