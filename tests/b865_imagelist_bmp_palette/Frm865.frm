VERSION 5.00
Begin VB.Form Frm865 
   Caption         =   "B865"
   ClientHeight    =   300
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   900
   LinkTopic       =   "Form1"
   ScaleHeight     =   300
   ScaleWidth      =   900
   StartUpPosition =   3  'Windows Default
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   0
      Top             =   0
      ImageWidth      =   4
      ImageHeight     =   4
      ListImages
         .ListImage(1, "p8", "B865.frx":00000000)
      End
   End
   Begin VB.PictureBox Picture1 
      AutoRedraw      =   -1  'True
      Height          =   300
      Left            =   600
      ScaleHeight     =   255
      ScaleWidth      =   255
      Top             =   0
      Width           =   300
   End
   Begin VB.PictureBox Picture2 
      AutoRedraw      =   -1  'True
      Height          =   300
      Left            =   900
      ScaleHeight     =   255
      ScaleWidth      =   255
      Top             =   360
      Width           =   300
   End
End
Attribute VB_Name = "Frm865"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Declare PtrSafe Function GetPixel Lib "gdi32" (ByVal hdc As LongPtr, ByVal x As Long, ByVal y As Long) As Long

Private Sub Form_Load()
    Picture1.ScaleMode = 3
    Picture2.ScaleMode = 3
    Set Picture1.Picture = ImageList1.ListImages("p8").Picture
    Picture1.Refresh
    Debug.Print "B865-PIC=" & CStr(GetPixel(Picture1.hdc, 0, 0))
    ImageList1.ListImages("p8").Draw Picture2.hdc, 0, 0
    Debug.Print "B865-DRAW=" & CStr(GetPixel(Picture2.hdc, 0, 0))
    Debug.Print "B865-DONE"
    Unload Me
End Sub