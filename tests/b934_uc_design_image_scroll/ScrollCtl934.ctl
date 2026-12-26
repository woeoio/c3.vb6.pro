VERSION 5.00
Begin VB.UserControl ScrollCtl934 
   ClientHeight    =   3405
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1200
   Begin VB.Label Label1 
      Caption         =   "1"
      Height          =   255
      Left            =   240
      Top             =   2280
      Width           =   600
   End
   Begin VB.Label Label6 
      Caption         =   "2"
      Height          =   255
      Left            =   240
      Top             =   2040
      Width           =   600
   End
   Begin VB.Image Thumb 
      Height          =   300
      Left            =   0
      Top             =   300
      Width           =   300
   End
   Begin VB.Image Image1 
      Height          =   120
      Left            =   0
      Top             =   0
      Width           =   900
   End
   Begin VB.Image Image2 
      Height          =   120
      Left            =   0
      Top             =   5000
      Width           =   900
   End
   Begin VB.PictureBox PicHost 
      Height          =   500
      Left            =   0
      Top             =   2600
      Width           =   1000
      Begin VB.PictureBox PicA 
         Height          =   300
         Left            =   0
         Top             =   0
         Width           =   300
      End
      Begin VB.PictureBox PicB 
         Height          =   300
         Left            =   0
         Top             =   0
         Width           =   300
      End
   End
End
Attribute VB_Name = "ScrollCtl934"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Dim Xx, yy

Private Sub UserControl_Initialize()
    Label6.Caption = "2"
    Label1.Caption = "1"
End Sub

Public Function ThumbHwnd() As LongPtr
    ThumbHwnd = Thumb.hWnd
End Function

Public Function ThumbTop() As Long
    ThumbTop = Thumb.Top
End Function

Public Function PicAHwnd() As LongPtr
    PicAHwnd = PicA.hWnd
End Function

Public Function PicBHwnd() As LongPtr
    PicBHwnd = PicB.hWnd
End Function

Private Sub Thumb_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = 1 Then
        Xx = X
        yy = Y
    End If
End Sub

Private Sub Thumb_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = 1 Then
        If Thumb.Top + Y - yy > Image1.Top And Thumb.Top + Y - yy < Image2.Top Then
            Thumb.Top = Thumb.Top + Y - yy
            Fheight = Thumb.Top - 135
            Parent.Scroll(Label6).Top = 0 - Fheight * Label1.Caption
            Debug.Print "B934-MMOVE"
        End If
    End If
End Sub

Private Sub Thumb_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Fheight = Thumb.Top - 135
    Parent.Scroll(Label6).Top = 0 - Fheight * Label1.Caption
End Sub