VERSION 5.00
Begin VB.UserControl iScroll 
   ClientHeight    =   3405
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1200
   ScaleHeight     =   3405
   ScaleWidth      =   1200
   ToolboxBitmap   =   "iScroll.ctx":0000
   Begin VB.Label Label2 
      Caption         =   "1"
      Height          =   255
      Left            =   240
      TabIndex        =   2
      Top             =   1680
      Width           =   615
   End
   Begin VB.Image Thumb 
      Height          =   525
      Left            =   10
      Picture         =   "iScroll.ctx":0312
      Top             =   240
      Width           =   195
   End
   Begin VB.Label Label1 
      Caption         =   "2"
      Height          =   255
      Left            =   240
      TabIndex        =   1
      Top             =   2280
      Width           =   855
   End
   Begin VB.Label Label6 
      Caption         =   "0"
      Height          =   255
      Left            =   240
      TabIndex        =   0
      Top             =   2040
      Width           =   615
   End
   Begin VB.Image Thumb2 
      Appearance      =   0  'Flat
      Height          =   360
      Left            =   840
      Picture         =   "iScroll.ctx":0828
      Top             =   360
      Width           =   195
   End
   Begin VB.Image Arrow 
      Height          =   255
      Index           =   1
      Left            =   0
      Picture         =   "iScroll.ctx":0CAC
      Top             =   3120
      Width           =   225
   End
   Begin VB.Image Arrow 
      Height          =   390
      Index           =   0
      Left            =   0
      Picture         =   "iScroll.ctx":101E
      Top             =   2760
      Width           =   225
   End
   Begin VB.Image Picture5 
      Height          =   315
      Left            =   0
      Picture         =   "iScroll.ctx":1540
      Stretch         =   -1  'True
      Top             =   240
      Width           =   225
   End
   Begin VB.Image Image1 
      Height          =   120
      Left            =   0
      Top             =   120
      Width           =   825
   End
   Begin VB.Image Image3 
      Height          =   240
      Left            =   0
      Picture         =   "iScroll.ctx":182E
      Top             =   0
      Width           =   225
   End
   Begin VB.Image Image2 
      Height          =   135
      Left            =   0
      Top             =   2520
      Width           =   975
   End
End
Attribute VB_Name = "iScroll"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'****************************************************************************
'人人为我，我为人人
'枕善居汉化收藏整理
'发布日期：05/04/22
'描  述：仿 Mac X风格滚动条
'网  站：http://www.mndsoft.com/blog/
'e-mail：mnd@mndsoft.com
'OICQ  : 88382850
'****************************************************************************

Dim Xx, yy

'私有图片
Public Property Get PicIndex() As String
    PicIndex = Label6.Caption
End Property

Public Property Let PicIndex(ByVal New_PicIndex As String)
    Label6.Caption() = New_PicIndex
    PropertyChanged "PicIndex"
End Property

Public Property Get Mtype() As String
    Mtype = Label2.Caption
End Property

Public Property Let Mtype(ByVal New_Mtype As String)
    Label2.Caption() = New_Mtype
    PropertyChanged "Type"
End Property

Public Property Get Scroll() As String
    Scroll = Label1.Caption
End Property

Public Property Let Scroll(ByVal New_Scroll As String)
    Label1.Caption() = New_Scroll
    PropertyChanged "Scroll"
End Property

Private Sub Thumb_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    On Error Resume Next
    If Button = 1 Then
        Xx = X
        yy = Y
    End If
End Sub

Private Sub Thumb_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)

    On Error Resume Next
    If Button = 1 Then
    
        If Thumb.Top + Y - yy > Image1.Top And Thumb.Top + Y - yy < Image2.Top Then
        
            Thumb.Top = Thumb.Top + Y - yy
            Fheight = Thumb.Top - 135
            Parent.Scroll(Label6).Top = 0 - Fheight * Label1.Caption
        
        End If
    End If
End Sub

Private Sub Thumb_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    On Error Resume Next
    Fheight = Thumb.Top - 135 '- Arrow(0).Height
    Parent.Scroll(Label6).Top = 0 - Fheight * Label1.Caption
End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
    Label6.Caption = PropBag.ReadProperty("PicIndex", "0")
    Label1.Caption = PropBag.ReadProperty("Scroll", "100")
    Label2.Caption = PropBag.ReadProperty("Type", "1")
End Sub

Private Sub UserControl_WriteProperties(PropBag As PropertyBag)
    Call PropBag.WriteProperty("PicIndex", Label6.Caption, "")
    Call PropBag.WriteProperty("Scroll", Label1.Caption, "")
    Call PropBag.WriteProperty("Type", Label2.Caption, "")
End Sub

Private Sub UserControl_Resize()
    On Error Resume Next
    If Label2 = 0 Then Thumb.Picture = Thumb2.Picture
    'Picture3.Width = UserControl.Width
    Picture5.Height = UserControl.Height - (Arrow(0).Height + Arrow(1).Height)
    Arrow(0).Top = Picture5.Height
    Arrow(1).Top = Picture5.Height + Arrow(0).Height
    Image2.Top = Picture5.Height - Arrow(0).Height + 100
End Sub
