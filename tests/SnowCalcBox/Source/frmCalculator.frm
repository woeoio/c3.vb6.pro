VERSION 5.00
Begin VB.Form frmCalculator 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00DC5E24&
   BorderStyle     =   0  'None
   Caption         =   " "
   ClientHeight    =   8535
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   2475
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   569
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   165
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  '´°¿ÚÈ±Ê¡
   Begin pSnowCalcBox.SnowCalcButton cmdCE 
      Height          =   300
      Left            =   1575
      ToolTipText     =   "E"
      Top             =   600
      Width           =   300
      _ExtentX        =   529
      _ExtentY        =   529
      PictureMouseOn  =   "frmCalculator.frx":0000
      PictureDown     =   "frmCalculator.frx":075A
      Picture         =   "frmCalculator.frx":0E6C
      Caption         =   "CE"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   16777215
      BackColor       =   14442020
   End
   Begin pSnowCalcBox.SnowCalcButton cmdOp 
      Height          =   300
      Index           =   3
      Left            =   1575
      Top             =   960
      Width           =   300
      _ExtentX        =   529
      _ExtentY        =   529
      PictureMouseOn  =   "frmCalculator.frx":15C6
      PictureDown     =   "frmCalculator.frx":1D20
      Picture         =   "frmCalculator.frx":2432
      Caption         =   "£­"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   16777215
      BackColor       =   14442020
   End
   Begin pSnowCalcBox.SnowCalcButton cmdOp 
      Height          =   300
      Index           =   0
      Left            =   1575
      Top             =   1320
      Width           =   300
      _ExtentX        =   529
      _ExtentY        =   529
      PictureMouseOn  =   "frmCalculator.frx":2B8C
      PictureDown     =   "frmCalculator.frx":32E6
      Picture         =   "frmCalculator.frx":39F8
      Caption         =   "¡Â"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   16777215
      BackColor       =   14442020
   End
   Begin pSnowCalcBox.SnowCalcButton cmdPerc 
      Height          =   300
      Left            =   1575
      Top             =   1680
      Width           =   300
      _ExtentX        =   529
      _ExtentY        =   529
      PictureMouseOn  =   "frmCalculator.frx":4152
      PictureDown     =   "frmCalculator.frx":48AC
      Picture         =   "frmCalculator.frx":4FBE
      Caption         =   "£¥"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   16777215
      BackColor       =   14442020
   End
   Begin pSnowCalcBox.SnowCalcButton cmdNum 
      Height          =   300
      Index           =   7
      Left            =   120
      Top             =   600
      Width           =   300
      _ExtentX        =   529
      _ExtentY        =   529
      PictureMouseOn  =   "frmCalculator.frx":5718
      PictureDown     =   "frmCalculator.frx":5E72
      Picture         =   "frmCalculator.frx":6584
      Caption         =   "7"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   16777215
      BackColor       =   14442020
   End
   Begin pSnowCalcBox.SnowCalcButton cmdNum 
      Height          =   300
      Index           =   8
      Left            =   480
      Top             =   600
      Width           =   300
      _ExtentX        =   529
      _ExtentY        =   529
      PictureMouseOn  =   "frmCalculator.frx":6CDE
      PictureDown     =   "frmCalculator.frx":7438
      Picture         =   "frmCalculator.frx":7B4A
      Caption         =   "8"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   16777215
      BackColor       =   14442020
   End
   Begin pSnowCalcBox.SnowCalcButton cmdNum 
      Height          =   300
      Index           =   9
      Left            =   840
      Top             =   600
      Width           =   300
      _ExtentX        =   529
      _ExtentY        =   529
      PictureMouseOn  =   "frmCalculator.frx":82A4
      PictureDown     =   "frmCalculator.frx":89FE
      Picture         =   "frmCalculator.frx":9110
      Caption         =   "9"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   16777215
      BackColor       =   14442020
   End
   Begin pSnowCalcBox.SnowCalcButton cmdC 
      Height          =   300
      Left            =   1200
      ToolTipText     =   "C"
      Top             =   600
      Width           =   300
      _ExtentX        =   529
      _ExtentY        =   529
      PictureMouseOn  =   "frmCalculator.frx":986A
      PictureDown     =   "frmCalculator.frx":9FC4
      Picture         =   "frmCalculator.frx":A6D6
      Caption         =   "C"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   16777215
      BackColor       =   14442020
   End
   Begin pSnowCalcBox.SnowCalcButton cmdNum 
      Height          =   300
      Index           =   4
      Left            =   120
      Top             =   960
      Width           =   300
      _ExtentX        =   529
      _ExtentY        =   529
      PictureMouseOn  =   "frmCalculator.frx":AE30
      PictureDown     =   "frmCalculator.frx":B58A
      Picture         =   "frmCalculator.frx":BC9C
      Caption         =   "4"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   16777215
      BackColor       =   14442020
   End
   Begin pSnowCalcBox.SnowCalcButton cmdNum 
      Height          =   300
      Index           =   5
      Left            =   480
      Top             =   960
      Width           =   300
      _ExtentX        =   529
      _ExtentY        =   529
      PictureMouseOn  =   "frmCalculator.frx":C3F6
      PictureDown     =   "frmCalculator.frx":CB50
      Picture         =   "frmCalculator.frx":D262
      Caption         =   "5"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   16777215
      BackColor       =   14442020
   End
   Begin pSnowCalcBox.SnowCalcButton cmdNum 
      Height          =   300
      Index           =   6
      Left            =   840
      Top             =   960
      Width           =   300
      _ExtentX        =   529
      _ExtentY        =   529
      PictureMouseOn  =   "frmCalculator.frx":D9BC
      PictureDown     =   "frmCalculator.frx":E116
      Picture         =   "frmCalculator.frx":E828
      Caption         =   "6"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   16777215
      BackColor       =   14442020
   End
   Begin pSnowCalcBox.SnowCalcButton cmdOp 
      Height          =   300
      Index           =   1
      Left            =   1200
      Top             =   960
      Width           =   300
      _ExtentX        =   529
      _ExtentY        =   529
      PictureMouseOn  =   "frmCalculator.frx":EF82
      PictureDown     =   "frmCalculator.frx":F6DC
      Picture         =   "frmCalculator.frx":FDEE
      Caption         =   "£«"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   16777215
      BackColor       =   14442020
   End
   Begin pSnowCalcBox.SnowCalcButton cmdNum 
      Height          =   300
      Index           =   1
      Left            =   120
      Top             =   1320
      Width           =   300
      _ExtentX        =   529
      _ExtentY        =   529
      PictureMouseOn  =   "frmCalculator.frx":10548
      PictureDown     =   "frmCalculator.frx":10CA2
      Picture         =   "frmCalculator.frx":113B4
      Caption         =   "1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   16777215
      BackColor       =   14442020
   End
   Begin pSnowCalcBox.SnowCalcButton cmdNum 
      Height          =   300
      Index           =   2
      Left            =   480
      Top             =   1320
      Width           =   300
      _ExtentX        =   529
      _ExtentY        =   529
      PictureMouseOn  =   "frmCalculator.frx":11B0E
      PictureDown     =   "frmCalculator.frx":12268
      Picture         =   "frmCalculator.frx":1297A
      Caption         =   "2"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   16777215
      BackColor       =   14442020
   End
   Begin pSnowCalcBox.SnowCalcButton cmdNum 
      Height          =   300
      Index           =   3
      Left            =   840
      Top             =   1320
      Width           =   300
      _ExtentX        =   529
      _ExtentY        =   529
      PictureMouseOn  =   "frmCalculator.frx":130D4
      PictureDown     =   "frmCalculator.frx":1382E
      Picture         =   "frmCalculator.frx":13F40
      Caption         =   "3"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   16777215
      BackColor       =   14442020
   End
   Begin pSnowCalcBox.SnowCalcButton cmdOp 
      Height          =   300
      Index           =   2
      Left            =   1200
      Top             =   1320
      Width           =   300
      _ExtentX        =   529
      _ExtentY        =   529
      PictureMouseOn  =   "frmCalculator.frx":1469A
      PictureDown     =   "frmCalculator.frx":14DF4
      Picture         =   "frmCalculator.frx":15506
      Caption         =   "¡Á"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   16777215
      BackColor       =   14442020
   End
   Begin pSnowCalcBox.SnowCalcButton cmdNum 
      Height          =   300
      Index           =   0
      Left            =   480
      Top             =   1680
      Width           =   300
      _ExtentX        =   529
      _ExtentY        =   529
      PictureMouseOn  =   "frmCalculator.frx":15C60
      PictureDown     =   "frmCalculator.frx":163BA
      Picture         =   "frmCalculator.frx":16ACC
      Caption         =   "0"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   16777215
      BackColor       =   14442020
   End
   Begin pSnowCalcBox.SnowCalcButton cmdDecimal 
      Height          =   300
      Left            =   840
      Top             =   1680
      Width           =   300
      _ExtentX        =   529
      _ExtentY        =   529
      PictureMouseOn  =   "frmCalculator.frx":17226
      PictureDown     =   "frmCalculator.frx":17980
      Picture         =   "frmCalculator.frx":18092
      Caption         =   "."
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   16777215
      BackColor       =   14442020
   End
   Begin pSnowCalcBox.SnowCalcButton cmdOp 
      Height          =   300
      Index           =   4
      Left            =   1200
      ToolTipText     =   "Space"
      Top             =   1680
      Width           =   300
      _ExtentX        =   529
      _ExtentY        =   529
      PictureMouseOn  =   "frmCalculator.frx":187EC
      PictureDown     =   "frmCalculator.frx":18F46
      Picture         =   "frmCalculator.frx":19658
      Caption         =   "£½"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   16777215
      BackColor       =   14442020
   End
   Begin pSnowCalcBox.SnowCalcButton cmdOk 
      Height          =   300
      Left            =   2040
      ToolTipText     =   "Enter"
      Top             =   600
      Width           =   300
      _ExtentX        =   529
      _ExtentY        =   529
      PictureMouseOn  =   "frmCalculator.frx":19DB2
      PictureDown     =   "frmCalculator.frx":1A50C
      Picture         =   "frmCalculator.frx":1AC1E
      Caption         =   "¡Ì"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   16777215
      BackColor       =   14442020
   End
   Begin pSnowCalcBox.SnowCalcButton cmdCancel 
      Height          =   300
      Left            =   2040
      ToolTipText     =   "Esc"
      Top             =   960
      Width           =   300
      _ExtentX        =   529
      _ExtentY        =   529
      PictureMouseOn  =   "frmCalculator.frx":1B378
      PictureDown     =   "frmCalculator.frx":1BAD2
      Picture         =   "frmCalculator.frx":1C1E4
      Caption         =   "¡Á"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   16777215
      BackColor       =   14442020
   End
   Begin pSnowCalcBox.SnowCalcButton cmdNum 
      Height          =   300
      Index           =   10
      Left            =   120
      Top             =   1680
      Width           =   300
      _ExtentX        =   529
      _ExtentY        =   529
      PictureMouseOn  =   "frmCalculator.frx":1C93E
      PictureDown     =   "frmCalculator.frx":1D098
      Picture         =   "frmCalculator.frx":1D7AA
      Caption         =   "00"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   16777215
      BackColor       =   14442020
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   62
      Left            =   2280
      Picture         =   "frmCalculator.frx":1DF04
      Top             =   6000
      Visible         =   0   'False
      Width           =   1410
   End
   Begin VB.Image imgButton 
      Height          =   300
      Index           =   61
      Left            =   2040
      Picture         =   "frmCalculator.frx":1F692
      Top             =   6000
      Visible         =   0   'False
      Width           =   1395
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   60
      Left            =   1800
      Picture         =   "frmCalculator.frx":20CB4
      Top             =   6000
      Visible         =   0   'False
      Width           =   1410
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   50
      Left            =   2280
      Picture         =   "frmCalculator.frx":22442
      Top             =   5040
      Visible         =   0   'False
      Width           =   1380
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   53
      Left            =   2280
      Picture         =   "frmCalculator.frx":23B28
      Top             =   5280
      Visible         =   0   'False
      Width           =   1380
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   56
      Left            =   2280
      Picture         =   "frmCalculator.frx":2520E
      Top             =   5520
      Visible         =   0   'False
      Width           =   1380
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   59
      Left            =   2280
      Picture         =   "frmCalculator.frx":268F4
      Top             =   5760
      Visible         =   0   'False
      Width           =   1380
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   58
      Left            =   2040
      Picture         =   "frmCalculator.frx":27FDA
      Top             =   5760
      Visible         =   0   'False
      Width           =   1380
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   55
      Left            =   2040
      Picture         =   "frmCalculator.frx":296C0
      Top             =   5520
      Visible         =   0   'False
      Width           =   1380
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   52
      Left            =   2040
      Picture         =   "frmCalculator.frx":2ADA6
      Top             =   5280
      Visible         =   0   'False
      Width           =   1380
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   49
      Left            =   2040
      Picture         =   "frmCalculator.frx":2C48C
      Top             =   5040
      Visible         =   0   'False
      Width           =   1380
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   48
      Left            =   1800
      Picture         =   "frmCalculator.frx":2DB72
      Top             =   5040
      Visible         =   0   'False
      Width           =   1380
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   51
      Left            =   1800
      Picture         =   "frmCalculator.frx":2F258
      Top             =   5280
      Visible         =   0   'False
      Width           =   1380
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   54
      Left            =   1800
      Picture         =   "frmCalculator.frx":3093E
      Top             =   5520
      Visible         =   0   'False
      Width           =   1380
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   57
      Left            =   1800
      Picture         =   "frmCalculator.frx":32024
      Top             =   5760
      Visible         =   0   'False
      Width           =   1380
   End
   Begin VB.Image imgButton 
      Height          =   240
      Index           =   42
      Left            =   1800
      Picture         =   "frmCalculator.frx":3370A
      Top             =   4440
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.Image imgButton 
      Height          =   240
      Index           =   43
      Left            =   2040
      Picture         =   "frmCalculator.frx":33A4C
      Top             =   4440
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.Image imgButton 
      Height          =   240
      Index           =   44
      Left            =   2280
      Picture         =   "frmCalculator.frx":33D8E
      Top             =   4440
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.Image imgButton 
      Height          =   300
      Index           =   45
      Left            =   1800
      Picture         =   "frmCalculator.frx":340D0
      Top             =   4680
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Image imgButton 
      Height          =   300
      Index           =   46
      Left            =   2040
      Picture         =   "frmCalculator.frx":34572
      Top             =   4680
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Image imgButton 
      Height          =   300
      Index           =   47
      Left            =   2280
      Picture         =   "frmCalculator.frx":34A14
      Top             =   4680
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Image imgButton 
      Height          =   330
      Index           =   39
      Left            =   1800
      Picture         =   "frmCalculator.frx":34EB6
      Top             =   4080
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Image imgButton 
      Height          =   330
      Index           =   41
      Left            =   2280
      Picture         =   "frmCalculator.frx":353C8
      Top             =   4080
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Image imgButton 
      Height          =   330
      Index           =   40
      Left            =   2040
      Picture         =   "frmCalculator.frx":358DA
      Top             =   4080
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   34
      Left            =   2040
      Picture         =   "frmCalculator.frx":35DEC
      Top             =   3360
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   35
      Left            =   2280
      Picture         =   "frmCalculator.frx":362C6
      Top             =   3360
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   33
      Left            =   1800
      Picture         =   "frmCalculator.frx":367A0
      Top             =   3360
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   37
      Left            =   2040
      Picture         =   "frmCalculator.frx":36C7A
      Top             =   3720
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   38
      Left            =   2280
      Picture         =   "frmCalculator.frx":37154
      Top             =   3720
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   36
      Left            =   1800
      Picture         =   "frmCalculator.frx":3762E
      Top             =   3720
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   30
      Left            =   840
      Picture         =   "frmCalculator.frx":37B08
      Top             =   6960
      Visible         =   0   'False
      Width           =   315
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   32
      Left            =   1560
      Picture         =   "frmCalculator.frx":3808A
      Top             =   6960
      Visible         =   0   'False
      Width           =   315
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   31
      Left            =   1200
      Picture         =   "frmCalculator.frx":3860C
      Top             =   6960
      Visible         =   0   'False
      Width           =   315
   End
   Begin VB.Image imgButton 
      Height          =   360
      Index           =   28
      Left            =   1200
      Picture         =   "frmCalculator.frx":38B8E
      Top             =   6600
      Visible         =   0   'False
      Width           =   360
   End
   Begin VB.Image imgButton 
      Height          =   360
      Index           =   27
      Left            =   840
      Picture         =   "frmCalculator.frx":39290
      Top             =   6600
      Visible         =   0   'False
      Width           =   360
   End
   Begin VB.Image imgButton 
      Height          =   360
      Index           =   29
      Left            =   1560
      Picture         =   "frmCalculator.frx":39992
      Top             =   6600
      Visible         =   0   'False
      Width           =   360
   End
   Begin VB.Image imgButton 
      Height          =   360
      Index           =   26
      Left            =   1560
      Picture         =   "frmCalculator.frx":3A094
      Top             =   6240
      Visible         =   0   'False
      Width           =   360
   End
   Begin VB.Image imgButton 
      Height          =   360
      Index           =   24
      Left            =   840
      Picture         =   "frmCalculator.frx":3A796
      Top             =   6240
      Visible         =   0   'False
      Width           =   360
   End
   Begin VB.Image imgButton 
      Height          =   360
      Index           =   25
      Left            =   1200
      Picture         =   "frmCalculator.frx":3AE98
      Top             =   6240
      Visible         =   0   'False
      Width           =   360
   End
   Begin VB.Image imgButton 
      Height          =   375
      Index           =   21
      Left            =   840
      Picture         =   "frmCalculator.frx":3B59A
      Top             =   5880
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Image imgButton 
      Height          =   375
      Index           =   22
      Left            =   1200
      Picture         =   "frmCalculator.frx":3BD48
      Top             =   5880
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Image imgButton 
      Height          =   375
      Index           =   23
      Left            =   1560
      Picture         =   "frmCalculator.frx":3C4F6
      Top             =   5880
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Image imgButton 
      Height          =   375
      Index           =   17
      Left            =   1560
      Picture         =   "frmCalculator.frx":3CCA4
      Top             =   5160
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Image imgButton 
      Height          =   360
      Index           =   16
      Left            =   1200
      Picture         =   "frmCalculator.frx":3D3EE
      Top             =   5160
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Image imgButton 
      Height          =   375
      Index           =   15
      Left            =   840
      Picture         =   "frmCalculator.frx":3DAF0
      Top             =   5160
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Image imgButton 
      Height          =   375
      Index           =   20
      Left            =   1560
      Picture         =   "frmCalculator.frx":3E23A
      Top             =   5520
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Image imgButton 
      Height          =   360
      Index           =   19
      Left            =   1200
      Picture         =   "frmCalculator.frx":3E984
      Top             =   5520
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Image imgButton 
      Height          =   375
      Index           =   18
      Left            =   840
      Picture         =   "frmCalculator.frx":3F086
      Top             =   5520
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Image imgRight2 
      Height          =   2430
      Index           =   6
      Left            =   720
      Picture         =   "frmCalculator.frx":3F7D0
      Top             =   5760
      Width           =   60
   End
   Begin VB.Image imgRight2 
      Height          =   2430
      Index           =   5
      Left            =   600
      Picture         =   "frmCalculator.frx":3FFAA
      Top             =   5760
      Width           =   60
   End
   Begin VB.Image imgLeft2 
      Height          =   2430
      Index           =   6
      Left            =   720
      Picture         =   "frmCalculator.frx":40784
      Top             =   3360
      Width           =   75
   End
   Begin VB.Image imgLeft2 
      Height          =   2430
      Index           =   5
      Left            =   600
      Picture         =   "frmCalculator.frx":411E6
      Top             =   3360
      Width           =   75
   End
   Begin VB.Image imgTitle2 
      Height          =   90
      Index           =   6
      Left            =   0
      Picture         =   "frmCalculator.frx":41C48
      Top             =   3240
      Visible         =   0   'False
      Width           =   1485
   End
   Begin VB.Image imgTitle2 
      Height          =   90
      Index           =   5
      Left            =   0
      Picture         =   "frmCalculator.frx":42392
      Top             =   3120
      Visible         =   0   'False
      Width           =   1485
   End
   Begin VB.Image imgRight2 
      Height          =   2430
      Index           =   4
      Left            =   480
      Picture         =   "frmCalculator.frx":42ADC
      Top             =   5760
      Width           =   60
   End
   Begin VB.Image imgLeft2 
      Height          =   2430
      Index           =   4
      Left            =   480
      Picture         =   "frmCalculator.frx":432B6
      Top             =   3360
      Width           =   75
   End
   Begin VB.Image imgTitle2 
      Height          =   90
      Index           =   4
      Left            =   0
      Picture         =   "frmCalculator.frx":43D18
      Top             =   3000
      Visible         =   0   'False
      Width           =   1485
   End
   Begin VB.Image imgButton 
      Height          =   375
      Index           =   14
      Left            =   1560
      Picture         =   "frmCalculator.frx":44462
      Top             =   4800
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Image imgButton 
      Height          =   360
      Index           =   13
      Left            =   1200
      Picture         =   "frmCalculator.frx":44BAC
      Top             =   4800
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Image imgButton 
      Height          =   375
      Index           =   12
      Left            =   840
      Picture         =   "frmCalculator.frx":452AE
      Top             =   4800
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Image imgTitle2 
      Height          =   90
      Index           =   3
      Left            =   0
      Picture         =   "frmCalculator.frx":459F8
      Top             =   2880
      Visible         =   0   'False
      Width           =   1485
   End
   Begin VB.Image imgRight2 
      Height          =   2430
      Index           =   3
      Left            =   360
      Picture         =   "frmCalculator.frx":46142
      Top             =   5760
      Width           =   60
   End
   Begin VB.Image imgLeft2 
      Height          =   2430
      Index           =   3
      Left            =   360
      Picture         =   "frmCalculator.frx":4691C
      Top             =   3360
      Width           =   75
   End
   Begin VB.Image imgButton 
      Height          =   375
      Index           =   11
      Left            =   1560
      Picture         =   "frmCalculator.frx":4737E
      Top             =   4440
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Image imgButton 
      Height          =   360
      Index           =   10
      Left            =   1200
      Picture         =   "frmCalculator.frx":47AC8
      Top             =   4440
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Image imgButton 
      Height          =   375
      Index           =   9
      Left            =   840
      Picture         =   "frmCalculator.frx":481CA
      Top             =   4440
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Image imgRight2 
      Height          =   2430
      Index           =   2
      Left            =   240
      Picture         =   "frmCalculator.frx":48914
      Top             =   5760
      Width           =   60
   End
   Begin VB.Image imgLeft2 
      Height          =   2430
      Index           =   2
      Left            =   240
      Picture         =   "frmCalculator.frx":490EE
      Top             =   3360
      Width           =   75
   End
   Begin VB.Image imgTitle2 
      Height          =   90
      Index           =   2
      Left            =   0
      Picture         =   "frmCalculator.frx":49B50
      Top             =   2760
      Visible         =   0   'False
      Width           =   1485
   End
   Begin VB.Image imgButton 
      Height          =   375
      Index           =   8
      Left            =   1560
      Picture         =   "frmCalculator.frx":4A29A
      Top             =   4080
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Image imgButton 
      Height          =   360
      Index           =   7
      Left            =   1200
      Picture         =   "frmCalculator.frx":4A9E4
      Top             =   4080
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Image imgButton 
      Height          =   375
      Index           =   6
      Left            =   840
      Picture         =   "frmCalculator.frx":4B0E6
      Top             =   4080
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Image imgRight2 
      Height          =   2430
      Index           =   0
      Left            =   0
      Picture         =   "frmCalculator.frx":4B830
      Top             =   5760
      Width           =   60
   End
   Begin VB.Image imgRight2 
      Height          =   2430
      Index           =   1
      Left            =   120
      Picture         =   "frmCalculator.frx":4C00A
      Top             =   5760
      Width           =   60
   End
   Begin VB.Image imgLeft2 
      Height          =   2430
      Index           =   0
      Left            =   0
      Picture         =   "frmCalculator.frx":4C7E4
      Top             =   3360
      Width           =   75
   End
   Begin VB.Image imgLeft2 
      Height          =   2430
      Index           =   1
      Left            =   120
      Picture         =   "frmCalculator.frx":4D246
      Top             =   3360
      Width           =   75
   End
   Begin VB.Image imgButton 
      Height          =   375
      Index           =   5
      Left            =   1560
      Picture         =   "frmCalculator.frx":4DCA8
      Top             =   3720
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Image imgButton 
      Height          =   360
      Index           =   4
      Left            =   1200
      Picture         =   "frmCalculator.frx":4E3F2
      Top             =   3720
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Image imgButton 
      Height          =   375
      Index           =   3
      Left            =   840
      Picture         =   "frmCalculator.frx":4EAF4
      Top             =   3720
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Image imgButton 
      Height          =   375
      Index           =   0
      Left            =   840
      Picture         =   "frmCalculator.frx":4F23E
      Top             =   3360
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Image imgButton 
      Height          =   360
      Index           =   1
      Left            =   1200
      Picture         =   "frmCalculator.frx":4F988
      Top             =   3360
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Image imgButton 
      Height          =   375
      Index           =   2
      Left            =   1560
      Picture         =   "frmCalculator.frx":5008A
      Top             =   3360
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Image imgTitle2 
      Height          =   90
      Index           =   1
      Left            =   0
      Picture         =   "frmCalculator.frx":507D4
      Top             =   2640
      Visible         =   0   'False
      Width           =   1485
   End
   Begin VB.Image imgTitle2 
      Height          =   90
      Index           =   0
      Left            =   0
      Picture         =   "frmCalculator.frx":50F1E
      Top             =   2520
      Visible         =   0   'False
      Width           =   1485
   End
   Begin VB.Label lbL 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "1,000,000,000,000"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   225
      Left            =   135
      TabIndex        =   0
      Top             =   255
      Width           =   2205
   End
   Begin VB.Image imgTitle 
      Height          =   90
      Left            =   495
      Picture         =   "frmCalculator.frx":51668
      Top             =   90
      Width           =   1485
   End
   Begin VB.Line Line4 
      BorderColor     =   &H00A32C07&
      Visible         =   0   'False
      X1              =   8.467
      X2              =   8.467
      Y1              =   32
      Y2              =   16
   End
   Begin VB.Line Line3 
      BorderColor     =   &H00A32C07&
      Visible         =   0   'False
      X1              =   8.467
      X2              =   155.467
      Y1              =   16
      Y2              =   16
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00E69015&
      Visible         =   0   'False
      X1              =   152
      X2              =   152
      Y1              =   16
      Y2              =   32
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00E69015&
      Visible         =   0   'False
      X1              =   8.467
      X2              =   155.467
      Y1              =   32
      Y2              =   32
   End
   Begin VB.Image ImgRight 
      Height          =   2430
      Left            =   2400
      Picture         =   "frmCalculator.frx":51DB2
      Top             =   0
      Width           =   60
   End
   Begin VB.Image ImgLeft 
      Height          =   2055
      Left            =   0
      Picture         =   "frmCalculator.frx":5258C
      Stretch         =   -1  'True
      Top             =   0
      Width           =   75
   End
End
Attribute VB_Name = "frmCalculator"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Declare Function SetCapture Lib "user32" (ByVal hwnd As Long) As Long
Private Declare Function ReleaseCapture Lib "user32" () As Long
Private Declare Function SendMessage Lib "user32" Alias _
    "SendMessageA" (ByVal hwnd As Long, ByVal _
    wMsg As Long, ByVal wParam As Long, _
    lParam As Any) As Long

Private Const WM_SYSCOMMAND = &H112
Private Const SC_MOVE = &HF010&
Private Const WM_NCLBUTTONDOWN = &HA1
Private Const HTCAPTION = 2
Dim bDecimal As Boolean, lPr1, lPr2, iNum As Integer
Dim sOpStatus As String, sPrevStatus As String
Dim TmpValue
Dim lTitleMoveX As Long, lTitleMoveY As Long
Private m_Style As enumSnowCalcBoxStyle
Event pOk()
Event pCancel()
Public CanMove As Boolean

Public Property Let Style(newstyle As enumSnowCalcBoxStyle)
    m_Style = newstyle
    
    Dim i As Control
    For Each i In Me.Controls
        On Error Resume Next
        Set i.Font = Me.Font
        Err.Clear
        On Error GoTo 0
        If LCase(TypeName(i)) = "snowcalcbutton" Then
            Select Case m_Style
                Case enumSnowCalcBoxStyle.scbClassic
                    Set i.Picture = Nothing
                    Set i.PictureDown = Nothing
                    Set i.PictureMouseOn = Nothing
                    i.ForeColor = vbWindowText
                    i.BackColor = vbButtonFace
                Case enumSnowCalcBoxStyle.scbRed
                    Set i.Picture = Me.imgButton(3)
                    Set i.PictureDown = Me.imgButton(4)
                    Set i.PictureMouseOn = Me.imgButton(5)
                    i.BackColor = RGB(219, 36, 53)
                Case scbGreen
                    Set i.Picture = Me.imgButton(6)
                    Set i.PictureDown = Me.imgButton(7)
                    Set i.PictureMouseOn = Me.imgButton(8)
                    i.ForeColor = vbBlack
                    i.BackColor = RGB(36, 219, 88)
                Case scbYellow
                    Set i.Picture = Me.imgButton(9)
                    Set i.PictureDown = Me.imgButton(10)
                    Set i.PictureMouseOn = Me.imgButton(11)
                    i.ForeColor = vbBlack
                    i.BackColor = RGB(219, 213, 36)
                Case scbOrange
                    Set i.Picture = Me.imgButton(12)
                    Set i.PictureDown = Me.imgButton(13)
                    Set i.PictureMouseOn = Me.imgButton(14)
                    i.ForeColor = vbWhite
                    i.BackColor = RGB(219, 152, 36)
                Case scbWhite
                    Set i.Picture = Me.imgButton(15)
                    Set i.PictureDown = Me.imgButton(16)
                    Set i.PictureMouseOn = Me.imgButton(17)
                    i.ForeColor = vbBlack
                    i.BackColor = RGB(213, 213, 213)
                Case scbBlack
                    Set i.Picture = Me.imgButton(18)
                    Set i.PictureDown = Me.imgButton(19)
                    Set i.PictureMouseOn = Me.imgButton(20)
                    i.ForeColor = vbWhite
                    i.BackColor = RGB(102, 102, 102)
                Case scbXPToolbar
                    Set i.Picture = Me.imgButton(21)
                    Set i.PictureDown = Me.imgButton(22)
                    Set i.PictureMouseOn = Me.imgButton(23)
                    i.ForeColor = vbBlack
                    i.BackColor = RGB(212, 208, 200)
                Case scbXPBlue
                    Set i.Picture = Me.imgButton(24)
                    Set i.PictureDown = Me.imgButton(25)
                    Set i.PictureMouseOn = Me.imgButton(26)
                    i.ForeColor = vbBlack
                    i.BackColor = RGB(212, 208, 200)
                Case scbXPGreen
                    Set i.Picture = Me.imgButton(33)
                    Set i.PictureDown = Me.imgButton(34)
                    Set i.PictureMouseOn = Me.imgButton(35)
                    i.ForeColor = vbBlack
                    i.BackColor = RGB(212, 208, 200)
                Case scbXPGray
                    Set i.Picture = Me.imgButton(36)
                    Set i.PictureDown = Me.imgButton(37)
                    Set i.PictureMouseOn = Me.imgButton(38)
                    i.ForeColor = vbBlack
                    i.BackColor = RGB(212, 208, 200)
                Case scbXPMDICaption
                    Set i.Picture = Me.imgButton(27)
                    Set i.PictureDown = Me.imgButton(28)
                    Set i.PictureMouseOn = Me.imgButton(29)
                    i.ForeColor = vbBlack
                    i.BackColor = RGB(212, 208, 200)
                Case enumSnowCalcBoxStyle.scbXPCaption
                    Set i.Picture = Me.imgButton(30)
                    Set i.PictureDown = Me.imgButton(31)
                    Set i.PictureMouseOn = Me.imgButton(32)
                    i.ForeColor = vbWhite
                    i.BackColor = RGB(212, 208, 200)
                Case enumSnowCalcBoxStyle.scbRav2006
                    Set i.Picture = Me.imgButton(39)
                    Set i.PictureDown = Me.imgButton(40)
                    Set i.PictureMouseOn = Me.imgButton(41)
                    i.ForeColor = vbBlack
                    i.BackColor = RGB(212, 208, 200)
                Case scbOfficeXP
                    Set i.Picture = Me.imgButton(42)
                    Set i.PictureDown = Me.imgButton(43)
                    Set i.PictureMouseOn = Me.imgButton(44)
                    i.ForeColor = vbBlack
                    i.BackColor = RGB(212, 208, 200)
                Case scbAnole
                    Set i.Picture = Me.imgButton(45)
                    Set i.PictureDown = Me.imgButton(46)
                    Set i.PictureMouseOn = Me.imgButton(47)
                    i.ForeColor = vbBlack
                    i.BackColor = RGB(212, 208, 200)
                Case scbVistaBlack
                    Set i.Picture = Me.imgButton(48)
                    Set i.PictureDown = Me.imgButton(49)
                    Set i.PictureMouseOn = Me.imgButton(50)
                    i.ForeColor = vbWhite
                    i.BackColor = vbBlack
                Case scbVistaBlue
                    Set i.Picture = Me.imgButton(51)
                    Set i.PictureDown = Me.imgButton(52)
                    Set i.PictureMouseOn = Me.imgButton(53)
                    i.ForeColor = vbWhite
                    i.BackColor = vbBlack
                Case scbVistaOrange
                    Set i.Picture = Me.imgButton(54)
                    Set i.PictureDown = Me.imgButton(55)
                    Set i.PictureMouseOn = Me.imgButton(56)
                    i.ForeColor = vbWhite
                    i.BackColor = vbBlack
                Case scbVistaGreen
                    Set i.Picture = Me.imgButton(57)
                    Set i.PictureDown = Me.imgButton(58)
                    Set i.PictureMouseOn = Me.imgButton(59)
                    i.ForeColor = vbWhite
                    i.BackColor = vbBlack
                Case scbReflection
                    Set i.Picture = Me.imgButton(60)
                    Set i.PictureDown = Me.imgButton(61)
                    Set i.PictureMouseOn = Me.imgButton(62)
                    i.ForeColor = vbBlack
                    i.BackColor = RGB(212, 208, 200)
            End Select
        End If
    Next i
    Select Case m_Style
        Case enumSnowCalcBoxStyle.scbClassic
            Me.ImgLeft.Visible = False
            Me.ImgRight.Visible = False
            Me.imgTitle.Visible = False
            Me.Line1.Visible = False
            Me.Line2.Visible = False
            Me.Line3.Visible = False
            Me.Line4.Visible = False
            Me.BackColor = vbButtonFace
            Me.ForeColor = &H80000014
            Me.Line (0, 0)-(Me.ScaleWidth, 0)
            Me.Line (0, 0)-(0, Me.ScaleHeight)
            Me.ForeColor = &H80000016
            Me.Line (1, 1)-(Me.ScaleWidth - 2, 1)
            Me.Line (1, 1)-(1, Me.ScaleHeight - 2)
            Me.ForeColor = &H80000015
            Me.Line (0, Me.ScaleHeight - 1)-(Me.ScaleWidth, Me.ScaleHeight - 1)
            Me.Line (Me.ScaleWidth - 1, 0)-(Me.ScaleWidth - 1, Me.ScaleHeight)
            Me.ForeColor = &H80000010
            Me.Line (1, Me.ScaleHeight - 2)-(Me.ScaleWidth - 1, Me.ScaleHeight - 2)
            Me.Line (Me.ScaleWidth - 2, 1)-(Me.ScaleWidth - 2, Me.ScaleHeight - 2)
        Case enumSnowCalcBoxStyle.scbRed
            Me.imgTitle.Picture = Me.imgTitle2(1).Picture
            Me.ImgLeft.Picture = Me.imgLeft2(1).Picture
            Me.ImgRight.Picture = Me.imgRight2(1).Picture
            Me.BackColor = RGB(219, 36, 53)
        Case enumSnowCalcBoxStyle.scbGreen
            Me.imgTitle.Picture = Me.imgTitle2(2).Picture
            Me.ImgLeft.Picture = Me.imgLeft2(2).Picture
            Me.ImgRight.Picture = Me.imgRight2(2).Picture
            Me.BackColor = RGB(36, 219, 88)
        Case enumSnowCalcBoxStyle.scbYellow
            Me.imgTitle.Picture = Me.imgTitle2(3).Picture
            Me.ImgLeft.Picture = Me.imgLeft2(3).Picture
            Me.ImgRight.Picture = Me.imgRight2(3).Picture
            Me.BackColor = RGB(219, 213, 36)
        Case enumSnowCalcBoxStyle.scbOrange
            Me.imgTitle.Picture = Me.imgTitle2(4).Picture
            Me.ImgLeft.Picture = Me.imgLeft2(4).Picture
            Me.ImgRight.Picture = Me.imgRight2(4).Picture
            Me.BackColor = RGB(219, 152, 36)
        Case enumSnowCalcBoxStyle.scbWhite
            Me.imgTitle.Picture = Me.imgTitle2(5).Picture
            Me.ImgLeft.Picture = Me.imgLeft2(5).Picture
            Me.ImgRight.Picture = Me.imgRight2(5).Picture
            Me.BackColor = RGB(213, 213, 213)
        Case enumSnowCalcBoxStyle.scbBlack
            Me.imgTitle.Picture = Me.imgTitle2(6).Picture
            Me.ImgLeft.Picture = Me.imgLeft2(6).Picture
            Me.ImgRight.Picture = Me.imgRight2(6).Picture
            Me.BackColor = RGB(102, 102, 102)
        Case enumSnowCalcBoxStyle.scbXPToolbar, scbXPMDICaption, scbXPBlue, scbXPGreen, scbXPGray, scbRav2006, scbAnole, scbOfficeXP, scbReflection 'scbXPCaption
            Me.BackColor = RGB(212, 208, 200)
            
            Me.lbL.BorderStyle = 1
            Me.ImgLeft.Visible = False
            Me.ImgRight.Visible = False
            Me.imgTitle.Visible = False
            Me.Line1.Visible = False
            Me.Line2.Visible = False
            Me.Line3.Visible = False
            Me.Line4.Visible = False
            Me.ForeColor = &H80000014
            Me.Line (0, 0)-(Me.ScaleWidth, 0)
            Me.Line (0, 0)-(0, Me.ScaleHeight)
            Me.ForeColor = &H80000016
            Me.Line (1, 1)-(Me.ScaleWidth - 2, 1)
            Me.Line (1, 1)-(1, Me.ScaleHeight - 2)
            Me.ForeColor = &H80000015
            Me.Line (0, Me.ScaleHeight - 1)-(Me.ScaleWidth, Me.ScaleHeight - 1)
            Me.Line (Me.ScaleWidth - 1, 0)-(Me.ScaleWidth - 1, Me.ScaleHeight)
            Me.ForeColor = &H80000010
            Me.Line (1, Me.ScaleHeight - 2)-(Me.ScaleWidth - 1, Me.ScaleHeight - 2)
            Me.Line (Me.ScaleWidth - 2, 1)-(Me.ScaleWidth - 2, Me.ScaleHeight - 2)
        Case scbVistaBlack, scbVistaBlue, scbVistaGreen, scbVistaOrange
            Me.BackColor = vbBlack
            Me.lbL.BorderStyle = 1
            Me.ImgLeft.Visible = False
            Me.ImgRight.Visible = False
            Me.imgTitle.Visible = False
            Me.Line1.Visible = False
            Me.Line2.Visible = False
            Me.Line3.Visible = False
            Me.Line4.Visible = False
            Me.ForeColor = &H80000014
            Me.Line (0, 0)-(Me.ScaleWidth, 0)
            Me.Line (0, 0)-(0, Me.ScaleHeight)
            Me.ForeColor = &H80000016
            Me.Line (1, 1)-(Me.ScaleWidth - 2, 1)
            Me.Line (1, 1)-(1, Me.ScaleHeight - 2)
            Me.ForeColor = &H80000015
            Me.Line (0, Me.ScaleHeight - 1)-(Me.ScaleWidth, Me.ScaleHeight - 1)
            Me.Line (Me.ScaleWidth - 1, 0)-(Me.ScaleWidth - 1, Me.ScaleHeight)
            Me.ForeColor = &H80000010
            Me.Line (1, Me.ScaleHeight - 2)-(Me.ScaleWidth - 1, Me.ScaleHeight - 2)
            Me.Line (Me.ScaleWidth - 2, 1)-(Me.ScaleWidth - 2, Me.ScaleHeight - 2)
    End Select
End Property

Public Property Get Style() As enumSnowCalcBoxStyle
    Style = m_Style
End Property



Private Sub cmdC_Click()
    lPr1 = 0
    lPr2 = 0
    lbL = Format(0, "0.")
    Form_Load
End Sub

Private Sub cmdCE_Click()
    bDecimal = False
    lbL = Format(0, "0.")
    sPrevStatus = "CE"
End Sub

Private Sub cmdDecimal_Click()
    If sPrevStatus = "NEG" Then
        lbL = Format(0, "-0.")
    ElseIf sPrevStatus <> "NUMS" Then
        lbL = Format(0, "0.")
    End If
    bDecimal = True
    sPrevStatus = "NUMS"
End Sub

Private Sub cmdCancel_Click()
    RaiseEvent pCancel
End Sub

Private Sub cmdOk_Click()
    cmdOp_Click 4
    RaiseEvent pOk
End Sub

Private Sub Form_Deactivate()
    RaiseEvent pCancel
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    Dim Str1 As String
    If (Shift = 4 And (KeyCode = 40 Or KeyCode = 38)) Or _
            (Shift = 0 And KeyCode = 115) Then
        cmdCancel_Click
    ElseIf (Shift = 2 And KeyCode = 45) Or (Shift = 2 And KeyCode = 67) Then
        Clipboard.Clear
        Clipboard.SetText Val(lbL.Caption)
    ElseIf (Shift = 1 And KeyCode = 45) Or (Shift = 2 And KeyCode = 86) Then
        Str1 = Clipboard.GetText
        If InStr(1, Str1, ".", vbTextCompare) > 0 Then
            bDecimal = True
            lbL.Caption = Val(Str1)
        Else
            bDecimal = False
            lbL.Caption = Val(Str1) & "."
        End If
        sPrevStatus = "NUMS"
    End If
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case 48
            cmdNum(0).Push
        Case 49
            cmdNum(1).Push
        Case 50
            cmdNum(2).Push
        Case 51
            cmdNum(3).Push
        Case 52
            cmdNum(4).Push
        Case 53
            cmdNum(5).Push
        Case 54
            cmdNum(6).Push
        Case 55
            cmdNum(7).Push
        Case 56
            cmdNum(8).Push
        Case 57
            cmdNum(9).Push
        Case 43
            cmdOp(1).Push
        Case 45
            cmdOp(3).Push
        Case 42
            cmdOp(2).Push
        Case 47
            cmdOp(0).Push
        Case 61
            cmdOp(4).Push
        Case 32
            cmdOp(4).Push
        Case 46
            cmdDecimal.Push
        Case 37
            cmdPerc.Push
        Case 99
            cmdC.Push
        Case 101
            cmdCE.Push
        Case 13
            cmdOk.Push True
            'cmdOk_Click
        Case 27
            cmdCancel.Push True
            'cmdCancel_Click
        Case 8
            If bDecimal Then
                lbL = Mid(lbL, 1, Len(lbL) - 1)
                If Right(lbL, 1) = "." Then bDecimal = False
            Else
                If Val(lbL) = 0 Then
                    lbL = "0."
                ElseIf Len("" & Val(lbL)) = 1 Then
                    lbL = "0."
                ElseIf Len("" & Val(lbL)) = 2 And Left(lbL, 1) = "-" Then
                    lbL = "0."
                Else
                    lbL = Mid(Val(lbL), 1, Len("" & Val(lbL)) - 1) + "."
                End If
            End If
            sPrevStatus = "NUMS"

    End Select
End Sub

Private Sub Form_Load()
    Me.Height = Me.ImgLeft.Height * Screen.TwipsPerPixelY
    'SetCapture Me.hwnd
    bDecimal = False
    iNum = 0
    sPrevStatus = "NONE"
    sOpStatus = " "
    lbL = Format(0, "0.")
End Sub

Private Sub cmdNum_Click(Index As Integer)
    If sPrevStatus <> "NUMS" Then
        lbL = Format(0, ".")
        bDecimal = False
    End If
    If bDecimal Then
        lbL = lbL + cmdNum(Index).Caption
    Else
        If Val(Left(lbL, InStr(lbL, Format(0, ".")) - 1)) = 0 Then
            lbL = cmdNum(Index).Caption + Format(0, ".")
        Else
            lbL = Left(lbL, InStr(lbL, Format(0, ".")) - 1) + cmdNum(Index).Caption + Format(0, ".")
        End If
    End If
    If sPrevStatus = "NEG" Then lbL = "-" & lbL
    sPrevStatus = "NUMS"
End Sub

Private Sub cmdOp_Click(Index As Integer)
    TmpValue = lbL
    If sPrevStatus = "NUMS" Then
        iNum = iNum + 1
    End If
    Select Case iNum
        Case 0
            If cmdOp(Index).Caption = "-" And sPrevStatus <> "NEG" Then
                lbL = "-" & lbL
                sPrevStatus = "NEG"
            End If
        Case 1
            lPr1 = lbL
            If cmdOp(Index).Caption = "-" And sPrevStatus <> "NUMS" And sOpStatus <> "=" Then
                lbL = "-0"
                sPrevStatus = "NEG"
            End If
        Case 2
            lPr2 = TmpValue
            Select Case sOpStatus
                Case "£«"
                    lPr1 = CDbl(lPr1) + CDbl(lPr2)
                Case "£­"
                    lPr1 = CDbl(lPr1) - CDbl(lPr2)
                Case "¡Á"
                    lPr1 = CDbl(lPr1) * CDbl(lPr2)
                Case "¡Á"
                    lPr1 = CDbl(lPr1) * CDbl(lPr2)
                Case "¡Â"
                    If lPr2 = 0 Then
                        MsgBox "Can't divide by zero", 48, "Calculator"
                    Else
                        lPr1 = CDbl(lPr1) / CDbl(lPr2)
                    End If
                Case "£½"
                    lPr1 = CDbl(lPr2)
                Case "£¥"
                    lPr1 = CDbl(lPr1) * CDbl(lPr2)
            End Select
            lbL = lPr1
            iNum = 1
    End Select
    If sPrevStatus <> "NEG" Then
        sPrevStatus = "OPS"
        sOpStatus = cmdOp(Index).Caption
    End If
End Sub

Private Sub cmdPerc_Click()
    lbL = lbL / 100
    sPrevStatus = "Ops"
    sOpStatus = "%"
    iNum = iNum + 1
    bDecimal = True
    cmdOp_Click 4
End Sub

Private Sub Form_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = 1 Then
        If CanMove Then
            ReleaseCapture
            SendMessage Me.hwnd, WM_SYSCOMMAND, SC_MOVE + HTCAPTION, 0
        End If
    End If
End Sub

Private Sub ImgLeft_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Form_MouseDown Button, Shift, 0, 0
End Sub

Private Sub ImgRight_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Form_MouseDown Button, Shift, 0, 0
End Sub

Private Sub ImgTitle_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Form_MouseDown Button, Shift, 0, 0
End Sub

Private Sub lbL_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Len(lbL.Caption) > 10 Then lbL.ToolTipText = lbL.Caption Else lbL.ToolTipText = ""
End Sub

Public Sub pLoadForm(X)
    If InStr(1, X, ".", vbTextCompare) > 0 Then
        bDecimal = True
        lbL.Caption = Val(X)
    Else
        lbL.Caption = Val(X) & "."
    End If
    sPrevStatus = "NUMS"
End Sub

