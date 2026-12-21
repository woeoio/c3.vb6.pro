VERSION 5.00
Begin VB.Form frmSnowCalcButtonAbout 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "关于"
   ClientHeight    =   4590
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   3375
   Icon            =   "frmSnowCalcButtonAbout.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4590
   ScaleWidth      =   3375
   StartUpPosition =   2  '屏幕中心
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   $"frmSnowCalcButtonAbout.frx":000C
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   120
      TabIndex        =   1
      Top             =   3000
      Width           =   3045
   End
   Begin VB.Image Image2 
      Height          =   465
      Left            =   1920
      Picture         =   "frmSnowCalcButtonAbout.frx":0090
      Top             =   4080
      Width           =   1320
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "蓝雪工作室下拉式计数器控件 V 1.1.0"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   120
      TabIndex        =   0
      Top             =   2760
      Width           =   3015
   End
   Begin VB.Image Image1 
      Height          =   2580
      Left            =   120
      Picture         =   "frmSnowCalcButtonAbout.frx":20CA
      Top             =   120
      Width           =   2910
   End
End
Attribute VB_Name = "frmSnowCalcButtonAbout"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
