VERSION 5.00
Begin VB.Form frmMain 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "蓝雪工作室下拉式计数器控件测试 1.1.0"
   ClientHeight    =   6810
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   5850
   ForeColor       =   &H80000008&
   Icon            =   "frmMain.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6810
   ScaleWidth      =   5850
   StartUpPosition =   2  '屏幕中心
   Begin pSnowCalcBox.SnowCalcButton cmdAbout 
      Height          =   360
      Left            =   5040
      Top             =   5760
      Width           =   720
      _extentx        =   1270
      _extenty        =   635
      picturemouseon  =   "frmMain.frx":72FA
      picturedown     =   "frmMain.frx":7A56
      picture         =   "frmMain.frx":8168
      caption         =   "关于"
      font            =   "frmMain.frx":88C2
      forecolor       =   16777215
      backcolor       =   14442020
   End
   Begin VB.PictureBox Picture2 
      Height          =   3555
      Left            =   0
      ScaleHeight     =   3495
      ScaleWidth      =   5790
      TabIndex        =   1
      Top             =   0
      Width           =   5850
      Begin VB.PictureBox Picture1 
         BorderStyle     =   0  'None
         Height          =   3495
         Left            =   0
         ScaleHeight     =   3495
         ScaleWidth      =   5535
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   0
         Width           =   5535
         Begin VB.Frame Frame 
            Caption         =   "1.1 版其他样式"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1695
            Index           =   3
            Left            =   120
            TabIndex        =   4
            Top             =   840
            Width           =   5295
            Begin pSnowCalcBox.SnowCalcBox SnowCalcBox 
               Height          =   300
               Index           =   13
               Left            =   960
               TabIndex        =   5
               Top             =   240
               Width           =   4215
               _extentx        =   7435
               _extenty        =   529
               font            =   "frmMain.frx":88EA
               borderstyle     =   1
               alignment       =   1
               style           =   14
            End
            Begin pSnowCalcBox.SnowCalcBox SnowCalcBox 
               Height          =   300
               Index           =   14
               Left            =   960
               TabIndex        =   6
               Top             =   600
               Width           =   4215
               _extentx        =   7435
               _extenty        =   529
               font            =   "frmMain.frx":8912
               borderstyle     =   1
               alignment       =   1
               style           =   15
            End
            Begin pSnowCalcBox.SnowCalcBox SnowCalcBox 
               Height          =   300
               Index           =   15
               Left            =   960
               TabIndex        =   40
               Top             =   960
               Width           =   4215
               _extentx        =   7435
               _extenty        =   529
               font            =   "frmMain.frx":893A
               borderstyle     =   1
               alignment       =   1
               style           =   16
            End
            Begin pSnowCalcBox.SnowCalcBox SnowCalcBox 
               Height          =   300
               Index           =   20
               Left            =   960
               TabIndex        =   51
               Top             =   1320
               Width           =   4215
               _extentx        =   7435
               _extenty        =   529
               font            =   "frmMain.frx":8962
               borderstyle     =   1
               alignment       =   1
               style           =   21
            End
            Begin VB.Label Label 
               AutoSize        =   -1  'True
               Caption         =   "Reflection"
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
               Index           =   21
               Left            =   120
               TabIndex        =   50
               Top             =   1320
               Width           =   840
            End
            Begin VB.Label Label 
               AutoSize        =   -1  'True
               Caption         =   "Anole"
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
               Index           =   16
               Left            =   120
               TabIndex        =   41
               Top             =   1020
               Width           =   480
            End
            Begin VB.Label Label 
               AutoSize        =   -1  'True
               Caption         =   "Rav2006"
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
               Index           =   14
               Left            =   120
               TabIndex        =   8
               Top             =   300
               Width           =   750
            End
            Begin VB.Label Label 
               AutoSize        =   -1  'True
               Caption         =   "Office XP"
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
               Index           =   15
               Left            =   120
               TabIndex        =   7
               Top             =   660
               Width           =   780
            End
         End
         Begin VB.Frame Frame 
            Caption         =   "1.1 版 Vista 样式系列"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1695
            Index           =   2
            Left            =   120
            TabIndex        =   39
            Top             =   600
            Width           =   5295
            Begin pSnowCalcBox.SnowCalcBox SnowCalcBox 
               Height          =   300
               Index           =   16
               Left            =   960
               TabIndex        =   42
               Top             =   240
               Width           =   4215
               _extentx        =   7435
               _extenty        =   529
               font            =   "frmMain.frx":898A
               borderstyle     =   1
               alignment       =   1
               style           =   17
            End
            Begin pSnowCalcBox.SnowCalcBox SnowCalcBox 
               Height          =   300
               Index           =   17
               Left            =   960
               TabIndex        =   44
               Top             =   600
               Width           =   4215
               _extentx        =   7435
               _extenty        =   529
               font            =   "frmMain.frx":89B2
               borderstyle     =   1
               alignment       =   1
               style           =   18
            End
            Begin pSnowCalcBox.SnowCalcBox SnowCalcBox 
               Height          =   300
               Index           =   18
               Left            =   960
               TabIndex        =   46
               Top             =   960
               Width           =   4215
               _extentx        =   7435
               _extenty        =   529
               font            =   "frmMain.frx":89DA
               borderstyle     =   1
               alignment       =   1
               style           =   19
            End
            Begin pSnowCalcBox.SnowCalcBox SnowCalcBox 
               Height          =   300
               Index           =   19
               Left            =   960
               TabIndex        =   48
               Top             =   1320
               Width           =   4215
               _extentx        =   7435
               _extenty        =   529
               font            =   "frmMain.frx":8A02
               borderstyle     =   1
               alignment       =   1
               style           =   20
            End
            Begin VB.Label Label 
               AutoSize        =   -1  'True
               Caption         =   "绿色样式"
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
               Index           =   20
               Left            =   120
               TabIndex        =   49
               Top             =   1380
               Width           =   720
            End
            Begin VB.Label Label 
               AutoSize        =   -1  'True
               Caption         =   "橙色样式"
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
               Index           =   19
               Left            =   120
               TabIndex        =   47
               Top             =   1020
               Width           =   720
            End
            Begin VB.Label Label 
               AutoSize        =   -1  'True
               Caption         =   "蓝色样式"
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
               Index           =   18
               Left            =   120
               TabIndex        =   45
               Top             =   660
               Width           =   720
            End
            Begin VB.Label Label 
               AutoSize        =   -1  'True
               Caption         =   "黑色样式"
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
               Index           =   17
               Left            =   120
               TabIndex        =   43
               Top             =   300
               Width           =   720
            End
         End
         Begin VB.Frame Frame 
            Caption         =   "1.1 版 XP 样式系列"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2535
            Index           =   1
            Left            =   120
            TabIndex        =   9
            Top             =   360
            Width           =   5295
            Begin pSnowCalcBox.SnowCalcBox SnowCalcBox 
               Height          =   300
               Index           =   7
               Left            =   960
               TabIndex        =   10
               Top             =   240
               Width           =   4215
               _extentx        =   7435
               _extenty        =   529
               font            =   "frmMain.frx":8A2A
               borderstyle     =   1
               alignment       =   1
               style           =   8
            End
            Begin pSnowCalcBox.SnowCalcBox SnowCalcBox 
               Height          =   300
               Index           =   8
               Left            =   960
               TabIndex        =   11
               Top             =   600
               Width           =   4215
               _extentx        =   7435
               _extenty        =   529
               font            =   "frmMain.frx":8A52
               borderstyle     =   1
               alignment       =   1
               style           =   9
            End
            Begin pSnowCalcBox.SnowCalcBox SnowCalcBox 
               Height          =   300
               Index           =   9
               Left            =   960
               TabIndex        =   12
               Top             =   2040
               Width           =   4215
               _extentx        =   7435
               _extenty        =   529
               font            =   "frmMain.frx":8A7A
               borderstyle     =   1
               alignment       =   1
               style           =   13
            End
            Begin pSnowCalcBox.SnowCalcBox SnowCalcBox 
               Height          =   300
               Index           =   10
               Left            =   960
               TabIndex        =   13
               Top             =   1680
               Width           =   4215
               _extentx        =   7435
               _extenty        =   529
               font            =   "frmMain.frx":8AA2
               borderstyle     =   1
               alignment       =   1
               style           =   12
            End
            Begin pSnowCalcBox.SnowCalcBox SnowCalcBox 
               Height          =   300
               Index           =   11
               Left            =   960
               TabIndex        =   14
               Top             =   960
               Width           =   4215
               _extentx        =   7435
               _extenty        =   529
               font            =   "frmMain.frx":8ACA
               borderstyle     =   1
               alignment       =   1
               style           =   10
            End
            Begin pSnowCalcBox.SnowCalcBox SnowCalcBox 
               Height          =   300
               Index           =   12
               Left            =   960
               TabIndex        =   15
               Top             =   1320
               Width           =   4215
               _extentx        =   7435
               _extenty        =   529
               font            =   "frmMain.frx":8AF2
               borderstyle     =   1
               alignment       =   1
               style           =   11
            End
            Begin VB.Label Label 
               AutoSize        =   -1  'True
               Caption         =   "工具按钮"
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
               Index           =   8
               Left            =   120
               TabIndex        =   21
               Top             =   300
               Width           =   720
            End
            Begin VB.Label Label 
               AutoSize        =   -1  'True
               Caption         =   "蓝色按钮"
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
               Index           =   9
               Left            =   120
               TabIndex        =   20
               Top             =   660
               Width           =   720
            End
            Begin VB.Label Label 
               AutoSize        =   -1  'True
               Caption         =   "窗体按钮"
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
               Index           =   10
               Left            =   120
               TabIndex        =   19
               Top             =   1740
               Width           =   720
            End
            Begin VB.Label Label 
               AutoSize        =   -1  'True
               Caption         =   "MDI 窗体"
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
               Index           =   11
               Left            =   120
               TabIndex        =   18
               Top             =   2100
               Width           =   765
            End
            Begin VB.Label Label 
               AutoSize        =   -1  'True
               Caption         =   "绿色按钮"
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
               Index           =   12
               Left            =   120
               TabIndex        =   17
               Top             =   1020
               Width           =   720
            End
            Begin VB.Label Label 
               AutoSize        =   -1  'True
               Caption         =   "银色按钮"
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
               Index           =   13
               Left            =   120
               TabIndex        =   16
               Top             =   1380
               Width           =   720
            End
         End
         Begin VB.Frame Frame 
            Caption         =   "1.0 版经典样式系列"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   3255
            Index           =   0
            Left            =   120
            TabIndex        =   22
            Top             =   120
            Width           =   5295
            Begin pSnowCalcBox.SnowCalcBox SnowCalcBox 
               Height          =   300
               Index           =   0
               Left            =   960
               TabIndex        =   23
               Top             =   600
               Width           =   4215
               _extentx        =   7435
               _extenty        =   529
               font            =   "frmMain.frx":8B1A
               borderstyle     =   1
               alignment       =   1
            End
            Begin pSnowCalcBox.SnowCalcBox SnowCalcBox 
               Height          =   300
               Index           =   1
               Left            =   960
               TabIndex        =   24
               Top             =   960
               Width           =   4215
               _extentx        =   7435
               _extenty        =   529
               font            =   "frmMain.frx":8B42
               borderstyle     =   1
               alignment       =   1
               style           =   2
            End
            Begin pSnowCalcBox.SnowCalcBox SnowCalcBox 
               Height          =   300
               Index           =   2
               Left            =   960
               TabIndex        =   25
               Top             =   1320
               Width           =   4215
               _extentx        =   7435
               _extenty        =   529
               font            =   "frmMain.frx":8B6A
               borderstyle     =   1
               alignment       =   1
               style           =   3
            End
            Begin pSnowCalcBox.SnowCalcBox SnowCalcBox 
               Height          =   300
               Index           =   3
               Left            =   960
               TabIndex        =   26
               Top             =   1680
               Width           =   4215
               _extentx        =   7435
               _extenty        =   529
               font            =   "frmMain.frx":8B92
               borderstyle     =   1
               alignment       =   1
               style           =   4
            End
            Begin pSnowCalcBox.SnowCalcBox SnowCalcBox 
               Height          =   300
               Index           =   4
               Left            =   960
               TabIndex        =   27
               Top             =   2040
               Width           =   4215
               _extentx        =   7435
               _extenty        =   529
               font            =   "frmMain.frx":8BBA
               borderstyle     =   1
               alignment       =   1
               style           =   5
            End
            Begin pSnowCalcBox.SnowCalcBox SnowCalcBox 
               Height          =   300
               Index           =   5
               Left            =   960
               TabIndex        =   28
               Top             =   2400
               Width           =   4215
               _extentx        =   7435
               _extenty        =   529
               font            =   "frmMain.frx":8BE2
               borderstyle     =   1
               alignment       =   1
               style           =   6
            End
            Begin pSnowCalcBox.SnowCalcBox SnowCalcBox 
               Height          =   300
               Index           =   6
               Left            =   960
               TabIndex        =   29
               Top             =   2760
               Width           =   4215
               _extentx        =   7435
               _extenty        =   529
               font            =   "frmMain.frx":8C0A
               borderstyle     =   1
               alignment       =   1
               style           =   7
            End
            Begin pSnowCalcBox.SnowCalcBox SnowCalcBox 
               Height          =   300
               Index           =   99
               Left            =   960
               TabIndex        =   30
               Top             =   240
               Width           =   4215
               _extentx        =   7435
               _extenty        =   529
               font            =   "frmMain.frx":8C32
               borderstyle     =   1
               alignment       =   1
               style           =   99
            End
            Begin VB.Label Label 
               AutoSize        =   -1  'True
               Caption         =   "经典样式"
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
               Index           =   0
               Left            =   120
               TabIndex        =   38
               Top             =   300
               Width           =   720
            End
            Begin VB.Label Label 
               AutoSize        =   -1  'True
               Caption         =   "蓝色样式"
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
               Index           =   1
               Left            =   120
               TabIndex        =   37
               Top             =   660
               Width           =   720
            End
            Begin VB.Label Label 
               AutoSize        =   -1  'True
               Caption         =   "红色样式"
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
               Index           =   2
               Left            =   120
               TabIndex        =   36
               Top             =   1020
               Width           =   720
            End
            Begin VB.Label Label 
               AutoSize        =   -1  'True
               Caption         =   "绿色样式"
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
               Index           =   3
               Left            =   120
               TabIndex        =   35
               Top             =   1380
               Width           =   720
            End
            Begin VB.Label Label 
               AutoSize        =   -1  'True
               Caption         =   "黄色样式"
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
               Index           =   4
               Left            =   120
               TabIndex        =   34
               Top             =   1740
               Width           =   720
            End
            Begin VB.Label Label 
               AutoSize        =   -1  'True
               Caption         =   "橙色样式"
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
               Index           =   5
               Left            =   120
               TabIndex        =   33
               Top             =   2100
               Width           =   720
            End
            Begin VB.Label Label 
               AutoSize        =   -1  'True
               Caption         =   "白色样式"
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
               Index           =   6
               Left            =   120
               TabIndex        =   32
               Top             =   2460
               Width           =   720
            End
            Begin VB.Label Label 
               AutoSize        =   -1  'True
               Caption         =   "黑色样式"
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
               Index           =   7
               Left            =   120
               TabIndex        =   31
               Top             =   2820
               Width           =   720
            End
         End
      End
      Begin VB.VScrollBar VScroll1 
         Height          =   3495
         LargeChange     =   1500
         Left            =   5535
         SmallChange     =   750
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   0
         Width           =   255
      End
   End
   Begin pSnowCalcBox.SnowCalcButton cmdList 
      Height          =   360
      Index           =   0
      Left            =   120
      Top             =   3720
      Width           =   1880
      _extentx        =   3307
      _extenty        =   635
      picturemouseon  =   "frmMain.frx":8C5A
      picturedown     =   "frmMain.frx":A352
      picture         =   "frmMain.frx":BA48
      caption         =   "cmdList"
      font            =   "frmMain.frx":D13E
      forecolor       =   16777215
      backcolor       =   14442020
   End
   Begin VB.Image Image3 
      Height          =   480
      Left            =   3360
      Picture         =   "frmMain.frx":D166
      Top             =   6240
      Width           =   960
   End
   Begin VB.Image Image1 
      Height          =   465
      Left            =   4440
      Picture         =   "frmMain.frx":D3AB
      Top             =   6240
      Width           =   1320
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   $"frmMain.frx":F3E5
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
      TabIndex        =   0
      Top             =   5760
      Width           =   3045
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim hei() As Single
Private Sub cmdAbout_Click()
    Me.SnowCalcBox(0).About
End Sub

Private Sub cmdList_Click(Index As Integer)
    If hei(Index) > Me.VScroll1.Max Then
        Me.VScroll1.Value = Me.VScroll1.Max
    Else
        Me.VScroll1.Value = hei(Index)
    End If
End Sub

Private Sub Form_Load()
    Dim s As Single
    Me.Frame(0).Move 120, 120
    Me.Frame(1).Move 120, Me.Frame(0).Height + Me.Frame(0).Top + 120
    Me.Frame(2).Move 120, Me.Frame(1).Height + Me.Frame(1).Top + 120
    Me.Frame(3).Move 120, Me.Frame(2).Height + Me.Frame(2).Top + 120
    ReDim hei(Me.Frame.Count - 1)
    hei(0) = Me.Frame(0).Top
    hei(1) = Me.Frame(1).Top
    hei(2) = Me.Frame(2).Top
    hei(3) = Me.Frame(3).Top
    
    s = (Me.Frame(0).Height + Me.Frame(1).Height + Me.Frame(2).Height + Me.Frame(3).Height + 120 * 6) - Me.Picture1.Height
    If s <= 0 Then s = 0: Me.VScroll1.Enabled = False
    Me.VScroll1.Max = s
    
    For i = 0 To Me.Frame.Count - 1
        If i <> 0 Then Load Me.cmdList(i)
        If i <> 0 Then Me.cmdList(i).Move Me.cmdList(0).Left + (IIf(i Mod 3 = 1, Me.cmdList(0).Width, IIf(i Mod 3 = 2, Me.cmdList(0).Width * 2, 0))), Me.cmdList(0).Top + Me.cmdList(0).Height * (i \ 3)
        Me.cmdList(i).Visible = True
        Me.cmdList(i).Caption = Me.Frame(i).Caption
    Next i
End Sub

Private Sub VScroll1_Change()
    Me.Frame(0).Move 120, -Me.VScroll1.Value + 120
    Me.Frame(1).Move 120, Me.Frame(0).Height + Me.Frame(0).Top + 120
    Me.Frame(2).Move 120, Me.Frame(1).Height + Me.Frame(1).Top + 120
    Me.Frame(3).Move 120, Me.Frame(2).Height + Me.Frame(2).Top + 120
End Sub

Private Sub VScroll1_Scroll()
    VScroll1_Change
End Sub
