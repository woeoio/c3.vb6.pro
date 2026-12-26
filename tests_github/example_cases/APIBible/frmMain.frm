VERSION 5.00
Begin VB.Form frmMain 
   Caption         =   "frmMain"
   ClientHeight    =   5340
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   8700
   Icon            =   "frmMain.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   5340
   ScaleWidth      =   8700
   Begin VB.ListBox lstEnglish 
      Height          =   420
      Left            =   6690
      TabIndex        =   56
      Top             =   3330
      Visible         =   0   'False
      Width           =   1890
   End
   Begin VB.ListBox lstChinese 
      Height          =   420
      Left            =   6675
      TabIndex        =   55
      Top             =   2790
      Visible         =   0   'False
      Width           =   1905
   End
   Begin VB.Frame faeSplitterBar 
      BorderStyle     =   0  'None
      Caption         =   "Frame2"
      Height          =   3555
      Left            =   2535
      MousePointer    =   9  'Size W E
      TabIndex        =   54
      Top             =   555
      Width           =   75
   End
   Begin VB.Frame Frame1 
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   795
      Left            =   615
      TabIndex        =   45
      Top             =   3840
      Width           =   1965
      Begin API_Bible.MyButton mbnSearchFavoriteCollUp 
         Height          =   360
         Left            =   1590
         TabIndex        =   50
         TabStop         =   0   'False
         Top             =   435
         Width           =   390
         _ExtentX        =   688
         _ExtentY        =   635
         Icon            =   "frmMain.frx":1601A
         Style           =   8
         Caption         =   " "
         IconAlign       =   0
         iNonThemeStyle  =   0
         Tooltiptitle    =   ""
         ToolTipIcon     =   0
         ToolTipType     =   0
         ttForeColor     =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MaskColor       =   0
         RoundedBordersByTheme=   0   'False
      End
      Begin VB.TextBox txtSearchFavoriteText 
         Height          =   300
         Left            =   0
         TabIndex        =   49
         Top             =   450
         Width           =   1185
      End
      Begin API_Bible.MyButton mbnDeleteFavoriteColl 
         Height          =   360
         Left            =   375
         TabIndex        =   46
         TabStop         =   0   'False
         Top             =   45
         Width           =   390
         _ExtentX        =   688
         _ExtentY        =   635
         Icon            =   "frmMain.frx":163B4
         Style           =   8
         Caption         =   " "
         IconAlign       =   0
         iNonThemeStyle  =   0
         Tooltiptitle    =   ""
         ToolTipIcon     =   0
         ToolTipType     =   0
         ttForeColor     =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MaskColor       =   0
         RoundedBordersByTheme=   0   'False
      End
      Begin API_Bible.MyButton mbnAddFavoriteColl 
         Height          =   360
         Left            =   0
         TabIndex        =   47
         TabStop         =   0   'False
         Top             =   45
         Width           =   390
         _ExtentX        =   688
         _ExtentY        =   635
         Icon            =   "frmMain.frx":1674E
         Style           =   8
         Caption         =   " "
         IconAlign       =   0
         iNonThemeStyle  =   0
         Tooltiptitle    =   ""
         ToolTipIcon     =   0
         ToolTipType     =   0
         ttForeColor     =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MaskColor       =   0
         RoundedBordersByTheme=   0   'False
      End
      Begin API_Bible.MyButton mbnRenameFavoriteColl 
         Height          =   360
         Left            =   750
         TabIndex        =   48
         TabStop         =   0   'False
         Top             =   45
         Width           =   390
         _ExtentX        =   688
         _ExtentY        =   635
         Icon            =   "frmMain.frx":16AE8
         Style           =   8
         Caption         =   " "
         IconAlign       =   0
         iNonThemeStyle  =   0
         Tooltiptitle    =   ""
         ToolTipIcon     =   0
         ToolTipType     =   0
         ttForeColor     =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MaskColor       =   0
         RoundedBordersByTheme=   0   'False
      End
      Begin API_Bible.MyButton mbnDeleteFavoriteItem 
         Height          =   360
         Left            =   1215
         TabIndex        =   51
         TabStop         =   0   'False
         Top             =   60
         Width           =   390
         _ExtentX        =   688
         _ExtentY        =   635
         Icon            =   "frmMain.frx":16E82
         Style           =   8
         Caption         =   " "
         IconAlign       =   0
         iNonThemeStyle  =   0
         Tooltiptitle    =   ""
         ToolTipIcon     =   0
         ToolTipType     =   0
         ttForeColor     =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MaskColor       =   0
         RoundedBordersByTheme=   0   'False
      End
      Begin API_Bible.MyButton mbnSearchFavoriteCollDown 
         Height          =   360
         Left            =   1200
         TabIndex        =   52
         TabStop         =   0   'False
         Top             =   435
         Width           =   390
         _ExtentX        =   688
         _ExtentY        =   635
         Icon            =   "frmMain.frx":1721C
         Style           =   8
         Caption         =   " "
         IconAlign       =   0
         iNonThemeStyle  =   0
         Tooltiptitle    =   ""
         ToolTipIcon     =   0
         ToolTipType     =   0
         ttForeColor     =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MaskColor       =   0
         RoundedBordersByTheme=   0   'False
      End
   End
   Begin API_Bible.MyListBox mlbListBox 
      Height          =   1320
      Index           =   4
      Left            =   600
      TabIndex        =   41
      Top             =   960
      Visible         =   0   'False
      Width           =   1920
      _ExtentX        =   3387
      _ExtentY        =   2328
      Picture         =   "frmMain.frx":175B6
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      IconFocus       =   0   'False
      RowHeight       =   18
      ShowIcon        =   -1  'True
      AutoHideScrollBars=   -1  'True
   End
   Begin API_Bible.MyListBox mlbListBox 
      Height          =   1680
      Index           =   3
      Left            =   600
      TabIndex        =   39
      Top             =   960
      Visible         =   0   'False
      Width           =   1920
      _ExtentX        =   3387
      _ExtentY        =   2963
      Picture         =   "frmMain.frx":175D2
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      IconFocus       =   0   'False
      RowHeight       =   18
      ShowIcon        =   -1  'True
      AutoHideScrollBars=   -1  'True
   End
   Begin API_Bible.MyMultiTextBox mtbDeclareEdit 
      Height          =   2325
      Left            =   2640
      TabIndex        =   37
      Top             =   960
      Width           =   2745
      _extentx        =   4842
      _extenty        =   4101
   End
   Begin VB.Frame faeToolbar1 
      BorderStyle     =   0  'None
      Height          =   405
      Left            =   2640
      TabIndex        =   17
      Top             =   525
      Width           =   6045
      Begin VB.Frame faeEditToolbar 
         BorderStyle     =   0  'None
         Height          =   360
         Left            =   0
         TabIndex        =   31
         Top             =   150
         Visible         =   0   'False
         Width           =   1590
         Begin API_Bible.MyButton mbnNew 
            Height          =   360
            Left            =   0
            TabIndex        =   32
            TabStop         =   0   'False
            Top             =   0
            Width           =   390
            _ExtentX        =   688
            _ExtentY        =   635
            Icon            =   "frmMain.frx":175EE
            Style           =   8
            Caption         =   " "
            IconAlign       =   0
            iNonThemeStyle  =   0
            Tooltiptitle    =   ""
            ToolTipIcon     =   0
            ToolTipType     =   0
            ttForeColor     =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MaskColor       =   0
            RoundedBordersByTheme=   0   'False
         End
         Begin API_Bible.MyButton mbnDelete 
            Height          =   360
            Left            =   750
            TabIndex        =   33
            TabStop         =   0   'False
            Top             =   0
            Width           =   390
            _ExtentX        =   688
            _ExtentY        =   635
            Icon            =   "frmMain.frx":17988
            Style           =   8
            Caption         =   " "
            IconAlign       =   0
            iNonThemeStyle  =   0
            Tooltiptitle    =   ""
            ToolTipIcon     =   0
            ToolTipType     =   0
            ttForeColor     =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MaskColor       =   0
            RoundedBordersByTheme=   0   'False
         End
         Begin API_Bible.MyButton mbnSave 
            Height          =   360
            Left            =   375
            TabIndex        =   34
            TabStop         =   0   'False
            Top             =   0
            Width           =   390
            _ExtentX        =   688
            _ExtentY        =   635
            Icon            =   "frmMain.frx":17D22
            Style           =   8
            Caption         =   " "
            IconAlign       =   0
            iNonThemeStyle  =   0
            Tooltiptitle    =   ""
            ToolTipIcon     =   0
            ToolTipType     =   0
            ttForeColor     =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MaskColor       =   0
            RoundedBordersByTheme=   0   'False
         End
         Begin API_Bible.MyButton mbnBatchAdd 
            Height          =   360
            Left            =   1200
            TabIndex        =   44
            TabStop         =   0   'False
            Top             =   0
            Width           =   390
            _ExtentX        =   688
            _ExtentY        =   635
            Icon            =   "frmMain.frx":180BC
            Style           =   8
            Caption         =   " "
            IconAlign       =   0
            iNonThemeStyle  =   0
            Tooltiptitle    =   ""
            ToolTipIcon     =   0
            ToolTipType     =   0
            ttForeColor     =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MaskColor       =   0
            RoundedBordersByTheme=   0   'False
         End
      End
      Begin VB.Frame faeBrowseToolbar 
         BorderStyle     =   0  'None
         Height          =   360
         Left            =   1260
         TabIndex        =   20
         Top             =   15
         Width           =   2490
         Begin API_Bible.MyButton mbnAddPrivate 
            Height          =   360
            Left            =   1260
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   0
            Width           =   390
            _ExtentX        =   688
            _ExtentY        =   635
            Icon            =   "frmMain.frx":18456
            Style           =   8
            Caption         =   " "
            IconAlign       =   0
            iNonThemeStyle  =   0
            Tooltiptitle    =   ""
            ToolTipIcon     =   0
            ToolTipType     =   0
            ttForeColor     =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MaskColor       =   0
            RoundedBordersByTheme=   0   'False
         End
         Begin API_Bible.MyButton mbnAddPublic 
            Height          =   360
            Left            =   1635
            TabIndex        =   22
            TabStop         =   0   'False
            Top             =   0
            Width           =   390
            _ExtentX        =   688
            _ExtentY        =   635
            Icon            =   "frmMain.frx":187F0
            Style           =   8
            Caption         =   " "
            IconAlign       =   0
            iNonThemeStyle  =   0
            Tooltiptitle    =   ""
            ToolTipIcon     =   0
            ToolTipType     =   0
            ttForeColor     =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MaskColor       =   0
            RoundedBordersByTheme=   0   'False
         End
         Begin API_Bible.MyButton mbnCopyPrivate 
            Height          =   360
            Left            =   435
            TabIndex        =   23
            TabStop         =   0   'False
            Top             =   0
            Width           =   390
            _ExtentX        =   688
            _ExtentY        =   635
            Icon            =   "frmMain.frx":18B8A
            Style           =   8
            Caption         =   " "
            IconAlign       =   0
            iNonThemeStyle  =   0
            Tooltiptitle    =   ""
            ToolTipIcon     =   0
            ToolTipType     =   0
            ttForeColor     =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MaskColor       =   0
            RoundedBordersByTheme=   0   'False
         End
         Begin API_Bible.MyButton mbnCopyPublic 
            Height          =   360
            Left            =   810
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   0
            Width           =   390
            _ExtentX        =   688
            _ExtentY        =   635
            Icon            =   "frmMain.frx":18F24
            Style           =   8
            Caption         =   " "
            IconAlign       =   0
            iNonThemeStyle  =   0
            Tooltiptitle    =   ""
            ToolTipIcon     =   0
            ToolTipType     =   0
            ttForeColor     =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MaskColor       =   0
            RoundedBordersByTheme=   0   'False
         End
         Begin API_Bible.MyButton mbnDeclareLanguage 
            Height          =   360
            Left            =   0
            TabIndex        =   35
            TabStop         =   0   'False
            Top             =   0
            Width           =   390
            _ExtentX        =   688
            _ExtentY        =   635
            Style           =   8
            Caption         =   " "
            IconAlign       =   0
            iNonThemeStyle  =   0
            Tooltiptitle    =   ""
            ToolTipIcon     =   0
            ToolTipType     =   0
            ttForeColor     =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MaskColor       =   0
            RoundedBordersByTheme=   0   'False
         End
         Begin API_Bible.MyButton mbnAddFavorite 
            Height          =   360
            Left            =   2085
            TabIndex        =   43
            TabStop         =   0   'False
            Top             =   0
            Width           =   390
            _ExtentX        =   688
            _ExtentY        =   635
            ButtonEnabled   =   0   'False
            Icon            =   "frmMain.frx":192BE
            Style           =   8
            Caption         =   " "
            IconAlign       =   0
            iNonThemeStyle  =   0
            Enabled         =   0   'False
            Tooltiptitle    =   ""
            ToolTipIcon     =   0
            ToolTipType     =   0
            ttForeColor     =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MaskColor       =   0
            RoundedBordersByTheme=   0   'False
         End
      End
      Begin VB.Frame faeRegisterToolbar 
         BorderStyle     =   0  'None
         Height          =   360
         Left            =   0
         TabIndex        =   25
         Top             =   0
         Visible         =   0   'False
         Width           =   1215
         Begin API_Bible.MyButton mbnCopy 
            Height          =   360
            Left            =   0
            TabIndex        =   26
            TabStop         =   0   'False
            Top             =   0
            Width           =   390
            _ExtentX        =   688
            _ExtentY        =   635
            Icon            =   "frmMain.frx":19658
            Style           =   8
            Caption         =   " "
            iNonThemeStyle  =   0
            Tooltiptitle    =   ""
            ToolTipIcon     =   0
            ToolTipType     =   0
            ttForeColor     =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MaskColor       =   0
            RoundedBordersByTheme=   0   'False
         End
         Begin API_Bible.MyButton mbnClear 
            Height          =   360
            Left            =   825
            TabIndex        =   27
            TabStop         =   0   'False
            Top             =   0
            Width           =   390
            _ExtentX        =   688
            _ExtentY        =   635
            Icon            =   "frmMain.frx":199F2
            Style           =   8
            Caption         =   " "
            iNonThemeStyle  =   0
            Tooltiptitle    =   ""
            ToolTipIcon     =   0
            ToolTipType     =   0
            ttForeColor     =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MaskColor       =   0
            RoundedBordersByTheme=   0   'False
         End
         Begin API_Bible.MyButton mbnCut 
            Height          =   360
            Left            =   375
            TabIndex        =   30
            TabStop         =   0   'False
            Top             =   0
            Width           =   390
            _ExtentX        =   688
            _ExtentY        =   635
            Icon            =   "frmMain.frx":19D8C
            Style           =   8
            Caption         =   " "
            iNonThemeStyle  =   0
            Tooltiptitle    =   ""
            ToolTipIcon     =   0
            ToolTipType     =   0
            ttForeColor     =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MaskColor       =   0
            RoundedBordersByTheme=   0   'False
         End
      End
      Begin API_Bible.MyButton mbnBrowse_Register_Edit 
         Height          =   435
         Index           =   1
         Left            =   4290
         TabIndex        =   18
         TabStop         =   0   'False
         Top             =   0
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   767
         Icon            =   "frmMain.frx":1A126
         Style           =   8
         Caption         =   "寄存 "
         CaptionAlign    =   2
         iNonThemeStyle  =   0
         HighlightColor  =   16777215
         Tooltiptitle    =   ""
         ToolTipIcon     =   0
         ToolTipType     =   0
         ttForeColor     =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MaskColor       =   0
         RoundedBordersByTheme=   0   'False
      End
      Begin API_Bible.MyButton mbnBrowse_Register_Edit 
         Height          =   435
         Index           =   0
         Left            =   3465
         TabIndex        =   19
         TabStop         =   0   'False
         Top             =   0
         Width           =   825
         _ExtentX        =   1455
         _ExtentY        =   767
         Icon            =   "frmMain.frx":1A4C0
         Style           =   8
         Caption         =   "浏览 "
         CaptionAlign    =   2
         iNonThemeStyle  =   0
         HighlightColor  =   16777215
         Tooltiptitle    =   ""
         ToolTipIcon     =   0
         ToolTipType     =   0
         ttForeColor     =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MaskColor       =   0
         RoundedBordersByTheme=   0   'False
      End
      Begin API_Bible.MyButton mbnBrowse_Register_Edit 
         Height          =   435
         Index           =   2
         Left            =   5145
         TabIndex        =   36
         TabStop         =   0   'False
         Top             =   0
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   767
         Icon            =   "frmMain.frx":1A85A
         Style           =   8
         Caption         =   "编辑 "
         CaptionAlign    =   2
         iNonThemeStyle  =   0
         HighlightColor  =   16777215
         Tooltiptitle    =   ""
         ToolTipIcon     =   0
         ToolTipType     =   0
         ttForeColor     =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MaskColor       =   0
         RoundedBordersByTheme=   0   'False
      End
   End
   Begin API_Bible.MyButton mbnInfoShow 
      Height          =   360
      Left            =   615
      TabIndex        =   13
      TabStop         =   0   'False
      Top             =   525
      Width           =   1920
      _ExtentX        =   3387
      _ExtentY        =   635
      Icon            =   "frmMain.frx":1ABF4
      Style           =   8
      Caption         =   " "
      iNonThemeStyle  =   0
      Tooltiptitle    =   ""
      ToolTipIcon     =   1
      ToolTipType     =   1
      ttForeColor     =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaskColor       =   0
      RoundedBordersByTheme=   0   'False
   End
   Begin API_Bible.MyButton mbnFloatPrompt 
      Height          =   345
      Left            =   8265
      TabIndex        =   12
      Top             =   1920
      Visible         =   0   'False
      Width           =   375
      _ExtentX        =   661
      _ExtentY        =   609
      Icon            =   "frmMain.frx":1AC10
      Style           =   8
      Caption         =   " "
      IconAlign       =   0
      iNonThemeStyle  =   0
      Tooltiptitle    =   ""
      ToolTipIcon     =   0
      ToolTipType     =   1
      ttForeColor     =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaskColor       =   0
      RoundedBordersByTheme=   0   'False
   End
   Begin API_Bible.MyImageList MyImageList1 
      Left            =   6660
      Top             =   1080
      _ExtentX        =   3440
      _ExtentY        =   820
      Images0         =   "frmMain.frx":1AFAA
      Images1         =   "frmMain.frx":1B344
      Images2         =   "frmMain.frx":1B6DE
      Images3         =   "frmMain.frx":1BA78
      Images4         =   "frmMain.frx":1BE12
      Images5         =   "frmMain.frx":1C1AC
      Images6         =   "frmMain.frx":1C546
      ImageCount      =   7
      CurrentImage    =   4
   End
   Begin API_Bible.MyListBox mlbListBox 
      Height          =   2010
      Index           =   2
      Left            =   600
      TabIndex        =   11
      Top             =   960
      Visible         =   0   'False
      Width           =   1920
      _ExtentX        =   3387
      _ExtentY        =   3545
      Picture         =   "frmMain.frx":1C8E0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      IconFocus       =   0   'False
      RowHeight       =   18
      ShowIcon        =   -1  'True
      AutoHideScrollBars=   -1  'True
   End
   Begin API_Bible.MyListBox mlbListBox 
      Height          =   2325
      Index           =   1
      Left            =   600
      TabIndex        =   10
      Top             =   960
      Visible         =   0   'False
      Width           =   1920
      _ExtentX        =   3387
      _ExtentY        =   4101
      Picture         =   "frmMain.frx":1C8FC
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      IconFocus       =   0   'False
      RowHeight       =   18
      ShowIcon        =   -1  'True
      AutoHideScrollBars=   -1  'True
   End
   Begin API_Bible.MyListBox mlbListBox 
      Height          =   2655
      Index           =   0
      Left            =   600
      TabIndex        =   9
      Top             =   960
      Width           =   1920
      _ExtentX        =   3387
      _ExtentY        =   4683
      Picture         =   "frmMain.frx":1C918
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      IconFocus       =   0   'False
      RowHeight       =   18
      ShowIcon        =   -1  'True
      AutoHideScrollBars=   -1  'True
   End
   Begin VB.PictureBox Picture2 
      BorderStyle     =   0  'None
      Height          =   3075
      Left            =   90
      ScaleHeight     =   3075
      ScaleWidth      =   525
      TabIndex        =   5
      Top             =   965
      Width           =   525
      Begin API_Bible.MyButton mbnSwap 
         Height          =   615
         Index           =   2
         Left            =   0
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   1230
         Width           =   540
         _ExtentX        =   953
         _ExtentY        =   1085
         Icon            =   "frmMain.frx":1C934
         Style           =   8
         Caption         =   " 常数 "
         IconAlign       =   3
         CaptionAlign    =   4
         iNonThemeStyle  =   0
         HighlightColor  =   16777215
         Tooltiptitle    =   ""
         ToolTipIcon     =   1
         ToolTipType     =   0
         ttForeColor     =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MaskColor       =   0
         RoundedBordersByTheme=   0   'False
      End
      Begin API_Bible.MyButton mbnSwap 
         Height          =   615
         Index           =   1
         Left            =   0
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   615
         Width           =   540
         _ExtentX        =   953
         _ExtentY        =   1085
         Icon            =   "frmMain.frx":1CCCE
         Style           =   8
         Caption         =   " 类型 "
         IconAlign       =   3
         CaptionAlign    =   4
         iNonThemeStyle  =   0
         HighlightColor  =   16777215
         Tooltiptitle    =   ""
         ToolTipIcon     =   1
         ToolTipType     =   0
         ttForeColor     =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MaskColor       =   0
         RoundedBordersByTheme=   0   'False
      End
      Begin API_Bible.MyButton mbnSwap 
         Height          =   615
         Index           =   0
         Left            =   0
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   0
         Width           =   540
         _ExtentX        =   953
         _ExtentY        =   1085
         Icon            =   "frmMain.frx":1D068
         Style           =   8
         Caption         =   " 函数 "
         IconAlign       =   3
         CaptionAlign    =   4
         iNonThemeStyle  =   0
         HighlightColor  =   16777215
         Tooltiptitle    =   ""
         ToolTipIcon     =   1
         ToolTipType     =   0
         ttForeColor     =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MaskColor       =   0
         RoundedBordersByTheme=   0   'False
      End
      Begin API_Bible.MyButton mbnSwap 
         Height          =   615
         Index           =   3
         Left            =   0
         TabIndex        =   38
         TabStop         =   0   'False
         Top             =   1845
         Width           =   540
         _ExtentX        =   953
         _ExtentY        =   1085
         Icon            =   "frmMain.frx":1D402
         Style           =   8
         Caption         =   " 分类 "
         IconAlign       =   3
         CaptionAlign    =   4
         iNonThemeStyle  =   0
         HighlightColor  =   16777215
         Tooltiptitle    =   ""
         ToolTipIcon     =   1
         ToolTipType     =   0
         ttForeColor     =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MaskColor       =   0
         RoundedBordersByTheme=   0   'False
      End
      Begin API_Bible.MyButton mbnSwap 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   40
         TabStop         =   0   'False
         Top             =   2460
         Width           =   540
         _ExtentX        =   953
         _ExtentY        =   1085
         Icon            =   "frmMain.frx":1D79C
         Style           =   8
         Caption         =   " 收藏 "
         IconAlign       =   3
         CaptionAlign    =   4
         iNonThemeStyle  =   0
         HighlightColor  =   16777215
         Tooltiptitle    =   ""
         ToolTipIcon     =   1
         ToolTipType     =   0
         ttForeColor     =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MaskColor       =   0
         RoundedBordersByTheme=   0   'False
      End
   End
   Begin API_Bible.MySysTray MySysTray1 
      Left            =   7545
      Top             =   1770
      _extentx        =   900
      _extenty        =   900
      intray          =   -1  'True
      traytip         =   ""
   End
   Begin API_Bible.MyComboBox cbbInput 
      Height          =   315
      Left            =   795
      TabIndex        =   0
      Top             =   105
      Width           =   5220
      _ExtentX        =   9208
      _ExtentY        =   556
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty DropDownFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Cols            =   3
      ColumnHeaders   =   -1  'True
      ColumnResize    =   -1  'True
      ColumnSort      =   -1  'True
      Editable        =   -1  'True
      HotButtonBackColor=   0
   End
   Begin API_Bible.MyButton mbnRadar 
      Height          =   345
      Left            =   7260
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   4950
      Width           =   360
      _ExtentX        =   635
      _ExtentY        =   609
      Icon            =   "frmMain.frx":1DB36
      Style           =   8
      Caption         =   " "
      iNonThemeStyle  =   0
      Tooltiptitle    =   ""
      ToolTipIcon     =   0
      ToolTipType     =   0
      ttForeColor     =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaskColor       =   0
      RoundedBordersByTheme=   0   'False
   End
   Begin API_Bible.MyButton mbnAbout 
      Height          =   345
      Left            =   8130
      TabIndex        =   4
      TabStop         =   0   'False
      Top             =   4950
      Width           =   360
      _ExtentX        =   635
      _ExtentY        =   609
      Icon            =   "frmMain.frx":1DED0
      Style           =   8
      Caption         =   " "
      iNonThemeStyle  =   0
      Tooltiptitle    =   ""
      ToolTipIcon     =   0
      ToolTipType     =   0
      ttForeColor     =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaskColor       =   0
      RoundedBordersByTheme=   0   'False
   End
   Begin API_Bible.MyButton mbnFrontad 
      Height          =   330
      Left            =   8175
      TabIndex        =   14
      TabStop         =   0   'False
      Top             =   90
      Width           =   420
      _ExtentX        =   741
      _ExtentY        =   582
      Icon            =   "frmMain.frx":1E26A
      Style           =   8
      Caption         =   " "
      IconAlign       =   0
      iNonThemeStyle  =   0
      Tooltiptitle    =   ""
      ToolTipIcon     =   0
      ToolTipType     =   0
      ttForeColor     =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaskColor       =   0
      RoundedBordersByTheme=   0   'False
   End
   Begin API_Bible.MyButton mbnBackwards 
      Height          =   330
      Left            =   7710
      TabIndex        =   15
      TabStop         =   0   'False
      Top             =   90
      Width           =   420
      _ExtentX        =   741
      _ExtentY        =   582
      Icon            =   "frmMain.frx":1E604
      Style           =   8
      Caption         =   " "
      IconAlign       =   0
      iNonThemeStyle  =   0
      Tooltiptitle    =   ""
      ToolTipIcon     =   0
      ToolTipType     =   0
      ttForeColor     =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaskColor       =   0
      RoundedBordersByTheme=   0   'False
   End
   Begin API_Bible.MyButton mbnOption 
      Height          =   345
      Left            =   7680
      TabIndex        =   16
      TabStop         =   0   'False
      Top             =   4950
      Width           =   360
      _ExtentX        =   635
      _ExtentY        =   609
      Icon            =   "frmMain.frx":1E99E
      Style           =   8
      Caption         =   " "
      iNonThemeStyle  =   0
      Tooltiptitle    =   ""
      ToolTipIcon     =   0
      ToolTipType     =   0
      ttForeColor     =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaskColor       =   0
      RoundedBordersByTheme=   0   'False
   End
   Begin API_Bible.MyMultiTextBox mtbRegisterDeclare 
      Height          =   2760
      Left            =   2640
      TabIndex        =   28
      Top             =   960
      Visible         =   0   'False
      Width           =   3330
      _extentx        =   5874
      _extenty        =   4868
      locked          =   -1  'True
      showclosebutton =   -1  'True
   End
   Begin API_Bible.MyMultiTextBox mtbShowDeclare 
      Height          =   3165
      Left            =   2640
      TabIndex        =   29
      Top             =   960
      Width           =   3885
      _extentx        =   6853
      _extenty        =   5583
      locked          =   -1  'True
   End
   Begin API_Bible.MyButton mbnColorPicker 
      Height          =   345
      Left            =   6870
      TabIndex        =   42
      TabStop         =   0   'False
      Top             =   4950
      Width           =   360
      _ExtentX        =   635
      _ExtentY        =   609
      Icon            =   "frmMain.frx":1ED38
      Style           =   8
      Caption         =   " "
      iNonThemeStyle  =   0
      Tooltiptitle    =   ""
      ToolTipIcon     =   0
      ToolTipType     =   0
      ttForeColor     =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaskColor       =   0
      RoundedBordersByTheme=   0   'False
   End
   Begin API_Bible.MyButton mbnSwapQueryMode 
      Height          =   330
      Left            =   7200
      TabIndex        =   53
      TabStop         =   0   'False
      Top             =   90
      Width           =   420
      _ExtentX        =   741
      _ExtentY        =   582
      Icon            =   "frmMain.frx":1F0D2
      Style           =   8
      Caption         =   " "
      IconAlign       =   0
      iNonThemeStyle  =   0
      Tooltiptitle    =   ""
      ToolTipIcon     =   1
      ToolTipType     =   1
      ttForeColor     =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaskColor       =   0
      RoundedBordersByTheme=   0   'False
   End
   Begin VB.Image imgGroup 
      Height          =   240
      Index           =   7
      Left            =   6960
      Picture         =   "frmMain.frx":1F46C
      Top             =   2490
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.Image imgGroup 
      Height          =   240
      Index           =   6
      Left            =   6675
      Picture         =   "frmMain.frx":1F9F6
      Top             =   2490
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.Image imgGroup 
      Height          =   240
      Index           =   5
      Left            =   6945
      Picture         =   "frmMain.frx":1FF80
      Top             =   2190
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.Image imgGroup 
      Height          =   240
      Index           =   4
      Left            =   6675
      Picture         =   "frmMain.frx":2050A
      Top             =   2190
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.Image imgGroup 
      Height          =   240
      Index           =   3
      Left            =   6945
      Picture         =   "frmMain.frx":20A94
      Top             =   1935
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.Image imgGroup 
      Height          =   240
      Index           =   2
      Left            =   6675
      Picture         =   "frmMain.frx":20E1E
      Top             =   1950
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.Image imgGroup 
      Height          =   240
      Index           =   1
      Left            =   6945
      Picture         =   "frmMain.frx":211A8
      Top             =   1680
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.Image imgGroup 
      Height          =   240
      Index           =   0
      Left            =   6675
      Picture         =   "frmMain.frx":21532
      Top             =   1680
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.Image imgButtonPosTop 
      Height          =   165
      Left            =   585
      MouseIcon       =   "frmMain.frx":218BC
      MousePointer    =   99  'Custom
      Picture         =   "frmMain.frx":21BC6
      Top             =   4890
      Visible         =   0   'False
      Width           =   165
   End
   Begin VB.Label lblInfoShowBar 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Height          =   180
      Left            =   915
      TabIndex        =   2
      Top             =   6000
      Width           =   90
   End
   Begin VB.Image imgButtonPosDefault 
      Height          =   150
      Left            =   555
      MouseIcon       =   "frmMain.frx":222B0
      MousePointer    =   99  'Custom
      Picture         =   "frmMain.frx":225BA
      Top             =   5025
      Width           =   225
   End
   Begin VB.Label lblInputKeykords 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "输入:"
      ForeColor       =   &H80000008&
      Height          =   180
      Left            =   180
      TabIndex        =   1
      Top             =   165
      Width           =   450
   End
   Begin VB.Menu mnuPopupMenu1 
      Caption         =   "PopupMenu"
      Visible         =   0   'False
      Begin VB.Menu mnuDeclareLanguage 
         Caption         =   "VB6.0与以下版本声明方式"
         Index           =   0
      End
      Begin VB.Menu mnuDeclareLanguage 
         Caption         =   "VB7.x/8.0与以上版本传统声明方式"
         Index           =   1
      End
      Begin VB.Menu mnuDeclareLanguage 
         Caption         =   "VB7.x/8.0与以上版本DllImport声明方式"
         Index           =   2
      End
      Begin VB.Menu mnuDeclareLanguage 
         Caption         =   "C# 1.x DllImport声明方式"
         Index           =   3
      End
      Begin VB.Menu mnuDeclareLanguage 
         Caption         =   "C# 2.0 DllImport声明方式"
         Index           =   4
      End
      Begin VB.Menu mnuDeclareLanguage 
         Caption         =   "易语言声明方式"
         Index           =   5
      End
   End
   Begin VB.Menu mnuPopupMenu2 
      Caption         =   "PopupMenu"
      Visible         =   0   'False
      Begin VB.Menu mnuAllSpread 
         Caption         =   "全部展开"
      End
      Begin VB.Menu mnuAllShrink 
         Caption         =   "全部缩拢"
      End
      Begin VB.Menu mnustp0 
         Caption         =   "-"
      End
      Begin VB.Menu mnuAutoExtend 
         Caption         =   "自动伸展"
      End
   End
   Begin VB.Menu mnuPopupMenu3 
      Caption         =   "PopupMenu"
      Visible         =   0   'False
      Begin VB.Menu mnuAllSpread1 
         Caption         =   "全部展开"
      End
      Begin VB.Menu mnuAllShrink1 
         Caption         =   "全部缩拢"
      End
      Begin VB.Menu mnustp1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuAutoExtend1 
         Caption         =   "自动伸展"
      End
   End
   Begin VB.Menu mnuPopupMenu4 
      Caption         =   "PopupMenu"
      Visible         =   0   'False
      Begin VB.Menu mnuQuery 
         Caption         =   "查询"
         Checked         =   -1  'True
      End
      Begin VB.Menu mnuAllQuery 
         Caption         =   "全文查询"
      End
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'****************************************************************************
'人人为我，我为人人
'枕善居收藏整理
'发布日期：2007/07/04
'描    述： 超强中文API函数浏览器 Ver 3.5.2
'网    站：http://www.Mndsoft.com/  (VB6源码博客)
'网    站：http://www.VbDnet.com/   (VB.NET源码博客,主要基于.NET2005)
'e-mail  ：Mndsoft@163.com
'e-mail  ：Mndsoft@126.com
'OICQ    ：88382850
'          如果您有新的好的代码别忘记给枕善居哦!
'****************************************************************************
Option Explicit

'在VB编程中实现XP下面XP界面
Private Declare Sub InitCommonControls Lib "comctl32.dll" ()

'-------------------------------------------------

'关键字处理类
Private MyFormatCharacter As clsFormatCharacter

'处理关键字如得到函数、类型、常数、清除Private Public 关键字
Private MyDisposeCharacter As clsDisposeCharacter

'界面代理
Private MyInterfaceDeputize As clsInterfaceDeputize

'-------------------------------------------------
'保存设置的备份，已判断是否改变
Private strOptionValueChange As String

'数据库路径
Private strDatabasePath As String

'查看的最后一个函数、类型、常数名
Private strFunctionTypeConstName As String

'查看的最后一个是什么
Private bteViewFunctionTypeConst As Byte

'当前选中的选项卡 <函数> <类型> <常数>
Private intTabSelitem As Byte

'垂直水平分隔条是否按下
Private blnSplitterBarDown As Boolean

'垂直水平分隔条移动位置
Private logSplitterBarMovePos As Long

'把函数类型常数封装为类
Private blnFunctionTypeConstToClass As Boolean

'保持每个函数与相关类型常数独立性
Private blnFunctionTypeConstAutocephaly As Boolean

'自动添加imports 与using
Private blnAutoAddImportsUsing As Boolean

'自动感知类型常量
Private blnAutoApperceiveTypeConst As Boolean

'刚启动程序后如果没有使用查询后浏览一条记录
'而是直接添加数据，添加数据时就不知道是添加什么
'所以要在还有没执行查询浏览前，添加什么由选中的是那个选项卡决定
Private blnFindBrowseForward As Boolean

'分类　中的某一项是否展开
Private blnClassItemSpread() As Boolean

'收藏 中的某一项是否展开
Private blnFavoriteItemSpread() As Boolean

'------------------------------------------------------------------------
Private Const PROMPT = "提示"
Private Const QUAERE = "询问"
Private Const DELETE_SUCCEED = "删除成功 !"
Private Const APPEND_SUCCEED = "添加成功 !"
Private Const CHANGE_SUCCEED = "修改成功 !"


Private Const FUNCTION_TEXT = "函数"
Private Const TYPE_TEXT = "类型"
Private Const CONST_TEXT = "常数"
Private Const COPYRIGHT_INFO = "中国开源博客室荣誉出品"

Private Const CLICK_SEARCH_TEXT = "单击搜索: "
Private Const HELP_TEXT = "帮助"
Private Const MULTI_TEXTBOX_CAPTION = "分类|声明|说明|返回值|参数|备注|类库|示例"
Private Const OS_EDITION_TEXT = "操作系统版本: "
Private Const WINDOW_SET_TOP = "窗口置顶/取消置顶"

Private Const CLICK_LIST_ALL = "单击列出所有"

Private Const FORMAT_STRING_TEXT = "<内容|<类型|<日期/时间"

Private Const VBNET_IMPORTS_TEXT = "Imports System.Runtime.InteropServices"
Private Const CSHARP_IMPORTS_TEXT = "using System.Runtime.InteropServices;"
Private Const VB6_OPTION_EXPLICIT_TEXT = "Option Explicit"

'初始化界面浮动提示
Private Sub InitToolTipText()

    mbnNew.ToolTipText = "新建"
    mbnSave.ToolTipText = "保存"
    mbnDelete.ToolTipText = "删除"
    mbnBatchAdd.ToolTipText = "批量导入"
    
    mbnBackwards.ToolTipText = "向前"
    mbnFrontad.ToolTipText = "向后"
    mbnSwapQueryMode.ToolTipText = "查询方式切换"
    mbnSwapQueryMode.ToolTipTitle = "提示"
         
    mbnColorPicker.ToolTipText = "颜色采集"
    mbnRadar.ToolTipText = "雷达"
    mbnOption.ToolTipText = "配置"
    mbnAbout.ToolTipText = "关于"
    
    mbnCopy.ToolTipText = "复制全部"
    mbnCut.ToolTipText = "剪切全部"
    mbnClear.ToolTipText = "清空寄存器"
    
    mbnDeclareLanguage.ToolTipText = "添加复制声明时转换成相应的语言格式"
    mbnAddPublic.ToolTipText = "添加公有声明到寄存器"
    mbnAddPrivate.ToolTipText = "添加私有声明到寄存器"
    mbnCopyPublic.ToolTipText = "复制公有声明剪贴板"
    mbnCopyPrivate.ToolTipText = "复制私有声明剪贴板"
    mbnAddFavorite.ToolTipText = "添加到收藏夹"
    
    mbnBrowse_Register_Edit(0).ToolTipText = "声明浏览"
    mbnBrowse_Register_Edit(1).ToolTipText = "声明寄存"
    mbnBrowse_Register_Edit(2).ToolTipText = "声明编辑"
    
    imgButtonPosTop.ToolTipText = "钉子"
    imgButtonPosDefault.ToolTipText = imgButtonPosTop.ToolTipText
    
    mbnInfoShow.ToolTipTitle = "提示"
    
    mbnAddFavoriteColl.ToolTipText = "添加收藏集"
    mbnDeleteFavoriteColl.ToolTipText = "删除收藏集"
    mbnRenameFavoriteColl.ToolTipText = "重命名收藏集"
    mbnDeleteFavoriteItem.ToolTipText = "删除收藏集项"
    mbnSearchFavoriteCollDown.ToolTipText = "向下搜索收藏集名"
    mbnSearchFavoriteCollUp.ToolTipText = "向上搜索收藏集名"
    mbnSearchFavoriteCollDown.ToolTipText = "向下搜索收藏集名"

End Sub
Private Sub Form_Initialize()
    '初始化公共控件 实现XP效果(必需资源文件一起使用)
    InitCommonControls
End Sub

Private Sub mbnBackwards_Click()
    On Error GoTo 0
    '前进  >>>
    If cbbInput.ListIndex = cbbInput.ListCount - 1 Or cbbInput.ListCount = 0 Then Exit Sub
    cbbInput.ListIndex = cbbInput.ListIndex + 1
    cbbInput_ClickItem cbbInput.ListIndex, 0, 0
End Sub

Private Sub mbnFrontad_Click()
    On Error GoTo 0
    
    '后退  <<<
    If cbbInput.ListIndex = 0 Or cbbInput.ListCount = 0 Then Exit Sub
    cbbInput.ListIndex = cbbInput.ListIndex - 1
    cbbInput_ClickItem cbbInput.ListIndex, 0, 0
End Sub

Private Sub cbbInput_ClickItem(ListIndex As Long, Button As Integer, Shift As Integer)
    Dim strTemp As String
    strTemp = cbbInput.ItemText(ListIndex, 1)
    
    Dim intIndex As Integer
    intIndex = Val(IIf(strTemp = FUNCTION_TEXT, "0", IIf(strTemp = TYPE_TEXT, 1, 2)))
    
    mbnSwap_Click intIndex
    cbbInput_Change cbbInput.List(ListIndex)
    mlbListBox(intTabSelitem).ListIndex = 0

End Sub

Private Sub cbbInput_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        cbbInput_Change cbbInput.Text
    End If
End Sub
'指定字符个数
Private Function CharacterCount(Text As String, Character As String) As Long
    
    Dim lngTextLength As Long
    lngTextLength = Len(Text)
        
    Dim I As Long
    
    For I = 1 To lngTextLength
        
        '优化前的代码
'        If Mid$(Text, I, 1) = Character Then
'            CharacterCount = CharacterCount + 1
'        End If
        
        '优化后的代码
        CharacterCount = CharacterCount - (Mid$(Text, I, 1) = Character)
        
        '理解:
        '比较操作结果要么是0(False), 要么是-1(True)
        '5 - -1 = 6 '减负数等于加正数
        'MID$比MID要快　原因在返回类型 返回值为String要比返回值为Variant要快
        
    Next I
    
End Function

Private Sub cbbInput_Change(Text As String)
            
    Dim intCurrentlyItem As Integer
        
    If intTabSelitem = 3 Or intTabSelitem = 4 Then
        intCurrentlyItem = 0
    Else
        intCurrentlyItem = intTabSelitem
    End If
    
    '清除已添加项目
    mlbListBox(intCurrentlyItem).Clear
    
    '清除空格
    Text = Trim$(Text)
    
    '为空或[]不配对则
    If Len(Text) = 0 _
        Or CharacterCount(Text, "[") <> CharacterCount(Text, "]") Then
        '显示"博雅工作室荣誉出品"
        lblInfoShowBar.Caption = COPYRIGHT_INFO
        Exit Sub
        
    End If
    
    '单引号删除
    Text = Replace(Text, "'", "")

    '搜索API函数
    Dim recTempSaveItemName As Recordset
    
    Select Case intCurrentlyItem
        Case 0
            If mnuQuery.Checked Then '搜索函数
                If SearchAPI.SearchFunction(Text, recTempSaveItemName) = False Then GoTo SHOWRECCOUNT
            Else '全文搜索函数
                If SearchAPI.FullSearchFunction(Text, recTempSaveItemName) = False Then GoTo SHOWRECCOUNT
            End If
        Case 1 '搜索类型
            If mnuQuery.Checked Then
                If SearchAPI.SearchType(Text, recTempSaveItemName) = False Then GoTo SHOWRECCOUNT
            Else '全文搜索类型
                If SearchAPI.FullSearchType(Text, recTempSaveItemName) = False Then GoTo SHOWRECCOUNT
            End If
        Case 2 '搜索常数
            If mnuQuery.Checked Then
                If SearchAPI.SearchConst(Text, recTempSaveItemName) = False Then GoTo SHOWRECCOUNT
            Else '全文搜索常数
                If SearchAPI.FullSearchConst(Text, recTempSaveItemName) = False Then GoTo SHOWRECCOUNT
            End If
    End Select
    
    '移到首条记录
    recTempSaveItemName.MoveFirst
    
    Do While Not recTempSaveItemName.EOF

        mlbListBox(intCurrentlyItem).AddItem _
            Trim$(recTempSaveItemName.Fields(0)) _
            , , CLng(intCurrentlyItem)

        '下移一条记录
        recTempSaveItemName.MoveNext

    Loop

    mlbListBox(intCurrentlyItem).ListCount
    
    '刷新列表框
    mlbListBox(intCurrentlyItem).Refresh
   
SHOWRECCOUNT:

    '显示搜索数
    lblInfoShowBar.Caption = "搜索到: " & mlbListBox(intCurrentlyItem).ListCount & "  项"

End Sub
'载入设置
Private Sub ReLoadOption()

    '设置
    With MyFormatCharacter
    
        '添加函数中的类型
        .AddFunctionType = CBool(ReadOption(2))
        
        '添加类型中的类型
        .AddTypeType = CBool(ReadOption(3))
        
        '添加类型中的常数
        .AddTypeConst = CBool(ReadOption(4))
        
        '添加常数中的常数
        .AddConstConst = CBool(ReadOption(5))
        
        '自动整理代码
        .AutoTrimCode = CBool(ReadOption(6))
        
        '自动感知类型常量
        blnAutoApperceiveTypeConst = CBool(ReadOption(7))

        '将C#结构体添加为结构体还是类
        .CSharpStructureAddClass = CBool(ReadOption(8))

        '将VB.net结构体添加为结构体还是类
        .VBnetStructureAddClass = CBool(ReadOption(8))
        
        '自动添加Imports/using
        blnAutoAddImportsUsing = CBool(ReadOption(9))
        
        '自动添加注释
        .AddExplain = CBool(ReadOption(10))
        
        'VB6注释样式
        .VB6NoteStyle = ReadOption(11)
        
        'C#注释样式
        .CSharpNoteStyle = ReadOption(12)
        
        '花括号样式
        .psParenthesesStyle = ReadOption(13)
        
        '显示声明vb常数
        .VBShowDeclareConst = ReadOption(47)
        
        '显示声明VbNet常数
        .VBNetShowDeclareConst = ReadOption(48)
        
        '========测试=========
        'DllImport设置----------------------------
        .blnAddSetLastError = CBool(ReadOption(15))
        .blnAddDICharSet = CBool(ReadOption(16))
        .blnAddExactSpelling = CBool(ReadOption(17))
        .blnAddCallingConvention = CBool(ReadOption(18))
        
        .blnSetLastError = CBool(ReadOption(19))
        .csDICharSet = ReadOption(20)
        .blnExactSpelling = CBool(ReadOption(21))
        .ccCallingConvention = ReadOption(22)
        
        .blnRemarkSetLastError = CBool(ReadOption(23))
        .blnRemarkDICharSet = CBool(ReadOption(24))
        .blnRemarkExactSpelling = CBool(ReadOption(25))
        .blnRemarkCallingConvention = CBool(ReadOption(26))
        
        'StructLayout设置-------------------------
        
        .blnAddSLCharSet = CBool(ReadOption(27))
        .blnAddLayoutKind = CBool(ReadOption(28))
        .blnAddPack = CBool(ReadOption(29))
        .blnAddSize = CBool(ReadOption(30))

        .lkLayoutKind = ReadOption(31)
        .csSLCharSet = ReadOption(32)
        .btePack = CByte(ReadOption(33))

        .blnRemarkSLCharSet = CBool(ReadOption(34))
        .blnRemarkPack = CBool(ReadOption(35))
        .blnRemarkSize = CBool(ReadOption(36))

    End With
    
    '保持函数与函数之间的独立性
    blnFunctionTypeConstAutocephaly = CBool(ReadOption(37))
    
    '把函数类型常量封装为类
    blnFunctionTypeConstToClass = CBool(ReadOption(38))

End Sub
Private Sub Form_Load()
   
    '得到程序目录的绝对路径
    strApplicationPath = App.Path
    If Right$(strApplicationPath, 1) <> "\" Then strApplicationPath = strApplicationPath & "\"
    
    '配置文件不存在则建立
    Dim lngFno As Long
    lngFno = FreeFile
    
    If Len(Dir(strApplicationPath & App.Title & ".INI")) = 0 Then '共54位, 当前使用了53位
            
        '初始化的配置值
        strOptionValue = "111111101100031111000100001100000000000000013000100000"
        Open strApplicationPath & App.Title & ".INI" For Output As #lngFno
        Print #lngFno, "[Option]"
        Print #lngFno, "Option = " & strOptionValue
        Print #lngFno, "Top = " & CStr(Me.Top)
        Print #lngFno, "Left = " & CStr(Me.Left)
        Print #lngFno, "Width = " & CStr(Me.Width)
        Print #lngFno, "Height = " & CStr(Me.Height)
        Print #lngFno, "[ParameterReplace]"
        Print #lngFno, "hdc = 设备描述句柄"
        Print #lngFno, "hWnd = 句柄"
        Print #lngFno, "Handle = 句柄"
        Print #lngFno, "wType = 类型"
        Print #lngFno, "dwType = 类型"
        Print #lngFno, "lpText = 文本"
        Print #lngFno, "lpCaption = 标题"
        Print #lngFno, "lParam = 参数"
        Print #lngFno, "WParam = 参数"
        Print #lngFno, "wMsg = 消息"
        Print #lngFno, "lParam1 = 参数1"
        Print #lngFno, "lParam2 = 参数2"
        
        Close #lngFno
                
    End If
    
    '-------------------------------------------------------------------------------
    
    '读配置
    Open strApplicationPath & App.Title & ".INI" For Input As #lngFno
    Line Input #lngFno, strOptionValue  '读取的第一行不要
    Line Input #lngFno, strOptionValue  '这行才是配置
    
    '得到配置值
    strOptionValue = Mid$(strOptionValue, InStr(1, strOptionValue, "=") + 2)
    
    '保存读取到的窗口位置
    Dim strWindowsTop As String
    Dim strWindowsLeft As String
    
    '不管设不设置窗体位置都要读一下
    Line Input #lngFno, strWindowsTop
    Line Input #lngFno, strWindowsLeft
    
    '读得到窗体位置
    If ReadOption(39) = 1 Then
        Me.Top = CLng(Mid$(strWindowsTop, InStr(1, strWindowsTop, "=") + 2))
        Me.Left = CLng(Mid$(strWindowsLeft, InStr(1, strWindowsLeft, "=") + 2))
    End If
    
    '保存读取到的窗口大小
    Dim strWindowsWidth As String
    Dim strWindowsHeight As String
        
    '不管设不设置窗体大小都要读一下
    Line Input #lngFno, strWindowsWidth
    Line Input #lngFno, strWindowsHeight
        
    '读得到窗体大小
    If ReadOption(40) = 1 Then
        Me.Width = CLng(Mid$(strWindowsWidth, InStr(1, strWindowsWidth, "=") + 2))
        Me.Height = CLng(Mid$(strWindowsHeight, InStr(1, strWindowsHeight, "=") + 2))
    End If
    
    '保存读取的一行
    Dim strNewLine As String
    
    '保存文本分割
    Dim strSplitParameter() As String
    
    Line Input #lngFno, strNewLine '这么读取后扔掉
    
    '读汉化易语言参数列表
    Do Until EOF(lngFno)
        Line Input #lngFno, strNewLine
        strSplitParameter = Split(strNewLine, "=")
        lstEnglish.AddItem Trim$(strSplitParameter(0))
        lstChinese.AddItem Trim$(strSplitParameter(1))
    Loop
    
    Close #lngFno
    '-------------------------------------------------------------------------------
    
    If ReadOption(40) = 0 Then
    
        '根据分辨率设置程序窗口大小
        Select Case Screen.Width \ 15
        Case 640
            Me.Width = 9000
            Me.Height = 6200
        Case 800
            Me.Width = 9600
            Me.Height = 7200
        Case 1024
            Me.Width = 12000
            Me.Height = 9000
        End Select
        
    End If
        
    '设置窗口位置
    If ReadOption(39) = 0 Then
        Me.Left = (Screen.Width - Me.Width) \ 2
        Me.Top = (Screen.Height - Me.Height) \ 2
    End If
        
    '保存一个备份，在程序退出时比较设置是否改变
    strOptionValueChange = strOptionValue
    
    '显示logo
    If ReadOption(1) = 1 Then
        '载入logo
        Load frmSplash
        frmSplash.Show
        frmSplash.Refresh
    End If
    
    '初始化界面代理
    Set MyInterfaceDeputize = New clsInterfaceDeputize

    '初始化工具栏位置
    faeBrowseToolbar.Move 0, 0
    faeRegisterToolbar.Move 0, 0
    faeEditToolbar.Move 0, 0
   
    '设置托盘图像为窗体图标
    Set MySysTray1.TrayIcon = imgGroup(1).Picture
    
    '设置托盘浮动提示为为窗口标题名
    MySysTray1.TrayTip = Me.Caption
    
    '数据库的路径
    strDatabasePath = strApplicationPath & "APIDataBase.mdb"
    
    If Len(Dir(strDatabasePath)) = 0 Then
        '提示未找到
        MsgBox "未找到API数据库路径, 请重新安装本软件 !", vbExclamation, PROMPT
    Else
        
        '创建搜索处理类实例
        Set SearchAPI = New clsSearchAPI
        
        '打开数据库
        SearchAPI.OpenDb strDatabasePath
            
        '初始化字符处理类
        Set MyDisposeCharacter = New clsDisposeCharacter
        
        '初始化字符处理类
        Set MyFormatCharacter = New clsFormatCharacter
        
        '=================================================
        '载入设置
        ReLoadOption
        '=================================================
    End If
    
    '设置默认状态提示信息
    lblInfoShowBar.Caption = COPYRIGHT_INFO
    
    '载入分类
    RefreshClassifyListBox
    
    '载入收藏
    RefreshFavoriteListBox
    
    '初始化显示函数查询面板
    mbnSwap_Click 0
    
    '初始化显示浏览面板
    mbnBrowse_Register_Edit_Click 0
    
    Dim I As Long
    
    '显示软件信息
    Dim strCaption(4) As String
    Dim strText(4) As String
    
    For I = 0 To 4
        strText(I) = LoadResString(I)
        strCaption(I) = LoadResString(I + 5)
    Next I
        
    mtbShowDeclare.PanelCountAdd strCaption, strText
    
    Me.Caption = App.Title
    
    Me.Show
    
    '给列表框设置图像列表框

    For I = 0 To mlbListBox.UBound
        Set mlbListBox(I).ImageList = MyImageList1
    Next I
    
    cbbInput.FormatString = FORMAT_STRING_TEXT
    SizeColWidth
            
    '默认添加格式
    mnuDeclareLanguage_Click ReadOption(45)
    
    '初始化界面浮动提示
    InitToolTipText
    
    '是否窗口置顶
    If ReadOption(41) = 1 Then
        imgButtonPosDefault_MouseDown 0, 0, 0, 0
    End If
    
    '浏览器面板自动伸展
    If ReadOption(42) = 1 Then
        mnuAutoExtend_Click
    End If
    
    '寄存器面板自动伸展
    If ReadOption(43) = 1 Then
        mnuAutoExtend1_Click
    End If
    
    '显示logo
    If ReadOption(1) = 1 Then
        '卸载logo
        Unload frmSplash
    End If
    
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblInfoShowBar.Caption = COPYRIGHT_INFO
End Sub
Private Sub Form_Resize()
        
    On Error Resume Next
    
    mbnBackwards.Left = Me.Width - mbnBackwards.Width - 300
    mbnFrontad.Left = mbnBackwards.Left - mbnFrontad.Width - 80
    mbnSwapQueryMode.Left = mbnFrontad.Left - mbnSwapQueryMode.Width - 80
    cbbInput.Width = mbnSwapQueryMode.Left - cbbInput.Left - 100
    
    mlbListBox(0).Height = Me.ScaleHeight - mtbShowDeclare.Top - 400
    mlbListBox(1).Height = mlbListBox(0).Height
    mlbListBox(2).Height = mlbListBox(0).Height
    mlbListBox(3).Height = mlbListBox(0).Height
    mlbListBox(4).Height = mlbListBox(0).Height - Frame1.Height
    Frame1.Top = mlbListBox(4).Height + mlbListBox(4).Top
    Frame1.Left = mlbListBox(4).Left
    
    '面板编辑器代码查看器切换定位
    mtbShowDeclare.Width = Me.ScaleWidth - mtbShowDeclare.Left - 150
    mtbShowDeclare.Height = mlbListBox(0).Height
    
    mtbRegisterDeclare.Top = mlbListBox(0).Top
    mtbRegisterDeclare.Width = mtbShowDeclare.Width
    
    mtbRegisterDeclare.Move mtbShowDeclare.Left, mtbShowDeclare.Top, mtbShowDeclare.Width, mtbShowDeclare.Height
    mtbDeclareEdit.Move mtbShowDeclare.Left, mtbShowDeclare.Top, mtbShowDeclare.Width, mtbShowDeclare.Height
        
    faeToolbar1.Width = mtbShowDeclare.Width
    mbnBrowse_Register_Edit(2).Left = faeToolbar1.Width - mbnBrowse_Register_Edit(2).Width - 30
    mbnBrowse_Register_Edit(1).Left = mbnBrowse_Register_Edit(2).Left - mbnBrowse_Register_Edit(1).Width
    mbnBrowse_Register_Edit(0).Left = mbnBrowse_Register_Edit(1).Left - mbnBrowse_Register_Edit(0).Width
    
    lblInfoShowBar.Top = Me.ScaleHeight - lblInfoShowBar.Height - 100
    imgButtonPosTop.Top = lblInfoShowBar.Top
    imgButtonPosDefault.Top = lblInfoShowBar.Top
    imgButtonPosTop.Left = mlbListBox(0).Left
    imgButtonPosDefault.Left = mlbListBox(0).Left
    
    mbnAbout.Left = Me.ScaleWidth - mbnAbout.Width - 150
    mbnOption.Left = mbnAbout.Left - mbnOption.Width - 20
    mbnRadar.Left = mbnOption.Left - mbnRadar.Width - 20
    mbnColorPicker.Left = mbnRadar.Left - mbnColorPicker.Width - 20

    mbnAbout.Top = lblInfoShowBar.Top - 80
    mbnOption.Top = mbnAbout.Top
    mbnRadar.Top = mbnAbout.Top
    mbnColorPicker.Top = mbnAbout.Top
    
    SizeColWidth
    
    '垂直分隔条对齐
    With faeSplitterBar
        .Left = mlbListBox(0).Left + mlbListBox(0).Width
        .Width = mtbShowDeclare.Left - .Left
        .Top = mlbListBox(0).Top
        .Height = mlbListBox(0).Top + mlbListBox(0).Height - mlbListBox(0).Top
    End With

    If Me.Width < 8200 Then
        Me.Width = 8200
    End If
    
    If Me.Height < Picture2.Top + Picture2.Height + 900 Then
       Me.Height = Picture2.Top + Picture2.Height + 900
    End If

End Sub

Private Sub SizeColWidth()

    Dim intColWidth As Integer
    
    With cbbInput
        intColWidth = (.Width - 50) / 10
        .ColWidth(0) = intColWidth * 5
        .ColWidth(1) = intColWidth * 1
        .ColWidth(2) = intColWidth * 4
    End With
                
End Sub

Private Sub Form_Unload(Cancel As Integer)

    '格式化字符串
    Set MyFormatCharacter = Nothing
    
    '处理字符
    Set MyDisposeCharacter = Nothing
    
    '关闭数据库连接
    SearchAPI.CloseDb

    '释放对象
    Set SearchAPI = Nothing

    '释放界面代理
    Set MyInterfaceDeputize = Nothing
    
    '设置被改变过，保存设置
    If strOptionValueChange <> strOptionValue Or ReadOption(39) = 1 Or ReadOption(40) = 1 Then

        Dim lngFno As Long
        lngFno = FreeFile
        Open strApplicationPath & App.Title & ".INI" For Output As #lngFno
        Print #lngFno, "[Option]"
        Print #lngFno, "Option = " & strOptionValue
        Print #lngFno, "Top = " & CStr(Me.Top)
        Print #lngFno, "Left = " & CStr(Me.Left)
        Print #lngFno, "Width = " & CStr(Me.Width)
        Print #lngFno, "Height = " & CStr(Me.Height)
        Print #lngFno, "[ParameterReplace]"
        
        '参数没化还原
        Dim I As Long
        For I = 0 To lstEnglish.ListCount - 1
            Print #lngFno, lstEnglish.List(I) & " = " & lstChinese.List(I)
        Next I
        
        Close #lngFno
             
    End If
    
End Sub

Private Sub imgButtonPosDefault_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    imgButtonPosTop.Visible = True
    imgButtonPosDefault.Visible = False
    MyInterfaceDeputize.WindowsSetUp Me.hwnd, True
    WriteOption 41, 1
End Sub
Private Sub imgButtonPosDefault_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblInfoShowBar.Caption = WINDOW_SET_TOP
End Sub
Private Sub imgButtonPosTop_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblInfoShowBar.Caption = WINDOW_SET_TOP
End Sub
Private Sub imgButtonPosTop_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    imgButtonPosTop.Visible = False
    imgButtonPosDefault.Visible = True
    MyInterfaceDeputize.WindowsSetUp Me.hwnd, False
    WriteOption 41, 0
End Sub
Private Sub lblInfoShowBar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblInfoShowBar.Caption = OS_EDITION_TEXT & MyInterfaceDeputize.GetVersion
End Sub

Private Sub faeSplitterBar_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    blnSplitterBarDown = True
    logSplitterBarMovePos = X
    faeSplitterBar.BackColor = &H80000011
End Sub

Private Sub faeSplitterBar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    
    If blnSplitterBarDown Then
        
        On Error Resume Next
        
        If faeSplitterBar.Left < 1600 Then
            blnSplitterBarDown = False
            logSplitterBarMovePos = X
            faeSplitterBar.Left = 1601
        ElseIf faeSplitterBar.Left > Me.Width / 2 Then
            faeSplitterBar.Left = (Me.Width / 2) - 2
            blnSplitterBarDown = False
            logSplitterBarMovePos = X
        End If
        
        faeSplitterBar.Left = faeSplitterBar.Left + (X - logSplitterBarMovePos)
        
    End If
End Sub

Private Sub faeSplitterBar_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim I As Long
    
    '隐藏起来，改变完毕后再显示，避免闪射
    Dim mtbShowMultiTextBox As Control
    
    Set mtbShowMultiTextBox = IIf(mtbShowDeclare.Visible, mtbShowDeclare, IIf(mtbRegisterDeclare.Visible, mtbRegisterDeclare, mtbDeclareEdit))
    mtbShowMultiTextBox.Visible = False
    For I = mbnBrowse_Register_Edit.LBound To mbnBrowse_Register_Edit.UBound
        mbnBrowse_Register_Edit(I).Visible = False
    Next I
        
    mtbShowDeclare.Left = faeSplitterBar.Left + faeSplitterBar.Width
    mtbRegisterDeclare.Left = mtbShowDeclare.Left
    mtbDeclareEdit.Left = mtbShowDeclare.Left
    
    mtbShowDeclare.Width = Me.ScaleWidth - mtbShowDeclare.Left - 150
    mtbRegisterDeclare.Width = mtbShowDeclare.Width
    mtbDeclareEdit.Width = mtbShowDeclare.Width
    
    mbnInfoShow.Width = faeSplitterBar.Left - mlbListBox(0).Left
    faeToolbar1.Left = mtbShowDeclare.Left
    faeToolbar1.Width = mtbShowDeclare.Width
    
    mbnBrowse_Register_Edit(2).Left = faeToolbar1.Width - mbnBrowse_Register_Edit(2).Width - 30
    mbnBrowse_Register_Edit(1).Left = mbnBrowse_Register_Edit(2).Left - mbnBrowse_Register_Edit(1).Width
    mbnBrowse_Register_Edit(0).Left = mbnBrowse_Register_Edit(1).Left - mbnBrowse_Register_Edit(0).Width

    mtbShowMultiTextBox.Visible = True
    For I = mbnBrowse_Register_Edit.LBound To mbnBrowse_Register_Edit.UBound
        mbnBrowse_Register_Edit(I).Visible = True
    Next I
    
    For I = 0 To mlbListBox.UBound
        mlbListBox(I).Width = mbnInfoShow.Width
    Next I
    
    Frame1.Width = mlbListBox(4).Width
    txtSearchFavoriteText.Width = Frame1.Width - (mbnSearchFavoriteCollUp.Width + mbnSearchFavoriteCollDown.Width)
    mbnSearchFavoriteCollUp.Left = mlbListBox(4).Width - mbnSearchFavoriteCollUp.Width
    mbnSearchFavoriteCollDown.Left = txtSearchFavoriteText.Width
    
    faeSplitterBar.BackColor = &H8000000F
    blnSplitterBarDown = False
End Sub

'显示不存在的声明名
Private Sub ShowNotExitsDeclareName()

    Dim strMessageText As String
    
    '如果有未找到的项目则提示
    If Len(SearchAPI.NotExitsFunction) <> 0 Then
        strMessageText = strMessageText & "未找到下列函数的相关声明:" & vbCrLf & SearchAPI.NotExitsFunction
        SearchAPI.NotExitsFunction = ""
    End If
    
    If Len(SearchAPI.NotExitsType) <> 0 Then
        strMessageText = strMessageText & "未找到下列类型的相关声明:" & vbCrLf & SearchAPI.NotExitsType
        SearchAPI.NotExitsType = ""
    End If
    
    If Len(SearchAPI.NotExitsConst) <> 0 Then
        strMessageText = strMessageText & "未找到下列常量的相关声明:" & vbCrLf & SearchAPI.NotExitsConst
        SearchAPI.NotExitsConst = ""
    End If
    
    If Len(strMessageText) <> 0 Then
        MsgBox strMessageText, vbInformation + vbOKOnly, "提示"
    End If
    
End Sub
'转换声明
Private Function ConvertDeclare(DeclareType As DeclareArea, DeclareFullName() As String, DeclareName() As String) As Integer
    
    '根据设置处理字符串
    Dim strText As String
    strText = mtbShowDeclare.GetText(1)
    
    '保存发送错误时要得到的声明
    strCurrentlyDeclareText = strText
    
    '根据不同的类型进行不同的处理  <函数/类型/常量>
    Select Case bteViewFunctionTypeConst
        
        Case 0
            
            '得到函数名
            Dim strFunctionName As String
            strFunctionName = MyDisposeCharacter.GetFunctionName(strText)
            
            '有说明
            strText = MyFormatCharacter.DisposeCharacter(DeclareType, strText, Trim$(mtbShowDeclare.GetText(2)))
            
            '加上函数名
            strText = strText _
                    & (vbCrLf _
                    & "|" _
                    & strFunctionName _
                    & "|")
        
        Case 1
        
            '得到类型名
            Dim strTypeName As String
            strTypeName = MyDisposeCharacter.GetTypeName(strText)
        
            '没有说明
            strText = MyFormatCharacter.DisposeCharacter(DeclareType, strText, "")
                    
            '加上类型名
            strText = strText _
                    & (vbCrLf _
                    & "|" _
                    & strTypeName _
                    & "|")
                    
        Case 2
        
            '得到常数名
            Dim strConstName As String
            strConstName = MyDisposeCharacter.GetConstName(strText)
            
            '没有说明
            strText = MyFormatCharacter.DisposeCharacter(DeclareType, strText, "")
            
            '加上常数名
            strText = strText _
                & (vbCrLf _
                & "|" _
                & strConstName _
                & "|")
                
    End Select
    
    '-----------------------------------------------------
    '是否自动导入库
    If blnAutoAddImportsUsing Then
        
        '库导入
        Select Case MyFormatCharacter.CurrentlyDisposeItemConvert
   
        Case isVbNetClassical, isVbNetDllImport
                strText = VBNET_IMPORTS_TEXT _
                        & "|Imports|" _
                        & strText
                        
        Case isCsharp1x, isCsharp20
                strText = CSHARP_IMPORTS_TEXT _
                        & "|using|" _
                        & strText
        End Select
        
    End If
    
    '是否自动导入Option Exipiton
    If ReadOption(46) = 1 Then
        
        If MyFormatCharacter.CurrentlyDisposeItemConvert = isvb Then
        
            strText = VB6_OPTION_EXPLICIT_TEXT _
                        & "|OptionExplicit|" _
                        & strText
        End If
    
    End If
    '-----------------------------------------------------

    '声明列表 把函数/类型/常量分开放到数组中
    Dim strDeclareList() As String
    strDeclareList = Split(strText, "|")

    '得到保存声明体/声明名的数组大小
    Dim intDeclareCount As Integer
    intDeclareCount = (UBound(strDeclareList)) / 2 - 1

    '重新定义保存声明体/声明名的数组大小
    ReDim strDeclareFullName(intDeclareCount) As String
    ReDim strDeclareName(intDeclareCount) As String
    
    '分开声明全名与声名体
    Dim I As Long
    For I = 0 To intDeclareCount
        strDeclareFullName(I) = strDeclareList(I * 2)
        strDeclareName(I) = strDeclareList(I * 2 + 1)
    Next I
    
    DeclareFullName = strDeclareFullName
    DeclareName = strDeclareName
    ConvertDeclare = intDeclareCount
    
End Function
'添加声明
Private Sub AddDeclare(DeclareType As DeclareArea)
    
    '显示的是关于则退出
    If LoadResString(5) = mtbShowDeclare.GetCaption(1) Then Exit Sub

    '防止添加为空
    If Len(mtbShowDeclare.GetText(1)) = 0 Then Exit Sub
    
    Dim strDeclareFullName() As String
    Dim strDeclareName() As String
    Dim intDeclareCount As Integer
    
    intDeclareCount = ConvertDeclare(DeclareType, strDeclareFullName, strDeclareName)

    '保持函数与函数相关类型独立性
    If blnFunctionTypeConstAutocephaly Then
        '放在一起添加
        mtbRegisterDeclare.AddPanel strDeclareName(intDeclareCount), Join(strDeclareFullName, vbCrLf & vbCrLf)
    Else
        '是否有重复的
        Dim blnRepeat As Boolean
        '分开添加
        Dim J As Long
        Dim I As Long
        
        For I = 0 To intDeclareCount

            For J = 1 To mtbRegisterDeclare.TextCount

                '是重复的
                If mtbRegisterDeclare.GetCaption(CInt(J)) = strDeclareName(I) Then
                    blnRepeat = True
                    Exit For
                Else
                    blnRepeat = False
                End If

            Next J

            '无重复的
            If blnRepeat = False Then
                mtbRegisterDeclare.AddPanel strDeclareName(I), strDeclareFullName(I)
            End If

        Next I

    End If
    
    '显示不存在的声明名
    ShowNotExitsDeclareName

End Sub

Private Sub mbnCopyPrivate_Click()
    '复制私有声明
    CopyDeclare isPrivate
End Sub
Private Sub mbnCopyPublic_Click()
    '复制公有声明
    CopyDeclare isPublic
End Sub
'复制声明
Private Sub CopyDeclare(DeclareType As DeclareArea)
    
    '显示的是关于则退出
    If LoadResString(5) = mtbShowDeclare.GetCaption(1) Then Exit Sub

    '防止添加为空
    If Len(mtbShowDeclare.GetText(1)) = 0 Then Exit Sub
    
    Dim strDeclareFullName() As String
    Dim strDeclareName() As String
    Dim intDeclareCount As Integer
    
    intDeclareCount = ConvertDeclare(DeclareType, strDeclareFullName, strDeclareName)
    
    Clipboard.Clear
    Clipboard.SetText Join(strDeclareFullName, vbCrLf & vbCrLf), vbCFText

    '显示不存在的声明名
    ShowNotExitsDeclareName
    
End Sub

Private Sub mbnAddFavorite_Click()
    
    Load frmInput
    MyInterfaceDeputize.WindowsSetUp frmInput.hwnd, True
    
    frmInput.Caption = "添加到收藏夹"
    
    Set frmInput.Icon = mbnAddFavorite.Icon
    
    Set frmInput.mlbFavorite.ImageList = MyImageList1
    
    '保存收藏夹项目名
    Dim rsTempSave As Recordset
        
    '如果没找到收藏夹项目名则退出
    If SearchAPI.GetFavoriteName(rsTempSave) = False Then Exit Sub
    
    '移到记录集中的首条记录
    rsTempSave.MoveFirst
    
    '一条一条的读取记录集中的记录
    Do While Not rsTempSave.EOF

        '添加到收藏夹列表框
        frmInput.mlbFavorite.AddItem _
            Trim$(rsTempSave.Fields(0)) _
            & "【" _
            & rsTempSave.Fields(1) _
            & "】" _
            , , 3

        '下移一条记录
        rsTempSave.MoveNext

    Loop
    
    frmInput.mlbFavorite.Refresh
    
    '得到当前查看的函数名
    Dim strFunctionName As String
    strFunctionName = MyDisposeCharacter.GetFunctionName(mtbShowDeclare.GetText(1))
    
    frmInput.Label2.Caption = "添加" _
        & strFunctionName _
        & "到:"
        
    bcInputButton = ClickCancel
    intMyListBoxListIndex = -1
    
    frmInput.Show 1
    
    If bcInputButton = ClickOK Then
        
        If SearchAPI.AddFavorite(CStr(intMyListBoxListIndex), strFunctionName) Then
            lblInfoShowBar.Caption = "成功添加到收藏夹!"
        Else
            MsgBox "已有重复项!"
        End If
        
    End If
    
End Sub
Private Sub mbnAddPrivate_Click()
    '添加私有声明
    AddDeclare isPrivate
End Sub
Private Sub mbnAddPublic_Click()
    '添加公有声明
   AddDeclare isPublic
End Sub

Private Sub mbnBatchAdd_Click()
    Load frmImport
    Set frmImport.Icon = mbnBatchAdd.Icon
    Set frmImport.mlbListBoxImport.ImageList = MyImageList1
    MyInterfaceDeputize.WindowsSetUp frmImport.hwnd, True

    frmImport.Show 1
    
End Sub

Private Sub mbnBrowse_Register_Edit_Click(Index As Integer)
    
    Dim I As Long
    For I = mbnBrowse_Register_Edit.LBound To mbnBrowse_Register_Edit.UBound
        mbnBrowse_Register_Edit(I).Top = 0
       ' mbnBrowse_Register_Edit(I).BackColor = &HD8E9EC
    Next I
       
    mbnBrowse_Register_Edit(Index).Top = 50
    'mbnBrowse_Register_Edit(Index).BackColor = RGB(255, 255, 255)
    
    Select Case Index
    
        Case 0
    
            faeBrowseToolbar.Visible = True
            faeRegisterToolbar.Visible = False
            faeEditToolbar.Visible = False
            
            mtbShowDeclare.Visible = True
            mtbRegisterDeclare.Visible = False
            mtbDeclareEdit.Visible = False
        Case 1
           
            faeBrowseToolbar.Visible = False
            faeRegisterToolbar.Visible = True
            faeEditToolbar.Visible = False
            
            mtbShowDeclare.Visible = False
            mtbRegisterDeclare.Visible = True
            mtbDeclareEdit.Visible = False
            
        Case 2
            faeBrowseToolbar.Visible = False
            faeRegisterToolbar.Visible = False
            faeEditToolbar.Visible = True
            
            mtbShowDeclare.Visible = False
            mtbRegisterDeclare.Visible = False
            mtbDeclareEdit.Visible = True
        
    End Select
End Sub

Private Sub mbnColorPicker_Click()
    MySysTray1_MouseUp 1, 1
    Load frmColorPicker
    MyInterfaceDeputize.WindowsSetUp frmColorPicker.hwnd, True
    frmColorPicker.Move Screen.Width - frmColorPicker.Width, Screen.Height _
        - frmColorPicker.Height - (Me.Height - Me.ScaleHeight)
    Set frmColorPicker.Icon = mbnColorPicker.Icon
    frmColorPicker.Show
End Sub

Private Sub mbnClear_Click()
    mtbRegisterDeclare.Clear
End Sub

Private Sub mbnCopy_Click()

    If mtbRegisterDeclare.TextCount > 0 Then
        
        Dim I As Long
        Dim strText As String
        For I = 1 To mtbRegisterDeclare.TextCount
            strText = strText & mtbRegisterDeclare.GetText(CInt(I)) & vbCrLf & vbCrLf
        Next I
        
        '函数类型常数添加为类
        If blnFunctionTypeConstToClass Then
            
            bcInputButton = ClickCancel
            strClassName = ""
            
            Load frmInput
            frmInput.Caption = "输入类名"
            MyInterfaceDeputize.WindowsSetUp frmInput.hwnd, True
            frmInput.faeInputClassName.Visible = True
            frmInput.faeInputClassName.Top = 0
            frmInput.faeInputClassName.Left = 0
            frmInput.Width = frmInput.faeInputClassName.Width
            frmInput.Height = frmInput.faeInputClassName.Height
            frmInput.Show 1
                        
            '输入框窗口中单击的是那个按钮
            Select Case bcInputButton
                Case ClickVbNet
                    
                    strText = vbTab & Replace(strText, vbCrLf, vbCrLf & vbTab)
                    
                    strText = "Public Class " _
                            & strClassName _
                            & vbCrLf _
                            & vbCrLf _
                            & strText _
                            & vbCrLf _
                            & "End Class"
                            
                Case ClickCSharp
                
                    strText = vbTab & Replace(strText, vbCrLf, vbCrLf & vbTab)
                            
                    Dim strClassForward As String
                    Dim strClassBack As String
                    
                    strClassForward = "public class " & strClassName

                    '根据设置添加花括号样式
                    Select Case MyFormatCharacter.psParenthesesStyle
                        Case psParenthesesStyle1
                            strClassForward = strClassForward & vbCrLf & "{" & vbCrLf
                            strClassBack = strClassBack & vbCrLf & "}"
                        Case psParenthesesStyle2
                            strClassForward = strClassForward & "{" & vbCrLf & vbCrLf
                            strClassBack = strClassBack & vbCrLf & "}"
                        Case psParenthesesStyle3
                            strText = vbTab & Replace(strText, vbCrLf, vbCrLf & vbTab)
                            strClassForward = strClassForward & vbCrLf & vbTab & "{" & vbCrLf
                            strClassBack = strClassBack & vbCrLf & vbTab & "}"
                    End Select
                    
                    strText = strClassForward _
                        & strText _
                        & strClassBack
                        
            End Select
            
        End If
        
        Clipboard.Clear
        Clipboard.SetText strText, vbCFText
        
    End If
    
End Sub
Private Sub mbnCut_Click()
    mbnCopy_Click
    mbnClear_Click
End Sub

Private Sub mbnDeclareLanguage_Click()
    PopupMenu mnuPopupMenu1, , faeToolbar1.Left, faeToolbar1.Top + mbnDeclareLanguage.Height
End Sub

Private Sub mbnDelete_Click()
    
    '显示的是关于则不能删除
    If mtbDeclareEdit.TextCount = 0 Then Exit Sub
    
    '有选中项
    If Len(strFunctionTypeConstName) = 0 Then Exit Sub
    
    '询问是否删除
    If MsgBox("确认要删除 " & strFunctionTypeConstName & "吗?", vbYesNo + vbQuestion, QUAERE) = vbNo Then Exit Sub
    
    Select Case bteViewFunctionTypeConst
        Case 0 '删除的是函数
            If SearchAPI.DeleteDeclares(strFunctionTypeConstName) Then
                lblInfoShowBar.Caption = DELETE_SUCCEED
            End If
        Case 1 '删除的是类型
            If SearchAPI.DeleteTypes(strFunctionTypeConstName) Then
                lblInfoShowBar.Caption = DELETE_SUCCEED
            End If
        Case 2 '删除的是常数
            If SearchAPI.DeleteConstants(strFunctionTypeConstName) Then
                lblInfoShowBar.Caption = DELETE_SUCCEED
            End If
    End Select
    
    '删除当前选中项
    mlbListBox(intTabSelitem).Remove mlbListBox(intTabSelitem).ListIndex
            
    '当前选中项为空,即没有选中项
    strFunctionTypeConstName = ""
    
End Sub
Private Sub mbnDeleteFavoriteColl_Click()
    
    '有收藏夹中无项目
    If mlbListBox(4).ListCount = 0 Then Exit Sub
    
    '有收藏夹中无选中项目
    If mlbListBox(4).ListIndex = -1 Then Exit Sub
    
    '临时保存项目集名
    Dim strTempSaveCollName As String
    strTempSaveCollName = mlbListBox(4).List(mlbListBox(4).ListIndex)
    
    '当前选中项是收藏夹项目
    If Left$(strTempSaveCollName, 2) = "- " Then Exit Sub
        
    '询问是否要删除
    If MsgBox("确认要删除当前收藏集?", vbYesNo + vbQuestion, QUAERE) = vbNo Then Exit Sub
    
    '删除数据库中的
    '得到ID
    Dim strID As String
    strID = ReadItemNameID(strTempSaveCollName)
    
    '得到项目集名
    Dim strCollName As String
    strCollName = Mid$(strTempSaveCollName, 1, InStr(1, strTempSaveCollName, "【") - 1)

    If SearchAPI.DeleteFavoriteItemColl(strID, strCollName) Then
        lblInfoShowBar.Caption = "删除成功!"
    Else
        MsgBox "删除出错!"
        Exit Sub
    End If
    
    '如果是展开的则缩拢再删除
    If blnFavoriteItemSpread(CInt(strID)) Then
        mlbListBox(4).ListIndex = mlbListBox(4).ListIndex
    End If
    
    '删除收藏夹列表框中的项目
    mlbListBox(4).Remove mlbListBox(4).ListIndex
    
    '刷新以便看到效果
    mlbListBox(4).Refresh
    
End Sub
Private Sub mbnAddFavoriteColl_Click()
    
    '保存新名字
    Dim strName As String
    
    '输入新名字
    Load frmInput
    bcInputButton = ClickCancel
    Set frmInput.Icon = mbnNew.Icon
    frmInput.faeRename.Visible = True
    frmInput.txtReName.Text = "新收藏集"
    frmInput.Caption = "新建"
    frmInput.Label3.Caption = "请输入新收藏集名(不包含【】):"
    frmInput.Width = frmInput.faeRename.Width
    frmInput.Height = frmInput.faeRename.Height
    frmInput.faeRename.Top = 0
    frmInput.faeRename.Left = 0
    frmInput.Show 1
    
    '三个条件必需都成立
    '1.单击的是"确定按钮"
    '2.输入的名字不为空
    If bcInputButton = ClickOK And _
        Len(strReNameSaveNewName) <> 0 Then
        strName = strReNameSaveNewName
    Else
        Exit Sub
    End If
    
   ' MsgBox strName
    Dim lngID As Long
    
    '项目总数
    lngID = mlbListBox(4).ListCount
    
    If SearchAPI.AddFavoriteColl(lngID, strName) Then
        lblInfoShowBar.Caption = "添加成功!"
    Else
        MsgBox "添加出错!"
        Exit Sub
    End If
    
    '重新定义保存收藏夹项目名是否伸展的数组, 数组个数为收藏夹项目名个数
    If lngID > UBound(blnFavoriteItemSpread) Then
        ReDim Preserve blnFavoriteItemSpread(UBound(blnFavoriteItemSpread) + 1) As Boolean
    End If
    
    Debug.Print UBound(blnFavoriteItemSpread)
    
    mlbListBox(4).AddItem strName & "【" & lngID & "】", -1, 3
    mlbListBox(4).Refresh
End Sub

Private Sub mbnRenameFavoriteColl_Click()
    
    '有收藏夹中无项目
    If mlbListBox(4).ListCount = 0 Then Exit Sub
    
    '有收藏夹中无选中项目
    If mlbListBox(4).ListIndex = -1 Then Exit Sub
    
    '临时保存项目集名
    Dim strTempSaveCollName As String
    strTempSaveCollName = mlbListBox(4).List(mlbListBox(4).ListIndex)
    
    '当前选中项是收藏夹项目
    If Left$(strTempSaveCollName, 2) = "- " Then Exit Sub

    '更新数据库中的
    '得到ID
    Dim strID As String
    strID = ReadItemNameID(strTempSaveCollName)
    
    '得到项目集名
    Dim strCollName As String
    strCollName = Mid$(strTempSaveCollName, 1, InStr(1, strTempSaveCollName, "【") - 1)
    
    '保存新名字
    Dim strNewName As String
    
    '输入新名字
    Load frmInput
    bcInputButton = ClickCancel
    frmInput.faeRename.Visible = True
    frmInput.txtReName.Text = strCollName
    frmInput.Caption = "重命名"
    frmInput.Label3.Caption = "请输入新名字:"
    frmInput.Width = frmInput.faeRename.Width
    frmInput.Height = frmInput.faeRename.Height
    frmInput.faeRename.Top = 0
    frmInput.faeRename.Left = 0
    frmInput.Show 1
    
    '三个条件必需都成立
    '1.单击的是"确定按钮"
    '2.输入的新名字不为空
    '3.新名字与旧名字不能相同
    If bcInputButton = ClickOK And _
        Len(strReNameSaveNewName) <> 0 And _
        strReNameSaveNewName <> strCollName Then
        strNewName = strReNameSaveNewName
    Else
        Exit Sub
    End If

    If SearchAPI.ChangeFavoriteItemCollName(strID, strCollName, strNewName) Then
        lblInfoShowBar.Caption = "更改成功!"
    Else
        MsgBox "更改出错!"
        Exit Sub
    End If

    Dim intSaveListIndex As Integer
    intSaveListIndex = mlbListBox(4).ListIndex
    
    Dim lngIcoIndex As Long
    lngIcoIndex = IIf(blnFavoriteItemSpread(intSaveListIndex), 4, 3)

    mlbListBox(4).AddItem strNewName & "【" & strID & "】", _
        mlbListBox(4).ListIndex, lngIcoIndex
        
    mlbListBox(4).Remove intSaveListIndex + 1
    '更改收藏夹列表框中的

    mlbListBox(4).Refresh
    
End Sub
'删除收藏夹项目集名
Private Sub mbnDeleteFavoriteItem_Click()
    
    '有收藏夹中无项目
    If mlbListBox(4).ListCount = 0 Then Exit Sub
    
    '有收藏夹中无选中项目
    If mlbListBox(4).ListIndex = -1 Then Exit Sub

    '当前选中项不是收藏夹项目
    If Left$(mlbListBox(4).List(mlbListBox(4).ListIndex), 2) <> "- " Then Exit Sub
    
    '得到要删除的函数名
    Dim strFunctionName As String
    strFunctionName = Mid$(mlbListBox(4).List(mlbListBox(4).ListIndex), 3)
    
    '得到要删除项所在项目集名
    Dim strID As String
    Dim I As Long
    For I = mlbListBox(4).ListIndex - 1 To 0 Step -1
        
        If Left$(mlbListBox(4).List(I), 2) <> "- " Then
            strID = ReadItemNameID(mlbListBox(4).List(I))
            Exit For
        End If
        
    Next I
    
    If SearchAPI.DeleteFavoriteItem(strID, strFunctionName) Then
        lblInfoShowBar.Caption = "删除成功!"
    Else
        MsgBox "删除出错!"
        Exit Sub
    End If
    
    '起到刷新作用
    mlbListBox(4).ListIndex = I
    mlbListBox(4).ListIndex = I
    
End Sub
'列出所在函数/类型/常量
Private Sub mbnInfoShow_Click()
    
    Select Case intTabSelitem
    Case 0, 1, 2
        cbbInput_Change "*"
    Case Else
                
        Dim I As Long
        
        For I = mlbListBox(intTabSelitem).ListCount - 1 To 0 Step -1
            If Left$(mlbListBox(intTabSelitem).List(I), 2) <> "- " Then
                mlbListBox(intTabSelitem).ListIndex = I
            End If
        Next I
        
    End Select
    
End Sub

Private Sub mbnNew_Click()
    
    Dim strCaption() As String
    Dim strText() As String

    '根据当前选中的选项卡新建不同的类型
    Select Case intTabSelitem
        Case 0, 3, 4
            
            ReDim strCaption(7) As String
            ReDim strText(7) As String
            
            '得到多文本框控件标题
            strCaption() = Split(MULTI_TEXTBOX_CAPTION, "|")
            
            '向多文本框面板加项目
            mtbDeclareEdit.PanelCountAdd strCaption, strText
            
            '第一个编辑框得到焦点
            mtbDeclareEdit.SetFocusText 2
            
        Case 1, 2
        
            ReDim strCaption(0) As String
            ReDim strText(0) As String
                 
            If intTabSelitem = 1 Then
                strCaption(0) = TYPE_TEXT
            Else
                strCaption(0) = CONST_TEXT
            End If
        
            '向多文本框面板加项目
            mtbDeclareEdit.PanelCountAdd strCaption, strText
            
            '第一个编辑框得到焦点
            mtbDeclareEdit.SetFocusText 1
    
    End Select
    
    '标明是新建
    strFunctionTypeConstName = ""
    
    '设置声明编辑器默认颜色
    SetDeclareEditDefaultColor

End Sub
Private Sub mbnFloatPrompt_Click()
    
    '隐藏按钮
    mbnFloatPrompt.Visible = False
    
    '切换到类型选项卡
    mbnSwap_Click 1
    
    '搜索
    cbbInput.Text = mbnFloatPrompt.Tag
    cbbInput_Change mbnFloatPrompt.Tag
    mlbListBox(1).ListIndex = 0
        
    Select Case intTabSelitem
        Case 0 '函数
            '在函数中只可能有类型，能确定是搜索类型
        Case 1 '类型
            '在类型中可能是类型，也可能是常数
        Case 2 '常数
            '在常数中只可能有常数
    End Select
    
End Sub
Private Function AddFunction(ApiName As String) As Boolean

    '保存插入sql文本
    Dim strTempText As String
    
    '分类为空则默认为0
    strTempText = Str(mtbDeclareEdit.ListIndex)
    
    '添加函数名
    strTempText = strTempText & ",'" & ApiName & "'"
        
    '添加的是函数吗
    Dim lngPos As Long
    lngPos = InStr(1, mtbDeclareEdit.GetText(2), "Declare Function", vbTextCompare)
    strTempText = strTempText & "," & IIf(lngPos = 0, "False", "True")
    
    '添加声明体
    Dim strDeclaresFull As String
    lngPos = InStr(1, mtbDeclareEdit.GetText(2), " Lib ", vbTextCompare)
    lngPos = lngPos + 5
    
    'Lib后面的文本是声明体
    strDeclaresFull = Mid$(mtbDeclareEdit.GetText(2), lngPos)
    
    '替换声明体中的单引号为音乐符
    strDeclaresFull = Replace(strDeclaresFull, "'", Chr$(14))
    
    '加上单引号
    strDeclaresFull = "'" & strDeclaresFull & "'"
    
    '添加到插入到数据库的sql文本
    strTempText = strTempText & "," & strDeclaresFull
    
    '添加其它
    Dim I As Integer
    For I = 3 To mtbDeclareEdit.TextCount  '替换单引号为音乐符　才能用sql 进行保存
         strTempText = strTempText _
                    & ("," _
                    & "'" _
                    & Replace(mtbDeclareEdit.GetText(I), "'", Chr$(14)) _
                    & "'")
    Next I

    '如果添加成功显示提示信息
    If SearchAPI.AddDeclares(strTempText) Then
       AddFunction = True
    End If
     
End Function
Private Function AddConst(ConstName As String) As Boolean
    
    '保存插入sql文本
    Dim strTempText As String
    
    '添加常量名
    strTempText = Replace(ConstName, "'", Chr$(14))
    
    '给常量名加单引号
    strTempText = "'" & strTempText & "'"
    
    '得到常量值
    Dim strConstValue As String
    strConstValue = mtbDeclareEdit.GetText(1)
    strConstValue = Trim$(Mid$(strConstValue, InStr(1, strConstValue, "=") + 1))
    
    '替换声明体中的单引号为音乐符
    strConstValue = Replace(strConstValue, "'", Chr$(14))
    
    '添加上声明体
    strTempText = strTempText & ",'" & strConstValue & "'"
    
    '转换成大写
    strTempText = UCase$(strTempText)
    
    '如果添加成功显示提示信息
    If SearchAPI.AddConstants(strTempText) Then
        AddConst = True
    End If
    
End Function
Private Function AddTypes(ConstName As String) As Boolean
    
    '保存插入sql文本
    Dim strTempText As String
    
    '添加常量名
    strTempText = Replace(ConstName, "'", Chr$(14))
    
    '类型名为大写
    strTempText = UCase$(strTempText)
    
    '加上单引号
    strTempText = "'" & strTempText & "'"
        
    Dim strText As String
    strText = mtbDeclareEdit.GetText(1)
    
    'tab替换为空
    strText = Replace(strText, vbTab, "")
    
    '得到声明体
    Dim lngPos1 As Long
    Dim lngPos2 As Long
    lngPos1 = InStr(1, strText, vbCrLf)
    lngPos2 = InStrRev(strText, vbCrLf)
    lngPos1 = lngPos1 + 2
    
    strText = Mid$(strText, lngPos1, lngPos2 - lngPos1)
    
    '替换声明体中的单引号为音乐符
    strText = Replace(strText, "'", Chr$(14))
    
    '给声明体添加单引号
    strTempText = strTempText & "," & "'" & strText & "'"
    
    '如果添加成功显示提示信息
    If SearchAPI.AddTypes(strTempText) Then
       AddTypes = True
    End If
     
End Function
Private Sub mbnRadar_Click()
    MySysTray1_MouseUp 1, 1
    Load frmRadar
    frmRadar.Move Screen.Width - frmRadar.Width, Screen.Height _
        - frmRadar.Height - (Me.Height - Me.ScaleHeight)
    Set frmRadar.Icon = mbnRadar.Icon
    frmRadar.Show
End Sub

Private Sub mbnSave_Click()
    
    If mtbDeclareEdit.TextCount = 0 Then Exit Sub
    
    Dim intCheck As Integer
    If bteViewFunctionTypeConst = 0 Then
        intCheck = 2
    Else
        intCheck = 1
    End If
     
    '为空不处理
    If Len(Trim$(mtbDeclareEdit.GetText(intCheck))) = 0 Then
        MsgBox "不能保存空记录 !", vbOKOnly + vbExclamation, PROMPT
        mtbDeclareEdit.SetFocusText 1
        Exit Sub
    End If
    
    '保存修改  '或保存添加

    '是新建
    If Len(strFunctionTypeConstName) = 0 Then

        '查询是否已有这条记录
        Dim rsTempSaveItem As Recordset

        '添加到数据库的数据库访问代码
        Select Case bteViewFunctionTypeConst
            Case 0 '函数
            
                '得到函数名
                Dim strApiName As String
                strApiName = MyDisposeCharacter.GetFunctionName(mtbDeclareEdit.GetText(intCheck))

                '没有找到Api函数名
                If Len(strApiName) = 0 Then
                    MsgBox "不规范的API声明 !", vbOKOnly + vbExclamation, PROMPT
                    mtbDeclareEdit.SetFocusText 1
                    Exit Sub
                End If
                
                '有这条记录
                If SearchAPI.SearchFunction(strApiName, rsTempSaveItem) Then

                    '已有，提示是否覆盖
                    If vbYes = MsgBox("API函数" & strApiName & "声明已存在 ,是否要覆盖?", _
                          vbYesNo + vbExclamation, PROMPT) Then
                        '覆盖

                        '删除成功
                        If SearchAPI.DeleteDeclares(strApiName) Then

                            '添加函数
                            If AddFunction(strApiName) Then
                                lblInfoShowBar.Caption = APPEND_SUCCEED
                            End If

                        End If

                    Else
                        '不覆盖
                        mtbDeclareEdit.SetFocusText 1
                        Exit Sub
                    End If
                Else
                    '添加函数
                    If AddFunction(strApiName) Then
                        lblInfoShowBar.Caption = APPEND_SUCCEED
                    End If
                End If

                '当前最后选定项为新建项
                strFunctionTypeConstName = strApiName

            Case 1 '类型

                Dim strTypesName As String
                strTypesName = MyDisposeCharacter.GetTypeName(mtbDeclareEdit.GetText(intCheck))

                '没有找到常数名
                If Len(strTypesName) = 0 Then
                    MsgBox "不规范的类型声明 !", vbOKOnly + vbExclamation, PROMPT
                    mtbDeclareEdit.SetFocusText 1
                    Exit Sub
                End If

                '有这条记录
                If SearchAPI.SearchType(strTypesName, rsTempSaveItem) = True Then

                    '已有，提示是不覆盖
                    If MsgBox("类型 " & strTypesName & " 已存在 ,是否覆盖?", _
                          vbYesNo + vbExclamation, PROMPT) = vbYes Then
                        '覆盖

                        '删除成功
                        If SearchAPI.DeleteTypes(strTypesName) Then

                            '添加常量
                            If AddTypes(strTypesName) Then
                                lblInfoShowBar.Caption = APPEND_SUCCEED
                            End If

                        End If
                    Else
                        '不覆盖
                        mtbDeclareEdit.SetFocusText 1
                        Exit Sub
                    End If
                Else
                    '添加常量
                    If AddTypes(strTypesName) Then
                        lblInfoShowBar.Caption = APPEND_SUCCEED
                    End If
                End If

                '当前最后选定项为新建项
                strFunctionTypeConstName = strTypesName

            Case 2 '常数

                Dim strConstName As String
                strConstName = MyDisposeCharacter.GetConstName(mtbDeclareEdit.GetText(intCheck))

                '没有找到常数名
                If Len(strConstName) = 0 Then
                    MsgBox "不规范的常数声明 !", vbOKOnly + vbExclamation, PROMPT
                    mtbDeclareEdit.SetFocusText 1
                    Exit Sub
                End If

                '有这条记录
                If SearchAPI.SearchConst(strConstName, rsTempSaveItem) = True Then

                    '已有，提示是不覆盖
                    If MsgBox("常数 " & strConstName & " 已存在 ,是否覆盖?", _
                          vbYesNo + vbExclamation, PROMPT) = vbYes Then
                        '覆盖

                        '删除成功
                        If SearchAPI.DeleteConstants(strConstName) Then

                            '添加常量
                            If AddConst(strConstName) Then
                                lblInfoShowBar.Caption = APPEND_SUCCEED
                            End If

                        End If
                    Else
                        '不覆盖
                        mtbDeclareEdit.SetFocusText 1
                        Exit Sub
                    End If
                Else
                    '添加常量
                    If AddConst(strConstName) Then
                        lblInfoShowBar.Caption = APPEND_SUCCEED
                    End If
                End If

                '当前最后选定项为新建项
                strFunctionTypeConstName = strConstName

        End Select

    Else
    '是修改
        '修改数据库的数据库修改代码
        Select Case bteViewFunctionTypeConst
            Case 0 '函数

                '删除成功
                If SearchAPI.DeleteDeclares(strFunctionTypeConstName) Then
                    '添加函数
                    If AddFunction(MyDisposeCharacter.GetFunctionName(mtbDeclareEdit.GetText(intCheck))) Then
                        lblInfoShowBar.Caption = CHANGE_SUCCEED
                    End If
                End If

            Case 1 '类型

                '删除成功
                If SearchAPI.DeleteTypes(MyDisposeCharacter.GetTypeName(mtbDeclareEdit.GetText(intCheck))) Then
                    '添加常量
                    If AddTypes(MyDisposeCharacter.GetTypeName(mtbDeclareEdit.GetText(intCheck))) Then
                        lblInfoShowBar.Caption = CHANGE_SUCCEED
                    End If
                End If

            Case 2 '常数

                '删除成功
                If SearchAPI.DeleteConstants(MyDisposeCharacter.GetConstName(mtbDeclareEdit.GetText(intCheck))) Then
                    '添加常量
                    If AddConst(MyDisposeCharacter.GetConstName(mtbDeclareEdit.GetText(intCheck))) Then
                        lblInfoShowBar.Caption = CHANGE_SUCCEED
                    End If
                End If

            End Select

    End If
    
    '设置声明编辑器默认颜色
    SetDeclareEditDefaultColor
     
End Sub
Private Sub SetDeclareEditDefaultColor()
        
    '保存成功，编辑框背景颜色设计为白色
    Dim I As Long
    
    For I = 1 To mtbDeclareEdit.TextCount
        mtbDeclareEdit.SetBackColor CInt(I), &HFFFFFF
    Next I

End Sub
'向下搜索
Private Sub mbnSearchFavoriteCollDown_Click()
    
    '搜索内容为空退出
    If Len(txtSearchFavoriteText.Text) = 0 Then Exit Sub
    
    '被搜索项目条数为0退出
    If mlbListBox(4).ListCount = 0 Then Exit Sub

    Dim I As Long
    Dim strTempText As String
    Dim strSearchItem As String
    
    '当前选中项到总项数搜索
    For I = mlbListBox(4).ListIndex To mlbListBox(4).ListCount - 1
        strTempText = mlbListBox(4).List(I)
        If Left$(strTempText, 2) <> "- " Then
        
            strSearchItem = Mid$(strTempText, 1, InStr(1, strTempText, "【") - 1)
            
            If strSearchItem Like txtSearchFavoriteText.Text Then
                mlbListBox(4).ListIndex = I
                Exit For
            End If
            
        End If
    Next I

End Sub
'向上搜索
Private Sub mbnSearchFavoriteCollUp_Click()
    
    '搜索内容为空退出
    If Len(txtSearchFavoriteText.Text) = 0 Then Exit Sub
    
    '被搜索项目条数为0退出
    If mlbListBox(4).ListCount = 0 Then Exit Sub

    Dim I As Long
    Dim strTempText As String
    Dim strSearchItem As String
    
    '当前选中项到第0项搜索
    For I = mlbListBox(4).ListIndex To 0 Step -1
        strTempText = mlbListBox(4).List(I)
        If Left$(strTempText, 2) <> "- " Then
            
            strSearchItem = Mid$(strTempText, 1, InStr(1, strTempText, "【") - 1)
            
            If strSearchItem Like txtSearchFavoriteText.Text Then
                mlbListBox(4).ListIndex = I
                Exit For
            End If
            
        End If
    Next I
    
End Sub

Private Sub mbnSwap_Click(Index As Integer)
    
    '处理界面外观-----------------------------------------
    
    '根据切换到的不同选项卡设置combo的可见状态
    Select Case Index
        Case 0, 3, 4
            mtbDeclareEdit.ComboIsVisible = True
        Case Else
            mtbDeclareEdit.ComboIsVisible = False
    End Select
     
    Frame1.Visible = IIf(Index = 4, True, False)
    
    '前一次选择项设置为默认外观
    'mbnSwap(intTabSelitem).BackColor = &HD8E9EC
    
    '前一次选择项设置为默认位置
    mbnSwap(intTabSelitem).Left = 0
    
    '隐藏列表框
    mlbListBox(intTabSelitem).Visible = False
    '------------------------------------
    '当前选择项设置新背景颜色
    'mbnSwap(Index).BackColor = RGB(255, 255, 255)
    
    '当前选择项设置新位置
    mbnSwap(Index).Left = 50
    
    '显示列表框
    mlbListBox(Index).Visible = True
    
    '刷新列表框
    mlbListBox(Index).Refresh
    
    '------------------------------------
    '在选项显示面板上显示当前选中项的标题与图标
    mbnInfoShow.Caption = mbnSwap(Index).Caption
    Set mbnInfoShow.Icon = mbnSwap(Index).Icon
    '------------------------------------
    
    '实际设置-------------------------------------------------------
    
    '查看的最后一个函数、类型、常数名
    'strFunctionTypeConstName = ""

    '------------------------------------
    '保存当前选中的选项卡
    intTabSelitem = Index
    '------------------------------------
    
    '显示单击列表所有函数/类型/常量
    mbnInfoShow.ToolTipText = CLICK_LIST_ALL & Trim$(mbnInfoShow.Caption)
    
    
    '刚启动程序后如果没有使用查询后浏览一条记录
    '而是直接添加数据，添加数据时就不知道是添加什么
    '所以要在还有没执行查询浏览前，添加什么由选中的是那个选项卡决定

    If blnFindBrowseForward = False Then
        
        '保存最后查看的是什么(函数/类型/常数名)
        bteViewFunctionTypeConst = Index
    
        '当前处理项目类型
        MyFormatCharacter.CurrentlyDisposeItemType = Index
        
    End If
    
        
End Sub
'刷新收藏夹列表框
Private Sub RefreshFavoriteListBox()

    '保存收藏夹项目名
    Dim rsTempSave As Recordset
        
    '清空已添加到收藏夹的项目
    mlbListBox(4).Clear
    
    '如果没找到收藏夹项目名则退出
    If SearchAPI.GetFavoriteName(rsTempSave) = False Then Exit Sub
    
    '移到记录集中的首条记录
    rsTempSave.MoveFirst
    
    '一条一条的读取记录集中的记录
    Do While Not rsTempSave.EOF

        If Len(rsTempSave.Fields(0)) <> 0 Then
        
            '添加到收藏夹列表框
            mlbListBox(4).AddItem _
                Trim$(rsTempSave.Fields(0)) _
                & "【" _
                & rsTempSave.Fields(1) _
                & "】" _
                , , 3
        
        End If
        
        '下移一条记录
        rsTempSave.MoveNext

    Loop
    
    '刷新对收藏夹列表框的更改
    mlbListBox(4).Refresh
    
    If mlbListBox(4).ListCount = 0 Then Exit Sub
    
    '得到添加项最大上标
    Dim intUbound As Integer
    intUbound = mlbListBox(4).ListCount - 1
    intUbound = CInt(ReadItemNameID(mlbListBox(4).List(intUbound)))
    
    '重新定义保存收藏夹项目名是否伸展的数组, 数组个数为收藏夹项目名个数
    ReDim blnFavoriteItemSpread(intUbound) As Boolean

End Sub

'刷新分类列表框
Private Sub RefreshClassifyListBox()

    '保存分类列表框项目名
    Dim rsTempSave As Recordset
        
    '如果没找到分类列表框项目名则退出
    If SearchAPI.GetClassName(rsTempSave) = False Then Exit Sub
    
    '清空已添加到分类列表框的项目
    mlbListBox(3).Clear
    
    '移到记录集中的首条记录
    rsTempSave.MoveFirst
    
    Dim strTempText As String
    
    '一条一条的读取记录集中的记录
    Do While Not rsTempSave.EOF

        strTempText = Trim$(rsTempSave.Fields(0)) _
            & "【" _
            & rsTempSave.Fields(1) _
            & "】"
            
        '添加到分类列表框
        mlbListBox(3).AddItem strTempText, , 3
                
        mtbDeclareEdit.AddItem strTempText
        
        '下移一条记录
        rsTempSave.MoveNext

    Loop
    
    '刷新对分类列表框的更改
    mlbListBox(3).Refresh
    
    '重新定义保存分类列表框项目名是否伸展的数组, 数组个数为分类列表框项目名个数
    ReDim blnClassItemSpread(mlbListBox(3).ListCount - 1) As Boolean

End Sub

Private Function ReadItemNameID(strText As String) As String

    '左边第一个字符不是空格，则说明是函数分类名，得到分类名中的分类名序号，在【】中
    Dim lngPos1 As Long
    Dim lngPos2 As Long
    lngPos1 = InStrRev(strText, "【")
    lngPos2 = InStrRev(strText, "】")
    lngPos1 = lngPos1 + 1
    ReadItemNameID = Mid$(strText, lngPos1, lngPos2 - lngPos1)

End Function

Private Sub mbnSwapQueryMode_Click()
    PopupMenu mnuPopupMenu4, , mbnSwapQueryMode.Left, mbnSwapQueryMode.Top + mbnSwapQueryMode.Height
End Sub

Private Sub mlbListBox_SelChange(Index As Integer)
    
    '添加到收藏夹什么时候可用
    Select Case Index
    Case 1, 2
        mbnAddFavorite.ButtonEnabled = False
    Case Else
        mbnAddFavorite.ButtonEnabled = True
    End Select
    
    Dim strText As String
    
    '得到列表框当前选中项文本
    strText = mlbListBox(Index).Text

    '对分类进行处理
    If Index = 3 Or Index = 4 Then
        
        '当前单击项文本左边有一个空格 说明是函数，得到去掉空格的名
        If Left$(strText, 2) = "- " Then
            '得到函数名
            strText = Mid$(strText, 3)
        Else
            
            '单击的是收藏夹名或分类名则添加到收藏夹不可用，要单击的是收藏夹项才可用。
            mbnAddFavorite.ButtonEnabled = False
            
            '保存当前要判断伸展的对应数组
            Dim blnTempSaveItem() As Boolean
                        
            blnTempSaveItem = IIf(Index = 3, blnClassItemSpread, blnFavoriteItemSpread)
                        
            '游标改为等待状态
            Screen.MousePointer = vbHourglass
            
            '左边第一个字符不是空格，则说明是函数分类名，得到分类名中的分类名序号，在【】中
            Dim strTypeID As String
            strTypeID = ReadItemNameID(strText)
            
            '当前选中项已展开则收拢
            If blnTempSaveItem(CInt(strTypeID)) Then
                                                
                If Index = 3 Then
                    '当前选中项已展开 = 假
                    blnClassItemSpread(CInt(strTypeID)) = False
                Else
                    blnFavoriteItemSpread(CInt(strTypeID)) = False
                End If
                
                '更改图标
                mlbListBox(Index).ListIcon(mlbListBox(Index).ListIndex) = 3
                
                 '收拢
                Dim K As Long
                For K = mlbListBox(Index).ListIndex + 1 To mlbListBox(Index).ListCount - 1
                    '当前单击项的下一项文本左边如果有一个空格则说明是分类项，则删除
                    If Left$(mlbListBox(Index).List(mlbListBox(Index).ListIndex + 1), 2) = "- " Then
                        mlbListBox(Index).Remove mlbListBox(Index).ListIndex + 1
                    Else
                        '不是则退出删除
                        Exit For
                    End If
                Next K
                
                '刷新列表框更改
                mlbListBox(Index).Refresh

            Else
                
                '展开
                Dim rdTempItem As Recordset
                
                If Index = 3 Then
                    '返回查询结果
                    If SearchAPI.GetTypeIdItem(strTypeID, rdTempItem) = False Then
                    
                        '游标改为默认状态
                        Screen.MousePointer = vbDefault
            
                        Exit Sub
                        
                    End If
                Else
                    '返回查询结果
                    If SearchAPI.GetFavoriteIdItem(strTypeID, rdTempItem) = False Then
                    
                        '游标改为默认状态
                        Screen.MousePointer = vbDefault
            
                        Exit Sub
                        
                    End If
                
                End If
                
                '移到首条记录
                rdTempItem.MoveFirst
                
                Dim lngInsertPos As Long
                
                '是最后一项则直接添加(-1)，不指定序号
                If mlbListBox(Index).ListIndex + 1 = mlbListBox(Index).ListCount Then
                    lngInsertPos = -1
                Else
                    lngInsertPos = mlbListBox(Index).ListIndex + 1
                End If
                
                '保存添加前项目数
                Dim lngAddItemNumber As Long
                lngAddItemNumber = mlbListBox(intTabSelitem).ListCount
                
                Do While Not rdTempItem.EOF
            
                    mlbListBox(intTabSelitem).AddItem _
                         "- " & Trim$(rdTempItem.Fields(0)), lngInsertPos, 5
            
                    '下移一条记录
                    rdTempItem.MoveNext
            
                Loop
                
                '添加后的项目数-添加前的项目数
                lngAddItemNumber = mlbListBox(intTabSelitem).ListCount - lngAddItemNumber
                
                '单击的是最后一项 添加一个临时项
                If lngInsertPos = -1 Then
                    mlbListBox(intTabSelitem).AddItem "temp"
                End If
                
                '更改添加项最后一项图标
                mlbListBox(Index).ListIcon(mlbListBox(Index).ListIndex + lngAddItemNumber) = 6
                
                '单击的是最后一项 删除临时项
                If lngInsertPos = -1 Then
                    mlbListBox(intTabSelitem).Remove mlbListBox(intTabSelitem).ListCount - 1
                End If
                
                '更改图标
                mlbListBox(Index).ListIcon(mlbListBox(Index).ListIndex) = 4
                
                '刷新更改
                mlbListBox(Index).Refresh
                
                If Index = 3 Then
                    blnClassItemSpread(CInt(strTypeID)) = True
                Else
                    blnFavoriteItemSpread(CInt(strTypeID)) = True
                End If
            
            End If
            
            '游标改为默认状态
            Screen.MousePointer = vbDefault

            Exit Sub
            
        End If
    
    End If
          
    '---------------------------------------
    
    '历遍看看是否有重复项
    Dim blnRepeatItem  As Boolean
    blnRepeatItem = False
    If cbbInput.ListCount > 0 Then
        Dim I As Long
        For I = 0 To cbbInput.ListCount - 1
            If cbbInput.List(I) = strText Then
                '有重复项
                blnRepeatItem = True
                Exit For
            End If
        Next I
    End If
    
    '无重复则添加
    If blnRepeatItem = False Then
        '添加历史记录
        cbbInput.AddItem strText
        cbbInput.ItemText(cbbInput.ListCount - 1, 1) = IIf(intTabSelitem = 0, _
            FUNCTION_TEXT, IIf(intTabSelitem = 1, TYPE_TEXT, CONST_TEXT))
        cbbInput.ItemForeColor(cbbInput.ListCount - 1) = IIf(intTabSelitem = 0, _
            &H3A3AFF, IIf(intTabSelitem = 1, &HF53131, &H1F82E3))
        
        cbbInput.ItemText(cbbInput.ListCount - 1, 2) = Date & Time
        
        If cbbInput.ListIndex = -1 Or cbbInput.ListCount > 0 Then
            cbbInput.ListIndex = cbbInput.ListCount - 1
        End If
        
    End If
    
    '保存搜索结果
    Dim strTempValue() As String
    
    '保存标题
    Dim strCaption() As String
    
    '当前选中项为
    Select Case intTabSelitem
        Case 0, 3, 4 '选中的是函数选项按钮
            If SearchAPI.GetFunction(strText, strTempValue) Then
                '搜索到了则添加
                    
                ReDim strCaption(7) As String
                mtbDeclareEdit.ListIndex = CInt(strTempValue(0))
                
                '多文本框控件标题
                strCaption() = Split(MULTI_TEXTBOX_CAPTION, "|")
            Else
                Exit Sub
            End If
        Case 1 '选中的是类型选项按钮
            If SearchAPI.GetType(strText, strTempValue) Then

                ReDim strCaption(0) As String

                strCaption(0) = TYPE_TEXT
            Else
                Exit Sub
            End If
        Case 2 '选中的是常数选项按钮
            If SearchAPI.GetConst(strText, strTempValue) Then

                ReDim strCaption(0) As String

                strCaption(0) = CONST_TEXT
            Else
                Exit Sub
            End If
    End Select
    
    mtbDeclareEdit.PanelCountAdd strCaption, strTempValue
    
    If intTabSelitem = 0 Or intTabSelitem = 3 Or intTabSelitem = 4 Then
        '不在显示面板上显示分类
        Dim J As Long
        
        For J = 1 To UBound(strCaption)
            strCaption(J - 1) = strCaption(J)
            strTempValue(J - 1) = strTempValue(J)
        Next J
        
        ReDim Preserve strCaption(UBound(strCaption) - 1) As String
        ReDim Preserve strTempValue(UBound(strTempValue) - 1) As String
        
        mtbShowDeclare.PanelCountAdd strCaption, strTempValue

    Else
        mtbShowDeclare.PanelCountAdd strCaption, strTempValue
    End If
    
    '保存最后查看的函数/类型/常数名    '给保存提供方便
    strFunctionTypeConstName = strText
    
    '保存最后查看的是什么(函数/类型/常数名)
    If Index = 3 Or Index = 4 Then
        bteViewFunctionTypeConst = 0
    Else
        bteViewFunctionTypeConst = Index
    End If
    
    '当前处理项目类型
    MyFormatCharacter.CurrentlyDisposeItemType = bteViewFunctionTypeConst
    
    '设置声明编辑器默认颜色
    SetDeclareEditDefaultColor
    
    '刚启动程序后如果没有使用查询后浏览一条记录
    '而是直接添加数据，添加数据时就不知道是添加什么
    '所以要在还有没执行查询浏览前，添加什么由选中的是那个选项卡决定
    blnFindBrowseForward = True
    
End Sub

'---------------------------------------------------
Private Sub mnuAllShrink_Click()
    '全部缩拢
    mtbShowDeclare.Tuck
End Sub
Private Sub mnuAllSpread_Click()
    '全部展开
    mtbShowDeclare.Spread
End Sub
Private Sub mnuAutoExtend_Click()
    '自动伸展
    WriteOption 42, CInt(mnuAutoExtend.Checked) + 1
    mnuAutoExtend.Checked = Not mnuAutoExtend.Checked
    mtbShowDeclare.AutoSpreadTuck = Not mtbShowDeclare.AutoSpreadTuck
End Sub
'---------------------------------------------------
Private Sub mnuAllShrink1_Click()
    '全部缩拢
    mtbRegisterDeclare.Tuck
End Sub

Private Sub mnuAllSpread1_Click()
    '全部展开
    mtbRegisterDeclare.Spread
End Sub

Private Sub mnuAutoExtend1_Click()
    '自动伸展
    WriteOption 43, CInt(mnuAutoExtend1.Checked) + 1
    mnuAutoExtend1.Checked = Not mnuAutoExtend1.Checked
    mtbRegisterDeclare.AutoSpreadTuck = Not mtbRegisterDeclare.AutoSpreadTuck
End Sub
'---------------------------------------------------
Private Sub mnuDeclareLanguage_Click(Index As Integer)
    
    Dim I As Long
    
    '取消菜单中的所有选择
    For I = mnuDeclareLanguage.LBound To mnuDeclareLanguage.UBound
        mnuDeclareLanguage(I).Checked = False
    Next I
    
    '选中当前单击项
    mnuDeclareLanguage(Index).Checked = True
    
    '根据选择让指定按钮显示为高亮
    Set mbnDeclareLanguage.Icon = imgGroup(Index + 2).Picture
    
    '设置当前代码添加时把代码处理成什么样式
    MyFormatCharacter.CurrentlyDisposeItemConvert = Index

    '写设置
    WriteOption 45, Index
    
End Sub
Private Sub mnuquery_Click()
    mnuQuery.Checked = True
    mnuAllQuery.Checked = False
End Sub
Private Sub mnuAllQuery_Click()
    mnuQuery.Checked = False
    mnuAllQuery.Checked = True
End Sub
Private Sub mtbDeclareEdit_Change(Index As Integer)
    mtbDeclareEdit.SetBackColor Index, &HFFF0FC
End Sub
Private Sub mtbRegisterDeclare_MouseDown(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = 2 Then PopupMenu mnuPopupMenu3
End Sub
'-------------------------------------------
Private Sub mtbShowDeclare_MouseDown(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = 2 Then PopupMenu mnuPopupMenu2
End Sub
'-------------------------------------------
Private Sub mtbShowDeclare_MouseLeaveEdit()
    mbnFloatPrompt.Visible = False
End Sub
Private Sub mtbShowDeclare_MouseMove(EditIndex As Integer, X As Single, Y As Single, MoveDownText As String)
    
    '显示的是关于则退出
    If mtbShowDeclare.GetCaption(1) = LoadResString(5) Then Exit Sub
    
    '是否开启自动感知功能
    If blnAutoApperceiveTypeConst = False Then Exit Sub

    '是在第一个文本面板中
    If EditIndex = 0 Then
        
        With mbnFloatPrompt
        
            If .Visible = False Then
                .Move mtbShowDeclare.Left + X + 150, mtbShowDeclare.Top + Y + 150
            End If
                
            '是否有空格与下划线有则显示搜索按钮
            If AllMajuscule(MoveDownText) Then
                .Visible = True
                .ToolTipText = CLICK_SEARCH_TEXT & MoveDownText
                .Tag = MoveDownText
            Else
                .Visible = False
                .ToolTipText = ""
                .Tag = ""
            End If
            
        End With
        
    Else
        mbnFloatPrompt.Visible = False
    End If
    
End Sub
Private Sub MySysTray1_MouseUp(Button As Integer, ID As Long)

    '系统托盘事件响应
    If Button = 1 Then
                
        '设置托盘图像为窗体图标
        Set MySysTray1.TrayIcon = imgGroup(CLng(Me.Visible) + 1).Picture
        
        Me.Visible = Not Me.Visible
    
    End If
    
End Sub
Private Sub mbnAbout_Click()
    Load frmAbout
    MyInterfaceDeputize.WindowsSetUp frmAbout.hwnd, True
    Set frmAbout.Icon = mbnAbout.Icon
    frmAbout.Show 1
End Sub
Private Sub mbnOption_Click()
        
    '记住现有设置
    Dim strTempSaveOption As String
    strTempSaveOption = strOptionValue
    
    Load frmOption
    MyInterfaceDeputize.WindowsSetUp frmOption.hwnd, True
    Set frmOption.Icon = mbnOption.Icon
    frmOption.Show 1
    
    '设置被改变过，重新载入设置
    If strTempSaveOption <> strOptionValue Then
        ReLoadOption
    End If
    
End Sub
Private Sub txtSearchFavoriteText_KeyPress(KeyAscii As Integer)
    '回车默认向下搜索(收藏)
    If KeyAscii = 13 Then mbnSearchFavoriteCollDown_Click
End Sub
