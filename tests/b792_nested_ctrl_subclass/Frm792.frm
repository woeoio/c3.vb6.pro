VERSION 5.00
Begin VB.Form Frm792 
   Caption         =   "F792"
   ClientHeight    =   3000
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4000
   Begin VB.Frame Frame1 
      Caption         =   "F1"
      Height          =   1500
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   2000
      Begin VB.PictureBox Picture1 
         Height          =   900
         Left            =   120
         ScaleHeight     =   840
         ScaleWidth      =   1700
         TabIndex        =   2
         Top             =   240
         Width           =   1760
         Begin VB.TextBox Text1 
            Height          =   285
            Left            =   120
            TabIndex        =   0
            Top             =   120
            Width           =   1200
         End
      End
   End
End
Attribute VB_Name = "Frm792"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
' Blade 376 (b792): a control (Text1) nested >=2 containers deep (Form->Frame1->
' Picture1->Text1) that needs window-subclassing (MouseMove handler). The DEFINE side
' used to scan only "top-level + containers' DIRECT children" (1 level) while the INSTALL
' side recursed multi-level, so the nested control got vb6_InstallControlSubclass(...,
' vb6_ctrl_subproc_Text1) emitted but NO definition -> C2065. Fix: define side recurses
' like install (shared container predicate).
Private Sub Form_Load()
    Debug.Print "B792-PASS"
    Unload Me
End Sub
Private Sub Text1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    ' presence of a subclass-needing handler on the nested control is the trigger
End Sub
