VERSION 5.00
Begin VB.Form EpmChild 
   Caption         =   "ChildBase"
   ClientHeight    =   5400
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   9000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   5400
   ScaleWidth      =   9000
   WindowState     =   2  'Maximized
   Begin MSComctlLib.ImageList ImageList1
      Left            =   4200
      Top             =   4200
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628}
         NumListImages   =   1
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628}
            Picture         =   "EpmChild.frx":0000
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar Toolbar1
      Align           =   1  'Align Top
      Height          =   480
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   9000
      _ExtentX        =   15875
      _ExtentY        =   847
      ButtonWidth     =   1455
      ButtonHeight    =   480
      Appearance      =   1
      Style           =   1
      TextAlignment   =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628}
         NumButtons      =   3
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628}
            Caption         =   "Go"
            ImageIndex      =   1
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628}
            Style           =   3
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628}
            Caption         =   "Bye"
            ImageIndex      =   1
         EndProperty
      EndProperty
      Begin VB.PictureBox Picture1 
         BorderStyle     =   0  'None
         Height          =   495
         Left            =   4200
         ScaleHeight     =   495
         ScaleWidth      =   3000
         TabIndex        =   2
         Top             =   0
         Width           =   3000
         Begin VB.ComboBox Combo1 
            Height          =   345
            Left            =   960
            Style           =   2  'Dropdown List
            TabIndex        =   3
            Top             =   60
            Width           =   1335
         End
      End
   End
   Begin VB.PictureBox PicLeft 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H80000008&
      Height          =   4500
      Left            =   0
      ScaleHeight     =   4470
      ScaleWidth      =   2790
      TabIndex        =   4
      Top             =   480
      Width           =   2820
      Begin MSComctlLib.TreeView TreeView1
         Height          =   3600
         Left            =   0
         TabIndex        =   5
         Top             =   240
         Width           =   2790
         _ExtentX        =   4921
         _ExtentY        =   6350
         _Version        =   393217
         Indentation     =   529
         LabelEdit       =   1
         LineStyle       =   1
         Style           =   7
         ImageList       =   "ImageList1"
         Appearance      =   0
      End
   End
   Begin MSComctlLib.ListView ListView1
      Height          =   4500
      Left            =   2880
      TabIndex        =   6
      Top             =   480
      Width           =   6000
      _ExtentX        =   10583
      _ExtentY        =   7938
      View            =   3
      LabelEdit       =   1
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      FullRowSelect   =   -1  'True
      GridLines       =   -1  'True
      _Version        =   393217
      SmallIcons      =   "ImageList1"
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BorderStyle     =   1
      Appearance      =   0
      NumItems        =   0
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Go"
      Height          =   330
      Left            =   7200
      TabIndex        =   7
      Top             =   5040
      Width           =   1215
   End
End
Attribute VB_Name = "EpmChild"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private gClicks As Long

Private Sub Form_Load()
    Me.Caption = "ChildMain"
    Combo1.AddItem "All"
    Combo1.AddItem "Dept"
    Combo1.ListIndex = 0
    Command1.Value = True
    TreeView1.Nodes.Add , , "r1", "Root"
    TreeView1.Nodes.Add "r1", 4, "c1", "Child", 1
    Debug.Print "E-TV-STYLE=" & TreeView1.Style
    Debug.Print "E-TV-LINESTYLE=" & TreeView1.LineStyle
    Debug.Print "E-TV-COUNT=" & TreeView1.Nodes.Count
    With ListView1
        .ColumnHeaders.Add = "Code"
        .ColumnHeaders.Add = "Name"
        .ColumnHeaders(1).Width = 1200
        .ListItems.Add , , "001"
        .ListItems.Add , , "002"
    End With
    Debug.Print "E-LV-COLS=" & ListView1.ColumnHeaders.Count
    Debug.Print "E-LV-W1=" & ListView1.ColumnHeaders(1).Width
    Debug.Print "E-LV-COUNT=" & ListView1.ListItems.Count
    Debug.Print "E-LV-SEL1=" & ListView1.ListItems(1).Selected
    Debug.Print "E-LV-SEL2=" & ListView1.ListItems(2).Selected
End Sub

Private Sub Combo1_Click()
    gClicks = gClicks + 1
    Debug.Print "E-COMBO-CLICK=" & gClicks
End Sub

Private Sub Command1_Click()
    Debug.Print "E-BTN-CLICK=1"
End Sub