VERSION 5.00
Begin VB.MDIForm EpmMain 
   BackColor       =   &H8000000C&
   Caption         =   "EpmMain"
   ClientHeight    =   6000
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   9600
   LinkTopic       =   "MDIForm1"
   StartUpPosition =   2  'CenterScreen
   Begin MSComctlLib.ImageList ImageList1
      Left            =   4800
      Top             =   4800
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
            Picture         =   "EpmMain.frx":0000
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
      Width           =   9600
      _ExtentX        =   16933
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
            Caption         =   "Add"
            ImageIndex      =   1
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628}
            Style           =   3
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628}
            Caption         =   "Exit"
            ImageIndex      =   1
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.StatusBar StatusBar1
      Align           =   2  'Align Bottom
      Height          =   300
      Left            =   0
      TabIndex        =   0
      Top             =   5700
      Width           =   9600
      _ExtentX        =   16933
      _ExtentY        =   529
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628}
         NumPanels       =   5
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628}
            AutoSize        =   1
            Object.Width    =   7056
            MinWidth        =   7056
            Picture         =   "EpmMain.frx":0000
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628}
            Style           =   2
            TextSave        =   "NUM"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628}
            Style           =   1
            Enabled         =   0   'False
            TextSave        =   "CAPS"
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628}
            Object.Width    =   4410
            MinWidth        =   4410
            Picture         =   "EpmMain.frx":0000
         EndProperty
         BeginProperty Panel5 {8E3867AB-8586-11D1-B16A-00C0F0283628}
            Style           =   6
            Picture         =   "EpmMain.frx":0000
            TextSave        =   "2007-12-17"
         EndProperty
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851}
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Timer Timer1
      Enabled         =   0   'False
      Interval        =   200
      Left            =   360
      Top            =   360
   End
End
Attribute VB_Name = "EpmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private gDone As Boolean

Private Sub MDIForm_Load()
    StatusBar1.Panels(1) = "Assigned"
    StatusBar1.Panels(4) = "Operator"
    Debug.Print "E-SB-COUNT=" & StatusBar1.Panels.Count
    Debug.Print "E-SB-ITEMPUT=" & StatusBar1.Panels(1).Text
    Debug.Print "E-SB-P4=" & StatusBar1.Panels(4).Text
    Debug.Print "E-SB-NUM=" & StatusBar1.Panels(2).Text
    Debug.Print "E-SB-CAPS=" & StatusBar1.Panels(3).Text
    Debug.Print "E-TB-TEXTSTYLE=" & Toolbar1.TextStyle
    Debug.Print "E-TB-BTN1-CAP=" & Toolbar1.Buttons(1).Caption
    Debug.Print "E-TB-BTN1-IMG=" & Toolbar1.Buttons(1).Image
    Dim c As EpmChild
    Set c = New EpmChild
    c.Show
    Timer1.Enabled = True
End Sub

Private Sub Timer1_Timer()
    If gDone Then Exit Sub
    gDone = True
    Timer1.Enabled = False
    Debug.Print "E-MDI-CAP=" & Me.Caption
    Debug.Print "E-MDI-TB-TOP=" & Toolbar1.Top
    Debug.Print "E-MDI-DOCK=" & (Toolbar1.Top < 120 And StatusBar1.Top > (Me.ScaleHeight / 2))
    Debug.Print "E-SB-W2=" & StatusBar1.Panels(2).Width
    Debug.Print "E-SB-W4=" & StatusBar1.Panels(4).Width
    Debug.Print "E-SB-W5=" & StatusBar1.Panels(5).Width
    Debug.Print "E-SB-WIDTHS=" & (StatusBar1.Panels(2).Width > 1400 And StatusBar1.Panels(2).Width < 1500 _
        And StatusBar1.Panels(4).Width > 2400 And StatusBar1.Panels(4).Width < 2600 _
        And StatusBar1.Panels(5).Width > 1500 And StatusBar1.Panels(5).Width < 1800)
    Debug.Print "EPMMDI-DONE"
    Unload Me
End Sub