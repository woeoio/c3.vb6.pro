VERSION 5.00
Begin VB.Form Fr942 
   ClientHeight    =   1800
   ClientWidth     =   3000
   Begin B942.Uc942 UcA 
      Height          =   1200
      Left            =   120
      Top             =   120
      Width           =   1800
      _Version        =   393216
      _ExtentX        =   3175
      _ExtentY        =   2117
      _StockProps     =   79
   End
   Begin B942.Uc942 UcB 
      Height          =   1200
      Left            =   1000
      Top             =   120
      Width           =   1800
      _Version        =   393216
      _ExtentX        =   3175
      _ExtentY        =   2117
      _StockProps     =   79
   End
End
Attribute VB_Name = "Fr942"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    UcA.SetAll "A-L", "A-T"
    UcB.SetAll "B-L", "B-T"
    Debug.Print "B942-A-LBL=" & UcA.GetLbl()
    Debug.Print "B942-B-LBL=" & UcB.GetLbl()
    Debug.Print "B942-A-TXT=" & UcA.GetTxt()
    Debug.Print "B942-B-TXT=" & UcB.GetTxt()
    Unload Me
End Sub
