VERSION 5.00
Begin VB.Form Fr939 
   ClientHeight    =   1200
   ClientWidth     =   1800
   Begin B939.Uc939Img Img1 
      Height          =   600
      Left            =   120
      Top             =   120
      Width           =   800
      _Version        =   393216
      _ExtentX        =   1411
      _ExtentY        =   1058
      _StockProps     =   79
   End
End
Attribute VB_Name = "Fr939"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    Dim o As Object
    Dim s As String
    Set o = Img1
    s = o.ListImages(1)
    Debug.Print "B939-VAL=" & s
    Unload Me
End Sub
