VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "B860"
   ClientHeight    =   3000
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4500
   Begin MSComctlLib.ListView ListView1 
      Height          =   2000
      Left            =   120
      Top             =   120
      Width           =   3000
      _ExtentX        =   5292
      _ExtentY        =   3528
      _Version        =   393217
      BorderStyle     =   1
      Appearance      =   1
      NumItems        =   0
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    ListView1.ListItems.Add , , "alpha"
    ListView1.ListItems.Add , , "beta"
    ' b950 真 VB6 实测: 空表首枚 Add 会自动选中第一行 (EPM 参考 exe 亦如此)
    Debug.Print "B860-AUTOSEL-INDEX=" & CStr(ListView1.SelectedItem.Index)
    Debug.Print "B860-AUTOSEL-TEXT=" & ListView1.SelectedItem.Text
    ListView1.ListItems(1).Selected = False
    Debug.Print "B860-PRE-NOTHING=" & CStr(ListView1.SelectedItem Is Nothing)
    ListView1.ListItems(2).Selected = True
    Debug.Print "B860-POST-NOTHING=" & CStr(ListView1.SelectedItem Is Nothing)
    Debug.Print "B860-SEL-TEXT=" & ListView1.SelectedItem.Text
    Debug.Print "B860-SEL-INDEX=" & CStr(ListView1.SelectedItem.Index)
    ListView1.ListItems(2).Selected = False
    Debug.Print "B860-CLEAR-NOTHING=" & CStr(ListView1.SelectedItem Is Nothing)
    Debug.Print "B860-DONE"
    Unload Me
End Sub