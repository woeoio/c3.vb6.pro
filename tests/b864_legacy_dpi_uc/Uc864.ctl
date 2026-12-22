VERSION 5.00
Begin VB.UserControl Uc864 
   ClientHeight    =   600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1200
   Begin VB.PictureBox picSkin 
      AutoRedraw      =   -1  'True
      AutoSize        =   -1  'True
      Height          =   300
      Left            =   0
      Top             =   0
      Width           =   630
   End
End
Attribute VB_Name = "Uc864"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Declare PtrSafe Function SetPixel Lib "gdi32" _
    (ByVal hdc As LongPtr, ByVal x As Long, ByVal y As Long, ByVal clr As Long) As Long
Private Declare PtrSafe Function GetPixel Lib "gdi32" _
    (ByVal hdc As LongPtr, ByVal x As Long, ByVal y As Long) As Long

Private Sub UserControl_Initialize()
    Debug.Print "B864-PIC-AR=" & CStr(CLng(picSkin.AutoRedraw))
    Debug.Print "B864-PIC-AS=" & CStr(CLng(picSkin.AutoSize))
    picSkin.Cls
    SetPixel picSkin.hdc, 5, 5, RGB(255, 0, 0)
    picSkin.Refresh
    Debug.Print "B864-ARDC-RED=" & CStr(IIf(GetPixel(picSkin.hdc, 5, 5) = RGB(255, 0, 0), 1, 0))
End Sub