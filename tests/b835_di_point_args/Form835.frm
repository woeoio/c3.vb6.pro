VERSION 5.00
Begin VB.Form Form835 
   Caption         =   "B835"
   ClientHeight    =   1200
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   1800
   LinkTopic       =   "Form1"
   ScaleHeight     =   1200
   ScaleWidth      =   1800
   StartUpPosition    =   3
   Begin VB.CommandButton cmdTarget 
      Caption         =   "T"
      Height          =   495
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   975
   End
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Interval        =   200
      Left            =   1320
      Top             =   120
   End
End
Attribute VB_Name = "Form835"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Private Type POINTAPI
    x As Long
    y As Long
End Type

Private Declare PtrSafe Function GetWindowRect Lib "user32" (ByVal hwnd As LongPtr, ByRef lpRect As RECT) As Long
Private Declare PtrSafe Function ClientToScreen Lib "user32" (ByVal hwnd As LongPtr, ByRef lpPoint As POINTAPI) As Long
Private Declare PtrSafe Function WindowFromPoint Lib "user32" (ByVal xPoint As Long, ByVal yPoint As Long) As LongPtr
Private Declare PtrSafe Function ChildWindowFromPoint Lib "user32" (ByVal hwndParent As LongPtr, ByVal xPoint As Long, ByVal yPoint As Long) As LongPtr

Private Sub Form_Load()
    Timer1.Enabled = True
End Sub

Private Sub Timer1_Timer()
    Timer1.Enabled = False
    Dim r As RECT
    Dim pt As POINTAPI
    Dim org As POINTAPI
    Dim sx As Long, sy As Long
    Dim h1 As LongPtr, h2 As LongPtr
    GetWindowRect cmdTarget.hwnd, r
    sx = (r.Left + r.Right) \ 2
    sy = (r.Top + r.Bottom) \ 2
    h1 = WindowFromPoint(sx, sy)
    org.x = 0
    org.y = 0
    ClientToScreen Me.hwnd, org
    h2 = ChildWindowFromPoint(Me.hwnd, sx - org.x, sy - org.y)
    Debug.Print "B835-WFP=" & CStr(h1 = cmdTarget.hwnd)
    Debug.Print "B835-CWFP=" & CStr(h2 = cmdTarget.hwnd)
    Unload Me
End Sub
