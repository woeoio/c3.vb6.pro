VERSION 5.00
Begin VB.Form Form935 
   Caption         =   "B935"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   3195
   ScaleWidth      =   4680
   StartUpPosition =   3  'Windows Default
   Begin VB.VScrollBar VScroll1 
      Height          =   2550
      Left            =   4320
      TabIndex        =   0
      Top             =   240
      Width           =   255
   End
End
Attribute VB_Name = "Form935"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Type RectF
    Prop As Collection
End Type
Private mRects() As RectF

Private Sub Form_Load()
    Dim oBox As ClsBox
    Dim oCtrl As Object
    Dim i As Long
    Dim RatioAspect As Single
    On Error Resume Next
    Set oBox = New ClsBox
    Set oBox.Object = Me
    ReDim mRects(0)
    Set mRects(0).Prop = New Collection
    mRects(0).Prop.Add 50, "W"
    RatioAspect = 10
    VScroll1.Max = oBox.Object.Height - Me.ScaleHeight
    VScroll1.SmallChange = oBox.Object.Height / mRects(0).Prop.Count
    i = 1
    CallByName oCtrl, "Width", VbLet, RatioAspect * mRects(i - 1).Prop("W") / 100
    Debug.Print "B935-MAX=" & VScroll1.Max & " SMALL=" & VScroll1.SmallChange
    Debug.Print "B935-MAXPOS=" & CStr(VScroll1.Max > 0)
    Debug.Print "B935-SMALLPOS=" & CStr(VScroll1.SmallChange > 0)
    Debug.Print "B935-DONE"
    Unload Me
End Sub
