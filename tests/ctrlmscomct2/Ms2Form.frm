VERSION 5.00
Begin VB.Form Ms2Form 
   Caption         =   "Ms2Form"
   ClientHeight    =   4800
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   6800
   LinkTopic       =   "Ms2Form"
   ScaleHeight     =   4800
   ScaleWidth      =   6800
   Begin MSComCtl2.Animation an1 
      AutoPlay        =   -1  'True
      BackColor       =   &H000000FF&
      BackStyle       =   1  'Opaque
      Center          =   -1  'True
      Height          =   1200
      Left            =   120
      OLEDropMode     =   1  'Manual
      Top             =   120
      Width           =   1800
      _ExtentX        =   3175
      _ExtentY        =   2117
   End
   Begin MSComCtl2.Animation an2 
      Height          =   1200
      Left            =   2100
      Top             =   120
      Width           =   1800
      _ExtentX        =   3175
      _ExtentY        =   2117
   End
   Begin MSComCtl2.FlatScrollBar fs1 
      Appearance      =   1  'flat
      Arrows          =   2
      Height          =   1800
      LargeChange     =   20
      Left            =   120
      Max             =   200
      Min             =   10
      Orientation     =   0
      SmallChange     =   5
      Top             =   1560
      Value           =   60
      Width           =   300
      _ExtentX        =   529
      _ExtentY        =   3175
   End
   Begin MSComCtl2.FlatScrollBar fs2 
      Height          =   300
      LargeChange     =   10
      Left            =   600
      Max             =   100
      Min             =   0
      Orientation     =   1
      SmallChange      =   2
      Top             =   1560
      Value           =   25
      Width           =   1800
      _ExtentX        =   3175
      _ExtentY        =   529
   End
   Begin VB.Frame fra1 
      Caption         =   "Frame1"
      Height          =   1800
      Left            =   2700
      TabIndex        =   4
      Top             =   1560
      Width           =   3600
      Begin MSComCtl2.Animation an3 
         BackStyle       =   1  'Opaque
         Center          =   -1  'True
         Height          =   600
         Left            =   120
         Top             =   240
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   1058
      End
      Begin MSComCtl2.FlatScrollBar fs3 
         Arrows          =   1
         Height          =   900
         LargeChange     =   7
         Left            =   1560
         Max             =   50
         Min             =   5
         Orientation     =   1
         SmallChange     =   3
         Top             =   240
         Value           =   20
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   1588
      End
   End
   Begin VB.Timer tGo 
      Enabled         =   -1  'True
      Interval        =   80
      Left            =   6000
      Top             =   4200
   End
End
Attribute VB_Name = "Ms2Form"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Declare Function SendMessageW Lib "user32" (ByVal hwnd As LongPtr, ByVal msg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
Private Declare Function GetWindowLongPtrW Lib "user32" (ByVal hwnd As LongPtr, ByVal nIndex As Long) As LongPtr

Private Const WM_LBUTTONDOWN As Long = &H201
Private Const WM_LBUTTONUP As Long = &H202

Private gFsCh As Long
Private gFsScr As Long
Private gFsVal As Long
Private gAnClick As Long

Private Sub an1_Click()
    gAnClick = gAnClick + 1
End Sub

Private Sub fs1_Change()
    gFsCh = gFsCh + 1
    gFsVal = fs1.Value
End Sub

Private Sub fs1_Scroll()
    gFsScr = gFsScr + 1
End Sub

Private Sub tGo_Timer()
    tGo.Enabled = False

    ' ---- Animation 属性面（设计期值 + 默认值 + 运行期改写）----
    Debug.Print "AN1-init=" & CStr(an1.AutoPlay) & "/" & CStr(an1.BackStyle) & "/" & CStr(an1.Center) & "/" & CStr(an1.OLEDropMode)
    Debug.Print "AN2-init=" & CStr(an2.AutoPlay) & "/" & CStr(an2.BackStyle) & "/" & CStr(an2.Center) & "/" & CStr(an2.OLEDropMode)
    Debug.Print "AN3-type=" & TypeName(an1.AutoPlay) & "/" & TypeName(an1.BackColor)
    an2.AutoPlay = True
    an2.BackStyle = 1
    an2.Center = True
    an2.Enabled = False
    Debug.Print "AN4-rt=" & CStr(an2.AutoPlay) & "/" & CStr(an2.BackStyle) & "/" & CStr(an2.Center) & "/" & CStr(an2.Enabled)
    an2.Enabled = True
    an2.AutoPlay = False
    an2.BackStyle = 0
    an2.Center = False
    Debug.Print "AN5-rt2=" & CStr(an2.AutoPlay) & "/" & CStr(an2.BackStyle) & "/" & CStr(an2.Center)
    an2.BackColor = &H00FF00&
    Debug.Print "AN6-back=" & CStr(an2.BackColor)

    ' ---- Animation 方法：Open/Play/Stop/Close（真实 AVI，若已随 exe 部署）----
    Dim aviPath As String
    aviPath = App.Path & "\AnimationDemo.avi"
    If Len(Dir$(aviPath)) > 0 Then
        an2.Open aviPath
        an2.Play 1
        an2.Play
        an2.Stop
        an2.Close
        Debug.Print "AN7-method-ok"
    Else
        Debug.Print "AN7-method-skip"
    End If

    ' ---- FlatScrollBar 属性面 ----
    Debug.Print "FS1-init=" & CStr(fs1.Min) & "/" & CStr(fs1.Max) & "/" & CStr(fs1.Value) & "/" & CStr(fs1.SmallChange) & "/" & CStr(fs1.LargeChange)
    Debug.Print "FS1-style=" & CStr(fs1.Appearance) & "/" & CStr(fs1.Arrows) & "/" & CStr(fs1.Orientation)
    Debug.Print "FS2-init=" & CStr(fs2.Min) & "/" & CStr(fs2.Max) & "/" & CStr(fs2.Value) & "/" & CStr(fs2.SmallChange) & "/" & CStr(fs2.LargeChange)
    Debug.Print "FS2-style=" & CStr(fs2.Appearance) & "/" & CStr(fs2.Arrows) & "/" & CStr(fs2.Orientation)
    Debug.Print "FS3-type=" & TypeName(fs1.Value) & "/" & CStr(VarType(fs1.Value)) & "/" & TypeName(fs1.Appearance)
    Debug.Print "FS4-hwnd=" & CStr(fs1.hWnd <> 0)

    ' 运行期写属性并读回
    fs1.Min = 0
    fs1.Max = 100
    fs1.SmallChange = 7
    fs1.LargeChange = 15
    gFsCh = 0
    fs1.Value = 42
    Debug.Print "FS5-rt=" & CStr(fs1.Min) & "/" & CStr(fs1.Max) & "/" & CStr(fs1.Value) & "/" & CStr(fs1.SmallChange) & "/" & CStr(fs1.LargeChange)
    Debug.Print "FS6-chg=" & CStr(gFsCh) & "/" & CStr(gFsVal)
    fs1.Appearance = 2
    fs1.Arrows = 1
    Debug.Print "FS7-rtstyle=" & CStr(fs1.Appearance) & "/" & CStr(fs1.Arrows) & "/" & CStr(fs1.Orientation)
    ' 运行期翻转方向样式位并读回
    fs2.Orientation = 0
    Debug.Print "FS8-ori=" & CStr(fs2.Orientation)
    fs2.Orientation = 1
    Debug.Print "FS9-ori=" & CStr(fs2.Orientation)
    fs1.Refresh
    Debug.Print "FS9b-refresh=ok"
    ' 再写一次值，钉 Change 事件是否被父窗 WM_VSCROLL 派发
    gFsCh = 0
    fs1.Value = 43
    Debug.Print "FS10-chg=" & CStr(gFsCh) & "/" & CStr(gFsVal)

    ' 合成一条 WM_VSCROLL (LOWORD=5 即 SB_THUMBTRACK，HIWORD=45 新位置) 到窗体，钉 Scroll 事件派发
    gFsScr = 0
    SendMessageW Me.hWnd, &H115, CLng(45) * 65536 + 5, fs1.hWnd
    Debug.Print "FS11-scroll=" & CStr(gFsScr) & "/" & CStr(fs1.Value)

    ' ---- Animation 点击事件：往 an1 子窗口合成 WM_LBUTTONDOWN/UP ----
    gAnClick = 0
    SendMessageW an1.hWnd, WM_LBUTTONDOWN, 1, 0
    SendMessageW an1.hWnd, WM_LBUTTONUP, 0, 0
    Debug.Print "AN8-click=" & CStr(gAnClick)

    ' ---- 容器子控件路径（Frame 内）：与顶层同口径 ----
    Debug.Print "AN9-frame=" & CStr(an3.BackStyle) & "/" & CStr(an3.Center) & "/" & CStr(an3.AutoPlay)
    Debug.Print "FS12-frame=" & CStr(fs3.Min) & "/" & CStr(fs3.Max) & "/" & CStr(fs3.Value) & "/" & CStr(fs3.SmallChange) & "/" & CStr(fs3.LargeChange) & "/" & CStr(fs3.Orientation) & "/" & CStr(fs3.Arrows)

    Debug.Print "MS2-DONE"
    Unload Me
End Sub
