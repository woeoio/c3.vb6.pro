VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form B952Form
   Caption         =   "B952SSTab"
   ClientHeight    =   2000
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7965
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0
      Italic          =   0
      Strikethrough   =   0
   EndProperty
   LinkTopic       =   "B952Form"
   MaxButton       =   0
   MinButton       =   0
   ScaleHeight     =   2000
   ScaleWidth      =   7965
   StartUpPosition =   2
   Begin VB.Timer tmrCheck 
      Interval        =   200
      Enabled         =   -1
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   1200
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   7725
      _ExtentX        =   13626
      _ExtentY        =   2117
      _Version        =   393216
      Style           =   1
      Tabs            =   11
      Tab           =   0
      TabsPerRow      =   11
      TabHeight       =   520
      TabCaption(0)   =   "民族"
      Tab(0).ControlEnabled=   -1
      Tab(0).ControlCount=   0
      TabCaption(1)   =   "政治面貌"
      Tab(1).ControlEnabled=   0
      Tab(1).ControlCount=   0
      TabCaption(2)   =   "职工类型"
      Tab(2).ControlEnabled=   0
      Tab(2).ControlCount=   0
      TabCaption(3)   =   "学历"
      Tab(3).ControlEnabled=   0
      Tab(3).ControlCount=   0
      TabCaption(4)   =   "岗位"
      Tab(4).ControlEnabled=   0
      Tab(4).ControlCount=   0
      TabCaption(5)   =   "岗别"
      Tab(5).ControlEnabled=   0
      Tab(5).ControlCount=   0
      TabCaption(6)   =   "档次"
      Tab(6).ControlEnabled=   0
      Tab(6).ControlCount=   0
      TabCaption(7)   =   "职务"
      Tab(7).ControlEnabled=   0
      Tab(7).ControlCount=   0
      TabCaption(8)   =   "职称"
      Tab(8).ControlEnabled=   0
      Tab(8).ControlCount=   0
      TabCaption(9)   =   "来源"
      Tab(9).ControlEnabled=   0
      Tab(9).ControlCount=   0
      TabCaption(10)   =   "用工形式"
      Tab(10).ControlEnabled=   0
      Tab(10).ControlCount=   0
   End
End
Attribute VB_Name = "B952Form"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Type RECT952
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Private Declare Function SendMessageRect Lib "user32" Alias "SendMessageW" (ByVal hWnd As LongPtr, ByVal msg As Long, ByVal wParam As LongPtr, ByRef lParam As RECT952) As LongPtr
Private Declare Function SendMessageVal Lib "user32" Alias "SendMessageW" (ByVal hWnd As LongPtr, ByVal msg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr

Private Sub tmrCheck_Timer()
    tmrCheck.Enabled = False
    Dim h As LongPtr
    Dim rc As RECT952
    Dim i As Long
    Dim w As Long
    Dim w2 As Long
    Dim w4 As Long
    Dim min2 As Long
    Dim max2 As Long
    Dim min4 As Long
    Dim max4 As Long
    Dim ok As Long
    h = SSTab1.hWnd
    ok = 1
    min2 = 0
    max2 = 0
    min4 = 0
    max4 = 0
    For i = 0 To 10
        SendMessageRect h, &H130A, i, rc
        w = rc.Right - rc.Left
        Debug.Print "B952-WIDTH-" & CStr(i) & "=" & CStr(w)
        If i = 0 Then w2 = w
        If i = 1 Then w4 = w
        If i = 1 Or i = 2 Or i = 10 Then
            If w < 48 Or w > 84 Then ok = 0
            If min4 = 0 Or w < min4 Then min4 = w
            If w > max4 Then max4 = w
        Else
            If w < 30 Or w > 54 Then ok = 0
            If min2 = 0 Or w < min2 Then min2 = w
            If w > max2 Then max2 = w
        End If
    Next i
    Dim rows As Long
    rows = SendMessageVal(h, &H132C, 0, 0)
    Debug.Print "B952-ROWS=" & CStr(rows)
    If rows <> 1 Then ok = 0
    If w2 < 30 Or w2 > 54 Then ok = 0
    If w4 < 48 Or w4 > 84 Then ok = 0
    If max4 - max2 < 14 Then ok = 0
    If min4 - max2 < 14 Then ok = 0
    If max4 - min4 > 6 Then ok = 0
    If max2 - min2 > 6 Then ok = 0
    Debug.Print "B952-SSTAB-CAPTION-WIDTH-OK=" & CStr(ok)
    Debug.Print "B952-DONE=1"
    Unload Me
End Sub