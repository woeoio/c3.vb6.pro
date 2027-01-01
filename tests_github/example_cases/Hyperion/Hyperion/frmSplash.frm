VERSION 5.00
Begin VB.Form frmSplash 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   1905
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4155
   LinkTopic       =   "Form1"
   ScaleHeight     =   1905
   ScaleWidth      =   4155
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  '屏幕中心
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   1905
      Left            =   0
      Picture         =   "frmSplash.frx":0000
      ScaleHeight     =   1960.217
      ScaleMode       =   0  'User
      ScaleWidth      =   4096.167
      TabIndex        =   0
      Top             =   0
      Width           =   4155
      Begin VB.Timer tmrLamer 
         Interval        =   5
         Left            =   240
         Top             =   480
      End
   End
End
Attribute VB_Name = "frmSplash"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'*************************************************************************
''               人人为我，我为人人
''      枕善居VB及.NET源码博客汉化收藏整理
''网    站：http://www.Mndsoft.com/
''e-mail  ：mndsoft@126.com
''发布日期：2009-08-13 16:38:41
''QQ      ：88382850
''   如果您有新的、好的代码可以提供给枕善居上发布，让大家学习哦!
''----------------------------------------------------------------------
'**系统名称：开源桌面搜索引擎 Ver 1.0
'**模块描述：
'**模 块 名：frmSplash
'**创 建 人：
'**汉 化 者：枕善居(mndsoft)
'**日    期：2009-08-13 16:38:41
'**修 改 人：
'**日    期：
'**描    述：
'**版    本：V1.0.0
'*************************************************************************
Option Explicit

'//laser vars
Private m_iProg                  As Integer
Private m_iProg2                 As Integer
Private m_sLine2                 As String

'//laser const
Private Const HWND_TOPMOST     As Integer = -1
Private Const SWP_NOMOVE       As Long = &H2
Private Const SWP_NOSIZE       As Long = &H1
Private Const TOPMOST_FLAGS    As Double = SWP_NOMOVE Or SWP_NOSIZE

Private Declare Function SetWindowPos Lib "user32" (ByVal hwnd As Long, _
                                                    ByVal hWndInsertAfter As Long, _
                                                    ByVal x As Long, _
                                                    ByVal y As Long, _
                                                    ByVal cX As Long, _
                                                    ByVal cY As Long, _
                                                    ByVal wFlags As Long) As Long

Private Declare Sub Sleep Lib "kernel32.dll" (ByVal dwMilliseconds As Long)

Private Sub Laser_Effect(picBox As PictureBox, _
                         ByVal StartX As Integer, _
                         ByVal StartY As Integer, _
                         ByVal iCount As Integer, _
                         ByVal iLine As Integer, _
                         ByVal sLine As String)

Dim lHeight As Long
Dim lWidth  As Long

    With Me
        .ScaleMode = vbPixels
        .Visible = True
        lHeight = .Height
        lWidth = .Width
        .Height = 0
        .Width = 0
    End With

    With picBox
        .ScaleMode = vbPixels
        .AutoRedraw = True
        .Visible = False
        
    End With

    For m_iProg2 = 0 To picBox.ScaleWidth
        For m_iProg = 0 To picBox.ScaleHeight
            m_sLine2 = picBox.Point(m_iProg2, m_iProg)
            Line (StartX, StartY)-(iCount + m_iProg2, iLine + m_iProg), m_sLine2
            DoEvents
        Next m_iProg
        Line (StartX, StartY)-(iCount + m_iProg2, iLine + picBox.ScaleHeight), sLine
        With Me
            If Not .Height > lHeight Then .Height = .Height + 20
            If Not .Width > lWidth Then .Width = .Width + 30
            'Sleep 1
        End With

        DoEvents
    Next m_iProg2

    For m_iProg2 = 0 To picBox.ScaleHeight
        Line (StartX, StartY)-(iCount + picBox.ScaleWidth, iLine + m_iProg2), sLine
    Next m_iProg2

End Sub

Private Sub tmrLamer_Timer()

    Laser_Effect Picture1, 400, 350, 0, 0, Me.BackColor
    If Forms > 1 Then
    tmrLamer.Enabled = False
        Unload Me
    End If

End Sub

Private Sub Form_Load()

    On Error Resume Next

    tmrLamer.Enabled = False
    Me.Move (Screen.Width - Width) \ 2, ((Screen.Height - Height) \ 2) - 500
    SetWindowPos Me.hwnd, HWND_TOPMOST, 0, 0, 0, 0, TOPMOST_FLAGS

    On Error GoTo 0

End Sub
