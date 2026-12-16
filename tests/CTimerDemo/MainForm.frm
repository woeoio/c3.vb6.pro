VERSION 5.00
Begin VB.Form MainForm 
   Caption         =   "CTimer Demo"
   ClientHeight    =   2490
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   3975
   LinkTopic       =   "Form1"
   ScaleHeight     =   2490
   ScaleWidth      =   3975
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command4 
      Caption         =   "Terminate CTimer B"
      Height          =   495
      Left            =   2040
      TabIndex        =   3
      Top             =   840
      Width           =   1695
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Terminate CTimer A"
      Height          =   495
      Left            =   240
      TabIndex        =   1
      Top             =   840
      Width           =   1695
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Create CTimer B"
      Height          =   495
      Left            =   2040
      TabIndex        =   2
      Top             =   240
      Width           =   1695
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Create CTimer A"
      Height          =   495
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   1695
   End
   Begin VB.Label Label2 
      BorderStyle     =   1  'Fixed Single
      Caption         =   "CTimerB:"
      Height          =   375
      Left            =   240
      TabIndex        =   5
      Top             =   1920
      Width           =   3495
   End
   Begin VB.Label Label1 
      BorderStyle     =   1  'Fixed Single
      Caption         =   "CTimerA:"
      Height          =   375
      Left            =   240
      TabIndex        =   4
      Top             =   1440
      Width           =   3495
   End
End
Attribute VB_Name = "MainForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Implements ITimer
Private CTimerA As CTimer
Private CTimerB As CTimer

Private Sub Form_Load()
Set CTimerA = New CTimer
Set CTimerB = New CTimer
CTimerA.Interval = 1000
CTimerB.Interval = 100
End Sub

Private Sub Command1_Click()
If CTimerA.ID <> 0 Then CTimerA.Terminate
CTimerA.Create Me, "A"
End Sub

Private Sub Command2_Click()
If CTimerA.ID <> 0 Then CTimerA.Terminate
End Sub

Private Sub Command3_Click()
If CTimerB.ID <> 0 Then CTimerB.Terminate
CTimerB.Create Me, "B"
VBA.MsgBox "Also during a MsgBox the timer event is fired." & vbLf & "The timer event of a VB.Timer or an event driven CTimer would be frozen. (only issue in IDE)", vbInformation + vbOKOnly
End Sub

Private Sub Command4_Click()
If CTimerB.ID <> 0 Then CTimerB.Terminate
End Sub

Private Sub ITimer_Timer(ByVal Key As String, ByVal ElapsedTime As Currency)
Select Case Key
    Case "A"
        Label1.Caption = "CTimerA: " & CStr(ElapsedTime)
    Case "B"
        Label2.Caption = "CTimerB: " & CStr(ElapsedTime)
End Select
End Sub
