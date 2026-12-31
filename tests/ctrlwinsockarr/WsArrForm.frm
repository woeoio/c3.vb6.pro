VERSION 5.00
Begin VB.Form WsArrForm 
   Caption         =   "WsArrForm"
   ClientHeight    =   2400
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4800
   LinkTopic       =   "Form1"
   ScaleHeight     =   2400
   ScaleWidth      =   4800
   StartUpPosition =   3  'Windows Default
   Begin MSWinsockLib.Winsock wsL 
      Left            =   120
      Top             =   120
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   393216
   End
   Begin MSWinsockLib.Winsock wsA 
      Index           =   0
      Left            =   120
      Top             =   720
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   393216
   End
End
Attribute VB_Name = "WsArrForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' Control-array Winsock regression: Load wsA(1..2), Connect host/port args,
' Connect with omitted host (stored RemoteHost), async Connect/Error events with Index.
Private gConn(0 To 2) As Long
Private gPort As Long
Private gErrCnt As Long

Private Sub Form_Load()
    On Error GoTo EH
    Debug.Print "WSA-LOCALIP=" & (Len(wsL.LocalIP) > 0 And wsL.LocalIP <> "0.0.0.0")
    wsL.Bind 0
    wsL.Listen
    gPort = wsL.LocalPort
    Load wsA(1)
    Load wsA(2)
    wsA(1).Connect "127.0.0.1", gPort
    Exit Sub
EH:
    Debug.Print "WSA-ERR=" & Err.Number
    Unload Me
End Sub

Private Sub wsA_Connect(Index As Integer)
    gConn(Index) = gConn(Index) + 1
    Debug.Print "WSA-CONNECT=" & Index & "/" & gConn(Index)
    If Index = 1 And gConn(1) = 1 Then
        wsA(1).Close
        wsA(1).Connect , gPort
    ElseIf Index = 1 And gConn(1) = 2 Then
        wsA(1).Close
        wsA(2).Connect "127.0.0.1", gPort
    ElseIf Index = 2 Then
        wsA(2).Close
        wsL.Close
        Debug.Print "WSA-DONE"
        Unload Me
    End If
End Sub

Private Sub wsA_Error(Index As Integer, ByVal Number As Integer, Description As String, ByVal Scode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, CancelDisplay As Boolean)
    gErrCnt = gErrCnt + 1
    Debug.Print "WSA-ERROR=" & Index & ":" & Number
    If gErrCnt >= 2 Then Unload Me
End Sub
