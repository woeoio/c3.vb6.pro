VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "b962 events"
   ClientHeight    =   3195
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   3195
   ScaleWidth      =   4680
   StartUpPosition =   3
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' b962-events: WithEvents + 4 events (IWinHttpRequestEvents)
Dim WithEvents Http As WinHttpRequest

Private Sub Form_Load()
    Set Http = New WinHttpRequest
    Http.Open "GET", "http://127.0.0.1:8768/text", True
    Http.Send
End Sub

Private Sub Http_OnResponseStart(ByVal Status As Long, ByVal ContentType As String)
    Debug.Print "B962EV-START=" & CStr(Status) & "|" & ContentType
End Sub

Private Sub Http_OnResponseDataAvailable(Data() As Byte)
    Debug.Print "B962EV-DATA"
End Sub

Private Sub Http_OnResponseFinished()
    Debug.Print "B962EV-FINISHED=" & CStr(Http.Status) & "|" & Http.ResponseText
    Debug.Print "B962EV-DONE"
    End
End Sub

Private Sub Http_OnError(ByVal ErrorNumber As Long, ByVal ErrorDescription As String)
    Debug.Print "B962EV-ERROR=" & CStr(ErrorNumber) & "|" & ErrorDescription
    Debug.Print "B962EV-DONE"
    End
End Sub