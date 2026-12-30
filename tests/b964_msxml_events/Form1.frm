VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "b964 msxml events"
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

' b964: DOMDocument WithEvents (XMLDOMDocumentEvents via IConnectionPointContainer)
Dim WithEvents xm As MSXML2.DOMDocument

Private Sub Form_Load()
    Set xm = New MSXML2.DOMDocument
    xm.async = True
    xm.loadXML "<r><v>1</v></r>"
    Debug.Print "B964-AFTER-LOADXML=" & CStr(xm.readyState)
    xm.load "http://127.0.0.1:8771/xml"
    Debug.Print "B964-AFTER-LOAD=" & CStr(xm.readyState) & "|" & xm.documentElement.nodeName
    Debug.Print "B964-DONE"
    End
End Sub

Private Sub xm_onreadystatechange()
    Debug.Print "B964-RS=" & CStr(xm.readyState)
End Sub

Private Sub xm_ondataavailable()
    Debug.Print "B964-DATA"
End Sub