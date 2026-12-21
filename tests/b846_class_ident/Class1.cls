VERSION 5.00
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior = 0   'vbNone
  MTSTransactionMode = 0   'NotAnMTSObject
END
Attribute VB_Name = "Class1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_sClass As String

' b846: `Class` used as a member/param/variable name (KafraDesk cWindow.cls pattern).
Public Property Get Class() As String
  Class = m_sClass
End Property

Public Property Let Class(ByVal v As String)
  m_sClass = v
End Property

Public Function Pick(Optional ByVal Class As String = "D") As String
  Dim ClassLocal As String
  ClassLocal = Class
  Select Case ClassLocal
    Case "D": Pick = "default"
    Case "E": Pick = "e"
    Case Else: Pick = ClassLocal
  End Select
End Function
