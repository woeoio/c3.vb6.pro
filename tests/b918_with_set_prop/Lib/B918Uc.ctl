VERSION 5.00
Begin VB.UserControl B918Uc 
   ClientHeight    =   600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   600
   InvisibleAtRuntime=   -1
End
Attribute VB_Name = "B918Uc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_Icon As Object
Public Property Get Icon() As Object: Set Icon = m_Icon: End Property
Public Property Set Icon(ByRef NewIcon As Object): Set m_Icon = NewIcon: End Property

Public Function ProbeHwndOk() As Boolean
    Dim s As String
    s = CStr(hWnd)
    ProbeHwndOk = (Len(s) > 0 And s = CStr(CLng(s)))
End Function
