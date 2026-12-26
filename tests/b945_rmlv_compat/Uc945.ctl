VERSION 5.00
Begin VB.UserControl Uc945 
   ClientHeight    =   600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1200
End
Attribute VB_Name = "Uc945"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Event Action(ByVal Button As Integer, _
                    ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)

Public Sub TriggerUp()
    RaiseEvent Action(3, 4, 1.5, 2.5)
End Sub