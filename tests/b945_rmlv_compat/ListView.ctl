VERSION 5.00
Begin VB.UserControl ListView 
   ClientHeight    =   600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1200
End
Attribute VB_Name = "ListView"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Function AddColumn(Optional ByVal strKey As String = "", Optional ByVal strText As String = "", Optional ByVal lngAlign As Long = 0) As Long
    AddColumn = 0
End Function

Public Function AddItem(Optional ByVal InsertAt As Long = -1, Optional ByVal strText As String = "") As Long
    AddItem = 0
End Function

Public Sub RemoveItem(ByVal Index As Long)
End Sub

Public Sub RemoveColumn(Index)
End Sub