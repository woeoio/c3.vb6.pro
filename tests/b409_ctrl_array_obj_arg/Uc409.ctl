VERSION 5.00
Begin VB.UserControl Uc409 
   ClientHeight    =   600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1200
   Begin VB.PictureBox Panel 
      Height          =   540
      Left            =   0
      Top             =   0
      Width           =   1100
      Begin VB.TextBox TxtShow 
         Height          =   285
         Index           =   0
         Left            =   120
         TabIndex        =   0
         Text            =   "hello world"
         Top             =   120
         Width           =   900
      End
   End
End
Attribute VB_Name = "Uc409"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Event MouseMove(EditIndex As Integer, X As Single, Y As Single, MoveDownText As String)

Private Sub TxtShow_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    RaiseEvent MouseMove(Index, X, Y, GetWordFull(TxtShow(Index), 8))
End Sub

' Regression fixture: passing a control-array element (`TxtShow(Index)`) to a
' formal declared as a standard control class (`txt As TextBox`, default ByRef)
' must pass the control handle, not fold the element's default `.Text` property
' into a Variant. API_Bible MyMultiTextBox.GetWord(TxtShow(Index), pos) used
' to receive a VARIANT* in a void** slot and crashed on MouseMove hover.
Private Function GetWord(txt As TextBox, pos As Integer) As String
    GetWord = Mid$(txt.Text, pos + 1, 5)
End Function

Private Function IsDelimiter(ByVal Char As Byte) As Boolean
    Dim s As String
    s = Chr$(Char)
    IsDelimiter = False
    Select Case s
        Case " ", ",", vbCr, vbLf, vbCrLf, "(", ")", Chr$(34)
            IsDelimiter = True
    End Select
End Function

Private Function GetWordFull(txt As TextBox, pos As Integer) As String
    On Error Resume Next
    Dim bArr() As Byte, pos1 As Integer, pos2 As Integer, I As Integer
    bArr = StrConv(txt.Text, vbFromUnicode)
    pos1 = 0
    pos2 = UBound(bArr)
    For I = pos - 1 To 0 Step -1
        If IsDelimiter(bArr(I)) Then
            pos1 = I + 1
            Exit For
        End If
    Next
    For I = pos To UBound(bArr)
        If IsDelimiter(bArr(I)) Then
            pos2 = I - 1
            Exit For
        End If
    Next
    If pos2 > pos1 Then
        Dim bArr2() As Byte
        ReDim bArr2(pos2 - pos1) As Byte
        For I = pos1 To pos2
            bArr2(I - pos1) = bArr(I)
        Next
        GetWordFull = StrConv(bArr2, vbUnicode)
    Else
        GetWordFull = ""
    End If
End Function

Public Function TestGet() As String
    TxtShow(0).Text = "hello world"
    TestGet = GetWord(TxtShow(0), 6)
End Function

Public Function TestGetFull() As String
    TxtShow(0).Text = "hello world foo"
    TestGetFull = GetWordFull(TxtShow(0), 8)
End Function

Public Sub TriggerMove()
    TxtShow(0).Text = "hello world foo"
    RaiseEvent MouseMove(0, 1, 2, GetWordFull(TxtShow(0), 8))
End Sub