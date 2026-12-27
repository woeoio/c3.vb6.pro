VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.UserControl B955Uc 
   ClientHeight    =   3000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4000
   Begin VB.PictureBox picMark 
      Height          =   450
      Left            =   120
      Top             =   120
      Width           =   1500
   End
   Begin MSDataGridLib.DataGrid dgGrid 
      Height          =   1800
      Left            =   120
      Top             =   700
      Width           =   3700
      _ExtentX        =   6526
      _ExtentY        =   3175
      _Version        =   393216
      AllowUpdate     =   0   'False
      AllowArrows     =   -1  'True
      BorderStyle     =   0
      HeadLines       =   1
      RowHeight       =   15
      TabAction       =   1
      ColumnCount     =   2
   End
End
Attribute VB_Name = "B955Uc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mPaintCount As Long
Private mMoveCount As Long

Private Sub picMark_Paint()
    mPaintCount = mPaintCount + 1
End Sub

Private Sub dgGrid_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    Dim r As Long
    mMoveCount = mMoveCount + 1
    r = dgGrid.RowContaining(y)
    If r < 0 Then Exit Sub
    If dgGrid.ColContaining(x) < 0 Then Exit Sub
    Do While dgGrid.SelBookmarks.Count > 0
        dgGrid.SelBookmarks.Remove 0
    Loop
    dgGrid.SelBookmarks.Add dgGrid.RowBookmark(r)
End Sub

Public Sub RunTest()
    Dim rs As ADODB.Recordset
    Dim i As Integer
    Dim b1 As Long
    Dim b2 As Long

    If mPaintCount > 0 Then
        Debug.Print "B955-PAINT=1"
    Else
        Debug.Print "B955-PAINT=0"
    End If

    Set rs = New ADODB.Recordset
    rs.Fields.Append "F1", adChar, 8, adFldFixed
    rs.Fields.Append "F2", adChar, 8, adFldFixed
    rs.Open
    For i = 0 To 9
        rs.AddNew
        rs(0) = CStr(i) & "AA"
        rs(1) = CStr(i) & "BB"
    Next i
    Set dgGrid.DataSource = rs
    DoEvents

    Debug.Print "B955-SB0=" & CStr(dgGrid.SelBookmarks.Count)
    SendMessage dgGrid.hWnd, &H200, 0, CLngPtr((40 * 65536) + 20)
    DoEvents
    Debug.Print "B955-MOVE1=" & CStr(mMoveCount)
    Debug.Print "B955-SB1=" & CStr(dgGrid.SelBookmarks.Count)
    b1 = CLng(dgGrid.SelBookmarks(0))
    Debug.Print "B955-BM1-VALID=" & CStr(IIf(b1 >= 1, 1, 0))

    SendMessage dgGrid.hWnd, &H200, 0, CLngPtr((80 * 65536) + 20)
    DoEvents
    Debug.Print "B955-MOVE2=" & CStr(mMoveCount)
    Debug.Print "B955-SB2=" & CStr(dgGrid.SelBookmarks.Count)
    b2 = CLng(dgGrid.SelBookmarks(0))
    Debug.Print "B955-BM-DIFF=" & CStr(IIf(b1 <> b2, 1, 0))

    Set dgGrid.DataSource = Nothing
    Set rs = Nothing
End Sub