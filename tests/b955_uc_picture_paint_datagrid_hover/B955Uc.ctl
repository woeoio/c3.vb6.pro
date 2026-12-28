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
    For i = 0 To 19
        rs.AddNew
        rs(0) = CStr(i) & "AA"
        rs(1) = CStr(i) & "BB"
    Next i
    Set dgGrid.DataSource = rs
    DoEvents

    ' b958: 网格几何与鼠标事件坐标必须同用真实 DPI（120 DPI 下 1px=12 缇），
    ' 否则 RowHeight=225 缇画成 15px 而行命中按 225/12≈19px，hover 黑行错位 1~2 行。
    Dim tpp As Long
    Dim rowPx As Long
    Dim expRow As Long
    Dim b3 As Long
    tpp = CLng(Screen.TwipsPerPixelY)
    rowPx = Int(CLng(dgGrid.RowHeight) / tpp + 0.5)
    expRow = (75 - rowPx) \ rowPx
    Debug.Print "B955-ROW-DPI=" & CStr(IIf(dgGrid.RowContaining(75 * tpp) = expRow And expRow >= 0, 1, 0))
    Debug.Print "B955-SCROLLSTYLE=" & CStr(IIf((GetWindowLong(dgGrid.hWnd, -16) And &H200000) <> 0, 1, 0))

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

    ' b957: hover 移动时 Remove 0 + Add 同一书签只能失效该行条带，不能整表刷白。
    Dim rcUpd As RECT955
    Dim upd As Long
    SendMessage dgGrid.hWnd, &H200, 0, CLngPtr((80 * 65536) + 20)
    upd = GetUpdateRect(dgGrid.hWnd, rcUpd, 0)
    Debug.Print "B955-HOVER-INVALID=" & CStr(IIf(upd <> 0 And (rcUpd.Right - rcUpd.Left) > 100 And (rcUpd.Bottom - rcUpd.Top) > 0 And (rcUpd.Bottom - rcUpd.Top) <= 40, 1, 0))
    Debug.Print "B955-ROW-PX=" & CStr(IIf((rcUpd.Bottom - rcUpd.Top) = rowPx, 1, 0))
    DoEvents

    ' b956: 设计面 DataGrid 不得在 WM_LBUTTON* 自动 SetCapture/ReleaseCapture，
    ' 否则 ComBoxGrid 下拉的 SetCapture 会在松手时被清掉并触发 HideDropDown。
    Call SetCapture(dgGrid.hWnd)
    SendMessage dgGrid.hWnd, &H202, 0, CLngPtr((20 * 65536) + 20)
    DoEvents
    Debug.Print "B955-CAPTURE=" & CStr(IIf(GetCapture() = dgGrid.hWnd, 1, 0))
    Call ReleaseCapture()

    ' b958: 滚轮/滚动条下滚 topRow 后，RowContaining 必须返回绝对行号（加 topRow），
    ' 否则 hover 书签落回顶部不可见行，黑行高亮失效。
    SendMessage dgGrid.hWnd, &H115, 1, 0
    SendMessage dgGrid.hWnd, &H115, 1, 0
    SendMessage dgGrid.hWnd, &H115, 1, 0
    DoEvents
    SendMessage dgGrid.hWnd, &H200, 0, CLngPtr((40 * 65536) + 20)
    DoEvents
    b3 = CLng(dgGrid.SelBookmarks(0))
    Debug.Print "B955-SCROLL-HOVER=" & CStr(IIf(b3 = b1 + 3, 1, 0))

    ' b959: 真实拖动滚动条走 SB_THUMBTRACK/SB_THUMBPOSITION，topRow 必须跟到拇指位置。
    SendMessage dgGrid.hWnd, &H115, CLngPtr((7 * 65536) + 5), 0
    SendMessage dgGrid.hWnd, &H200, 0, CLngPtr((40 * 65536) + 20)
    DoEvents
    b3 = CLng(dgGrid.SelBookmarks(0))
    Debug.Print "B955-THUMBTRACK=" & CStr(IIf(b3 = b1 + 7, 1, 0))
    SendMessage dgGrid.hWnd, &H115, CLngPtr((5 * 65536) + 4), 0
    SendMessage dgGrid.hWnd, &H200, 0, CLngPtr((40 * 65536) + 20)
    DoEvents
    b3 = CLng(dgGrid.SelBookmarks(0))
    Debug.Print "B955-THUMBPOS=" & CStr(IIf(b3 = b1 + 5, 1, 0))

    ' b956: 原生 SetWindowPos(..., 0,0,0,0, SWP_HIDEWINDOW) 把窗口收成 0x0 后
    ' （ComBoxGrid HideDropDown 的真实路径），VB 侧 Width/Height 仍应保持上次赋值，
    ' 否则再次打开 GetRECTForGrid 用 0 尺寸算下拉框，表现为“再点也不弹出来”。
    dgGrid.Width = 4500
    dgGrid.Height = 2400
    Call SetWindowPos(dgGrid.hWnd, 0, 0, 0, 0, 0, &H80)
    DoEvents
    Debug.Print "B955-GEOM-KEEP=" & CStr(dgGrid.Width) & "x" & CStr(dgGrid.Height)

    Set dgGrid.DataSource = Nothing
    Set rs = Nothing
End Sub