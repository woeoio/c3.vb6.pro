VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form B954Form 
   Caption         =   "B954DataGrid"
   ClientHeight    =   3000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4000
   LinkTopic       =   "Form1"
   ScaleHeight     =   3000
   ScaleWidth      =   4000
   StartUpPosition =   3  'Windows Default
   Begin MSDataGridLib.DataGrid DG 
      Height          =   2500
      Left            =   120
      Top             =   120
      Width           =   3700
      _ExtentX        =   6526
      _ExtentY        =   4409
      _Version        =   393216
      AllowUpdate     =   0   'False
      AllowArrows     =   -1  'True
      BorderStyle     =   0
      HeadLines       =   1
      RowHeight       =   15
      TabAction       =   1
      ColumnCount     =   4
   End
End
Attribute VB_Name = "B954Form"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    Dim rs As ADODB.Recordset
    Dim i As Integer
    Dim c As Long

    Set rs = New ADODB.Recordset
    rs.Fields.Append "F1", adChar, 8, adFldFixed
    rs.Fields.Append "F2", adChar, 8, adFldFixed
    rs.Fields.Append "F3", adChar, 8, adFldFixed
    rs.Fields.Append "F4", adChar, 8, adFldFixed
    rs.Open
    For i = 0 To 20
        rs.AddNew
        rs(0) = CStr(i) & "AA"
        rs(1) = CStr(i) & "BB"
        rs(2) = CStr(i) & "CC"
        rs(3) = CStr(i) & "DD"
    Next i

    Set DG.DataSource = rs

    c = DG.Columns.Count
    Debug.Print "B954-CNT=" & CStr(c)
    Debug.Print "B954-HWND=" & CStr(IIf(DG.hWnd <> 0, 1, 0))
    Debug.Print "B954-RB=" & CStr(DG.RowBookmark(1))
    DG.Bookmark = DG.RowBookmark(DG.RowContaining(15 * 45))
    Debug.Print "B954-TXT=" & DG.Columns(0).Text
    DG.Columns(0).Width = 900
    Debug.Print "B954-W=" & CStr(DG.Columns(0).Width)
    Debug.Print "B954-CAP=" & DG.Columns(0).Caption
    DG.Columns(0).Caption = "H1"
    Debug.Print "B954-CAP2=" & DG.Columns(0).Caption
    Dim sb As Object
    Set sb = DG.SelBookmarks
    Debug.Print "B954-SB0=" & CStr(sb.Count)
    sb.Add 3
    Debug.Print "B954-SB1=" & CStr(sb.Count)
    Debug.Print "B954-SB2=" & CStr(sb(0))
    Debug.Print "B954-DONE"

    Unload Me
End Sub