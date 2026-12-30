VERSION 5.00
Object = "*\ADGridCombo.vbp"
Begin VB.Form Form1 
   Caption         =   "网格下拉框控件示例 (DGridCombo)"
   ClientHeight    =   4575
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4155
   Icon            =   "frmTestDGC.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   4575
   ScaleWidth      =   4155
   StartUpPosition =   3  '窗口缺省
   Begin DGridCombo.GridCombo GridCombo1 
      Height          =   360
      Left            =   150
      TabIndex        =   0
      Top             =   525
      Width           =   3780
      _extentx        =   6668
      _extenty        =   635
      borderstyle     =   1
   End
   Begin VB.Image Image1 
      Height          =   900
      Left            =   360
      Picture         =   "frmTestDGC.frx":038A
      Top             =   3600
      Width           =   3600
   End
   Begin VB.Label Label1 
      Caption         =   "请选择数据："
      Height          =   225
      Left            =   120
      TabIndex        =   1
      Top             =   210
      Width           =   1770
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'****************************************************************************
'人人为我，我为人人
'枕善居汉化收藏整理
'发布日期：07/06/18   更新
'描    述：网格下拉框控件示例 (DGridCombo)
'网    站：http://www.Mndsoft.com/  (VB6源码博客)
'网    站：http://www.VbDnet.com/   (VB.NET源码博客,主要基于.NET2005)
'e-mail  ：Mndsoft@163.com
'e-mail  ：Mndsoft@126.com
'OICQ    ：88382850
'          如果您有新的好的代码别忘记给枕善居哦!
'****************************************************************************
Private Sub GridCombo1_DropDown()
    Dim Rs As ADODB.Recordset, i As Integer
    If GridCombo1.ListCount <= 0 Then
        Set Rs = New ADODB.Recordset
        Rs.Fields.Append "字段1", adChar, 4, adFldFixed
        Rs.Fields.Append "字段2", adChar, 4, adFldFixed
        Rs.Fields.Append "字段3", adChar, 4, adFldFixed
        Rs.Fields.Append "字段4", adChar, 4, adFldFixed
        Rs.Fields.Append "字段5", adChar, 4, adFldFixed
        Rs.Fields.Append "字段6", adChar, 4, adFldFixed
        Rs.Open
        For i = 0 To 20
            Rs.AddNew
            Rs(0) = CStr(i) & "AA"
            Rs(1) = CStr(i) & "BB"
            Rs(2) = CStr(i) & "CC"
            Rs(3) = CStr(i) & "DD"
            Rs(4) = CStr(i) & "EE"
            Rs(5) = CStr(i) & "FF"
        Next i
        Set GridCombo1.RowSource = Rs
        Set Rs = Nothing
        
    End If

End Sub
