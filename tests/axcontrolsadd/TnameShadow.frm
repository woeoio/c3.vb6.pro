VERSION 5.00
Begin VB.Form TnameShadow 
   Caption         =   "TnameShadow"
   ClientHeight    =   3000
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   6000
   LinkTopic       =   "Form1"
   ScaleHeight     =   3000
   ScaleWidth      =   6000
   Begin NewTabCtl.NewTab Tab1 
      Height          =   2000
      Left            =   120
      Top             =   120
      Width           =   5000
   End
End
Attribute VB_Name = "TnameShadow"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
' 账 (Outlook2013 启动崩溃): 控件类型名 `<库>.<CoClass>` 的短名被**工程内同名
' Public 成员**遮蔽时的回归夹具。
'
' 真工程: frmInbox 的 `Begin XtremeCalendarControl.CalendarControl wndCalendarControl`
' 与 frmTimeZone 的 `Property Get CalendarControl()` 撞名 ⇒ 旧 lookupDotted 第二跳
' 命中那枚 Property(不是 ComClass) ⇒
'   ① 控件不创建, vb6_hwnd_wndCalendarControl 恒 NULL,
'      frmPaneCalendar 的 `DatePicker.AttachToCalendar frmInbox.wndCalendarControl`
'      把 NULL 交给 OCX → 0xC0000005 (av read 0x0);
'   ② 成员认不出是方法, `wndCalendarControl.SetDataProvider s` 误发成
'      "取属性 + Item" → 运行期 449.
' 本夹具用仓库内自带的 NewTab01.ocx (NewTabCtl.NewTab) + ShadowNames.bas 的同名
' Public Property 复现同一遮蔽, 由 run_tests.ps1 的 Test-CodegenNote 钉住发码形状.

Private Sub Form_Load()
    ' 有实参的方法语句: 旧实现发 vb6_ComCallObject(vb6_ComGetObjectProp(..., L"ControlSetTab"), ...)
    ' 新实现必须是 vb6_ComCall(vb6_hwnd_Tab1, L"ControlSetTab", ...).
    Tab1.ControlSetTab 0, 1
End Sub
