VERSION 5.00
Begin VB.Form VisIif 
   Caption         =   "VisIif"
   ClientHeight    =   2400
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4800
   ScaleHeight     =   2400
   ScaleMode       =   1  'Twips
   ScaleWidth      =   4800
   Begin VB.CheckBox chkAllDayEvent 
      Caption         =   "All day"
      Height          =   255
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1215
   End
   Begin VB.Label lblEndTime 
      Caption         =   "End"
      Height          =   255
      Left            =   120
      TabIndex        =   1
      Top             =   480
      Width           =   1215
   End
End
Attribute VB_Name = "VisIif"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' 账 (Outlook2013 frmProperties.frm:253): Boolean 档控件属性写的右值是 IIf
' (`cmbEndTime.Visible = IIf(chkAllDayEvent.Value = 1, False, True)`)。IIf 两支
' 含 Boolean 时按 VB6 口径交「被选中那支自己的子类型」⇒ 发 vb6_IIfVariant
' (整只 vb6_VARIANT)。Visible 的 setter 形参是 int, 裸递 VARIANT = C2440;
' 必须先过 vb6_VariantToBool (VB6 的 Variant→Boolean 隐式转换)。
Private Sub chkAllDayEvent_Click()
    lblEndTime.Visible = IIf(chkAllDayEvent.Value = 1, False, True)
End Sub
