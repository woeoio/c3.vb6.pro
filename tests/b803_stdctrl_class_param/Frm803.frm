VERSION 5.00
Begin VB.Form Frm803 
   Caption         =   "b803 std-ctrl-class-param"
   ClientHeight    =   1980
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   3600
   Begin VB.ListBox List1 
      Height          =   855
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1575
   End
   Begin VB.Label Lab1 
      Caption         =   "pending"
      Height          =   255
      Left            =   120
      TabIndex        =   1
      Top             =   1080
      Width           =   3375
   End
End
Attribute VB_Name = "Frm803"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' 387 靶 (issue #1): callee 形参是**具体标准控件类** (`ByVal b As ListBox`) —— VB6 语义下
' 实参 `List1` 交出的是控件对象引用 (callee 里 `b.hWnd` 命中宿主模型 hwnd 档, 见
' uc_hostmodel_getprop.inc:108), 不是默认属性 `.Text` 的 BSTR。
' 修复前 caller 被解成 `vb6_GetControlText(vb6_hwnd_List1)` 塞进 void* 形参,
' callee 里 `b.hWnd` 打到 BSTR 指针 → trace `ComGetProp "hWnd" not found`
' (CheckBoxCombo demo SetScroll lstListCheckBox 一路)。
'
' 修形: cgen_expr_call_arg_emit.inc:60 的对象槽判据补一条 —— callee 形参
' typeRefName 落在标准控件类名 (Listbox/Combobox/Textbox/...) 也当对象槽
' 走 suppressDefaultProp_ → 唯一出口 ctrlObjectRefExpr 交真控件 HWND。
Private Sub TakeLB(ByVal b As ListBox)
    If b.hWnd <> 0 Then Lab1.Caption = "B803-HW-OK"
End Sub

Private Sub Form_Load()
    List1.AddItem "Alpha"
    List1.AddItem "Beta"
    List1.AddItem "Gamma"
    Call TakeLB(List1)
    Unload Me
End Sub
