VERSION 5.00
Begin VB.UserControl Uc408 
   ClientHeight    =   800
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1200
End
Attribute VB_Name = "Uc408"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Regression fixture (账 #305 第四百八刀 / 簇D2-Line/PaintPicture): 工程内 UserControl 的自身代码里
' 裸写画布动词 (无 Me. 限定, VB6 即"画在控件自窗")。Form 侧由 member_form_builtin 的
' `selfFormObj373 && isFormModule_` 块接住; UC 是 isDesignerModule_, 该闸挡在外面 → 裸
' Line/PaintPicture 掉到 ident_symbol 末尾"裸标识符"兜底, 发成 C 里不存在的 Line()/PaintPicture()
' → x86 LNK2019 (_Line / _PaintPicture)。修后 (ident_symbol 给设计器裸画布动词补 COM 标记,
' 接收者 vb6_UserControl_hWnd; withm 绘图闸 + com_bind PaintPicture 闸认这个接收者) →
' vb6_Form_Line / vb6_FormPaintPictureAt。
Private mPic As StdPicture

Public Sub DrawIt()
    Line (1, 1)-(20, 20)
    Line (2, 2)-(30, 30), RGB(255, 0, 0), B
    Debug.Print "B408-LINE=1"
    PaintPicture mPic, 5, 5, 10, 10
    Debug.Print "B408-PP=1"
End Sub

Private Sub UserControl_Initialize()
    DrawIt
End Sub
