VERSION 5.00
Begin VB.UserControl MyImageList 
   ClientHeight    =   300
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   300
End
Attribute VB_Name = "MyImageList"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Regression fixture (账 #305 第四百六刀): a project-internal UserControl whose CLASS NAME contains
' "ImageList" is classified FrmControlType::ImageList (frm_parser_util.cpp:182), so emitControlHandleDecls
' declares its slot as vb6_com_<name> (cgen_form.cpp:172) and emitUserControlChild creates it into that
' vb6_com_ slot (cgen_form_frame_menu.inc:112). But childHwndRead (frame_menu:18) returned vb6_hwnd_<name>
' for EVERY control, so the auto-emitted vb6_HostObj_Register / parentHwnd / designer-style-state-font props
' for a *nested-in-container* ImageList-typed UC pointed at the undeclared vb6_hwnd_<name> -> C2065.
' This mirrors McListBox Hybrid: McImageList1 (a ListBox.McImageList UC) nested inside Frame1/SSTab.
Private m_State As Long

Public Property Get State() As Long
    State = m_State
End Property

Public Property Let State(ByVal v As Long)
    m_State = v
End Property

Private Sub UserControl_Initialize()
    m_State = 1
    Debug.Print "B406-INIT=1"
End Sub
