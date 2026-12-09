VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsHook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' PD 的实现者是**类** (pdUCSupport / pdInputMouse), 不是窗体 —— 与 b690 的差别 (甲)。
Implements ISubclass

Private m_Tag As Long

Public Sub SetTag(ByVal t As Long)
    m_Tag = t
End Sub

Private Function ISubclass_WindowMsg(ByVal hWnd As Long, ByVal uiMsg As Long, ByVal wParam As Long, ByVal lParam As Long, ByVal dwRefData As Long) As Long
    If uiMsg = WM_LBUTTONDOWN Or uiMsg = WM_LBUTTONUP Then
        Debug.Print "B722-HOOK-IN tag=" & m_Tag & " msg=" & uiMsg
    End If
    If uiMsg = WM_LBUTTONUP Then
        If m_Tag = 1 Then g_FormHits = g_FormHits + 1
        If m_Tag = 2 Then g_UcHits = g_UcHits + 1
        If m_Tag = 3 Then g_RealHits = g_RealHits + 1
    End If
    ISubclass_WindowMsg = DefSubclassProc(hWnd, uiMsg, wParam, lParam)
    If uiMsg = WM_LBUTTONDOWN Or uiMsg = WM_LBUTTONUP Then
        Debug.Print "B722-HOOK-OUT tag=" & m_Tag
    End If
End Function