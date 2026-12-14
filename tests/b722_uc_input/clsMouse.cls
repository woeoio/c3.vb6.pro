VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsMouse"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' pdInputMouse 同形: **类**实现 ISubclass, 自己挂子类化器, 收到 WM_LBUTTONUP 后
' RaiseEvent ClickCustom 交给上一层 (pdUCSupport)。
' 对应 pdInputMouse.cls:272-278 (m_hWnd = targetHWnd : VBHacks.StartSubclassing m_hWnd, Me)
' 与 :956-958 (m_MouseMoveCount < 3 ⇒ RaiseEvent MouseUpCustom + ClickCustom)。
Implements ISubclass

Public Event ClickCustom(ByVal Button As Long)

Private m_hWnd As Long

Public Sub AddInputTracker(ByVal targetHWnd As Long)
    m_hWnd = targetHWnd
    ModB722.Attach m_hWnd, Me
End Sub

Private Function ISubclass_WindowMsg(ByVal hWnd As Long, ByVal uiMsg As Long, ByVal wParam As Long, ByVal lParam As Long, ByVal dwRefData As Long) As Long
    If uiMsg = WM_LBUTTONUP Then
        Debug.Print "B722-MOUSE-RAISE"
        RaiseEvent ClickCustom(1)
        Debug.Print "B722-MOUSE-RAISED"
    End If
    ISubclass_WindowMsg = DefSubclassProc(hWnd, uiMsg, wParam, lParam)
End Function