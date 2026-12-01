VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "B317Cls"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Cut 305 follow-up (11.287): ByRef LongPtr property Let.
' Shape taken from cTaskDialog.cls:1559/1587
'   Property Let ParenthWnd(hWnd As LongPtr)  -> uTDC.hWndParent = hWnd
'   Property Let IconMain(lIcon As LongPtr)   -> m_Icon = lIcon
' The C signature is (me, intptr_t* v) because VB6 defaults to ByRef, so the
' call site must hand over an addressable temporary, not the value itself.

Private m_Ptr As LongPtr
Private m_Hwnd As LongPtr
Private m_N As Long

Public Property Let Ptr(ByRef v As LongPtr)
    m_Ptr = v
End Property

Public Property Get Ptr() As LongPtr
    Ptr = m_Ptr
End Property

Public Property Let HwndVal(ByRef v As LongPtr)
    m_Hwnd = v
End Property

Public Property Get HwndVal() As LongPtr
    HwndVal = m_Hwnd
End Property

Public Property Let N(ByRef v As Long)
    m_N = v
End Property

Public Property Get N() As Long
    N = m_N
End Property

Public Function EchoPtr(ByRef v As LongPtr) As LongPtr
    EchoPtr = v
End Function
