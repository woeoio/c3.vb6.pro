VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsSupport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' pdUCSupport 同形: WithEvents 持有 pdInputMouse, 把 ClickCustom 再往上一层抬。
' 对应 pdUCSupport.cls:90 (Private WithEvents m_MouseEvents As pdInputMouse)
' 与 :877-879 (m_MouseEvents_ClickCustom ⇒ RaiseEvent ClickCustom)。
Private WithEvents m_MouseEvents As clsMouse

Public Event ClickCustom(ByVal Button As Long)

' pdUCSupport.cls:222-231 + :294-304 同形 (RegisterControl / RequestExtraFunctionality)
Public Sub RegisterControl(ByVal hWnd_Control As Long)
    Set m_MouseEvents = New clsMouse
    m_MouseEvents.AddInputTracker hWnd_Control
End Sub

Private Sub m_MouseEvents_ClickCustom(ByVal Button As Long)
    Debug.Print "B722-SUPPORT-IN"
    RaiseEvent ClickCustom(Button)
    Debug.Print "B722-SUPPORT-OUT"
End Sub