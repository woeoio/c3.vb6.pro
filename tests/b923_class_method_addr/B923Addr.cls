VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "B923Addr"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Declare Function CallWindowProcA Lib "user32" (ByVal lpPrevWndFunc As Long, ByVal hWnd As Long, ByVal Msg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long

Public Function Calc(ByVal a As Long, ByVal b As Long) As Long
    Calc = a + b
End Function
Attribute Calc.VB_MemberFlags = "40"

Private Property Get pvAddressOfCalc() As B923Addr
    Set pvAddressOfCalc = Me
End Property

Public Function InvokeViaThunk() As Long
    Dim pfn As Long
    Dim outv As Long
    pfn = pvAddressOfCalc.Calc(0, 0)
    outv = 0
    CallWindowProcA pfn, ObjPtr(Me), 2, 3, VarPtr(outv)
    InvokeViaThunk = outv
End Function