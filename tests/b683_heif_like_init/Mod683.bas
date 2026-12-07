Attribute VB_Name = "Mod683"
Option Explicit

' 账 §56.69 夹具: PhotoDemon Plugin_heif 初始化那一形 ——
'   Declare ... As <UDT> + `On Error GoTo` + 库不存在。
' 冒烟 47761246727 崩在 vb6_dy_PDHelper_win32_PD_heif_init+0xA9 (av read 0x0),
' 由 pdStatusBar 那条链修好后浮出来的下一类。
Private Type heif_error
    heif_error_code As Long
    heif_suberror_code As Long
    pCharMessage As Long
End Type

Private Declare Function PD_heif_init Lib "PDHelper_win32" () As heif_error

Private m_LibAvailable As Boolean

Private Function InitializeEngine() As Long
    Dim initError As heif_error
    On Error GoTo Failed
    initError = PD_heif_init()
    m_LibAvailable = (initError.heif_error_code = 0)
    InitializeEngine = -CLng(m_LibAvailable)
    Exit Function
Failed:
    m_LibAvailable = False
    InitializeEngine = 0
End Function

Sub Main()
    Debug.Print "B683-INIT=" & CStr(InitializeEngine())
    Debug.Print "B683-LIB=" & CStr(m_LibAvailable)
    Debug.Print "B683-DONE"
End Sub
