Attribute VB_Name = "modMain"
'==========================================
'=        CheckBoxCombo 1.4.1 Demo        =
'==========================================
'=  Developer: P. G. B. Prasanna          =
'=  (A Software Developer from Sri Lanka) =
'=  E-mail: pgbsoft@gmail.com             =
'==========================================

Option Explicit

Private Declare Function InitCommonControlsEx _
    Lib "comctl32.dll" _
        (iccex As tagInitCommonControlsEx) As Boolean
    
Private Const ICC_USEREX_CLASSES = &H200

Private Type tagInitCommonControlsEx
    lngSize As Long: lngICC As Long
End Type

Private Declare Function LoadLibrary Lib "kernel32" Alias "LoadLibraryW" _
    (ByVal lpLibFileName As Long) As Long
    
Private Declare Function FreeLibrary Lib "kernel32" _
    (ByVal hLibModule As Long) As Long
    
Public m_hMod As Long

Sub Main()

    If App.LogMode = 0 Then MsgBox "Please make the EXE and try or use the Demo Executable provided for the maximum output of this demo application." & vbCrLf & vbCrLf & _
    "[Some visual features and optimizations of the control may not be applied in VB6 IDE.]"
    
    frmCheckBoxComboDemo.Show
    
End Sub

'Prepair the controls to get the modern visual styles.
Public Sub InitializeStyles()

    On Local Error GoTo Err
    
    Dim iccex As tagInitCommonControlsEx
    
    m_hMod = LoadLibrary(StrPtr("shell32.dll"))
    
        With iccex
          .lngSize = LenB(iccex)
          .lngICC = ICC_USEREX_CLASSES
        End With
    InitCommonControlsEx iccex
    Exit Sub
    
Err:
    
End Sub

Public Sub TerminateStyles()
    If m_hMod <> 0 Then FreeLibrary m_hMod
End Sub
