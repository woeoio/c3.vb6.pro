VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "WshUrlShortcut"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'=====================================================================
' WSHOMNative - WshUrlShortcut 对象（原生实现，PublicNotCreatable）
' .url 快捷方式 = 纯文本 INI（[InternetShortcut] URL=...），直接文件读写。
'=====================================================================
Option Explicit

Private mPath As String
Private mURL As String

Friend Sub SetLnkPath(ByVal path As String)
    mPath = path
    Dim fno As Integer, s As String, p As Long
    On Error Resume Next
    fno = FreeFile
    Open path For Input Access Read As #fno
    If Err.Number = 0 Then
        Do While Not EOF(fno)
            Line Input #fno, s
            If StrComp(Left(Trim(s), 4), "URL=", vbTextCompare) = 0 Then
                mURL = Mid(Trim(s), 5)
                Exit Do
            End If
        Loop
        Close #fno
    Else
        Err.Clear
    End If
End Sub

Public Property Get FullName() As String
    FullName = mPath
End Property

Public Property Get TargetPath() As String
    TargetPath = mURL
End Property

Public Property Let TargetPath(ByVal RHS As String)
    mURL = RHS
End Property

Public Sub Save()
    If Len(mURL) = 0 Then
        Err.Raise wshErr_Invalid, "WshUrlShortcut.Save", "TargetPath(URL) 为空，无法保存"
    End If
    Dim fno As Integer
    fno = FreeFile
    Open mPath For Output Access Write As #fno
    Print #fno, "[InternetShortcut]"
    Print #fno, "URL=" & mURL
    Close #fno
End Sub
