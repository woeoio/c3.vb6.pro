VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "WshRemoteError"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'=====================================================================
' WSHOMNative - WshRemoteError 对象（原生实现，PublicNotCreatable）
' 由 WshRemote.Error 获得。原生模式下仅携带启动失败描述；
' 脚本级行号/列号信息需要真实脚本引擎，不适用（见 README）。
'=====================================================================
Option Explicit

Private mDesc As String
Private mLine As Long
Private mChar As Long
Private mLineText As String
Private mSourceText As String

Friend Sub SetInfo(ByVal desc As String, ByVal line As Long, ByVal ch As Long, _
                   ByVal lineText As String, ByVal sourceText As String)
    mDesc = desc
    mLine = line
    mChar = ch
    mLineText = lineText
    mSourceText = sourceText
End Sub

Public Property Get Description() As String
    Description = mDesc
End Property

Public Property Get LineNum() As Long   ' VB6 reserved word: Line -> LineNum
    LineNum = mLine
End Property

Public Property Get Character() As Long
    Character = mChar
End Property

Public Property Get LineText() As String
    LineText = mLineText
End Property

Public Property Get SourceText() As String
    SourceText = mSourceText
End Property
