Attribute VB_Name = "Module1"
Option Explicit

' 链接期收口（PD x86 全量构建：LNK1104 lcms2.lib）：针对三方 DLL 的 Declare **从未被调用**。
' VB6 对 Declare 是首次调用才 LoadLibrary —— 声明本身无害，工程照常编译、链接。
' 修前：发码对每条 Declare 盲拼 `#pragma comment(lib, "<Lib>.lib")`，库不在链接搜索
' 路径上时链接器在符号解析**之前**就停（LNK1104）。
' 两条分别钉裸名与带 .dll 后缀（去后缀后同一个链接库名）。
Private Declare Function zzNoSuchDllFn Lib "zzNoSuchDll" (ByVal x As Long) As Long
Private Declare Sub zzNoSuchDllSub Lib "zzNoSuchDll.dll" (ByVal p As Long)

Sub Main()
    Debug.Print "B672-DONE"
End Sub
