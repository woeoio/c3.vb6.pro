Attribute VB_Name = "Module1"
Option Explicit

' 链接期收口 B1：非 SDK 的 DLL 没有导入库，RTL 里也没有它的转发桩 —— 由声明它的模块
' 自己给 vb6_dy_<库名>_<导出名> 一份惰性转发的定义（独立命名空间，不与 RTL 的 vb6_di_* 相撞）。
' VB6 对 Declare 是**首次调用**才 LoadLibrary。
'
' 成功路径：绝对路径的 Lib 拼不出可寻址的导入库 ⇒ 走惰性转发；kernel32 一定在。
Private Declare Function zzTick Lib "C:\Windows\System32\kernel32.dll" Alias "GetTickCount" () As Long
Private Declare Sub zzSleep Lib "C:\Windows\System32\kernel32.dll" Alias "Sleep" (ByVal ms As Long)
' 公有的 Declare：别的模块（Module2）经模块限定名调用它，走的不是本模块头里的包装。
Public Declare Function zzPubTick Lib "C:\Windows\System32\kernel32.dll" Alias "GetTickCount" () As Long
'
' 失败路径：DLL 不存在 —— 调用那一刻才报错误 48（Error in loading DLL），声明本身无害。
Private Declare Function zzNoSuchFn Lib "zzNoSuchDll" (ByVal x As Long) As Long
'
' 以下四条只钉链接，从不调用。它们是 RTL 桩放不下的三类硬骨头，只有发码这一刻拿得到：
Private Type Pair
    a As Long
    b As Long
End Type
Private Type ErrInfo
    code As Long
    subcode As Long
End Type
' 按值返回 UDT（PhotoDemon: `As heif_error` / `As resvg_size`）—— x86 上 >4 字节的结构体
' 走隐藏指针返回，签名差一点栈就失衡，RTL 里点不出工程类型。
Private Declare Function zzGetPair Lib "zzNoSuchDll" (ByVal t As Long) As Pair
Private Declare Function zzGetErr Lib "zzNoSuchDll" () As ErrInfo
' stdcall 修饰别名：真实导出名含 `@8`，清洗成 C 标识符之后不可逆。
Private Declare Function zzAdd Lib "zzNoSuchDll" Alias "_zzAdd@8" (ByVal a As Long, ByVal b As Long) As Long
' 序号别名：GetProcAddress 只认 MAKEINTRESOURCE 形式。
Private Declare Function zzOrd Lib "zzNoSuchDll" Alias "#644" () As Long

Public Function Tick() As Long
    Tick = zzTick()
End Function

Public Sub Sleep0()
    zzSleep 0
End Sub

Public Function Missing() As Long
    On Error GoTo NoDll
    zzNoSuchFn 1
    Missing = -1
    Exit Function
NoDll:
    Missing = Err.Number
    Err.Clear
End Function
