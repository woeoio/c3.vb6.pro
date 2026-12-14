Attribute VB_Name = "ModX718"
Option Explicit

' b718 (其一): AddressOf 交出去的那一面的调用约定。
'   缺省 = __stdcall (VB6 的 AddressOf 语义 = Win32 回调);
'   显式 `CDecl` 关键字 = __cdecl (本刀新增的扩展, 此前只有 Declare/Delegate 支持)。
' 本体恒 __cdecl 不动 —— 约定只管辖"交出去的那一份", 内部 VB 调用点零影响。
'
' ⚠ 约定差只有 x86 可观测 (x64 单一约定), 故本夹具以 x86 为主判据。
' 判据用真实回调 API, 不自造函数指针: 栈错位由 OS/CRT 侧的调用方真实制造。
'   user32.EnumWindows: stdcall 回调位 (两参 ⇒ 喂错约定每次残留 8 字节)。
'   msvcrt.qsort:       cdecl  回调位 (反向: 喂 stdcall 桩进去同样错位)。
'
' 注: 跨模块限定 (.cls 里写 AddressOf Mod.Proc) 那一档在 b718_addressof_qual_cls。
' 分家不是设计取舍 —— 本工程一旦有类模块, x86 链接就把 msvcrt.lib 拉进来撞
' __except_handler4_common (另一笔账, 与本刀无关), 故 cdecl 那两档单独住这里。

Private Declare Function EnumWindows Lib "user32" (ByVal lpEnumFunc As LongPtr, ByVal lParam As LongPtr) As Long
Private Declare Sub QSort Lib "msvcrt" Alias "qsort" (ByRef base As Any, ByVal num As LongPtr, ByVal width As LongPtr, ByVal cmp As LongPtr)

Public hitPlain As Long
Public hitSelf As Long
Public hitSub As Long
Public hitCdecl As Long
Public hitCdeclSub As Long

' --- 档 1: 无限定 Function (改前就正确, 回归护栏) ---
Public Function CbPlain(ByVal h As LongPtr, ByVal l As LongPtr) As Long
    hitPlain = hitPlain + 1
    CbPlain = 1
End Function

' --- 档 2: 本模块自限定 (改前漏桩: 收集器只读到模块名) ---
Public Function CbSelfQual(ByVal h As LongPtr, ByVal l As LongPtr) As Long
    hitSelf = hitSelf + 1
    CbSelfQual = 1
End Function

' --- 档 3: 无限定 Sub (无返回值那条腿的缺省 stdcall) ---
Public Sub SbPlain(ByVal h As LongPtr, ByVal l As LongPtr)
    hitSub = hitSub + 1
End Sub

' --- 档 4: 显式 CDecl 的 Function ---
' 全等比较器: 不解引用, 只要 qsort 真的反复回调就够制造栈错位。
Public Function CbCdecl CDecl(ByVal a As LongPtr, ByVal b As LongPtr) As Long
    hitCdecl = hitCdecl + 1
    CbCdecl = 0
End Function

' --- 档 5: 显式 CDecl 的 Sub ---
Public Sub SbCdecl CDecl(ByVal a As LongPtr, ByVal b As LongPtr)
    hitCdeclSub = hitCdeclSub + 1
End Sub

Sub Main()
    Debug.Print "B718-A=start"

    EnumWindows AddressOf CbPlain, 0
    Debug.Print "B718-PLAIN=" & CStr(hitPlain > 0)

    EnumWindows AddressOf ModX718.CbSelfQual, 0
    Debug.Print "B718-SELF=" & CStr(hitSelf > 0)

    ' Sub 交给 stdcall 回调位: 返回值被丢弃, 但约定照样要对
    EnumWindows AddressOf ModX718.SbPlain, 0
    Debug.Print "B718-SUB=" & CStr(hitSub > 0)

    Dim arr(0 To 63) As Long
    Dim i As Long
    For i = 0 To 63
        arr(i) = 63 - i
    Next i

    QSort arr(0), 64, 4, AddressOf ModX718.CbCdecl
    Debug.Print "B718-CDECL=" & CStr(hitCdecl > 0)

    QSort arr(0), 64, 4, AddressOf ModX718.SbCdecl
    Debug.Print "B718-CDECLSUB=" & CStr(hitCdeclSub > 0)

    ' 本体仍是 cdecl: 内部直调不受 callingConv 影响 (爆炸半径护栏)
    Debug.Print "B718-DIRECT=" & CStr(CbCdecl(0, 0))
    SbCdecl 0, 0
    Debug.Print "B718-DIRECTSUB=" & CStr(hitCdeclSub > 1)

    Debug.Print "B718-DONE"
End Sub