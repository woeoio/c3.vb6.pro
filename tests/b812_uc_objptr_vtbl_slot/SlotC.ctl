VERSION 5.00
Begin VB.UserControl SlotC 
   ClientHeight    =   600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1200
End
Attribute VB_Name = "SlotC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' 账 #305 第四百x刀 活靶（McListBox / cSubclasser 那一形）：
'   cSubclasser 的机器码把 `ObjPtr(Me)` 当 COM 对象用，取 vtable 第 489 槽：
'       mov eax, objptr / mov eax,[eax] / call dword ptr [eax+0x7A4]   (x86)
'   我方 UC 的 ObjPtr 桩表原先是 calloc 全 0 ⇒ 第 489 槽 = 0 ⇒ call 0
'   （实测 McListBox eip=00000000，或执行堆内容 0xC0000096@0x610070）。
'   本夹具不调那槽（调它就是真执行），只探「槽里是不是一枚可调用地址」：
'   旧 RTL 答 OK=0（槽 = 0），新 RTL 答 OK=1。
'   ⚠ 架构无关：指针一律 LongPtr，槽字节偏移按 LenB（x86 4 / x64 8）算，
'     不写死 0x7A4（那是 x86 机器码里的常量）。
Private Declare Sub RtlMoveMemory Lib "kernel32" (Destination As Any, Source As Any, ByVal Length As Long)

Private Sub UserControl_Initialize()
    Dim p As LongPtr
    Dim vt As LongPtr
    Dim slot As LongPtr
    p = ObjPtr(Me)
    If p = 0 Then
        Debug.Print "B812-OK=0"
        Exit Sub
    End If
    RtlMoveMemory vt, ByVal p, LenB(p)
    If vt = 0 Then
        Debug.Print "B812-OK=0"
        Exit Sub
    End If
    RtlMoveMemory slot, ByVal (vt + 489 * LenB(slot)), LenB(slot)
    If slot <> 0 Then
        Debug.Print "B812-OK=1"
    Else
        Debug.Print "B812-OK=0"
    End If
End Sub
