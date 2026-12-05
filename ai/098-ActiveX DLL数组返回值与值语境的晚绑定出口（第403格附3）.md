# 098-ActiveX DLL 数组返回值与值语境的晚绑定出口（第403格附3）

## 1. 现象

`v = vm.ToolsUtf8.Encode("abc")`（VBMAN，`Encode As Byte()`）在 C3 里
`TypeName(v)` 答 `Long`、`IsArray(v)` 为 False。真 VB6 答 `Byte()`、`UBound=2`、
元素 97/98/99。

## 2. 取证：真 VB6 客户端调 C3 编的 DLL

最小 DLL（`cMTools.Encode As Byte()`；`cMVM.Utf8 As New cMTools`）+ 两个客户端，
都 `CreateObject("MiniUtf8.cMVM")` 后 `v = vm.Utf8.Encode("abc")`：

| 客户端 | 改前 | 改后 |
| --- | --- | --- |
| C3 exe | `TypeName=Long`, IsArray=False | `Byte()`, UBound=2, 97,98,99 |
| **真 VB6（VB6Mini）** | `TypeName=Long`, IsArray=False | `Byte()`, UBound=2, 97 |

真机客户端也读到 Long ⇒ **缺陷在服务端导出**，不是客户端解包。

## 3. 两个根因

### 3.1 服务端 dispatch 桩把数组返回当 Long

`--keep-for-debug` 留下的 `dll_entry.c`：

```c
extern uint8_t* vb6_cMTools_Encode(...);
uint8_t* _r = vb6_cMTools_Encode(...);
((VARIANT*)result)->vt = VT_I4; ((VARIANT*)result)->lVal = (int32_t)(intptr_t)_r;
```

`cgen_util_dllentry_collect.inc` 的返回档只认 Long/Integer/Byte、Boolean、Double、
String、vb6_VARIANT、void*，**数组落到最后的 else**：把描述符指针塞进 VT_I4。

修：`methodSym->type` 带 `Vb6Type::Array` 时直接装箱
`vb6_VARIANT _rv = vb6_VariantArray((void*)_r);`。返回值是函数交出来的描述符
（所有权随 return 转移），`vb6_VariantArray` 按描述符写 `vt=VT_ARRAY|元素码`、
`parray` 接管 —— 客户端 Clear 时随 Variant 销毁。

### 3.2 客户端：多级晚绑定链在值语境走对象出口

`vm.ToolsUtf8.Encode(...)` 是「变量.成员.方法」两级链
（`cgen_expr_call_callee_member.inc` 的 (C) 支），发的是
`vb6_ComCallObject(vb6_ComGetObjectProp(vm, L"ToolsUtf8"), L"Encode", …)`。
对象出口对非对象结果（数组 / BSTR）答 NULL，装箱后成 `Nothing`。

修：值语境两站把对象出口换回主 VARIANT 出口（与第391/395格 BSTR 那一支同一读法）：

```c
vb6_VariantFromComResult(vb6_ComCall(...))   // 堆上 VARIANT*，按真实 vt 取
```

落点两处（漏一站就是「赋 Variant」与「当实参」两种答案）：
`wrapVariantValue`（存储站）、`boxToVariant`（实参站）。

## 4. 验证

- 最小 DLL + C3 客户端 + **真 VB6 客户端**：三条读数一致（见上表）。
- VBMAN 宿主新增 `vbman-host:utf8=OK`（`IsArray` + `UBound=2` + `Join="97,98,99"`），
  `run_vbman_test.ps1` 默认期望 `ok=14`，本机 PASS。
- 静态哨兵 `scripts/check_dll_array_return.ps1`（R1 数组装箱站唯一、R2 排在 VT_I4 兜底前、
  R3 两个值语境换乘站都在、R4 宿主读数在），登记为 `[STATIC] dll_array_return`。
- `tests/varcmp_strnum`、`tests/b643_*` 在本机仍全绿。

## 6. 第403格附4：类型库里的数组返回（不是缺陷）

**设问**：`_cMTools.Encode` 的 `As Byte()` 在 .tlb 里 `ret=0x000C`（VT_VARIANT），
是不是 `mapVartype(m.returnType)` 把 `Vb6Type::Array` 位吞了、早绑定客户端因此拿不到类型？

**第一版改法（失败）**：给 `TypeLibBuilder` 加 `fillTypeDesc`，数组档写
`vt = VT_ARRAY|元素码` + 外层 `lptdesc`/`lpadesc` 真链（`ARRAYDESC`，`cDims=1`），
dispinterface 与 vtable 两条路的返回/形参都换过去。重编 C3 后用 `MiniUtf8.vbp` 造库：

```
C3: TypeLib addDispInterface failed for _cMTools: AddFuncDesc failed for Encode: 0x-2147352568
```

`0x80020008` = `DISP_E_BADVARTYPE`；后果是 `_cMTools` 直接**丢成员**（cFuncs 1→0），
比原来的 VT_VARIANT 更糟。已整份回滚（`git checkout`，构建复验通过）。

**独立探针定论**（`.temp/tlbarray/probe.cpp`、`probe2.cpp`、`probe3.cpp`，直接调
`ICreateTypeInfo::AddFuncDesc`，VS2019 cl 编）：

| 候选写法 | 返回档 | 形参档 |
|---|---|---|
| `VT_ARRAY\|VT_UI1` + `lpadesc`（ARRAYDESC） | 0x80020008 | 0x80020008 |
| `VT_ARRAY\|VT_UI1` + `lptdesc`（内层 TYPEDESC） | 0x80020008 | 0x80020008 |
| `VT_ARRAY\|VT_UI1` 裸 vt | 0x80020008 | — |
| `VT_ARRAY\|VT_VARIANT` + `lpadesc` | 0x80020008 | — |
| `VT_ARRAY` 裸 vt + `lpadesc` | 0x80020008 | — |
| `VT_VARIANT\|VT_BYREF`（0x400C） | 0x80020008 | — |
| `VT_VARIANT`（0x000C） | OK | OK |
| `VT_BSTR`（0x0018） | OK | OK |

`ARRAYDESC.rgbounds` 的 `cElements=0/1/2`、`lLbound=0/1` 都试过，不影响结果；
`TKIND_DISPATCH + FUNC_DISPATCH` 与 `TKIND_INTERFACE + FUNC_PUREVIRTUAL` 两种形状一致。

**结论**：`ICreateTypeInfo` 这条写入口对 **FUNCDESC（含返回与形参）里的 VT_ARRAY 一律**
`DISP_E_BADVARTYPE`。VB6 自己也用同一套类型库写接口，所以 VB6 编出的库对
`As Byte()` 返回也只能写 `VT_VARIANT` —— `ret=0x000C` 不是 C3 的缺陷，是库格式在
这条 API 上能说的全部。真正的类型信息在**运行期**：附3 已让 dispatch 桩把返回值装箱成
`VARIANT{vt=VT_ARRAY|VT_UI1, parray=SAFEARRAY}`，早绑定/晚绑定客户端取到的都是真数组
（`IsArray` 为 True、`UBound=2`）。

**若将来真要库面 VT_ARRAY**：只能绕过 `ICreateTypeInfo` 自己写 tlb 字节（LoadTypeLib 那边
认），成本与收益不成立，不做。

**读数留存**：回滚后同一条命令重造库，`tlb_slots.exe MiniUtf8.tlb` 给出
`_cMTools cFuncs=1`、`Encode ret=0x000C`、`PARAM 0 vt=0x0008`，与 `0f5181d6` 一致。

## 5. 遗留（附4 已收口）

- 类型库（早绑定）里 `As Byte()` 返回的类型描述：**附4 查实不是缺陷**，`VT_VARIANT`
  就是库面唯一能写下的编码，见 §6。
