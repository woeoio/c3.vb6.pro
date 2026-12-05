# 099-Byte() 数组形参的晚绑定往返与 Byte 比较的 VT_UI1 档（第404格）

## 1. 现象

VBMAN 宿主新针脚 `findbyte`（`cToolsArray.FindByteArray(ByRef Arr() As Byte, ByRef Keyword() As Byte)`）
在 C3 编出来的服务端上恒答错：

| 阶段 | 读数 |
| --- | --- |
| 初测（未修） | `findbyte=FAIL0 pos=0 err=9`（`ok=16`） |
| 入站槽补上之后 | `findbyte=FAIL0 pos=0 err=0`（`ok=16`，不报错了但答案仍是 0） |
| 修完 | `findbyte=OK`（`ok=17`） |

期望：`ba = "abcxyz"`（97,98,99,120,121,122）、`kw = "xyz"`（120,121,122）
⇒ `FindByteArray` 答 3。

最小复现（不依赖 VBMAN）：

- `.temp/k403d`（ActiveX DLL，`cMTools.Encode As Byte()` + 本格新增 `SumBytes(ByRef b() As Byte)`
  / `PairBytes(ByRef a() As Byte, ByRef b() As Byte)` / `FindIdx(ByRef Arr() As Byte, ByRef Keyword() As Byte)`）
- `.temp/k403e`（C3 客户端，`b = vm.Utf8.Encode("abc")`、`t = vm.Utf8.SumBytes(b)` 等）

## 2. 取证：三处读数逐层定位

### 2.1 先看「报文到没到」

在 `vb6_VariantArrayIntoSlot` / `vb6_VariantBorrowIntoSlot` 里临时挂 `C3_DBG_AIS`
（已删）打印入站体：

```
[AIS] borrow vt=2011 parray=0154AA30
[AIS] in vt=2011 psa=0154AA30 base=0011
[AIS] dims=1
[AIS] ok n=3 et=2 vt=2011 bytes=120,121,122,
```

⇒ 客户端装箱、适配器换算、逐枚深拷**三站都是对的**（`n`、`et=2`、字节内容全对）。
问题不在报文。

### 2.2 先修的那一条：桩里**不要**再转一次

适配器（`vb6comserver_obj.c` `ComObj_Invoke`）已经把 DISPPARAMS 里的真 SAFEARRAY
换成我们的 `vb6_SafeArray1D*` 并放进 `vb6_VarSlot`（§B162）；生成桩若再调一次
`vb6_VariantBorrowIntoSlot`，就会把**自家描述符**当真 SAFEARRAY 交给
`SafeArrayAccessData` —— 那枚结构的 `cLocks` 那一格在 C3 描述符里是 `elemType`，
一锁就把元素档改成 3，数据全归零。实测正是 `pos=0`（两枚数组都成了全 0，首字节相等）。

改法（`cgen_util_dllentry_collect.inc`）：数组形参只取槽、只回填，不转、不回收：

```c
void* _vb6_ap0 = (argc > 0) ? (void*)((vb6_VARIANT*)args[0])->parray : NULL;
...
int32_t _r = vb6_fn(me, (argc > 0) ? (void*)&_vb6_ap0 : (void*)&(void*){0});
...
if (argc > 0) ((vb6_VARIANT*)args[0])->parray = (struct vb6_SafeArray1D*)_vb6_ap0;
```

回写（§B222）与回收（§B162）仍归适配器那一层 —— 它拿的正是这枚槽。

### 2.3 主因：Byte（VT_UI1）在比较面被抹成 0.0

改完 2.2，最小复现里 `PairBytes`（97×1000+120=97120）已对，但
复刻 `FindByteArray` 循环的 `FindIdx` 仍答 **0**；而服务端收到的字节是 97,98,99,120,121,122。
循环逻辑（`Arr(i+j) <> Keyword(j)` 先遇错即 `Exit For`）生成码逐行核对无误，
于是只剩「比较本身」：`vb6_VarCmpNe` 走 `vb6_VarCmpOrder` → 数值面
`vb6_VarToDouble_internal`。

两张表都**没有 VT_UI1 档**：

- `vb6_VarToDouble_internal`：有 `VT_I1/VT_UI2/VT_UI4/VT_UI8`，独缺 `VT_UI1` ⇒ `default: 0.0`；
- `vb6_VarIsNumber`：数字名单里同样没有 `VT_UI1`。

于是 `'a'(97) <> 'x'(120)` 两边都取成 `0.0` ⇒ 判**等** ⇒ 第 0 位就"匹配" ⇒ `FindByteArray` 恒答 0。
（`vb6_VariantByte` 装箱用的正是 `vb6_vtByte = 17 = VT_UI1`，所以凡是 Byte 元素进 Variant 比较都命中这口坑。）

修：

```c
case (vb6_vartype)VT_UI1: return (double)v->bVal;   /* vb6_VarToDouble_internal */
case (vb6_vartype)VT_UI1:                            /* vb6_VarIsNumber */
```

### 2.4 顺带补的一档：`uint8_t*` 的 Variant 装箱

`vb6_VariantFromValue` 的 `_Generic` 只列了 `struct vb6_SafeArray1D*`，而 `Byte()` 的
C 载体是 `uint8_t*`（`unsigned char*`），落 `default: vb6_VariantObject` ⇒ `vt=VT_DISPATCH`、
指针被当 IDispatch 解。新增一档：

```c
unsigned char*: vb6_VariantByteArraySlot,   /* 四张表（FromValue / Borrowed × 正负版）都补 */
```

`vb6_VariantByteArraySlot`（`vb6rtl_array.c`）：描述符在 → `vb6_VariantArray(_arr)`；
不在（ReDim 前 / Erase 后）→ `vb6_VariantArrayBorrowTyped(NULL, vb6_sa_byte)`，
与真机 P238 的空白描述符同形（`vt=8192|17`、UBound 才报 9）。

## 3. 验证

- 最小复现（C3 客户端，`--keep-for-debug` 核对桩形）：`sum=294`、`pair=97120`、`idx=3`。
- VBMAN 宿主：`findbyte=OK`，`ok=16 → 17`；`arrconv/sha256/create2/utf8/json` 全绿，
  宿主 stderr 无任何调试输出。
- 静态哨兵 `scripts/check_dll_array_param_dispatch.ps1`（R1–R5）已登记进
  `tests/run_tests.ps1` 的 `Enter-StaticShard` 段：
  - R1/R2/R3：桩的入站站存在、**不得**再出现 `vb6_VariantBorrowIntoSlot((VARIANT*)args[`、
    收尾把指针放回槽；
  - R4：`vb6_VarToDouble_internal` / `vb6_VarIsNumber` 两处 `VT_UI1`；
  - R5：`run_host.bas` 的 `findbyte=OK` 针脚与 `run_vbman_test.ps1` 的默认 `ok=17`。
- `check_dll_array_return.ps1` 的 R4 默认期望同步改成 `ok=17`。
- 本机 `build.bat` 全量 `[129/129]`（改 RTL 必须重编：RTL 源码是 `c3rtl.rc` 的 RCDATA，
  只有 `build.bat` 会把它重新嵌进 `C3.exe` —— 这一步以前踩过，改了 `.c` 不重编 C3
  等于没改）。

## 4. 口径（写给后来的人）

- 晚绑定数组形参的**唯一换算站**是适配器（`ComObj_Invoke` 的
  `vb6_VariantBorrowIntoSlot` + `vb6_ComArgNormalize`）；生成桩只当搬运工。
  别在桩里再转一次，也别在桩里 `vb6_VariantSlotRelease`（双份回收）。
- C3 描述符**不是** OLE SAFEARRAY：任何 `SafeArray*` API 碰它都会写坏
  `elemType/cLocks` 那一格。判断"是不是我们的描述符"只问 `vb6_SaIs1D`。
- Variant 比较的数值面只有 `vb6_VarToDouble_internal` 一处；`Variant × 标量` 的
  `vb6_VarCmpScalarOrder` 另有一份，补档时两处都要看。本格只补了前者（后者走
  `vb6_VariantToLong`，那张表早就有 `vb6_vtByte`）。
- `vb6_VarIsNumber` 的数字名单是「是不是数」的权威名单，漏档会让字符串/数值次序判据
  把 Byte 当字符串侧（本格顺手补上）。

## 5. 附：接收方向 `dst() = <晚绑定调用>` 也已收口

本格原来留了一条未闭合：`Dim b() As Byte : b = vm.Utf8.Encode("abc")` 的 `UBound(b)`
答 0（后续读数变成 1162694472、`Join` 直接崩），而 VBMAN 宿主的 `arrconv` 同形状却 OK。
继续查下去，根因是**发码把两种指针混用了**：

```c
b = vb6_ArrayAssign1D(NULL, vb6_ComCall(...));   /* 改前 */
```

`vb6_ComCall` 一族（`ComCall` / `ComCallByDispid` / `ComGetProp` / `ComGetPropArg` /
`ComCallDefaultVariant` / `ComCallObjectDefault`）的 C 原型都返回 `void*`，实际是**堆上
`VARIANT*`**；而 `vb6_ArrayAssign1D` 的第二形参是 `vb6_SafeArray1D*`。`void*` 的隐式
转换把 VARIANT 头当描述符读：`elemSize` 落在保留位、`uBound` 读到堆尾 —— 于是
`UBound` 答 0 或 1162694472 这类垃圾。VBMAN 那边"碰巧对"是堆邻接字节凑出了 2。

修法：整体数组赋值站（`wrapWholeArrayAssign`）认出右侧是上面那几个生产者时，改发唯一出口

```c
b = vb6_ArrayAssignFromComResult(NULL, vb6_ComCall(...));
```

RTL 新增（声明在 `vb6rtl_array.h`，定义在 `vb6rtl_com.c`）：

```c
vb6_SafeArray1D* vb6_ArrayAssignFromComResult(vb6_SafeArray1D* dst, void* variant_ptr) {
    vb6_VARIANT src = vb6_VariantFromComResult(variant_ptr);   /* 吃成槽, parray 是我们的描述符副本 */
    vb6_SafeArray1D* res = dst;
    if ((src.vt & vb6_vtArray) && src.parray) {
        res = vb6_ArrayAssign1D(dst, src.parray);   /* Fix 170 深拷贝, dst 旧载体照旧退掉 */
        src.parray = NULL;                           /* 副本归 res, 入站描述符留给 Clear */
    }
    vb6_VariantClear(&src);
    return res;
}
```

读数：

| 位置 | 改前 | 改后 |
| --- | --- | --- |
| 最小工程 `UBound(b)` | 0 / 1162694472 | **2**（元素 97,98,99） |
| VBMAN 宿主 `typedarr`（新针脚） | — | **OK**（`StringToByteArray("xyz")` → ub=2、120、122） |
| VBMAN 宿主总条数 | `ok=17` | **`ok=18`** |

静态哨兵同步加了 R5c（`typedarr=OK` 针脚）、R6（发码必须走
`vb6_ArrayAssignFromComResult`，且 com 生产者名单里 `ComCall/ComGetProp/ComCallByDispid`
都在）、R7（RTL 声明与定义都在）；`check_dll_array_return.ps1` 的默认期望改成 `ok=18`。

口径（写给后来的人）：`vb6_ComCall` 的返回值**永远先过 `vb6_VariantFromComResult`
（或本格的 `vb6_ArrayAssignFromComResult`）再用**。任何把它的 `void*` 直接当
`vb6_SafeArray1D*` / `BSTR` / 对象指针的写法都是同一类病；`void*` 的隐式转换不会拦，
编译器也不会报错。
