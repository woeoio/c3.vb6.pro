# 108 With 成员 COM 字段写、解引用 Variant 装箱、无导入库 Declare（第413格）

基线里 `MiddleWare\client\DataClient.vbp` 一直挂在「已知失败」。本格把它的三个独立缺口逐个
收掉；收完后 x86 / x64 本机 `rc=0`。

## 1. `vb6_ComPackObject((*Dat))` —— C2172「实参不是指针」

**读数**：`cJson.c(78)/(83)`。源码是

```vb
Public Property Set Item(ByVal key As String, Dat As Variant)
    Set RootItem.Item(key) = Dat
```

`Dat` 是 ByRef Variant 形参（C 里是 `vb6_VARIANT*`），Set 写站要把 RHS 装成对象档，
发出 `vb6_ComPackObject((*Dat))` —— `ComPackObject` 首参是 `void*`，整只 VARIANT 结构体
递过去就是 C2172。

**根因**：`packArgValue` 里「对象位收到 VARIANT 值时先取对象指针」那一道闸
（第382格）只问了 `isVariantSlot(expr, nullptr)` —— 文本投影。文本上 `(*Dat)` 既不是
`vb6_Variant*` 家族前缀，也不在槽前缀表里，于是答「不是槽」。

**修法**（`src/backend/cgen_util_com.cpp`）：这一问本来就带着 `argAst`，把文本问句换成
带 AST 的那一形：`isVariantSlot(expr, static_cast<const Expr*>(argAst))`。
AST 答「Dat 是 Variant 形参」后，同一处既有出口自然发出
`vb6_ComPackObject(vb6_VariantToObjectVal((*Dat)))`。不新增名单、不新增形状。

## 2. `With client: .ReqHeaders.Item("Authorization") = ...` —— C2223

**读数**：`bTaskSend.c(37)` / `bTaskLog.c(37)`

```
_vb6_with_0->ReqHeaders  /* voidptr */->Item(_own_1) = API_ACCESS_TOKEN;
```

**根因**：参数化 COM 属性写（P25）只认 `obj.Prop(args) = v` 里 `obj` 是**裸标识符**。
接收者写成 With 块的**成员 COM 字段**（`cHttpClient.ReqHeaders As New Dictionary`）时，
该闸不接，落到通用成员路：按类字段发成 `->ReqHeaders`（voidptr），再给 `.Item` 加调用
括号 ⇒ `void* ->Item(...)`。

**修法**（`src/backend/detail/stmt/cgen_assign_com_prop.inc`）：把接收者判据拆成「先答
是不是 COM 接收者，再取 objExpr」两段。With 这一支只问既有唯一出口
`classFieldIsComPtr(winfo.className, wm.memberName)`（voidptr 字段表），答是即走同一条
`vb6_ComSetPropArg(obj, L"Item", {pack(key)}, 1, pack(value))`。工程类字段与控件字段
不受影响（表里没有它们）。

## 3. `Declare ... Lib "libc.dylib"` —— LNK1104 `libc.dylib.lib`

源码在 `cJson.cls` 顶部无条件声明了 4 个 POSIX 函数（`popen/pclose/fread/feof`），
真正的调用全在 `#If Mac` 分支里。VB6 对 Declare 是**首次调用才 LoadLibrary**，所以
Windows 下声明本身无害；C3 却按 `Lib "<名>"` 盲拼 `<名>.lib` 发 pragma，链接器当场
LNK1104。

**修法**（`src/backend/decl/cgen_decl_api.cpp`）：库名以 `.dylib` / `.so` 结尾 ⇒

* 不发 `#pragma comment(lib, ...)`；
* 不发 `/* vb6_di_lib: ... */` 家族标记（别把 POSIX 库塞进桩生成器）；
* 原型位置改发一枚 **每 TU 一份**（`static`）的动态转发壳：首次调用
  `LoadLibraryW(库名)` + `GetProcAddress(导出名)`，取不到就 `vb6_ErrRaise(48, 0, 0)`
  —— 与 VB6「Error in loading DLL」同档。返回 `void` 的 Sub 形态不再 `return` 表达式。

`static` 是刻意的：生成头会被多个模块 TU 各包含一次，非 static 定义会 LNK2005；而
跨模块的 Declare 调用点（`declareDiTargets`）只出现在**同样声明过该 Declare** 的模块里，
每 TU 一份定义足够。

## 4. 验证

* `MiddleWare\client\DataClient.vbp`：x86 `rc=0`、x64 `rc=0`（改前三处硬错误）。
* `scripts/emit_manifest.ps1 -Out ... -Throttle 4`：1244 行、发码变了 7（全是 env 档，
  硬判 0）、缺席 0、多出 0 → **expectation-check=PASS**，无需重新登记。
* 两个静态门禁 `check_ctrl_prop_type_authority.ps1` / `check_com_latebind_guard.ps1` 均 PASS。
* 基线删去 `demos/MiddleWare/client/DataClient.vbp`，剩 2 条。

## 5. 同批排查：`HttpServer\bs\bs.vbp` 是**上游工程本身不可编译**

本机读数三条硬错误：

* `mAuth.c/bAuth.c`：`Config.TokenCache` —— `Config.bas` 里只有 `SERVER_PORT`，没有
  `TokenCache`；
* `cDB.c(172)`：`SeedData` 里 `.Field("salt", salt)` 的 `salt` **从未声明**
  （`Option Explicit` 在 `cDB.cls:14`）；
* `TokenCache` / `DB` 的声明在 `Insts.bas`，而 `bs.vbp` **没有** `Module=Insts` 这一行。

三条都不是发码形状问题：VB6 IDE 在本工程上同样会报「变量未定义 / 未找到方法或数据成员」。
本格不动它，基线保留，等上游 demo 修源码或从矩阵里正式摘除。

## 6. 留待下一格

`Multiprocessor\sub\VBMANControllers.vbp`（`Type=OleExe`，无窗体、无 `Sub Main`）：
源码侧已编过，链接期缺 `_main`。ActiveX EXE 需要真入口
（`CoRegisterClassObject` + 消息循环 + 注销，可复用 RTL `vb6_GetClassFactory`），
属独立一格。
