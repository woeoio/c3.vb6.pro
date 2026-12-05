# 第384格：运行期下标槽写、ReDim 的 Variant 边界、变体数组的 For Each、类方法返回数组、UDT 副本写

## 撞见

VBMAN ActiveX DLL 修完第 383 格后余 7 条（`C2440` 5、`C2106` 2）。逐条读生成码，
源码侧是五种形状，落在五个站：

```vb
vResult(vTemp(lIdx)) = vTemp(lIdx + 1)     ' ① 下标由运行期算出来的 Variant 槽写
ReDim Preserve baBuffer(0 To maxLen - 1)   ' ② 上界是 Variant 算术（整只 vb6_VarSubV(...)）
For Each x In A                            ' ③ A 是 `Dim A` 后 `A = Array(...)` 的变体数组
baData = m_FragmentBuffer.ToArray          ' ④ 类方法声明 `As Byte()`，值已经是 SafeArray1D*
CurLang.Index = 0                          ' ⑤ 目标对象是 `Property Get ... As <UDT>`
```

## 诊断

**① `C2106` 2（`ToolsTlsThunks.c` 9578/9582）。** 左侧是运行期派发的读出口
`vb6_VariantSlotIndexGet(...)` —— 返回值是**值**，取址写就是「左操作数必须为左值」。
读那一侧第 382 格已经统一成运行期派发，写这一侧还停在「拼表达式」。

**② `C2440` 1（`cTlsReMaster.c:498`）。** `ReDim` 的上界表达式是
`vb6_VarSubV(maxLen, 1)`，整个 `vb6_VARIANT` 被塞进 `int32_t` 形参。
**③ `C2440` 1（`Demo.c:867`）。** `inferClassTypeOfExpr(A)` 对裸 `Dim A` 的变体变量
答出内建 `Collection`，于是 NewEnum 那一支发
`vb6_ForEach_InitFromEnumIface((void*)vb6_cCollection_NewEnum(A))`，把整只 VARIANT
当 `cCollection*` 传。
**④ `C2440` 2（`cWebSocketClient.c:726` / `cWebSocketServerClient.c:165`）。**
赋值侧看见「右侧不是 SafeArray 载体」就再套一层 `vb6_VariantToByteArray(...)`；
`isSafeArrayCarrier` 只认 RTL 出口名，认不出工程方法的 C 名（`vb6_cByteBuffer_ToArray(...)`）。
**⑤ `C2440` 1（`cLang.c:70`）。** 目标是 `MemberAccessExpr`，对象是**本类里返回 UDT 的
Property Get**（读侧第 086 号修法已认这一档）。写侧没认，`lookupModuleByKind` 全局命中
`cTimer.Index`（外部符号）⇒ `vb6_cTimer_prop_let_Index(vb6_type_TypeLang, ...)`。

## 修法

1. **RTL 新增写出口。** `vb6_VariantSlotIndexSet(vb6_VARIANT* v, int32_t argc,
   void* args_void, const int32_t* idxs, vb6_VARIANT val)`（声明
   `vb6rtl_variant.h`，实现 `vb6rtl_com.c`）：对象槽 → `vb6_RaiseError(438, ...)`；
   否则 1 维走 `vb6_VariantArraySet`、2..8 维按 `argc` 分派 `vb6_VariantArraySetND`。
   `cgen_util_type.cpp` 的 `variantSlotAssignLine`：前缀
   `vb6_VariantSlotIndexGet(` 改写成 `vb6_VariantSlotIndexSet(`，末尾追加装箱后的右值 ——
   读和写从此是同一对出口，不再在发码侧拼左值。
2. **`ReDim` 边界取数。** `cgen_redim.cpp` 的 `emitRedimBound` lambda 末尾统一走
   `toLongIfVariant(std::move(lastExpr_), &e)`（两处出现都改）。
3. **变体数组的 For Each。** `cgen_control.cpp`：裸变量（`IdentifierExpr`）且**推成内建
   `Collection`**、登记在 `knownVariantVars_`、又不在 `knownObjectVars_` /
   `knownTypedComVars_` 里时，把 `collIsProjectClass247` 关掉、`collIsVariantVal040c` 打开
   ⇒ 发 `vb6_ForEach_InitVariant(&A)`（第 382 格那条运行期判档）。
   闸门是必须的：`Set d = CreateObject(...)` 那种**晚绑定对象变量**也推得出类名，
   一刀切会把 `tests/dict_native` 的 `For Each k In d` 打成空转（d90/d108 两行转空，实测）。
4. **类方法/属性的数组返回登记。** `SymbolPayload` 新增
   `memberArrayReturnNames`（`symbol_table.hpp`），`semantic_analyzer.cpp` 在
   `FunctionDecl` / `PropertyDecl`（仅 `PropertyGet`）的返回类型是 `ArrayTypeRef` 时登记小写名。
   不塞进 `memberReturnTypes`：那张表的读者（`isObjectishEx` 等）见到 `"()"` 尾巴会改道。
   `cgen_assign_value_sem.inc` 的 `valueDeclaredArray384`：类符号先查
   `memberArrayReturnNames`，再查 `memberReturnTypes` 尾 `"()"`；命中就**不再**套
   `VariantToByteArray` / `VariantToSafeArray1D`。查类符号时工程类优先于同名 `ComClass`
   （成员表在工程类那份上）。
5. **UDT 副本写。** `cgen_assign_prop_write.inc` 的最前面：目标对象是 `IdentifierExpr`、
   解析成 `PropertyGet` 且返回 `UserDefinedType` 时，发
   `{ vb6_type_<UDT> _vb6_udtwN = <Get 结果>; _vb6_udtwN.<字段> = <值>; (void)_vb6_udtwN; }`。
   读仍来自 Get，写落在副本上 —— 与 VB6 对「只读属性 Get 的字段」的处理同义（副作用为零），
   也不再误派到别的类的 `prop_let_`。
6. **登记表。** `owned_temp_keeps.hpp` 加 `{ "vb6_VariantSlotIndexSet", 4, '1', "store" }`
   （末位是按值交进来的 Variant，函数自己落槽）；`scripts/owned_temp_keeps_164.txt` 由
   `-Bless` 重登记（299 行不变，逃逸通道按推导值 `store` 对齐）。

## 读数

- VBMAN x86 编译错误：**7 → 0**（`C2440` 5 → 0、`C2106` 2 → 0），整只 ActiveX DLL 编译+链接通过。
- 新夹具 `tests/b627_slot_array_ops/`（工程名 `B627Proj`，模块 `B627`，类 `B627Buf`）：
  - ① `v(i) = v(i + 1)`（`i` 是运行期变量）→ `B627A=20/30/30`；
  - ② `ReDim ba(0 To bound - 1)` / `ReDim Preserve ba(0 To bound)`，`bound` 是 Variant
    → `B627B=2/65`、`B627C=3/66`；
  - ③ `For Each x In v`（`v` 是变体数组）→ `B627D=80`；
  - ④ `got = o.ToArray`（类方法 `Public Function ToArray() As Byte()`）→ `B627E=2/13`。
  - 真机读数（`.temp\b627ref`，VB6Mini `/run` 写文件）与本机 C3 x64 / x86 **逐字相同**，
    exit 0。
- 两个架构都入册（`b627_slot_array_ops` / `_x86`）。
- `tests/run_tests.ps1 -Category compile`：PASS=161 FAIL=1 SKIP=0 TOTAL=162 ——
  唯一的红是 `manifest_coverage`（新夹具 2 份输入未登记，不是发码回归）。
- 第一次 GA `47207506641`（`f3ee00f7`）红的正是这道门：提交信息里的 `[bless-emit]`
  写在了主题行末尾，而自动登记要求它**独占一行**（`bless-emit=False`）；
  `Tests (compile #1)` 的 `K1` 也是同一件事。另发现空提交不会触发 workflow
  （`paths` 过滤），所以不能用空提交去补登记。
- 改路：从这次失败的 run 里下载 CI 自己算出的 `emit-manifest` 工件，本地
  `scripts\rebless_emit_manifest.ps1 -Manifest … -Bless`（改写 0 / 新增 2 / 退场 0，
  发码变了 0）登记成 `e3f28ff2`；推送后 GA `47210955915` **23/23 全绿**。

## 顺带记下（未开刀）

- **`Property Get ... As <UDT>` 的字段写，VB6Mini 验不了。** 它把 `.cls` 当**私有对象
  模块**（「在私有对象模块中不能定义 Public 的用户定义类型」/「只有在公共对象模块中定义的
  公共用户定义类型可以作为类模块的公共过程返回类型」），本机只有 VB6Mini、没有真 VB6，
  所以第 ⑤ 条只有 VBMAN 自身编译通过作证，没有独立读数。夹具里不放这档。
- **VB6Mini 的两个坑（写夹具时踩到）。** ① 类模块文件必须是 **CRLF**，LF 直接
  「不能加载」；② 方法名不能叫 `Put`（VB 语句关键字）—— 会报「缺少: 标识符」且行号指到
  `Attribute VB_Name` 那一行，离真因很远。
- **`For Each` 的变体判据仍然靠 `knownVariantVars_` 这一层记号。** 变体槽在**数组/对象**
  之间换手时（`Dim v: Set v = ...` 之后再 `For Each x In v`）没有新的证据源，
  今天靠「不在对象变量名册里」这条反向排除兜着。