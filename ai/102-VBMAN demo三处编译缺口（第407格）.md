# 第 407 格：VBMAN demo 三处编译缺口（FileAttr 可选参 / Currency 事件形参 / Format 的 Variant 首参）

本轮从 CI 矩阵基线里挑「根因最清楚」的 `ZipArchive` 两工程收口，顺带把一条同形的
`Format` 装箱缺陷一起修掉。

## 1. `vb6_FileAttr` 参数太少（`ZipArchive\vbzip`）

- **现象**：`cVbZip.c: error C2198: 'int32_t vb6_FileAttr(int32_t,int32_t)': too few arguments`。
- **根因**：VB6 签名 `FileAttr(filenumber[, returntype])` 的第二参可省（缺省 1 =
  vbFileSystem），RTL 是 2 参固定 C 签名；补档表 `kBuiltinOptDefaults`
  （`cgen_expr_call_builtin_fixup.inc`）里没有它，单参调用直发进 2 形参。
- **修复**：登记 `kOD_FileAttr[] = { nullptr, "1" }`（`vb6_FileAttr` 行），与
  `vb6_SendKeys` / `vb6_MonthName` 同一条补档通道。
- **夹具**：`tests/b668_fileattr_default`（`Open … For Output` 后读 `FileAttr(fn)` 与
  `FileAttr(fn, 1)`），读数 `FA1=[2]` / `FA2=[2]`。

## 2. `Currency` / `Date` 事件形参 C2440（`ZipArchive\basic`）

- **现象**：`vb6_com_evt_cVbZip_m_oarchive_Progress` 里
  `double Current; Current = vb6_VariantFromStackVARIANT(&args[1]);`
  ⇒ `error C2440: 无法从“vb6_VARIANT”转换为“double”`（`Current`/`Total` 两处）。
- **根因**：事件分发 `cgen_base_generate_evt_impl.inc` 只给
  Long/Integer/Boolean/Single/Double 写了取数臂，`Currency`（和 `Date`）在 C 侧也是
  `double`（值语义，`cgen_base_type.cpp:41`），于是落进 Variant 兜底臂，把
  `vb6_VARIANT` 直接赋给 `double`。
- **修复**：补一臂 `Currency || Date` → `vb6_VariantToDouble(vb6_VariantFromStackVARIANT(…))`；
  RTL 侧 `vb6_VariantToDouble` 已按 `vtCurrency`（÷10000）与 `vtDate`（序列值）收口。
- **验证**：`ZipArchive\basic\Project1.vbp` 修复后 x86 `rc=0`。

## 3. `Format(<Variant 表达式>)` 的 C2440（`ZipArchive\vbzip` 第二处）

- **现象**：`vb6_Format(vb6_VariantDouble(vb6_VarDivV(vb6_VarMulV(…), vb6_IIfVariant(…))), …)`
  ⇒ `error C2440`。
- **根因**：`cgen_expr_call_conv_output.inc` 的 Format 首参按 `inferExprType` 判成
  `Double` 就裹 `vb6_VariantDouble(...)` —— 那是 **double→Variant 的装箱器**；而
  `vb6_Var*V` 算术出口本身已经是 `vb6_VARIANT`，再装箱等于把 Variant 当 double 传。
- **修复**：装箱前先问 `isVariantSlot(...)`，已经是 Variant 值的直接进
  （`Format` 首参本来就是 Variant 形参）。
- **夹具**：`tests/b667_format_variant_arg`，读数
  `F1=[150.0]` / `F2=[0.375]` / `F3=[6]` / `F4=[75.0]`（F4 钉「纯 double 档行为不变」）。

## 4. 验证

| 对象 | 读数 |
|---|---|
| `b667_format_variant_arg` x64 | rc=0，`F1..F4` + `B667-DONE` |
| `b668_fileattr_default` x64 | rc=0，`FA1=[2]` / `FA2=[2]` / `B668-DONE` |
| `ZipArchive\basic\Project1.vbp`（x86） | rc=0 |
| `ZipArchive\vbzip\vbzip.vbp`（x86） | 三条编译错误清零，**剩链接缺桩**（见 §5） |

两枚夹具均已登记 `tests/run_tests.ps1`（x64/x86 双发）。

## 5. 未闭合

- `vbzip` 现在卡在链接：`vb6_di_DeleteFileW` / `vb6_di_OemToCharBuffA` /
  `vb6_di_CommandLineToArgvW` / `vb6_di_ExitProcess` / `vb6_di_WriteConsoleW` 等
  Declare 桩缺席，另有 `vb6_CVar` 未实现。属「DI 桩批量补齐 + 转换函数」另一格。
- 基线其余工程（`'Test': not a function`、`ListView1`/`TokenCache`/`vb6_VB_Printer`
  未声明、`LNK2019 _main` 等）继续按格收。
