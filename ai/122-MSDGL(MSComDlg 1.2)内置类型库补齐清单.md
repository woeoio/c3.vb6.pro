# MSComDlg 1.2（COMDLG32.OCX）内置类型库补齐清单（b1001）

数据源：`C:\Program Files (x86)\VB6Mini\lib\microsoft\COMDLG32.OCX`
（本机 `C:\Windows\System32\COMDLG32.OCX` 同库），TypeLib `MSComDlg` 1.2，
GUID `{F9043C85-F6F2-101A-A3C9-08002B2F49FB}`。

背景：`CommonDialog` 控件本体已由 C3 RTL 原生实现（`FrmControlType::CommonDialog` →
`VB6_COMMONDIALOG` 属性宿主，`src/rtl/core/vb6forms/vb6forms_ctrl.c`，夹具 `tests/ctrldlg`）。
但类型库面此前仍依赖真 OCX：无 OCX 的机器上 `MSComDlg.CommonDialog` / `ICommonDialog`
和 7 个 `cdl*` 枚举会缺符号。b1001 补上内建签名表，使控件与类型库都脱离 OCX。

## 覆盖内容

由真库 dump 机械生成 `src/com/builtin_msdgl_sigs.inc`：

| 类别 | 数量 | 说明 |
| --- | ---: | --- |
| 接口 | 2 | `ICommonDialog`（dual，默认成员 `_action`/`_Action`）、`ICommonDialogEvents` |
| 接口成员 | 76 | Get/Let 重载、参数方向/可选标志/类型名；含 `Action`、`FileName`、`Filter`、`Flags`、六个 `Show*`、`hDC` 等 |
| CoClass | 2 | `CommonDialog`、`CommonDialog2`（均为 `MSComDlg.CommonDialog.1`，默认接口 `ICommonDialog`，事件源 `ICommonDialogEvents`） |
| 枚举 | 7（102 成员） | `FileOpenConstants`、`FontsConstants`、`ColorConstants`、`PrinterConstants`、`ErrorConstants`、`ActionConstants`、`HelpConstants` 等 `cdl*` 常量 |

注：真库里 `hDC` 是 `Variant`（不是 `OLE_HANDLE`），所以本库 **0 个 LongPtr 槽位**；
`OLE_HANDLE → LongPtr` 的 b1000 投影不改变本库任何成员。

## 无 OCX 回退机制

1. `scripts/gen_builtin_msdgl_sigs.ps1 -Tsv <tsv>` 从 C3 `--dump-com-sigs MSComDlg`
   输出机械生成 `src/com/builtin_msdgl_sigs.inc`（沿用 b1000 的 `TL/IF/IS/CC/MS/PS/EN/EM`
   解析，含 `source=` 事件源映射）。
2. `TypeLibParser::registerBuiltinMsdglTypelib()` 合成 `TypeLibResult`（`name=MSComDlg`、
   `version=1.2`、`tlbPath/canonPath="<builtin:mscomdlg>"`、`typeLibProjectName=MSComDlg`）。
3. `TypeLibParser::dropCachedMsdglTypelib()` 只按 `name/typeLibProjectName=="MSComDlg"`
   或路径含 `comdlg32.ocx` 剔除，不误删 `comdlg32.dll` 或其他带 comdlg 字样的库。
4. `runTypeLibImport` 在工程 `Object=` GUID、显式 `--typelib`、`typelibRefs`、`ocxCanonMap`
   中提到 `comdlg32.ocx`、`mscomdlg` 或 `{F9043C85-F6F2-101A-A3C9-08002B2F49FB}`，
   且缓存无 `CommonDialog` 时注入内建表。
5. 自测开关：`C3_TEST_NO_COMDLG_TLB=1` 强制剔除已载入真库并走内建表。

边界：单纯 `.bas` 文件、无任何工程/typelib 引用且未 `--typelib` 时不会主动注入本表
（与 b1000 MSCOMCTL 同口径，避免全局符号/发码漂移）。

## 验证与再生成

- 回归夹具：`tests/b1001_msdgl_typelib/B1001.vbp`（含
  `Object={F9043C85-F6F2-101A-A3C9-08002B2F49FB}#1.2#0; COMDLG32.OCX`）+ `Mod1001.bas`。
- 静态/对比/构建门：`scripts/check_b1001_msdgl_typelib.ps1`（接入
  `tests/run_tests.ps1` static shard，夹具已在 `check_vbp_fixture_census.ps1` 入册）：
  - R1：生成物标记、2/2/7/102 计数、0 LongPtr、`ShowOpen`/`Action`/`CancelError`、
    `cdlOFNAllowMultiselect=512`、`cdlCancel=32755`；
  - R2：默认 vs `C3_TEST_NO_COMDLG_TLB=1` 两腿 emit 逐字节相同；`ShowOpen` 调用、
    `Flags = 512|524288`、常量折叠（32755/2097152/20477）；无真库 x64 全量构建出 exe；
  - R3：全符号探针（2 个 `MSComDlg.<Coclass>` + 7 个枚举成员）两腿 emit 相同
    （本机找 `System32\COMDLG32.OCX` 或 VB6Mini 路径；都无时只跑内建腿）。
- 重新生成：
  1. `.build\C3.exe <任一.bas> --typelib "C:\Program Files (x86)\VB6Mini\lib\microsoft\COMDLG32.OCX" --dump-com-sigs MSComDlg > msdgl_sigs.tsv`
  2. `pwsh -File scripts\gen_builtin_msdgl_sigs.ps1 -Tsv msdgl_sigs.tsv`

## 已知噪声

带 `Option Explicit` 的夹具/探针里，`MSComDlg.<Enum>.<Member>` 三段限定常量会产生
`warning VB3001: 未声明的标识符: 'MSComDlg'`，且无真库时 VBP `Object=` 还会报
`warning VB4001: TypeLib not registered for CLSID/LibID: {F9043C85-...}`；两者在真库/内建
两腿均不影响退出码、常量折叠与 emit 一致性，检查脚本将 stderr 分流不判失败。
