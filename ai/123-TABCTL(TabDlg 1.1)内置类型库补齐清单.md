# TabDlg 1.1（TABCTL32.OCX）内置类型库补齐清单（b1002）

数据源：`C:\Program Files (x86)\VB6Mini\lib\microsoft\TABCTL32.OCX`
（本机 `C:\Windows\System32\TABCTL32.OCX` 同库），TypeLib `TabDlg` 1.1，
VBP `Object=` GUID `{BDC217C8-ED16-11CD-956C-0000C04E4C0A}`。

背景：SSTab 控件本体已由 C3 RTL 原生实现（`FrmControlType::SSTab` →
`src/rtl/core/vb6forms/vb6forms_sstab.c`，既有夹具 `tests/b952_sstab_caption_width`），
但类型库面此前依赖真 OCX：无 OCX 的机器上 `TabDlg.SSTab` / `ISSTabCtl`
（含 `hWnd`）/ 事件源 `DSSTabCtlEvents` 与 8 个 `ss*` 枚举会缺符号。
b1002 补上内建签名表，使控件与类型库都脱离 OCX。

## 覆盖内容

由真库 dump 机械生成 `src/com/builtin_tabdlg_sigs.inc`：

| 类别 | 数量 | 说明 |
| --- | ---: | --- |
| 接口 | 4 | `IVBDataObject`、`IVBDataObjectFiles`（默认成员 `item`/`Item`）、`ISSTabCtl`（dual，默认成员 `_tab`/`_Tab`）、`DSSTabCtlEvents` |
| 接口成员 | 101 | SSTab 的 Tab/Tabs/TabsPerRow/Rows/Style/TabOrientation/OLEDropMode/ShowFocusRect/WordWrap/TabCaption/OLEDrag/hWnd 等，以及 DataObject/Files 项与事件 |
| CoClass | 4 | `DataObject`、`DataObjectFiles`、`SSTab`、`SSTab2`（后两者 `TabDlg.SSTab.1`，默认接口 `ISSTabCtl`，事件源 `DSSTabCtlEvents`） |
| 枚举 | 8（54 成员） | `OLEDropConstants`、`DragOverConstants`、`ClipBoardConstants`、`OLEDropEffectConstants`、`ErrorConstants`、`MousePointerConstants`、`TabOrientationConstants`、`StyleConstants`；如 `ssStylePropertyPage=1`、`ssTabOrientationBottom=1`、`ssOLEDropManual=1`、`ssInvalidPicture=481` |

## 64 位句柄

真库 `ISSTabCtl.hWnd` 是 `OLE_HANDLE`，经 b1000 的
`src/com/typelib_parser_desc.cpp::mapTypeDesc` 别名投影为 `Vb6Type::LongPtr`。
生成表共有 **2 处 `Vb6Type::LongPtr`**（getter 返回 + putter 的 `p0` 参数；putter 返回 Empty）。
x64 发码：`h = vb6_VariantToLongPtr(vb6_VariantFromComResult(vb6_ComGetProp(s, L"hWnd")))`、
`s.hWnd = h` 走 `vb6_ComPackLongPtr(h)`，局部变量为 `intptr_t h`。

## 无 OCX 回退机制

1. `scripts/gen_builtin_tabdlg_sigs.ps1 -Tsv <tsv>` 从 C3
   `--dump-com-sigs TabDlg` 输出机械生成 `src/com/builtin_tabdlg_sigs.inc`。
2. `TypeLibParser::registerBuiltinTabdlgTypelib()` 合成 `TypeLibResult`
   （`name=TabDlg`、`version=1.1`、`tlbPath/canonPath="<builtin:tabdlg>"`、
   `typeLibProjectName=TabDlg`）。
3. `TypeLibParser::dropCachedTabdlgTypelib()` 只按 `name/typeLibProjectName=="TabDlg"`
   或路径含 `tabctl32.ocx` 剔除，不误删其他 tab 库/系统 DLL。
4. `runTypeLibImport` 在工程 `Object=` GUID、显式 `--typelib`、`typelibRefs`、`ocxCanonMap`
   中提到 `tabctl32.ocx`、`tabdlg` 或 `{BDC217C8-ED16-11CD-956C-0000C04E4C0A}`，
   且缓存无 `SSTab` 时注入内建表。
5. 自测开关：`C3_TEST_NO_TABCTL_TLB=1` 强制剔除已载入真库并走内建表。

边界：单纯 `.bas` 文件、无任何工程/typelib 引用且未 `--typelib` 时不会主动注入本表
（与 b1000/b1001 同口径，避免全局符号/发码漂移）。

## 验证与再生成

- 回归夹具：`tests/b1002_tabdlg_typelib/B1002.vbp`（含
  `Object={BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0; TABCTL32.OCX`）+ `Mod1002.bas`。
- 静态/对比/构建门：`scripts/check_b1002_tabdlg_typelib.ps1`（接入
  `tests/run_tests.ps1` static shard，夹具已在 `check_vbp_fixture_census.ps1` 入册）：
  - R1：生成物标记、4/4/8/54 计数、2 处 LongPtr、`hWnd` getter/param、`OLEDrag`、
    `Tab`/`TabCaption`、`ssStylePropertyPage=1`、`ssInvalidPicture=481`；
  - R2：默认 vs `C3_TEST_NO_TABCTL_TLB=1` 两腿 emit 逐字节相同（128 行）；`OLEDrag` 调用、
    `TabCaption` BSTR 设置、`hWnd` 读写走 LongPtr、`ssInvalidPicture` 折叠为 481；
    无真库 x64 全量构建出 `B1002Tabdlg.exe`；
  - R3：全符号探针（4 个 `TabDlg.<Coclass>` + 8 个枚举成员）两腿 emit 相同
    （本机找 `System32\TABCTL32.OCX` 或 VB6Mini 路径；都无时只跑内建腿）。
- 既有 `tests/b952_sstab_caption_width/B952SSTab.vbp` 在默认/`C3_TEST_NO_TABCTL_TLB=1`
  两腿 emit 逐字节相同（444 行），确认原生 SSTab 窗体路径未回归。
- 重新生成：
  1. `.build\C3.exe <任一.bas> --typelib "C:\Program Files (x86)\VB6Mini\lib\microsoft\TABCTL32.OCX" --dump-com-sigs TabDlg > tabdlg_sigs.tsv`
  2. `pwsh -File scripts\gen_builtin_tabdlg_sigs.ps1 -Tsv tabdlg_sigs.tsv`

## 已知噪声

带 `Option Explicit` 的夹具/探针里，`TabDlg.<Enum>.<Member>` 三段限定常量会产生
`warning VB3001: 未声明的标识符: 'TabDlg'`，但不影响退出码、常量折叠与 emit 一致性；
检查脚本将 stderr 分流不判失败。
