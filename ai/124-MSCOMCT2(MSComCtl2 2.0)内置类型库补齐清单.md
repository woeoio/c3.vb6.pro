# MSComCtl2 2.0（MSCOMCT2.OCX）内置类型库补齐清单（b1003）

数据源：`C:\Program Files (x86)\VB6Mini\lib\microsoft\MSCOMCT2.OCX`
（本机 `C:\Windows\System32\MSCOMCT2.OCX` 同库），TypeLib `MSComCtl2` 2.0，
VBP `Object=` GUID `{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}`。

背景：MSCOMCT2.OCX 提供 `Animation`、`UpDown`、`MonthView`、`DTPicker`、
`FlatScrollBar` 五个控件，以及 `DataObject` / `DataObjectFiles` 两个辅助类型。
其中 `UpDown`、`MonthView`、`DTPicker` 已有原生 RTL 控件实现；`Animation` 与
`FlatScrollBar` 目前仍未有原生控件本体（本轮只补类型库符号，不等于控件窗体
宿主已原生实现）。此前这些类型/事件源/枚举在无 OCX 的机器上都会缺符号，
b1003 补上内建签名表，使类型库面脱离 OCX 注册与文件依赖。

## 覆盖内容

由真库 dump 机械生成 `src/com/builtin_mscomct2_sigs.inc`：

| 类别 | 数量 | 说明 |
| --- | ---: | --- |
| 接口 | 12 | `IVBDataObject`、`IVBDataObjectFiles`（默认成员 `item`/`Item`）、`IAnimation`、`DAnimationEvents`、`IUpDown`（默认 `value`/`Value`）、`DUpDownEvents`、`IMonthView`（默认 `_value`/`_Value`）、`DMonthViewEvents`、`IDTPicker`（默认 `_value`/`_Value`）、`DDTPickerEvents`、`IFlatSB`（默认 `_value`/`_Value`）、`DFlatSBEvents` |
| 接口成员 | 337 | 12 个接口（含 5 个事件源接口）的全部方法/属性/事件 |
| CoClass | 13 | `DataObject`、`DataObjectFiles`、`Animation`/`Animation2`/`Animation3`（ProgID `MSComCtl2.Animation.2`，默认接口 `IAnimation`，事件源 `DAnimationEvents`）、`UpDown`/`UpDown2`（`MSComCtl2.UpDown.2`，`IUpDown`，`DUpDownEvents`）、`MonthView`/`MonthView2`（`MSComCtl2.MonthView.2`，`IMonthView`，`DMonthViewEvents`）、`DTPicker`/`DTPicker2`（`MSComCtl2.DTPicker.2`，`IDTPicker`，`DDTPickerEvents`）、`FlatScrollBar`/`FlatScrollBar2`（`MSComCtl2.FlatScrollBar.2`，`IFlatSB`，`DFlatSBEvents`） |
| 枚举 | 17（132 成员） | `OLEDropConstants`、`DragOverConstants`、`ClipBoardConstants`、`OLEDropEffectConstants`、`ErrorConstants`、`AppearanceConstants`、`BorderStyleConstants`、`MousePointerConstants`、`OrientationConstants`、`BackStyleConstants`、`AlignmentConstants`、`DayConstants`、`MonthConstants`、`MonthViewHitTestAreas`、`FormatConstants`、`FlatScrollBarAppearanceConstants`、`ArrowsConstants`；如 `cc2CFRTF=-16639`、`mvwDecember=12`、`mvwTodayLink=12`、`dtpTime=2`、`fsb3D=0` |

## 64 位句柄

真库 `IAnimation.hWnd`、`IUpDown.hWnd`、`IMonthView.hWnd`、`IDTPicker.hWnd`、
`IFlatSB.hWnd` 为 `OLE_HANDLE`，经 b1000 的
`src/com/typelib_parser_desc.cpp::mapTypeDesc` 别名投影为 `Vb6Type::LongPtr`。
`IAnimation`/`IUpDown` 只有 getter（各 1 槽）；`IMonthView`/`IDTPicker`/`IFlatSB`
有 getter + putter 参数 `p0`（各 2 槽），生成表共有 **8 处 `Vb6Type::LongPtr`**。
x64 发码：`h = vb6_VariantToLongPtr(vb6_VariantFromComResult(vb6_ComGetProp(a, L"hWnd")))`、
`m.hWnd = h`/`dt.hWnd = h`/`f.hWnd = h` 走 `vb6_ComPackLongPtr(h)`，局部变量为 `intptr_t h`。

## 无 OCX 回退机制

1. `scripts/gen_builtin_mscomct2_sigs.ps1 -Tsv <tsv>` 从 C3
   `--dump-com-sigs MSComCtl2` 输出机械生成 `src/com/builtin_mscomct2_sigs.inc`。
2. `TypeLibParser::registerBuiltinMscomct2Typelib()` 合成 `TypeLibResult`
   （`name=MSComCtl2`、`version=2.0`、`tlbPath/canonPath="<builtin:mscomct2>"`、
   `typeLibProjectName=MSComCtl2`）。
3. `TypeLibParser::dropCachedMscomct2Typelib()` 只按 `name/typeLibProjectName=="MSComCtl2"`
   或路径含 `mscomct2.ocx` 剔除，不误删 `MSCOMCTL.OCX`（`mscomctl.ocx`）或其他系统库。
4. `runTypeLibImport` 在工程 `Object=` GUID、显式 `--typelib`、`typelibRefs`、`ocxCanonMap`
   中提到 `mscomct2.ocx`、`mscomctl2` 或 `{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}`，
   且缓存无 `DTPicker` 时注入内建表。
5. 自测开关：`C3_TEST_NO_MSCOMCT2_TLB=1` 强制剔除已载入真库并走内建表。

边界：单纯 `.bas` 文件、无任何工程/typelib 引用且未 `--typelib` 时不会主动注入本表
（与 b1000/b1001/b1002 同口径，避免全局符号/发码漂移）。

## 验证与再生成

- 回归夹具：`tests/b1003_mscomct2_typelib/B1003.vbp`（含
  `Object={86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0; MSCOMCT2.OCX`）+ `Mod1003.bas`。
- 静态/对比/构建门：`scripts/check_b1003_mscomct2_typelib.ps1`（接入
  `tests/run_tests.ps1` static shard，夹具已在 `check_vbp_fixture_census.ps1` 入册）：
  - R1：生成物标记、13/12/17/132 计数、8 处 LongPtr、`hWnd` getter/param、`Open`、
    `Files`、`SetData`、`Item`、`CustomFormat`、`fsb3D=0`、`mvwDecember=12`、
    `cc2CFRTF=-16639`；
  - R2：默认 vs `C3_TEST_NO_MSCOMCT2_TLB=1` 两腿 emit 逐字节相同（230 行）；
    `Animation.OLEDrag` 调用、`Open` BSTR 打包、`DTPicker.CustomFormat` BSTR 设置、
    `hWnd` 读走 `VariantToLongPtr`、`MonthView`/`DTPicker`/`FlatScrollBar` 的 `hWnd`
    写走 `ComPackLongPtr`、`cc2CFRTF`/`mvwDecember`/`dtpTime` 折叠；
    无真库 x64 全量构建出 `B1003Mscomct2.exe`（另验证 x86 两腿 emit 也逐字节相同，
    x86 全量构建出 exe）；
  - R3：全符号探针（13 个 `MSComCtl2.<Coclass>` + 17 个枚举成员）两腿 emit 相同
    （本机找 `System32\MSCOMCT2.OCX` 或 VB6Mini 路径；都无时只跑内建腿）。
- 重新生成：
  1. `.build\C3.exe <任一.bas> --typelib "C:\Program Files (x86)\VB6Mini\lib\microsoft\MSCOMCT2.OCX" --dump-com-sigs MSComCtl2 > mscomct2_sigs.tsv`
  2. `pwsh -File scripts\gen_builtin_mscomct2_sigs.ps1 -Tsv mscomct2_sigs.tsv`

## 已知噪声

带 `Option Explicit` 的夹具/探针里，`MSComCtl2.<Enum>.<Member>` 三段限定常量会产生
`warning VB3001: 未声明的标识符: 'MSComCtl2'`，但不影响退出码、常量折叠与 emit 一致性；
检查脚本将 stderr 分流不判失败。
