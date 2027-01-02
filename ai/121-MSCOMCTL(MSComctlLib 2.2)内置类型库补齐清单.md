# MSCOMCTL.OCX（MSComctlLib 2.2）内置类型库补齐清单（b1000）

数据源：`C:\Windows\System32\MSCOMCTL.OCX`，TypeLib `MSComctlLib` 2.2，
GUID `{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}`。
`MSComCtl2`（`{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}`）是另一库，本次不覆盖。

## 覆盖内容

由真库 dump 机械生成 `src/com/builtin_mscomctl_sigs.inc`（约 258KB）：

| 类别 | 数量 | 说明 |
| --- | ---: | --- |
| 接口 | 41 | 含 9 个事件源接口（DISPIDs / dual / dispatch / 默认成员 / IID） |
| 接口成员 | 1156 | 含 Get/Let/Set 重载、参数方向/可选标志/类型名 |
| CoClass | 49 | 真 ProgID / CLSID / 默认接口 / 事件源接口，含版本别名（ListView/2/3/4、TreeView/2/3/4、Toolbar/2/3、StatusBar/2/3、ImageList/2/3、ImageCombo/2 等） |
| 枚举 | 42（181 成员） | 含 `ListViewConstants`（`lvwIcon=0`、`lvwSmallIcon=1`、`lvwList=2`、`lvwReport=3`）等 |

注意：真库的枚举名是 `ListViewConstants`（不是旧注释里的 `ViewConstants`）。
`src/semantics/builtin/builtin_consts_ext.inc` 中既有的 5 个 `lvw*` 裸常量仍保留。

## 64 位句柄

`src/com/typelib_parser_desc.cpp::mapTypeDesc` 在 `TKIND_ALIAS` 分支遇到别名
`OLE_HANDLE` 直接映射为 `Vb6Type::LongPtr`；`VT_PTR`/`VT_BYREF` 透传也保留 LongPtr。
内建表中共 18 处 LongPtr 槽位，覆盖：

- `IListView/IStatusBar/IToolbar/ITabStrip/ITreeView/ISlider/IProgressBar/IImageCombo.hWnd`
- `IImageList.hImageList`
- `IImage.Draw` 的 `hDC` 参数

x64 下发码为 `vb6_VariantToLongPtr(...)` / `vb6_ComPackLongPtr(h)`，局部变量为 `intptr_t`。

## 无 OCX 回退机制

1. `--dump-com-sigs` 的 `CC` 行增加可选 `source=<事件源接口>`，末尾增加
   `EN <Enum> <count>` / `EM <Enum> <Member> <int64Value>`，生成器只依赖 C3 自身输出。
2. `scripts/gen_builtin_mscomctl_sigs.ps1 -Tsv <tsv>` 机械生成签名表。
3. `TypeLibParser::registerBuiltinMscomctlTypelib()` 注册合成 TypeLibResult；
   `dropCachedMscomctlTypelib()` 只剔除 `mscomctl.ocx` / `MSComctlLib`，不误删 `mscomctl2.ocx`。
4. `runTypeLibImport` 在工程 `Object=` GUID、显式 `--typelib` / typelibRefs / ocxCanonMap
   中提到 `mscomctl.ocx`、`mscomctllib` 或 `{831FDD16-...}` 且缓存中无 `ListView` 时注入内建表。
5. 自测开关：`C3_TEST_NO_MSCOMCTL_TLB=1` 强制剔除已载入真库并走内建表。

边界：单纯 `.bas` 文件、没有任何工程/typelib 引用且未 `--typelib` 时，不会主动注入本表
（避免全局符号/内存影响与发码漂移）；这种情况不属于 MSCOMCTL 工程引用路径。

## 验证与再生成

- 回归夹具：`tests/b1000_mscomctl_typelib/B1000.vbp` + `Mod1000.bas`。
- 静态/对比/构建门：`scripts/check_b1000_mscomctl_typelib.ps1`（已接入
  `tests/run_tests.ps1` static shard）：
  - R1：生成物标记、49/41/42 计数、18 处 LongPtr、`lvwReport=3`；
  - R2：默认 vs `C3_TEST_NO_MSCOMCTL_TLB=1` 两腿 emit 逐字节相同，且无真库 x64 全量构建；
  - R3：全符号探针（49 个 `MSComctlLib.<Coclass>` + 42 个枚举成员）两腿 emit 相同
    （无 OCX 的机器只跑内建腿）。
- 重新生成：
  1. `.build\C3.exe <任一.bas> --typelib C:\Windows\System32\MSCOMCTL.OCX --dump-com-sigs MSComctlLib > mscomctl_sigs.tsv`
  2. `pwsh -File scripts\gen_builtin_mscomctl_sigs.ps1 -Tsv mscomctl_sigs.tsv`

## 已知噪声

在带 `Option Explicit` 的夹具/探针里，`MSComctlLib.<Enum>.<Member>` 三段限定常量会
产生 `warning VB3001: 未声明的标识符: 'MSComctlLib'`（真库腿与内建腿一致），但常量值正常
折叠、退出码 0、两腿 emit 一致；检查脚本将 stderr 分流，不判失败。
