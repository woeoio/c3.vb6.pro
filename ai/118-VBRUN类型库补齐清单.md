# VBRUN 类型库清单与 C3 补齐状态（b986）

> 数据源：`C:\Windows\SysWOW64\msvbvm60.dll` 的 PE 资源 `TYPELIB / id=3 / lang=1033`
> （VB6 对象浏览器里显示的 **VBRUN** 库）。用 `oleaut32!LoadTypeLibEx` +
> `ITypeLib`/`ITypeInfo` 逐枚转储（脚本过程见 `.temp/vbrun/dump_tlb.ps1`，
> 临时探针不进仓）。全库 **96 个类型**：**62 个枚举 / 593 枚枚举成员** +
> 34 个 dispatch/interface/coclass。

## 一、这次补了什么（b986）

| 缺口 | 修法 | 落点 |
|---|---|---|
| 236 枚 VBRUN 枚举成员没有裸常量（33 个枚举，扣掉 `addConstIfAbsent44` 里已有的 25 枚） | 逐枚举按 typelib 的 `VAR_DESC` 值补进常量表 | `src/semantics/builtin/builtin_consts_ext.inc` |
| `Enum.Member` 限定写发成未声明 `vb6_<Enum>_<Member>`（之前只特判了 `SystemColorConstants`） | 62 个枚举登记为内置 `EnumType` 符号，带 per-enum `enumMemberValues`；发码走既有 M22 `EnumType` 分支 | `src/common/vbrun_enums.hpp` + `src/semantics/semantic_analyzer_builtin.cpp` |
| `VBRUN.<Enum>.<Member>` 三段限定（Object Browser 里的写法） | 语义层放行限定符位 `VBRUN`；发码入口按同一张表折值 | `src/semantics/semantic_analyzer_util.cpp` + `src/backend/expr/cgen_expr_member.cpp` |
| `AmbientProperties` 16 个只读成员缺 9 个（LocaleID / MessageReflect / ScaleUnits / TextAlign / UIDead / ShowGrabHandles / ShowHatching / SupportsMnemonics / Palette） | 宿主伪成员表 +9 行 + RTL 全局/初始化；运行期口径：LocaleID=`GetUserDefaultLCID()`、ScaleUnits=`"Twips"`、其余 False/0/NULL | `src/common/host_pseudo.hpp`、`vb6rtl_userctl.h`、`vb6rtl_com.c`、`vb6rtl.c` |

**单一权威**：`src/common/vbrun_enums.hpp`（62 枚举 / 593 成员，逐枚值取自
资源 #3）。语义注册、`VBRUN.` 三段折叠、静态哨兵都问它；裸常量值另在
`builtin_consts_ext.inc`，两处由 `scripts/check_vbrun_enums.ps1` 对表
（R3 要求每个成员都有裸常量定义）。

## 二、裸名与 per-enum 值的历史差异（保持裸名不动）

C3 旧表里有 12 枚裸常量与 VBRUN typelib 不一致。它们是历史值，本刀为了
零回归**不改裸名**；限定写法（`Enum.Member` / `VBRUN.Enum.Member`）从
per-enum 表取值，因此与 typelib 一致。裸名值留待单独一刀评估：

| 枚举 | 成员 | typelib 值 | C3 旧裸名值 |
|---|---|---|---|
| AsyncReadConstants | vbAsyncReadForceUpdate | 16 | 4 |
| DragConstants | vbCancel | 0 | 2（来自 MsgBox 常量） |
| SystemColorConstants | vbWindowText | -2147483640 | -2147483639 |
| FormBorderStyleConstants | vbFixedToolWindow | 4 | 5（与下一条互换） |
| FormBorderStyleConstants | vbSizableToolWindow | 5 | 4 |
| DrawModeConstants | vbBlackness | 1 | 66 |
| DrawModeConstants | vbWhiteness | 16 | 16711782 |
| DrawStyleConstants | vbDot | 2 | 46 |
| RasterOpConstants | vbSrcInvert | 6684742 | 5588696 |
| ParentControlsType | vbNoExtender | 0 | 2 |
| HitResultConstants | vbHitResultHit | 3 | 2 |
| OLEDropEffectConstants | vbDropEffectScroll | -2147483648 | 0x80000000（同值） |

## 三、VBRUN 的 62 个枚举（全部已进权威表）

PaletteModeConstants, AsyncTypeConstants, AsyncReadConstants,
AsyncStatusCodeConstants, LogEventTypeConstants, QueryUnloadConstants,
ZOrderConstants, ShiftConstants, MouseButtonConstants,
ApplicationStartConstants, ScrollBarConstants, ShapeConstants,
PictureTypeConstants, ComboBoxConstants, MultiSelectConstants,
DataErrorConstants, DataValidateConstants, DataBOFconstants,
DataEOFConstants, RecordsetTypeConstants, DefaultCursorTypeConstants,
VariantTypeConstants, LinkErrorConstants, LinkModeConstants,
OldLinkModeConstants, ClipBoardConstants, DragOverConstants, DragConstants,
DragModeConstants, OLEDropEffectConstants, OLEDragConstants, OLEDropConstants,
FormShowConstants, FormArrangeConstants, FormWindowStateConstants,
KeyCodeConstants, MenuAccelConstants, ColorConstants, SystemColorConstants,
AlignConstants, AlignmentConstants, FormBorderStyleConstants,
BorderStyleConstants, MousePointerConstants, DrawModeConstants,
StartUpPositionConstants, DrawStyleConstants, FillStyleConstants,
ScaleModeConstants, OLEContainerConstants, MenuControlConstants,
PrinterObjectConstants, RasterOpConstants, CheckBoxConstants,
LoadResConstants, ButtonConstants, ListBoxConstants, ParentControlsType,
LoadPictureSizeConstants, LoadPictureColorConstants, HitResultConstants,
LogModeConstants.

成员总数：62 枚举 / 593 成员；`ColorConstants(8)`、`KeyCodeConstants(100)`、
`MenuAccelConstants(75)`、`PrinterObjectConstants(65)`、`OLEContainerConstants(34)`、
`SystemColorConstants(29)` 等均为 typelib 原值。

## 四、VBRUN 的 34 个类/接口与 C3 覆盖

| 类型 | 成员（已去掉 IDispatch 七件套） | C3 状态 |
|---|---|---|
| PropertyBag / _PropertyBag / PropertyBag_VB5 | ReadProperty / WriteProperty / Contents | 已有（`uc_propbag.c`） |
| DataObject / DataObjectFiles | Clear / SetData / GetData / GetFormat / Files；Item/Count/Add/Clear/Remove | 已有（P20-44 OLE 拖放路径） |
| AmbientProperties | 16 个只读成员 | **本次补满 16/16** |
| SelectedControls | Count / Item / _NewEnum | PropertyPage 路径已有（Fix 153） |
| ParentControls | Count / Item / _NewEnum / ParentControlsType | 集合已有；ParentControlsType 未单独建模 |
| ContainedControls | Count / Item / _NewEnum | 已有（`uc_controls.c`） |
| AsyncProperty / AsyncProperty_VB5 | Value / AsyncType / PropertyName / Target / BytesRead / BytesMax / Status / StatusCode | 已有（b983 `uc_host.c`） |
| LicenseInfo / Licenses | ProgId / LicenseKey；Item/Count/Add/Clear/Remove | **未建模** |
| Hyperlink | GoForward / GoBack / NavigateTo | **未建模**（UserDocument 场景） |
| DataBindings / DataBinding / DataMembers | 数据绑定相关（22/10/7 余成员） | **未建模** |
| EventParameter / EventParameters / EventInfo | 事件参数对象 | **未建模**（VB6 内部对象） |
| _DClass / _DDataBoundClass / _DDataSourceClass / _DDataBoundAndDataSourceClass / _DPersistableClass / _DPersistableDataSourceClass / _DDataBound… 等隐藏接口、IClassModuleEvt / IDataSourceClassEvt / IPersistable… / IProjectControl / IVbeRuntimeHost | 内部事件接口 | 不属于用户代码面，不建模 |

> 说明：VBRUN 里另有 12 个只剩隐藏事件/基础接口（`IHidden*` 一类）的
> 类型，不构成语言级可见成员；C3 的 `EventParameter(s)`/`EventInfo` 静态
> 辅助类仅在 `UserControl` 事件派发内部出现。

## 五、判据

- 夹具：`tests/b986_vbrun_enum/VbrunEnum.bas`（裸名新常量、限定枚举、
  `VBRUN.` 三段、枚举作形参类型）+ `tests/b986_vbrun_ambient/`（x64/x86 运行，
  UserControl 读 9 个新 Ambient 成员并打印确定读数）。
- 静态哨兵：`scripts/check_vbrun_enums.ps1`（表形状 62/593、12 枚钉值、
  593 个裸常量全覆盖、语义/发码接线、9 个 Ambient 行与 RTL、夹具登记）。
- `scripts/check_host_pseudo_table.ps1` 行数 73 → 82。
