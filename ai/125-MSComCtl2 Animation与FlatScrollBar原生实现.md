# b1004 — MSComCtl2 Animation / FlatScrollBar 原生实现

## 目标
在 b1003 补齐 MSComCtl2 内建类型库符号（无 MSCOMCT2.OCX 也能声明/编译）的基础上，
给 `MSComCtl2.Animation` 与 `MSComCtl2.FlatScrollBar` 补上**原生窗口宿主**，
不再只停留在签名层面；x86 / x64 与无 OCX/无内建 TypLib 回退两腿都要能编译运行。

## 接线点
- `src/project/frm_parser.hpp`：`FrmControlType::Animation`、`FrmControlType::FlatScrollBar`。
- `src/project/frm_parser_util.cpp`：
  - `parseControlType` 识别 `flatscrollbar` / `animation`；
  - `controlTypeToWin32Class`：`Animation -> SysAnimate32`、`FlatScrollBar -> SCROLLBAR`；
  - `controlTypeToVb6Name`：`Animation` / `FlatScrollBar`。
- `src/backend/cgen_base.cpp`：控件类型名映射表新增 animation / flatsb / flatscrollbar。
- `src/backend/cgen_util_ctrl.cpp`：
  - `animationStyleBits`：`ACS_CENTER=1` / `ACS_TRANSPARENT=2` / `ACS_AUTOPLAY=4`，
    默认 `BackStyle=0`（Transparent）、`Center=False`、`AutoPlay=False`；
  - `flatScrollBarStyleBits`：`Orientation=0` 垂直 -> `SBS_VERT(1)`，`1` 水平 -> `SBS_HORZ(0)`；
  - 读/写属性表、类型表、默认成员（FlatScrollBar 的 `Value` 为默认属性，类型 `Integer`）、
    零参/一参方法表，以及两条创建路共用的 `emitAnimationDesignTimeInit` /
    `emitFlatScrollBarDesignTimeInit`；
  - TabStop 排除、清标题列表、控件类型样式位；
  - Animation.Play 带 1..3 个可选实参时在 `cgen_expr_call_com_bind.inc` 单独改道，
    补默认值（RepeatCount=-1、StartFrame=0、EndFrame=-1）后调 `vb6_Anim_Play`。
- 创建路：`cgen_form_ctrl_style_apply.inc`（顶层）与 `cgen_form_frame_menu.inc`
  （Frame/PictureBox/SSTab 容器子控件）同时接入创建样式位与设计期 Init。
- 事件派发：`cgen_form_wndproc_dispatch.inc` 的 WM_HSCROLL/WM_VSCROLL 收集与 arm
  纳入 `FlatScrollBar`，复用标准 SCROLLBAR 的 `vb6_ScrollBarApplyNotify` → `_Scroll`/`_Change`。
- 资源登记四处：`src/driver/c3rtl.rc`(275/276)、`src/driver/rtl_embedded.hpp`
  (`RTL_VB6FORMS_ANIMATION_C=275` / `RTL_VB6FORMS_FLATSB_C=276`)、
  `src/driver/rtl_embedded.cpp`、`src/driver/driver_link.cpp`；
  构建清单：`CMakeLists.txt`、`scripts/build_rtl_libs.ps1`。
- 设计器属性消费白名单：`cgen_form.cpp` 的 `c3BaselineUsed` 补 AutoPlay/Center/
  Appearance/Arrows/OLEDropMode/LargeChange/SmallChange，避免刀A误报未消费。

## RTL（不依赖 MSCOMCT2.OCX）
- `src/rtl/core/vb6forms/vb6forms_animation.c`
  - 窗口：comctl32 `SysAnimate32`（`vb6forms.c` 已请求 `ICC_ANIMATE_CLASS`）；
  - 属性：AutoPlay/Center/BackStyle 直改 `GWL_STYLE` 样式位并读回；BackColor 复用
    `vb6_Get/SetControlBackColor`；Transparent 时挂 `VB6_BackStyle0` 走父窗
    `WM_CTLCOLORSTATIC` 的透明空刷，Opaque 时走实心背景刷；
  - 方法：`Open` -> `ACM_OPEN`，`Play` -> `ACM_PLAY`（RepeatCount<0/缺省按 0xFFFF
    连续循环，EndFrame<0 按 0xFFFF），`PlayDefaults`、`Stop`、`Close`、`AboutBox`；
    `OLEDrag` 由既有 callee_member 通用 OLE 拖放通道接管；`OLEDropMode=1` 时创建链
    既有 `vb6_OLEDrop_Register` 注册为放置目标。
- `src/rtl/core/vb6forms/vb6forms_flatsb.c`
  - 窗口：标准 `SCROLLBAR` 类（不是 OCX 窗口），创建后清除 `vb6_InstallScrollBarSubclass`
    可能给极小尺寸挂上的自绘子类，并关主题保持经典滚动条外观；
  - 值面：Min/Max/Value/SmallChange/LargeChange 直接复用 `vb6forms_scroll.c` 的
    SCROLLBAR 通道（含程序化 Value 写引发的 Change 通知）；
  - 自身属性：Appearance/Arrows 存储在窗口属性；Orientation 通过 SBS_VERT/SBS_HORZ
    样式位切换并读回；方法 AboutBox/Refresh。

## 夹具与门
- `tests/ctrlmscomct2/Ms2App.vbp` + `Ms2Form.frm` + `AnimationDemo.avi`：
  - 顶层 an1/an2、fs1/fs2，以及 Frame 容器内 an3/fs3；
  - 覆盖设计期值、默认值、运行期改写、类型（Boolean/Long/Integer）、hWnd LongPtr；
  - Animation `Open/Play/Stop/Close`（真实 AVI，若随 exe 部署）、Click 子类化事件；
  - FlatScrollBar 运行期 Value 引发的 `Change`，以及合成 WM_VSCROLL(SB_THUMBTRACK)
    引发的 `Scroll` 与值更新；`Refresh`。
- `tests/run_tests.ps1`：
  - VBP 表新增 `ctrlmscomct2`(x64) 与 `ctrlmscomct2_x86`(x86)；
  - `Test-EmitcShape ms2_emitc_native` 钉窗口类、两条创建路 Init 实参、方法/子类发码；
  - 静态分片新增 `Test-Ms2Native` 调 `scripts/check_b1004_mscomct2_native.ps1`；
  - `Test-Vbp` 便携部署扩展名补 `avi`。
- `scripts/check_b1004_mscomct2_native.ps1`：R1 接线静态、R2 在
  `C3_TEST_NO_MSCOMCT2_TLB=1` 下 x64/x86 全量构建并运行夹具核判据、R3 emit 形状与
  默认/无内建 TypLib 逐字节一致。
- `scripts/check_rtl_proto_arity.ps1`：`controlZeroArgMethod` 行数门 26 -> 32
  （新增 Animation close/stop/aboutbox/play 与 FlatScrollBar aboutbox 等）。

## 边界
- FlatScrollBar 的 Appearance（fsb3D/fsbFlat/fsbTrack3D）与 Arrows 已可读写保存，
  但视觉仍为标准 Win32 经典滚动条；未实现主题级自绘皮肤差异。
- Animation 的 `Play` 可选参数按位置数值形接 1..3 个，不支持跳过中间逗号或命名实参。
- Animation OLEDrag 走既有通用 DataObject 通道；本夹具不触发真实拖放（避免阻塞）。
- 设计期 `_ExtentX/_ExtentY` 仍由既有 `[C3_DESIGN_PROP_UNHANDLED]` 曝光（非阻塞）。
