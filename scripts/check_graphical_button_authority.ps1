#!/usr/bin/env powershell
# check_graphical_button_authority.ps1 - 账 #305 第394刀 结构哨兵 (Graphical OptionButton/CheckBox 自绘)
#
# 症状 (CheckBoxCombo 1.4.1 demo, 用户反馈 + 本会话 PrintWindow 抓屏坐实):
#   optBackColor/optForeColor 两排 Style=1 'Graphical 小色块, 设计器写了各自 BackColor,
#   但 C3 里全被主题画成一片灰按钮 (原生 BS_AUTORADIOBUTTON|BS_PUSHLIKE 不读 BackColor)。
#
# 修法 (本哨兵锁的不变量):
#   1) 判据 isGraphicalButtonCtrl 一处收口 (非虚方法, 不改 CCodeGen 数据布局)。
#   2) controlNeedsSubclass 纳入图形钮 => 无事件的 graphical 钮也建子过程 (才有 WM_PAINT 拦点)。
#   3) 两趟 SubclassInfo 填充都置 isGraphical (顶层 loop A + 递归 loop B, 两条创建路同口径)。
#   4) 子过程体只为 isGraphical 控件发 WM_ERASEBKGND/WM_PAINT 两臂, 转调**单一** RTL 出口
#      vb6_PaintGraphicalButton (填 vb6_GetControlBackColor + BM_GETCHECK 画凸/凹仿选中态)。
#   5) **刻意不用 BS_OWNERDRAW**: 它在 style 类型位与 BS_AUTORADIOBUTTON/BS_AUTOCHECKBOX 互斥,
#      会把原生单选分组/选中语义整条拆掉。本刀只换绘制、保留原生类型位, 所以全 RTL+backend
#      任何地方都不该出现 BS_OWNERDRAW —— 这条反向钉防将来误改。
#
# 运行时 (色块上色 + 选中凹陷) 由 PrintWindow 抓屏 + 用户真机目视验 (与 393 色值刀同法), 进账本 A/B;
# 本哨兵锁发码/RTL 形状, 防将来重构静默拆掉。PS5.1 可解析 (带 BOM), 由 run_tests [STATIC] 片调用。
param(
    [string]$RepoRoot = (Split-Path -Parent $PSScriptRoot)
)
$ErrorActionPreference = 'Stop'
$fail = @()
$sep = [IO.Path]::DirectorySeparatorChar

function Load([string]$rel) {
    $p = Join-Path $RepoRoot ($rel.replace('/', $sep))
    if (-not (Test-Path $p)) { Write-Output ('FAIL: missing ' + $p); exit 1 }
    return [IO.File]::ReadAllText($p).Replace("`r`n", "`n")
}
function CodeOf([string]$txt) {
    $out = New-Object System.Text.StringBuilder
    foreach ($ln in $txt.Split([char]10)) {
        $cut = $ln.IndexOf('//')
        if ($cut -ge 0) { [void]$out.Append($ln.Substring(0, $cut)) } else { [void]$out.Append($ln) }
        [void]$out.Append([char]10)
    }
    return $out.ToString()
}
function C([string]$lit, [string]$txt) { return ([regex]::Matches($txt, [regex]::Escape($lit))).Count }
function Want([string]$rule, [int]$got, [int]$expect, [string]$why) {
    if ($got -ne $expect) { $script:fail += ($rule + ' = ' + $got + ' (want ' + $expect + '): ' + $why) }
}

# 1) 判据一处收口: 声明 + 定义各一枚
$helpers = CodeOf (Load 'src/backend/detail/util/cgen_helpers.inc')
$util    = CodeOf (Load 'src/backend/cgen_util_ctrl.cpp')
Want 'G1-decl'  (C 'bool isGraphicalButtonCtrl(const FrmControl& ctrl) const;' $helpers) 1 'isGraphicalButtonCtrl declared once in the CCodeGen header'
Want 'G1-def'   (C 'bool CCodeGen::isGraphicalButtonCtrl(const FrmControl& ctrl) const {' $util) 1 'isGraphicalButtonCtrl defined once (single owner)'

# 2) controlNeedsSubclass 纳入图形钮
Want 'G2-needs' (C 'if (isGraphicalButtonCtrl(ctrl)) return true;' $util) 1 'controlNeedsSubclass must subclass graphical buttons (even event-less ones get the paint hook)'

# 3) 两趟 SubclassInfo 填充都置 isGraphical
$sub = CodeOf (Load 'src/backend/detail/module/cgen_form_wndproc_subclass.inc')
Want 'G3-populate-two' (C 'info.isGraphical = isGraphicalButtonCtrl(' $sub) 2 'both creation paths (loop A top + loop B recursive child) must set isGraphical'

# 4) 只为 isGraphical 控件发 WM_PAINT/WM_ERASEBKGND, 转调单一出口
Want 'G4-guard'   (C 'if (info.isGraphical) {' $sub) 1 'paint arms gated by isGraphical, emitted once'
Want 'G4-paint'   (C 'vb6_PaintGraphicalButton(hwnd); return 0;' $sub) 1 'subproc WM_PAINT forwards to the single RTL painter'
Want 'G4-erase'   (C 'if (msg == WM_ERASEBKGND) return 1;' $sub) 1 'graphical button suppresses default erase (self-paints)'
# 单一出口: RTL 定义 1 + 头声明 1
$rtl  = CodeOf (Load 'src/rtl/core/vb6forms/vb6forms_ctrl.c')
$phdr = CodeOf (Load 'src/rtl/core/vb6forms/vb6forms_prop.h')
Want 'U1-painter-def' (C 'void vb6_PaintGraphicalButton(HWND hwnd) {' $rtl) 1 'the painter has exactly one definition'
Want 'U1-painter-decl' (C 'void vb6_PaintGraphicalButton(HWND hwnd);' $phdr) 1 'the painter is declared once (visible to generated code)'
# 选中态靠原生 BM_GETCHECK (不是自存旗标) —— 保住原生分组语义
Want 'U2-bmgetcheck' (C 'SendMessageW(hwnd, BM_GETCHECK, 0, 0)' $rtl) 1 'selected state read from the native radio check (BS_AUTORADIOBUTTON kept)'

# 5) 反向钉: 全 backend+rtl 不得引入 BS_OWNERDRAW (会拆掉原生单选分组)
$backend_all = $helpers + $util + $sub
Want 'R1-no-ownerdraw-backend' (C 'BS_OWNERDRAW' $backend_all) 0 'graphical paint must NOT switch to BS_OWNERDRAW (mutually exclusive with BS_AUTORADIOBUTTON type bits)'
Want 'R1-no-ownerdraw-rtl' (C 'BS_OWNERDRAW' $rtl) 0 'RTL must not use BS_OWNERDRAW for this fix'

# 本哨兵自己的登记
$rt = Load 'tests/run_tests.ps1'
Want 'R7-self-registered' (C 'function Test-GraphicalButtonAuthority' $rt) 1 'one owner function'
Want 'R7-self-invoked' (C 'Test-GraphicalButtonAuthority' $rt) 2 'one definition + one call site'

if ($fail.Count -gt 0) {
    foreach ($m in $fail) { Write-Output ('FAIL ' + $m) }
    Write-Output ('FAIL check_graphical_button_authority: ' + $fail.Count + ' rule(s) broken')
    exit 1
}
Write-Output 'PASS check_graphical_button_authority: owner=1 needs=1 populate=2 guard=1 paint=1 erase=1 rtldef=1 rtldecl=1 getcheck=1 no-ownerdraw=0'
exit 0
