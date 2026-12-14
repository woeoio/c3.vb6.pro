#!/usr/bin/env powershell
# check_frame_label_color_authority.ps1 - 账 #305 第393刀 的结构哨兵
#
# 钉住「设计器 BackColor/ForeColor 应用到**容器内**控件运行期窗口」这条修复的三处不变量。
# 症状 (CheckBoxCombo 1.4.1 demo 实测, 用户反馈 + 本会话 PrintWindow 抓屏坐实):
#   (1) Frame1 应灰 (VB6 BTNFACE) 实白  —— groupbox 用**父窗**色填了内部;
#   (2) lblInfo/lblSelectedCount 应红/绿实黑 —— ① groupbox 子类**从不**处理 WM_CTLCOLORSTATIC,
#       住在 Frame 里的 label 要色直接落 DefWindowProc; ② vb6_ApplyCtlColorStatic 里 opaque
#       文本 label (有 ForeColor 无 BackColorSet) 命中 `VB6_BackColorSet` 哨兵 return 0。
#
# 类名口径 (本会话 EnumChildWindows+GetClassNameW 实测钉死):
#   窗体设计期控件走 C3 自注册**单字符**类 —— groupbox="B"、label="S"、edit="E"…
#   (UC 设计期控件才是全名 Button/Static)。所以 2b 的类判据必须同时认 "S" 与 "Static",
#   否则窗体里的 label 永远进不了那臂 (第一版只写 "Static" 就是这个原因落空)。
#
# 运行时视觉 (①灰/②红) 由 PrintWindow 抓屏 + 用户真机目视验 (与 305 色值刀同法), 进账本 A/B;
# 本哨兵锁的是**发码/RTL 形状** —— 防将来重构把这三处静默拆掉。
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
# 只认代码文本: 每行砍掉 // 之后的部分 (本文件与 RTL 注释里写着旧病灶, 不砍会自撞)。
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
function WantMin([string]$rule, [int]$got, [int]$min, [string]$why) {
    if ($got -lt $min) { $script:fail += ($rule + ' = ' + $got + ' (want >= ' + $min + '): ' + $why) }
}
function Before([string]$a, [string]$b, [string]$txt, [string]$rule, [string]$why) {
    $ia = $txt.IndexOf($a); $ib = $txt.IndexOf($b)
    if ($ia -lt 0 -or $ib -lt 0 -or $ia -ge $ib) { $script:fail += ($rule + ': order broken (a@' + $ia + ' b@' + $ib + '): ' + $why) }
}

# ---------- ① Frame 填**自身**色 (vb6forms.c::vb6_GBoxTitleBg + vb6forms_ctrl.c::vb6_CtlColorBtnBrush) ----------
$fc = CodeOf (Load 'src/rtl/core/vb6forms/vb6forms.c')
$cc = CodeOf (Load 'src/rtl/core/vb6forms/vb6forms_ctrl.c')
Want 'F1-GBoxTitleBg-self' (C 'return vb6_ColorToColorRef(vb6_GetControlBackColor((void*)hwnd));' $fc) 1 `
    'vb6_GBoxTitleBg must fill the groupbox with its OWN back color (fallback BTNFACE), not the parent window'

# ---------- ②a groupbox 子类补 WM_CTLCOLORSTATIC (vb6forms.c) ----------
Want 'F2a-Groupbox-CTLCOLORSTATIC-case' (C 'if (msg == WM_CTLCOLORSTATIC)' $fc) 1 `
    'vb6_GroupBoxSubclassProc must handle WM_CTLCOLORSTATIC (labels live inside a Frame)'
Want 'F2a-Groupbox-forwards' (C 'br393 = vb6_ApplyCtlColorStatic((HDC)wp, (HWND)lp);' $fc) 1 `
    'the groupbox WM_CTLCOLORSTATIC arm must forward to the single vb6_ApplyCtlColorStatic owner'

# ---------- ②b opaque 文本 label 有 ForeColor 也 SetTextColor (vb6forms_ctrl.c), 认单字符类 ----------
# (整行也在 vb6_ApplyCtlColorStatic 里合法出现一份, 故只要求 >=1)
WantMin 'F2b-self-color-ctlbtn' (C 'COLORREF bg = vb6_ColorToColorRef(vb6_GetControlBackColor((void*)child));' $cc) 1 `
    'vb6_CtlColorBtnBrush groupbox branch must use the child (groupbox) own color, matching GBoxTitleBg'
Want 'F2b-static-text-marker' (C 'int isStaticText393 = (_wcsicmp(cls187, L"S") == 0 || _wcsicmp(cls187, L"Static") == 0) &&' $cc) 1 `
    'vb6_ApplyCtlColorStatic must recognise the single-char "S" label class (form design controls), not only "Static"'
Want 'F2b-forecolor-hollow' (C 'SetTextColor(hdc, vb6_ColorToColorRef(vb6_GetControlForeColor((void*)child)));' $cc) 1 `
    'the text-label ForeColor arm must SetTextColor and let the parent show through (hollow brush)'
# 2b 必须排在 VB6_BackColorSet 兜底 return 0 之前 (那哨兵否则把无底色的文本 label 挡在外面)
Before 'int isStaticText393 =' 'if (!GetPropW(child, L"VB6_BackColorSet") && !isCheck187) return 0;' $cc `
    'F2b-before-backcolorset-guard' 'the ForeColor text-label arm must run before the VB6_BackColorSet return-0 guard'

# ---------- 唯一出口: CTLCOLOR 应用与颜色翻译各自只有一处主人 ----------
Want 'U1-apply-owner-single' (C 'LRESULT vb6_ApplyCtlColorStatic(HDC hdc, HWND child)' $cc) 1 `
    'vb6_ApplyCtlColorStatic stays the single owner of CTLCOLORSTATIC application'

# ---------- 本哨兵自己的登记 (防被悄悄摘掉) ----------
$rt = Load 'tests/run_tests.ps1'
Want 'R7-self-registered' (C 'function Test-FrameLabelColorAuthority' $rt) 1 'the static check must have exactly one owner function'
Want 'R7-self-invoked' (C 'Test-FrameLabelColorAuthority' $rt) 2 'one definition + one call site'

if ($fail.Count -gt 0) {
    foreach ($m in $fail) { Write-Output ('FAIL ' + $m) }
    Write-Output ('FAIL check_frame_label_color_authority: ' + $fail.Count + ' rule(s) broken')
    exit 1
}
Write-Output ('PASS check_frame_label_color_authority: gbox-self=1 ctlsstatic=1 forwards=1 ctlbtn-self=1 staticS=1 hollow=1 order=OK owner=1')
exit 0
