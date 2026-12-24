# check_b864_legacy_dpi_uc.ps1 - 遗留无清单 .res 工程保持 DPI-unaware + UC 设计面 ARDC 贴屏 (账 #b864)
#
# 病因 (KafraDesk 记事簿 frmPopup 每次点托盘菜单越来越小 / 底部按钮空白):
#   A. Kafra 源码 modAFS.SetAlwaysOnTop 按 15 缇/像素写 Left/Width 换算; 原版 VB6
#      产物 DPI-unaware (96dpi 虚拟化), C3 却给无用户清单工程内置注入 dpiAware=true,
#      在 120dpi 下 /15 得到 0.8 倍物理像素, 每次 Activate 再缩一圈。
#      修法: 工程自带 .res 但无 #1 清单 -> 仍补内置 comctl6 清单, 但不写 dpiAware。
#   B. RagButton2.ctl 设计期 PictureBox 设了 AutoRedraw=-1/AutoSize=-1, 初始化里往
#      .hdc 画 ImageList 皮肤并 Refresh; C3 没给 .ctl 设计子控件下发这两个属性, 也没有
#      ARDC 的 WM_PAINT/WM_PRINTCLIENT 贴屏, 画面被 STATIC 擦成空白。
#   C. ARDC 记忆 DC 没同步控件 Font/ForeColor/BkMode; Cls 只清屏幕 DC。
#   D. ImageList.Draw 的 x/y 是缇, C3 当像素传给 BitBlt, 三段皮肤只露出 left 8px。
#   E. 隐藏窗体收到 WA_ACTIVE 也会执行 Form_Activate, Kafra 的 SWP_SHOWWINDOW 把
#      本应隐藏的记事簿提前弹出来。
#
# 用法: powershell -File scripts\check_b864_legacy_dpi_uc.ps1 ; 退出码 0=全绿

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
if ($env:C3_CHECK_ROOT) { $root = $env:C3_CHECK_ROOT }

$driver = Join-Path $root 'src\driver\driver_link.cpp'
$cgen = Join-Path $root 'src\backend\module\cgen_form.cpp'
$dispatch = Join-Path $root 'src\backend\detail\module\cgen_form_wndproc_dispatch.inc'
$ucCall = Join-Path $root 'src\rtl\core\vb6forms\uc\detail\uc_hostmodel_call.inc'
$ctrl = Join-Path $root 'src\rtl\core\vb6forms\vb6forms_ctrl.c'
$imagelist = Join-Path $root 'src\rtl\core\vb6forms\vb6forms_imagelist.c'
$runner = Join-Path $root 'tests\run_tests.ps1'
$dir = Join-Path $root 'tests\b864_legacy_dpi_uc'
$vbp = Join-Path $dir 'B864.vbp'
$res = Join-Path $dir 'B864.res'
$frm = Join-Path $dir 'Frm864.frm'
$lazy = Join-Path $dir 'FrmLazy864.frm'
$mod = Join-Path $dir 'Mod864.bas'
$uc = Join-Path $dir 'Uc864.ctl'

$script:red = 0
function Read-Text($p) { return [System.IO.File]::ReadAllText($p) }
function Has($what, $cond) {
    if ($cond) { Write-Host ("  ok   " + $what) -ForegroundColor Green }
    else { Write-Host ("  RED  " + $what) -ForegroundColor Red; $script:red++ }
}

$dc = Read-Text $driver
Has "R1 driver_link 识别有 .res 但无 #1 清单 (legacyUserResNoManifest)" (
    $dc.Contains('bool legacyUserResNoManifest = false;') -and
    $dc.Contains('legacyUserResNoManifest = !userHasManifest;') -and
    $dc.Contains('(comctl6 only, DPI-unaware legacy VB6)'))
Has "R1 仅 !legacyUserResNoManifest 才写 dpiAware" (
    $dc.Contains('if (!legacyUserResNoManifest) {') -and
    $dc.Contains('<dpiAware xmlns=\"http://schemas.microsoft.com/SMI/2005/WindowsSettings\">true</dpiAware>'))
$dpiIdx = $dc.IndexOf('if (!legacyUserResNoManifest) {')
$dpiBody = ''
if ($dpiIdx -ge 0) {
    $dpiClose = $dc.IndexOf("`n                }", $dpiIdx)
    if ($dpiClose -gt $dpiIdx) { $dpiBody = $dc.Substring($dpiIdx, $dpiClose - $dpiIdx) }
}
Has "R1 内置 comctl6 依赖仍在 gating 之外" (
    $dc.Contains('Microsoft.Windows.Common-Controls') -and
    $dpiBody.Contains('<dpiAware') -and -not $dpiBody.Contains('Common-Controls'))

$cc = Read-Text $cgen
Has "R2 .ctl 设计期 PictureBox 发射 AutoSize/AutoRedraw" (
    # b907: 句柄改由 kidHwndExpr 统一给出 (普通 vb6_hwnd_<name> / 控件数组 vb6_arr_*)。
    $cc.Contains('vb6_SetPictureAutoSize((void*)" + kidHwndExpr') -and
    $cc.Contains('/* design AutoSize */') -and
    $cc.Contains('vb6_SetAutoRedraw((void*)" + kidHwndExpr') -and
    $cc.Contains('/* design AutoRedraw */'))
$asIdx = $cc.IndexOf('/* design AutoSize */')
$arIdx = $cc.IndexOf('/* design AutoRedraw */')
$initIdx = $cc.IndexOf('UserControl_Initialize', $arIdx)
Has "R2 设计属性发射在 UserControl_Initialize 之前" ($asIdx -ge 0 -and $arIdx -gt $asIdx -and $initIdx -gt $arIdx)
Has "R2 AutoRedraw 设计 PictureBox 纳入子类化 (picAutoRedraw)" (
    $cc.Contains('bool picAutoRedraw = false;') -and
    $cc.Contains('|| picAutoRedraw;'))
Has "R2 设计 PictureBox proc 处理 WM_PAINT/WM_PRINTCLIENT ARDC 贴屏" (
    $cc.Contains('if (msg == WM_PAINT) {') -and
    $cc.Contains('if (msg == WM_PRINTCLIENT && wp) { HDC vb6_ard = (HDC)GetPropW(hwnd, L\"VB6_AutoRedrawDC\");') -and
    $cc.Contains('BitBlt(vb6_hdc, 0, 0, vb6_rc.right, vb6_rc.bottom, vb6_ard, 0, 0, SRCCOPY);'))

$wc = Read-Text $dispatch
Has "R3 WM_ACTIVATE 仅在 IsWindowVisible(hwnd) 时调 Form_Activate" (
    $wc.Contains('if (LOWORD(wParam) != WA_INACTIVE && IsWindowVisible(hwnd)) { extern void '))

$ucText = Read-Text $ucCall
$clsIdx = $ucText.IndexOf('if (_wcsicmp(name, L"Cls") == 0) {')
$clsBody = ''
if ($clsIdx -ge 0) {
    $clsEnd = $ucText.IndexOf('HDC dc = GetDC((HWND)obj);', $clsIdx)
    if ($clsEnd -gt $clsIdx) { $clsBody = $ucText.Substring($clsIdx, $clsEnd - $clsIdx) }
}
Has "R4 宿主 Cls 对 AutoRedraw 控件走 vb6_ControlCls" (
    $clsBody.Contains('GetPropW((HWND)obj, L"VB6_AutoRedrawDC")') -and
    $clsBody.Contains('vb6_ControlCls(obj);'))

$ctrlText = Read-Text $ctrl
$hdcIdx = $ctrlText.IndexOf('intptr_t vb6_GetControlHDC(void* hwnd)')
$hdcBody = ''
if ($hdcIdx -ge 0) {
    $hdcEnd = $ctrlText.IndexOf('intptr_t vb6_GetControlHDC(void* hwnd)', $hdcIdx + 10)
    if ($hdcEnd -lt 0) { $hdcEnd = $ctrlText.IndexOf("`n}", $hdcIdx) }
    if ($hdcEnd -gt $hdcIdx) { $hdcBody = $ctrlText.Substring($hdcIdx, $hdcEnd - $hdcIdx) }
}
Has "R5 ARDC 分支同步控件 Font/ForeColor/透明背景" (
    $hdcBody.Contains('SelectObject(ard, hF);') -and
    $hdcBody.Contains('SetTextColor(ard, vb6_ColorToColorRef(vb6_GetControlForeColor(hw)));') -and
    $hdcBody.Contains('SetBkMode(ard, TRANSPARENT);'))

$ilText = Read-Text $imagelist
$drawIdx = $ilText.IndexOf('void vb6_ImageList_DrawAt(void* slot, int32_t index, void* hdc, int32_t x, int32_t y')
$drawBody = ''
if ($drawIdx -ge 0) {
    $drawEnd = $ilText.IndexOf("`n}", $drawIdx)
    if ($drawEnd -gt $drawIdx) { $drawBody = $ilText.Substring($drawIdx, $drawEnd - $drawIdx) }
}
Has "R6 ImageList.Draw x/y 缇按目标 DC DPI 换算成像素" (
    $drawBody.Contains('GetDeviceCaps((HDC)hdc, LOGPIXELSX)') -and
    $drawBody.Contains('GetDeviceCaps((HDC)hdc, LOGPIXELSY)') -and
    $drawBody.Contains('x = MulDiv(x, dpiX, 1440);') -and
    $drawBody.Contains('y = MulDiv(y, dpiY, 1440);'))

Has "R7 夹具六件套在位" (
    (Test-Path -LiteralPath $vbp) -and (Test-Path -LiteralPath $res) -and
    (Test-Path -LiteralPath $frm) -and (Test-Path -LiteralPath $lazy) -and
    (Test-Path -LiteralPath $mod) -and (Test-Path -LiteralPath $uc))
$v = Read-Text $vbp
Has "R7 夹具声明 ResFile32=B864.res 且启动 Frm864" (
    $v.Contains('ResFile32="B864.res"') -and $v.Contains('Startup="Frm864"'))
$ut = Read-Text $uc
Has "R7 夹具 Uc864 设计面 PictureBox 设 AutoRedraw/AutoSize + ARDC 红像素探测" (
    $ut.Contains('AutoRedraw      =   -1') -and $ut.Contains('AutoSize        =   -1') -and
    $ut.Contains('picSkin.Cls') -and $ut.Contains('SetPixel picSkin.hdc') -and
    $ut.Contains('B864-PIC-AR=') -and $ut.Contains('B864-PIC-AS=') -and $ut.Contains('B864-ARDC-RED='))
$ft = Read-Text $frm
$lt = Read-Text $lazy
Has "R7 夹具核对 DPI PPI / 隐藏态不 Activate / 显示后 Activate" (
    $ft.Contains('GetDeviceCaps(GetDC(0), 88)') -and $ft.Contains('B864-DPI-PPI=') -and
    $ft.Contains('B864-HIDDEN-ACT=') -and $ft.Contains('B864-SHOWN-ACT=') -and $ft.Contains('B864-DONE') -and
    $lt.Contains('B864-ACT='))

$rt = Read-Text $runner
Has "R8 run_tests 登记静态门脚本" ($rt.Contains('check_b864_legacy_dpi_uc.ps1'))
Has "R8 run_tests 登记 emit 正针" (
    $rt.Contains('b864_legacy_dpi_uc_shape') -and
    $rt.Contains('/* design AutoSize */') -and
    $rt.Contains('if (msg == WM_PRINTCLIENT && wp)'))
Has "R8 run_tests 登记 emit 反针 (旧版无可见性闸门)" ($rt.Contains('b864_legacy_dpi_uc_old_activate'))
Has "R8 run_tests 登记双架构运行期" (
    $rt.Contains("Test-Vbp 'b864_legacy_dpi_uc'") -and
    $rt.Contains("Test-Vbp 'b864_legacy_dpi_uc_x86'"))

if ($script:red -gt 0) { Write-Host ("FAILED (" + $script:red + " 项)") -ForegroundColor Red; exit 1 }
Write-Host "PASS: b864 legacy .res DPI-unaware + UC 设计面 ARDC/Cls/Font/ImageList/隐藏激活 + 夹具/登记在位" -ForegroundColor Green
exit 0