# check_b856_nested_imagelist.ps1 - 容器内嵌设计期 ImageList 创建 (账 #b856)
#
# 病因 (KafraDesk frmAbout.picPopup 内嵌 ImageList1):
#   - frmAbout.frm 的 Begin MSComctlLib.ImageList ImageList1 嵌在 Visible=False 的
#     VB.PictureBox picPopup 内; .frm 顶层创建循环只扫 formControl.children,
#     容器子控件循环 emitChildControls 对 controlTypeToWin32Class()==NULL 的 ImageList
#     直接 continue -> vb6_com_ImageList1 恒 NULL;
#   - 运行期 frmAbout 的 Form_MouseMove / picBtnExit_MouseMove 等访问
#     ImageList1.ListImages("...").Picture 全部 C3_LATEBIND_MISS (12 条/轮), 按钮图标丢失。
#
# 判据:
#   R1 cgen_form_create_controls 抽出发码 lambda emitNativeImageListInit, 顶层 ImageList
#      与容器子控件共用同一出口 (创建 + 设计期图片灌入);
#   R2 cgen_form_frame_menu 的 emitChildControls 在 childClass==NULL 前认领 ImageList;
#   R3 夹具 b856_nested_imagelist (PictureBox 内嵌 ImageList1 + Frm856.frx 设计图) 与
#      run_tests 静态门/emit 正反针在位。
#
# 用法: powershell -File scripts\check_b856_nested_imagelist.ps1 ; 退出码 0=全绿

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
if ($env:C3_CHECK_ROOT) { $root = $env:C3_CHECK_ROOT }

$createCtls = Join-Path $root 'src\backend\detail\module\cgen_form_create_controls.inc'
$frameMenu = Join-Path $root 'src\backend\detail\module\cgen_form_frame_menu.inc'
$runner = Join-Path $root 'tests\run_tests.ps1'
$vbp = Join-Path $root 'tests\b856_nested_imagelist\B856.vbp'
$frm = Join-Path $root 'tests\b856_nested_imagelist\Frm856.frm'
$frx = Join-Path $root 'tests\b856_nested_imagelist\Frm856.frx'
$bas = Join-Path $root 'tests\b856_nested_imagelist\Mod856.bas'

$script:red = 0
function Read-Text($p) { return [System.IO.File]::ReadAllText($p) }
function Has($what, $cond) {
    if ($cond) { Write-Host ("  ok   " + $what) -ForegroundColor Green }
    else { Write-Host ("  RED  " + $what) -ForegroundColor Red; $script:red++ }
}

$cc = Read-Text $createCtls
Has "R1 抽出 emitNativeImageListInit 共用 lambda" (
    $cc.Contains('auto emitNativeImageListInit = [&](const FrmControl& ilCtrl)') -and
    $cc.Contains('vb6_ImageList_Create((void**)&" + ilSlot') -and
    $cc.Contains('vb6_ImageList_AddDesignTimeImage((void*)" + ilSlot'))
Has "R1 顶层 ImageList 走同一 lambda" (
    $cc.Contains('if (ctrl.controlType == FrmControlType::ImageList) {') -and
    $cc.Contains('emitNativeImageListInit(ctrl);') -and
    $cc.Contains('ctrlId++;') -and
    $cc.Contains('continue;'))

$fm = Read-Text $frameMenu
Has "R2 容器子控件循环在 childClass==NULL 前认领 ImageList" (
    $fm.Contains('if (child.controlType == FrmControlType::ImageList) {') -and
    $fm.Contains('emitNativeImageListInit(child);') -and
    $fm.Contains('childCtrlId++;'))
Has "R2 认领位于工程 UC 判定之后且 childClass 判空前" (
    ($fm.IndexOf('if (findUserControlSpec(child.controlTypeName))') -gt 0) -and
    ($fm.IndexOf('if (child.controlType == FrmControlType::ImageList) {') -gt $fm.IndexOf('if (findUserControlSpec(child.controlTypeName))')) -and
    ($fm.IndexOf('const char* childClass = FrmParser::controlTypeToWin32Class(child.controlType);') -gt $fm.IndexOf('emitNativeImageListInit(child);')))

Has "R3 B856.vbp 在位" (Test-Path -LiteralPath $vbp)
Has "R3 Frm856.frm 在位" (Test-Path -LiteralPath $frm)
Has "R3 Frm856.frx 在位" (Test-Path -LiteralPath $frx)
Has "R3 Mod856.bas 在位" (Test-Path -LiteralPath $bas)
Has "R3 夹具为 PictureBox 内嵌 ImageList1 + 设计期图片" (
    (Read-Text $frm).Contains('Begin VB.PictureBox picHolder') -and
    (Read-Text $frm).Contains('Begin MSComctlLib.ImageList ImageList1') -and
    (Read-Text $frm).Contains('Picture         =   "Frm856.frx":0F63') -and
    (Read-Text $frm).Contains('Visible         =   0'))

$rt = Read-Text $runner
Has "R3 run_tests 登记静态门" ($rt.Contains('check_b856_nested_imagelist.ps1'))
Has "R3 run_tests 登记夹具" ($rt.Contains('b856_nested_imagelist\B856.vbp'))
Has "R3 run_tests 正针 (嵌套 ImageList 创建 + 设计图)" (
    $rt.Contains('vb6_ImageList_Create((void**)&vb6_com_ImageList1, 9, 9);') -and
    $rt.Contains('vb6_ImageList_AddDesignTimeImage((void*)vb6_com_ImageList1, L"k"'))
Has "R3 run_tests 反针 (旧窗体宿主属性兜底)" ($rt.Contains('vb6_ComGetObjectProp(vb6_hwnd_Frm856, L"ImageList1")'))

if ($script:red -gt 0) { Write-Host ("FAILED (" + $script:red + " 项)") -ForegroundColor Red; exit 1 }
Write-Host "PASS: b856 容器内嵌设计期 ImageList 创建 + 夹具/登记在位" -ForegroundColor Green
exit 0