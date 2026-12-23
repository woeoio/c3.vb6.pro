# check_b863_showintaskbar.ps1 - Form.ShowInTaskbar 支持 (账 #b863)
#
# 病因 (KafraDesk 任务栏三个缩略图):
#   cgen 只解析 BorderStyle，完全没读 .frm 的 ShowInTaskbar；RTL
#   vb6_CreateFormWindowB 对所有 BorderStyle=0 窗体硬挂 WS_EX_APPWINDOW。
#   KafraDesk 的 frmMain/frmPopup/frmBlurb 均 BorderStyle=0 + ShowInTaskbar=0，
#   原版 VB6 参考 exe 这些窗都不在任务栏/Alt+Tab，C3 版却给每扇可见窗各出一个
#   任务栏按钮（共三个缩略图）。
#
# 修法:
#   R1 cgen_form_prelude 解析 ShowInTaskbar (缺省 1) -> formShowInTaskbar。
#   R2 cgen_form_show 按 formShowInTaskbar 选择 CreateFormWindowB 或
#      CreateFormWindowEx(..., 0)。
#   R3 RTL 新增 vb6_CreateFormWindowEx(..., showInTaskbar)；False 时去掉
#      WS_EX_APPWINDOW 并加 WS_EX_TOOLWINDOW（不设真 owner，保住
#      .NET Process.MainWindowHandle）；CreateFormWindowB 变 showInTaskbar=1 包装。
#   R4 夹具 b863_showintaskbar: 隐藏窗(None)/默认窗(None)/隐藏对话框(Fixed Dialog)
#      双架构运行期核对 exStyle 位，run_tests 登记静态门 + emit 正反针。
#
# 用法: powershell -File scripts\check_b863_showintaskbar.ps1 ; 退出码 0=全绿

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
if ($env:C3_CHECK_ROOT) { $root = $env:C3_CHECK_ROOT }

$prelude = Join-Path $root 'src\backend\detail\module\cgen_form_prelude.inc'
$show = Join-Path $root 'src\backend\detail\module\cgen_form_show.inc'
$hdr = Join-Path $root 'src\rtl\core\vb6forms\vb6forms_window.h'
$c = Join-Path $root 'src\rtl\core\vb6forms\vb6forms.c'
$runner = Join-Path $root 'tests\run_tests.ps1'
$dir = Join-Path $root 'tests\b863_showintaskbar'
$vbp = Join-Path $dir 'B863.vbp'
$frmHidden = Join-Path $dir 'FrmHidden.frm'
$frmDefault = Join-Path $dir 'FrmDefault.frm'
$frmDialog = Join-Path $dir 'FrmDialog.frm'

$script:red = 0
function Read-Text($p) { return [System.IO.File]::ReadAllText($p) }
function Has($what, $cond) {
    if ($cond) { Write-Host ("  ok   " + $what) -ForegroundColor Green }
    else { Write-Host ("  RED  " + $what) -ForegroundColor Red; $script:red++ }
}

$pc = Read-Text $prelude
Has "R1 cgen_form_prelude 解析 ShowInTaskbar (缺省 1)" (
    $pc.Contains('int formShowInTaskbar = 1;') -and
    $pc.Contains('properties.find("ShowInTaskbar")') -and
    $pc.Contains('formShowInTaskbar = (it->second.intValue != 0) ? 1 : 0;'))

$sc = Read-Text $show
Has "R2 cgen_form_show 按 formShowInTaskbar 选 B / Ex" (
    $sc.Contains('(formShowInTaskbar ? "vb6_CreateFormWindowB(" : "vb6_CreateFormWindowEx(")') -and
    $sc.Contains('(formShowInTaskbar ? "" : ", 0")') -and
    $sc.Contains('+ ", " + std::to_string(formControlBox) + ");"'))

$hc = Read-Text $hdr
Has "R3 头文件声明 vb6_CreateFormWindowEx(..., int showInTaskbar, int controlBox)" (
    $hc.Contains('void* vb6_CreateFormWindowEx(') -and
    $hc.Contains('int borderStyle, int showInTaskbar, int controlBox);'))

$cc = Read-Text $c
$exDecl = $cc.IndexOf('void* vb6_CreateFormWindowEx(const char* className, const char* formName,')
$exStart = $cc.IndexOf('void* vb6_CreateFormWindowEx(const char* className, const char* formName,', $exDecl + 1)
$exBody = ''
if ($exStart -ge 0) {
    $mEx = [regex]::Match($cc.Substring($exStart), '(?m)^\}[ \t]*\r?$')
    if ($mEx.Success) { $exBody = $cc.Substring($exStart, $mEx.Index) }
}
$wrapStart = $cc.IndexOf('void* vb6_CreateFormWindowB(const char* className, const char* formName,')
$wrapEnd = $cc.IndexOf('// §56.73', $wrapStart)
$wrapBody = if ($wrapStart -ge 0 -and $wrapEnd -gt $wrapStart) { $cc.Substring($wrapStart, $wrapEnd - $wrapStart) } else { '' }
Has "R3 Ex 实现: showInTaskbar=0 去 APPWINDOW + 加 TOOLWINDOW" (
    $exBody.Contains('if (!showInTaskbar) {') -and
    $exBody.Contains('exStyle &= ~WS_EX_APPWINDOW;') -and
    $exBody.Contains('exStyle |= WS_EX_TOOLWINDOW;') -and
    -not $exBody.Contains('SetWindowLongW') -and
    -not $exBody.Contains('GWLP_HWNDPARENT'))
Has "R3 B 包装转发 showInTaskbar=1" (
    $wrapBody.Contains('vb6_CreateFormWindowEx(className, formName, x, y, width, height,') -and
    $wrapBody.Contains('hInstance, userData, borderStyle, 1, controlBox);'))

Has "R4 夹具 B863.vbp / FrmHidden.frm / FrmDefault.frm / FrmDialog.frm 在位" (
    (Test-Path -LiteralPath $vbp) -and (Test-Path -LiteralPath $frmHidden) -and
    (Test-Path -LiteralPath $frmDefault) -and (Test-Path -LiteralPath $frmDialog))
$vc = Read-Text $vbp
Has "R4 夹具启动窗体 FrmHidden" ($vc.Contains('Startup="FrmHidden"'))
$fh = Read-Text $frmHidden
$fd = Read-Text $frmDefault
$fg = Read-Text $frmDialog
Has "R4 隐藏窗体 ShowInTaskbar=0 (None)" (
    $fh.Contains("BorderStyle     =   0") -and $fh.Contains("ShowInTaskbar   =   0"))
Has "R4 默认窗体不写 ShowInTaskbar (None)" (
    $fd.Contains("BorderStyle     =   0") -and -not $fd.Contains("ShowInTaskbar"))
Has "R4 隐藏对话框 ShowInTaskbar=0 (Fixed Dialog)" (
    $fg.Contains("BorderStyle     =   3") -and $fg.Contains("ShowInTaskbar   =   0"))
Has "R4 夹具核对 6 项 exStyle 位 + DONE" (
    $fh.Contains('B863-HIDE-APPWIN=') -and $fh.Contains('B863-HIDE-TOOLWIN=') -and
    $fh.Contains('B863-DEF-APPWIN=') -and $fh.Contains('B863-DEF-TOOLWIN=') -and
    $fh.Contains('B863-DLG-APPWIN=') -and $fh.Contains('B863-DLG-TOOLWIN=') -and
    $fh.Contains('B863-DONE'))

$rt = Read-Text $runner
Has "R5 run_tests 登记静态门脚本" ($rt.Contains('check_b863_showintaskbar.ps1'))
Has "R5 run_tests 登记夹具 emit 正针" (
    $rt.Contains('b863_showintaskbar_shape') -and
    $rt.Contains('vb6_CreateFormWindowEx(') -and
    $rt.Contains('vb6_CreateFormWindowB('))
Has "R5 run_tests 登记夹具 emit 反针" ($rt.Contains('b863_showintaskbar_default_no_ex'))
Has "R5 run_tests 登记双架构运行期" (
    $rt.Contains("Test-Vbp 'b863_showintaskbar'") -and
    $rt.Contains("Test-Vbp 'b863_showintaskbar_x86'"))

if ($script:red -gt 0) { Write-Host ("FAILED (" + $script:red + " 项)") -ForegroundColor Red; exit 1 }
Write-Host "PASS: b863 Form.ShowInTaskbar 解析与窗口扩展样式 + 夹具/登记在位" -ForegroundColor Green
exit 0