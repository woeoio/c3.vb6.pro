# check_b934_decl_zorder_uc_image_events.ps1 - b934 static gates
#   .frm/.ctl design-time z-order (first declared on top) + .ctl design Image
#   mouse events + nested control array host-call lookup.
# ASCII only (PS 5.1 + pwsh 7 compatible).

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
if ($env:C3_CHECK_ROOT) { $root = $env:C3_CHECK_ROOT }

$formsC = Join-Path $root 'src\rtl\core\vb6forms\vb6forms.c'
$formsH = Join-Path $root 'src\rtl\core\vb6forms\vb6forms_window.h'
$ucCreate = Join-Path $root 'src\rtl\core\vb6forms\uc\detail\uc_host_create.inc'
$ucHost = Join-Path $root 'src\rtl\core\vb6forms\uc\uc_host.c'
$callInc = Join-Path $root 'src\rtl\core\vb6forms\uc\detail\uc_hostmodel_call.inc'
$formCpp = Join-Path $root 'src\backend\module\cgen_form.cpp'
$createInc = Join-Path $root 'src\backend\detail\module\cgen_form_create_controls.inc'
$frameInc = Join-Path $root 'src\backend\detail\module\cgen_form_frame_menu.inc'
$runner = Join-Path $root 'tests\run_tests.ps1'
$vbp = Join-Path $root 'tests\b934_uc_design_image_scroll\B934.vbp'
$frm = Join-Path $root 'tests\b934_uc_design_image_scroll\Form934.frm'
$ctl = Join-Path $root 'tests\b934_uc_design_image_scroll\ScrollCtl934.ctl'
$bas = Join-Path $root 'tests\b934_uc_design_image_scroll\Mod934.bas'

$script:red = 0
function Read-Text($p) { return [System.IO.File]::ReadAllText($p) }
function Has($what, $cond) {
    if ($cond) { Write-Host ("  ok   " + $what) -ForegroundColor Green }
    else { Write-Host ("  RED  " + $what) -ForegroundColor Red; $script:red++ }
}

$fc = Read-Text $formsC
Has "R1 DeclZOrder Begin/End/Note defined" (
    $fc.Contains('void vb6_DeclZOrderBegin(void)') -and
    $fc.Contains('void vb6_DeclZOrderEnd(void)') -and
    $fc.Contains('void vb6_DeclZOrderNote(void* hwndv)'))
Has "R1 DeclZOrderNote uses SetWindowPos below previous sibling" (
    $fc.Contains('VB6_DeclZOrderLastChild') -and
    $fc.Contains('SetWindowPos(hwnd, prev, 0, 0, 0, 0,') -and
    $fc.Contains('SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE | SWP_NOOWNERZORDER'))
Has "R1 CreateControl notes new child window" (
    $fc.Contains('vb6_DeclZOrderNote(hwnd)'))

$fh = Read-Text $formsH
Has "R1 header declares DeclZOrder API" (
    $fh.Contains('vb6_DeclZOrderBegin') -and
    $fh.Contains('vb6_DeclZOrderEnd') -and
    $fh.Contains('vb6_DeclZOrderNote'))

$uci = Read-Text $ucCreate
Has "R1 UC host init uses DeclZOrderNote with Begin/End around init" (
    $uci.Contains('vb6_DeclZOrderNote(hwnd)') -and
    $uci.Contains('vb6_DeclZOrderBegin();') -and
    $uci.Contains('vb6_DeclZOrderEnd();'))
$uch = Read-Text $ucHost
Has "R1 UC design child helpers note z-order" (
    $uch.Contains("vb6_DeclZOrderNote((void*)edit);") -and
    $uch.Contains("vb6_DeclZOrderNote((void*)pic);") -and
    $uch.Contains("vb6_DeclZOrderNote((void*)lbl);") -and
    $uch.Contains("vb6_DeclZOrderNote((void*)img);") -and
    $uch.Contains("vb6_DeclZOrderNote((void*)lst);") -and
    $uch.Contains("vb6_DeclZOrderNote((void*)lv);") -and
    $uch.Contains("vb6_DeclZOrderNote((void*)cb);"))

$ci = Read-Text $createInc
$fi = Read-Text $frameInc
Has "R1 .frm CreateControls brackets DeclZOrderBegin/End" (
    $ci.Contains('vb6_DeclZOrderBegin();') -and
    $fi.Contains('vb6_DeclZOrderEnd();'))

$cpp = Read-Text $formCpp
Has "R2 design Image events accepted by .ctl wiring" (
    $cpp.Contains('const bool isImg  = child.controlType == FrmControlType::Image;') -and
    $cpp.Contains('"_ucDesignImgProc_"') -and
    $cpp.Contains('vb6_InstallControlSubclass((void*)" + kidHwndExpr'))
Has "R2 Image design mouse coords converted via container ScaleMode" (
    $cpp.Contains('vb6_ContainerScaleMode((void*)GetParent(hwnd))') -and
    $cpp.Contains('vb6_ScalePxToUser((double)(int16_t)LOWORD(lp)') -and
    $cpp.Contains('vb6_ScalePxToUser((double)(int16_t)HIWORD(lp)'))
Has "R2 design Image mouse capture/release for drag" (
    $cpp.Contains('SetCapture(hwnd);') -and
    $cpp.Contains('if (GetCapture() == hwnd) ReleaseCapture();'))

$call = Read-Text $callInc
Has "R3 host Call resolves nested control array members by name+index" (
    $call.Contains('vb6_ucHoCount') -and
    $call.Contains('_wcsicmp(r->name, name)') -and
    $call.Contains('r->index != wantIdx') -and
    $call.Contains('GetAncestor(h, GA_ROOT) != (HWND)obj && !IsChild((HWND)obj, h)') -and
    $call.Contains('vb6_ho_setVariantObject(out, r->hwnd)'))
Has "R3 host Call parses string array index (Label6.Caption)" (
    $call.Contains('vb6_ho_variantToBstr(a0)') -and
    $call.Contains('_wtoi(s)'))

Has "R4 fixture VBP in place" (Test-Path -LiteralPath $vbp)
Has "R4 fixture Form in place" (Test-Path -LiteralPath $frm)
Has "R4 fixture Control in place" (Test-Path -LiteralPath $ctl)
Has "R4 fixture Module in place" (Test-Path -LiteralPath $bas)
$fmt = Read-Text $frm
$ctlt = Read-Text $ctl
Has "R4 fixture has nested z-order check + nested Scroll control array" (
    $fmt.Contains('Begin VB.PictureBox ZHost') -and
    $fmt.Contains('Begin VB.PictureBox ZA') -and
    $fmt.Contains('Begin VB.PictureBox ZB') -and
    $fmt.Contains('Begin VB.PictureBox ScrollMain') -and
    $fmt.Contains('Begin VB.PictureBox Scroll') -and
    $fmt.Contains('If GetWindow(ZB.hWnd, 3) = ZA.hWnd Then z = 1') -and
    $fmt.Contains('If Scroll(2).Top < 0 Then z = 1'))
Has "R4 fixture .ctl has design Image Thumb + Mouse handlers + nested PicHost z-order" (
    $ctlt.Contains('Begin VB.Image Thumb') -and
    $ctlt.Contains('Begin VB.Image Image1') -and
    $ctlt.Contains('Begin VB.PictureBox PicHost') -and
    $ctlt.Contains('Begin VB.PictureBox PicA') -and
    $ctlt.Contains('Begin VB.PictureBox PicB') -and
    $ctlt.Contains('Sub Thumb_MouseDown(') -and
    $ctlt.Contains('Sub Thumb_MouseMove(') -and
    $ctlt.Contains('Sub Thumb_MouseUp(') -and
    $ctlt.Contains('Parent.Scroll(Label6).Top') -and
    $fmt.Contains('If GetWindow(ScrollCtl9341.PicBHwnd(), 3) = ScrollCtl9341.PicAHwnd() Then z = 1'))

$rt = Read-Text $runner
Has "R4 run_tests registers static gate" ($rt.Contains('check_b934_decl_zorder_uc_image_events.ps1'))
Has "R4 run_tests registers runtime fixture x64/x86" (
    $rt.Contains('Test-Vbp ''b934_uc_design_image_scroll'' "$Tests\b934_uc_design_image_scroll\B934.vbp" $b934Needles') -and
    $rt.Contains('Test-Vbp ''b934_uc_design_image_scroll_x86'' "$Tests\b934_uc_design_image_scroll\B934.vbp" $b934Needles -Arch ''x86'''))

if ($script:red -gt 0) { Write-Host ("FAILED (" + $script:red + " items)") -ForegroundColor Red; exit 1 }
Write-Host "PASS: b934 decl z-order + .ctl design Image events + nested control array host call" -ForegroundColor Green
exit 0