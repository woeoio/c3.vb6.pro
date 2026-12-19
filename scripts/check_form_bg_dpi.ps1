# check_form_bg_dpi.ps1 - static sentinel for ledger 305 / b817:
# vb6_FormEraseBackground's raw-HBITMAP branch must scale the 96-dpi natural
# bitmap pixel size to the window's DPI (via the vb6_TwipToX/Y authority)
# before painting, so a DPI-aware C3 form with a full-bleed Form.Picture
# (AnimationForm frmTest at 125%) covers the whole client like VB6 (whose
# DPI-unaware window is stretched by the OS) instead of leaving BackColor
# blank on the right and bottom.
$ErrorActionPreference = 'Stop'
$Root = Split-Path -Parent $PSScriptRoot
$pic = Join-Path $Root 'src\rtl\core\vb6forms\vb6forms_picture_prop.c'
$viol = @()
if (-not (Test-Path $pic)) {
    Write-Host ("FAIL form_bg_dpi: missing " + $pic)
    exit 1
}
$txt = [System.IO.File]::ReadAllText($pic)
if ($txt.IndexOf('int vb6_FormEraseBackground(') -lt 0) {
    $viol += 'R1 missing vb6_FormEraseBackground'
}
$code = [regex]::Replace($txt, '/\*.*?\*/', '', [System.Text.RegularExpressions.RegexOptions]::Singleline)
$code = [regex]::Replace($code, '//[^\r\n]*', '')
$wantX = 'int dstW = vb6_TwipToX(bm.bmWidth * 15);'
$wantY = 'int dstH = vb6_TwipToY(bm.bmHeight * 15);'
$wantStretch = 'StretchBlt(hdc, 0, 0, dstW, dstH, mc, 0, 0, bm.bmWidth, bm.bmHeight, SRCCOPY);'
$oldShape = 'BitBlt(hdc, 0, 0, bm.bmWidth, bm.bmHeight, mc, 0, 0, SRCCOPY);'
if ($code.IndexOf($wantX) -lt 0) { $viol += 'R1 raw-HBITMAP branch must fold width through vb6_TwipToX(bm.bmWidth * 15)' }
if ($code.IndexOf($wantY) -lt 0) { $viol += 'R1 raw-HBITMAP branch must fold height through vb6_TwipToY(bm.bmHeight * 15)' }
if ($code.IndexOf($wantStretch) -lt 0) { $viol += 'R1 raw-HBITMAP branch must StretchBlt when DPI-scaled size differs' }
if ($code.IndexOf($oldShape) -ge 0) { $viol += 'R1 old unscaled BitBlt(bm.bmWidth x bm.bmHeight) shape is back' }
if ($code.IndexOf('MulDiv') -ge 0) { $viol += 'R1 local MulDiv in picture_prop - ask the vb6_TwipToX/Y authority' }
if ($viol.Count -eq 0) {
    Write-Host 'PASS static_form_bg_dpi: vb6_FormEraseBackground raw-HBITMAP branch scales 96-dpi natural size via vb6_TwipToX/Y + StretchBlt'
    exit 0
}
Write-Host 'FAIL form_bg_dpi:'
foreach ($v in $viol) { Write-Host ('  - ' + $v) }
exit 1