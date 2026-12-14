#!/usr/bin/env powershell
# check_bag_picture_ole_authority.ps1 - structural sentinel: a PropertyBag picture item is
# classified by oleaut32, not re-invented (account #305, cut 374).
#
# Background (measured, ComCtlsDemo StatusBar): vb6_bag_make_picture used to re-parse the
# StdPicture stream itself and rebuild it as a 24bpp DIB with the VB6 AND mask "baked" into
# the pixels as 0xC0C0C0 silver, wrapped as PICTYPE_BITMAP. Three things were wrong:
#   * transparency became a colour - on any panel background that is not silver the icon
#     shows a grey box;
#   * IPicture.Type answered 1, so Common.bas RenderPicture took the .Render (StretchBlt)
#     branch instead of DrawIconEx and the mask never took part;
#   * the icon's own silver pixels (index 7 of the 16-colour palette) were indistinguishable
#     from the baked transparency.
# A throwaway probe (.temp/picprobe.c / picprobe2.c, fed the 7 StdPicture streams of
# MainForm.frx) showed oleaut32 - i.e. the implementation VB6 itself uses - answers
# Type=3 (PICTYPE_ICON) with a real HICON (GetIconInfo: 16x16 colour+mask), and that
# ImageList_ReplaceIcon accepts that HICON. So the fix is: hand the bytes to OleLoadPicture
# and keep the hand-rolled DIB only as a fallback.
#
# Second half (this is what broke the cut-371 attempt): the DI stubs for
# ImageList_AddIcon / ImageList_ReplaceIcon truncated hImageList to 32 bits. HIMAGELIST is
# not a kernel handle - it is a comctl32 heap pointer (x64: 0x1F7_00D8A790), so the
# truncated value made ImageList_ReplaceIcon return -1 for every icon. The "handles live in
# the low 4GB" rule (cut 364) only covers HBITMAP/HICON.
#
# Live lock: tests/b790_bag_picture_icon (real 1564-byte InitPanels bag lifted from
# ComCtlsDemo's MainForm.frx) asserts Type=3 / ImageList accepts the HICON / the mask really
# leaves background pixels. A/B: old compiler prints TYPE=1 IML=0 TRANSP=bad(256).
# Same family as check_imlstub_icon.ps1 / check_uc_contained_controls_authority.ps1;
# invoked by the [STATIC] items in run_tests.ps1.
param(
    [string]$Root = (Split-Path -Parent $PSScriptRoot)
)
$ErrorActionPreference = "Continue"
$viol = @()

function Read-Text([string]$rel) {
    $p = Join-Path $Root $rel
    if (-not (Test-Path $p)) { $script:viol += ("MISSING " + $rel); return "" }
    return (Get-Content -Raw -Encoding UTF8 -LiteralPath $p)
}
function Count-In([string]$text, [string]$pat) {
    if (-not $text) { return 0 }
    return ([regex]::Matches($text, $pat)).Count
}

# ---------- 1) bag picture: oleaut32 first, hand-parse only as fallback ----------
$bag = Read-Text "src/rtl/core/vb6forms/uc/uc_propbag.c"
if ($bag) {
    $iOle  = $bag.IndexOf("vb6_bag_ole_picture(p + 16")
    $iHand = $bag.IndexOf("const uint8_t* dib = NULL;")
    if ($iOle -lt 0) {
        $viol += 'BAG-OLE: vb6_bag_make_picture does not hand the stream to oleaut32'
    } elseif ($iHand -lt 0) {
        $viol += 'BAG-FALLBACK: the hand-rolled DIB fallback is gone (keep it for streams oleaut32 rejects)'
    } elseif ($iOle -gt $iHand) {
        $viol += 'BAG-ORDER: the hand-parse runs before oleaut32 (it must be the fallback)'
    }
    if ((Count-In $bag 'OleLoadPicture\(st, 0, FALSE') -ne 1) {
        $viol += 'BAG-OLE-CALL: vb6_bag_ole_picture must call OleLoadPicture(st, 0, FALSE, ...)'
    }
    # The stream length must come from the picture header's own cbSize DWORD, not from the
    # caller's n (that one is lnext-derived and can be far too large - measured av read).
    if ((Count-In $bag 'uint32_t cb = vb6_bag_rd32\(p \+ 20\)') -ne 1) {
        $viol += 'BAG-LEN: the stream length must come from the header cbSize (`vb6_bag_rd32(p + 20)`)'
    }
    if ((Count-In $bag 'cb \+ 8u <= \(uint64_t\)n - 16u') -ne 1) {
        $viol += 'BAG-BOUND: the cbSize-derived length is not bounded by the bytes actually available'
    }
    # IPictureDisp, not IPicture: downstream reads (.Type/.Handle/.Width) are late-bound.
    if ((Count-In $bag '0x7BF80981, 0xBF32') -lt 1) {
        $viol += 'BAG-IID: vb6_bag_ole_picture must ask for IID_IPictureDisp (0x7BF80981)'
    }
    if ((Count-In $bag 'pd\.picType = PICTYPE_BITMAP') -lt 1) {
        $viol += 'BAG-BITMAP: the fallback no longer produces a PICTYPE_BITMAP picture'
    }
}

# ---------- 2) DI stubs: HIMAGELIST is a pointer, never truncate it ----------
$di = Read-Text "src/rtl/core/di/vb6_di_user32_stubs.c"
if ($di) {
    foreach ($fn in @('vb6_di_ImageList_AddIcon', 'vb6_di_ImageList_ReplaceIcon')) {
        $idx = $di.IndexOf($fn + "(")
        if ($idx -lt 0) { $viol += ("DI-MISSING: " + $fn); continue }
        $body = $di.Substring($idx, [Math]::Min(1200, $di.Length - $idx))
        if ($body -match '\(uint32_t\)hImageList') {
            $viol += ("DI-TRUNC: " + $fn + " still folds hImageList to 32 bits (HIMAGELIST is a heap pointer)")
        }
        if ($body -notmatch 'ImageList_ReplaceIcon') {
            $viol += ("DI-API: " + $fn + " does not call ImageList_ReplaceIcon")
        }
    }
    # hIcon stays zero-extended (it IS a kernel handle) - pin that we did not drop it too.
    if ((Count-In $di '\(uint32_t\)hIcon') -lt 2) {
        $viol += 'DI-ICON: hIcon zero-extension disappeared from both ImageList stubs'
    }
}

# ---------- 3) the live fixture is present ----------
foreach ($f in @("tests/b790_bag_picture_icon/B790.vbp",
                 "tests/b790_bag_picture_icon/Uc790.ctl",
                 "tests/b790_bag_picture_icon/XF790.frm",
                 "tests/b790_bag_picture_icon/XF790.frx")) {
    if (-not (Test-Path (Join-Path $Root $f))) { $viol += ("FIXTURE-MISSING " + $f) }
}

if ($viol.Count -gt 0) {
    Write-Host ("FAIL bag_picture_ole_authority ({0} issue(s))" -f $viol.Count)
    $viol | ForEach-Object { Write-Host ("  " + $_) }
    exit 1
}
Write-Host "OK bag_picture_ole_authority"
