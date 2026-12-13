#!/usr/bin/env powershell
# check_uc_combo_popup_dismiss_authority.ps1 - structural sentinel: the VB.ComboBox
# dropdown mirror must actually DISMISS (account #305, cut 389).
#
# Background (measured on the CheckBoxCombo demo):
#   cut 388 popped the UC's sibling ListBox as a desktop-child popup and hooked only
#   WM_KILLFOCUS on the mirror. That hook never fires:
#     - SetFocus(mirror) fails because the mirror is a WS_CHILD whose parent is the
#       desktop (GetGUIThreadInfo still reports the previously focused control), so the
#       mirror never owns focus and never receives WM_KILLFOCUS;
#     - the real capture owner is the native ComboLBox (Win32 combos SetCapture to it and
#       it is itself reparented to the desktop); every outside click is delivered there.
#   Result: the dropdown stayed on screen after clicking anywhere else, and stayed on the
#   desktop after minimizing the app (it is HWND_TOPMOST + child-of-desktop).
#
# The fix keeps two real channels and this gate pins both plus the state reset:
#   A) ComboLBox subclass: WM_LBUTTONDOWN / WM_NCLBUTTONDOWN outside the popup rect ->
#      hide; WM_CAPTURECHANGED -> hide (clicked another window / another app).
#   B) top-level form subclass: WM_ACTIVATE(WA_INACTIVE) / WM_ACTIVATEAPP(0) /
#      WM_SIZE(SIZE_MINIMIZED) / WM_SHOWWINDOW(0) -> hide.
#   C) hiding also sends CB_SHOWDROPDOWN(FALSE) to the native combo, otherwise the combo
#      still believes it is dropped and the next arrow click only closes it (two clicks
#      needed to reopen).
#
# Same family as check_uc_contained_controls_authority.ps1 / check_uc_scale_units.ps1;
# invoked by the [STATIC] items in run_tests.ps1.
param(
    [string]$Root = (Split-Path -Parent $PSScriptRoot)
)
$ErrorActionPreference = "Continue"
$viol = @()

function Read-Text([string]$rel) {
    $p = Join-Path $Root $rel
    if (-not (Test-Path $p)) { $script:viol += ("MISSING " + $rel); return "" }
    return (Get-Content -Raw -LiteralPath $p)
}
function Count-In([string]$text, [string]$pat) {
    if (-not $text) { return 0 }
    return ([regex]::Matches($text, $pat)).Count
}
# Comments name the withdrawn shapes on purpose ("SetFocus(mirror) fails ..."), so the
# source checks below must look at code only.
function Strip-Comments([string]$text) {
    if (-not $text) { return "" }
    $out = @()
    foreach ($ln in ($text -split "`r?`n")) {
        if ($ln -match '^\s*(//|/\*|\*)') { continue }
        $out += $ln
    }
    return ($out -join "`n")
}

# ---------- 1) the popup lifecycle lives in the mirror file ----------
$rtlRaw = Read-Text "src/rtl/core/vb6forms/uc/uc_combo_mirror388.c"
$rtl = Strip-Comments $rtlRaw
if ($rtl) {
    if ((Count-In $rtl 'static\s+void\s+vb6_uc_popupHide389\(void\)\s*\{') -ne 1) {
        $viol += 'RTL-HIDE: uc_combo_mirror388.c has no `static void vb6_uc_popupHide389(void)`'
    }
    if ((Count-In $rtl 'static\s+void\s+vb6_uc_popupClear389\(int\s+closeCombo\)\s*\{') -ne 1) {
        $viol += 'RTL-CLEAR: the shared clear/close helper is missing (hide and re-show must share one state reset)'
    }
    # C) the combo's own "dropped" flag must be reset when we dismiss.
    if ((Count-In $rtl 'SendMessageW\(c,\s*CB_SHOWDROPDOWN,\s*\(WPARAM\)FALSE,\s*0\)') -ne 1) {
        $viol += 'RTL-STATE: dismissing does not send CB_SHOWDROPDOWN(FALSE) -- the native combo stays "dropped" and the next arrow click only closes it'
    }
    # The dead 388 hook must be gone: a child-of-desktop popup never owns focus.
    if ((Count-In $rtl 'SetFocus\(') -ne 0) {
        $viol += 'RTL-FOCUS: SetFocus( is back in the mirror file (it cannot work on a WS_CHILD of the desktop; the focus channel is dead)'
    }
    # A) capture-owner channel.
    if ((Count-In $rtl 'static\s+LRESULT\s+CALLBACK\s+vb6_uc_comboLBox389\(HWND h,') -ne 1) {
        $viol += 'RTL-LBOX: no ComboLBox subclass -- outside clicks are delivered to the capture owner (the native ComboLBox), not to the mirror'
    }
    if ((Count-In $rtl 'case\s+WM_LBUTTONDOWN:') -lt 1) {
        $viol += 'RTL-LBOX-CLICK: the ComboLBox subclass does not handle WM_LBUTTONDOWN'
    }
    if ((Count-In $rtl 'case\s+WM_CAPTURECHANGED:') -lt 2) {
        $viol += 'RTL-CAPTURE: WM_CAPTURECHANGED must be handled on both the mirror and the ComboLBox (clicking another app drops capture)'
    }
    # B) owner-window channel.
    if ((Count-In $rtl 'static\s+LRESULT\s+CALLBACK\s+vb6_uc_owner389\(HWND h,') -ne 1) {
        $viol += 'RTL-OWNER: no top-level form subclass -- minimize / app deactivate has no way to dismiss'
    }
    if ((Count-In $rtl 'case\s+WM_ACTIVATE:') -lt 1 -or (Count-In $rtl 'WA_INACTIVE') -lt 1) {
        $viol += 'RTL-OWNER-ACT: the owner subclass does not hide on WM_ACTIVATE(WA_INACTIVE)'
    }
    if ((Count-In $rtl 'case\s+WM_ACTIVATEAPP:') -lt 1) {
        $viol += 'RTL-OWNER-APP: the owner subclass does not hide on WM_ACTIVATEAPP(0)'
    }
    if ((Count-In $rtl 'case\s+WM_SIZE:') -lt 1 -or (Count-In $rtl 'SIZE_MINIMIZED') -lt 1) {
        $viol += 'RTL-OWNER-MIN: the owner subclass does not hide on WM_SIZE(SIZE_MINIMIZED) -- the reported "minimized but still on the desktop" shape'
    }
    # Both channels must be installed by the show path (2 SetWindowSubclass calls there).
    $showIdx = $rtl.IndexOf('static void vb6_uc_popupShow389')
    if ($showIdx -lt 0) {
        $viol += 'RTL-SHOW: vb6_uc_popupShow389 is missing'
    } else {
        $showBody = $rtl.Substring($showIdx)
        $endIdx = $showBody.IndexOf('static LRESULT CALLBACK vb6_uc_mirrorHide388')
        if ($endIdx -gt 0) { $showBody = $showBody.Substring(0, $endIdx) }
        if ((Count-In $showBody 'g_setWindowSubclass388\(') -lt 2) {
            $viol += 'RTL-INSTALL: the show path must install both the ComboLBox and the owner subclass'
        }
    }
    # At least three hide call sites (outside click, capture loss, owner messages).
    if ((Count-In $rtl 'vb6_uc_popupHide389\(\);') -lt 3) {
        $viol += 'RTL-CALLSITES: fewer than 3 dismiss call sites (outside click / capture loss / owner window)'
    }
    # The capture-owner subclass must be installed once per ComboLBox.
    if ((Count-In $rtl 'VB6_LBox389') -lt 2) {
        $viol += 'RTL-ONCE: the ComboLBox subclass is not guarded by the VB6_LBox389 property (double install)'
    }
}

# ---------- 2) the live fixture (A/B: 388 leaves it on screen, 389 dismisses) ----------
foreach ($f in @("tests/b804_combo_popup_dismiss/B804.vbp",
                 "tests/b804_combo_popup_dismiss/Uc804.ctl",
                 "tests/b804_combo_popup_dismiss/Fr804.frm")) {
    if (-not (Test-Path (Join-Path $Root $f))) { $viol += ("FIXTURE-MISSING " + $f) }
}
$uc = Read-Text "tests/b804_combo_popup_dismiss/Uc804.ctl"
if ($uc) {
    if ((Count-In $uc 'Controls\.Add\("VB\.ComboBox"') -lt 1) {
        $viol += 'FIXTURE-SHAPE: the fixture no longer builds its combo through Controls.Add("VB.ComboBox") -- the mirror is never attached'
    }
    if ((Count-In $uc 'lst804\.AddItem') -lt 1) {
        $viol += 'FIXTURE-ITEMS: the sibling ListBox has no items -- the mirror scan requires LB_GETCOUNT > 0'
    }
}
$frm = Read-Text "tests/b804_combo_popup_dismiss/Fr804.frm"
if ($frm) {
    foreach ($needle in @('B804-OPEN=', 'B804-CAP=', 'B804-ACT=', 'B804-MIN=', 'B804-DONE')) {
        if ((Count-In $frm ([regex]::Escape($needle))) -lt 1) {
            $viol += ("FIXTURE-NEEDLE: Fr804.frm no longer emits " + $needle)
        }
    }
}

# ---------- 3) the gate itself must be wired into the runner ----------
$runner = Read-Text "tests/run_tests.ps1"
if ($runner) {
    if ((Count-In $runner 'check_uc_combo_popup_dismiss_authority\.ps1') -lt 1) {
        $viol += 'RUNNER: run_tests.ps1 does not call check_uc_combo_popup_dismiss_authority.ps1'
    }
    if ((Count-In $runner 'Test-UcComboPopupDismissAuthority') -lt 2) {
        $viol += 'RUNNER: Test-UcComboPopupDismissAuthority is not both defined and invoked (a gate that never runs is dead code)'
    }
    if ((Count-In $runner 'b804_combo_popup_dismiss') -lt 1) {
        $viol += 'RUNNER: the b804 fixture is not registered in run_tests.ps1'
    }
}

if ($viol.Count -gt 0) {
    Write-Host ("FAIL uc_combo_popup_dismiss_authority ({0} issue(s))" -f $viol.Count)
    $viol | ForEach-Object { Write-Host ("  " + $_) }
    exit 1
}
Write-Host "OK uc_combo_popup_dismiss_authority"
