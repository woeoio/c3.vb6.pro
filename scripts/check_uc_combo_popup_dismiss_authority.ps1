#!/usr/bin/env powershell
# check_uc_combo_popup_dismiss_authority.ps1 - structural sentinel for the VB.ComboBox dropdown
# mirror: it must DISMISS (cut 389) and its items must be CHECKBOXES that can be ticked (cut 390).
#
# Background (measured on the CheckBoxCombo demo):
#   cut 388 popped the UC's sibling ListBox as a desktop-child popup and hooked only
#   WM_KILLFOCUS on the mirror. That hook never fires:
#     - SetFocus(mirror) fails because the mirror is a WS_CHILD whose parent is the desktop
#       (GetGUIThreadInfo still reports the previously focused control);
#     - the real capture owner is the native ComboLBox (Win32 combos SetCapture to it and it is
#       itself a desktop child); every outside click is delivered there.
#   Result: the dropdown stayed on screen after clicking anywhere else, and stayed on the
#   desktop after minimizing the app.
#
#   cut 390 then had to make the items look/behave like VB6's Style=1 (Checkbox) ListBox:
#     - the tick state IS the list box's per-item selection (`Selected(i)`), so the control must
#       be created with LBS_MULTIPLESEL;
#     - owner-draw notifications still land on the UC host even after the mirror is reparented
#       (measured: WM_DRAWITEM.hwndItem == mirror, delivered to the UC host), so the UC host
#       forwards them to the popup host, which paints checkbox + text.
#
# Rules pinned here:
#   A) dismissal: ComboLBox subclass (outside click / capture loss) + top-level form subclass
#      (WM_ACTIVATEAPP(0) / WM_SIZE(SIZE_MINIMIZED) / WM_SHOWWINDOW(0)); hiding also sends
#      CB_SHOWDROPDOWN(FALSE) so the combo's own "dropped" flag is reset.
#      WM_ACTIVATE(WA_INACTIVE) must NOT be a dismissal channel: clicking an item makes the
#      popup host the thread's active window while the form stays foreground, so that message
#      would close the list on the first tick (measured, cut 390).
#   B) checkbox items: Style=1 design list boxes get LBS_MULTIPLESEL (+ OWNERDRAWFIXED/HASSTRINGS
#      when hidden, i.e. when they are the popup source), the mirror is reparented under our own
#      popup host, and the host paints checkbox + text from LB_GETSEL / LB_GETCARETINDEX.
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
    # ⚠ 必须显式 -Encoding UTF8: PS 5.1 的默认编码是 ANSI(GBK), 把 UTF-8 源码按 GBK 解码时
    # 一个以 0x81-0xFE 结尾的汉字会把后面的 0x0A 当成双字节的第二半吃掉 ⇒ **换行被吞**,
    # 注释与下一行粘成一行 (实测: uc_host.c 1547 行被读成 1290 行, 函数定义粘在 // 注释后面
    # 于是被 Strip-Comments 整行丢掉)。PS 7 默认 UTF-8, 所以只在 5.1 下红。
    return (Get-Content -Raw -Encoding UTF8 -LiteralPath $p)
}
function Count-In([string]$text, [string]$pat) {
    if (-not $text) { return 0 }
    return ([regex]::Matches($text, $pat)).Count
}
# Comments name the withdrawn shapes on purpose ("SetFocus(mirror) fails ...", "WM_ACTIVATE ...
# would close the list"), so the source checks below must look at code only.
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
$rtl = Strip-Comments (Read-Text "src/rtl/core/vb6forms/uc/uc_combo_mirror388.c")
if ($rtl) {
    if ((Count-In $rtl 'static\s+void\s+vb6_uc_popupHide389\(void\)\s*\{') -ne 1) {
        $viol += 'RTL-HIDE: uc_combo_mirror388.c has no `static void vb6_uc_popupHide389(void)`'
    }
    if ((Count-In $rtl 'static\s+void\s+vb6_uc_popupClear389\(int\s+closeCombo\)\s*\{') -ne 1) {
        $viol += 'RTL-CLEAR: the shared clear/close helper is missing (hide and re-show must share one state reset)'
    }
    # A) the combo's own "dropped" flag must be reset when we dismiss.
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
        $viol += 'RTL-CAPTURE: WM_CAPTURECHANGED must be handled on both the mirror and the ComboLBox'
    }
    # capture released (not stolen) must re-arm, not dismiss: that is what keeps the list open
    # when a row is clicked.
    if ((Count-In $rtl 'if\s*\(!gain\s*&&\s*!cap\)') -ne 1) {
        $viol += 'RTL-CAPTURE-RELEASE: the "capture released, nobody took it" case is not separated from "someone stole it" (clicking a row would dismiss the list)'
    }
    # B) owner-window channel.
    if ((Count-In $rtl 'static\s+LRESULT\s+CALLBACK\s+vb6_uc_owner389\(HWND h,') -ne 1) {
        $viol += 'RTL-OWNER: no top-level form subclass -- minimize / app deactivate has no way to dismiss'
    }
    # negative: WM_ACTIVATE(WA_INACTIVE) is a false positive (the popup host becomes the
    # thread's active window when an item is clicked).
    if ((Count-In $rtl 'case\s+WM_ACTIVATE:') -ne 0) {
        $viol += 'RTL-OWNER-ACT: WM_ACTIVATE is used as a dismissal channel again -- clicking an item makes the popup host the active window and the form gets WA_INACTIVE, so the list would close on the first tick'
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
    if ((Count-In $rtl 'vb6_uc_popupHide389\(\);') -lt 3) {
        $viol += 'RTL-CALLSITES: fewer than 3 dismiss call sites (outside click / capture loss / owner window)'
    }
    if ((Count-In $rtl 'VB6_LBox389') -lt 2) {
        $viol += 'RTL-ONCE: the ComboLBox subclass is not guarded by the VB6_LBox389 property (double install)'
    }

    # ---------- 2) cut 390: checkbox items ----------
    if ((Count-In $rtl 'L"VB6_ComboPopup390"') -lt 1) {
        $viol += 'RTL-HOST: the popup host window class is gone -- without a parent of our own nobody can paint WM_DRAWITEM'
    }
    if ((Count-In $rtl 'SetParent\(mirror,\s*host\)') -ne 1) {
        $viol += 'RTL-HOST-PARENT: the mirror is not reparented under the popup host'
    }
    if ((Count-In $rtl 'case\s+WM_DRAWITEM:') -lt 1) {
        $viol += 'RTL-DRAW: the popup host does not handle WM_DRAWITEM'
    }
    if ((Count-In $rtl 'DFCS_BUTTONCHECK') -lt 1 -or (Count-In $rtl 'DFCS_CHECKED') -lt 1) {
        $viol += 'RTL-CHECKBOX: the item drawing no longer paints a checkbox (DFCS_BUTTONCHECK / DFCS_CHECKED)'
    }
    if ((Count-In $rtl 'LB_GETSEL') -lt 1) {
        $viol += 'RTL-STATE-READ: the tick state must come from the list box (LB_GETSEL), not from a private array'
    }
    if ((Count-In $rtl 'LB_SETITEMHEIGHT') -lt 1) {
        $viol += 'RTL-ITEMH: owner-draw item height is not set at show time (WM_MEASUREITEM went to the UC host before the popup existed)'
    }
    if ((Count-In $rtl 'int\s+vb6_UC_ComboPopupOwnerDraw390\(') -ne 1) {
        $viol += 'RTL-FORWARD: the WM_DRAWITEM forward entry is missing (owner-draw notifications still land on the UC host)'
    }
}

# ---------- 3) the design list box must carry Style / hidden ----------
$hostc = Strip-Comments (Read-Text "src/rtl/core/vb6forms/uc/uc_host.c")
if ($hostc) {
    if ((Count-In $hostc 'void\* vb6_UC_CreateDesignListBox\(int32_t left, int32_t top, int32_t width, int32_t height,\s*int32_t style, int32_t hidden\)') -ne 1) {
        $viol += 'RTL-CREATE: vb6_UC_CreateDesignListBox no longer takes (style, hidden) -- Style=1 (Checkbox) cannot be recognized'
    }
    if ((Count-In $hostc 'LBS_MULTIPLESEL') -lt 1) {
        $viol += 'RTL-CREATE-MS: Style=1 list boxes are not created with LBS_MULTIPLESEL (per-item selection is the tick state; without it only one tick can exist)'
    }
    if ((Count-In $hostc 'LBS_OWNERDRAWFIXED') -lt 1 -or (Count-In $hostc 'LBS_HASSTRINGS') -lt 1) {
        $viol += 'RTL-CREATE-OD: hidden Style=1 list boxes are not owner-draw (nothing would paint the checkboxes)'
    }
}
$hdr = Read-Text "src/rtl/core/vb6forms/vb6forms_controls.h"
if ($hdr -and (Count-In $hdr 'vb6_UC_CreateDesignListBox\(int32_t left, int32_t top, int32_t width, int32_t height,\s*int32_t style, int32_t hidden\);') -ne 1) {
    $viol += 'RTL-DECL: vb6forms_controls.h does not declare the (style, hidden) signature -- generated code would take the C4013 implicit-int path'
}
$ucw = Strip-Comments (Read-Text "src/rtl/core/vb6forms/uc/uc_host_window.c")
if ($ucw -and (Count-In $ucw 'vb6_UC_ComboPopupOwnerDraw390\(') -lt 1) {
    $viol += 'RTL-UCHOST: the UC host does not forward owner-draw notifications to the popup host'
}
$cgen = Read-Text "src/backend/module/cgen_form.cpp"
if ($cgen) {
    if ((Count-In $cgen 'iprop\("Style",\s*0\)') -lt 1) {
        $viol += 'CGEN-STYLE: cgen no longer emits the ListBox Style property (Style=1 would never reach the RTL)'
    }
    if ((Count-In $cgen 'iprop\("Visible",\s*-1\)\s*==\s*0\s*\?\s*1\s*:\s*0') -lt 1) {
        $viol += 'CGEN-HIDDEN: cgen no longer emits the design-time Visible flag (owner-draw would be enabled for visible list boxes too)'
    }
}

# ---------- 4) live fixtures (A/B: the previous build shows plain rows / no dismiss) ----------
foreach ($f in @("tests/b804_combo_popup_dismiss/B804.vbp",
                 "tests/b804_combo_popup_dismiss/Uc804.ctl",
                 "tests/b804_combo_popup_dismiss/Fr804.frm",
                 "tests/b805_combo_checkbox_items/B805.vbp",
                 "tests/b805_combo_checkbox_items/Uc805.ctl",
                 "tests/b805_combo_checkbox_items/Fr805.frm")) {
    if (-not (Test-Path (Join-Path $Root $f))) { $viol += ("FIXTURE-MISSING " + $f) }
}
$uc = Read-Text "tests/b804_combo_popup_dismiss/Uc804.ctl"
if ($uc) {
    if ((Count-In $uc 'Controls\.Add\("VB\.ComboBox"') -lt 1) {
        $viol += 'FIXTURE-SHAPE: b804 no longer builds its combo through Controls.Add("VB.ComboBox") -- the mirror is never attached'
    }
    if ((Count-In $uc 'lst804\.AddItem') -lt 1) {
        $viol += 'FIXTURE-ITEMS: b804 sibling ListBox has no items -- the mirror scan requires LB_GETCOUNT > 0'
    }
}
$uc5 = Read-Text "tests/b805_combo_checkbox_items/Uc805.ctl"
if ($uc5) {
    if ((Count-In $uc5 'Style\s*=\s*1') -lt 1) {
        $viol += 'FIXTURE-STYLE: b805 list box is no longer Style=1 (Checkbox) -- nothing to tick'
    }
    if ((Count-In $uc5 'lst805\.Selected\(') -lt 1) {
        $viol += 'FIXTURE-STATE: b805 no longer reads the tick state back through .Selected(i)'
    }
}
$frm = Read-Text "tests/b804_combo_popup_dismiss/Fr804.frm"
if ($frm) {
    foreach ($needle in @('B804-OPEN=', 'B804-CAP=', 'B804-ACT=', 'B804-MIN=', 'B804-DONE')) {
        if ((Count-In $frm ([regex]::Escape($needle))) -lt 1) {
            $viol += ("FIXTURE-NEEDLE: Fr804.frm no longer emits " + $needle)
        }
    }
    if ((Count-In $frm 'WM_ACTIVATE\s*,') -gt 0) {
        $viol += 'FIXTURE-ACT: Fr804.frm still drives the withdrawn WM_ACTIVATE(WA_INACTIVE) channel'
    }
}
$frm5 = Read-Text "tests/b805_combo_checkbox_items/Fr805.frm"
if ($frm5) {
    foreach ($needle in @('B805-OPEN=', 'B805-OD=', 'B805-C1=', 'B805-U1=', 'B805-STILL=', 'B805-DONE')) {
        if ((Count-In $frm5 ([regex]::Escape($needle))) -lt 1) {
            $viol += ("FIXTURE-NEEDLE: Fr805.frm no longer emits " + $needle)
        }
    }
}

# ---------- 5) the gate itself must be wired into the runner ----------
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
    if ((Count-In $runner 'b805_combo_checkbox_items') -lt 1) {
        $viol += 'RUNNER: the b805 fixture is not registered in run_tests.ps1'
    }
}

if ($viol.Count -gt 0) {
    Write-Host ("FAIL uc_combo_popup_dismiss_authority ({0} issue(s))" -f $viol.Count)
    $viol | ForEach-Object { Write-Host ("  " + $_) }
    exit 1
}
Write-Host "OK uc_combo_popup_dismiss_authority"
