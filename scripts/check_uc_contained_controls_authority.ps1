#!/usr/bin/env powershell
# check_uc_contained_controls_authority.ps1 - structural sentinel: SomeUC.ContainedControls is
# bound to the RECEIVER (account #305, cut 373).
#
# Background (measured, ComCtlsDemo): all four .ctl files declare
#   Public Property Get ContainedControls() As VBRUN.ContainedControls
#   Set ContainedControls = UserControl.ContainedControls
# and that body used to emit the process-wide singleton vb6_UserControl_ContainedControls
# (formHwnd = 0). Whoever finally read the collection resolved the owner window through
# vb6_uc_controlsForm()'s fallback to vb6_ucCurrent - which is the CALLER, not the collection's
# owner. CbrBand.cls:129 `For Each ControlEnum In ShadowCoolBar.ContainedControls` is exactly
# that shape (a plain .cls reading a CoolBar's collection while vb6_ucCurrent is some other UC),
# so the enumeration returned another window's children and CbrBand.Child could not find
# Command4 / CheckBoxW1 -> two CoolBar bands stayed empty.
#
# The fix has two halves and this gate pins both:
#   1) emit: CCodeGen::hostPseudoRtlSymbol (the single assembly point of the host-pseudo table)
#      answers that one row with the receiver-bound call vb6_UC_ContainedControls((void*)me);
#   2) RTL: vb6_UC_ContainedControls(void* self) derives the owner window from self and only
#      falls back to vb6_ucCurrent when self cannot answer.
# A live fixture (tests/b789_uc_contained_controls) locks the runtime answer 2-vs-1; the emit
# shape is locked by Test-CodegenNote uc_contained_controls_receiver_bound_shape.
# Same family as check_uc_scale_units.ps1 / check_host_pseudo_table.ps1; invoked by the
# [STATIC] items in run_tests.ps1.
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

# ---------- 1) RTL: the receiver-bound entry exists and derives the window from self ----------
$rtl = Read-Text "src/rtl/core/vb6forms/uc/uc_controls.c"
if ($rtl) {
    if ((Count-In $rtl 'void\*\s+vb6_UC_ContainedControls\(void\*\s+self\)\s*\{') -ne 1) {
        $viol += 'RTL-DEF: uc_controls.c has no `void* vb6_UC_ContainedControls(void* self) {`'
    }
    if ((Count-In $rtl 'vb6_UC_HwndOf\(self\)') -lt 1) {
        $viol += 'RTL-SELF: the entry does not derive the owner window from self (no vb6_UC_HwndOf(self))'
    }
    # The vb6_ucCurrent fallback is allowed, but only as the "self could not answer" tail.
    # The old shape was a bare fallback inside the shared resolver; here the fallback must be
    # guarded by !hw so a resolvable receiver never reaches it.
    if ((Count-In $rtl 'if \(!hw && vb6_ucCurrent\)') -ne 1) {
        $viol += 'RTL-FALLBACK: the vb6_ucCurrent fallback is not guarded by `if (!hw && vb6_ucCurrent)`'
    }
    if ((Count-In $rtl 'void\*\s+vb6_UserControl_ContainedControls\s*=') -ne 1) {
        $viol += 'RTL-ALIAS: the legacy global vb6_UserControl_ContainedControls is no longer defined (compat alias for existing products)'
    }
}

# ---------- 2) declarations generated code can see (vb6forms.h umbrella) ----------
$hdrPub = Read-Text "src/rtl/core/vb6forms/vb6forms_controls.h"
if ($hdrPub -and (Count-In $hdrPub 'void\*\s+vb6_UC_ContainedControls\(void\* self\);') -ne 1) {
    $viol += 'RTL-DECL: vb6forms_controls.h does not declare vb6_UC_ContainedControls(void* self) (generated code would take the C4013 implicit-int path and truncate the pointer on x64)'
}
$hdrInt = Read-Text "src/rtl/core/vb6forms/vb6forms_uc_internal.h"
if ($hdrInt -and (Count-In $hdrInt 'void\*\s+vb6_UC_ContainedControls\(void\* self\);') -ne 1) {
    $viol += 'RTL-DECL-INT: vb6forms_uc_internal.h does not declare vb6_UC_ContainedControls(void* self)'
}

# ---------- 3) emit: exactly one assembly site, and it is the bound call ----------
$cgen = Read-Text "src/backend/cgen_util_com.cpp"
if ($cgen) {
    if ((Count-In $cgen 'vb6_UC_ContainedControls\(\(void\*\)me\)') -ne 1) {
        $viol += 'EMIT-SITE: cgen_util_com.cpp must assemble the bound call exactly once (hostPseudoRtlSymbol)'
    }
    if ((Count-In $cgen 'hostPseudoLower\(r->name\) == "containedcontrols"') -ne 1) {
        $viol += 'EMIT-GATE: the ContainedControls row is not the one being routed to the bound call'
    }
}
# No other compiler-side file may hand out the legacy singleton again: that is the old answer.
# Comments are stripped first -- the symbol is named in the narrative on purpose, and a prose
# mention is not a second authority (same rule as check_host_pseudo_table.ps1's deny list).
$srcFiles = @(Get-ChildItem -Path (Join-Path $Root "src") -Recurse -Include *.cpp, *.inc, *.hpp, *.h |
              Where-Object { $_.FullName -notmatch '\\rtl\\' })
foreach ($f in $srcFiles) {
    $code = Get-Content -Raw -Encoding UTF8 -LiteralPath $f.FullName
    if (-not $code) { continue }
    $code = [regex]::Replace($code, '/\*[\s\S]*?\*/', ' ')
    $code = [regex]::Replace($code, '(?m)//.*$', ' ')
    $n = Count-In $code 'vb6_UserControl_ContainedControls'
    if ($n -gt 0) {
        $viol += ("EMIT-LEGACY: " + $f.FullName.Substring($Root.Length + 1) + " still hands out the singleton in code (" + $n + ")")
    }
}
# The single assembly point must still be the one the four consumers use.
$helpers = Read-Text "src/backend/detail/util/cgen_helpers.inc"
if ($helpers -and (Count-In $helpers 'std::string\s+hostPseudoRtlSymbol\(') -lt 1) {
    $viol += 'EMIT-DECL: cgen_helpers.inc lost the hostPseudoRtlSymbol declaration'
}

# ---------- 4) the live fixture exists (the 2-vs-1 runtime answer) ----------
foreach ($f in @("tests/b789_uc_contained_controls/B789.vbp",
                 "tests/b789_uc_contained_controls/Uc789Inner.ctl",
                 "tests/b789_uc_contained_controls/Uc789Outer.ctl",
                 "tests/b789_uc_contained_controls/Cls789.cls")) {
    if (-not (Test-Path (Join-Path $Root $f))) { $viol += ("FIXTURE-MISSING " + $f) }
}

if ($viol.Count -gt 0) {
    Write-Host ("FAIL uc_contained_controls_authority ({0} issue(s))" -f $viol.Count)
    $viol | ForEach-Object { Write-Host ("  " + $_) }
    exit 1
}
Write-Host "OK uc_contained_controls_authority"
