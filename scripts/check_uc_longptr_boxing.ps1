# check_uc_longptr_boxing.ps1
# Static guard: UC property bridge (boxUcGetter / unboxUcSetter) must NOT
# lump `longptr` into the `long` (VT_I4 / int32) arm.
# On x64, VB6 LongPtr is 64-bit (HBITMAP/HICON/HIMAGELIST). Boxed as VT_I4
# it loses upper bits; unbox via (int32_t) then widens with sign-extension.
# The fix routes `longptr` through _Generic on intptr_t so it lands VT_I8.
# ASCII only, UTF-8 BOM, CRLF per repo conventions.

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$srcPath = [IO.Path]::Combine($root, "src", "backend", "detail", "module", "cgen_form_uc_props.inc")
if (-not [IO.File]::Exists($srcPath)) {
    Write-Host "FAIL: cannot find $srcPath"
    exit 1
}
$text = [IO.File]::ReadAllText($srcPath)

$checks = @(
    @{ name = "L1 boxUcGetter longptr delegates to boxToVariant";
       pat  = 'vb == "longptr"\)\s*return\s+boxToVariant\(' },
    @{ name = "L2 unboxUcSetter longptr -> VariantToLongPtr";
       pat  = 'vb == "longptr"\) return "\(intptr_t\)vb6_VariantToLongPtr\("' },
    @{ name = "L3 no combined 'long || longptr' shortcut in box arm";
       pat  = 'vb == "long" \|\| vb == "longptr"\) return "vb6_VariantLong' }
)

$fail = 0
foreach ($c in $checks) {
    $m = ([regex]::Matches($text, $c.pat)).Count
    if ($c.name -like "L3*") {
        # L3 must be ZERO (the old shortcut is gone).
        if ($m -eq 0) { Write-Host ("  ok   {0} = 0 (shortcut removed)" -f $c.name) }
        else { Write-Host ("  FAIL {0} = {1} (should be 0)" -f $c.name, $m); $fail++ }
    } else {
        if ($m -ge 1) { Write-Host ("  ok   {0} = {1}" -f $c.name, $m) }
        else { Write-Host ("  FAIL {0} = 0 (expected >=1)" -f $c.name); $fail++ }
    }
}
if ($fail -eq 0) {
    Write-Host "PASS: UC longptr box/unbox are their own arms on x64-correct widths (L1..L3)."
    exit 0
} else {
    Write-Host "FAIL: $fail LongPtr boxing guards broken in $srcPath."
    Write-Host "Symptom when this guard fails: ImageList icons vanish across ListView/Toolbar/"
    Write-Host "StatusBar/Menu/TabStrip/TreeView/ImageCombo/CoolBar (handle upper 32 bits lost)."
    exit 1
}
