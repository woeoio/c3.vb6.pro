# check_imagelist_handle_zeroext.ps1
# Static guard for the ImageList handle widening in vb6_di_user32_stubs.c.
# Windows StdPicture.Handle returns OLE_HANDLE (uint32). VB Long -> LongPtr
# sign-extends when bit31=1, corrupting the HBITMAP/HICON handle on x64.
# The fix in DI stubs: cast each handle arg to (uintptr_t)(uint32_t) before
# passing to comctl32. If anyone removes those masks, ImageList icons across
# the entire native-control corpus silently disappear again.
# ASCII only, UTF-8 BOM, CRLF per repo script conventions.

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$srcPath = [IO.Path]::Combine($root, "src", "rtl", "core", "di", "vb6_di_user32_stubs.c")
if (-not [IO.File]::Exists($srcPath)) {
    Write-Host "FAIL: cannot find $srcPath"
    exit 1
}
$text = [IO.File]::ReadAllText($srcPath)

$checks = @(
    @{ name = "H1 ImageList_Add hBmpImage zero-extend"; pat = "(?s)vb6_di_ImageList_Add\s*\([^)]*\)\s*\{[^}]*\(uintptr_t\)\(uint32_t\)hBmpImage[^}]*\}" },
    @{ name = "H2 ImageList_Add hBMMask zero-extend";   pat = "(?s)vb6_di_ImageList_Add\s*\([^)]*\)\s*\{[^}]*\(uintptr_t\)\(uint32_t\)hBMMask[^}]*\}" },
    @{ name = "H3 ImageList_AddIcon hIcon zero-extend"; pat = "(?s)vb6_di_ImageList_AddIcon\s*\([^)]*\)\s*\{[^}]*\(uintptr_t\)\(uint32_t\)hIcon[^}]*\}" },
    @{ name = "H4 ImageList_AddMasked hBmpImage zero-extend"; pat = "(?s)vb6_di_ImageList_AddMasked\s*\([^)]*\)\s*\{[^}]*\(uintptr_t\)\(uint32_t\)hBmpImage[^}]*\}" }
)

$fail = 0
foreach ($c in $checks) {
    $m = ([regex]::Matches($text, $c.pat)).Count
    if ($m -ge 1) {
        Write-Host ("  ok   {0} = {1}" -f $c.name, $m)
    } else {
        Write-Host ("  FAIL {0} = 0 (expected >=1)" -f $c.name)
        $fail++
    }
}
if ($fail -eq 0) {
    Write-Host "PASS: ImageList_Add/AddIcon/AddMasked zero-extend their handle args (H1..H4)."
    exit 0
} else {
    Write-Host "FAIL: $fail ImageList handle widening guards missing in $srcPath."
    Write-Host "Without them VB Long -> LongPtr sign-extends on x64 when bit31=1,"
    Write-Host "corrupting HBITMAP/HICON and silencing every ImageList icon in the UI."
    exit 1
}
