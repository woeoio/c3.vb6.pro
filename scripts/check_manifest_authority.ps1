# check_manifest_authority.ps1
# Static guard for the C3 built-in application manifest (driver_link.cpp / C29-M / P20-41).
# Ensures the injected manifest keeps BOTH of its two load-bearing blocks:
#   1) comctl6 dependency (Microsoft.Windows.Common-Controls v6) - themed controls.
#   2) dpiAware = true  - System-DPI awareness (363; VB6 IDE embeds this too).
# If either line goes missing (silent regression in driver_link.cpp), this check FAILs.
# ASCII only + UTF-8 BOM + CRLF per repo script conventions.

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$srcPath = [IO.Path]::Combine($root, "src", "driver", "driver_link.cpp")
if (-not [IO.File]::Exists($srcPath)) {
    Write-Host "FAIL: cannot find $srcPath"
    exit 1
}
$text = [IO.File]::ReadAllText($srcPath)

$checks = @(
    @{ name = "M1 comctl6 assemblyIdentity"; pat = "Microsoft\.Windows\.Common-Controls" },
    @{ name = "M2 comctl6 version 6.0.0.0";  pat = 'version=\\"6\.0\.0\.0\\"' },
    @{ name = "M3 comctl6 publicKeyToken";   pat = "6595b64144ccf1df" },
    @{ name = "M4 dpiAware element";         pat = "dpiAware" },
    @{ name = "M5 dpiAware SMI ns";          pat = "schemas\.microsoft\.com/SMI/2005/WindowsSettings" },
    @{ name = "M6 windowsSettings wrapper";  pat = "windowsSettings" },
    @{ name = "M7 asm.v3 application";       pat = "schemas-microsoft-com:asm\.v3" }
    @{ name = "M8 dpi-unaware gate";        pat = "options\.dpiUnaware" }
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
    Write-Host "PASS: built-in manifest has comctl6 + dpiAware (M1..M7)."
    exit 0
} else {
    Write-Host "FAIL: $fail manifest authority markers missing in $srcPath."
    exit 1
}
