# check_msxml_native_authority.ps1 - b963 native MSXML object model (version-agnostic).
# R1 native source exposes version-agnostic ProgID/CLSID constructors and never loads msxml*.dll
# R2 CreateObject / NewObjectClsid / NewVb6RuntimeClass all route to the native constructors
# R3 the RTL file is registered in all six embedding/link sites with resource id 253
# R4 live fixture tests/b963_msxml_native.bas + serve script are registered and called (x64+x86)
# R5 VARIANT->BSTR conversions go through vb6_ComChangeType (no direct VariantChangeType VT_BSTR)
# R6 ai/115 carries the C3(b963) coverage column and the native-model section
# Usage: powershell -File scripts\check_msxml_native_authority.ps1   (0 = green, 1 = red)
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$bad = @()
function Read-Utf8([string]$rel) {
    $p = Join-Path $root $rel
    if (-not (Test-Path -LiteralPath $p)) { return $null }
    return [IO.File]::ReadAllText($p, [Text.Encoding]::UTF8)
}
$msxml = Read-Utf8 'src\rtl\core\vb6forms\vb6forms_msxml.c'
$vbcom = Read-Utf8 'src\rtl\core\vb6com\vb6com.c'
$vbhdr = Read-Utf8 'src\rtl\core\vb6com\vb6com.h'
$conv = Read-Utf8 'src\rtl\core\vb6rtl\vb6rtl_conv.c'
$cmake = Read-Utf8 'CMakeLists.txt'
$brtl = Read-Utf8 'scripts\build_rtl_libs.ps1'
$rc = Read-Utf8 'src\driver\c3rtl.rc'
$reh = Read-Utf8 'src\driver\rtl_embedded.hpp'
$rec = Read-Utf8 'src\driver\rtl_embedded.cpp'
$lnk = Read-Utf8 'src\driver\driver_link.cpp'
$run = Read-Utf8 'tests\run_tests.ps1'
$docPath = @(Get-ChildItem -LiteralPath (Join-Path $root 'ai') -Filter '115-*.md' -File | Select-Object -First 1)
$doc = $null
if ($docPath.Count -gt 0) { $doc = [IO.File]::ReadAllText($docPath[0].FullName, [Text.Encoding]::UTF8) }
foreach ($p in @(@('vb6forms_msxml.c',$msxml),@('vb6com.c',$vbcom),@('vb6com.h',$vbhdr),@('vb6rtl_conv.c',$conv),
    @('CMakeLists.txt',$cmake),@('build_rtl_libs.ps1',$brtl),@('c3rtl.rc',$rc),@('rtl_embedded.hpp',$reh),
    @('rtl_embedded.cpp',$rec),@('driver_link.cpp',$lnk),@('run_tests.ps1',$run),@('ai/115',$doc))) {
    if ($null -eq $p[1]) { $bad += ('missing ' + $p[0]) }
}
if ($bad.Count -gt 0) { $bad | ForEach-Object { Write-Host ('FAIL ' + $_) -ForegroundColor Red }; exit 1 }

# R1
foreach ($sym in @('mxNormClass','vb6_Msxml_IsProgramId','vb6_Msxml_NewFromProgId','vb6_Msxml_IsClsid','vb6_Msxml_NewFromClsid')) {
    if ($msxml.IndexOf($sym) -lt 0) { $bad += ('R1 missing ' + $sym) }
}
if ($msxml -match 'LoadLibraryW\s*\(\s*L"msxml') { $bad += 'R1 native MSXML must not LoadLibrary msxml*.dll' }
if ($msxml -match 'CoCreateInstance\s*\(') { $bad += 'R1 native MSXML must not CoCreateInstance' }
if ($msxml -notmatch 'if \(_wcsnicmp\(p, prefs\[i\], n\) == 0\)') { $bad += 'R1 version/library prefix stripping missing' }
if ($msxml.IndexOf('L"msxml2."') -lt 0) { $bad += 'R1 msxml2. prefix list missing' }

# R2
if ($vbcom -notmatch 'vb6_Msxml_IsProgramId\(progId\)[\s\S]{0,160}vb6_Msxml_NewFromProgId\(progId\)') { $bad += 'R2 CreateObject hook missing' }
if ($vbcom -notmatch 'vb6_Msxml_NewFromClsid\(clsidStr, className\)') { $bad += 'R2 NewObjectClsid hook missing' }
if ($conv -notmatch 'vb6_Msxml_IsProgramId\(className\)[\s\S]{0,160}vb6_Msxml_NewFromProgId\(className\)') { $bad += 'R2 NewVb6RuntimeClass hook missing' }
if ($vbhdr.IndexOf('vb6_Msxml_NewFromProgId') -lt 0) { $bad += 'R2 vb6com.h declaration missing' }

# R3
if ($cmake.IndexOf('vb6forms_msxml.c') -lt 0) { $bad += 'R3 CMakeLists missing' }
if ($brtl.IndexOf("'vb6forms_msxml.c'") -lt 0) { $bad += 'R3 build_rtl_libs missing' }
if ($rc.IndexOf('253 RCDATA "../rtl/core/vb6forms/vb6forms_msxml.c"') -lt 0) { $bad += 'R3 c3rtl.rc id 253 missing' }
if ($reh.IndexOf('RTL_VB6FORMS_MSXML_C') -lt 0 -or $reh -notmatch 'RTL_VB6FORMS_MSXML_C\s*=\s*253') { $bad += 'R3 rtl_embedded.hpp id 253 missing' }
if ($rec.IndexOf('vb6forms_msxml.c') -lt 0) { $bad += 'R3 rtl_embedded.cpp entry missing' }
if ($lnk.IndexOf('/vb6forms_msxml.c') -lt 0) { $bad += 'R3 driver_link.cpp source missing' }

# R4
foreach ($rel in @('tests\b963_msxml_native.bas','tests\b963_msxml_serve.ps1')) {
    if (-not (Test-Path -LiteralPath (Join-Path $root $rel))) { $bad += ('R4 missing ' + $rel) }
}
if ($run.IndexOf('function Test-MsxmlNative') -lt 0) { $bad += 'R4 Test-MsxmlNative helper missing' }
if ($run.IndexOf('Test-MsxmlNative "b963_msxml_native_x64"') -lt 0 -or $run.IndexOf('Test-MsxmlNative "b963_msxml_native_x86"') -lt 0) { $bad += 'R4 Test-MsxmlNative calls (x64+x86) missing' }
foreach ($needle in @('B963-TYPE=DOMDocument','B963-XSL-TN=','B963-XHR=200','B963-SXHR=200','B963-DONE')) {
    if ($run.IndexOf($needle) -lt 0) { $bad += ('R4 needle missing ' + $needle) }
}

# R5
if ($msxml -match 'VariantChangeType\s*\([^;\r\n]*VT_BSTR') { $bad += 'R5 direct VariantChangeType to VT_BSTR (use vb6_ComChangeType)' }
if ($msxml.IndexOf('vb6_ComChangeType(&tmp, v, VT_BSTR)') -lt 0) { $bad += 'R5 vb6_ComChangeType VT_BSTR consumer missing' }

# R6
if ($doc.IndexOf('| C3(b963) |') -lt 0) { $bad += 'R6 ai/115 C3(b963) column missing' }
if ($doc.IndexOf('## 7. C3 ') -lt 0 -or $doc.IndexOf('b963 native MSXML') -lt 0) { $bad += 'R6 ai/115 section 7 missing' }

if ($bad.Count -gt 0) {
    Write-Host ('FAIL msxml_native_authority: ' + $bad.Count + ' violation(s)') -ForegroundColor Red
    $bad | ForEach-Object { Write-Host ('  - ' + $_) -ForegroundColor Red }
    exit 1
}
Write-Host 'PASS msxml_native_authority (R1..R6)' -ForegroundColor Green
exit 0
