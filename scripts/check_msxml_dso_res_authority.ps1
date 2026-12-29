# check_msxml_dso_res_authority.ps1 - b969 DSOControl (IDSOControl) + res:// URL support.
# R1 native DSOControl object: kind, struct, name table, invoke, ProgID/CLSID mapping, canonical name
# R2 res:// path helper + XMLHTTP send branch + DOMDocument.load branch
# R3 live fixture tests/b969_msxml_dso_res.bas registered in run_tests.ps1 (x64 + x86) with needles
# R4 ai/115 C3 column marks IDSOControl rows Y and section 7/7.3 reflect b969 / res://
# R5 native MSXML still never LoadLibrary msxml*.dll / CoCreateInstance
# Usage: powershell -File scripts\check_msxml_dso_res_authority.ps1   (0 = green, 1 = red)
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$bad = @()
function Read-Utf8([string]$rel) {
    $p = Join-Path $root $rel
    if (-not (Test-Path -LiteralPath $p)) { return $null }
    return [IO.File]::ReadAllText($p, [Text.Encoding]::UTF8)
}
$msxml = Read-Utf8 'src\rtl\core\vb6forms\vb6forms_msxml.c'
$run = Read-Utf8 'tests\run_tests.ps1'
$docPath = @(Get-ChildItem -LiteralPath (Join-Path $root 'ai') -Filter '115-*.md' -File | Select-Object -First 1)
$doc = $null
if ($docPath.Count -gt 0) { $doc = [IO.File]::ReadAllText($docPath[0].FullName, [Text.Encoding]::UTF8) }
foreach ($p in @(@('vb6forms_msxml.c',$msxml),@('run_tests.ps1',$run),@('ai/115',$doc))) {
    if ($null -eq $p[1]) { $bad += ('missing ' + $p[0]) }
}
if ($bad.Count -gt 0) { $bad | ForEach-Object { Write-Host ('FAIL ' + $_) -ForegroundColor Red }; exit 1 }

# R1
foreach ($sym in @('MX_K_DSO','MxDso','kMxDsoNames','mxInvokeDso','mxNewDso')) {
    if ($msxml.IndexOf($sym) -lt 0) { $bad += ('R1 missing ' + $sym) }
}
if ($msxml.IndexOf('L"XMLDocument", 65537') -lt 0) { $bad += 'R1 DSO XMLDocument DID missing' }
if ($msxml.IndexOf('L"JavaDSOCompatible", 65538') -lt 0) { $bad += 'R1 DSO JavaDSOCompatible DID missing' }
if ($msxml.IndexOf('L"readyState", -525') -lt 0) { $bad += 'R1 DSO readyState DID missing' }
if ($msxml.IndexOf('wcscmp(c, L"dsocontrol") == 0') -lt 0) { $bad += 'R1 dsocontrol class mapping missing' }
foreach ($clsid in @('{F6D90F14-9C73-11D3-B32E-00C04F990BB4}','{F5078F1F-C551-11D3-89B9-0000F81FE221}','{F5078F39-C551-11D3-89B9-0000F81FE221}')) {
    if ($msxml.IndexOf($clsid) -lt 0) { $bad += ('R1 DSO CLSID missing ' + $clsid) }
}
if ($msxml.IndexOf('case 10: return (void*)mxNewDso();') -lt 0) { $bad += 'R1 createByKind case 10 missing' }
if ($msxml.IndexOf('case 10: return L"Msxml2.DSOControl";') -lt 0) { $bad += 'R1 canonical DSOControl ProgID missing' }
if ($msxml -notmatch 'case MX_K_DSO:\s+return mxInvokeDso') { $bad += 'R1 invoke dispatch for MX_K_DSO missing' }
if ($msxml -notmatch 'case MX_K_DSO: \{\s+MxDso\* ds') { $bad += 'R1 free case for MX_K_DSO missing' }

# R2
if ($msxml.IndexOf('mxResToPath') -lt 0) { $bad += 'R2 mxResToPath helper missing' }
if ($msxml.IndexOf('mxReadFileBytesAlloc') -lt 0) { $bad += 'R2 mxReadFileBytesAlloc helper missing' }
if ($msxml.IndexOf('_wcsnicmp(x->url, L"res://", 6) == 0') -lt 0) { $bad += 'R2 XHR res:// branch missing' }
if ($msxml.IndexOf('_wcsnicmp(s, L"res://", 6) == 0') -lt 0) { $bad += 'R2 DOMDocument.load res:// branch missing' }
if ($msxml.IndexOf('mxSetStr(&x->statusText, L"OK");') -lt 0) { $bad += 'R2 res:// statusText OK missing' }

# R3
if (-not (Test-Path -LiteralPath (Join-Path $root 'tests\b969_msxml_dso_res.bas'))) { $bad += 'R3 fixture file missing' }
if ($run.IndexOf('Test-MsxmlLocal "b969_msxml_dso_res_x64"') -lt 0 -or
    $run.IndexOf('Test-MsxmlLocal "b969_msxml_dso_res_x86" "x86"') -lt 0) { $bad += 'R3 b969 calls (x64+x86) missing' }
foreach ($needle in @('B969-RES-STATUS=200|OK','B969-RES-BODY=True|True','B969-RES3=200|True',
    'B969-DOM-LOAD=True|root|two','B969-DSO-TYPE=DSOControl','B969-DSO-DOC=True|root|4','B969-DONE')) {
    if ($run.IndexOf($needle) -lt 0) { $bad += ('R3 needle missing ' + $needle) }
}

# R4
if ($doc.IndexOf('b969') -lt 0) { $bad += 'R4 ai/115 does not mention b969' }
$lines = $doc -split "`r?`n"
function Find-Row([string]$member) {
    foreach ($ln in $lines) {
        if ($ln.StartsWith('| ' + $member + ' |')) { return $ln }
    }
    return ''
}
foreach ($m in @('XMLDocument','JavaDSOCompatible','readyState')) {
    $row = Find-Row $m
    if ($row.Length -eq 0) { $bad += ('R4 row missing in ai/115: ' + $m) }
    elseif ($row -notmatch '\| Y \|\s*$') { $bad += ('R4 row not marked Y: ' + $m) }
}
if ($doc -notmatch 'b969[^\r\n]*res://') { $bad += 'R4 ai/115 section 7.3 res:// note missing' }

# R5
if ($msxml -match 'LoadLibraryW\s*\(\s*L"msxml') { $bad += 'R5 native MSXML must not LoadLibrary msxml*.dll' }
if ($msxml -match 'CoCreateInstance\s*\(') { $bad += 'R5 native MSXML must not CoCreateInstance' }

if ($bad.Count -gt 0) {
    Write-Host ('FAIL msxml_dso_res_authority: ' + $bad.Count + ' violation(s)') -ForegroundColor Red
    $bad | ForEach-Object { Write-Host ('  - ' + $_) -ForegroundColor Red }
    exit 1
}
Write-Host 'PASS msxml_dso_res_authority (R1..R5)' -ForegroundColor Green
exit 0
