# check_msxml_ns_som_authority.ps1 - b968 MXNamespaceManager + XMLParser + legacy MSXML 1.0 SOM.
# R1 native source has the 7 new object kinds + their constructors/invokers and still never loads msxml*.dll
# R2 version-agnostic ProgID/CLSID mapping covers Msxml / MXNamespaceManager{60} / XMLParser{30} (+ Microsoft.XMLParser)
# R3 mxLookupName + mx_Invoke dispatch + name tables carry the new members
# R4 free paths cover the new kinds (legacy doc extra fields, legacy elem, collections, ns mgr, prefixes, parser)
# R5 live fixture tests/b968_msxml_ns_parser_som.bas is registered in run_tests.ps1 (x64 + x86) with needles
# R6 ai/115 C3 column + section 7 reflect b968 (MXNamespaceManager / legacy SOM rows are Y)
# R7 mxFreeObj drops RTL dispid-cache entries (shared vtable + address reuse); no temp diag left; header decl present
# Usage: powershell -File scripts\check_msxml_ns_som_authority.ps1   (0 = green, 1 = red)
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$bad = @()
function Read-Utf8([string]$rel) {
    $p = Join-Path $root $rel
    if (-not (Test-Path -LiteralPath $p)) { return $null }
    return [IO.File]::ReadAllText($p, [Text.Encoding]::UTF8)
}
$msxml = Read-Utf8 'src\rtl\core\vb6forms\vb6forms_msxml.c'
$vbhdr = Read-Utf8 'src\rtl\core\vb6com\vb6com.h'
$run = Read-Utf8 'tests\run_tests.ps1'
$docPath = @(Get-ChildItem -LiteralPath (Join-Path $root 'ai') -Filter '115-*.md' -File | Select-Object -First 1)
$doc = $null
if ($docPath.Count -gt 0) { $doc = [IO.File]::ReadAllText($docPath[0].FullName, [Text.Encoding]::UTF8) }
foreach ($p in @(@('vb6forms_msxml.c',$msxml),@('vb6com.h',$vbhdr),@('run_tests.ps1',$run),@('ai/115',$doc))) {
    if ($null -eq $p[1]) { $bad += ('missing ' + $p[0]) }
}
# R7
if ($msxml.IndexOf('vb6_DispidCacheDropObject(o)') -lt 0) { $bad += 'R7 mxFreeObj must drop RTL dispid cache entries' }
if ($msxml.IndexOf('[b968dbg]') -ge 0) { $bad += 'R7 temporary b968 debug trace left in source' }
if ($null -ne $vbhdr -and $vbhdr.IndexOf('vb6_DispidCacheDropObject') -lt 0) { $bad += 'R7 vb6com.h declaration missing' }

if ($bad.Count -gt 0) { $bad | ForEach-Object { Write-Host ('FAIL ' + $_) -ForegroundColor Red }; exit 1 }

# R1
foreach ($sym in @('MX_K_LEGDOC','MX_K_LEGELEM','MX_K_LEGCOLL','MX_K_LEGATTR','MX_K_NSMGR','MX_K_NSPREFIX','MX_K_XMLPARSER',
    'mxNewLegDoc','mxNewNsMgr','mxNewXmlParser','mxInvokeLegDoc','mxInvokeLegElem','mxInvokeLegColl','mxInvokeLegAttr',
    'mxInvokeNsMgr','mxInvokeNsPrefix','mxInvokeXmlParser')) {
    if ($msxml.IndexOf($sym) -lt 0) { $bad += ('R1 missing ' + $sym) }
}
if ($msxml -match 'LoadLibraryW\s*\(\s*L"msxml') { $bad += 'R1 native MSXML must not LoadLibrary msxml*.dll' }
if ($msxml -match 'CoCreateInstance\s*\(') { $bad += 'R1 native MSXML must not CoCreateInstance' }

# R2
if ($msxml.IndexOf('_wcsicmp(raw, L"msxml") == 0) return 7') -lt 0) { $bad += 'R2 bare Msxml ProgID mapping missing' }
if ($msxml.IndexOf('wcscmp(c, L"xmldocument") == 0) return 7') -lt 0) { $bad += 'R2 XMLDocument class mapping missing' }
if ($msxml.IndexOf('wcscmp(c, L"mxnamespacemanager") == 0) return 8') -lt 0) { $bad += 'R2 MXNamespaceManager class mapping missing' }
if ($msxml.IndexOf('wcscmp(c, L"xmlparser") == 0) return 9') -lt 0) { $bad += 'R2 XMLParser class mapping missing' }
foreach ($clsid in @('{CFC399AF-D876-11D0-9C10-00C04FC99C8E}','{88D969D5-F192-11D4-A65F-0040963251E5}',
    '{88D96A11-F192-11D4-A65F-0040963251E5}','{F5078F19-C551-11D3-89B9-0000F81FE221}',
    '{F5078F31-C551-11D3-89B9-0000F81FE221}','{D2423620-51A0-11D2-9CAF-0060B0EC3D39}')) {
    if ($msxml.IndexOf($clsid) -lt 0) { $bad += ('R2 CLSID missing ' + $clsid) }
}
foreach ($canon in @('L"Msxml.XMLDocument"','L"Msxml2.MXNamespaceManager"','L"Msxml2.XMLParser"')) {
    if ($msxml.IndexOf($canon) -lt 0) { $bad += ('R2 canonical ProgID missing ' + $canon) }
}
foreach ($kindCase in @('case 7: return (void*)mxNewLegDoc();','case 8: return (void*)mxNewNsMgr();','case 9: return (void*)mxNewXmlParser();')) {
    if ($msxml.IndexOf($kindCase) -lt 0) { $bad += ('R2 createByKind missing ' + $kindCase) }
}

# R3
foreach ($disp in @('case MX_K_LEGDOC:','case MX_K_LEGELEM:','case MX_K_LEGCOLL:','case MX_K_LEGATTR:',
    'case MX_K_NSMGR:','case MX_K_NSPREFIX:','case MX_K_XMLPARSER:')) {
    if ($msxml.IndexOf($disp) -lt 0) { $bad += ('R3 invoke dispatch missing ' + $disp) }
}
foreach ($name in @('L"getURIFromNode"','L"getDeclaredPrefixes"','L"getPrefixes"','L"putAllowOverride"','L"getAllowOverride"',
    'L"getDeclaredPrefix"','L"getPrefix"','L"createElement"','L"addChild"','L"removeChild"','L"attributes"',
    'L"children"','L"documentElement"','L"parseError"','L"errorCode"','L"linepos"','L"filepos"','L"allowOverride"',
    'L"pushNodeContext"','L"tagName"','L"text"','L"getAttribute"','L"setAttribute"','L"parent"','L"children"')) {
    if ($msxml.IndexOf($name) -lt 0) { $bad += ('R3 member name missing ' + $name) }
}
if ($msxml -notmatch 'static const MxNameDid kMxNsMgrNames\[\]') { $bad += 'R3 kMxNsMgrNames table missing' }
if ($msxml -notmatch 'static const MxNameDid kMxLegDocNames\[\]') { $bad += 'R3 kMxLegDocNames table missing' }
if ($msxml -notmatch 'static const MxNameDid kMxLegElemNames\[\]') { $bad += 'R3 kMxLegElemNames table missing' }
if ($msxml -notmatch 'static const MxNameDid kMxXmlParserNames\[\]') { $bad += 'R3 kMxXmlParserNames table missing' }

# R4
if ($msxml -notmatch 'o->kind == MX_K_DOC \|\| o->kind == MX_K_LEGDOC') { $bad += 'R4 mxFreeObj legacy doc branch missing' }
if ($msxml -notmatch 'o->kind == MX_K_NODE \|\| o->kind == MX_K_LEGELEM') { $bad += 'R4 mxFreeObj legacy elem branch missing' }
if ($msxml.IndexOf('mxLegDocFreeExtra((MxLegDoc*)o)') -lt 0) { $bad += 'R4 mxLegDocFreeExtra call missing' }
foreach ($k in @('case MX_K_LEGCOLL:','case MX_K_LEGATTR:','case MX_K_NSMGR:','case MX_K_NSPREFIX:','case MX_K_XMLPARSER:')) {
    if ($msxml.IndexOf($k) -lt 0) { $bad += ('R4 free case missing ' + $k) }
}

# R5
if (-not (Test-Path -LiteralPath (Join-Path $root 'tests\b968_msxml_ns_parser_som.bas'))) { $bad += 'R5 fixture file missing' }
if ($run.IndexOf('function Test-MsxmlLocal') -lt 0) { $bad += 'R5 Test-MsxmlLocal helper missing' }
if ($run.IndexOf('Test-MsxmlLocal "b968_msxml_ns_parser_som_x64"') -lt 0 -or
    $run.IndexOf('Test-MsxmlLocal "b968_msxml_ns_parser_som_x86" "x86"') -lt 0) { $bad += 'R5 b968 calls (x64+x86) missing' }
foreach ($needle in @('B968-NS-DECL=3|p|q|xml','B968-NS-FROM=urn:one|1|urn:two','B968-SOM-TAG=ROOT|0|True',
    'B968-SOM-LX=True|A|2|t','B968-SOM-TXT=1|zz','B968-XP-ERR=False|True|4|True','B968-DONE')) {
    if ($run.IndexOf($needle) -lt 0) { $bad += ('R5 needle missing ' + $needle) }
}

# R6
if ($doc.IndexOf('b968') -lt 0) { $bad += 'R6 ai/115 does not mention b968' }
$lines = $doc -split "`r?`n"
function Find-Row([string]$member) {
    foreach ($ln in $lines) {
        if ($ln.StartsWith('| ' + $member + ' |')) { return $ln }
    }
    return ''
}
foreach ($m in @('getURIFromNode','getDeclaredPrefixes','getPrefixes','allowOverride','pushNodeContext','createElement',
    'addChild','removeChild','getAttribute','setAttribute','children','attributes','tagName','root','fileSize','dtdURL')) {
    $row = Find-Row $m
    if ($row.Length -eq 0) { $bad += ('R6 row missing in ai/115: ' + $m) }
    elseif ($row -notmatch '\| Y \|\s*$') { $bad += ('R6 row not marked Y: ' + $m) }
}

if ($bad.Count -gt 0) {
    Write-Host ('FAIL msxml_ns_som_authority: ' + $bad.Count + ' violation(s)') -ForegroundColor Red
    $bad | ForEach-Object { Write-Host ('  - ' + $_) -ForegroundColor Red }
    exit 1
}
Write-Host 'PASS msxml_ns_som_authority (R1..R7)' -ForegroundColor Green
exit 0
