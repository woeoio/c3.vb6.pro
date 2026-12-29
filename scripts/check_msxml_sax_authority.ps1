# check_msxml_sax_authority.ps1 - b970 native SAX + Implements typelib-sink callback route.
# R1 native SAXXMLReader / SAXAttributes / IVBSAXLocator objects + class mapping
# R2 sink infrastructure: driver projects Implements typelib members, cgen emits wrapper adapters +
#    method rows, Implements procs are non-static so the adapter can call them
# R3 RTL wraps a project-class instance into an IDispatch wrapper on Set obj.Prop = clsInstance
# R4 live fixture tests/b970_msxml_sax (B970.vbp + cSax/cErr + modB970) registered x64 + x86
# R5 ai/115 marks the SAX rows Y and section 7/7.3 reflect b970
# R6 native MSXML still never LoadLibrary msxml*.dll / CoCreateInstance
# Usage: powershell -File scripts\check_msxml_sax_authority.ps1   (0 = green, 1 = red)
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$bad = @()
function Read-Utf8([string]$rel) {
    $p = Join-Path $root $rel
    if (-not (Test-Path -LiteralPath $p)) { return $null }
    return [IO.File]::ReadAllText($p, [Text.Encoding]::UTF8)
}
$msxml = Read-Utf8 'src\rtl\core\vb6forms\vb6forms_msxml.c'
$sym = Read-Utf8 'src\semantics\symbol_table.hpp'
$dcomp = Read-Utf8 'src\driver\driver_compile.cpp'
$col = Read-Utf8 'src\backend\detail\util\cgen_util_dllentry_collect.inc'
$tab = Read-Utf8 'src\backend\detail\util\cgen_util_dllentry_tables.inc'
$dproc = Read-Utf8 'src\backend\decl\cgen_decl_proc.cpp'
$dfunc = Read-Utf8 'src\backend\decl\cgen_decl_func.cpp'
$hpre = Read-Utf8 'src\backend\detail\util\cgen_helpers.inc'
$nam = Read-Utf8 'src\backend\cgen_base_naming.cpp'
$csrv = Read-Utf8 'src\rtl\core\vb6comserver\vb6comserver_obj.c'
$chdr = Read-Utf8 'src\rtl\core\vb6com\vb6com.h'
$cinv = Read-Utf8 'src\rtl\core\vb6com\vb6com_invoke.c'
$run = Read-Utf8 'tests\run_tests.ps1'
$docPath = @(Get-ChildItem -LiteralPath (Join-Path $root 'ai') -Filter '115-*.md' -File | Select-Object -First 1)
$doc = $null
if ($docPath.Count -gt 0) { $doc = [IO.File]::ReadAllText($docPath[0].FullName, [Text.Encoding]::UTF8) }
foreach ($p in @(@('vb6forms_msxml.c',$msxml),@('symbol_table.hpp',$sym),@('driver_compile.cpp',$dcomp),
    @('cgen_util_dllentry_collect.inc',$col),@('cgen_util_dllentry_tables.inc',$tab),
    @('cgen_decl_proc.cpp',$dproc),@('cgen_decl_func.cpp',$dfunc),@('cgen_helpers.inc',$hpre),
    @('cgen_base_naming.cpp',$nam),@('vb6comserver_obj.c',$csrv),@('vb6com.h',$chdr),
    @('vb6com_invoke.c',$cinv),@('run_tests.ps1',$run),@('ai/115',$doc))) {
    if ($null -eq $p[1]) { $bad += ('missing ' + $p[0]) }
}
if ($bad.Count -gt 0) { $bad | ForEach-Object { Write-Host ('FAIL ' + $_) -ForegroundColor Red }; exit 1 }

# R1
foreach ($s in @('MX_K_SAXREADER','MX_K_SAXATTRS','MX_K_SAXLOC','kMxSaxReaderNames','kMxSaxAttrsNames',
    'kMxSaxLocNames','mxInvokeSaxReader','mxInvokeSaxAttrs','mxInvokeSaxLoc','mxNewSaxReader','mxNewSaxAttrs',
    'mxNewSaxLoc','mxSaxParseText','mxSaxInvoke')) {
    if ($msxml.IndexOf($s) -lt 0) { $bad += ('R1 missing ' + $s) }
}
foreach ($n in @('L"startElement"','L"endElement"','L"characters"','L"startDocument"','L"endDocument"',
    'L"fatalError"','L"addAttribute"','L"getValue"','L"getIndexFromQName"','L"parseURL"')) {
    if ($msxml.IndexOf($n) -lt 0) { $bad += ('R1 member name missing ' + $n) }
}
if ($msxml.IndexOf('wcscmp(c, L"saxxmlreader") == 0) return 11') -lt 0) { $bad += 'R1 SAXXMLReader class mapping missing' }
if ($msxml.IndexOf('wcscmp(c, L"saxattributes") == 0) return 12') -lt 0) { $bad += 'R1 SAXAttributes class mapping missing' }
foreach ($clsid in @('{079AA557-4A18-424A-8EEE-E39F0A8D41B9}','{3124C396-FB13-4836-A6AD-1317F1713688}',
    '{4DD441AD-526D-4A77-9F1B-9841ED802FB0}','{3E784A01-F3AE-4DC0-9354-9526B9370EBA}')) {
    if ($msxml.IndexOf($clsid) -lt 0) { $bad += ('R1 SAX CLSID missing ' + $clsid) }
}
foreach ($c in @('L"Msxml2.SAXXMLReader"','L"Msxml2.SAXAttributes"')) {
    if ($msxml.IndexOf($c) -lt 0) { $bad += ('R1 canonical ProgID missing ' + $c) }
}
if ($msxml.IndexOf('case 11: return (void*)mxNewSaxReader();') -lt 0) { $bad += 'R1 createByKind case 11 missing' }
if ($msxml.IndexOf('case 12: return (void*)mxNewSaxAttrs();') -lt 0) { $bad += 'R1 createByKind case 12 missing' }

# R2
if ($sym.IndexOf('struct ImplIfaceMethod') -lt 0) { $bad += 'R2 ImplIfaceMethod struct missing' }
if ($sym.IndexOf('implIfaceMethods') -lt 0) { $bad += 'R2 SymbolPayload implIfaceMethods missing' }
if ($dcomp.IndexOf('implIfaceMethods.push_back') -lt 0) { $bad += 'R2 driver Implements projection missing' }
if ($dcomp.IndexOf('declNames') -lt 0) { $bad += 'R2 driver implemented-member filter missing' }
if ($col.IndexOf('_impl_') -lt 0) { $bad += 'R2 wrapper adapter name missing' }
if ($col.IndexOf('info.implMethods = authCls.P().implIfaceMethods') -lt 0) { $bad += 'R2 CoClassInfo implMethods copy missing' }
if ($col.IndexOf('typedef struct " + ifaceT') -lt 0) { $bad += 'R2 interface forward decl missing' }
if ($tab.IndexOf('cc.implMethods') -lt 0) { $bad += 'R2 method table implMethods rows missing' }
if ($dproc.IndexOf('isImplementsProcName(node.name)') -lt 0) { $bad += 'R2 Sub implements proc non-static missing' }
if ($dfunc.IndexOf('isImplementsProcName(node.name)') -lt 0) { $bad += 'R2 Function implements proc non-static missing' }
if ($hpre.IndexOf('bool isImplementsProcName') -lt 0) { $bad += 'R2 isImplementsProcName declaration missing' }
if ($nam.IndexOf('CCodeGen::isImplementsProcName') -lt 0) { $bad += 'R2 isImplementsProcName definition missing' }

# R3
if ($csrv.IndexOf('void* vb6_ComWrapProjectInstance(void* obj)') -lt 0) { $bad += 'R3 vb6_ComWrapProjectInstance missing' }
if ($chdr.IndexOf('vb6_ComWrapProjectInstance') -lt 0) { $bad += 'R3 vb6com.h declaration missing' }
if ($cinv.IndexOf('vb6_ComWrapProjectInstance(objRef)') -lt 0) { $bad += 'R3 SetRef wrapper call missing' }

# R4
foreach ($rel in @('tests\b970_msxml_sax\B970.vbp','tests\b970_msxml_sax\cSax.cls',
    'tests\b970_msxml_sax\cErr.cls','tests\b970_msxml_sax\modB970.bas')) {
    if (-not (Test-Path -LiteralPath (Join-Path $root $rel))) { $bad += ('R4 missing ' + $rel) }
}
$vbp = Read-Utf8 'tests\b970_msxml_sax\B970.vbp'
$saxcls = Read-Utf8 'tests\b970_msxml_sax\cSax.cls'
if ($vbp -and $vbp.IndexOf('msxml3.dll') -lt 0) { $bad += 'R4 B970.vbp msxml3 typelib reference missing' }
if ($saxcls -and $saxcls.IndexOf('Implements MSXML2.IVBSAXContentHandler') -lt 0) { $bad += 'R4 cSax Implements missing' }
if ($run.IndexOf("Test-Vbp 'b970_msxml_sax'") -lt 0 -or
    $run.IndexOf("Test-Vbp 'b970_msxml_sax_x86'") -lt 0) { $bad += 'R4 b970 calls (x64+x86) missing' }
foreach ($needle in @('B970-TYPE=SAXXMLReader','B970-EV1=S[r a=1 b=2][b]{hi}[/b][c]{yo}[/c][/r]E',
    'B970-ATTR=2|v1|q|0|v2','B970-ERR=True|True','B970-DONE')) {
    if ($run.IndexOf($needle) -lt 0) { $bad += ('R4 needle missing ' + $needle) }
}

# R5
if ($doc.IndexOf('b970') -lt 0) { $bad += 'R5 ai/115 does not mention b970' }
$lines = $doc -split "`r?`n"
function Find-Row([string]$member) {
    foreach ($ln in $lines) {
        if ($ln.StartsWith('| ' + $member + ' |')) { return $ln }
    }
    return ''
}
foreach ($m in @('parseURL','contentHandler','length','getIndexFromQName','lineNumber','addAttribute')) {
    $row = Find-Row $m
    if ($row.Length -eq 0) { $bad += ('R5 row missing in ai/115: ' + $m) }
    elseif ($row -notmatch '\| Y \|\s*$') { $bad += ('R5 row not marked Y: ' + $m) }
}

# R6
if ($msxml -match 'LoadLibraryW\s*\(\s*L"msxml') { $bad += 'R6 native MSXML must not LoadLibrary msxml*.dll' }
if ($msxml -match 'CoCreateInstance\s*\(') { $bad += 'R6 native MSXML must not CoCreateInstance' }

if ($bad.Count -gt 0) {
    Write-Host ('FAIL msxml_sax_authority: ' + $bad.Count + ' violation(s)') -ForegroundColor Red
    $bad | ForEach-Object { Write-Host ('  - ' + $_) -ForegroundColor Red }
    exit 1
}
Write-Host 'PASS msxml_sax_authority (R1..R6)' -ForegroundColor Green
exit 0
