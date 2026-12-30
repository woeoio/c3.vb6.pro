# check_msxml_rest_authority.ps1 - b972 remaining MSXML surface: SAX callbacks, IXTLRuntime,
# IMXSchemaDeclHandler, IXMLError + ISAX* IDispatch accessors (coverage 100%).
# R1 SAX callbacks: lexical/decl/dtd/entityResolver/putDocumentLocator dispatch + DOCTYPE subset scanner
# R2 SAX vtable-style accessors (get*/put* reader methods, ISAXAttributes getLength/getName, ISAXLocator get*)
# R3 IXTLRuntime node methods (uniqueID/depth/childNumber/ancestorChildNumber/absoluteChildNumber/format*)
# R4 IMXSchemaDeclHandler (schemaDeclHandler + validate callback + driver projection of DID-bearing pure
#    vtable interfaces) and IXMLError GetErrorInfo on legacy XMLDocument
# R5 live fixture tests/b972_msxml_rest (B972.vbp + classes + modB972) registered x64 + x86
# R6 ai/115 marks every interface row Y and section 7 reports 1265/1265 = 100.0%
# R7 native MSXML still never LoadLibrary msxml*.dll / CoCreateInstance
# Usage: powershell -File scripts\check_msxml_rest_authority.ps1   (0 = green, 1 = red)
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$bad = @()
function Read-Utf8([string]$rel) {
    $p = Join-Path $root $rel
    if (-not (Test-Path -LiteralPath $p)) { return $null }
    return [IO.File]::ReadAllText($p, [Text.Encoding]::UTF8)
}
$msxml = Read-Utf8 'src\rtl\core\vb6forms\vb6forms_msxml.c'
$dcomp = Read-Utf8 'src\driver\driver_compile.cpp'
$run = Read-Utf8 'tests\run_tests.ps1'
$docPath = @(Get-ChildItem -LiteralPath (Join-Path $root 'ai') -Filter '115-*.md' -File | Select-Object -First 1)
$doc = $null
if ($docPath.Count -gt 0) { $doc = [IO.File]::ReadAllText($docPath[0].FullName, [Text.Encoding]::UTF8) }
foreach ($p in @(@('vb6forms_msxml.c',$msxml),@('driver_compile.cpp',$dcomp),@('run_tests.ps1',$run),@('ai/115',$doc))) {
    if ($null -eq $p[1]) { $bad += ('missing ' + $p[0]) }
}
if ($bad.Count -gt 0) { $bad | ForEach-Object { Write-Host ('FAIL ' + $_) -ForegroundColor Red }; exit 1 }

# R1
foreach ($s in @('mxSaxCbName','mxSaxInvokePut','mxSaxNotify','mxSaxDoctype','mxSaxReadQuoted',
    'mxSaxReadToken','mxSaxReadParen','mxSaxSkipWs','lexicalHandler','declHandler')) {
    if ($msxml.IndexOf($s) -lt 0) { $bad += ('R1 missing ' + $s) }
}
foreach ($n in @('L"resolveEntity"','L"putDocumentLocator"','L"documentLocator"','L"notationDecl"',
    'L"unparsedEntityDecl"','L"error"','L"fatalError"','L"ignorableWarning"','L"startDTD"','L"endDTD"',
    'L"startEntity"','L"endEntity"','L"startCDATA"','L"endCDATA"','L"comment"','L"elementDecl"',
    'L"attributeDecl"','L"internalEntityDecl"','L"externalEntityDecl"')) {
    if ($msxml.IndexOf($n) -lt 0) { $bad += ('R1 callback name missing ' + $n) }
}
if ($msxml.IndexOf('if (mxEnds(nm, L"lexical-handler")) mxSaxSetHandler(&r->lexicalHandler, mxArgObj(v));') -lt 0) {
    $bad += 'R1 lexical-handler putProperty hook missing'
}
if ($msxml.IndexOf('if (mxEnds(nm, L"declaration-handler")) mxSaxSetHandler(&r->declHandler, mxArgObj(v));') -lt 0) {
    $bad += 'R1 declaration-handler putProperty hook missing'
}
if ($msxml.IndexOf('mxSaxDoctype(r, k);') -lt 0) { $bad += 'R1 DOCTYPE walk hook missing' }

# R2
foreach ($n in @('L"getEntityResolver"','L"putEntityResolver"','L"getContentHandler"','L"putContentHandler"',
    'L"getDTDHandler"','L"putDTDHandler"','L"getErrorHandler"','L"putErrorHandler"','L"getBaseURL"',
    'L"putBaseURL"','L"getSecureBaseURL"','L"putSecureBaseURL"','L"getParent"','L"putParent"',
    'L"getLength"','L"getName"','L"getColumnNumber"','L"getLineNumber"','L"getPublicId"','L"getSystemId"')) {
    if ($msxml.IndexOf($n) -lt 0) { $bad += ('R2 accessor name missing ' + $n) }
}
if ($msxml.IndexOf('case 1502: case 1504: case 1506: case 1508:') -lt 0) { $bad += 'R2 reader put-method cases missing' }
if ($msxml.IndexOf('case 1356: { // getName(index)') -lt 0) { $bad += 'R2 attrs getName case missing' }

# R3
foreach ($s in @('mxNodePreorderIndex','mxNodeDepthOf','mxNodeChildNumberOf','mxNodeAbsChildNumber',
    'mxNodeAncestorChildNumber','mxFmtIntAlloc','mxFmtNumberAlloc','mxFmtDateVariantAlloc')) {
    if ($msxml.IndexOf($s) -lt 0) { $bad += ('R3 missing ' + $s) }
}
foreach ($n in @('L"uniqueID", 187','L"depth", 188','L"childNumber", 189','L"ancestorChildNumber", 190',
    'L"absoluteChildNumber", 191','L"formatIndex", 192','L"formatNumber", 193','L"formatDate", 194',
    'L"formatTime", 195')) {
    if ($msxml.IndexOf($n) -lt 0) { $bad += ('R3 node name entry missing ' + $n) }
}

# R4
if ($msxml.IndexOf('void* declHandler;') -lt 0) { $bad += 'R4 MxSchema declHandler field missing' }
if ($msxml.IndexOf('L"schemaDeclHandler", 1490') -lt 0) { $bad += 'R4 schemaDeclHandler name entry missing' }
if ($msxml.IndexOf('mxSaxInvoke(s->declHandler, 1403, L"schemaElementDecl", 1, &arg, NULL);') -lt 0) {
    $bad += 'R4 validate schemaElementDecl callback missing'
}
if ($msxml.IndexOf('L"GetErrorInfo", 65653') -lt 0) { $bad += 'R4 legacy GetErrorInfo name missing' }
if ($msxml.IndexOf('case 65653: { // GetErrorInfo') -lt 0) { $bad += 'R4 legacy GetErrorInfo case missing' }
if ($dcomp.IndexOf('bool vtblWithDid = false;') -lt 0) { $bad += 'R4 driver DID-bearing pure vtable projection missing' }
if ($dcomp.IndexOf('if (typelibSinks_.count(Symbol::toLower(isym->name))) continue;') -lt 0) { $bad += 'R4 driver typelibSinks precedence guard missing' }
if ($dcomp.IndexOf('if (!vtblWithDid) continue;') -lt 0) { $bad += 'R4 driver pure-vtable skip gate missing' }
if ($dcomp.IndexOf('if (!isym->comIsDual && isym->comVtblBase != 7 && sg.memid <= 0) continue;') -lt 0) {
    $bad += 'R4 driver memid filter missing'
}

# R5
foreach ($rel in @('tests\b972_msxml_rest\B972.vbp','tests\b972_msxml_rest\modB972.bas',
    'tests\b972_msxml_rest\cSax2.cls','tests\b972_msxml_rest\cLex.cls','tests\b972_msxml_rest\cDeclH.cls',
    'tests\b972_msxml_rest\cDtd.cls','tests\b972_msxml_rest\cRes.cls','tests\b972_msxml_rest\cErr2.cls',
    'tests\b972_msxml_rest\cSch.cls')) {
    if (-not (Test-Path -LiteralPath (Join-Path $root $rel))) { $bad += ('R5 missing ' + $rel) }
}
$vbp = Read-Utf8 'tests\b972_msxml_rest\B972.vbp'
if ($vbp -and $vbp.IndexOf('msxml3.dll') -lt 0) { $bad += 'R5 B972.vbp msxml3 typelib reference missing' }
if ($run.IndexOf("Test-Vbp 'b972_msxml_rest'") -lt 0 -or
    $run.IndexOf("Test-Vbp 'b972_msxml_rest_x86'") -lt 0) { $bad += 'R5 b972 calls (x64+x86) missing' }
foreach ($needle in @('B972-LEX=DTD(root||ext.dtd);ENDDTD;CMT(c);CDS;CDE;',
    'B972-DECL=EL(root|(item));AT(root|id|CDATA|#IMPLIED|);IE(ent|hello);EE(ext||x.bin);',
    'B972-DTD=UNP(ext||x.bin|note);NOT(note||note.bin);','B972-RES=RES(|ext.dtd);',
    'B972-ERR=FATAL(1|True);','B972-RDR=http://base/|https://sec/|True|True',
    'B972-ATTR=2|p:k|q','B972-RT-UID=id4','B972-RT-FMT=03|12|1,234.50|25%',
    'B972-RT-DT=2026-12-29|13:45:30','B972-SCH=root:16387;other:16387;','B972-ERRINFO=True|True','B972-DONE')) {
    if ($run.IndexOf($needle) -lt 0) { $bad += ('R5 needle missing ' + $needle) }
}

# R6
if ($doc.IndexOf('b972') -lt 0) { $bad += 'R6 ai/115 does not mention b972' }
if ($doc -notmatch '1265\uff0c\u547d\u4e2d 1265\uff0c\u8986\u76d6\u7387 \*\*100\.0%\*\*') { $bad += 'R6 ai/115 main coverage not 1265/1265=100.0%' }
if ($doc -notmatch '113 \u63a5\u53e3\u5408\u8ba1\uff1a\u6210\u5458 1265\uff0c\u540d\u5b57\u547d\u4e2d 1265\uff0c\u8986\u76d6\u7387 100\.0%') { $bad += 'R6 ai/115 total coverage not 100.0%' }
$lines = $doc -split "`r?`n"
$cur = ''
$kind = ''
$nonY = 0
foreach ($ln in $lines) {
    if ($ln -match '^#### \d+ (.+?)\s*$') { $cur = $Matches[1]; $kind = ''; continue }
    if ($ln.StartsWith('### ')) { $cur = ''; $kind = ''; continue }
    if ($ln -match '^\| \u5C5E\u6027 \|') { $kind = 'prop'; continue }
    if ($ln -match '^\| \u65B9\u6CD5 \|') { $kind = 'meth'; continue }
    if ($ln.StartsWith('|---')) { continue }
    if ($ln.StartsWith('|') -and $kind -ne '' -and $cur -ne '') {
        if ($ln -notmatch '\| Y \|\s*$') { $nonY++ }
    }
}
if ($nonY -ne 0) { $bad += ('R6 ai/115 still has ' + $nonY + ' non-Y interface member rows') }

# R7
if ($msxml -match 'LoadLibraryW\s*\(\s*L"msxml') { $bad += 'R7 native MSXML must not LoadLibrary msxml*.dll' }
if ($msxml -match 'CoCreateInstance\s*\(') { $bad += 'R7 native MSXML must not CoCreateInstance' }

if ($bad.Count -gt 0) {
    Write-Host ('FAIL msxml_rest_authority: ' + $bad.Count + ' violation(s)') -ForegroundColor Red
    $bad | ForEach-Object { Write-Host ('  - ' + $_) -ForegroundColor Red }
    exit 1
}
Write-Host 'PASS msxml_rest_authority (R1..R7)' -ForegroundColor Green
exit 0
