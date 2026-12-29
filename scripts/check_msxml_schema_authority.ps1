# check_msxml_schema_authority.ps1 - b971 ISchema* object model + minimal XSD validation.
# R1 native ISchema* objects (ISchema/ISchemaItem + derived, ISchemaItemCollection, ISchemaStringCollection)
# R2 minimal XSD validation engine (schema doc check, element/content-model/simple value check, facets)
# R3 doc/schema cache hooks: validateOnParse in parse, doc.validate / validateNode, cache.validate raise,
#    getSchema / getDeclaration
# R4 live fixture tests/b971_msxml_schema (B971.vbp + modB971.bas) registered x64 + x86
# R5 ai/115 marks ISchema* rows Y and section 7 reflects b971 (Schema family in main coverage)
# R6 native MSXML still never LoadLibrary msxml*.dll / CoCreateInstance
# Usage: powershell -File scripts\check_msxml_schema_authority.ps1   (0 = green, 1 = red)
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
foreach ($s in @('MX_K_SCHEMAOBJ','MX_K_SCHEMAICOLL','MX_K_SCHEMASTRCOLL','kMxSchemaObjNames',
    'kMxSchemaICollNames','kMxSchemaStrCollNames','mxInvokeSchemaObj','mxInvokeSchemaColl',
    'mxSxObjNew','mxSxCollNew','mxSxTypeObj','mxSxOwnerSchemaObj','kMxBuiltins','mxSxBuiltin')) {
    if ($msxml.IndexOf($s) -lt 0) { $bad += ('R1 missing ' + $s) }
}
foreach ($n in @('L"targetNamespace"','L"version"','L"types"','L"elements"','L"attributes"',
    'L"attributeGroups"','L"modelGroups"','L"notations"','L"schemaLocations"','L"minOccurs"',
    'L"maxOccurs"','L"contentModel"','L"contentType"','L"particles"','L"baseTypes"','L"variety"',
    'L"derivedBy"','L"enumeration"','L"patterns"','L"itemByName"','L"itemByQName"','L"isValid"',
    'L"writeAnnotation"','L"systemIdentifier"','L"publicIdentifier"','L"referencedKey"')) {
    if ($msxml.IndexOf($n) -lt 0) { $bad += ('R1 member name missing ' + $n) }
}

# R2
foreach ($s in @('mxSxCheckSchemaDoc','mxSxValidateSimple','mxSxValidateContentModel',
    'mxSxValidateElement','mxDocValidateSchema','mxDocValidateNode','mxSxIsIntText',
    'mxSxIsDecText','mxSxIsDateText','0xC00CE508','mxSxFail')) {
    if ($msxml.IndexOf($s) -lt 0) { $bad += ('R2 missing ' + $s) }
}
foreach ($s in @('minLength','maxLength','minInclusive','maxInclusive','minExclusive','maxExclusive')) {
    if ($msxml.IndexOf('L"' + $s + '"') -lt 0) { $bad += ('R2 facet missing ' + $s) }
}
if ($msxml.IndexOf('if (d->validateOnParse && d->schemas && ((MxObj*)d->schemas)->kind == MX_K_SCHEMA)') -lt 0) {
    $bad += 'R2 validateOnParse parse hook missing'
}

# R3
if ($msxml.IndexOf('case 203: { // validate (against attached schema cache)') -lt 0) { $bad += 'R3 doc.validate case 203 missing' }
if ($msxml.IndexOf('case 208: { // validateNode(node)') -lt 0) { $bad += 'R3 doc.validateNode case 208 missing' }
if ($msxml.IndexOf('case 1419: { // validate: minimal XSD structural check') -lt 0) { $bad += 'R3 cache.validate case 1419 missing' }
if ($msxml.IndexOf('vb6_RaiseError((int32_t)0xC00CE508, SysAllocString(reason));') -lt 0) { $bad += 'R3 cache.validate RaiseError missing' }
if ($msxml.IndexOf('case 1421: { // getSchema(namespaceURI)') -lt 0) { $bad += 'R3 getSchema case 1421 missing' }
if ($msxml.IndexOf('case 1422: { // getDeclaration(node)') -lt 0) { $bad += 'R3 getDeclaration case 1422 missing' }
if ($msxml.IndexOf('MX_SOM_SCHEMA, NULL') -lt 0) { $bad += 'R3 getSchema ISchema object missing' }

# R4
foreach ($rel in @('tests\b971_msxml_schema\B971.vbp','tests\b971_msxml_schema\modB971.bas')) {
    if (-not (Test-Path -LiteralPath (Join-Path $root $rel))) { $bad += ('R4 missing ' + $rel) }
}
$vbp = Read-Utf8 'tests\b971_msxml_schema\B971.vbp'
$bas = Read-Utf8 'tests\b971_msxml_schema\modB971.bas'
if ($vbp -and $vbp.IndexOf('msxml3.dll') -lt 0) { $bad += 'R4 B971.vbp msxml3 typelib reference missing' }
if ($bas -and $bas.IndexOf('XMLSchemaCache.6.0') -lt 0) { $bad += 'R4 fixture XMLSchemaCache.6.0 missing' }
if ($bas -and $bas.IndexOf('getDeclaration') -lt 0) { $bad += 'R4 fixture getDeclaration missing' }
if ($bas -and $bas.IndexOf('validateNode') -lt 0) { $bad += 'R4 fixture validateNode missing' }
if ($run.IndexOf("Test-Vbp 'b971_msxml_schema'") -lt 0 -or
    $run.IndexOf("Test-Vbp 'b971_msxml_schema_x86'") -lt 0) { $bad += 'R4 b971 calls (x64+x86) missing' }
foreach ($needle in @('B971-GETS=True|4096|urn:t|urn:t|1.0|0','B971-P0=item|1|unbounded|8468|integer|True|False',
    'B971-VOP-OK=True|0',"B971-VOP-INT=False|value 'x' is not valid for type 'integer'",
    'B971-SCV-BAD=True','B971-DONE')) {
    if ($run.IndexOf($needle) -lt 0) { $bad += ('R4 needle missing ' + $needle) }
}

# R5
if ($doc.IndexOf('b971') -lt 0) { $bad += 'R5 ai/115 does not mention b971' }
if ($doc -notmatch 'Schema \u65CF 14') { $bad += 'R5 ai/115 main coverage does not list Schema family' }
if ($doc -match 'ISchema\* \u5BF9\u8C61\u6A21\u578B\u884C\u6309\u672A\u63A5\u8BA1') {
    $bad += 'R5 ai/115 still says ISchema* counted as not connected'
}
$lines = $doc -split "`r?`n"
function Find-Row([string]$member) {
    foreach ($ln in $lines) {
        if ($ln.StartsWith('| ' + $member + ' |')) { return $ln }
    }
    return ''
}
foreach ($m in @('targetNamespace','schemaLocations','contentType','contentModel','particles',
    'baseTypes','itemByName','itemByQName','writeAnnotation','variety','derivedBy','isNillable',
    'identityConstraints','referencedKey','publicIdentifier','minOccurs','maxOccurs','enumeration',
    'patterns','selector','fields','isValid','processContents','namespaces')) {
    $row = Find-Row $m
    if ($row.Length -eq 0) { $bad += ('R5 row missing in ai/115: ' + $m) }
    elseif ($row -notmatch '\| Y \|\s*$') { $bad += ('R5 row not marked Y: ' + $m) }
}

# R6
if ($msxml -match 'LoadLibraryW\s*\(\s*L"msxml') { $bad += 'R6 native MSXML must not LoadLibrary msxml*.dll' }
if ($msxml -match 'CoCreateInstance\s*\(') { $bad += 'R6 native MSXML must not CoCreateInstance' }

if ($bad.Count -gt 0) {
    Write-Host ('FAIL msxml_schema_authority: ' + $bad.Count + ' violation(s)') -ForegroundColor Red
    $bad | ForEach-Object { Write-Host ('  - ' + $_) -ForegroundColor Red }
    exit 1
}
Write-Host 'PASS msxml_schema_authority (R1..R6)' -ForegroundColor Green
exit 0
