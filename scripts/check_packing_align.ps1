# Static check: PackingAlignment plumbing (blade 369)
# Locks: parser_module has visibility+Type branch using peek2, and caller
#  in parser_decl does NOT overwrite d->packingAlignment after parseTypeDecl/parseEnumDecl.

$ErrorActionPreference = "Stop"
$root = Join-Path $PSScriptRoot ".."
$pm = Join-Path $root "src\parser\parser_module.cpp"
$pd = Join-Path $root "src\parser\parser_decl.cpp"
$fails = @()
if (-not (Test-Path $pm)) { $fails += "F0: parser_module.cpp not found" }
if (-not (Test-Path $pd)) { $fails += "F0: parser_decl.cpp not found" }
if ($fails.Count -gt 0) { $fails | ForEach-Object { Write-Host "FAIL $_" }; exit 1 }

$pmText = [IO.File]::ReadAllText($pm)
$pdText = [IO.File]::ReadAllText($pd)

if ($pmText -notmatch 'peek2\(\)\.kind\s*==\s*TokenKind::Type') {
    $fails += "F1: parser_module.cpp missing peek2().kind == TokenKind::Type (visibility+Type packing branch)"
}

if ($pmText -notmatch 'pendingPackingAlign_\s*=\s*pendingAlign') {
    $fails += "F2: parser_module.cpp not assigning pendingPackingAlign_ = pendingAlign (packing alignment plumbing dead)"
}

# In parser_decl, we should NOT have a caller that reads pendingPackingAlign_ and writes
# d->packingAlignment AFTER calling parseTypeDecl/parseEnumDecl (that reads a just-cleared 0).
# The correct pattern is: parseTypeDecl sets it inside, caller does not touch it.
$callerResets = ([regex]::Matches($pdText, '(?m)^\s*d->packingAlignment\s*=\s*pendingPackingAlign_\s*;$'))
$applySites = ([regex]::Matches($pdText, 'parseTypeDecl|parseEnumDecl'))
# Count 'apply sites' inside parseTypeDecl/parseEnumDecl body vs caller sites.
# Since parseTypeDecl/parseEnumDecl themselves use the same assignment, we tolerate exactly
# the count of function definitions minus the count of callers. Simpler invariant: after
# each parseTypeDecl/parseEnumDecl CALL, the caller block must NOT have `d->packingAlignment`
# assignment before return.
$callerResetPat = [regex]'parse(Type|Enum)Decl\s*\([^)]+\)\s*;[\s\S]{0,80}?d->packingAlignment\s*='
$callerResets2 = $callerResetPat.Matches($pdText)
# The 4 pre-fix caller sites should be gone.
if ($callerResets2.Count -gt 0) {
    $fails += "F3: parser_decl has $($callerResets2.Count) case(s) that overwrite d->packingAlignment right after parse(Type|Enum)Decl (would reset to 0 since callee already cleared it)"
}

if ($fails.Count -eq 0) {
    Write-Host "PASS: PackingAlignment plumbing (F1..F3)"
    exit 0
}
Write-Host "FAIL: PackingAlignment plumbing"
$fails | ForEach-Object { Write-Host "  $_" }
exit 1
