# check_nextgroupid_zero_based.ps1
# Static lock: NextGroupID in ListView.ctl must return ID BEFORE incrementing.
# VB6 native ListView assigns 0-based group IDs; comctl32 LVM_INSERTGROUP
# returns 0-based indices. If NextGroupID increments first, items reference
# IDs 1..N while comctl registers 0..N-1 -> GroupView hides all items.

$ErrorActionPreference = "Stop"
$f = Join-Path $PSScriptRoot "..\tests\ComCtlsDemo\Builds\ListView\ListView.ctl"
if (-not (Test-Path $f)) { Write-Error "File not found: $f"; exit 1 }

$lines = Get-Content $f
$found = $false
$body = @()
for ($i = 0; $i -lt $lines.Count; $i++) {
    if ($lines[$i] -match '^\s*(Private|Friend|Public)\s+Function\s+NextGroupID') {
        $found = $true
        for ($j = $i + 1; $j -lt $lines.Count; $j++) {
            if ($lines[$j] -match '^\s*End\s+Function') { break }
            $body += $lines[$j]
        }
        break
    }
}

if (-not $found) { Write-Host "FAIL G1: NextGroupID function not found"; exit 1 }

# Find the two key lines: "NextGroupID = ID" and "ID = ID + 1"
$assignIdx = -1
$incrIdx = -1
for ($k = 0; $k -lt $body.Count; $k++) {
    if ($body[$k] -match '^\s*NextGroupID\s*=\s*ID\s*$') { $assignIdx = $k }
    if ($body[$k] -match '^\s*ID\s*=\s*ID\s*\+\s*1\s*$') { $incrIdx = $k }
}

if ($assignIdx -lt 0) { Write-Host "FAIL G2: 'NextGroupID = ID' not found in body"; exit 1 }
if ($incrIdx -lt 0) { Write-Host "FAIL G3: 'ID = ID + 1' not found in body"; exit 1 }

if ($incrIdx -lt $assignIdx) {
    Write-Host "FAIL G4: ID incremented BEFORE NextGroupID=ID (1-based -> GroupView broken)"
    exit 1
}

# G5: LVGF_GROUPID still in mask (needed for INSERTGROUPSORTED)
$maskLine = $body | Select-String "LVGF_HEADER" | Select-String "LVGF_GROUPID" | Select-Object -First 1
if (-not $maskLine) {
    # Search broader in the FGroupsAdd area
    $found2 = Select-String -Path $f -Pattern "LVGF_HEADER.*LVGF_GROUPID|LVGF_GROUPID.*LVGF_HEADER" | Select-Object -First 1
    if (-not $found2) { Write-Host "WARN G5: LVGF_GROUPID not found near LVGF_HEADER"; exit 1 }
}

Write-Host "PASS: NextGroupID is 0-based (returns before increment)"
exit 0
