# check_b952_sstab_caption_width.ps1 — b952 SSTab 单行标签按标题自然宽哨兵
#
# 规则:
#   R1 单行 (visibleCount <= tabsPerRow) 走标题自然宽: TCM_SETPADDING(7,3) +
#      MinTabWidth(0), 并清掉 TCS_FIXEDWIDTH (防退回均分定宽把 4 字截断/2 字撑宽)。
#   R2 多行 (visibleCount > tabsPerRow) 仍用 TCS_FIXEDWIDTH 均分保每行 perRow 个。
#   R3 tests/b952_sstab_caption_width 夹具与 run_tests 登记在册。
#
# 用法: powershell -File scripts\check_b952_sstab_caption_width.ps1 [-Root <目录>]   (PASS = exit 0)

param([string]$Root = "")
$ErrorActionPreference = 'Stop'
if ($Root -eq "") { $Root = Split-Path -Parent $PSScriptRoot }
$fail = @()

function Read-Root([string]$rel) {
    $p = Join-Path $Root $rel
    if (-not (Test-Path -LiteralPath $p)) { $script:fail += ("missing " + $rel); return "" }
    return [System.IO.File]::ReadAllText($p)
}
function Need-AtLeast([string]$what, [string]$t, [string]$lit, [int]$n) {
    if ($t.Length -eq 0) { $script:fail += ("$what source empty"); return }
    $c = ([regex]::Matches($t, [regex]::Escape($lit))).Count
    if ($c -lt $n) { $script:fail += ("$what expected >=$n occurrences of [$lit], got $c") }
}

$sstab = Read-Root 'src\rtl\core\vb6forms\vb6forms_sstab.c'
$fixture = Read-Root 'tests\b952_sstab_caption_width\B952Form.frm'
$harness = Read-Root 'tests\run_tests.ps1'

# R1: 单行标题自然宽口径.
Need-AtLeast 'R1 visible count gate' $sstab 'int needMultiRow = (t->tabsPerRow > 0 && visibleCount > t->tabsPerRow);' 1
Need-AtLeast 'R1 caption padding' $sstab 'SendMessageW(t->hwnd, TCM_SETPADDING, 0, MAKELPARAM(7, 3));' 1
Need-AtLeast 'R1 min tab width zero' $sstab 'TabCtrl_SetMinTabWidth(t->hwnd, 0);' 1
$iCap = $sstab.IndexOf('if (!needMultiRow) {')
$iRet = if ($iCap -ge 0) { $sstab.IndexOf('return;', $iCap) } else { -1 }
if ($iCap -lt 0 -or $iRet -lt 0) {
    $script:fail += 'R1 caption branch not found'
} else {
    $capBody = $sstab.Substring($iCap, $iRet - $iCap)
    Need-AtLeast 'R1 caption clears fixedwidth' $capBody 'st & ~TCS_FIXEDWIDTH' 1
    if ($capBody.IndexOf('st | TCS_FIXEDWIDTH') -ge 0) {
        $script:fail += 'R1 caption branch must not set TCS_FIXEDWIDTH'
    }
}

# R2: 多行保底均分.
Need-AtLeast 'R2 multiline fixedwidth' $sstab 'st | TCS_FIXEDWIDTH' 1
Need-AtLeast 'R2 multiline item size' $sstab 'TabCtrl_SetItemSize(t->hwnd, (LPARAM)minW, (LPARAM)h);' 1

# R3: fixture + harness registration.
Need-AtLeast 'R3 fixture rect query' $fixture '&H130A' 1
Need-AtLeast 'R3 fixture row query' $fixture '&H132C' 1
Need-AtLeast 'R3 fixture expected needle' $fixture 'B952-SSTAB-CAPTION-WIDTH-OK=' 1
Need-AtLeast 'R3 fixture done needle' $fixture 'B952-DONE=1' 1
Need-AtLeast 'R3 harness fixture' $harness "'b952_sstab_caption_width'" 1
Need-AtLeast 'R3 harness needle' $harness "'B952-SSTAB-CAPTION-WIDTH-OK=1'" 1

if ($fail.Count -gt 0) {
    $fail | ForEach-Object { Write-Host ("FAIL: " + $_) }
    exit 1
}
Write-Host "PASS check_b952_sstab_caption_width"
exit 0