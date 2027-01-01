# check_vbrun_enums.ps1 - VBRUN type library coverage authority (账 #b986)
#
# Source of truth: the VBRUN type library embedded in msvbvm60.dll as PE resource
# TYPELIB / id 3 / lang 1033 (the library VB6's Object Browser shows as "VBRUN"):
# 62 enums, 593 members. It is mirrored into src/common/vbrun_enums.hpp (single
# authority), the missing bare constants are in builtin_consts_ext.inc, and the
# enum type symbols are registered in semantic_analyzer_builtin.cpp.
#
# Rules (each is a real regression guard, not decoration):
#   R1 table shape: 62 enum rows, 593 member rows in src/common/vbrun_enums.hpp.
#   R2 pinned typelib values (per-enum, including the members whose bare-name
#      values in the legacy table used to differ: DrawStyleConstants.vbDot=2,
#      DragConstants.vbCancel=0, FormBorderStyleConstants.vbFixedToolWindow=4 /
#      vbSizableToolWindow=5, ParentControlsType.vbNoExtender=0,
#      SystemColorConstants.vbWindowText=-2147483640, HitResultConstants.vbHitResultHit=3).
#   R3 every VBRUN member has a bare constant definition in builtin_consts{,_ext}.inc.
#   R9 (b987) every bare constant carries the VBRUN typelib value of its member. One
#      documented exception: bare vbCancel stays 2, because VB6 resolves the bare name
#      to VBA.VbMsgBoxResult.vbCancel=2 (the VBRUN DragConstants value 0 is reachable
#      only as DragConstants.vbCancel / VBRUN.DragConstants.vbCancel).
#   R4 semantic layer registers the EnumType symbols from the table and fills
#      enumMemberValues (so qualified Enum.Member is known and folds per enum).
#   R5 codegen has the VBRUN.<Enum>.<Member> fold calling vbrunEnumMemberValue, and
#      the two-segment Enum.Member EnumType path is still present.
#   R6 semantic util allows VBRUN in qualifier position only.
#   R7 AmbientProperties missing 9 members are in the host-pseudo table and RTL.
#   R8 the fixtures (enum + ambient) and their harness registrations exist.
#
# Usage: powershell -File scripts\check_vbrun_enums.ps1   (PASS = exit 0)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot

function Read-Text([string]$rel) {
    $p = Join-Path $root $rel
    if (-not (Test-Path -LiteralPath $p)) { Write-Host ("FAIL missing: " + $rel); exit 1 }
    return [System.IO.File]::ReadAllText($p)
}

$bad = @()
$hdr = Read-Text 'src\common\vbrun_enums.hpp'
$ext = Read-Text 'src\semantics\builtin\builtin_consts_ext.inc'
$base = Read-Text 'src\semantics\builtin\builtin_consts.inc'
$sem = Read-Text 'src\semantics\semantic_analyzer_builtin.cpp'
$semu = Read-Text 'src\semantics\semantic_analyzer_util.cpp'
$cm = Read-Text 'src\backend\expr\cgen_expr_member.cpp'
$m22 = Read-Text 'src\backend\detail\expr\cgen_expr_member_m22_module.inc'
$hp = Read-Text 'src\common\host_pseudo.hpp'
$uh = Read-Text 'src\rtl\core\vb6rtl\vb6rtl_userctl.h'
$uc = Read-Text 'src\rtl\core\vb6rtl\vb6rtl_com.c'
$rt = Read-Text 'tests\run_tests.ps1'

# ---- R1: table shape ----
$nEnum = @([regex]::Matches($hdr, '(?m)^\s*\{"[A-Za-z0-9]+",\s*kVbrunMembers_[A-Za-z0-9]+,\s*sizeof\(kVbrunMembers_')).Count
$nMem = @([regex]::Matches($hdr, '(?m)^\s*\{"vb[A-Za-z0-9]+",\s*-?\d+\},?\s*$')).Count
if ($nEnum -ne 62) { $bad += ("R1 enum rows = " + $nEnum + " (want 62)") }
if ($nMem -ne 593) { $bad += ("R1 member rows = " + $nMem + " (want 593)") }

function Enum-Block([string]$name) {
    $m = [regex]::Match($hdr, 'kVbrunMembers_' + $name + '\[\]\s*=\s*\{([\s\S]*?)\};')
    if (-not $m.Success) { return "" }
    return $m.Groups[1].Value
}
function Pin-Enum([string]$enumName, [string]$member, [int]$val) {
    $b = Enum-Block $enumName
    if ($b.Length -eq 0) { $script:bad += ("R2 missing enum block " + $enumName); return }
    $needle = '{"' + $member + '", ' + $val + '}'
    if (-not $b.Contains($needle)) {
        $script:bad += ("R2 " + $enumName + "." + $member + " != " + $val + " in vbrun_enums.hpp")
    }
}

# ---- R2: pinned values ----
Pin-Enum 'ColorConstants' 'vbRed' 255
Pin-Enum 'ColorConstants' 'vbBlue' 16711680
Pin-Enum 'DrawStyleConstants' 'vbDot' 2
Pin-Enum 'DragConstants' 'vbCancel' 0
Pin-Enum 'FormBorderStyleConstants' 'vbFixedToolWindow' 4
Pin-Enum 'FormBorderStyleConstants' 'vbSizableToolWindow' 5
Pin-Enum 'ParentControlsType' 'vbNoExtender' 0
Pin-Enum 'AsyncReadConstants' 'vbAsyncReadForceUpdate' 16
Pin-Enum 'RasterOpConstants' 'vbSrcCopy' 13369376
Pin-Enum 'KeyCodeConstants' 'vbKeyF1' 112
Pin-Enum 'SystemColorConstants' 'vbWindowText' -2147483640
Pin-Enum 'HitResultConstants' 'vbHitResultHit' 3

# ---- R3: every VBRUN member has a bare constant definition ----
$defs = @{}
foreach ($m in [regex]::Matches(($base + "`n" + $ext), 'add\w*Const\w*\(\s*"([^"]+)"')) {
    $defs[$m.Groups[1].Value.ToLower()] = 1
}
$names = @([regex]::Matches($hdr, '(?m)^\s*\{"(vb[A-Za-z0-9]+)",\s*-?\d+\},?\s*$') |
           ForEach-Object { $_.Groups[1].Value.ToLower() } | Sort-Object -Unique)
$miss = @($names | Where-Object { -not $defs.ContainsKey($_) })
if ($miss.Count -gt 0) {
    $bad += ("R3 bare constants missing for " + $miss.Count + " VBRUN member(s): " + (($miss | Select-Object -First 8) -join ', '))
}
if (-not $ext.Contains('VBRUN type library enum constants')) { $bad += "R3 builtin_consts_ext.inc lost the VBRUN block" }
foreach ($s in @('vbPaletteModeCustom', 'vbAsyncReadGetFromCacheIfNetFail', 'vbSrcCopy', 'vbMenuAccelCtrlA')) {
    if (-not [regex]::IsMatch(($base + "`n" + $ext), '(?i)add\w*Const\w*\(\s*"' + [regex]::Escape($s) + '"')) { $bad += ("R3 sample bare constant absent: " + $s) }
}

# ---- R9: bare constants carry the VBRUN typelib values ----
$bareVals = @{}
foreach ($m in [regex]::Matches(($base + "`n" + $ext), '(?i)add\w*Const\w*\(\s*"([^"]+)"\s*,\s*Vb6Type::\w+\s*,\s*([^)]+)\)')) {
    $k = $m.Groups[1].Value.ToLower()
    $raw = $m.Groups[2].Value.Trim()
    $raw = [regex]::Replace($raw, '(?i)\s*(LL|ull|UI)\s*$', '')
    $raw = $raw.Trim()
    $v = $null
    if ($raw -match '^-?0x[0-9A-Fa-f]+$') {
        $neg = $raw.StartsWith('-')
        $hex = $raw.TrimStart('-').Substring(2)
        $v = [Convert]::ToInt64($hex, 16)
        if ($neg) { $v = -$v }
    } elseif ($raw -match '^-?\d+$') {
        $v = [int64]$raw
    } else { continue }
    $bareVals[$k] = $v
}
$hdrVals = @{}
foreach ($m in [regex]::Matches($hdr, '\{"(vb[A-Za-z0-9]+)",\s*(-?\d+)\}')) {
    $k = $m.Groups[1].Value.ToLower()
    $v = [int64]$m.Groups[2].Value
    if ($hdrVals.ContainsKey($k) -and $hdrVals[$k] -ne $v) {
        $bad += ("R9 vbrun_enums.hpp has two values for " + $k)
    }
    $hdrVals[$k] = $v
}
foreach ($k in ($hdrVals.Keys | Sort-Object)) {
    if ($k -eq 'vbcancel') { continue }
    if (-not $bareVals.ContainsKey($k)) { $bad += ("R9 bare constant has no numeric value: " + $k); continue }
    if ($bareVals[$k] -ne $hdrVals[$k]) {
        $bad += ("R9 bare " + $k + " = " + $bareVals[$k] + " != VBRUN typelib " + $hdrVals[$k])
    }
}
if ((-not $bareVals.ContainsKey('vbcancel')) -or ($bareVals['vbcancel'] -ne 2)) {
    $bad += "R9 bare vbCancel must stay 2 (VBA.VbMsgBoxResult.vbCancel=2 in VB6; VBRUN.DragConstants.vbCancel=0 is qualified-only)"
}

# ---- R4: semantic registration from the table ----
if (-not $sem.Contains('#include "common/vbrun_enums.hpp"')) { $bad += "R4 semantic_analyzer_builtin.cpp does not include vbrun_enums.hpp" }
if (-not $sem.Contains('for (const VbrunEnumDef& ed : kVbrunEnums)')) { $bad += "R4 semantic registration no longer loops over kVbrunEnums" }
if (-not $sem.Contains('enumMemberValues[Symbol::toLower(ed.members[mi].name)] = ed.members[mi].value;')) {
    $bad += "R4 semantic registration no longer fills enumMemberValues from the table"
}
if (-not $sem.Contains('SymbolKind::EnumType')) { $bad += "R4 semantic registration does not create EnumType symbols" }

# ---- R5: codegen fold ----
if (-not $cm.Contains('#include "common/vbrun_enums.hpp"')) { $bad += "R5 cgen_expr_member.cpp does not include vbrun_enums.hpp" }
if (-not $cm.Contains('vbrunEnumMemberValue(midVb.memberName, node.memberName, enumValVb)')) {
    $bad += "R5 VBRUN.<Enum>.<Member> fold is gone"
}
if (-not $m22.Contains('objSym2->kind == SymbolKind::EnumType')) { $bad += "R5 two-segment EnumType codegen path is gone" }
if (-not $m22.Contains('enumMemberValues.find(memLower22)')) { $bad += "R5 EnumType per-member value lookup is gone" }

# ---- R6: VBRUN qualifier accepted in semantic layer ----
if (-not $semu.Contains('if (lk == "vbrun") return qualifierPos;')) {
    $bad += "R6 semantic_analyzer_util.cpp lost the VBRUN qualifier allowance"
}

# ---- R7: AmbientProperties remaining 9 members ----
$amb = @(
    @('localeid', 'LocaleID', 'Long', 'int32_t'),
    @('messagereflect', 'MessageReflect', 'Boolean', 'int16_t'),
    @('scaleunits', 'ScaleUnits', 'String', 'BSTR'),
    @('textalign', 'TextAlign', 'Integer', 'int16_t'),
    @('uidead', 'UIDead', 'Boolean', 'int16_t'),
    @('showgrabhandles', 'ShowGrabHandles', 'Boolean', 'int16_t'),
    @('showhatching', 'ShowHatching', 'Boolean', 'int16_t'),
    @('supportsmnemonics', 'SupportsMnemonics', 'Boolean', 'int16_t'),
    @('palette', 'Palette', 'Object', 'void*')
)
foreach ($a in $amb) {
    $rowRx = '\{"Ambient",\s*"' + $a[0] + '",\s*"' + $a[1] + '",\s*Vb6Type::' + $a[2] + ',\s*HPF_NONE\}'
    if (-not [regex]::IsMatch($hp, $rowRx)) { $bad += ("R7 HostPseudo row missing: Ambient." + $a[1]) }
    $sym = 'vb6_Ambient_' + $a[1]
    if (-not [regex]::IsMatch($uh, 'extern\s+' + [regex]::Escape($a[3]) + '\s+' + $sym + '\s*;')) { $bad += ("R7 RTL header declaration missing: " + $sym) }
    if (-not $uc.Contains($sym + ' =')) { $bad += ("R7 RTL definition missing: " + $sym) }
}

# ---- R8: fixtures + harness registrations ----
foreach ($f in @('tests\b986_vbrun_enum\VbrunEnum.bas',
                 'tests\b986_vbrun_ambient\b986.vbp',
                 'tests\b986_vbrun_ambient\Uc986.ctl',
                 'tests\b986_vbrun_ambient\Form986.frm',
                 'tests\b986_vbrun_ambient\Mod986.bas')) {
    if (-not (Test-Path -LiteralPath (Join-Path $root $f))) { $bad += ("R8 fixture missing: " + $f) }
}
if (-not $rt.Contains('b986_vbrun_enum\VbrunEnum.bas')) { $bad += "R8 enum fixture not registered in tests/run_tests.ps1" }
if (-not $rt.Contains('b986_vbrun_ambient\b986.vbp')) { $bad += "R8 ambient fixture not registered in tests/run_tests.ps1" }

if ($bad.Count -gt 0) {
    Write-Host "FAIL vbrun_enums"
    $bad | ForEach-Object { Write-Host ("  " + $_) }
    exit 1
}
Write-Host ("PASS vbrun_enums: 62 enums / 593 members / " + $defs.Count + " bare constants / 9 Ambient rows")
exit 0
