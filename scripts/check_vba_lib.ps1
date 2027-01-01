# check_vba_lib.ps1 - VBA type library coverage authority (account #b988)
#
# Source of truth: the VBA type library embedded in msvbvm60.dll as PE resource
# TYPELIB / id 1 / lang 1033 (the library VB6 Object Browser shows as "VBA"):
# 14 enums, 117 members, plus the Constants module and the public functions.
# Mirrored into src/common/vba_enums.hpp (single authority); enum type symbols are
# registered in semantic_analyzer_builtin.cpp; VBA.<Enum>.<Member> folds in
# cgen_expr_member.cpp. The VBA functions added in b988 (CVDate / IMEStatus /
# MacID / MacScript / byte-string forms / file Call forms / Calendar) are wired
# through semantic builtins + backend table + RTL.
#
# Rules:
#   R1 table shape: 14 enum rows, 117 member rows in src/common/vba_enums.hpp.
#   R2 pinned typelib values (VbVarType/VbStrConv/VbCallType/VbIMEStatus/...).
#   R3 every VBA enum member has a bare constant definition; the 11 Constants module
#      string/number constants exist too.
#   R4 every bare constant carries the VBA typelib value of its member.
#   R5 semantic layer registers the Vba EnumType symbols from kVbaEnums and the old
#      hand-written VbMsgBoxStyle block is gone.
#   R6 codegen has the VBA.<Enum>.<Member> fold calling vbaEnumMemberValue.
#   R7 VBA.FileSystem is accepted as a VBA submodule / standard module name.
#   R8 function wiring: semantic builtins, backend ident table, RTL declarations and
#      definitions, VBA.Calendar global, CallByName uses COM DISPATCH flags.
#   R9 fixture + harness registration.
#   R10 b989 Call Width(1, 80) wiring (backend ident table, shadow guard, formal
#      kinds table, RTL declaration/definition, fixture; Width stays out of the
#      global semantic builtin table on purpose).
#   R11 b991 callee-only gate for the width builtin (UserControl/Form bare Width/Height
#      stay host size properties; APIBible MySysTray regression).
#
# Usage: powershell -File scripts\check_vba_lib.ps1   (PASS = exit 0)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot

function Read-Text([string]$rel) {
    $p = Join-Path $root $rel
    if (-not (Test-Path -LiteralPath $p)) { Write-Host ("FAIL missing: " + $rel); exit 1 }
    return [System.IO.File]::ReadAllText($p)
}

$bad = @()
$hdr = Read-Text 'src\common\vba_enums.hpp'
$base = Read-Text 'src\semantics\builtin\builtin_consts.inc'
$ext = Read-Text 'src\semantics\builtin\builtin_consts_ext.inc'
$sem = Read-Text 'src\semantics\semantic_analyzer_builtin.cpp'
$cm = Read-Text 'src\backend\expr\cgen_expr_member.cpp'
$m22 = Read-Text 'src\backend\detail\expr\cgen_expr_member_m22_module.inc'
$pre = Read-Text 'src\backend\detail\expr\cgen_expr_member_precheck.inc'
$vmath = Read-Text 'src\common\vba_math.hpp'
$fnInc = Read-Text 'src\semantics\builtin\builtin_funcs.inc'
$tbl = Read-Text 'src\backend\detail\expr\cgen_expr_ident_builtin_table.inc'
$rtlH = Read-Text 'src\rtl\core\vb6rtl\vb6rtl_builtin.h'
$rtlConv = Read-Text 'src\rtl\core\vb6rtl\vb6rtl_conv.c'
$rtlMisc = Read-Text 'src\rtl\core\vb6rtl\vb6rtl_misc.c'
$rtlC = Read-Text 'src\rtl\core\vb6rtl\vb6rtl.c'
$param = Read-Text 'src\rtl\core\vb6rtl\vb6rtl_paramarray.c'
$assignSp = Read-Text 'src\backend\detail\stmt\cgen_assign_stmt_special.inc'
$identSym = Read-Text 'src\backend\detail\expr\cgen_expr_ident_symbol.inc'
$guardInc = Read-Text 'src\backend\detail\expr\cgen_expr_ident_builtin.inc'
$rtlArrH = Read-Text 'src\rtl\core\vb6rtl\vb6rtl_array.h'
$rtlFile = Read-Text 'src\rtl\core\vb6rtl\vb6rtl_file.c'
$cgenType = Read-Text 'src\backend\cgen_util_type.cpp'
$rt = Read-Text 'tests\run_tests.ps1'

# ---- R1: table shape ----
$nEnum = @([regex]::Matches($hdr, '(?m)^\s*\{"Vb[A-Za-z0-9]+",\s*kVbaMembers_[A-Za-z0-9]+,\s*sizeof\(kVbaMembers_')).Count
$nMem = @([regex]::Matches($hdr, '(?m)^\s*\{"(?:vb|Vb)[A-Za-z0-9]+",\s*-?\d+\},?\s*$')).Count
if ($nEnum -ne 14) { $bad += ("R1 enum rows = " + $nEnum + " (want 14)") }
if ($nMem -ne 117) { $bad += ("R1 member rows = " + $nMem + " (want 117)") }

function Enum-Block([string]$name) {
    $m = [regex]::Match($hdr, 'kVbaMembers_' + $name + '\[\]\s*=\s*\{([\s\S]*?)\};')
    if (-not $m.Success) { return '' }
    return $m.Groups[1].Value
}
function Pin-Enum([string]$enumName, [string]$member, [int]$val) {
    $b = Enum-Block $enumName
    if ($b.Length -eq 0) { $script:bad += ("R2 missing enum block " + $enumName); return }
    $needle = '{"' + $member + '", ' + $val + '}'
    if (-not $b.Contains($needle)) {
        $script:bad += ("R2 " + $enumName + "." + $member + " != " + $val)
    }
}

# ---- R2: pinned values ----
Pin-Enum 'VbVarType' 'vbLong' 3
Pin-Enum 'VbVarType' 'vbArray' 8192
Pin-Enum 'VbMsgBoxStyle' 'vbCritical' 16
Pin-Enum 'VbMsgBoxStyle' 'vbMsgBoxRtlReading' 1048576
Pin-Enum 'VbMsgBoxResult' 'vbCancel' 2
Pin-Enum 'VbFileAttribute' 'vbHidden' 2
Pin-Enum 'VbStrConv' 'vbUpperCase' 1
Pin-Enum 'VbStrConv' 'vbFromUnicode' 128
Pin-Enum 'VbDayOfWeek' 'vbSunday' 1
Pin-Enum 'VbFirstWeekOfYear' 'vbFirstFullWeek' 3
Pin-Enum 'VbIMEStatus' 'vbIMENoOp' 0
Pin-Enum 'VbIMEStatus' 'vbIMEOff' 2
Pin-Enum 'VbIMEStatus' 'vbIMEDisable' 3
Pin-Enum 'VbIMEStatus' 'vbIMEAlphaSng' 8
Pin-Enum 'VbAppWinStyle' 'vbMaximizedFocus' 3
Pin-Enum 'VbCompareMethod' 'vbTextCompare' 1
Pin-Enum 'VbCalendar' 'vbCalHijri' 1
Pin-Enum 'VbDateTimeFormat' 'vbShortDate' 2
Pin-Enum 'VbTriState' 'vbUseDefault' -2
Pin-Enum 'VbCallType' 'VbMethod' 1
Pin-Enum 'VbCallType' 'VbGet' 2
Pin-Enum 'VbCallType' 'VbLet' 4
Pin-Enum 'VbCallType' 'VbSet' 8

# ---- R3: every member has a bare constant; Constants module present ----
$defs = @{}
foreach ($m in [regex]::Matches(($base + "`n" + $ext), 'add\w*Const\w*\(\s*"([^"]+)"')) {
    $defs[$m.Groups[1].Value.ToLower()] = 1
}
$names = @([regex]::Matches($hdr, '(?m)^\s*\{"((?:vb|Vb)[A-Za-z0-9]+)",\s*-?\d+\},?\s*$') |
           ForEach-Object { $_.Groups[1].Value.ToLower() } | Sort-Object -Unique)
$miss = @($names | Where-Object { -not $defs.ContainsKey($_) })
if ($miss.Count -gt 0) {
    $bad += ("R3 bare constants missing for " + $miss.Count + " VBA member(s): " + (($miss | Select-Object -First 8) -join ', '))
}
foreach ($c in @('vbobjecterror','vbnullstring','vbnullchar','vbcrlf','vbnewline','vbcr','vblf','vbback','vbformfeed','vbtab','vbverticaltab')) {
    if (-not $defs.ContainsKey($c)) { $bad += ("R3 VBA.Constants entry missing: " + $c) }
}

# ---- R4: bare constants carry the VBA typelib values ----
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
foreach ($m in [regex]::Matches($hdr, '\{"((?:vb|Vb)[A-Za-z0-9]+)",\s*(-?\d+)\}')) {
    $k = $m.Groups[1].Value.ToLower()
    $v = [int64]$m.Groups[2].Value
    if ($hdrVals.ContainsKey($k) -and $hdrVals[$k] -ne $v) {
        $bad += ("R4 vba_enums.hpp has two values for " + $k)
    }
    $hdrVals[$k] = $v
}
foreach ($k in ($hdrVals.Keys | Sort-Object)) {
    if (-not $bareVals.ContainsKey($k)) { $bad += ("R4 bare constant has no numeric value: " + $k); continue }
    if ($bareVals[$k] -ne $hdrVals[$k]) {
        $bad += ("R4 bare " + $k + " = " + $bareVals[$k] + " != VBA typelib " + $hdrVals[$k])
    }
}

# ---- R5: semantic registration from the table ----
if (-not $sem.Contains('#include "common/vba_enums.hpp"')) { $bad += 'R5 semantic_analyzer_builtin.cpp does not include vba_enums.hpp' }
if (-not $sem.Contains('for (const VbaEnumDef& ed : kVbaEnums)')) { $bad += 'R5 semantic registration no longer loops over kVbaEnums' }
if (-not $sem.Contains('enumMemberValues[Symbol::toLower(ed.members[mi].name)] = ed.members[mi].value;')) {
    $bad += 'R5 semantic registration no longer fills enumMemberValues from the table'
}
if ($base.Contains('"VbMsgBoxStyle"') -or $base.Contains('msgBoxEnum')) { $bad += 'R5 hand-written VbMsgBoxStyle enum block is back in builtin_consts.inc' }
# note: the comment in builtin_consts.inc mentions VbMsgBoxStyle by name, so only the
# old symbol creation needles above are rejected (not the substring "VbMsgBoxStyle").

# ---- R6: codegen fold ----
#if (-not $cm.Contains('#include "common/vba_enums.hpp"')) { $bad += 'R6 cgen_expr_member.cpp does not include vba_enums.hpp' }
if (-not $cm.Contains('vbaEnumMemberValue(midVb.memberName, node.memberName, enumValVba)')) {
    $bad += 'R6 VBA.<Enum>.<Member> fold is gone'
}
if (-not $m22.Contains('objSym2->kind == SymbolKind::EnumType')) { $bad += 'R6 two-segment EnumType codegen path is gone' }
if (-not $m22.Contains('enumMemberValues.find(memLower22)')) { $bad += 'R6 EnumType per-member value lookup is gone' }

# ---- R7: VBA.FileSystem submodule / standard module ----
if (-not [regex]::IsMatch($pre, 'vbaSubModules214[\s\S]{0,300}filesystem')) { $bad += 'R7 vbaSubModules214 lacks filesystem' }
if (-not [regex]::IsMatch($vmath, 'vbaStandardModuleNames[\s\S]{0,400}filesystem')) { $bad += 'R7 vbaStandardModuleNames lacks filesystem' }

# ---- R8: functions wired ----
foreach ($n in @('LeftB','RightB','MidB','InStrB','LenB','CVDate','Error','IMEStatus','MacID','MacScript','ChDir','ChDrive','FileCopy','Kill','MkDir','RmDir','Reset')) {
    if (-not [regex]::IsMatch($fnInc, 'addBuiltinFunc\w*\(\s*"' + $n + '"')) { $bad += ('R8 semantic builtin missing: ' + $n) }
}
foreach ($n in @('cvdate','imestatus','macid','macscript','chdir','chdrive','filecopy','mkdir','rmdir','reset')) {
    if (-not [regex]::IsMatch($tbl, '\{\s*"' + $n + '"\s*,\s*"vb6_')) { $bad += ('R8 backend ident table missing: ' + $n) }
}
foreach ($decl in @('vb6_VARIANT vb6_CVDate(vb6_VARIANT v);','int32_t vb6_IMEStatus(void);','int32_t vb6_MacID(BSTR constant);','BSTR vb6_MacScript(BSTR script);','extern int32_t vb6_VBA_Calendar;')) {
    if (-not $rtlH.Contains($decl)) { $bad += ('R8 RTL declaration missing: ' + $decl) }
}
if (-not $rtlConv.Contains('vb6_VARIANT vb6_CVDate(vb6_VARIANT v)')) { $bad += 'R8 vb6_CVDate definition missing' }
if (-not $rtlConv.Contains('vb6_VariantDate(vb6_CDate(v))')) { $bad += 'R8 vb6_CVDate no longer delegates to vb6_CDate/vb6_VariantDate' }
if (-not $rtlMisc.Contains('int32_t vb6_IMEStatus(void)')) { $bad += 'R8 vb6_IMEStatus definition missing' }
if (-not $rtlMisc.Contains('int32_t vb6_MacID(BSTR constant)')) { $bad += 'R8 vb6_MacID definition missing' }
if (-not $rtlMisc.Contains('BSTR vb6_MacScript(BSTR script)')) { $bad += 'R8 vb6_MacScript definition missing' }
if (-not $rtlC.Contains('int32_t vb6_VBA_Calendar = 0;')) { $bad += 'R8 vb6_VBA_Calendar definition missing' }
if (-not $pre.Contains('if (_memLower == "calendar")')) { $bad += 'R8 VBA.Calendar member branch missing' }
if (-not $pre.Contains('lastExpr_ = "vb6_VBA_Calendar";')) { $bad += 'R8 VBA.Calendar read lowering missing' }
if (-not $identSym.Contains('lastExpr_ = "vb6_VBA_Calendar";')) { $bad += 'R8 bare Calendar read lowering missing' }
if (-not $assignSp.Contains('vb6_VBA_Calendar = (int32_t)(')) { $bad += 'R8 bare Calendar assignment lowering missing' }
if (-not $param.Contains('case 1:  invKind = DISPATCH_METHOD;')) { $bad += 'R8 CallByName VbMethod flag mapping missing' }
if (-not $param.Contains('case 2:  invKind = DISPATCH_PROPERTYGET;')) { $bad += 'R8 CallByName VbGet flag mapping missing' }
if (-not $param.Contains('case 4:  invKind = DISPATCH_PROPERTYPUT;')) { $bad += 'R8 CallByName VbLet flag mapping missing' }
if (-not $param.Contains('case 8:  invKind = DISPATCH_PROPERTYPUTREF;')) { $bad += 'R8 CallByName VbSet flag mapping missing' }
if (-not $param.Contains('if (callType & 2)')) { $bad += 'R8 CallByName host VbGet branch missing' }
if (-not $param.Contains('callType & (4 | 8)')) { $bad += 'R8 CallByName host VbLet/VbSet branch missing' }
foreach ($v in @('vbMethod", Vb6Type::Long, 1','vbGet", Vb6Type::Long, 2','vbLet", Vb6Type::Long, 4','vbSet", Vb6Type::Long, 8')) {
    if (-not $ext.Contains('addConst("' + $v + ')')) { $bad += ('R8 VbCallType bare value missing/wrong: ' + $v) }
}

# ---- R9: fixture + harness registration ----
if (-not (Test-Path -LiteralPath (Join-Path $root 'tests\b988_vba_lib\VbaLib.bas'))) { $bad += 'R9 fixture tests\b988_vba_lib\VbaLib.bas missing' }
if (-not $rt.Contains('b988_vba_lib\VbaLib.bas')) { $bad += 'R9 fixture not registered in tests/run_tests.ps1' }
if (-not $rt.Contains('check_vba_lib.ps1')) { $bad += 'R9 sentinel not referenced in tests/run_tests.ps1' }

# ---- R10: b989 Call Width(1, 80) (VBA _HiddenModule Width statement) ----
if ([regex]::IsMatch($fnInc, 'addBuiltinFunc\w*\(\s*"Width"\s*')) { $bad += 'R10 Width must not be registered in the semantic builtin table' }
if (-not $tbl.Contains('{"width",     "vb6_Width"}')) { $bad += 'R10 backend ident table width row missing' }
if (-not [regex]::IsMatch($guardInc, 'b988TableAdds[\s\S]{0,400}"width"')) { $bad += 'R10 user-proc shadow guard lacks width' }
if (-not $cgenType.Contains('{"vb6_Width", {"int32_t", "int32_t"}}')) { $bad += 'R10 formal kinds row missing' }
if (-not $identSym.Contains('(builtinFuncs.count(lower) != 0)')) { $bad += 'R10 Form call-context builtin rule missing' }
if (-not $rtlArrH.Contains('void vb6_Width(int32_t filenumber, int32_t width);')) { $bad += 'R10 RTL declaration missing' }
if (-not $rtlFile.Contains('void vb6_Width(int32_t filenumber, int32_t width)')) { $bad += 'R10 RTL definition missing' }
# ---- R11: b991 width builtin is callee-only (UserControl/Form bare Width = property) ----
if (-not $guardInc.Contains('lookupName == "width" && !asCallCallee_')) { $bad += 'R11 width builtin must be gated to callee context' }
if (-not (Test-Path -LiteralPath (Join-Path $root 'tests\b989_width_call\WidthCall.bas'))) { $bad += 'R10 fixture tests\b989_width_call\WidthCall.bas missing' }
if (-not $rt.Contains('b989_width_call\WidthCall.bas')) { $bad += 'R10 fixture not registered in tests/run_tests.ps1' }
if (-not $rt.Contains('b989_width_call_x86')) { $bad += 'R10 x86 fixture not registered in tests/run_tests.ps1' }

if ($bad.Count -gt 0) {
    Write-Host "FAIL vba_lib"
    $bad | ForEach-Object { Write-Host ("  " + $_) }
    exit 1
}
Write-Host ("PASS vba_lib: " + $nEnum + " enums / " + $nMem + " members / " + $defs.Count + " bare constants")
exit 0
