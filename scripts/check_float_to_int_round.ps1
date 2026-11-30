# check_float_to_int_round.ps1 - 账 #248 的结构性哨兵 (只扫源码, 不起 cl)
#
# 为什么单开这一道: 浮点交给整数目标这一件事, 以前**有两条路两个答案** ——
# 发码把 double 直接递进 vb6_ChkLong(int64_t)，C 在调用边界上截断 (`l = 7 / 2` ⇒ 3)；
# 同一句写成 `l = CLng(7 / 2)` 走 vb6_CLng 内部的 round() ⇒ 4。这类"同一个决定抄了两遍"
# 是本仓反复量出来的缺陷族 (#234 拿 DC / #235 画笔色 / #239 笔位 / #247 宿主层几何)，
# 而它的形状在编译期与链接期**一声不响** —— 只有拿 exact .75 / .5 这类数去跑才看得见。
#
# 规则 (改坏了会红, 不是装饰):
#   S1  取整出口只有一枚: vb6_FltToLng 在 src/rtl 里恰好定义一次，在 vb6rtl_builtin.h 里声明一次
#   S2  半值取偶那一位也只许有一处: `((int64_t)f & 1) == 0` 在 src/rtl 里恰好 1 次，且住在
#       「半到偶」的唯一主人 vb6_RoundHalfEven 体内（第二百二十三刀把身子从 vb6_FltToLng
#       提到这里，Round 也问它）; vb6_FltToLng 必须只委托一次；旧的 `(int64_t)round(` 形
#       必须为 0 (它现在是半个答案: 半值向外)。
#       (Fix 431 把这里从 round() 改成 floor + 奇偶判定 —— 银行家舍入, 见 vb6rtl_conv.c 那条)
#       (改前 vb6_CInt / vb6_CLng 各抄了一遍 —— 那正是"两个答案"的另一半)
#   S3  显式转换与隐式赋值同源: vb6_CInt / vb6_CLng 的体内必须调 vb6_FltToLng (两处)
#   S4  发码侧浮点档齐: narrowCheckAssign 里那一道取整分支必须认 Single / Double / Currency / Date 四档
#       (第一百零二刀把 Date 接进来: Date 在 C 侧就是 double 的 OLE 序列号，交给窄整型目标时
#        与浮点同一条命 —— 少它一档就是 `r = DateValue(...)` 在调用边界上截断, 账 #431 §B205)
#   S5  旧形不回潮: 套检查的两条发射路径写死 —— 浮点那条必须裹 helper，整数那条必须不裹；
#       出现第三种 `std::string(fn) + ...` 就是又开了一条不经 helper 的路
#   S6  helper 只住一处: vb6_FltToLng( 在 src/backend 里只许出现在 narrowCheckAssign 那一处，
#       且 vb6_ChkByte/Int/Long 这三个名字在 src/backend 里恰好 3 次 (就是那张 switch) ——
#       别处再拼一份 Chk 调用，等于把这条链挪出判据面
#   ---- 以下两条是账 #261 (§B77②) 加的目标侧 ----
#   S7  目标侧也只有一个答案: 「这枚左值是哪档窄整型」只住在 narrowTargetTypeOf (定义一次、
#       声明一次、只被 narrowCheckAssign 问一次)，且它的体内必须问那两条既有出口
#       (UDT 字段 = inferUdtFieldVb6Type / 数组元素 = arrayElemTypes_) —— 抄一份新的类型表
#       就是把这条链再劈成两半；数组那一档还必须**拒绝空下标** (`dst() = src()` 是整枚数组
#       描述符指针，不是元素槽 —— 套上检查就是 rev36 那枚 error 6 换路重来)
#   S8  「只认裸标识符」那道闸门不许回潮: 改前 narrowCheckAssign 第一行就是
#       `target->kind != IdentifierExpr -> 原样发`，成员/数组元素两形整片不经检查 (实测六形
#       全截断)。这条判据专门拦"为了稳妥又把闸门加回来"
#
# 用法:  pwsh -File scripts\check_float_to_int_round.ps1
# 退出码: 0 = 全绿; 1 = 红

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$bad = @()

$rtlDir = Join-Path $root "src\rtl"
$beDir = Join-Path $root "src\backend"
$convRel = "src\rtl\core\vb6rtl\vb6rtl_conv.c"
$hdrRel = "src\rtl\core\vb6rtl\vb6rtl_builtin.h"
$typeRel = "src\backend\cgen_util_type.cpp"
$helpRel = "src\backend\detail\util\cgen_helpers.inc"
$conv = Join-Path $root $convRel
$hdr = Join-Path $root $hdrRel
$typeFile = Join-Path $root $typeRel
$helpFile = Join-Path $root $helpRel
foreach ($need in @($conv, $hdr, $typeFile, $helpFile)) {
    if (-not (Test-Path -LiteralPath $need)) {
        Write-Host ("FAIL S0 missing " + $need) -ForegroundColor Red
        exit 1
    }
}

$convText = [System.IO.File]::ReadAllText($conv)
$hdrText = [System.IO.File]::ReadAllText($hdr)
$typeText = [System.IO.File]::ReadAllText($typeFile)
$helpText = [System.IO.File]::ReadAllText($helpFile)

function Get-SrcFiles($dir) {
    Get-ChildItem -LiteralPath $dir -Recurse -File |
        Where-Object { $_.Extension -in ".c", ".h", ".cpp", ".inc", ".hpp" }
}

# 读一份源码的**代码部分**: 把 // 注释去掉再数。两道普查 (S6 的"别人不许出现 Chk 名字"、
# S8 的"别人不许问 narrowTargetTypeOf") 数的是**消费点**, 而注释里提一句权威的名字是给人看的
# 说明, 不是调用 —— 门 #634 就红在这一点上 (第七十三刀给三条形参臂写的 WHY 注释各提了一次
# narrowTargetTypeOf, 被 S8 数成三处消费)。只裁"行首或空白后的 //"两种形状, 免得吃掉字符串里的
# 路径; 块注释不裁 (真要藏一个调用进 /* */ 里, 那是另一回事, 这里不放宽)。
function Get-CodeText($path) {
    $raw = [System.IO.File]::ReadAllText($path)
    $kept = New-Object System.Collections.Generic.List[string]
    foreach ($line in ($raw -split "`n")) {
        $line = $line.TrimEnd("`r")
        $m = [regex]::Match($line, '(^|\s)//')
        if ($m.Success) { $kept.Add($line.Substring(0, $m.Index)) } else { $kept.Add($line) }
    }
    return ($kept -join "`n")
}

# ---- S1: 取整出口只有一枚 ----
$defSites = @()
$defCount = 0
foreach ($f in Get-SrcFiles $rtlDir) {
    $n = @([regex]::Matches([System.IO.File]::ReadAllText($f.FullName), 'int64_t\s+vb6_FltToLng\s*\(\s*double[^)]*\)\s*\{')).Count
    if ($n -gt 0) { $defSites += ($f.Name + "=" + $n); $defCount += $n }
}
if ($defCount -ne 1) {
    $bad += ("S1 vb6_FltToLng definitions = " + $defCount + " (" + ($defSites -join ",") + ", expected 1)")
}
if (@([regex]::Matches($hdrText, 'int64_t vb6_FltToLng\(double x\);')).Count -ne 1) {
    $bad += "S1 vb6_FltToLng is not declared exactly once in vb6rtl_builtin.h"
}

# ---- S2: 半值取偶那一位只住在 helper 体内；旧的 round() 形不许回潮 ----
$evenTag = '\(\(int64_t\)\s*f\s*&\s*1\)\s*==\s*0'
$evenSites = @()
$evenCount = 0
$roundSites = @()
$roundCount = 0
foreach ($f in Get-SrcFiles $rtlDir) {
    $t = [System.IO.File]::ReadAllText($f.FullName)
    $n = @([regex]::Matches($t, $evenTag)).Count
    if ($n -gt 0) { $evenSites += ($f.Name + "=" + $n); $evenCount += $n }
    $r = @([regex]::Matches($t, '\(int64_t\)\s*round\s*\(')).Count
    if ($r -gt 0) { $roundSites += ($f.Name + "=" + $r); $roundCount += $r }
}
if ($evenCount -ne 1) {
    $bad += ("S2 half-even tie-break sites in src/rtl = " + $evenCount + " (" + ($evenSites -join ",") +
             ", expected 1 -- the helper body; a second copy is the two-answers bug)")
}
if ($roundCount -ne 0) {
    $bad += ("S2 (int64_t)round( sites in src/rtl = " + $roundCount + " (" + ($roundSites -join ",") +
             ", expected 0 -- half-away-from-zero is the other answer Fix 431 removed)")
}
$mHelp = [regex]::Match($convText, 'int64_t\s+vb6_FltToLng\s*\([^)]*\)\s*\{[\s\S]*?\}')
if (-not $mHelp.Success) {
    $bad += "S2 helper body not found in vb6rtl_conv.c"
} elseif (@([regex]::Matches($mHelp.Value, 'vb6_RoundHalfEven\(')).Count -ne 1) {
    $bad += "S2 vb6_FltToLng no longer delegates to vb6_RoundHalfEven exactly once"
}
$mEven = [regex]::Match($convText, 'double\s+vb6_RoundHalfEven\s*\([^)]*\)\s*\{[\s\S]*?\n\}')
if (-not $mEven.Success) {
    $bad += "S2 vb6_RoundHalfEven body not found in vb6rtl_conv.c"
} elseif (@([regex]::Matches($mEven.Value, $evenTag)).Count -ne 1) {
    $bad += "S2 the one half-even tie-break is not inside vb6_RoundHalfEven's body"
}

# ---- S3: CLng / CInt 同源 ----
foreach ($fn in @("vb6_CInt", "vb6_CLng")) {
    $mFn = [regex]::Match($convText, '\b' + $fn + '\s*\(\s*double[^)]*\)\s*\{[^}]*\}')
    if (-not $mFn.Success) { $bad += ("S3 " + $fn + " body not found"); continue }
    if (@([regex]::Matches($mFn.Value, 'vb6_FltToLng\(')).Count -ne 1) {
        $bad += ($fn + " does not route through vb6_FltToLng exactly once -- its body is: " +
                 $mFn.Value.Replace("`r", " ").Replace("`n", " ").Substring(0, [Math]::Min(90, $mFn.Value.Length)))
    }
}

# ---- S4: 发码侧浮点档齐 ----
# 三道档必须一起在册: cgenIntBits(Single) 答 32，Long 目标也 32 —— 少了 Single 那一档，
# `l = 某Single` 会被下面那句"装得下, 不套"放过，连截断都省了 (实测 F2L05 那一形)。
$mGate = [regex]::Match($typeText, 'if\s*\(\s*vt == Vb6Type::Single\s*\|\|\s*vt == Vb6Type::Double\s*\|\|\s*vt == Vb6Type::Currency\s*\|\|\s*vt == Vb6Type::Date\s*\)')
if (-not $mGate.Success) {
    $bad += "S4 narrowCheckAssign's rounding gate no longer names all four of Single / Double / Currency / Date"
}

# ---- S5: 两条发射路径写死 ----
$nHelper = @([regex]::Matches($typeText, 'return std::string\(fn\) \+ "\(vb6_FltToLng\(" \+ cValue \+ "\)\)";')).Count
$nPlain = @([regex]::Matches($typeText, 'return std::string\(fn\) \+ "\(" \+ cValue \+ "\)";')).Count
if ($nHelper -ne 1) { $bad += ("S5 float-source wrap through the helper = " + $nHelper + " (expected 1)") }
if ($nPlain -ne 1) { $bad += ("S5 integer-source wrap = " + $nPlain + " (expected 1)") }
$allWrap = @([regex]::Matches($typeText, 'std::string\(fn\)\s*\+')).Count
if ($allWrap -ne 2) { $bad += ("S5 emission paths for the narrow check = " + $allWrap + " (expected exactly 2)") }

# ---- S6: helper / Chk* 名字的站点普查 ----
$bHelp = @([regex]::Matches($typeText, 'vb6_FltToLng\(')).Count
if ($bHelp -ne 1) { $bad += ("S6 vb6_FltToLng( occurrences in cgen_util_type.cpp = " + $bHelp + " (expected 1)") }
$others = @()
foreach ($f in Get-SrcFiles $beDir) {
    if ($f.FullName -eq $typeFile) { continue }
    $n = @([regex]::Matches((Get-CodeText $f.FullName), '"vb6_Chk(Byte|Int|Long)"')).Count
    if ($n -gt 0) { $others += ($f.Name + "=" + $n) }
}
if ($others.Count -ne 0) {
    $bad += ("S6 the narrow-check names leaked into another emitter: " + ($others -join ","))
}
$swNames = @([regex]::Matches($typeText, '"vb6_Chk(Byte|Int|Long)"')).Count
if ($swNames -ne 3) { $bad += ("S6 narrow-type table names = " + $swNames + " (expected 3: Byte / Integer / Long)") }

# ---- S7: 目标侧只有一处回答 (账 #261) ----
# "这枚左值是哪档窄整型" 必须只住在 narrowTargetTypeOf 里，narrowCheckAssign 只许问它一次。
# 三条判据各自会红的假改动: 把答案抄回调用方 (nHelper2=2 / asked=2)、认不出时猜一档
# (accept=3 之外的档位在 switch 里自己红)、数组元素不按声明类型答 (S7 的第二条)。
$nResolve = @([regex]::Matches($typeText, 'Vb6Type CCodeGen::narrowTargetTypeOf\s*\(\s*Expr\s*\*\s*target\s*\)\s*const\s*\{')).Count
if ($nResolve -ne 1) { $bad += ("S7 narrowTargetTypeOf definitions = " + $nResolve + " (expected 1)") }
$nDecl = @([regex]::Matches($helpText, 'Vb6Type narrowTargetTypeOf\s*\(\s*Expr\s*\*\s*target\s*\)\s*const;')).Count
if ($nDecl -ne 1) { $bad += ("S7 narrowTargetTypeOf declarations in cgen_helpers.inc = " + $nDecl + " (expected 1)") }
$nAsk = @([regex]::Matches($typeText, 'narrowTargetTypeOf\(\s*target\s*\)')).Count
if ($nAsk -ne 1) { $bad += ("S7 narrowCheckAssign asks the target type " + $nAsk + " times (expected 1)") }
$mRes = [regex]::Match($typeText, 'Vb6Type CCodeGen::narrowTargetTypeOf\s*\([^)]*\)\s*const\s*\{[\s\S]*?\n\}')
if (-not $mRes.Success) {
    $bad += "S7 narrowTargetTypeOf body not found in cgen_util_type.cpp"
} else {
    $resBody = $mRes.Value
    # 只许答三档 (Byte / Integer / Long)，且必须是从那两条既有出口 (字段声明类型 /
    # 数组元素声明类型) 拿来的值 —— 不许在这里现拼类型表。
    $accept = @([regex]::Matches($resBody, '== Vb6Type::(Byte|Integer|Long)')).Count
    if ($accept -lt 3) { $bad += ("S7 the resolver's three accepted narrow tiers = " + $accept + " (expected >= 3)") }
    if ($resBody -notmatch 'inferUdtFieldVb6Type\s*\(\s*target\s*,\s*&') {
        $bad += "S7 the member branch no longer asks inferUdtFieldVb6Type(target, &isArray) -- array members hold a descriptor, not a scalar slot (VbQRCodegen error 6)"
    }
    if ($resBody -notmatch 'if\s*\(\s*fldIsArray\s*\)\s*return Vb6Type::Unknown') {
        $bad += "S7 the member branch no longer refuses array members (a member array is a descriptor, not a scalar slot)"
    }
    if ($resBody -notmatch 'arrayElemTypes_\.find\s*\(') {
        $bad += "S7 the array branch no longer reads arrayElemTypes_.find( (the declared element type)"
    }
    # 空下标那一形 (`dst() = src()`, Fix 170) 发的是**整枚数组描述符指针**，不是元素槽。
    # 实测漏这道闸的产物: test_array.bas 改后 EXIT=0x00000006、四条 wa-* 判据整片不打印
    # (`vb6_ChkByte(vb6_StringToByteArray(s))` = rev36 那枚雷换一条入口重来)。
    if ($resBody -notmatch 'positional\.empty\s*\(\)') {
        $bad += "S7 the array branch no longer refuses the empty-index whole-array form (Fix 170)"
    }
    if ($resBody -match 'Vb6Type::Boolean') {
        $bad += "S7 the resolver claims Boolean -- its value range is -1/0, wrapping it is noise (pre-#261 behaviour)"
    }
}

# ---- S8: 旧的"只认裸标识符"那道闸门不许回潮 (账 #261) ----
# 那一道闸门就是这一格的根因本身: 目标的窄整型问题被"目标长什么样"提前判死，
# 成员/数组元素两形整片走截断。留着这条判据, 有人"为了稳妥"把它加回来时就会红。
$nOldGate = @([regex]::Matches($typeText, 'target->kind\s*!=\s*ASTNodeKind::IdentifierExpr\s*\)\s*return cValue')).Count
if ($nOldGate -ne 0) {
    $bad += ("S8 the identifier-only target gate is back (" + $nOldGate + " site(s)) -- that gate IS ledger 261")
}
# 出口普查: 整个 backend 里除 narrowTargetTypeOf 的定义与声明之外, 别人不许问它
# (声明那份在 cgen_helpers.inc, S7 已经按"恰好一次"钉住了, 这里只查真调用)
$nOtherAsk = 0
foreach ($f in Get-SrcFiles $beDir) {
    if ($f.FullName -eq $typeFile) { continue }
    if ($f.FullName -eq $helpFile) { continue }
    $nOtherAsk += @([regex]::Matches((Get-CodeText $f.FullName), 'narrowTargetTypeOf')).Count
}
if ($nOtherAsk -ne 0) {
    $bad += ("S8 narrowTargetTypeOf consumed outside cgen_util_type.cpp: " + $nOtherAsk + " site(s)")
}

# ---- S9: Round 的口径 = 半到偶 + 位域 [0,22] (账 §11.206 第二百二十三刀) ----
# 真机 .temp/k223p/P290..P296: 平局往偶、位域外 5、且 2.675→2.68 与 1.005→1 两枚读数
# 只有在「先乘再半到偶」下才能同时成立（十进制串取整会把 1.005 打成 1.01）。
$roundDef = @([regex]::Matches((Get-CodeText $conv), 'double\s+vb6_RoundHalfEven\s*\(')).Count
if ($roundDef -ne 1) { $bad += ("S9 vb6_RoundHalfEven definitions in vb6rtl_conv.c = " + $roundDef + " (want 1)") }
$roundDecl = @([regex]::Matches((Get-CodeText $hdr), 'double\s+vb6_RoundHalfEven\s*\(\s*double\s+x\s*\)\s*;')).Count
if ($roundDecl -ne 1) { $bad += ("S9 vb6_RoundHalfEven declaration = " + $roundDecl + " (want 1)") }
$roundUse = 0
foreach ($f in Get-SrcFiles $rtlDir) {
    if ($f.Extension -ne ".c") { continue }   # 头里的声明单算，不混进站点普查
    $roundUse += @([regex]::Matches((Get-CodeText $f.FullName), 'vb6_RoundHalfEven\(')).Count
}
if ($roundUse -ne 3) { $bad += ("S9 vb6_RoundHalfEven sites in .c = " + $roundUse + " (want 3 = def + FltToLng + Round)") }
$mRound = [regex]::Match((Get-CodeText $conv), 'double\s+vb6_Round\s*\(\s*double\s+x[^)]*\)\s*\{[\s\S]*?\n\}')
if (-not $mRound.Success) {
    $bad += "S9 vb6_Round body not found"
} else {
    if (@([regex]::Matches($mRound.Value, 'decimals\s*<\s*0\s*\|\|\s*decimals\s*>\s*22')).Count -ne 1) {
        $bad += "S9 vb6_Round no longer gates numdecimalplaces to 0..22 with error 5"
    }
    if (@([regex]::Matches($mRound.Value, 'vb6_ErrRaiseNumber\s*\(\s*5\s*\)')).Count -ne 1) {
        $bad += "S9 vb6_Round does not raise error 5 outside 0..22"
    }
    if (@([regex]::Matches($mRound.Value, '(?<!_)\bround\s*\(')).Count -ne 0) {
        $bad += "S9 vb6_Round calls round() again (half-away-from-zero is the old answer)"
    }
}
$runnerText = [System.IO.File]::ReadAllText((Join-Path $root "tests\run_tests.ps1"))
$b230Cells = @([regex]::Matches($runnerText, 'b230_round_banker\\B230Res\.vbp')).Count
if ($b230Cells -ne 2) { $bad += ("S9 b230 round-banker run cells = " + $b230Cells + " (want 2 = x64 + x86)") }

# ---- S10: Hex/Oct 的实参收窄 = CLng 那一档 (账 §11.209 第二百二十六刀) ----
# 真机 .temp/k225p/P305+306: Hex(44259.62)=ACE4 / Hex(1.5)=2 / Hex("2.5")=2 /
# Hex(2147483647.6)=Error 6。改前 C 在 int32_t 边界上隐式截断 ⇒ ACE3 / 1 / 指针值 / 饱和值。
# 判据两条：
#  (a) 收窄住**调用站**恰一处，且问的是静态档位 (inferExprType) 而不是文本前缀 ——
#      文本判据在 §11.208 刚量过一次失效（包一层 Borrow 就永远对不上）；
#      四个浮点形档 (Single/Double/Date/Currency) + String 五档都得在。
#  (b) RTL 那边不许另开一条路：vb6_Hex / vb6_Oct 的形参仍是 int32_t（收窄是调用方的事），
#      而取整那一份答案仍只有 vb6_FltToLng → vb6_RoundHalfEven 一条链（S1/S2/S3 已钉）。
$argtypeRel = "src\backend\detail\expr\cgen_expr_call_builtin_argtype.inc"
$argtype = Join-Path $root $argtypeRel
if (-not (Test-Path $argtype)) {
    $bad += "S10 cgen_expr_call_builtin_argtype.inc not found"
} else {
    $atText = Get-CodeText $argtype
    $nNarrow = @([regex]::Matches($atText, 'const Vb6Type t209 = inferExprType')).Count
    if ($nNarrow -ne 1) { $bad += ("S10 the Hex/Oct narrowing station = " + $nNarrow + " (want 1)") }
    foreach ($t in @('Vb6Type::Single', 'Vb6Type::Double', 'Vb6Type::Date', 'Vb6Type::Currency', 'Vb6Type::String')) {
        if ($atText -notmatch [regex]::Escape($t)) { $bad += ("S10 the narrowing station no longer gates " + $t) }
    }
    if ($atText -notmatch 'inferExprType\(\*node\.positional\[0\]\)') {
        $bad += "S10 the narrowing station no longer asks inferExprType (text matching is the §11.208 failure mode)"
    }
    if (@([regex]::Matches($atText, 'vb6_CLng\(')).Count -ne 2) {
        $bad += "S10 the narrowing station must ship exactly two vb6_CLng outlets (String via vb6_NumVal, float via direct)"
    }
}
$conv10 = Get-CodeText $conv
if ($conv10 -notmatch 'BSTR vb6_Hex\(int32_t n\)') {
    $bad += "S10 vb6_Hex no longer takes int32_t -- the narrow must stay at the call site"
}
if ($conv10 -notmatch 'BSTR vb6_Oct\(int32_t n\)') {
    $bad += "S10 vb6_Oct no longer takes int32_t -- the narrow must stay at the call site"
}
$b233Cells = @([regex]::Matches($runnerText, 'b233_hex_oct_narrow\\B233Res\.vbp')).Count
if ($b233Cells -ne 2) { $bad += ("S10 b233 hex/oct run cells = " + $b233Cells + " (want 2 = x64 + x86)") }

# ---- S11: Hex/Oct 的答案宽度跟载体档走 (账 §11.210 第二百二十七刀) ----
# 真机 .temp/k225p/P308/P310：Hex(CByte(255))="FF" / Hex(CInt(-1))="FFFF" /
# Hex(True)="FFFF" / Hex(CLng(-1))="FFFFFFFF"；正值不补零 ⇒ 宽度只体现在负值的二补码上。
# 三条规则：
#  (a) 宽度表只许一张：vb6_HexMaskOf 定义 1 处，且它认 Byte/Integer/Boolean 三档；
#      进制格式化（%X / %o）各只许 1 处 —— 多一处就是另一份答案。
#  (b) 静态档由发码选名字（*Int/*Byte），变体档由 vt 选（vb6_HexW/Slot），两条共一张表。
#  (c) 字符串上下文与变体上下文**同一个发射形状**（HexSlot），所以两个装箱站
#      （mathNullFamilyV / boxToVariant 的 k64 表）都必须认得它 —— 否则 Null 会丢
#      （真机 P310 Z2：IsNull(Hex(Null))=True，而 HexSlot 在串上下文必须给空串 Z1）。
$conv11 = Get-CodeText $conv
$maskDef = @([regex]::Matches($conv11, 'static uint32_t vb6_HexMaskOf\s*\(\s*int32_t vartype\s*\)')).Count
if ($maskDef -ne 1) { $bad += ("S11 vb6_HexMaskOf definitions = " + $maskDef + " (want 1)") }
foreach ($vt in @('vb6_vtByte', 'vb6_vtInteger', 'vb6_vtBoolean')) {
    $m = [regex]::Match($conv11, 'static uint32_t vb6_HexMaskOf[\s\S]*?\n\}')
    if (-not $m.Success -or $m.Value -notmatch [regex]::Escape($vt)) {
        $bad += ("S11 the width table no longer gates " + $vt)
    }
}
$nX = @([regex]::Matches($conv11, 'swprintf\(buf, 16, L"%X"')).Count
$nO = @([regex]::Matches($conv11, 'swprintf\(buf, 16, L"%o"')).Count
if ($nX -ne 1) { $bad += ("S11 %X formatters = " + $nX + " (want 1 = the only hex outlet)") }
if ($nO -ne 1) { $bad += ("S11 %o formatters = " + $nO + " (want 1 = the only octal outlet)") }
$slotNull = @([regex]::Matches($conv11, 'BSTR vb6_HexSlot\(vb6_VARIANT v\) \{[\s\S]{0,400}?vb6_vtNull')).Count
if ($slotNull -lt 1) { $bad += "S11 vb6_HexSlot no longer maps Null to the empty string (oracle P310 Z1)" }
if ($conv11 -notmatch 'vb6_VariantString\(vb6_HexSlot\(v\)\)') {
    $bad += "S11 vb6_HexV no longer delegates to vb6_HexSlot (one width table, two consumers)"
}
$ctrl11 = Get-CodeText (Join-Path $root "src\backend\cgen_util_ctrl.cpp")
$nSlotBox = @([regex]::Matches($ctrl11, 'splitOneArgSlotCall\(cExpr, "vb6_HexSlot\(')).Count
if ($nSlotBox -ne 2) { $bad += ("S11 HexSlot recognised by boxing stations = " + $nSlotBox + " (want 2 = boxToVariant + mathNullFamilyV)") }
$argtype11 = Get-CodeText $argtype
if (@([regex]::Matches($argtype11, 'callee \+= "Byte"')).Count -ne 1) {
    $bad += "S11 the Byte-width outlet selection is gone (Hex(CByte(255)) must answer FF)"
}
if (@([regex]::Matches($argtype11, 'callee \+= "Int"')).Count -ne 1) {
    $bad += "S11 the Integer-width outlet selection is gone (Hex(CInt(-1)) must answer FFFF)"
}
if ($argtype11 -notmatch 'isNarrowIntExpr\(node\.positional\[0\]\.get\(\)\)') {
    $bad += "S11 the Integer-width branch no longer asks isNarrowIntExpr (Integer vars answer Long in inferExprType)"
}
$b234Cells = @([regex]::Matches($runnerText, 'b234_hex_oct_width\\B234Res\.vbp')).Count
if ($b234Cells -ne 2) { $bad += ("S11 b234 hex/oct width run cells = " + $b234Cells + " (want 2 = x64 + x86)") }

# ---- S12: Sgn 的变体门是严格入口 (账 §11.211 第二百二十八刀) ----
# 真机 .temp/k225p/P313：Sgn(Null) = 94（目标不动）、Sgn("")/Sgn("x") = 13、Sgn("2.5") = 1、
# Sgn(Empty) = 0；而 Abs/Int/Fix(Null) = **Null**（P314 K2/K3）—— 两族口径相反，
# 所以 Sgn 没有 *V 出口，发码位上也不许再出现宽松的 VariantToDouble。
# 判据三条：
#  (a) 发码站必须把 Sgn 整只槽那一形改道到 vb6_DblStrict 恰 1 处；
#  (b) Sgn 不许出现在 nullFamilyVExit 的 *V 名单里（无变体位）；
#  (c) vb6_DblStrict 仍是唯一严格入口（Null ⇒ 94、文本 ⇒ 13），且 Sgn 的 RTL 仍是平滑函数。
$nSgnGate = @([regex]::Matches($argtype11, 'callee == "vb6_Sgn"')).Count
if ($nSgnGate -ne 1) { $bad += ("S12 Sgn strict gate = " + $nSgnGate + " (want 1)") }
if ($argtype11 -notmatch 'vb6_DblStrict\(') { $bad += "S12 the Sgn gate no longer routes to vb6_DblStrict" }
$pre95 = Get-CodeText (Join-Path $root "src\backend\detail\expr\cgen_expr_call_builtin_pre.inc")
if ($pre95 -match 'fn95 == "sgn"') {
    $bad += "S12 Sgn got a Null-propagating outlet -- the real machine answers 94, not Null (P313 G1)"
}
$bodySgn = [regex]::Match($conv11, 'int32_t vb6_Sgn\(double x\)\s*\{[^\}]*\}')
if (-not $bodySgn.Success) { $bad += "S12 vb6_Sgn body not found" }
elseif ($bodySgn.Value -match 'vb6_ErrRaise|vb6_RaiseError') {
    $bad += "S12 vb6_Sgn raises on its own -- the strict gate belongs at the call site (one authority)"
}
$b235Cells = @([regex]::Matches($runnerText, 'b235_sgn_null_gate\\B235Res\.vbp')).Count
if ($b235Cells -ne 2) { $bad += ("S12 b235 run cells = " + $b235Cells + " (want 2 = x64 + x86)") }

# ---- S13: 整枚数组进 Hex/Oct ⇒ 13 (账 §11.212 第二百二十九刀) ----
# 真机 .temp/k225p/P320/P321/P322：`Hex(a)`/`Oct(a)`/`Hex(a())`/`Hex(b)`（String 元素）/
# `Hex(c)`（未 ReDim）/ `v = a: Hex(v)` 全部是 [keep]/13；`Hex(a(1))` 仍是 FFFFFFFB。
# 四个判据：
#  (a) 发码站按 isWholeArrayRef 换实参恰 1 处，且只换 Hex/Oct（不许波及别的内建）；
#  (b) 报错本体只有一位主人：vb6_ArrayArgMismatch 的 ErrRaise 恰 1 处、号是 13；
#  (c) 两条 Slot 都要按位问数组（vt & vb6_vtArray），且必须排在宽度表之前；
#  (d) 夹具 b236 两套（x64 + x86）。
$nArr212 = @([regex]::Matches($argtype11, 'vb6_ArrayArgMismatch\(\)')).Count
if ($nArr212 -ne 2) { $bad += ("S13 array-arg rewrite sites = " + $nArr212 + " (want 2: the assignment + the guard compare)") }
if ($argtype11 -notmatch 'callee == "vb6_Hex" \|\| callee == "vb6_Oct"\)\s*\r?\n\s*&&\s*isWholeArrayRef') {
    $bad += "S13 the array branch no longer gates on isWholeArrayRef + Hex/Oct only"
}
$mHelp = [regex]::Match($conv11, 'double vb6_ArrayArgMismatch\(void\)\s*\{[\s\S]*?\n\}')
if (-not $mHelp.Success) { $bad += "S13 vb6_ArrayArgMismatch body not found" }
else {
    $nR212 = @([regex]::Matches($mHelp.Value, 'vb6_ErrRaise\(')).Count
    if ($nR212 -ne 1 -or $mHelp.Value -notmatch 'vb6_ErrRaise\(13,') {
        $bad += ("S13 vb6_ArrayArgMismatch raises " + $nR212 + " times (want exactly one, err 13)")
    }
}
foreach ($slot212 in @('vb6_HexSlot', 'vb6_OctSlot')) {
    $mSlot = [regex]::Match($conv11, 'BSTR ' + $slot212 + '\(vb6_VARIANT v\)\s*\{[\s\S]*?\n\}')
    if (-not $mSlot.Success) { $bad += ("S13 " + $slot212 + " body not found"); continue }
    $iArr = $mSlot.Value.IndexOf('vt & vb6_vtArray')
    $iW = $mSlot.Value.IndexOf('vb6_HexW(') ; if ($iW -lt 0) { $iW = $mSlot.Value.IndexOf('vb6_OctW(') }
    if ($iArr -lt 0) { $bad += ("S13 " + $slot212 + " does not reject a Variant carrying an array") }
    elseif ($iW -ge 0 -and $iArr -gt $iW) { $bad += ("S13 " + $slot212 + " checks the array bit after the width table") }
}
$b236Cells = @([regex]::Matches($runnerText, 'b236_hex_oct_array_arg\\B236Res\.vbp')).Count
if ($b236Cells -ne 2) { $bad += ("S13 b236 run cells = " + $b236Cells + " (want 2 = x64 + x86)") }

# ---- S14: Abs/Int/Fix 的非变体面一律严格 (账 §11.213 第二百三十刀) ----
# 真机 .temp/k225p/P323/P324：`s = CStr(Abs(v))` (v=""/"x") = [keep]/13、v=Null = [keep]/94、
# Empty = [0]/0、"2.5" = [2.5]/0；直接字符串赋值与 `"n=" & Abs(v)` 同形。
# 但 **Variant 目标仍保 Null**（W1 = IsNull True）⇒ 两条装箱表必须同时认新前缀，
# 少了那一半，Abs(Null) 就会从 Null 变成 94。四条判据：
#  (a) 发码站的严格族恰一处，且四枚名字都在里面；
#  (b) 两个装箱站都带 pre2（DblStrict）那一列，三枚 Abs/Int/Fix 都有；
#  (c) 两个站的表逐字相同（两个消费面一个权威）；
#  (d) 夹具 b237 两套。
$mFam213 = [regex]::Match($argtype11, 'if \(\(callee == "vb6_Abs"[\s\S]{0,200}?\{', 'Singleline')
if (-not $mFam213.Success) { $bad += "S14 the strict family gate in the argtype station is gone" }
else {
    foreach ($nm213 in @('vb6_Abs', 'vb6_Sgn', 'vb6_Int', 'vb6_Fix')) {
        if ($mFam213.Value -notmatch ('callee == "' + $nm213 + '"')) {
            $bad += ("S14 " + $nm213 + " dropped out of the strict family")
        }
    }
}
$nPre2 = @([regex]::Matches($ctrl11, 'vb6_DblStrict\(')).Count
if ($nPre2 -lt 6) { $bad += ("S14 DblStrict prefixes in the two boxing tables = " + $nPre2 + " (want >= 6 = 3 rows x 2 stations)") }
$mT1 = [regex]::Match($ctrl11, 'const char\* out; \} kTbl\[\] = \{([\s\S]*?)\};')
$mT2 = [regex]::Match($ctrl11, 'const char\* out; \} k64\[\] = \{([\s\S]*?)\};')
if (-not $mT1.Success -or -not $mT2.Success) { $bad += "S14 one of the two boxing tables is not in the expected shape" }
elseif (((($mT1.Groups[1].Value -split "\r?\n") | ForEach-Object { $_.Trim() } | Where-Object { $_ }) -join "`n") -ne ((($mT2.Groups[1].Value -split "\r?\n") | ForEach-Object { $_.Trim() } | Where-Object { $_ }) -join "`n")) {
    $bad += "S14 the two boxing tables diverged (BSTR and VARIANT consumers must share one table)"
}
foreach ($nm213 in @('abs', 'int', 'fix')) {
    if ($mT1.Success -and $mT1.Groups[1].Value -notmatch ('\{"' + $nm213 + '", "vb6_\w+\(vb6_VariantToDouble\(", "vb6_\w+\(vb6_DblStrict\("')) {
        $bad += ("S14 " + $nm213 + " has no DblStrict prefix column in the boxing table")
    }
}
$b237Cells = @([regex]::Matches($runnerText, 'b237_abs_string_face\\B237Res\.vbp')).Count
if ($b237Cells -ne 2) { $bad += ("S14 b237 run cells = " + $b237Cells + " (want 2 = x64 + x86)") }

# ---- S15: 变体目标上的赋值守卫 (账 §11.214 第二百三十一刀) ----
# 真机 .temp/k225p/P325/P326：右值里任何一次 raise（94 转换 / 13 类型不符 / 11 除零）都把语句
# 整条中止 —— Variant 目标一个字不写（W1..W8/W10 十格全是 [keep]）。
# 三条判据：
#  (a) 赋值站那一支仍认晚绑定读（§11.84 第一百零六/一百零七刀，不许回退）；
#  (b) 同一支也认 exprCanRaiseVariantStore（宽谓词），且该谓词把 Add/Sub/Mul 一并算进来
#      （真机 W7 `w = v + 1` 也中止，而 exprCanRaiseStmt 只认 Div/IntDiv/Mod/Pow）；
#  (c) 夹具 b238 两套。
$sem214 = Get-CodeText (Join-Path $root "src\backend\detail\stmt\cgen_assign_value_sem.inc")
$scan214 = Get-CodeText (Join-Path $root "src\backend\cgen_util_scan.cpp")
if ($sem214 -notmatch 'exprHasLateBoundComRead\(node\.value\.get\(\)\)') {
    $bad += "S15 the late-bound branch was dropped from the Variant store guard"
}
if ($sem214 -notmatch 'exprCanRaiseVariantStore\(node\.value\.get\(\)\)') {
    $bad += "S15 the Variant store guard no longer asks exprCanRaiseVariantStore"
}
$mPred214 = [regex]::Match($scan214, 'bool CCodeGen::exprCanRaiseVariantStore\(Expr\* e\) const \{[\s\S]*?\n\}')
if (-not $mPred214.Success) { $bad += "S15 exprCanRaiseVariantStore body not found" }
else {
    foreach ($op214 in @('Add', 'Sub', 'Mul', 'Div', 'IntDiv', 'Mod', 'Pow')) {
        if ($mPred214.Value -notmatch ('BinaryOp::' + $op214)) {
            $bad += ("S15 exprCanRaiseVariantStore does not treat BinaryOp::" + $op214 + " as raising")
        }
    }
}
$b238Cells = @([regex]::Matches($runnerText, 'b238_variant_store_abort\\B238Res\.vbp')).Count
if ($b238Cells -ne 2) { $bad += ("S15 b238 run cells = " + $b238Cells + " (want 2 = x64 + x86)") }

# ---- S16: CStr(<整只 Variant 槽>) 的 Null 面 (账 §11.215 第二百三十二刀) ----
# 真机 .temp/k225p/P327 十七格：V1/V5 变体目标 keep/94、D1/D4 Double 目标 -99/94、N1 Long
# 目标 -99/94、C1 拼接进 String keep/94、C2 Len 实参 keep/94、C3 拼接进变体 keep/94；
# Empty/文本/数值那些格照旧。三条判据：
#  (a) CStr 那一站把整只槽交给 vb6_CStrStrict（不是宽松的 vb6_CStr）；
#  (b) 认槽的两条路都在：C 文本前缀（vb6_Variant… / me->）与 AST 那一问
#      （isDefinitelyVariantExpr —— 普通局部变体在 C 里就是它自己，前缀表认不出）；
#  (c) 夹具 b239 两套。
$cstr215 = Get-CodeText (Join-Path $root "src\backend\detail\expr\cgen_expr_call_conv_cstr.inc")
if ($cstr215 -notmatch 'vb6_CStrStrict\(" \+ a0 \+') {
    $bad += "S16 the whole-slot CStr station no longer routes to vb6_CStrStrict"
}
if ($cstr215 -notmatch 'cExprIsVariantCarrier\(a0\)') {
    $bad += "S16 the C-text carrier branch was dropped from the CStr station"
}
if ($cstr215 -notmatch 'isDefinitelyVariantExpr\(\*firstArg\)') {
    $bad += "S16 the AST carrier branch (plain local Variant) was dropped from the CStr station"
}
$b239Cells = @([regex]::Matches($runnerText, 'b239_cstr_null_face\\B239Res\.vbp')).Count
if ($b239Cells -ne 2) { $bad += ("S16 b239 run cells = " + $b239Cells + " (want 2 = x64 + x86)") }

# ---- S17: Hex/Oct 的文字档 (账 §11.216 第二百三十三刀) ----
# 真机 .temp/k225p/P328：H1 `v = "x": w = Hex(v)` ⇒ [keep]/13、H3 `v = ""` ⇒ [keep]/13；
# 而 H2 `v = "12"` ⇒ [C]、O2 `v = "9"` ⇒ [11]。改前文本档走宽松的 VariantToLong ⇒ [0]/0。
# 三条判据：(a) HexSlot / OctSlot 都把 vtBSTR 那一档交给 vb6_DblStrict + vb6_CLng；
# (b) 两个出口不得分家（两张表逐字相同）；(c) 夹具 b240 两套。
$conv216 = Get-CodeText (Join-Path $root "src\rtl\core\vb6rtl\vb6rtl_conv.c")
$hSlot216 = [regex]::Match($conv216, 'BSTR vb6_HexSlot\(vb6_VARIANT v\) \{[\s\S]*?\n\}')
$oSlot216 = [regex]::Match($conv216, 'BSTR vb6_OctSlot\(vb6_VARIANT v\) \{[\s\S]*?\n\}')
if (-not $hSlot216.Success) { $bad += "S17 vb6_HexSlot body not found" }
if (-not $oSlot216.Success) { $bad += "S17 vb6_OctSlot body not found" }
foreach ($slot216 in @(@('Hex', $hSlot216), @('Oct', $oSlot216))) {
    if ($slot216[1].Success) {
        $body216 = $slot216[1].Value
        if ($body216 -notmatch 'vt == vb6_vtBSTR') {
            $bad += ("S17 vb6_" + $slot216[0] + "Slot no longer routes the text carrier through the strict parse")
        }
        if ($body216 -notmatch 'vb6_DblStrict\(v\)') {
            $bad += ("S17 vb6_" + $slot216[0] + "Slot does not use vb6_DblStrict for the text carrier")
        }
    }
}
$b240Cells = @([regex]::Matches($runnerText, 'b240_hex_oct_text\\B240Res\.vbp')).Count
if ($b240Cells -ne 2) { $bad += ("S17 b240 run cells = " + $b240Cells + " (want 2 = x64 + x86)") }

# ---- S18: Err.Source / Err.Description 的空串面与运行期 raise 面 (账 §11.217 第二百三十四刀) ----
# 真机 .temp/k225p/p329.txt（十格）：无错误时两者皆空；用户 Err.Raise 的源与描述原样保留；
# 运行期 13/11 的 Source 是**工程名**、Description 是 "Type mismatch"/"Division by zero"。
# 三条判据：(a) 两张 raise 站点都把「没有源」翻成播种的工程名；
#           (b) 播种值**是 BSTR**（宽字面量存进去读侧长度为 0，本刀实测过的坑）；
#           (c) 入口点只在知道工程名时播种；夹具 b241 两套。
$rtl217 = Get-CodeText (Join-Path $root "src\rtl\core\vb6rtl\vb6rtl.c")
if ($rtl217 -notmatch 'vb6_err_source_seed = \(name && \*name\) \? vb6_BSTR_FromStr\(name\) : NULL;') {
    $bad += "S18 the Err.Source seed is not stored as a real BSTR (a wide literal reads back as an empty string)"
}
$raise217 = [regex]::Match($rtl217, 'void vb6_ErrRaise\(int32_t errNum, BSTR source, BSTR description\) \{[\s\S]*?\n\}')
if (-not $raise217.Success) {
    $bad += "S18 vb6_ErrRaise body not found"
} elseif ($raise217.Value -notmatch 'source = vb6_err_source_seed;') {
    $bad += "S18 vb6_ErrRaise no longer fills Err.Source from the project name"
}
$raiseErr217 = [regex]::Match($rtl217, 'void vb6_RaiseError\(int32_t errNum, BSTR description\) \{[\s\S]*?\n\}')
if (-not $raiseErr217.Success) {
    $bad += "S18 vb6_RaiseError body not found"
} elseif ($raiseErr217.Value -notmatch 'vb6_err\.source = vb6_err_source_seed;') {
    $bad += "S18 vb6_RaiseError no longer fills Err.Source from the project name"
}
$entry217 = Get-CodeText (Join-Path $root "src\backend\detail\base\cgen_base_generate_entry.inc")
if ($entry217 -notmatch 'vb6_SetErrSourceSeed') {
    $bad += "S18 the entry template no longer seeds the project name"
}
if ($entry217 -notmatch 'projectName_') {
    $bad += "S18 the entry seed no longer reads the .vbp Name="
}
$b241Cells = @([regex]::Matches($runnerText, 'b241_err_source_desc\\B241Res\.vbp')).Count
if ($b241Cells -ne 2) { $bad += ("S18 b241 run cells = " + $b241Cells + " (want 2 = x64 + x86)") }

# ---- S19: Err.Source / Err.Description 的写面 (账 §11.218 第二百三十五刀) ----
# 真机 .temp/k226p/p330.txt（十格）：赋值只动那一格文本、Number 不动；`Err.Raise 5` 缺参
# **不清格**（A2/A9），只有 `Err.Clear` 才清；改前这两句整份工程编不过（C2106）。
# 三条判据：(a) 赋值的两个出口在 RTL 里各一枚 setter（不许再发成左值）；
#           (b) 赋值站按 err/lasterror 接收者接管、且不碰 Number；
#           (c) 缺参 raise 的「有值就保留」两条路都在；夹具 b242 两套。
$asm217 = Get-CodeText (Join-Path $root "src\backend\stmt\cgen_assign.cpp")
if ($asm217 -notmatch '"vb6_ErrSet"\)') {
    $bad += "S19 the assignment site no longer routes Err.Source/Description through the RTL setters"
}
if ($asm217 -notmatch 'memAt == "source" \|\| memAt == "description"') {
    $bad += "S19 the Err object member list (source/description) was dropped from the assignment site"
}
$rtl218 = Get-CodeText (Join-Path $root "src\rtl\core\vb6rtl\vb6rtl.c")
foreach ($setter in @('vb6_ErrSetSource', 'vb6_ErrSetDescription')) {
    if ($rtl218 -notmatch ("void " + $setter + "\(BSTR value\)")) {
        $bad += ("S19 RTL setter " + $setter + " is gone")
    }
}
if ($rtl218 -notmatch 'const int sourceMissing = \(source == NULL\);') {
    $bad += "S19 the omitted-argument branch of vb6_ErrRaise was dropped (Raise no longer keeps the existing source/description)"
}
$b242Cells = @([regex]::Matches($runnerText, 'b242_err_assign\\B242Res\.vbp')).Count
if ($b242Cells -ne 2) { $bad += ("S19 b242 run cells = " + $b242Cells + " (want 2 = x64 + x86)") }

# ---- S20: Err.HelpFile / Err.HelpContext + 五参 Raise (账 §11.219 第二百三十六刀) ----
# 真机 .temp/k227p/p331.txt（九格）：赋值能存能读、Number 不动；缺参 Raise 保留两格；
# 五参 Raise 的后两格照设（改前被截成三参 ⇒ 空串/0）。
# 四条判据：(a) 两格在 RTL 各有一对该写；
#           (b) HelpContext 的类型必须答 Long —— 答 String 会把整数当 BSTR 指针拼，
#               实测就是 0xC0000005（本刀踩过）；
#           (c) 四/五参 Raise 不截断、改走 vb6_ErrRaiseEx；(d) 夹具 b243 两套。
$rtl219 = Get-CodeText (Join-Path $root "src\rtl\core\vb6rtl\vb6rtl.c")
if ($rtl219 -notmatch 'BSTR vb6_ErrHelpFile\(void\)') { $bad += "S20 RTL getter vb6_ErrHelpFile is gone" }
if ($rtl219 -notmatch 'int32_t vb6_ErrHelpContext\(void\)') { $bad += "S20 RTL getter vb6_ErrHelpContext is gone" }
if ($rtl219 -notmatch 'void vb6_ErrSetHelpFile\(BSTR value\)') { $bad += "S20 RTL setter vb6_ErrSetHelpFile is gone" }
if ($rtl219 -notmatch 'void vb6_ErrSetHelpContext\(int32_t value\)') { $bad += "S20 RTL setter vb6_ErrSetHelpContext is gone" }
$ty219 = Get-CodeText (Join-Path $root "src\backend\cgen_util_type.cpp")
if ($ty219 -notmatch 'if \(memLower == "helpcontext"\) return Vb6Type::Long;') {
    $bad += "S20 Err.HelpContext is no longer typed as Long (concat would pass an int as a BSTR pointer)"
}
$fx219 = Get-CodeText (Join-Path $root "src\backend\detail\expr\cgen_expr_member_precheck.inc")
if ($fx219 -notmatch 'lastExpr_ = "vb6_ErrRaiseEx"') {
    $bad += "S20 Err.Raise read fold no longer answers vb6_ErrRaiseEx (the 4th/5th args get truncated)"
}
$fx219b = Get-CodeText (Join-Path $root "src\backend\expr\cgen_expr_with.cpp")
if ($fx219b -notmatch 'lastExpr_ = "vb6_ErrRaiseEx"') {
    $bad += "S20 `With Err` .Raise fold no longer answers vb6_ErrRaiseEx"
}
$tb219 = Get-CodeText (Join-Path $root "src\backend\detail\expr\cgen_expr_call_builtin_fixup.inc")
if ($tb219 -notmatch '\{ "vb6_ErrRaiseEx"') {
    $bad += "S20 the optional-defaults table lost its vb6_ErrRaiseEx row (five-slot padding is gone)"
}
$b243Cells = @([regex]::Matches($runnerText, 'b243_err_help\\B243Res\.vbp')).Count
if ($b243Cells -ne 2) { $bad += ("S20 b243 run cells = " + $b243Cells + " (want 2 = x64 + x86)") }

# ---- S21: Hex/Oct 的 64 位载体阶 (账 §11.220 第二百三十七刀) ----
# VB6 没有 LongLong（Hex 在 VB6 里永远收窄到 Long：真机 .temp/k228p/p332.txt 的 C5
# `Hex(CCur(922337203685477.5807))` 直接 Error 6），所以这一阶的读数由 twinBASIC 台出
# （用户 2026-11-28 指定）：Hex(CLngLng(-1)) = "FFFFFFFFFFFFFFFF" (16 位) / Oct 22 位；
# 2^32 → "100000000"；-2^32 → "FFFFFFFF00000000"；变体槽装 VT_I8 时同值。
# 四条判据：(a) RTL 两枚 64 位出口各定义一次、用的就是 64 位格式；
#           (b) 槽那两面按 vt 问 I8/UI8 且落在 VariantToLong 兜底**之前**；
#           (c) 发码站按**静态档**（inferExprType）选 Lng64，不是猜文本；
#           (d) 夹具 b244 两套都在跑。
$rtl220 = Get-CodeText (Join-Path $root "src\rtl\core\vb6rtl\vb6rtl_conv.c")
if (@([regex]::Matches($rtl220, 'BSTR vb6_HexLng64\(int64_t n\)\s*\{')).Count -ne 1) {
    $bad += "S21 RTL vb6_HexLng64 definition is not exactly one"
}
if (@([regex]::Matches($rtl220, 'BSTR vb6_OctLng64\(int64_t n\)\s*\{')).Count -ne 1) {
    $bad += "S21 RTL vb6_OctLng64 definition is not exactly one"
}
if ($rtl220 -notmatch 'swprintf\(buf, 24, L"%llX"') { $bad += "S21 vb6_HexLng64 no longer formats 64 bits" }
if ($rtl220 -notmatch 'swprintf\(buf, 24, L"%llo"') { $bad += "S21 vb6_OctLng64 no longer formats 64 bits" }
# 槽那两面：I8/UI8 必须在 vb6_VariantToLong 兜底之前（截断那一行之后就没有宽度了）
foreach ($fn in @('vb6_HexSlot', 'vb6_OctSlot')) {
    $body = [regex]::Match($rtl220, 'BSTR ' + $fn + '\(vb6_VARIANT v\) \{(?s).*?\n\}').Value
    if (-not $body) { $bad += ("S21 RTL " + $fn + " body not found"); continue }
    $i8 = $body.IndexOf('vt == VT_I8')
    $fb = $body.LastIndexOf('vb6_VariantToLong(v)')
    if ($i8 -lt 0) { $bad += ("S21 " + $fn + " lost the VT_I8 branch"); continue }
    if ($fb -lt 0) { $bad += ("S21 " + $fn + " lost its scalar fallback"); continue }
    if ($i8 -gt $fb) { $bad += ("S21 " + $fn + " checks VT_I8 only after the 32-bit truncation" ) }
    if ($body -notmatch 'VT_UI8') { $bad += ("S21 " + $fn + " dropped the VT_UI8 face") }
}
$at220 = Get-CodeText (Join-Path $root "src\backend\detail\expr\cgen_expr_call_builtin_argtype.inc")
if ($at220 -notmatch 't209 == Vb6Type::LongLong \|\| t209 == Vb6Type::ULongLong') {
    $bad += "S21 the argtype station no longer routes the 64-bit carriers to Lng64"
}
if ($at220 -notmatch 'callee \+= "Lng64";') {
    $bad += "S21 the Lng64 callee suffix is gone (the 64-bit rung collapsed onto the 32-bit exit)"
}
$b244Cells = @([regex]::Matches($runnerText, 'b244_hex_oct_longlong\\B244Res\.vbp')).Count
if ($b244Cells -ne 2) { $bad += ("S21 b244 run cells = " + $b244Cells + " (want 2 = x64 + x86)") }

# ---- S22: Hex/Oct 的指针宽阶 (账 §11.221 第二百三十八刀) ----
# VB6 没有 LongPtr，判据仍由 twinBASIC 台出，两边各量一遍 (.temp/k229p/tbptr, 0.15.1047):
#   win64 (LenB=8): Hex(LongPtr(-1)) = 16 位 / Oct 22 位；win32 (LenB=4): 8 位 / 11 位。
# 判据四条：(a) RTL 的两枚按 sizeof(intptr_t) 接前两阶（不新开格式、不另写宽度表）；
#           (b) 发码站按静态档把 LongPtr 换成 LngPtr；(c) 夹具 b245 两套针按架构分开；
#           (d) 不许把 LongPtr 搪塞到 Lng64 / 32 位出口任意一侧（那会把另一架构弄错）。
$rtl221 = Get-CodeText (Join-Path $root "src\rtl\core\vb6rtl\vb6rtl_conv.c")
if ($rtl221 -notmatch 'BSTR vb6_HexLngPtr\(intptr_t n\)') { $bad += "S22 RTL vb6_HexLngPtr is gone" }
if ($rtl221 -notmatch 'BSTR vb6_OctLngPtr\(intptr_t n\)') { $bad += "S22 RTL vb6_OctLngPtr is gone" }
if (@([regex]::Matches($rtl221, 'if \(sizeof\(intptr_t\) == 8\) return vb6_(Hex|Oct)Lng64')).Count -ne 2) {
    $bad += "S22 the pointer-width rung no longer delegates to the 64-bit exits by sizeof(intptr_t)"
}
if (@([regex]::Matches($rtl221, 'return vb6_(Hex|Oct)W\(\(int32_t\)n, vb6_vtLong\);')).Count -lt 2) {
    $bad += "S22 the 32-bit half of the pointer-width rung is gone"
}
$at221 = Get-CodeText (Join-Path $root "src\backend\detail\expr\cgen_expr_call_builtin_argtype.inc")
if ($at221 -notmatch 't209 == Vb6Type::LongPtr') {
    $bad += "S22 the argtype station no longer routes LongPtr to the pointer-width rung"
}
if ($at221 -notmatch 'callee \+= "LngPtr";') { $bad += "S22 the LngPtr callee suffix is gone" }
if (@([regex]::Matches($runnerText, 'b245_hex_oct_longptr\\B245Res\.vbp')).Count -ne 2) {
    $bad += "S22 b245 is not run on both arches (the two rungs differ per arch)"
}

# ---- S23: Err.Description 的默认表 (账 §11.222 第二百四十刀) ----
# 判据是真机一键扫 (.temp/k230p/P335: 1..4000 里只有 87 个号给的不是兑底句)。
# 四条：(a) 表里至少 80 个 case（少一枚就是回退）；(b) 负数号走 Automation error；
#       (c) default 是兑底句而不是 NULL/空串；(d) `Err.Raise` 的号校验在写 help 两格**之前**
#       （真机 P338 K2: 非法号时新给的 hf2/99 不生效、旧的 hf1/88 留着）。
$rtl222 = Get-CodeText (Join-Path $root "src\rtl\core\vb6rtl\vb6rtl.c")
$descCases = @([regex]::Matches($rtl222, 'case +\d+: +return vb6_BSTR_FromStr\(L"')).Count
if ($descCases -lt 80) { $bad += ("S23 Err default-description table = " + $descCases + " cases (want >= 80, real machine says 87)") }
if ($rtl222 -notmatch 'if \(errNum < 0\) return vb6_BSTR_FromStr\(L"Automation error"\)') {
    $bad += "S23 negative error numbers no longer answer 'Automation error'"
}
if ($rtl222 -notmatch 'default: +return vb6_BSTR_FromStr\(L"Application-defined or object-defined error"\)') {
    $bad += "S23 unregistered numbers must answer the generic sentence, not NULL"
}
if ($rtl222 -notmatch 'if \(errNum == 0 \|\| errNum > 65535\) \{ vb6_ErrRaise\(5, NULL, NULL\); return; \}') {
    $bad += "S23 the number gate of Err.Raise is gone (0 / >65535 must become error 5)"
}
$raiseExAt = $rtl222.IndexOf('void vb6_ErrRaiseEx')
$gateAt = $rtl222.IndexOf('vb6_ErrRaise(5, NULL, NULL); return;')
$helpAt = if ($raiseExAt -ge 0) { $rtl222.IndexOf('vb6_err.helpFile = vb6_BSTR_FromStr(helpFile);', $raiseExAt) } else { -1 }
if ($raiseExAt -lt 0 -or $gateAt -lt 0 -or $helpAt -lt 0 -or $gateAt -gt $helpAt) {
    $bad += "S23 the number gate must run before the helpFile write (a rejected raise keeps both help cells)"
}
if (@([regex]::Matches($runnerText, 'b246_err_default_desc\\B246Res\.vbp')).Count -ne 2) {
    $bad += "S23 b246 is not run on both arches"
}

# ---- S24: `Error(n)` 函数面 (账 §11.223 第二百四十一刀) ----
# 判据真机 .temp/k231p/P340..P347。四条：(a) 带参那一形不再被裸名折叠吃掉；
# (b) RTL 出口存在且三条规则齐（0→NULL、负→兑底、>65535→6）；
# (c) 发码站按静态档选 CLngV/CLngBSTR/CLng(double)（不许用 `vb6_CLng(x)` 宏 ——
#     BSTR 是 wchar_t*，_Generic 会把地址当号，实测把 `Error("abc")` 的 13 变成 6）；
# (d) 夹具 b247 两架构都在跑。
$rtl223 = Get-CodeText (Join-Path $root "src\rtl\core\vb6rtl\vb6rtl.c")
if ($rtl223 -notmatch 'BSTR vb6_ErrorFunc\(int32_t n\)') { $bad += "S24 RTL vb6_ErrorFunc is gone" }
$efAt = $rtl223.IndexOf('BSTR vb6_ErrorFunc(int32_t n)')
if ($efAt -ge 0) {
    $efBody = $rtl223.Substring($efAt, [Math]::Min(900, $rtl223.Length - $efAt))
    if ($efBody -notmatch 'if \(n == 0\) return NULL;') { $bad += "S24 Error(0) must be vbNullString" }
    if ($efBody -notmatch 'if \(n > 65535\) \{ vb6_ErrRaise\(6, NULL, NULL\); return NULL; \}') {
        $bad += "S24 Error(n) upper gate must raise 6 (Overflow), not 5"
    }
    if ($efBody -notmatch 'Application-defined or object-defined error') {
        $bad += "S24 Error(<0) must answer the generic sentence"
    }
}
$pre223 = Get-CodeText (Join-Path $root "src\backend\detail\expr\cgen_expr_call_builtin_pre.inc")
if ($pre223 -notmatch 'errLower == "error"') { $bad += "S24 the one-argument Error(n) intercept is gone" }
if ($pre223 -notmatch 'vb6_CLngBSTR\(') { $bad += "S24 string arrival must go through vb6_CLngBSTR" }
if ($pre223 -notmatch 'vb6_CLngV\(') { $bad += "S24 Variant arrival must go through vb6_CLngV" }
if ($pre223 -match 'vb6_ErrorFunc\(" \+ "vb6_CLng\(') { $bad += "S24 must not route BSTR through the vb6_CLng macro" }
$disp223 = Get-CodeText (Join-Path $root "src\backend\detail\expr\cgen_expr_ident_dispatch.inc")
if ($disp223 -notmatch 'asCallCallee_ \? "vb6_ErrorFunc\(\)" : "vb6_ErrDescription\(\)"') {
    $bad += "S24 the bare-Error fold must split call vs bare contexts"
}
if (@([regex]::Matches($runnerText, 'b247_err_function\\B247Res\.vbp')).Count -ne 2) {
    $bad += "S24 b247 is not run on both arches"
}

# ---- S25: vbNullString 的空指针保真 (账 §11.224 第二百四十二刀) ----
# 真机 .temp/k232p/P348/P349：NULL 只从 vbNullString 那一族流过去（赋值/返回/形参/变体槽/Error(0)），
# 而 Left/Space/Trim 算出的空串是真 BSTR。三条：(a) vb6_BSTR_Assign 不再把 NULL 洗成 Empty；
# (b) vb6_CStr 对 VT_BSTR + NULL 提前交回 NULL；(c) 夹具 b248 两架构都在跑。
$bstr224 = Get-CodeText (Join-Path $root "src\rtl\core\vb6rtl\vb6rtl_bstr.h")
$assignAt = $bstr224.IndexOf('static inline void vb6_BSTR_Assign(BSTR* target, BSTR source)')
if ($assignAt -lt 0) { $bad += "S25 vb6_BSTR_Assign is gone" }
else {
    $assignBody = $bstr224.Substring($assignAt, [Math]::Min(600, $bstr224.Length - $assignAt))
    if ($assignBody -match 'source \? vb6_BSTR_FromBSTR\(source\) : vb6_BSTR_Empty\(\)') {
        $bad += "S25 vb6_BSTR_Assign still washes NULL into an empty BSTR"
    }
    if ($assignBody -notmatch 'source \? vb6_BSTR_FromBSTR\(source\) : NULL') {
        $bad += "S25 vb6_BSTR_Assign must keep NULL"
    }
}
$conv224 = Get-CodeText (Join-Path $root "src\rtl\core\vb6rtl\vb6rtl_conv.c")
if ($conv224 -notmatch 'if \(x\.vt == vb6_vtBSTR && !x\.bstrVal\) return NULL;') {
    $bad += "S25 vb6_CStr must hand back NULL for a vbNullString variant slot"
}
if (@([regex]::Matches($runnerText, 'b248_null_bstr_face\\B248Res\.vbp')).Count -ne 2) {
    $bad += "S25 b248 is not run on both arches"
}

# ---- S26: `&` 与 Null/Empty 的口径 (账 §11.225 第二百四十三刀) ----
# 真机 .temp/k233p/P350/P352/P353: 一侧 Null ⊃ 当空串、Empty ⊃ 空串、两侧都 Null ⊃ Null。
# 四条: (a) RTL 只开两个出口 vb6_AmpStr / vb6_AmpVar; (b) 拼接站的 Null 判据只看
# 字面量 kind 与静态档 (不许回到文本前缀); (c) 结果类型只在 inferExprType 一处答; (d) 夹具两架构。
$conv225 = Get-CodeText (Join-Path $root "src\rtl\core\vb6rtl\vb6rtl_conv.c")
if (@([regex]::Matches($conv225, 'BSTR vb6_AmpStr\(vb6_VARIANT v\)')).Count -ne 1) {
    $bad += "S26 vb6_AmpStr must have exactly one definition"
}
if (@([regex]::Matches($conv225, 'vb6_VARIANT vb6_AmpVar\(vb6_VARIANT a, vb6_VARIANT b\)')).Count -ne 1) {
    $bad += "S26 vb6_AmpVar must have exactly one definition"
}
if ($conv225 -notmatch '(?s)vb6_AmpStr\(vb6_VARIANT v\).*?vb6_vtNull.*?vb6_vtEmpty') {
    $bad += "S26 vb6_AmpStr must send Null to NULL and Empty to an empty string"
}
$b225 = Get-CodeText (Join-Path $root "src\backend\expr\cgen_expr_binary.cpp")
if ($b225 -notmatch 'concatOperandCanBeNull\(\*node\.left\)' -or
    $b225 -notmatch 'concatOperandToBSTR\(left, \*node\.left\)') {
    $bad += "S26 the concat station must ask the two helpers (no text-prefix gate)"
}
$bool225 = Get-CodeText (Join-Path $root "src\backend\expr\cgen_expr_binary_util.cpp")
if ($bool225 -notmatch 'lit\.literalKind == LiteralKind::Null') {
    $bad += "S26 concatOperandCanBeNull must be anchored on the literal kind"
}
if ($bool225 -notmatch '(?s)BinaryOp::Concat\).{0,120}concatOperandCanBeNull') {
    $bad += "S26 a nested concat chain must keep its Null (tests/test_joinfilter JF-nullcat3/4/4g)"
}
$ty225 = Get-CodeText (Join-Path $root "src\backend\cgen_util_type.cpp")
if ($ty225 -notmatch '(?s)BinaryOp::Concat\).{0,80}concatOperandCanBeNull') {
    $bad += "S26 the concat result type must be Variant only when both sides can be Null"
}
if (@([regex]::Matches($runnerText, 'b249_amp_null_face\\B249Res\.vbp')).Count -ne 2) {
    $bad += "S26 b249 is not run on both arches"
}

# ---- S27: `+` 与 Null/Empty 的口径 (账 §11.226 第二百四十四刀) ----
# 真机 .temp/k233p/P355: 任一侧 Null ⇒ 结果 Null（String/Long 目标 94 且目标不变、Variant 目标
# IsNull=True）；Empty 当 0/空串。判据只有一枚 addNeedsVarArith226，发码站与 inferExprType 同问。
$util227 = Get-CodeText (Join-Path $root "src\backend\expr\cgen_expr_binary_util.cpp")
if (@([regex]::Matches($util227, 'bool CCodeGen::addNeedsVarArith226\(const Expr& e\)')).Count -ne 1) {
    $bad += "S27 addNeedsVarArith226 must have exactly one definition"
}
if ($util227 -notmatch '(?s)addNeedsVarArith226.{0,800}concatOperandCanBeNull') {
    $bad += "S27 the + gate must share concatOperandCanBeNull"
}
$eb227 = Get-CodeText (Join-Path $root "src\backend\expr\cgen_expr_binary.cpp")
if ($eb227 -notmatch 'addNeedsVarArith226\(node\)') {
    $bad += "S27 the add station must ask addNeedsVarArith226"
}
if ($eb227 -notmatch 'vb6_VarAddV\(') {
    $bad += "S27 the add station must emit vb6_VarAddV for the Null face"
}
$ty227 = Get-CodeText (Join-Path $root "src\backend\cgen_util_type.cpp")
if ($ty227 -notmatch 'addNeedsVarArith226\(expr\)') {
    $bad += "S27 the result type must come from the same gate"
}
if (@([regex]::Matches($runnerText, 'b250_add_null_face\\B250Res\.vbp')).Count -ne 2) {
    $bad += "S27 b250 is not run on both arches"
}

# ---- S28: String + 数值的 `+` 是数值加法 (账 §11.227 第二百四十五刀) ----
# 真机 .temp/k233p/P355full E13–E17: "1" + 2 ⇒ 3、n = "1" + 2 ⇒ 3、s = "1" + 2 ⇒ "3"、
# "x" + 1.5 ⇒ 13。判据: 那一站不再发 vb6_CStrDbl(vb6_Val(...))，改交 vb6_VarAddV；
# 结果类型（inferExprType）与它同一份答案。
$eb228 = Get-CodeText (Join-Path $root "src\backend\expr\cgen_expr_binary.cpp")
if ($eb228 -match 'vb6_CStrDbl\(vb6_Val\(') {
    $bad += "S28 the String+number + must not go back to CStrDbl(Val(...))"
}
if ($eb228 -notmatch '(?s)mixStrNum113g.{0,900}vb6_VarAddV') {
    $bad += "S28 the String+number + must emit vb6_VarAddV"
}
$ty228 = Get-CodeText (Join-Path $root "src\backend\cgen_util_type.cpp")
if ($ty228 -notmatch 'lt227 == Vb6Type::String && num227\(rt227\)') {
    $bad += "S28 the String+number + result type must be Variant"
}

# ---- S29: `&` 里 Null 的数组元素 / UDT 成员 / With 成员 (账 §11.228 第二百四十六刀) ----
# 真机 .temp/k233p/P358: F1–F4 一侧 Null 当空串、F5/F6 两侧都 Null ⇒ Null（String 目标 94）。
# 判据仍然只认**声明过的形**：数组元素看 arrayElemTypes_==Variant、UDT/With 看
# inferUdtFieldVb6Type==Variant；不许回到文本前缀或推断回退。
$util229 = Get-CodeText (Join-Path $root "src\backend\expr\cgen_expr_binary_util.cpp")
if ($util229 -notmatch 'inferUdtFieldVb6Type\(&e\) == Vb6Type::Variant') {
    $bad += "S29 a UDT/With Variant member must be Null-capable by its declaration"
}
if ($util229 -notmatch 'arrayElemTypes_\.find\(Symbol::toLower\(cid\.name\)\)') {
    $bad += "S29 a Variant array element must be Null-capable by its declaration"
}
if (@([regex]::Matches($runnerText, 'b251_amp_null_member\\B251Res\.vbp')).Count -ne 2) {
    $bad += "S29 b251 is not run on both arches"
}

# ---- S30: `On Error GoTo 0` 也清 Err + Resume Next 不得跳过它 (账 §11.229 第二百四十七刀) ----
# 真机 P357: 5 / GoTo 0 / 读到 0（Description、Source 也空）; 同一夹具 BCS 的 a=0。
$rtlText230 = Get-CodeText (Join-Path $root "src\rtl\core\vb6rtl\vb6rtl.c")
if ($rtlText230 -notmatch 'void vb6_ErrGoToZero\(void\) \{\s*vb6_ErrClear\(\);') {
    $bad += "S30 vb6_ErrGoToZero must clear Err first"
}
$stmtText230 = Get-CodeText (Join-Path $root "src\backend\stmt\cgen_stmt.cpp")
if ($stmtText230 -match 'stmt->kind != ASTNodeKind::OnErrorStmt') {
    $bad += "S30 resume points must not skip On Error statements"
}
if (@([regex]::Matches($runnerText, 'b252_onerror_goto0\\B252Res\.vbp')).Count -ne 2) {
    $bad += "S30 b252 is not run on both arches"
}
$bcsText230 = Get-CodeText (Join-Path $root "tests\test_bstr_concat_scalar.bas")
if ($bcsText230 -notmatch 'InStr\(s, "a=0"\)') {
    $bad += "S30 test_bstr_concat_scalar must pin a=0"
}

# ---- S31: Mid 语句的边角 (账 §11.230 第二百四十八刀) ----
# 真机 P359: 零长串/越界起点/负长 均 5、显式长 0 不动作、Variant Null ⇒ 94。
$misc231 = Get-CodeText (Join-Path $root "src\rtl\core\vb6rtl\vb6rtl_misc.c")
if ($misc231 -notmatch 'int32_t vb6_MidSet\(BSTR\* target, int32_t start, int32_t len, int32_t hasLen') {
    $bad += "S31 vb6_MidSet must take the hasLen flag (len=0 also means explicit zero)"
}
if ($misc231 -notmatch 'if \(hasLen && len == 0\) return 0;') {
    $bad += "S31 explicit length 0 must be a no-op"
}
if ($misc231 -notmatch 'if \(hasLen && len < 0\)') {
    $bad += "S31 negative length must raise 5"
}
if ($misc231 -notmatch 'target->vt == VT_NULL[\s\S]{0,200}vb6_RaiseError\(94') {
    $bad += "S31 Mid on a Null Variant must raise 94"
}
$setlet231 = Get-CodeText (Join-Path $root "src\backend\stmt\cgen_setlet.cpp")
if ($setlet231 -notmatch 'vb6_MidSetV\(&') {
    $bad += "S31 a Variant Mid target must go through vb6_MidSetV"
}
if (@([regex]::Matches($runnerText, 'b253_mid_stmt_edges\\B253Res\.vbp')).Count -ne 2) {
    $bad += "S31 b253 is not run on both arches"
}

# ---- S32: Mid 余下边角 (账 §11.231 第二百四十九刀) ----
# 真机 P360: Null 替换串 ⇒ 94；Variant Empty 目标报 5 后物化成 ""（vt=8）。
if ($misc231 -notmatch 'target->vt == VT_EMPTY[\s\S]{0,400}vb6_MidSet\(&work') {
    $bad += "S32 an Empty Variant target must be materialized before MidSet can raise"
}
if ($setlet231 -notmatch 'vb6_CStrStrict\(" \+ valueVar') {
    $bad += "S32 the Mid replacement must go through the strict string conversion"
}
if (@([regex]::Matches($runnerText, 'b254_mid_stmt_edges2\\B254Res\.vbp')).Count -ne 2) {
    $bad += "S32 b254 is not run on both arches"
}

# ---- S33: 定长串各条赋值路径与收口 (账 §11.232 第二百五十刀) ----
# 真机 P362 B10/B11: `a(1)="abcdefgh"` ⇒ abcde、`a(2)="ab"` ⇒ `ab   `；
# P363 C1: 未赋值元素 Len=5/Asc=0/VarType=8；C7/C8: 二维同样收口。
$arr233 = Get-CodeText (Join-Path $root "src\backend\expr\cgen_expr_array.cpp")
if ($arr233 -notmatch 'ASTNodeKind::FixedStringTypeRef\) return Vb6Type::String') {
    $bad += "S33 a fixed-string array element must resolve to String"
}
$rtlArr233 = Get-CodeText (Join-Path $root "src\rtl\core\vb6rtl\vb6rtl_array.c")
foreach ($fn233 in @('vb6_SafeArrayCreate1D_FixedStr', 'vb6_SafeArrayCreateND_FixedStr')) {
    if ($rtlArr233 -notmatch [regex]::Escape("$fn233(")) { $bad += "S33 $fn233 is missing" }
}
$local233 = Get-CodeText (Join-Path $root "src\backend\decl\cgen_localdecl.cpp")
if ($local233 -notmatch 'fixedStrArrayElemLen_\[lower\] = fsFillLen') {
    $bad += "S33 a local fixed-string array must register its element width"
}
if ($local233 -notmatch 'vb6_SafeArrayCreate1D_FixedStr') {
    $bad += "S33 a local fixed-string array must be created with the FixedStr initializer"
}
$decl233 = Get-CodeText (Join-Path $root "src\backend\decl\cgen_decl_var.cpp")
if ($decl233 -notmatch 'moduleFixedStrArrayElemLen_\[lower\] = fsFillLen') {
    $bad += "S33 a module-level fixed-string array must register its width across procedures"
}
$cls233 = Get-CodeText (Join-Path $root "src\backend\cgen_util_classtype.cpp")
if ($cls233 -notmatch 'fixedStrArrayElemLen_\.find\(baseFs\)') {
    $bad += "S33 fixedStrLenOfExpr must answer for an array element"
}
$type233 = Get-CodeText (Join-Path $root "src\backend\cgen_util_type.cpp")
if ($type233 -notmatch 'VB6_SA_ND_AT2\(vb6_VARIANT') {
    $bad += "S33 an ND Variant array element must count as a Variant slot"
}
if (@([regex]::Matches($runnerText, 'b255_fixedstr_array\\B255Res\.vbp')).Count -ne 2) {
    $bad += "S33 b255 is not run on both arches"
}

# ---- S34: 字符串比较的 VB6 口径 (账 §11.233 第二百五十一刀) ----
# 真机 P364b/P366: `"a" = "a "` False (不补空格)、`"a" = "a" & Chr$(0)` False、
# `"a" < "a "` True、`StrComp("a","a ",0)` = -1；P365/P367: Select Case 同口径。
$rtl234 = Get-CodeText (Join-Path $root "src\rtl\core\vb6rtl\vb6rtl.c")
if ($rtl234 -notmatch 'int vb6_StrCmpL\(const wchar_t\* a, const wchar_t\* b\)') {
    $bad += "S34 vb6_StrCmpL must exist"
}
if ($rtl234 -notmatch 'if \(a\[i\] != b\[i\]\) return a\[i\] < b\[i\] \? -1 : 1;') {
    $bad += "S34 vb6_StrCmpL must compare every character (no NUL truncation, no memcmp)"
}
$bin234 = Get-CodeText (Join-Path $root "src\backend\expr\cgen_expr_binary.cpp")
if ($bin234 -notmatch 'optionCompareText_ \? "T" : "L"') {
    $bad += "S34 binary comparison must go through vb6_StrCmpL"
}
$sel234 = Get-CodeText (Join-Path $root "src\backend\stmt\cgen_select.cpp")
if (@([regex]::Matches($sel234, 'optionCompareText_ \? "vb6_StrCmpT\(" : "vb6_StrCmpL\("')).Count -lt 3) {
    $bad += "S34 Select Case string comparison must go through vb6_StrCmpL"
}
if (@([regex]::Matches($runnerText, 'b256_strcmp_nul\\B256Res\.vbp')).Count -ne 2) {
    $bad += "S34 b256 is not run on both arches"
}

# ---- S35: Option Compare Text 档的同一族口径 (账 §11.234 第二百五十二刀) ----
# 真机 P368/P369: 文本档内嵌 NUL **剔掉**再比 (`"a" = "a" & Chr$(0)` True)，但一侧长度 0
# 而另一侧非 0 一律不等 (`Chr$(0) = ""` False)；空格依旧不补 (`"a" = "a "` False)。
$str235 = Get-CodeText (Join-Path $root "src\rtl\core\vb6rtl\vb6rtl_string.c")
if ($str235 -notmatch 'int vb6_TextCmp\(const wchar_t\* a, const wchar_t\* b\)') {
    $bad += "S35 vb6_TextCmp must exist"
}
if ($str235 -notmatch 'if \(la == 0 \|\| lb == 0\) \{') {
    $bad += "S35 text compare must answer empty-vs-nonempty before content"
}
if (-not $str235.Contains("if (a[i] != L'\0') sa[ka++] = a[i];")) {
    $bad += "S35 text compare must strip embedded NULs"
}
if ($str235 -match 'CompareStringW\(LOCALE_USER_DEFAULT, NORM_IGNORECASE,\s*\(LPCWCH\)a, -1') {
    $bad += "S35 text compare must not fall back to NUL-terminated CompareStringW"
}
if (@([regex]::Matches($runnerText, 'b257_text_cmp_nul\\B257Res\.vbp')).Count -ne 2) {
    $bad += "S35 b257 is not run on both arches"
}

# ---- S36: 搜索面遇内嵌 NUL (账 §11.235 第二百五十三刀) ----
# 真机 P370/P371: InStr/InStrRev 不截断；Like 的源串与模式都按真实长度走，NUL 是普通字符。
$str236 = Get-CodeText (Join-Path $root "src\rtl\core\vb6rtl\vb6rtl_string.c")
$parserText = Get-CodeText (Join-Path $root "src\parser\parser.cpp")
if ($str236 -notmatch 'static int likeMatchSpan\(const wchar_t\* src, int32_t sn, const wchar_t\* pat, int32_t pn,') {
    $bad += "S36 likeMatchSpan must take explicit lengths"
}
if ($str236 -notmatch 'int32_t sn = source \? vb6_BSTR_Len\(source\) : 0;') {
    $bad += "S36 vb6_LikeC must feed the source length"
}
if ($str236 -notmatch 'int32_t pn = pattern \? vb6_BSTR_Len\(pattern\) : 0;') {
    $bad += "S36 vb6_LikeC must feed the pattern length"
}
if ($str236 -match 'static int likeMatch\(const wchar_t\* src, const wchar_t\* pat, int mode\)') {
    $bad += "S36 the NUL-terminated likeMatch must be gone"
}
if (@([regex]::Matches($runnerText, 'b258_search_nul\\B258Res\.vbp')).Count -ne 2) {
    $bad += "S36 b258 is not run on both arches"
}

# ---- S37: Like / Is 的比较档优先级与非串操作数 (账 §11.236 第二百五十四刀) ----
# 真机 P373 Y5 `1 = 1 Like "True"` True、P374 Z1 `o Is Nothing = True` True ⇒ 同比较档;
# P375 N1..N8 ⇒ 非串操作数按 CStr 折串。
$par237 = Get-CodeText (Join-Path $root "src\parser\parser.cpp")
if ($par237 -notmatch '\{ TokenKind::Like,\s+8,\s+9 \}') {
    $bad += "S37 Like must sit in the comparison tier (8,9)"
}
if ($par237 -notmatch '\{ TokenKind::Is,\s+8,\s+9 \}') {
    $bad += "S37 Is must sit in the comparison tier (8,9)"
}
if ($par237 -match 'TokenKind::Like,\s+22,\s+23') {
    $bad += "S37 Like must not stay at (22,23)"
}
$bin237 = Get-CodeText (Join-Path $root "src\backend\expr\cgen_expr_binary.cpp")
if ($bin237 -notmatch 'wrapToBSTR\(ls, \*node\.left\)') {
    $bad += "S37 Like operands must go through wrapToBSTR"
}
if ($bin237 -notmatch 'vb6_LikeX\("') {
    $bad += "S37 coerced Like operands must be handed to vb6_LikeX"
}
$str237 = Get-CodeText (Join-Path $root "src\rtl\core\vb6rtl\vb6rtl_string.c")
if ($str237 -notmatch 'int16_t vb6_LikeX\(BSTR source, BSTR pattern, int32_t mode, int32_t ownSrc, int32_t ownPat\)') {
    $bad += "S37 vb6_LikeX must exist"
}
if ($str237 -notmatch 'if \(ownSrc\) vb6_BSTR_Free\(source\);') {
    $bad += "S37 vb6_LikeX must free the temporaries it owns"
}
if (@([regex]::Matches($runnerText, 'b259_prec_like\\B259Res\.vbp')).Count -ne 2) {
    $bad += "S37 b259 is not run on both arches"
}

# ---- S38: 搜索面的文本档不剔 NUL (账 §11.237 第二百五十五刀) ----
# 真机 P376: `InStr("a" & Chr$(0), Chr$(0))` = 2（位置照实报）、`InStr(1,"a"&z,"A",0)` = 0
# （binary 仍区分大小写）。§11.234 的剔 NUL 只属于**比较**核，不许渗进搜索核。
if ($str236 -notmatch 'int32_t vb6_TextFind\(BSTR haystack, BSTR needle, int32_t from0, int32_t compare\)') {
    $bad += "S38 vb6_TextFind must exist"
}
if ($str236 -notmatch 'for \(int32_t i = from0; i <= hlen - nlen; i\+\+\) \{') {
    $bad += "S38 the search core must scan by real lengths"
}
$findBody237 = ''
if ($str236 -match '(?s)int32_t vb6_TextFind\(.*?\n\}') { $findBody237 = $Matches[0] }
if ($findBody237 -match 'vb6_TextCmpSpan|sa\[ka\+\+\]') {
    $bad += "S38 the search core must not strip NULs"
}
if (@([regex]::Matches($findBody237, 'vb6_FoldUpper\(')).Count -lt 2) {
    $bad += "S38 the text search must fold case per character"
}
if (@([regex]::Matches($runnerText, 'b260_search_text_nul\\B260Res\.vbp')).Count -ne 2) {
    $bad += "S38 b260 is not run on both arches"
}

# ---- S39: Replace 原样返回时必须按长度复制 (账 §11.238 第二百五十六刀) ----
# 真机 P377 R2: `Replace("a" & Chr$(0) & "B", "b", "X", 1, -1, 0)` 没命中 ⇒ 原样 3 字符。
# 旧实现走 SysAllocString 语义的 vb6_BSTR_FromStr, 在内嵌 NUL 处截成 1 字符。
$repBody239 = ''
if ($str236 -match '(?s)BSTR vb6_Replace\(.*?\n\}') { $repBody239 = $Matches[0] }
if ($repBody239.Length -gt 0) {
    if ($repBody239 -match 'vb6_BSTR_FromStr\(expr\)') {
        $bad += "S39 vb6_Replace must copy expr by length"
    }
    if (@([regex]::Matches($repBody239, 'vb6_BSTR_FromBSTR\(expr\)')).Count -lt 1) {
        $bad += "S39 vb6_Replace must keep a length-aware copy on the null/find guard"
    }
    if (@([regex]::Matches($repBody239, 'vb6_BSTR_FromStrN\(expr \+ from0, suffixLen\)')).Count -lt 2) {
        $bad += "S39 vb6_Replace must copy both suffix unchanged-return paths by explicit length"
    }
} else {
    $bad += "S39 vb6_Replace body not found"
}
if (@([regex]::Matches($runnerText, 'b261_replace_nul\\B261Res\.vbp')).Count -ne 2) {
    $bad += "S39 b261 is not run on both arches"
}

# ---- S40: Like 的 `*` 回溯按长度走 (账 §11.239 第二百五十七刀) ----
# 真机 P383: `("a"&z&"b"&z&"c") Like "a*b*c"` = True、`("" Like "*")` = True、`(z Like "#")` = False。
# `*` 的回溯必须吃下含 NUL 的任意前缀 —— 一旦退回 wcslen/wcschr 就会在首个 NUL 处断。
if ($str236 -notmatch 'static int likeMatchSpan\(const wchar_t\* src, int32_t sn, const wchar_t\* pat, int32_t pn,') {
    $bad += "S40 likeMatchSpan must take explicit lengths"
}
$likeBody239 = ''
if ($str236 -match '(?s)static int likeMatchSpan\(.*?\n\}') { $likeBody239 = $Matches[0] }
if ($likeBody239.Length -eq 0) {
    $bad += "S40 likeMatchSpan body not found"
} elseif ($likeBody239 -match 'wcslen\(|wcschr\(|wcsstr\(') {
    $bad += "S40 likeMatchSpan must not go back to NUL-terminated scanning"
}
if (@([regex]::Matches($runnerText, 'b262_like_star_nul\\B262Res\.vbp')).Count -ne 2) {
    $bad += "S40 b262 is not run on both arches"
}

# ---- S41: Is 落在比较档、逻辑运算在其后 (账 §11.240 第二百五十八刀) ----
# 真机 P384: `Not o1 Is o2` = False（解析成 Not (o1 Is o2)）、`(o1 Is o1) And 1` = 1（整数位运算）。
# 一旦 Is 被挪回逻辑档或提到算术之前, 这两格必错。
if ($parserText -notmatch '\{ TokenKind::Is,\s+8,\s+9 \}') {
    $bad += "S41 the Is operator must sit in the comparison tier (8,9)"
}
if ($parserText -match '\{ TokenKind::Is,\s+22,\s+23 \}') {
    $bad += "S41 the Is operator drifted back to the old tier"
}
if (@([regex]::Matches($runnerText, 'b263_is_logical\\B263Res\.vbp')).Count -ne 2) {
    $bad += "S41 b263 is not run on both arches"
}

# ---- S42: 字符组里 `]` 的两种身份 (账 §11.241 第二百五十九刀) ----
# 真机 P385/P387: `("]" Like "[]]")` = True（字面成员）；`("]" Like "[]]")` 之外的
# `[]` / `[]a]` / `[]-a]` 是空组，不匹配任何字符（取反也不匹配）。
if ($likeBody239.Length -gt 0) {
    if (-not $likeBody239.Contains("pat[pi] == L']' && pat[pi + 1] == L']'")) {
        $bad += "S42 the literal-] member case must stay explicit"
    }
    if ($likeBody239.Contains('firstMember')) {
        $bad += "S42 the old firstMember flag must be gone"
    }
} else {
    $bad += "S42 likeMatchSpan body not found"
}
if (@([regex]::Matches($runnerText, 'b264_like_groups\\B264Res\.vbp')).Count -ne 2) {
    $bad += "S42 b264 is not run on both arches"
}

# ---- S43: T1 自包含副本与 tests\ 的字面量面 (2026-11-29 schedule 红 46206459533) ----
# tests_github\t1_cases\ 是 2026-09-20 从 tests\ **复制**的一份自包含清单 (见 run_t1.ps1 头注),
# 语义一刀改了针脚就得两边一起改: §11.229 让 `On Error GoTo 0` 也清 Err, 程序写出的 a=0 全对,
# 而 T1 那份副本还钉着旧的 a=5 —— 16 条 InStr 全假, 两条 t1 用例 (x64/x86) 一起红。
# 判据: 同名夹具里, T1 副本**代码**中的字面量若 tests\ 副本已没有, 就是一枚可能过期的针脚。
$t1Dir = Join-Path $root "tests_github\t1_cases"
$t1Pairs = 0
# 允许清单: "<文件名>|<字面量>" —— 每条都要写清为什么它不是针脚
$t1Allow = @{ "test_err_obj.bas|/6" = "Debug.Print 里 passCount 后面的分隔符, 不是针脚" }
function Get-CodeLiterals([string]$path) {
    $set = New-Object 'System.Collections.Generic.HashSet[string]'
    $re = [regex]'"((?:[^"\r\n]|"")*)"'
    foreach ($line in [IO.File]::ReadAllLines($path)) {
        $code = $line
        $inStr = $false
        for ($i = 0; $i -lt $line.Length; $i++) {
            $c = $line[$i]
            if ($inStr) { if ($c -eq [char]34) { $inStr = $false }; continue }
            if ($c -eq [char]34) { $inStr = $true; continue }
            if ($c -eq [char]39) { $code = $line.Substring(0, $i); break }
        }
        foreach ($m in $re.Matches($code)) { [void]$set.Add(($m.Groups[1].Value -replace '""', '"')) }
    }
    return $set
}
if (Test-Path $t1Dir) {
    foreach ($f in @(Get-ChildItem -LiteralPath $t1Dir -Filter *.bas -File)) {
        $peer = Join-Path (Join-Path $root "tests") $f.Name
        if (-not (Test-Path $peer)) { continue }
        $t1Pairs++
        $t1Lits = Get-CodeLiterals $f.FullName
        $tsLits = Get-CodeLiterals $peer
        foreach ($lit in $t1Lits) {
            if ($tsLits.Contains($lit)) { continue }
            if ($t1Allow.ContainsKey($f.Name + "|" + $lit)) { continue }
            $bad += "S43 the T1 copy of $($f.Name) still carries '$lit' that tests\ no longer has (stale needle?)"
        }
    }
}
if ($t1Pairs -lt 30) {
    $bad += "S43 the T1 fixture pairs were not found ($t1Pairs)"
}
# ---- S44: Like 的退化区间 / 未闭合组 / 空组宽度 (账 §11.242 第二百六十刀) ----
# 真机 P388/P389/P390/P391: `[c-a]` / `[a-9]` / `[a--]` 与未闭合的 `[abc` / `[a-` / `[!`
# 都是 Err 93 (Invalid pattern string), 抛点在组被求值那一刻 (前面失配或输入已尽不抛;
# 取反组已命中先答 False)。空组 `[]` 是零宽成功, 取反的空组 `[!]` 谁也不匹配。
if ($likeBody239.Length -gt 0) {
    if (-not $likeBody239.Contains('vb6_RaiseError(93')) {
        $bad += "S44 an unparsable pattern must raise 93"
    }
    if (-not $likeBody239.Contains('badRange')) {
        $bad += "S44 the reversed range must be detected"
    }
    if (-not $likeBody239.Contains('if (!members) {')) {
        $bad += "S44 the empty group must be zero-width, not a hard no-match"
    }
    if ($likeBody239.Contains('if (!members) return 0;')) {
        $bad += "S44 the old hard no-match for an empty group must be gone"
    }
} else {
    $bad += "S44 likeMatchSpan body not found"
}
if (@([regex]::Matches($runnerText, 'b265_like_ranges\\B265Res\.vbp')).Count -ne 2) {
    $bad += "S44 b265 is not run on both arches"
}
# ---- S45: Like 组内的 ? / * / # 是字面成员 (账 §11.243 第二百六十一刀) ----
# 真机 P395/P396/P397 共 82 格: 组里的 ? / * / # 都是**字面成员**
# (Chr$(0) Like "[?]" = False —— 当通配符就会是 True), 端点可以是通配符字符的区间
# 按字符码比 ([#-?] / [?-a] / [--a]), 反向的 [a-?] 仍 Err 93, 组内多个 -
# 左到右读 ([a-c-e] = {a..c, -, e})。判据 = 那三段扫描形状还在。
if ($likeBody239.Length -gt 0) {
    if (-not $likeBody239.Contains('while (pi < pn && pat[pi] != L'']'')')) {
        $bad += "S45 the group scan must walk to the closing ] one member at a time"
    }
    if (-not $likeBody239.Contains('pat[pi + 1] == L''-'' && pat[pi + 2] != L'']''')) {
        $bad += "S45 the x-y range must be read left to right and not swallow the closing ]"
    }
    if (-not $likeBody239.Contains('if (have && sc == pcc) hit = 1;')) {
        $bad += "S45 a lone group member (incl. ? * #) must compare literally"
    }
} else {
    $bad += "S45 likeMatchSpan body not found"
}
if (@([regex]::Matches($runnerText, 'b266_like_group_wild\\B266Res\.vbp')).Count -ne 2) {
    $bad += "S45 b266 is not run on both arches"
}
# ---- S46: Split 的 limit / 空分隔符 / 空表达式 (账 §11.244 第二百六十二刀) ----
# 真机 P398/P400/P402: limit < -1 ⇒ Err 5; limit = 0 ⇒ 空数组 (UB=-1);
# 空分隔符**优先于 limit**、不切 (Split("abc","",0) = ["abc"]); 空表达式 + 非空分隔符 ⇒ 空数组。
# 判据 = 这两段的相对顺序 (空分隔符必须先判) 与 limit<0 的出口。
$compat244 = $null
if (Test-Path (Join-Path $root 'src\rtl\core\vb6rtl\vb6rtl_compat.c')) {
    $compat244 = [IO.File]::ReadAllText((Join-Path $root 'src\rtl\core\vb6rtl\vb6rtl_compat.c'))
}
if ($compat244) {
    $iSig = $compat244.IndexOf('vb6_SafeArray1D* vb6_Split(')
    $iEnd = if ($iSig -ge 0) { $compat244.IndexOf("`n}", $iSig) } else { -1 }
    if ($iSig -lt 0 -or $iEnd -lt 0) {
        $bad += "S46 vb6_Split body not found"
    } else {
        $splitBody = $compat244.Substring($iSig, $iEnd - $iSig)
        if (-not $splitBody.Contains('if (limit < -1) {')) { $bad += "S46 limit < -1 must raise 5" }
        if (-not $splitBody.Contains('vb6_RaiseError(5, vb6_BSTR_FromStr(L"Invalid procedure call or argument"))')) { $bad += "S46 the limit<-1 error must be 5 with the VB6 description" }
        if ($splitBody.Contains('if (limit == 0) limit = -1;')) { $bad += "S46 limit 0 is an empty array, not a full split" }
        if ($splitBody.Contains('split each character')) { $bad += "S46 an empty delimiter must not split at all" }
        $iDelim = $splitBody.IndexOf('if (delimLen == 0) {')
        $iLimit = $splitBody.IndexOf('if (limit == 0 || exprLen == 0) {')
        if ($iDelim -lt 0) { $bad += "S46 the empty-delimiter branch must exist" }
        elseif ($iLimit -lt 0) { $bad += "S46 the limit0/empty-expression branch must exist" }
        elseif ($iDelim -gt $iLimit) { $bad += "S46 an empty delimiter must be decided before limit" }
    }
} else {
    $bad += "S46 vb6rtl_compat.c not found"
}
if (@([regex]::Matches($runnerText, 'b267_split_edges\\B267Res\.vbp')).Count -ne 2) {
    $bad += "S46 b267 is not run on both arches"
}
# ---- S47: 错误帧口径 —— callee 里被接住的错误不算调用方这条语句 raise (账 §11.245 第二百六十三刀) ----
# 真机 P405/P406: `r = H(Null)`（H 自己 `On Error Resume Next` 吃掉 94）照常赋值、Print 照印;
# 同一句里先吃掉一个、再来一个没人接 ⇒ 整句中止。判据 = 守卫问 vb6_ErrSame
# （「序号没动」或「当前序号就是已接住那一号」），而不是裸比序号;
# 且两个 setjmp 落点都要打「这一号已被接住」的水位线。
$sameCount = 0
foreach ($gf in @('src\backend\stmt\cgen_assign.cpp', 'src\backend\cgen_util_ctrl.cpp', 'src\backend\stmt\cgen_call.cpp')) {
    $gp2 = Join-Path $root $gf
    if (-not (Test-Path $gp2)) { $bad += "S47 $gf not found"; continue }
    $gt = [IO.File]::ReadAllText($gp2)
    if ($gt.Contains('stmtAbortGuard_ + " == vb6_ErrSerial()"') -or $gt.Contains('stmtAbortGuard_ + " == vb6_ErrSerial()) ? ("')) {
        $bad += "S47 $gf still asks 'did the serial move' instead of vb6_ErrSame"
    }
    if ($gt.Contains('stmtCallArgSerial_ + " == vb6_ErrSerial()"')) {
        $bad += "S47 $gf still compares the call-site serial bare"
    }
    $sameCount += ([regex]::Matches($gt, 'vb6_ErrSame\(')).Count
}
if ($sameCount -lt 12) { $bad += "S47 only $sameCount guarded stores ask vb6_ErrSame (expected 12)" }
$jumpsTxt = $null
if (Test-Path (Join-Path $root 'src\backend\stmt\cgen_jumps.cpp')) {
    $jumpsTxt = [IO.File]::ReadAllText((Join-Path $root 'src\backend\stmt\cgen_jumps.cpp'))
}
if ($jumpsTxt) {
    $markCount = ([regex]::Matches($jumpsTxt, 'vb6_ErrMarkHandled\(\)')).Count
    if ($markCount -ne 2) { $bad += "S47 the handled-serial watermark is not raised at both setjmp landings (found $markCount)" }
} else {
    $bad += "S47 cgen_jumps.cpp not found"
}
$rtlTxt = $null
if (Test-Path (Join-Path $root 'src\rtl\core\vb6rtl\vb6rtl.c')) {
    $rtlTxt = [IO.File]::ReadAllText((Join-Path $root 'src\rtl\core\vb6rtl\vb6rtl.c'))
}
if ($rtlTxt) {
    if (-not $rtlTxt.Contains('int32_t vb6_ErrSame(int32_t mark)')) { $bad += "S47 vb6_ErrSame is missing from the runtime" }
    if (-not $rtlTxt.Contains('vb6_err_handled_serial == vb6_err_serial')) { $bad += "S47 vb6_ErrSame must accept a serial some frame already handled" }
    if (-not $rtlTxt.Contains('void vb6_ErrMarkHandled(void)')) { $bad += "S47 vb6_ErrMarkHandled is missing from the runtime" }
} else {
    $bad += "S47 vb6rtl.c not found"
}
$hdrTxt = $null
if (Test-Path (Join-Path $root 'src\rtl\core\vb6rtl\vb6rtl_array.h')) {
    $hdrTxt = [IO.File]::ReadAllText((Join-Path $root 'src\rtl\core\vb6rtl\vb6rtl_array.h'))
}
if ($hdrTxt) {
    if (-not $hdrTxt.Contains('vb6_ErrSame')) { $bad += "S47 vb6_ErrSame is not declared in vb6rtl_array.h" }
    if (-not $hdrTxt.Contains('vb6_ErrMarkHandled')) { $bad += "S47 vb6_ErrMarkHandled is not declared in vb6rtl_array.h" }
} else {
    $bad += "S47 vb6rtl_array.h not found"
}
if (@([regex]::Matches($runnerText, 'b268_err_resume_shapes\\B268Res\.vbp')).Count -ne 2) {
    $bad += "S47 b268 is not run on both arches"
}# ---- S48: Join/Filter 的源、分隔符、元素三档 (账 §11.246 第二百六十四刀) ----
# 真机 P407..P412: 标量源 ⇒ 13（运行期，不是编译期）；多维源 Join 5 / Filter 13；
# 空数组先于分隔符；Null 分隔符/匹配串/元素 ⇒ 94；元素又是数组 ⇒ 13。
# 判据 = RTL 里那四个出口 + 发码侧「不再把标量当数组」的两处 + 登记表两处。
function Get-RtlBody246([string]$text, [string]$sig) {
    $i = $text.IndexOf($sig)
    if ($i -lt 0) { return $null }
    $j = $text.IndexOf("`n}", $i)
    if ($j -lt 0) { return $null }
    return $text.Substring($i, $j - $i)
}
$compat246 = $null
if (Test-Path (Join-Path $root 'src\rtl\core\vb6rtl\vb6rtl_compat.c')) {
    $compat246 = [IO.File]::ReadAllText((Join-Path $root 'src\rtl\core\vb6rtl\vb6rtl_compat.c'))
}
if ($compat246) {
    $join246 = Get-RtlBody246 $compat246 'BSTR vb6_Join('
    if (-not $join246) { $bad += "S48 vb6_Join body not found" }
    else {
        if (-not $join246.Contains('vb6_VARIANT delimiterArg')) { $bad += "S48 the Join delimiter must be a Variant (source shape is judged before it)" }
        if (-not $join246.Contains('if (arr->cDims != 1) {')) { $bad += "S48 a multi-dimensional source must be judged before the delimiter" }
        if (-not $join246.Contains('vb6_ErrRaise(5,')) { $bad += "S48 Join on a multi-dimensional source is error 5" }
        $iEmpty246 = $join246.IndexOf('if (arr->count <= 0) return vb6_BSTR_Empty();')
        $iNull246 = $join246.IndexOf('delimiterArg.vt == vb6_vtNull')
        if ($iEmpty246 -lt 0) { $bad += "S48 the empty-array exit must exist" }
        elseif ($iNull246 -lt 0) { $bad += "S48 the Null-delimiter exit must exist" }
        elseif ($iEmpty246 -gt $iNull246) { $bad += "S48 an empty array must be decided before the delimiter is touched" }
        if (-not $join246.Contains('vb6_VariantMissing()') -and -not $join246.Contains('0x80020004u')) { $bad += "S48 an omitted delimiter is the Missing marker, not Null" }
    }
    $readJoin246 = Get-RtlBody246 $compat246 'static BSTR vb6_SA_ReadJoinStrAt('
    if (-not $readJoin246) { $bad += "S48 vb6_SA_ReadJoinStrAt not found" }
    elseif (-not $readJoin246.Contains('vb6_ErrRaise(94,')) { $bad += "S48 a Null element in Join is error 94" }
    $filter246 = Get-RtlBody246 $compat246 'struct vb6_SafeArray1D* vb6_Filter('
    if (-not $filter246) { $bad += "S48 vb6_Filter not found" }
    elseif (-not $filter246.Contains('source->cDims != 1')) { $bad += "S48 Filter on a multi-dimensional source is error 13" }
    $readFilter246 = Get-RtlBody246 $compat246 'static BSTR vb6_SA_ReadFilterText('
    if (-not $readFilter246) { $bad += "S48 vb6_SA_ReadFilterText not found" }
    else {
        if (-not $readFilter246.Contains('vb6_ErrRaise(94,')) { $bad += "S48 a Null element in Filter is error 94" }
        if (-not $readFilter246.Contains('v.vt & vb6_vtArray')) { $bad += "S48 an array element in Filter is error 13" }
    }
} else {
    $bad += "S48 vb6rtl_compat.c not found"
}
$sem246 = $null
if (Test-Path (Join-Path $root 'src\semantics\semantic_analyzer_expr.cpp')) {
    $sem246 = [IO.File]::ReadAllText((Join-Path $root 'src\semantics\semantic_analyzer_expr.cpp'))
}
if ($sem246) {
    if ($sem246.Contains('|| fnLower == "join"')) { $bad += "S48 VB3043 must not reject Join's scalar literals (VB6 compiles them, error 13 is runtime)" }
    if (-not $sem246.Contains('fnLower == "ubound" || fnLower == "lbound"')) { $bad += "S48 UBound/LBound keep the literal rejection" }
} else {
    $bad += "S48 semantic_analyzer_expr.cpp not found"
}
$builtin246 = $null
if (Test-Path (Join-Path $root 'src\semantics\builtin\builtin_funcs.inc')) {
    $builtin246 = [IO.File]::ReadAllText((Join-Path $root 'src\semantics\builtin\builtin_funcs.inc'))
}
if ($builtin246) {
    if (-not $builtin246.Contains('{"delimiter", Vb6Type::Variant, true, true}')) { $bad += "S48 the Join delimiter must be registered as Variant" }
} else {
    $bad += "S48 builtin_funcs.inc not found"
}
$fixup246 = $null
if (Test-Path (Join-Path $root 'src\backend\detail\expr\cgen_expr_call_builtin_fixup.inc')) {
    $fixup246 = [IO.File]::ReadAllText((Join-Path $root 'src\backend\detail\expr\cgen_expr_call_builtin_fixup.inc'))
}
if ($fixup246) {
    if (-not $fixup246.Contains('kOD_Join[]        = { nullptr, "vb6_VariantMissing()" }')) { $bad += "S48 an omitted Join delimiter is Missing, not NULL" }
} else {
    $bad += "S48 cgen_expr_call_builtin_fixup.inc not found"
}
$ptype246 = $null
if (Test-Path (Join-Path $root 'src\backend\cgen_util_type.cpp')) {
    $ptype246 = [IO.File]::ReadAllText((Join-Path $root 'src\backend\cgen_util_type.cpp'))
}
if ($ptype246) {
    if (-not $ptype246.Contains('{"vb6_Join",            {"vb6_SafeArray1D*", "vb6_VARIANT"}}')) { $bad += "S48 the Join parameter table must say vb6_VARIANT" }
} else {
    $bad += "S48 cgen_util_type.cpp not found"
}
$argv246 = $null
if (Test-Path (Join-Path $root 'src\backend\detail\expr\cgen_expr_call_arg_variant.inc')) {
    $argv246 = [IO.File]::ReadAllText((Join-Path $root 'src\backend\detail\expr\cgen_expr_call_arg_variant.inc'))
}
if ($argv246) {
    if (-not $argv246.Contains('scalarArg246')) { $bad += "S48 a scalar source must be boxed before the array extraction" }
} else {
    $bad += "S48 cgen_expr_call_arg_variant.inc not found"
}
$scan246 = $null
if (Test-Path (Join-Path $root 'src\backend\cgen_util_scan.cpp')) {
    $scan246 = [IO.File]::ReadAllText((Join-Path $root 'src\backend\cgen_util_scan.cpp'))
}
if ($scan246) {
    # 数组边界那一族会 raise ⇒ 必须进 kRaiseConv214（否则落到「先 Clear 再赋值」，
    # raise 一来就把目标清掉；真机是目标不动）。
    foreach ($fn246 in @('"filter"', '"ubound"', '"lbound"', '"split"')) {
        if (-not $scan246.Contains($fn246 + ',') -and -not $scan246.Contains($fn246 + ' }')) {
            if (-not $scan246.Contains($fn246.Trim('"') + '"')) { $bad += "S48 $fn246 must be in the raising-conversion set" }
        }
    }
} else {
    $bad += "S48 cgen_util_scan.cpp not found"
}
$vsem246 = $null
if (Test-Path (Join-Path $root 'src\backend\detail\stmt\cgen_assign_value_sem.inc')) {
    $vsem246 = [IO.File]::ReadAllText((Join-Path $root 'src\backend\detail\stmt\cgen_assign_value_sem.inc'))
}
if ($vsem246) {
    if ($vsem246.Contains('== vb6_ErrSerial()')) { $bad += "S48 the Variant-store guard must ask vb6_ErrSame, not 'did the serial move'" }
    if (@([regex]::Matches($vsem246, 'vb6_ErrSame\(')).Count -lt 4) { $bad += "S48 four Variant-store guard sites must ask vb6_ErrSame" }
} else {
    $bad += "S48 cgen_assign_value_sem.inc not found"
}
# `Set` 那一族的变体槽也是同一枚守机（第一百零八/一百零九/一百一十刀那三格）——
# 口径与上面一致：旧问法在「被调方自己接过错误」时会把该写的赋值跳掉。
$setrhs246 = $null
if (Test-Path (Join-Path $root 'src\backend\detail\stmt\cgen_setlet_set_rhs.inc')) {
    $setrhs246 = [IO.File]::ReadAllText((Join-Path $root 'src\backend\detail\stmt\cgen_setlet_set_rhs.inc'))
}
if ($setrhs246) {
    if ($setrhs246.Contains('== vb6_ErrSerial()')) { $bad += "S48 the Set-family Variant guard must ask vb6_ErrSame too" }
    if (@([regex]::Matches($setrhs246, 'vb6_ErrSame\(')).Count -lt 6) { $bad += "S48 six Set-family Variant guard sites must ask vb6_ErrSame" }
} else {
    $bad += "S48 cgen_setlet_set_rhs.inc not found"
}if (-not $runnerText.Contains('arr_pos\p01_join_vbnull.bas')) { $bad += "S48 Join(vbNull, ...) is a compile-positive case (real VB6 accepts it)" }
if ($runnerText.Contains('arr_neg\n02_join_vbnull.bas')) { $bad += "S48 the old Join(vbNull) VB3043 negative case must be gone" }
if (@([regex]::Matches($runnerText, 'b269_join_filter_null\\B269Res\.vbp')).Count -ne 2) {
    $bad += "S48 b269 is not run on both arches"
}

# ---- S49: Replace 只返回 start 起的后缀，省略档仍走同一张默认表 (账 §11.247) ----
if ($repBody239 -notmatch '(?s)int32_t from0 = start - 1;\s*int32_t suffixLen = exprLen - from0;\s*if \(findLen == 0 \|\| suffixLen == 0\)') {
    $bad += "S49 Replace must select the start suffix before its unchanged-return branches"
}
if ($repBody239.Contains('preLen')) {
    $bad += "S49 Replace must not copy the prefix before start"
}
if ($fixup246 -notmatch 'kNames_Replace\[\]\s*=\s*\{\s*"expression",\s*"find",\s*"replacewith",\s*"start",\s*"count",\s*"compare"\s*\}') {
    $bad += "S49 Replace needs its VB6 formal-name table"
}
if ($fixup246 -notmatch '"vb6_Replace",\s*kOD_Replace,[^\r\n]*kNames_Replace') {
    $bad += "S49 Replace named arguments must be registered with kOD_Replace"
}
$namedArgs247 = [IO.File]::ReadAllText((Join-Path $root 'src\backend\detail\expr\cgen_expr_call_named_args.inc'))
if (-not $namedArgs247.Contains('callee != "vb6_Replace"')) {
    $bad += "S49 Replace named arguments must bypass generic zero-default gap filling"
}
if ($fixup246 -notmatch 'const size_t np = node\.positional\.size\(\);') {
    $bad += "S49 builtin named-argument placement must count source positional slots"
}
if ($fixup246 -notmatch '(?s)if \(callee == "vb6_Replace"\) \{\s*bool filledOmitted = false;\s*for \(size_t oi : node\.omittedArgs\).*?bod\.slots\[oi\]') {
    $bad += "S49 omitted Replace slots must be filled from kOD_Replace"
}
if (@([regex]::Matches($runnerText, 'b270_replace_start_defaults\\B270Res\.vbp')).Count -ne 2) {
    $bad += "S49 b270 is not run on both arches"
}

# ---- S50: Replace 非法 start/count 报 5，赋值目标不动 (账 §11.248) ----
if ($repBody239 -notmatch 'if \(start < 1 \|\| count < -1\)') {
    $bad += "S50 Replace must reject start < 1 and count < -1"
}
if ($repBody239 -notmatch '(?s)if \(start < 1 \|\| count < -1\).*?vb6_RaiseError\(5,.*?return NULL;') {
    $bad += "S50 invalid Replace arguments must raise 5 and return no value"
}
if ($repBody239.Contains('if (start < 1) start = 1;')) {
    $bad += "S50 Replace must not clamp an invalid start back to 1"
}
$assign248 = [IO.File]::ReadAllText((Join-Path $root 'src\backend\stmt\cgen_assign.cpp'))
if (-not $assign248.Contains('if (n == "replace") return true;')) {
    $bad += "S50 Replace must be in the direct-raise tree predicate"
}
if (-not $scan246.Contains('"split", "replace"')) {
    $bad += "S50 Replace must be in the Variant-store raise set"
}
$let248 = [IO.File]::ReadAllText((Join-Path $root 'src\backend\stmt\cgen_setlet.cpp'))
$letGuardOk = $let248.Contains('exprCanRaiseDirect(node.value.get())') -and $let248.Contains('AssignmentStmt guarded(node.loc, std::move(node.target), std::move(node.value));')
if (-not $letGuardOk) {
    $bad += "S50 explicit Let with a direct raise must reuse AssignmentStmt guards"
}
if (@([regex]::Matches($runnerText, 'b271_replace_invalid_args\\B271Res\.vbp')).Count -ne 2) {
    $bad += "S50 b271 is not run on both arches"
}
# ---- S51: On Error GoTo -1 清 Err + 结异常态；没有未结异常时 Resume 报 20 (账 §11.249) ----
$enums249 = [IO.File]::ReadAllText((Join-Path $root 'src\ast\detail\ast_enums.hpp'))
if (-not $enums249.Contains('GoToMinus1')) { $bad += "S51 OnErrorKind needs a GoToMinus1 arm" }
$parse249 = [IO.File]::ReadAllText((Join-Path $root 'src\parser\stmt\parser_stmt_jump.cpp'))
if (-not ($parse249.Contains('cur_.kind == TokenKind::Minus') -and $parse249.Contains('next_.intValue == 1'))) {
    $bad += "S51 the parser must accept the -1 literal after On Error GoTo"
}
$printer249 = [IO.File]::ReadAllText((Join-Path $root 'src\ast\detail\ast_printer_visitor_stmt.inc'))
if (-not $printer249.Contains('" GoTo -1"')) { $bad += "S51 the AST printer must keep On Error GoTo -1" }
if (-not $hdrTxt) { $bad += "S51 vb6rtl_array.h not found" }
if ($hdrTxt) {
    if (-not $hdrTxt.Contains('extern int32_t vb6_err_active;')) { $bad += "S51 vb6_err_active is not declared" }
    if (-not $hdrTxt.Contains('void vb6_ErrGoToMinus1(void);')) { $bad += "S51 vb6_ErrGoToMinus1 is not declared" }
    if (-not $hdrTxt.Contains('void vb6_ErrLeaveHandler(void);')) { $bad += "S51 vb6_ErrLeaveHandler is not declared" }
}
if (-not $rtlTxt) { $bad += "S51 vb6rtl.c not found" }
if ($rtlTxt) {
    if (-not $rtlTxt.Contains('int32_t vb6_err_active = 0;')) { $bad += "S51 the runtime needs the vb6_err_active flag" }
    if ($rtlTxt -notmatch '(?s)void vb6_ErrGoToMinus1\(void\) \{\s*vb6_ErrClear\(\);\s*vb6_err_active = 0;') {
        $bad += "S51 GoTo -1 must clear Err and end the exception state"
    }
    if ($rtlTxt -notmatch '(?s)void vb6_ErrLeaveHandler\(void\) \{\s*if \(vb6_err_in_handler\) \{\s*vb6_ErrClear\(\);') {
        $bad += "S51 leaving a handler must clear Err (P255 D1/D2/D3)"
    }
    if ($rtlTxt.Contains('vb6_err_in_handler = 1;')) {
        $bad += "S51 in_handler is owned by the handler landing, not by the raise path (P253 B3)"
    }
    if (-not $rtlTxt.Contains('vb6_err_active = 1;')) { $bad += "S51 a raise must light the exception flag" }
}
if (-not $jumpsTxt) { $bad += "S51 cgen_jumps.cpp not found" }
if ($jumpsTxt) {
    if (-not $jumpsTxt.Contains('case OnErrorKind::GoToMinus1:')) { $bad += "S51 codegen needs the GoToMinus1 statement arm" }
    if (-not $jumpsTxt.Contains('vb6_ErrGoToMinus1();')) { $bad += "S51 GoTo -1 must emit its runtime call" }
    if (-not $jumpsTxt.Contains('if (!vb6_err_in_handler) { vb6_ErrRaise(20, NULL, vb6_ErrDefaultDescription(20)); }')) {
        $bad += "S51 Resume without an active handler must raise 20 (§11.271: in_handler 才是判据, active 记的是「出过错」)"
    }
    if (-not $jumpsTxt.Contains('vb6_err_in_handler = 1;')) { $bad += "S51 the handler landing must mark the handler body" }
}
$leave249 = 0
foreach ($rel249 in @('src\backend\decl\cgen_decl_func.cpp', 'src\backend\decl\cgen_decl_proc.cpp', 'src\backend\decl\cgen_decl_prop.cpp')) {
    $leave249 += ([regex]::Matches([IO.File]::ReadAllText((Join-Path $root $rel249)), 'vb6_ErrLeaveHandler\(\);')).Count
}
if ($leave249 -ne 4) { $bad += "S51 the four procedure exits must close the handler before RestoreErrState (found $leave249)" }
if (@([regex]::Matches($runnerText, 'b272_err_goto_minus1\\B272Res\.vbp')).Count -ne 2) {
    $bad += "S51 b272 is not run on both arches"
}
# ---- S52: Option Compare Text 的非 ASCII 折叠口径 (账 §11.250) ----
$strTxt250 = [IO.File]::ReadAllText((Join-Path $root 'src\rtl\core\vb6rtl\vb6rtl_string.c'))
$hdr250 = [IO.File]::ReadAllText((Join-Path $root 'src\rtl\core\vb6rtl\vb6rtl_builtin.h'))
if (-not $hdr250.Contains('wchar_t vb6_FoldUpper(wchar_t c);')) { $bad += "S52 vb6_FoldUpper must be declared in the runtime header" }
if (-not $hdr250.Contains('wchar_t vb6_FoldLower(wchar_t c);')) { $bad += "S52 vb6_FoldLower must be declared in the runtime header" }
if (-not $strTxt250.Contains('CompareStringW(LOCALE_USER_DEFAULT, NORM_IGNORECASE')) {
    $bad += "S52 the compare face must stay on CompareStringW (P257 X1/X2)"
}
if ($strTxt250 -match 'towlower\(haystack') { $bad += "S52 the search face must fold through vb6_FoldUpper" }
if ($strTxt250 -match 'towlower\(needle') { $bad += "S52 the search face must fold its needle through vb6_FoldUpper" }
if ($strTxt250 -match 'towlower\(src\[si\]\)') { $bad += "S52 Like must fold through vb6_FoldUpper" }
if ($strTxt250.Contains('buf[i] = towupper(s[i]);')) { $bad += "S52 UCase must fold through vb6_FoldUpper" }
if ($strTxt250.Contains('buf[i] = towlower(s[i]);')) { $bad += "S52 LCase must fold through vb6_FoldLower" }
if (@([regex]::Matches($strTxt250, 'vb6_FoldUpper\(')).Count -lt 8) { $bad += "S52 the fold helper is not wired into every text face" }
$compat250 = [IO.File]::ReadAllText((Join-Path $root 'src\rtl\core\vb6rtl\vb6rtl_compat.c'))
if ($compat250 -match 'towupper\(buf\[i\]\)|towlower\(buf\[i\]\)') { $bad += "S52 the StrConv case faces must fold through vb6_FoldUpper/Lower" }
if (@([regex]::Matches($runnerText, 'b273_text_fold_nonascii\\B273Res\.vbp')).Count -ne 2) { $bad += "S52 b273 is not run on both arches" }# ---- S53: Join/Filter 的源元素类型门与未分配动态数组口径 (账 §11.251) ----
$compat251 = [IO.File]::ReadAllText((Join-Path $root 'src\rtl\core\vb6rtl\vb6rtl_compat.c'))
if (-not $compat251.Contains('if (!arr) return vb6_BSTR_Empty();')) { $bad += "S53 an unallocated dynamic array must Join to an empty string" }
if (-not $compat251.Contains('arr->elemType != vb6_sa_variant && arr->elemType != vb6_sa_bstr')) { $bad += "S53 Join must reject typed arrays with error 5" }
if (-not $compat251.Contains('source->elemType != vb6_sa_bstr && source->elemType != vb6_sa_variant')) { $bad += "S53 Filter must reject typed arrays with error 13" }
$scan251 = [IO.File]::ReadAllText((Join-Path $root 'src\backend\cgen_util_scan.cpp'))
if (-not ($scan251 -match '"join",')) { $bad += "S53 Join must sit in the Variant-store raise set" }
if (@([regex]::Matches($runnerText, 'b274_join_filter_types\\B274Res\.vbp')).Count -ne 2) { $bad += "S53 b274 is not run on both arches" }
# ---- S54: 取子串/查找那一族的参数边界与「报错即中止」(账 §11.252) ----
$hdr252 = [IO.File]::ReadAllText((Join-Path $root 'src\rtl\core\vb6rtl\vb6rtl_builtin.h'))
if (-not $hdr252.Contains('#define VB6_MID_LEN_OMITTED (-2147483647 - 1)')) {
    $bad += "S54 Mid needs its own omitted-length sentinel (explicit -1 is error 5)"
}
$str252 = [IO.File]::ReadAllText((Join-Path $root 'src\rtl\core\vb6rtl\vb6rtl_string.c'))
if (-not $str252.Contains('if (nlen == 0) return (hlen252 == 0) ? 0 : start;')) {
    $bad += "S54 an empty needle must return the start, even past Len (P270 N1/N2)"
}
if (@([regex]::Matches($str252, 'len == VB6_MID_LEN_OMITTED')).Count -ne 2) {
    $bad += "S54 Mid and MidB must both branch on the omitted sentinel"
}
if (@([regex]::Matches($str252, 'else if \(len < 0\)')).Count -lt 2) {
    $bad += "S54 an explicit negative length must raise 5 in Mid and MidB"
}
foreach ($fn254 in @('vb6_Space', 'vb6_String')) {
    $body = Get-RtlBody246 $str252 $fn254
    if (-not $body.Contains('vb6_ErrRaiseNumber(5)')) { $bad += "S54 $fn254 must raise 5 on a negative count" }
}
$fixup252 = [IO.File]::ReadAllText((Join-Path $root 'src\backend\detail\expr\cgen_expr_call_builtin_fixup.inc'))
if (@([regex]::Matches($fixup252, 'static const char\* const kOD_MidB?\[\]\s*=\s*\{ nullptr, nullptr, "VB6_MID_LEN_OMITTED" \};')).Count -ne 2) {
    $bad += "S54 kOD_Mid and kOD_MidB must emit the sentinel token"
}
$scan252 = [IO.File]::ReadAllText((Join-Path $root 'src\backend\cgen_util_scan.cpp'))
foreach ($nm252 in @('"mid"', '"left"', '"right"', '"string"', '"space"', '"instr"', '"instrrev"')) {
    if (-not $scan252.Contains($nm252 + ',')) { $bad += "S54 $nm252 must sit in the Variant-store raise set" }
}
if (@([regex]::Matches($runnerText, 'b275_arg_edges\\B275Res\.vbp')).Count -ne 2) { $bad += "S54 b275 is not run on both arches" }# ---- S55: Val 的整数字面量档与 Trim 族对 Null 字面量的传播 (账 §11.253) ----
$str253 = [IO.File]::ReadAllText((Join-Path $root 'src\rtl\core\vb6rtl\vb6rtl_string.c'))
$valBody253 = Get-RtlBody246 $str253 'vb6_Val'
if (-not $valBody253.Contains('else { base = 8; q = pw + 1; }')) {
    $bad += "S55 a bare & must parse as octal (P274 A9/A10)"
}
if (-not $valBody253.Contains('if (v > (0xFFFFFFFFFFFFFFFFull - (unsigned)d) / (unsigned)base) over = 1;')) {
    $bad += "S55 the integer literal must accumulate as uint64 with an overflow flag"
}
if (-not $valBody253.Contains('vb6_ErrRaiseNumber(6);')) {
    $bad += "S55 a literal wider than 64 bits must raise 6 (P276 M4/M5)"
}
if (-not $valBody253.Contains('return (double)(int32_t)(uint32_t)v;')) {
    $bad += "S55 the literal must wrap mod 2^32 as a signed 32-bit value (P274 A6, P276 M1..M3)"
}
if (-not $valBody253.Contains("if (c == 'D' || c == 'd') c = 'E';")) {
    $bad += "S55 the D exponent must parse like E (P274 B1/B2)"
}
$type253 = [IO.File]::ReadAllText((Join-Path $root 'src\backend\cgen_util_type.cpp'))
if (-not $type253.Contains('literalKind == LiteralKind::Null')) {
    $bad += "S55 the null family must accept the Null literal argument (P274 T1..T6)"
}
if (-not $type253.Contains('nullFamilyVExitCName(inner)')) {
    $bad += "S55 the null family must accept a nested V-exit call (P276 M7)"
}
$scan253 = [IO.File]::ReadAllText((Join-Path $root 'src\backend\cgen_util_scan.cpp'))
if (-not $scan253.Contains('"val",')) { $bad += "S55 Val must sit in the Variant-store raise set" }
if (@([regex]::Matches($runnerText, 'b276_val_text\\B276Res\.vbp')).Count -ne 2) { $bad += "S55 b276 is not run on both arches" }# ---- S56: 比较站的 Null 传播吃「Variant 调用结果」那一形 (账 §11.254) ----
$com254 = [IO.File]::ReadAllText((Join-Path $root 'src\rtl\core\vb6rtl\vb6rtl_com.c'))
foreach ($sig254 in @('vb6_VARIANT vb6_VCmpNullVVal(vb6_VARIANT a, int32_t cond)',
                      'vb6_VARIANT vb6_VCmpNullVSlotVal(vb6_VARIANT* a, vb6_VARIANT b, int32_t cond)',
                      'vb6_VARIANT vb6_VCmpNullVVal2(vb6_VARIANT a, vb6_VARIANT b, int32_t cond)')) {
    if (-not $com254.Contains($sig254)) { $bad += ("S56 缺出口: " + $sig254) }
}
if (-not $com254.Contains('static int32_t vcmpTakeNull254(vb6_VARIANT* v)')) {
    $bad += "S56 按值交进来的那一枚必须由 vcmpTakeNull254 接管（不 Clear 就每比一次漏一条串）"
}
$hdr254 = [IO.File]::ReadAllText((Join-Path $root 'src\rtl\core\vb6rtl\vb6rtl_variant.h'))
foreach ($nm254 in @('vb6_VCmpNullVVal(', 'vb6_VCmpNullVSlotVal(', 'vb6_VCmpNullVVal2(')) {
    if (-not $hdr254.Contains($nm254)) { $bad += ("S56 头里缺声明: " + $nm254) }
}
$ctrl254 = [IO.File]::ReadAllText((Join-Path $root 'src\backend\cgen_util_ctrl.cpp'))
if (-not $ctrl254.Contains('static void collectByValVExits254')) {
    $bad += "S56 发码侧缺 collectByValVExits254（V 出口那一族没有按值通道）"
}
foreach ($ex254 in @('"vb6_TrimV("', '"vb6_UCaseV("', '"vb6_LenV("', '"vb6_LenBV("', '"vb6_VariantNull()"')) {
    if (-not $ctrl254.Contains($ex254)) { $bad += ("S56 按值出口名单里缺: " + $ex254) }
}
if (-not $ctrl254.Contains('vb6_VCmpNullVSlotVal(')) {
    $bad += "S56 槽 + 值那一形没接（`(x = Trim(Null))` 会退回只问槽）"
}
if (-not $ctrl254.Contains('const char prev = s[b - 1];')) {
    $bad += "S56 第二枚槽的抽取要认 `, &y` 那一形（旧写法只找 `(&`）"
}
foreach ($idem254 in @('vb6_VCmpNullVVal(', 'vb6_VCmpNullVSlotVal(', 'vb6_VCmpNullVVal2(')) {
    if (-not $ctrl254.Contains('cExpr.find("' + $idem254 + '")')) {
        $bad += ("S56 幂等判据没盖住: " + $idem254)
    }
}
if (@([regex]::Matches($runnerText, 'b277_cmp_null_call\\B277Res\.vbp')).Count -ne 2) { $bad += "S56 b277 is not run on both arches" }
# ---- S57: Null 进「标量目标 / 条件位」那一族 (账 §11.255) ----
$conv255 = [IO.File]::ReadAllText((Join-Path $root 'src\rtl\core\vb6rtl\vb6rtl_conv.c'))
foreach ($sig255 in @('void vb6_Cur_AssignFromVariant(double* target, vb6_VARIANT src)',
                      'double vb6_CurFromVariantV(vb6_VARIANT v)')) {
    if (-not $conv255.Contains($sig255)) { $bad += ("S57 缺出口: " + $sig255) }
}
if (-not $conv255.Contains('vb6_CurFromVariantV')) {
    $bad += "S57 Currency 赋值站的值位形没有严格入口"
}
$bh255 = [IO.File]::ReadAllText((Join-Path $root 'src\rtl\core\vb6rtl\vb6rtl_builtin.h'))
foreach ($nm255 in @('vb6_Cur_AssignFromVariant(', 'vb6_CurFromVariantV(')) {
    if (-not $bh255.Contains($nm255)) { $bad += ("S57 头里缺声明: " + $nm255) }
}
$ctrl255 = [IO.File]::ReadAllText((Join-Path $root 'src\backend\cgen_util_ctrl.cpp'))
if (-not $ctrl255.Contains('std::string CCodeGen::nullGuardBoxV255')) {
    $bad += "S57 发码侧缺装箱入口 nullGuardBoxV255"
}
foreach ($g255 in @('vb6_VCmpNullV', 'vb6_VarLogicNullV', '"vb6_VariantNull()"')) {
    if (-not $ctrl255.Contains($g255)) { $bad += ("S57 装箱入口没盖住: " + $g255) }
}
if (-not $ctrl255.Contains('vb6_BSTR_AssignFromVariant(&')) {
    $bad += "S57 String 目标那一站没接严格出口（S3/S4 会折成 True）"
}
$type255 = [IO.File]::ReadAllText((Join-Path $root 'src\backend\cgen_util_type.cpp'))
if (-not $type255.Contains('nullGuardBoxV255(cond, cExpr)')) {
    $bad += "S57 条件位没用装箱入口（If/Do While 会把 Null 当真）"
}
if (-not $type255.Contains('vb6_VariantToBool(')) {
    $bad += "S57 条件位缺 vb6_VariantToBool 出口"
}
if (-not $type255.Contains('currencyAssignWrap(Expr* target, const std::string& cValue,')) {
    $bad += "S57 currencyAssignWrap 少了右值那一问"
}
$help255 = [IO.File]::ReadAllText((Join-Path $root 'src\backend\detail\util\cgen_helpers.inc'))
if (-not $help255.Contains('const Expr* rhs = nullptr') -or
    -not $help255.Contains('std::string nullGuardBoxV255(')) {
    $bad += "S57 类声明里缺装箱入口 / 右值形参"
}
$sem255 = [IO.File]::ReadAllText((Join-Path $root 'src\backend\detail\stmt\cgen_assign_value_sem.inc'))
foreach ($k255 in @('_null255_', 'vb6_Cur_AssignFromVariant(&', 'vb6_Bool_AssignFromVariant(&',
                    'vb6_Dbl_AssignFromVariant(&', 'vb6_BSTR_AssignFromVariant(&')) {
    if (-not $sem255.Contains($k255)) { $bad += ("S57 标量赋值站缺: " + $k255) }
}
if (@([regex]::Matches($runnerText, 'b278_null_scalar\\B278Res\.vbp')).Count -ne 2) { $bad += "S57 b278 is not run on both arches" }
# ---- S58: Null 操作数闸 —— Null 只是**实参**时不许把整条比较折成 Null (账 §11.255, b268 A5) ----
# 真机读数: `If T268H1(Null) = "E94" Then` ⇒ T (比的是函数交回来的串)；旧形把它折成 Null ⇒ F。
if (-not $ctrl255.Contains('static bool nullIsOperand255(')) {
    $bad += "S58 缺「Null 是不是操作数」这道闸"
}
if (-not $ctrl255.Contains('nullIsOperand255(s, p)')) {
    $bad += "S58 装箱入口没问那道闸（Null 落在用户函数实参里会把整条比较折成 Null）"
}
foreach ($w58 in @('vb6_CStr', 'vb6_VariantFromValue', 'vb6_VarCmp')) {
    if (-not $ctrl255.Contains($w58)) { $bad += ("S58 闸里缺透明包装/比较站: " + $w58) }
}
if (@([regex]::Matches($runnerText, '"A5\|T"')).Count -lt 1) {
    $bad += "S58 b268 的 A5 读数（函数实参里的 Null 不折）没在册"
}
# ---- S59: Null 落到「分支选择」的两处消费者 (账 §11.256, 第二百七十四刀) ----
# 真机: Select Case 的三形 Null 主轴**全落 Case Else**；IIf 的条件是 Null/Variant ⇒ 当假。
# 两处都只问既有入口（§11.255 的装箱 / 条件位），不另立判据。
$iif256 = [IO.File]::ReadAllText((Join-Path $root 'src\backend\detail\expr\cgen_expr_call_builtin_pre.inc'))
foreach ($k59 in @('nullGuardBoxV255(node.positional[0].get(), cond)', 'conditionTruthExpr(cond, node.positional[0].get())')) {
    if (-not $iif256.Contains($k59)) { $bad += ("S59 IIf 条件位没问既有入口: " + $k59) }
}
if ($iif256.Contains('cond = "((" + cond + ") != 0)";') -and
    -not $iif256.Contains('(condTruth == cond)')) {
    $bad += "S59 IIf 条件位又回到裸 `!= 0`（Variant 条件是 C2088）"
}
$sel256 = [IO.File]::ReadAllText((Join-Path $root 'src\backend\stmt\cgen_select.cpp'))
foreach ($k59b in @('nullGuardBoxV255(node.testExpr.get(), testVar)', 'nilLabel256',
                    'if (!subjBox256.empty() || nilLabel256) return "vb6_VarCmp";')) {
    if (-not $sel256.Contains($k59b)) { $bad += ("S59 Select Case 没接: " + $k59b) }
}
if (-not $sel256.Contains('initExpr = subjBox256;')) {
    $bad += "S59 Select Case 主语没换成装箱那一枚（Null 会被折成标量再比）"
}
if (@([regex]::Matches($runnerText, 'b279_null_branch\\B279Res\.vbp')).Count -ne 2) {
    $bad += "S59 b279 is not run on both arches"
}
foreach ($n59 in @('"A1\|E\|0"', '"H1\|2\|0"', '"H6\|NULL\|0"')) {
    if (-not $runnerText.Contains($n59.Replace('\|','|'))) { $bad += ("S59 b279 的这格没在册: " + $n59) }
}
# ---- S60: 三值逻辑 + `Case Null` 的 94 + IIf 的子类型 (账 §11.257, 第二百七十五刀) ----
# 真机 (.temp/k257p 的 P287/P288): Or 有真则真 / And 有假则假 / Xor 任一 Null 即 Null /
# Not Null = Null；**定型**主语 + `Case Null` ⇒ 进该支且 Err=94；主语是 Null 或 Variant
# ⇒ Case Else、Err=0；IIf 交回**被选中那一支自己的子类型**（Boolean 不许压成 -1）。
$rtlVar257 = [IO.File]::ReadAllText((Join-Path $root 'src\rtl\core\vb6rtl\vb6rtl_variant.h'))
$rtlCom257 = [IO.File]::ReadAllText((Join-Path $root 'src\rtl\core\vb6rtl\vb6rtl_com.c'))
if (-not $rtlVar257.Contains('vb6_VarLogicNullVB(')) { $bad += "S60 三值逻辑的按值入口没在 RTL 头部声明" }
if (-not $rtlCom257.Contains('vb6_VARIANT vb6_VarLogicNullVB(')) { $bad += "S60 按值入口没实现" }
$vbBody257 = ''
$si257 = $rtlCom257.IndexOf('vb6_VARIANT vb6_VarLogicNullVB(')
if ($si257 -ge 0) {
    $ei257 = $rtlCom257.IndexOf('/* Fix 084f', $si257)
    if ($ei257 -gt $si257) { $vbBody257 = $rtlCom257.Substring($si257, $ei257 - $si257) }
}
if ($vbBody257 -ne '' -and -not $vbBody257.Contains('return vb6_VarLogicNullV(op, &a, &b, 0, 3, 0);')) {
    $bad += "S60 Null 那一半没派回同表的指针形（真值表不许有第二份）"
}
if ($vbBody257 -match 'VariantClear|VariantRelease') {
    $bad += "S60 按值入口动手清了实参（调用方交进来的可能是槽的浅拷贝）"
}
$ctrl257 = [IO.File]::ReadAllText((Join-Path $root 'src\backend\cgen_util_ctrl.cpp'))
foreach ($k60a in @('vb6_VarLogicNullVB(', 'isNumText257',
                    'nullGuardBoxV255(be257.left.get(), left)', 'nullGuardBoxV255(be257.right.get(), right)')) {
    if (-not $ctrl257.Contains($k60a)) { $bad += ("S60 逻辑站没接按值侧: " + $k60a) }
}
$expr257 = [IO.File]::ReadAllText((Join-Path $root 'src\backend\expr\cgen_expr.cpp'))
if (-not $expr257.Contains('vb6_VarNotV(')) { $bad += "S60 `Not <Null 能力操作数>` 没走 Variant 的 Not" }
if (-not $expr257.Contains('nullGuardBoxV255(node.operand.get(), operand)')) {
    $bad += "S60 `Not` 那一支没问 §11.255 的装箱入口"
}
$sel257 = [IO.File]::ReadAllText((Join-Path $root 'src\backend\stmt\cgen_select.cpp'))
foreach ($k60b in @('vb6_ErrRaiseNumber(94)', 'clauseNullRaise257',
                    'testType != Vb6Type::Variant && !isNilV257(node.testExpr.get())')) {
    if (-not $sel257.Contains($k60b)) { $bad += ("S60 `Case Null` 没接: " + $k60b) }
}
if (@([regex]::Matches($sel257, 'vb6_ErrRaiseNumber\(94\)')).Count -ne 2) {
    $bad += "S60 94 不在两条承载链的各一处（多一处就多一档口径）"
}
$iif257 = [IO.File]::ReadAllText((Join-Path $root 'src\backend\detail\expr\cgen_expr_call_builtin_pre.inc'))
if (-not $iif257.Contains('iifBoolAny')) { $bad += "S60 IIf 的 Boolean 子类型档没接" }
$inc257 = [IO.File]::ReadAllText((Join-Path $root 'src\backend\detail\expr\cgen_variant_slot_prefixes.inc'))
if (-not $inc257.Contains('vb6_VarLogicNullVB(')) { $bad += "S60 派生前缀表没重跑（gen_variant_slot_prefixes.ps1）" }
if (@([regex]::Matches($runnerText, 'b280_three_value_logic\\B280Res\.vbp')).Count -ne 2) {
    $bad += "S60 b280 is not run on both arches"
}
foreach ($n60 in @('"A4|N|94"', '"G7|NULL|0"', '"R6|hit|94"', '"T8|True|0"', '"R5|E|0"')) {
    if (-not $runnerText.Contains($n60)) { $bad += ("S60 b280 的这格没在册: " + $n60) }
}
# ---- S61: Null 标签的 Is/区间两形 (账 §11.258, 第二百七十六刀) ----
# 真机 (.temp/k258p 的 P289/P290): `Case Is = Null` / `Case Is <> Null` / `Case Is >= Null` /
# `Case 0 To Null` / `Case Null To 5` 在**定型**主语上都是「进该支且 Err=94」；
# 主语是 Null 或 Variant 时仍一动不动（C7/C9 的 `E/0`）；先命中的支获胜（D5 取 `Case 2`）。
$sel258 = [IO.File]::ReadAllText((Join-Path $root 'src\backend\stmt\cgen_select.cpp'))
foreach ($k61 in @('nilSide258', 'nilSide258b', 'isNilV257(cv.toValue.get())')) {
    if (-not $sel258.Contains($k61)) { $bad += ("S61 Null 标签的 Is/区间两形没接: " + $k61) }
}
if ($sel258.Contains('isNilV257(cv.value.get()) && !cv.isIsClause')) {
    $bad += "S61 标签判据又退回「只认裸 Case Null」"
}
if (@([regex]::Matches($sel258, 'vb6_ErrRaiseNumber\(94\)')).Count -ne 2) {
    $bad += "S61 94 仍只许两条承载链各一处"
}
if (@([regex]::Matches($runnerText, 'b281_null_is_label\\B281Res\.vbp')).Count -ne 2) {
    $bad += "S61 b281 is not run on both arches"
}
foreach ($n61 in @('"C5|is|94"', '"C7|E|0"', '"D2|hit|94"', '"D3|hit|94"', '"D5|2|0"')) {
    if (-not $runnerText.Contains($n61)) { $bad += ("S61 b281 的这格没在册: " + $n61) }
}
# ---- S62: Null 进字符串函数族 (账 §11.259, 第二百七十七刀) ----
# 真机 (.temp/k259p 的 P291/P292/P294): 「Null 进 Null 出」那一派 = Len / Left / Right / Mid
#   (L1..M4 全是 Null、Err 0)；起点位仍是数值档 ⇒ Mid(Null, Null) = 94 (M3)；
#   「94 那一派」= Replace / InStrRev / Chr / AscW / CStr / Split (P1/V1/C1/A1/S1/SP1)。
$hdr259 = [IO.File]::ReadAllText((Join-Path $root 'src\rtl\core\vb6rtl\vb6rtl_builtin.h'))
$str259 = [IO.File]::ReadAllText((Join-Path $root 'src\rtl\core\vb6rtl\vb6rtl_string.c'))
foreach ($k62a in @('vb6_VARIANT vb6_LeftV(vb6_VARIANT s, int32_t n);',
                    'vb6_VARIANT vb6_RightV(vb6_VARIANT s, int32_t n);',
                    'vb6_VARIANT vb6_MidV(vb6_VARIANT s, int32_t start, int32_t len);')) {
    if (-not $hdr259.Contains($k62a)) { $bad += ("S62 取子串变体位没声明: " + $k62a) }
}
foreach ($k62b in @('vb6_VARIANT vb6_LeftV(vb6_VARIANT s, int32_t n) {',
                    'vb6_VARIANT vb6_RightV(vb6_VARIANT s, int32_t n) {',
                    'vb6_VARIANT vb6_MidV(vb6_VARIANT s, int32_t start, int32_t len) {')) {
    if (-not $str259.Contains($k62b)) { $bad += ("S62 取子串变体位没实现: " + $k62b) }
}
# 三枚的身子都得先审 Null（Null 原样交出、Err 0）—— 口径与 Trim 家族同一条
foreach ($k62c in @('vb6_LeftV', 'vb6_RightV', 'vb6_MidV')) {
    $si = $str259.IndexOf('vb6_VARIANT ' + $k62c + '(')
    if ($si -lt 0) { continue }
    $body = $str259.Substring($si, [Math]::Min(320, $str259.Length - $si))
    if (-not $body.Contains('if (s.vt == vb6_vtNull) return vb6_VariantNull();')) {
        $bad += ('S62 ' + $k62c + ' 没先审 Null')
    }
}
$ty259 = [IO.File]::ReadAllText((Join-Path $root 'src\backend\cgen_util_type.cpp'))
foreach ($k62d in @('{"left",  "vb6_LeftV"}', '{"right", "vb6_RightV"}', '{"mid",   "vb6_MidV"}',
                    'const bool multi259', 'call.positional.size() < 2')) {
    if (-not $ty259.Contains($k62d)) { $bad += ("S62 变体位 oracle 没接: " + $k62d) }
}
$argv259 = [IO.File]::ReadAllText((Join-Path $root 'src\backend\detail\expr\cgen_expr_call_arg_variant.inc'))
if (-not $argv259.Contains('const std::string vexit72 = (i == 0) ? nullFamilyVExitCName(node)')) {
    $bad += 'S62 变体位只在串那一位认（其余位照旧折数值，否则 Mid(Null,2) 会把 2 装箱成 Variant）'
}
$fix259 = [IO.File]::ReadAllText((Join-Path $root 'src\backend\detail\expr\cgen_expr_call_builtin_fixup.inc'))
if (-not $fix259.Contains('{ "vb6_MidV",')) {
    $bad += 'S62 vb6_MidV 没并进「省略 length」那张表（会发成 2 实参进 3 形参 = C2198）'
}
if (-not $fix259.Contains('{ "vb6_StrCompV",        kOD_StrComp,')) {
    $bad += 'S63 vb6_StrCompV 没并进「省略 compare」那张表（会发成 2 实参进 3 形参 = C2198）'
}
$pre259 = [IO.File]::ReadAllText((Join-Path $root 'src\backend\detail\expr\cgen_expr_call_builtin_pre.inc'))
if (-not $pre259.Contains('lit44.literalKind != LiteralKind::Null')) {
    $bad += 'S62 Len(Null) 又变回「数值字面量没有存储宽度」的硬报错'
}
$inc259 = [IO.File]::ReadAllText((Join-Path $root 'src\backend\detail\expr\cgen_variant_slot_prefixes.inc'))
foreach ($k62e in @('vb6_LeftV(', 'vb6_MidV(', 'vb6_RightV(')) {
    if (-not $inc259.Contains($k62e)) { $bad += ("S62 派生前缀表没重跑: " + $k62e) }
}
if (@([regex]::Matches($runnerText, 'b282_null_str_family\\B282Res\.vbp')).Count -ne 2) {
    $bad += 'S62 b282 is not run on both arches'
}
foreach ($n62 in @('"L1|N|0"', '"M1|N|0"', '"M3|E|94"', '"P1|E|94"', '"SP1|err=94|isarr=False"')) {
    if (-not $runnerText.Contains($n62)) { $bad += ("S62 b282 的这格没在册: " + $n62) }
}
# ---- S63: Str/StrComp 首参 Null 字面量 (账 §11.260) ----
# 真机 P291 E16 / P292 F9：两格都是 Null、Err 0；P292 F13 的 StrReverse(Null)
# 实测是 Empty/94，不许并进甲派。本刀只认字面量；变体槽与 StrComp 第二参 Null 仍走原路。
$hdr260 = [IO.File]::ReadAllText((Join-Path $root 'src\rtl\core\vb6rtl\vb6rtl_builtin.h'))
$str260 = [IO.File]::ReadAllText((Join-Path $root 'src\rtl\core\vb6rtl\vb6rtl_string.c'))
foreach ($k63a in @('vb6_VARIANT vb6_StrV(vb6_VARIANT n);',
                    'vb6_VARIANT vb6_StrCompV(vb6_VARIANT s1, BSTR s2, int32_t compare);')) {
    if (-not $hdr260.Contains($k63a)) { $bad += ("S63 变体位没声明: " + $k63a) }
}
foreach ($k63b in @('vb6_StrV', 'vb6_StrCompV')) {
    $si = $str260.IndexOf('vb6_VARIANT ' + $k63b + '(')
    if ($si -lt 0) { $bad += ("S63 变体位没实现: " + $k63b); continue }
    $body = $str260.Substring($si, [Math]::Min(260, $str260.Length - $si))
    if (-not $body.Contains('if (')) { $bad += ('S63 ' + $k63b + ' 没先审 Null') }
    if (-not $body.Contains('vb6_vtNull) return vb6_VariantNull();')) {
        $bad += ('S63 ' + $k63b + ' 的 Null 没原样交出')
    }
}
foreach ($k63c in @('{"str",   "vb6_StrV"}', '{"strcomp", "vb6_StrCompV"}',
                    'const bool str260', 'call.positional[0]->kind != ASTNodeKind::LiteralExpr')) {
    if (-not $ty259.Contains($k63c)) { $bad += ("S63 oracle 没接或没缩到字面量: " + $k63c) }
}
if ($ty259.Contains('vb6_StrReverseV')) {
    $bad += 'S63 StrReverse(Null) 真机是 Empty/94（P292 F13），不许给它挂 Null 传播出口'
}
if (-not $argv259.Contains('const std::string vexitNumeric = (i == 0) ? nullFamilyVExitCName(node)')) {
    $bad += 'S63 Str 的数值形参没保留整只槽并改道'
}
$inc260 = [IO.File]::ReadAllText((Join-Path $root 'src\backend\detail\expr\cgen_variant_slot_prefixes.inc'))
foreach ($k63d in @('vb6_StrV(', 'vb6_StrCompV(')) {
    if (-not $inc260.Contains($k63d)) { $bad += ("S63 派生前缀表没重跑: " + $k63d) }
}
if ($inc260.Contains('vb6_StrReverseV(')) { $bad += 'S63 派生前缀表仍含 StrReverseV' }
if (@([regex]::Matches($runnerText, 'b283_null_str_conv\\B283Res\.vbp')).Count -ne 2) {
    $bad += 'S63 b283 is not run on both arches'
}
foreach ($n63 in @('"N1|N|0"', '"N2|E|94"', '"N3|N|0"', '"G1|String: 5|0"', '"R3=[SENT]/94"')) {
    if (-not $runnerText.Contains($n63)) { $bad += ("S63 b283/b276 的这格没在册: " + $n63) }
}
# ---- S64: InStr 两枚字符串位的 Null 传播 (账 §11.261) ----
# 真机 P295/P296/P297：字符串位 Null => Null/0；start/compare Null 仍 94；
# 窄 Long 目标 94 且不动，条件 False，比较/算术/Len 继续传播 Null。
$hdr261 = [IO.File]::ReadAllText((Join-Path $root 'src\rtl\core\vb6rtl\vb6rtl_builtin.h'))
$str261 = [IO.File]::ReadAllText((Join-Path $root 'src\rtl\core\vb6rtl\vb6rtl_string.c'))
if (-not $hdr261.Contains('vb6_VARIANT vb6_InStrV(int32_t start, vb6_VARIANT haystack, vb6_VARIANT needle, int32_t compare);')) {
    $bad += 'S64 vb6_InStrV 没声明成四参 Variant 出口'
}
$si261 = $str261.IndexOf('vb6_VARIANT vb6_InStrV(')
if ($si261 -lt 0) {
    $bad += 'S64 vb6_InStrV 没实现'
} else {
    $body261 = $str261.Substring($si261, [Math]::Min(520, $str261.Length - $si261))
    foreach ($k261a in @('haystack.vt == vb6_vtNull || needle.vt == vb6_vtNull',
                         'return vb6_VariantNull();', 'vb6_CStrStrict(haystack)',
                         'vb6_CStrStrict(needle)', 'vb6_InStrC(start, h, n, compare)',
                         'vb6_BSTR_Free(h);', 'vb6_BSTR_Free(n);', 'return vb6_VariantLong(r);')) {
        if (-not $body261.Contains($k261a)) { $bad += ("S64 RTL 少这一笔: " + $k261a) }
    }
}
foreach ($k261b in @('{"instr", "vb6_InStrV"}', 'builtinNoParamTableDispatchSlot(',
                     'auto carriesNull', 'call.positional[needle - 1].get()',
                     'call.positional[needle].get()')) {
    if (-not $ty259.Contains($k261b)) { $bad += ("S64 oracle 没按字符串位收口: " + $k261b) }
}
$call261 = [IO.File]::ReadAllText((Join-Path $root 'src\backend\expr\cgen_expr_call.cpp'))
if (-not $call261.Contains('const std::string instrVExit = nullFamilyVExitCName(node);')) {
    $bad += 'S64 发码站没在折参前改到 InStrV'
}
foreach ($k261c in @('if (callee == "vb6_InStrV" && rtParamType == "vb6_VARIANT")',
                     'i + 1 == needle', 'boxToVariant(node.positional[i].get(), argVal)')) {
    if (-not $argv259.Contains($k261c)) { $bad += ("S64 字符串位没整槽装箱: " + $k261c) }
}
# §11.263: 缺省 start/compare 仍按 VB 位号拼，但拼在 **argList** 上而不是重建
# args[0..2] —— 重建会把 §B164 落在 argList 上的 `_own_N` 提名抹掉（needle 的现造串
# 就没人 free 了）。三条真子串各钉一段：两参形补 "1, "、三参形补 cmpDefault、
# Start 位统一过 instrStartWrap。
foreach ($k261d in @('if (callee == "vb6_InStrV")',
                     'argList = "1, " + argList + ", " + cmpDefault;',
                     'argList = instrStartWrap(argList + ", " + cmpDefault);')) {
    if (-not $fix259.Contains($k261d)) { $bad += ("S64 缺省 start/compare 没按 VB 位号拼: " + $k261d) }
}
if ($fix259.Contains('args[0] + ", " + args[1] + ", " + args[2] + ", " + cmpDefault')) {
    $bad += 'S64 又回到按 args[] 重建实参 —— 那会抹掉 §B164 的 _own_N 提名'
}
if (-not $inc260.Contains('vb6_InStrV(')) { $bad += 'S64 派生前缀表没重跑' }
if (@([regex]::Matches($runnerText, 'b284_instr_null\\B284Res\.vbp')).Count -ne 2) {
    $bad += 'S64 b284 is not run on both arches'
}
foreach ($n261 in @('"N1|N|0"', '"S1|N|0"', '"C1|99|94"', '"X1|E|94"', '"G1|Long:2|0"')) {
    if (-not $runnerText.Contains($n261)) { $bad += ("S64 b284 的这格没在册: " + $n261) }
}
if ($bad.Count -ne 0) {    foreach ($b in $bad) { Write-Host ("FAIL " + $b) -ForegroundColor Red }
    exit 1
}
Write-Host "PASS float_to_int_round (S1 one helper, S2 one round() in vb6_RoundHalfEven, S3 CLng/CInt same source, S4 four float-ish types gated, S5 two emission paths, S6 census clean, S7 one target-type answer, S8 no identifier-only gate, S9 Round banker + 0..22, S10 Hex/Oct narrow through CLng at the call site, S11 Hex/Oct width follows the carrier, S12 Sgn gate is the strict extract, S13 whole-array Hex/Oct is error 13, S14 Abs/Int/Fix strict on every non-Variant face, S15 Variant store aborts the whole statement on any raise, S16 CStr of a whole Variant slot is the strict extract on every consumer face, S17 Hex/Oct text carrier goes through the strict parse, S18 Err.Source is the project name on every runtime raise, S19 Err.Source/Err.Description assignment face, S20 Err.HelpFile/HelpContext + five-argument Raise, S21 Hex/Oct 64-bit carrier rung, S22 Hex/Oct pointer-width rung, S23 Err default-description table, S24 Error(n) function face, S25 vbNullString null-pointer fidelity, S26 the & operator against Null/Empty, S27 the + operator against Null/Empty, S28 the + operator between a string and a number, S29 Null in & over array elements and UDT/With members, S30 On Error GoTo 0 clears Err and keeps its resume point, S31 the Mid statement edges, S32 the Mid statement remaining edges, S33 the fixed-length string assignment paths and their grid, S34 the string comparison byte length, S35 the text-mode NUL stripping, S36 the search face against embedded NUL, S37 the Like/Is comparison tier, S38 the text-mode search keeping NULs, S39 Replace copying by length, S40 the Like star backtracking by length, S41 Is in the comparison tier, S42 the ] member identity in Like groups, S43 the T1 fixture needle sync, S44 the Like pattern errors and the zero-width empty group, S45 the literal ? * # inside Like groups, S46 the Split limit and empty-delimiter rules, S47 the error-frame statement guard, S48 the Join/Filter source, delimiter and element tiers, S49 the Replace suffix and omitted defaults, S50 the Replace invalid-argument abort, S51 the On Error GoTo -1 teardown and the Resume error 20, S52 the non-ASCII text folding on the search, case and Like faces, S53 the Join/Filter element-type gates and the unallocated-array face, S54 the substring/search argument edges and their statement abort, S55 the Val integer-literal tiers, the D exponent and the Trim-family Null propagation, S56 the comparison-station Null propagation for by-value Variant call results, S57 Null into scalar targets and condition positions, S58 the Null-as-argument gate on comparison stations, S59 Null into IIf conditions and Select Case subjects/labels, S60 the three-valued logic table, the `Case Null` error 94 and the IIf selected-branch subtype, S61 the Null label on the Is/range faces, S62 the Null-in/Null-out string family and its 94 wing, S63 the Str/StrComp Null-literal variant exits and the StrReverse/94 regression, S64 the InStr string-slot Null propagation and numeric start/compare guard)"
