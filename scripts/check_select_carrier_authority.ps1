# check_select_carrier_authority.ps1 - 账 #305 第311/319刀的结构性哨兵（只扫编译器源码 + runner，不起 cl）
#
# 起因：Select Case 的主语静态答 Variant 时，承载档从前**只问 inferExprType 一档** ——
# 答 Variant 就落 int32_t 档 + vb6_VariantToLong 解包，而 Case 标签是串档时那一路发成
# int32_t 与 vb6_BSTR_FromStr 返回的指针相比（C 模式只警告），于是每一档都假、恒落 Case Else。
# 靶子 = ComCtlsDemo 工具栏 Select Case Button.Tag（TbrButton.cls 的 Property Get Tag() As Variant）：
# 点 "Show ListBoxW1" 该让 SysListView32 隐身、ListBox 上位，改前只弹一句 "clicked button 5"。
#
# 现在的口径 = 「主语是槽」这一问保留原样（两档：文本问句 + 按名表），但**承载档**多两条由
# Case 标签回答的岔口，而这一问只许有一位主人 selectCaseLabelClass（三类答案：
# AllString 走串承载 / Mixed 走整枚槽 + 逐项 VarCmp / NoString 维持原行为）。
#
# 规则（改坏了会红，不是装饰）：
#   R1  主人三位一体：定义恰 1 处、伞内声明恰 1 处（**行首**的声明，被注释掉就不算）、
#       调用恰 1 处；全 src 裸名合计恰 3 处（长出第四处 = 有人另抄了一份标签问句）
#   R2  翻串档那一发的形状：isStringSelect 被改写的语句恰 1 处，且它所属的 if 同时问
#       Vb6Type::Variant 与主人的 AllString 档 —— 两条问句缺一条就不许翻档
#   R3  解包出口：VariantToLong / VariantToDouble 各 2、VariantToString 各 1
#       —— 第一条是**主语**解包；第二条是第378格新增的**标签侧**折叠（定型主语上的
#       `Case IIf(...)`，IIf 两支档不一致时发出变体箱，不折叠就是 int32_t 与 struct
#       相比的 C2088）。串主语那条链不走标签折叠，所以 VariantToString 仍恰 1。
#       数目锁的是「每种解包只许这两处」：再长出第三处 = 又有人另开一本账。
#       数的是**发码那一形**（引号起头的 `"vb6_VariantToXxx("`），不是名字在文件里出现几次
#       —— 三条解包各有一条注释也提它，按裸名数会得到 2（首轮实测），而那红是数法错、不是病灶。
#   R4  主人自己两形都问：标签本体与 To 范围的终止端各 >=1；体内不许出现 isIsClause
#       （Case Is 的右操作数就是标签，共用同一问；分档 = 两份答案）；对 clause->values
#       的内圈循环恰 1 条，且体内不许有 break/continue —— 这位主人的答案是**全部**标签，
#       提前退出 = 只扫了一部分就敢说"全是串"（N11 负控实测漏过第一轮）
#   R5  判据面：CI-vartag / CI-mixtag（第319刀已翻成 str/num）/ CI-mixrng / CI-mixis
#       各恰 1 处，吃 $ciNeedles 的 Add-BasTest 恰 2 台（x64 + x86；只登记一台 = 覆盖面少一半），
#       而本哨兵自己的 Test-SelectCarrierAuthority 在 runner 恰 1 个调用点
#       （只有定义没调用 = 这一格门永远不跑）
#   R6  混合档那一支（第319刀）：承载档的临时量类型恰 1 处写 vb6_VARIANT；标签装箱只许走
#       wrapVariantValue 那一次调用（文件里不许另开打包器：quoted 的 VariantLong/VariantString/
#       VariantDouble 各 0）；四条比较出口（VarCmpEq/Ge/Le + 动态 "vb6_VarCmp"+ 与
#       VariantToBool）各 1；第二百九十刀 (§11.272) 把承载档改成「主语静态类型是 Variant
#       ⇒ 一律整枚承载」—— 真机 P314 实测：Variant 主语运行期为 Null 时，定型标签
#       （1 / Is > 1 / 1 To 5 / 1,2）一个都不命中、直接 Case Else 且 **Err=0**，旧的
#       `int32_t t = vb6_VariantToLong(x)` 会先抛 94；于是决策那一句从「问主人的 Mixed 档」
#       换成 `|| testType == Vb6Type::Variant)` 恰 1 处，而 wantVariantCarrier 三处
#       （声明 + resolveComValue 那条岔口 + isVariantSelect 那道闸）—— 少一处 = 某一半没接上。
#
# 用法: powershell -File scripts\check_select_carrier_authority.ps1 [-Root <alt tree>]   (PASS = exit 0)

param([string]$Root = "")

$ErrorActionPreference = "Stop"
if ([string]::IsNullOrWhiteSpace($Root)) { $Root = Split-Path -Parent $PSScriptRoot }
$root = $Root
$selectRel = 'src\backend\stmt\cgen_select.cpp'
$helpersRel = 'src\backend\detail\util\cgen_helpers.inc'
$runnerRel = 'tests\run_tests.ps1'

function ReadSrc([string]$rel) {
    $p = Join-Path $root $rel
    if (-not (Test-Path -LiteralPath $p)) { return $null }
    return [System.IO.File]::ReadAllText($p)
}

$bad = @()
$select = ReadSrc $selectRel
$helpers = ReadSrc $helpersRel
$runner = ReadSrc $runnerRel
foreach ($p in @($selectRel, $helpersRel, $runnerRel)) {
    if ($null -eq (ReadSrc $p)) { $bad += ('R0 missing file: ' + $p) }
}
if ($bad.Count -gt 0) {
    foreach ($b in $bad) { Write-Host ('FAIL ' + $b) -ForegroundColor Red }
    exit 1
}

# ---- R1: 主人的三张脸，各一处 ----
$defN = @([regex]::Matches($select, 'SelectCaseLabelClass\s+CCodeGen::selectCaseLabelClass')).Count
$declN = @([regex]::Matches($helpers, '(?m)^[ \t]*SelectCaseLabelClass\s+selectCaseLabelClass\s*\(')).Count
$callN = @([regex]::Matches($select, 'selectCaseLabelClass\(node')).Count
if ($defN -ne 1) { $bad += ('R1 definition of selectCaseLabelClass = ' + $defN + ' (want exactly 1)') }
if ($declN -ne 1) { $bad += ('R1 declaration in cgen_helpers.inc = ' + $declN + ' (want exactly 1)') }
# 第324刀起主人多一位出参（槽标签那一问），所以认**前缀**而不是认闭合括号 ——
# 钉的始终是「调用恰一处」，不是实参表的写法。
if ($callN -ne 1) { $bad += ('R1 call site selectCaseLabelClass(node… = ' + $callN + ' (want exactly 1)') }

# 全 src 树里那个裸名的合计（定义 + 声明 + 调用 = 3；第四处出现在任何文件都是另抄一份）
$srcFiles = Get-ChildItem -Path (Join-Path $root 'src') -Recurse -File -Include *.cpp,*.hpp,*.inc
$allN = 0
foreach ($f in $srcFiles) {
    $t = [System.IO.File]::ReadAllText($f.FullName)
    $allN += @([regex]::Matches($t, 'selectCaseLabelClass')).Count
}
if ($allN -ne 3) { $bad += ('R1 bare-name census across src = ' + $allN + ' (want exactly 3: def + decl + call)') }

# ---- R2: 翻串档那一发的形状 ----
$flipN = @([regex]::Matches($select, 'isStringSelect\s*=\s*true')).Count
if ($flipN -ne 1) { $bad += ('R2 the carrier flip isStringSelect = true = ' + $flipN + ' (want exactly 1)') }
# §11.195: 主语是 Date 数组元素/UDT 成员时 inferExprType 答 Variant, 这一闸必须让路 (!\)。
# §11.196: 日期内建主语也要让路 (!\)。
$guard = [regex]::Match($select, '(?s)if \(!isStringSelect && !isFloatSelect && !isDateSelect && !dateBuiltinSubj196\s*\r?\n\s*&& testType == Vb6Type::Variant\s*\r?\n\s*&& labelClass == SelectCaseLabelClass::AllString\) \{\s*\r?\n\s*isStringSelect = true;')
if (-not $guard.Success) {
    $bad += 'R2 flip is not inside the single if that asks BOTH testType == Vb6Type::Variant AND the label authority (AllString) (want that exact guard)'
}

# ---- R3: 解包出口（主语 1 + 标签侧折叠 1；串档只有主语那 1）----
$want = @{ 'vb6_VariantToLong' = 2; 'vb6_VariantToString' = 1; 'vb6_VariantToDouble' = 2 }
foreach ($fx in $want.Keys) {
    $n = @([regex]::Matches($select, '"' + [regex]::Escape($fx) + '\("')).Count
    if ($n -ne $want[$fx]) { $bad += ('R3 unwrap EXIT ' + $fx + ' (quoted emit form) in cgen_select.cpp = ' + $n + ' (want exactly ' + $want[$fx] + ')') }
}

# ---- R4: 主人自己两形都问，且不另开 Case Is 分档 ----
$bodyM = [regex]::Match($select, '(?s)CCodeGen::SelectCaseLabelClass CCodeGen::selectCaseLabelClass.*?\r?\n\}\r?\n')
if (-not $bodyM.Success) {
    $bad += 'R4 body of selectCaseLabelClass not found (the authority must stay one function)'
} else {
    $body = $bodyM.Value
    $vN = @([regex]::Matches($body, 'cv\.value')).Count
    $tN = @([regex]::Matches($body, 'cv\.toValue')).Count
    $iN = @([regex]::Matches($body, 'isIsClause')).Count
    $loopN = @([regex]::Matches($body, 'for\s*\(\s*auto&\s+cv\s*:\s*clause->values\s*\)')).Count
    $exitN = @([regex]::Matches($body, '\b(break|continue)\b')).Count
    if ($vN -lt 1) { $bad += 'R4 the authority never asks cv.value (label body)' }
    if ($tN -lt 1) { $bad += 'R4 the authority never asks cv.toValue (the Case a To b end)' }
    if ($iN -ne 0) { $bad += ('R4 the authority splits Case Is into its own arm (' + $iN + ' hits) - Is operand IS the label') }
    if ($loopN -ne 1) { $bad += ('R4 inner label loop over clause->values = ' + $loopN + ' (want exactly 1 - two loops = one of them is a partial scan)') }
    if ($exitN -ne 0) { $bad += ('R4 the authority has an early exit (break/continue = ' + $exitN + ') - it must inspect EVERY label, answer only false or true') }
}

# ---- R5: 判据面 ----
$tagN = @([regex]::Matches($runner, 'CI-vartag=bbb/bbb/aaa/else')).Count
$mixN = @([regex]::Matches($runner, 'CI-mixtag=str/num')).Count
$rngN = @([regex]::Matches($runner, 'CI-mixrng=srng/nrng/else')).Count
$isN  = @([regex]::Matches($runner, 'CI-mixis=gt100/ge5/lo')).Count
if ($tagN -ne 1) { $bad += ('R5 runner needle CI-vartag = ' + $tagN + ' (want exactly 1, inside the shared $ciNeedles)') }
if ($mixN -ne 1) { $bad += ('R5 runner needle CI-mixtag = ' + $mixN + ' (want exactly 1: the 319 knife flipped it to str/num)') }
if ($rngN -ne 1) { $bad += ('R5 runner needle CI-mixrng = ' + $rngN + ' (want exactly 1: range shape under the mixed carrier)') }
if ($isN -ne 1) { $bad += ('R5 runner needle CI-mixis = ' + $isN + ' (want exactly 1: Case Is shape under the mixed carrier)') }
$basN = @([regex]::Matches($runner, 'Add-BasTest[^\r\n]*\$ciNeedles')).Count
if ($basN -ne 2) { $bad += ('R5 Add-BasTest lines using $ciNeedles = ' + $basN + ' (want exactly 2: x64 + x86)') }
# 哨兵自己也要有调用点：只有 function 定义 = 门永远不跑这一格（check_static_sentinel_registration
# 的 R1b 会报，但那是**别的**哨兵的事；本刀欠的是「这一格在跑」这句话本身）。
$callSite = @([regex]::Matches($runner, '(?m)^\s+if \(Enter-StaticShard\) \{ Test-SelectCarrierAuthority \}\s*$')).Count
if ($callSite -ne 1) { $bad += ('R5 harness call site for Test-SelectCarrierAuthority = ' + $callSite + ' (want exactly 1)') }

# ---- R6: 混合档那一支 ----
$carrierN = @([regex]::Matches($select, 'tempType\s*=\s*"vb6_VARIANT"')).Count
$packCallN = @([regex]::Matches($select, 'wrapVariantValue\(ast, expr\)')).Count
$handPackN = 0
foreach ($fx in @('vb6_VariantLong', 'vb6_VariantString', 'vb6_VariantDouble')) {
    $handPackN += @([regex]::Matches($select, '"' + [regex]::Escape($fx) + '\("')).Count
}
# 2026-11-07: 比较出口多了一档 —— 标签是**静态类型**的字面量时主语换成标签那一档
# （vb6_VarSelCmp*，真 VB6 /make 实测），标签是 Variant 槽时仍是 vb6_VarCmp*。
# 选择只许有**一处**（cmpPrefix），四条出口（Is / 范围两端 / 精确）都从它取名。
$selN = @([regex]::Matches($select, '"vb6_VarSelCmp"')).Count
$fallN = @([regex]::Matches($select, '"vb6_VarCmp"')).Count
$prefixN = @([regex]::Matches($select, 'cmpPrefix\(')).Count
$hardN = 0
foreach ($fn in @('vb6_VarCmpEq(', 'vb6_VarCmpGe(', 'vb6_VarCmpLe(', 'vb6_VarCmpGt(')) {
    $hardN += @([regex]::Matches($select, [regex]::Escape($fn))).Count
}
$boolN = @([regex]::Matches($select, '"vb6_VariantToBool\("')).Count
$varCarN = @([regex]::Matches($select, '\(subjIsVariantSlot \|\| subjVarStorage\) && testType == Vb6Type::Variant')).Count
$wantN = @([regex]::Matches($select, 'wantVariantCarrier')).Count
if ($carrierN -ne 1) { $bad += ('R6 mixed carrier type tempType = "vb6_VARIANT" = ' + $carrierN + ' (want exactly 1)') }
if ($packCallN -ne 1) { $bad += ('R6 label packer wrapVariantValue(ast, expr) = ' + $packCallN + ' (want exactly 1: one reuse of the shared packer)') }
if ($handPackN -ne 0) { $bad += ('R6 cgen_select.cpp hand-rolls a Variant packer (quoted VariantLong/String/Double = ' + $handPackN + '; want 0 - reuse wrapVariantValue)') }
if ($hardN -ne 0) { $bad += ('R6 hard-coded binary cmp names in the carrier arm = ' + $hardN + ' (want 0: 走 cmpPrefix 那一处)') }
if ($selN -ne 1) { $bad += ('R6 "vb6_VarSelCmp" prefix literal = ' + $selN + ' (want exactly 1: typed-label arm)') }
# §11.192: 第二枚 = Date 标签那一支（A7/A8 真机读数：文本按日期静默解析、Null 不命中且不报错）。
if ($fallN -ne 3) { $bad += ('R6 "vb6_VarCmp" prefix literal = ' + $fallN + ' (want exactly 3: Variant-slot label arm + Date label arm + §11.256 Null-capable subject/label arm)') }
if ($prefixN -ne 4) { $bad += ('R6 cmpPrefix( use sites = ' + $prefixN + ' (want exactly 4: Case Is / range low / range high / exact))') }
if ($boolN -ne 1) { $bad += ('R6 quoted vb6_VariantToBool( emit = ' + $boolN + ' (want exactly 1: the bare Case Is arm)') }
if ($varCarN -ne 1) { $bad += ('R6 the carrier decision asks (subjIsVariantSlot || subjVarStorage) && testType == Vb6Type::Variant = ' + $varCarN + ' times (want exactly 1: 第二百九十刀 真 Variant 槽 + 第二百九十一刀 函数返回值/数组元素/UDT 成员三形)') }
if ($wantN -ne 3) { $bad += ('R6 wantVariantCarrier sites = ' + $wantN + ' (want exactly 3: declaration + resolveComValue branch + isVariantSelect gate)') }

# ---- R7: 第324刀（账 #606）= 标签本身就是整枚 Variant 槽那一档 ----
# 改前四条承载档（串 / 浮点 / Long 解包 / 已是槽）里前三条遇到槽标签都发**编不过的 C**
# （实测 error C2088 + C2440 × 2 形）；这一档的形状必须钉住，否则下一次折档就悄悄回来了。
$slotOutN  = @([regex]::Matches($select, 'bool\* outSlotLabel')).Count
$slotDecN  = @([regex]::Matches($helpers, 'bool\* outSlotLabel')).Count
$slotFlipN = @([regex]::Matches($select, 'if \(slotLabel\) \{ isStringSelect = false; isFloatSelect = false; \}')).Count
# §11.196: 第三个准入是日期内建主语 (|| dateBuiltinSubj196) —— 它同样走整枚槽。
$slotGateN = @([regex]::Matches($select, 'isVariantSelect0 = wantVariantCarrier[\s\S]{0,160}?slotLabel')).Count
$slotBoxN  = @([regex]::Matches($select, 'wrapVariantValue\(node\.testExpr\.get\(\), testVar\)')).Count
$slotOwnN  = @([regex]::Matches($select, 'subjectBoxOwned')).Count
if ($slotOutN -ne 1) { $bad += ('R7 outSlotLabel in the master definition = ' + $slotOutN + ' (want exactly 1)') }
if ($slotDecN -ne 1) { $bad += ('R7 outSlotLabel in the header declaration = ' + $slotDecN + ' (want exactly 1)') }
if ($slotFlipN -ne 1) { $bad += ('R7 slot-label carrier flip = ' + $slotFlipN + ' (want exactly 1; 0 = 又回到拿标量去比结构体那发 C2088)') }
if ($slotGateN -ne 1) { $bad += ('R7 isVariantSelect gate admits the slot-label arm = ' + $slotGateN + ' (want exactly 1)') }
if ($slotBoxN -ne 1) { $bad += ('R7 subject boxing goes through wrapVariantValue = ' + $slotBoxN + ' (want exactly 1; 0 或 >1 = 又开了一台装箱机)') }
if ($slotOwnN -ne 3) { $bad += ('R7 subjectBoxOwned sites = ' + $slotOwnN + ' (want exactly 3: 声明 + 问主人 + 链尾收；第二百九十一刀 的调用形走 wrapVariantValue 同一支，不另开所有权)') }

if ($bad.Count -gt 0) {
    $bad | ForEach-Object { Write-Host ('FAIL ' + $_) }
    exit 1
}
Write-Host ('PASS select_carrier_authority: def=' + $defN + ' decl=' + $declN + ' call=' + $callN +
            ' census=' + $allN + ' flip=' + $flipN + ' unwraps=Long2/Str1/Dbl2 mix=carrier1 pack1 cmp4' +
            ' slot=' + $slotFlipN + 'x' + $slotGateN + ' box=' + $slotBoxN + ' own=' + $slotOwnN)
exit 0
