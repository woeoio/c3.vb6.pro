# check_scale_call_syntax.ps1 - 账 b737 (第三十六刀) 的结构性哨兵: `Scale` 的调用语法
#
# 为什么单开这一道 (这一族的缺陷形状是「**收得太宽**」):
#   真 VB6 6.00.9782 里 `Scale` 是**保留字** (一手实测: `Public Sub Scale` ⇒ 「缺少: 标识符」),
#   它的合法调用形态只有三种 (13 支探针 + battery14, 底稿 ai/VB6_SCALE_PROBE.md §四):
#     ① 点对点形 `Scale (x1, y1)-(x2, y2)`  —— 只在**语句位** (Call 位是语法错误)
#     ② 裸写的零实参形 `Scale`            —— 复位 (`Scale()` / `Scale ()` 是语法错误)
#     ③ `Call Scale(<逗号实参表>)`        —— VB6 收它但把四个参数**丢掉** ⇒ 等价于**复位**
#   本仓以前 ①②③ 之外的几处都收 (= 比 VB6 宽松, 分叉 ①)。
#   而「宽了一点点」在源码层面看跟「刚好」一模一样: b737 收口前那一版豁免是
#   「在 `Call` 语句的被调者表达式里就放过」 ⇒ `Call Foo(Me.Scale(1,2,3,4))` 这种
#   **嵌在别人实参表里**的也放过 (真 VB6 报「缺少函数或变量」) ⇒ 又一处「比 VB6 宽松」。
#   ⇒ 判据必须是结构性的: 谁是名单的主人、判据被谁问、豁免的**两个条件**各自住在哪、
#   语法事实从 parser 到发码只走一条路。
#
# 规则 (改坏了会红, 不是装饰):
#   K1  动词名单只有**一位主人**: canvasVerbRejectsCommaArgs 定义恰好 1 处
#       (src/common/canvas_drawing.hpp), parser 里**问**恰好 1 处, 且 src/parser 里
#       `"scale"` 字面量 **0 处** (不许抄第二份名单)
#   K2  判据只有**一位主人**: checkCanvasScaleCommaArgs 声明 1 + 定义 1 + 调用点恰好 2
#       (带括号那一处 = parser_expr_postfix.cpp, 无括号那一处 = parser_stmt_assign.cpp)
#       —— 少一处 = 有一处建调用点没人问 (那一形就又是「比 VB6 宽松」)
#   K3  Call 上下文旗标 inCallStmtTarget_ 只住三份文件: parser.hpp 声明 1 /
#       parser_stmt_assign.cpp 写 2 (置真 + 置假, 都在 parseCallStmt) /
#       parser_expr_postfix.cpp 读 2 (判据本体那两问) —— 别处 0
#   K4  实参表深度 callArgDepth_: parser.hpp 声明 1 / `++` 恰好 3 / `--` 恰好 3 /
#       读 (`== 0`) 恰好 1; 那三张实参表分居 parser_expr_postfix.cpp (1) 与
#       parser_expr.cpp (2: Input$ / If 三元) —— 少一张 = 嵌在别人实参表里的 Scale
#       会被当成直接被调者放过
#   K5  AST 事实 canvasCallStmt: ast 声明 1 / parser 写 1 / backend 读 1
#       (语法事实只走一条路: parser 记 ⇒ 发码读)
#   K6  发码侧: `scale` 那一臂必须**先**问 canvasCallStmt 再问 `a.size() >= 4`
#       (复位优先于按参数设 —— 顺序反了 = 又照参数设 = 与 VB6 方向相反)
#   K7  三条诊断各恰好 1 处: 逗号实参表 / 空括号零实参形 / Call 位点对点形
#   K8  夹具与登记: 5 枚反向夹具 + 1 枚 Call 夹具在盘上; 5 枚反向的那条 Test-VbpFail
#       在 tests/run_tests.ps1 里各被登记一次 (同一行里带自己的针); Call 夹具走 Test-Vbp
#
# 用法:  pwsh -File scripts\check_scale_call_syntax.ps1
# 退出码: 0 = 全绿; 1 = 红
param(
    [string]$Root = ""
)
$ErrorActionPreference = 'Continue'
if (-not $Root) { $Root = (Split-Path -Parent $PSScriptRoot) }

$bad = @()

# 只认非注释部分 (§B108 那条负控实测过一次: 纯文本正则会把注释里的字样一起算进名单)。
function Strip-CppComments([string]$text) {
    $kept = @()
    foreach ($line in ($text -split "`r?`n")) {
        $cut = $line.IndexOf('//')
        $kept += $(if ($cut -ge 0) { $line.Substring(0, $cut) } else { $line })
    }
    return ($kept -join "`n")
}

$parserDir  = Join-Path $Root 'src\parser'
$parserFiles = @(Get-ChildItem -LiteralPath $parserDir -Recurse -File |
                 Where-Object { $_.Extension -in '.cpp', '.hpp', '.inc' })
if ($parserFiles.Count -eq 0) {
    Write-Host ("FAIL K0 missing src\parser under " + $Root)
    exit 1
}
function Get-ParserText([string]$rel) {
    $p = Join-Path $parserDir $rel
    if (-not (Test-Path -LiteralPath $p)) { return '' }
    return (Strip-CppComments ([System.IO.File]::ReadAllText($p)))
}
$parserText = @{}
foreach ($f in $parserFiles) {
    $rel = $f.FullName.Substring($parserDir.Length + 1)
    $parserText[$rel] = (Strip-CppComments ([System.IO.File]::ReadAllText($f.FullName)))
}
function Count-All([string]$pat) {
    $n = 0
    foreach ($k in $parserText.Keys) { $n += ([regex]::Matches($parserText[$k], $pat)).Count }
    return $n
}
function Count-In([string]$rel, [string]$pat) {
    if (-not $parserText.ContainsKey($rel)) { return 0 }
    return ([regex]::Matches($parserText[$rel], $pat)).Count
}

# ---- K1: 动词名单只有一位主人 ----
$tablePath = Join-Path $Root 'src\common\canvas_drawing.hpp'
if (-not (Test-Path -LiteralPath $tablePath)) {
    $bad += "K1 missing src\common\canvas_drawing.hpp (the one owner of the verb roster)"
} else {
    $tbl = Strip-CppComments ([System.IO.File]::ReadAllText($tablePath))
    $defs = ([regex]::Matches($tbl, 'inline\s+bool\s+canvasVerbRejectsCommaArgs\s*\(')).Count
    if ($defs -ne 1) {
        $bad += ("K1 canvasVerbRejectsCommaArgs defined " + $defs + " times in the table (want exactly 1)")
    }
    $asks = Count-All 'canvasVerbRejectsCommaArgs\s*\('
    # 账 b742: 值上下文判据 (parser_expr_postfix.cpp 的 MemberAccessExpr 建点) 合法地新增
    #   一处对同一张表的问 → 从"恰好1"放宽到"恰好2" (逗号形判 + 值位判), 名单主人仍只有一个
    #   (src/common/canvas_drawing.hpp), parser 里仍不许写死 "scale"。多于2 = 又起了第三处判点。
    if ($asks -ne 2) {
        $bad += ("K1 the parser asks canvasVerbRejectsCommaArgs " + $asks + " times (want exactly 2: the comma-shape judgment + the b742 value-context judgment, both via the one-owner table)")
    }
    $lit = Count-All '"scale"'
    if ($lit -ne 0) {
        $bad += ("K1 src/parser hardcodes the verb name " + $lit + " time(s) - the roster has exactly one owner " +
                 "(src/common/canvas_drawing.hpp); a second copy is a second answer")
    }
}

# ---- K2: 判据只有一位主人 + 两处建调用点 ----
$decl = Count-In 'parser.hpp' 'void\s+checkCanvasScaleCommaArgs\s*\('
$defn = Count-All 'void\s+Parser::checkCanvasScaleCommaArgs\s*\('
$calls = Count-All 'checkCanvasScaleCommaArgs\s*\('
if ($decl -ne 1) { $bad += ("K2 checkCanvasScaleCommaArgs declared " + $decl + " times (want 1)") }
if ($defn -ne 1) { $bad += ("K2 checkCanvasScaleCommaArgs defined " + $defn + " times (want 1)") }
if (($calls - $decl - $defn) -ne 2) {
    $bad += ("K2 checkCanvasScaleCommaArgs call sites = " + ($calls - $decl - $defn) +
             " (want exactly 2: the parenthesised builder + the bare builder)")
}
# 调用点 = 该文件里出现次数 **减去**它自己的定义 (定义那一处也在同一行文本里)
$c1 = (Count-In 'parser_expr_postfix.cpp' 'checkCanvasScaleCommaArgs\s*\(') - 1
$c2 = (Count-In 'stmt\parser_stmt_assign.cpp' 'checkCanvasScaleCommaArgs\s*\(')
if ($c1 -ne 1 -or $c2 -ne 1) {
    $bad += ("K2 the two builders ask the judgment " + $c1 + "/" + $c2 +
             " times (want 1/1: parser_expr_postfix.cpp + stmt/parser_stmt_assign.cpp)")
}

# ---- K3: Call 上下文旗标只住三份文件 ----
$flagFiles = @{}
foreach ($k in $parserText.Keys) {
    $n = ([regex]::Matches($parserText[$k], '\binCallStmtTarget_\b')).Count
    if ($n -gt 0) { $flagFiles[$k] = $n }
}
$wantFlag = @{ 'parser.hpp' = 1; 'stmt\parser_stmt_assign.cpp' = 2; 'parser_expr_postfix.cpp' = 2 }
foreach ($k in $flagFiles.Keys) {
    if (-not $wantFlag.ContainsKey($k)) {
        $bad += ("K3 inCallStmtTarget_ leaked into " + $k + " (" + $flagFiles[$k] + " site(s))")
    }
}
foreach ($k in $wantFlag.Keys) {
    $got = if ($flagFiles.ContainsKey($k)) { $flagFiles[$k] } else { 0 }
    if ($got -ne $wantFlag[$k]) {
        $bad += ("K3 inCallStmtTarget_ sites in " + $k + " = " + $got + " (want " + $wantFlag[$k] + ")")
    }
}

# ---- K4: 实参表深度 ----
$depthDecl = Count-In 'parser.hpp' '\bint\s+callArgDepth_\s*='
if ($depthDecl -ne 1) { $bad += ("K4 callArgDepth_ declared " + $depthDecl + " times in parser.hpp (want 1)") }
$inc = Count-All '\+\+callArgDepth_'
$dec = Count-All '--callArgDepth_'
$read = Count-All 'callArgDepth_\s*==\s*0'
if ($inc -ne 3) { $bad += ("K4 the depth must be raised once per call argument list (3), got " + $inc) }
if ($dec -ne 3) { $bad += ("K4 the depth must be lowered once per call argument list (3), got " + $dec) }
if ($read -ne 1) { $bad += ("K4 the depth is read once (the carve-out condition), got " + $read) }
if ((Count-In 'parser_expr_postfix.cpp' '\+\+callArgDepth_') -ne 1 -or
    (Count-In 'parser_expr.cpp' '\+\+callArgDepth_') -ne 2) {
    $bad += "K4 the three argument lists are not where they belong (parser_expr_postfix.cpp 1 + parser_expr.cpp 2)"
}
if ((Count-In 'parser_expr_postfix.cpp' '--callArgDepth_') -ne 1 -or
    (Count-In 'parser_expr.cpp' '--callArgDepth_') -ne 2) {
    $bad += "K4 the three argument lists do not leave the depth where they enter it"
}

# ---- K5: AST 事实只走一条路 ----
$astPath = Join-Path $Root 'src\ast\detail\ast_expr.hpp'
$astDecl = 0
if (Test-Path -LiteralPath $astPath) {
    $astDecl = ([regex]::Matches((Strip-CppComments ([System.IO.File]::ReadAllText($astPath))),
                                 '\bbool\s+canvasCallStmt\b')).Count
} else { $bad += "K5 missing src\ast\detail\ast_expr.hpp" }
if ($astDecl -ne 1) { $bad += ("K5 canvasCallStmt declared " + $astDecl + " times in the AST (want 1)") }
$parserWrites = Count-All 'canvasCallStmt\s*=\s*true'
if ($parserWrites -ne 1) {
    $bad += ("K5 canvasCallStmt is written " + $parserWrites + " times in src/parser (want 1: the Call-statement carve-out)")
}
$backendDir = Join-Path $Root 'src\backend'
$backendReads = 0
$backendFiles = @(Get-ChildItem -LiteralPath $backendDir -Recurse -File |
                  Where-Object { $_.Extension -in '.cpp', '.inc', '.hpp' })
foreach ($f in $backendFiles) {
    $backendReads += ([regex]::Matches((Strip-CppComments ([System.IO.File]::ReadAllText($f.FullName))),
                                       '\bcanvasCallStmt\b')).Count
}
if ($backendReads -ne 1) {
    $bad += ("K5 canvasCallStmt is read " + $backendReads + " times in src/backend (want 1: the scale arm)")
}

# ---- K6: 发码侧 —— 复位臂必须排在「照参数设」之前 ----
$cgPath = Join-Path $Root 'src\backend\detail\expr\cgen_expr_call_callee_withm.inc'
if (-not (Test-Path -LiteralPath $cgPath)) {
    $bad += "K6 missing src\backend\detail\expr\cgen_expr_call_callee_withm.inc"
} else {
    $cg = [System.IO.File]::ReadAllText($cgPath)
    $branch = [regex]::Match($cg, '\}\s*else\s+if\s*\(m\s*==\s*"scale"\)\s*\{')
    if (-not $branch.Success) {
        $bad += "K6 the `scale` arm was not found in cgen_expr_call_callee_withm.inc"
    } else {
        $body = $cg.Substring($branch.Index, [Math]::Min(2600, $cg.Length - $branch.Index))
        $iCall = $body.IndexOf('node.canvasCallStmt')
        $iSet  = $body.IndexOf('a.size() >= 4')
        if ($iCall -lt 0) {
            $bad += "K6 the scale arm no longer asks canvasCallStmt (the Call-statement reset arm is gone)"
        } elseif ($iSet -lt 0) {
            $bad += "K6 the scale arm no longer has the parameter-setting arm"
        } elseif ($iCall -gt $iSet) {
            $bad += ("K6 the scale arm sets the coordinate system BEFORE the Call-statement reset arm - " +
                     "that is the pre-b737 behaviour (VB6 resets, so the reset arm must come first)")
        }
    }
}

# ---- K7: 三条诊断各恰好一处 ----
# ⚠ 这三条针必须**各自落在一条字符串字面量里** —— 源码里那句话是分成两段字面量写的,
#   跨行拼起来的那半句在源码文本里**根本不存在** (针要断在字面量边界内)。
#   (harness 那边登记的是**运行期诊断文本**, 那半句是拼好的 ⇒ 两边的针不共用。)
$diagNeedles = @(
    @{ id = 'comma-list'; pat = 'does not take a comma-separated argument list' },
    @{ id = 'empty-parens'; pat = 'the zero-argument form is written without' },
    @{ id = 'call-point-to-point'; pat = 'in a Call statement cannot use the point-to-point form' }
)
foreach ($d in $diagNeedles) {
    $n = Count-All ([regex]::Escape($d.pat))
    if ($n -ne 1) {
        $bad += ("K7 the " + $d.id + " diagnostic appears " + $n + " times in src/parser (want 1)")
    }
}

# ---- K8: 夹具在盘上 + 登记面 ----
$negFixtures = @(
    @{ dir = 'b737_scale_neg1'; vbp = 'b737n1.vbp'; needle = 'does not take a comma-separated argument list' },
    @{ dir = 'b737_scale_neg2'; vbp = 'b737n2.vbp'; needle = 'does not take a comma-separated argument list' },
    @{ dir = 'b737_scale_neg3'; vbp = 'b737n3.vbp'; needle = 'does not take a comma-separated argument list' },
    @{ dir = 'b737_scale_neg4'; vbp = 'b737n4.vbp'; needle = 'the zero-argument form is written without parentheses' },
    @{ dir = 'b737_scale_neg5'; vbp = 'b737n5.vbp'; needle = 'in a Call statement cannot use the point-to-point form' }
)
$harnessPath = Join-Path $Root 'tests\run_tests.ps1'
$harnessLines = @()
if (-not (Test-Path -LiteralPath $harnessPath)) {
    $bad += "K8 missing tests\run_tests.ps1"
} else {
    foreach ($line in ([System.IO.File]::ReadAllText($harnessPath) -split "`r?`n")) {
        $t = $line.Trim()
        if ($t.StartsWith('#')) { continue }
        $harnessLines += $t
    }
}
foreach ($f in $negFixtures) {
    $vbpPath = Join-Path $Root ('tests\' + $f.dir + '\' + $f.vbp)
    if (-not (Test-Path -LiteralPath $vbpPath)) {
        $bad += ("K8 the negative fixture " + $f.dir + '\' + $f.vbp + " is not on disk")
        continue
    }
    if ($harnessLines.Count -eq 0) { continue }
    $hits = @($harnessLines | Where-Object { $_ -match 'Test-VbpFail' -and $_ -match [regex]::Escape($f.vbp) -and $_ -match [regex]::Escape($f.needle) })
    if ($hits.Count -ne 1) {
        $bad += ("K8 " + $f.dir + '\' + $f.vbp + " is registered " + $hits.Count +
                 " time(s) as a Test-VbpFail row carrying its own needle (want exactly 1)")
    }
}
$callVbp = Join-Path $Root 'tests\b737_scale_call\b737c.vbp'
if (-not (Test-Path -LiteralPath $callVbp)) {
    $bad += "K8 the Call fixture tests\b737_scale_call\b737c.vbp is not on disk"
} elseif ($harnessLines.Count -gt 0) {
    $hits = @($harnessLines | Where-Object { $_ -match 'Test-Vbp\b' -and $_ -notmatch 'Test-VbpFail' -and $_ -match 'b737c\.vbp' })
    if ($hits.Count -lt 1) {
        $bad += "K8 the Call fixture is not registered as a Test-Vbp row (it must compile AND run)"
    }
}

if ($bad.Count -eq 0) {
    Write-Host ("PASS scale_call_syntax: one roster owner / one judgment point asked by " +
                "2 builders / Call flag in 3 files / depth 3 argument lists / canvasCallStmt 1-1-1 / " +
                "reset arm before the parameter-setting arm / 3 diagnostics / 6 fixtures registered")
    exit 0
}
foreach ($b in $bad) { Write-Host ("FAIL " + $b) -ForegroundColor Red }
exit 1
