# check_set_rhs_object_context.ps1 - 账 #258 (§B87) 的结构性哨兵 (只扫源码, 不起 cl)
#
# 为什么单开这一道: 「Set 的右值该不该折默认属性」这一问改前有两份答案 —— 环境闸
# suppressDefaultProp_ (With 块 / As Object 形参设它) 与 P16 的事后手术 (在已经发好的 value
# 文本里 find("vb6_hwnd_") 再截一段，只认 typed 控件变量那一种目标)。两份各盖一部分形状，
# 于是 `Set o = <控件名>` 那一种交出的是控件的**默认属性读数**(一枚 BSTR / 一个 int)，
# 而编译与运行都不响。现在这一问只有 CCodeGen::emitSetObjectRhs 一处回答，
# 「作为对象交出去发什么 C」只有 CCodeGen::ctrlObjectRefExpr 一处回答。
#
# 规则 (改坏了会红, 不是装饰):
#   S1  emitSetObjectRhs( 在 src/backend 里恰好 13 处 = 声明 + 定义 + **十一个** Set 右值发码点
#       (MyBase 属性写 / `Set x = New …` 求值副作用 / 控件属性原生 setter / 跨类 prop_set_ /
#        COM SetRef / 主路 / **窗体 Public 对象变量写** / **b907 Extender·Ambient 只读忽略 ×2 路**
#        / **b907 FastCollection.Item 只读忽略 ×2 路**)。
#       少一处 = 又有一个 Set 出口没问它 (本账的形状)；多一处 = 有人在抄第二份。
#       第七个站点 (账 #305 第三百四十四刀) 是 `Set frmD.fMain = Me` 这一类: 窗体 Public 变量
#       的 C 存储是裸全局 (frmDocument.c `void* fMain`), 右值仍须由本出口折对象上下文,
#       只是落点写成普通赋值而不是 vb6_ComSetRef —— 是真实的一类 Set 语句, 不是重复发码。
#       后四个站点是 b907/b910 遇到的 VB6 只读目标 `Set Extender = UserControl.Extender`
#       与 `Set Col.Item(i) = obj`: 不落写回但仍须按对象上下文求值 RHS, 不能绕过唯一出口。
#   S2  cgen_setlet_set_prop.inc 里 emitExpr(*node.value) 必须 0 处 —— 那正是"绕过唯一出口"的形
#   S3  同一文件里 value.find("vb6_hwnd_") 必须 0 处 —— P16 那截事后手术不许回来
#   S4  ctrlObjectRefExpr( **剔除注释后**恰好 5 处 = 声明 + 定义 + 三位消费点
#       (suppressDefaultProp_ 那一支 / §52 `Is Nothing` 裸控件名 / §53 未建模空操作接收者),
#       并**按文件分别钉住**: 每个有消费点的文件恰好 1 处, 声明/定义各 1。
#       (旧读数把**注释**也数了进去 —— 正文写「唯一出口仍是 ctrlObjectRefExpr (…)」的两处
#        cgen_expr_binary.cpp:495 (注释块起于 :486) 与 cgen_call.cpp:761 被当成真调用
#        ⇒ 读数 7 而不是 5。)
#   S5  消费点里不许再手拼 "vb6_hwnd_" + cIdent(node.name) —— 那拼不出 ListView 槽变量 /
#       ImageList 的 vb6_com_ / WithEvents 控件变量那三档 (改前它们发的是 C 里没有的名字)
#   S6  那道闸只许在右值**整枚是一枚标识符**时开 (bareIdent 那一行必须在，且只有一处) ——
#       闸是无环境的，顺着子树开就会把嵌套实参位 (`Set o = f(Text1)`) 也改成交对象
#
# 用法:  pwsh -File scripts\check_set_rhs_object_context.ps1
# 退出码: 0 = 全绿; 1 = 红

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$bad = @()

$backend = Join-Path $root "src\backend"
if (-not (Test-Path -LiteralPath $backend)) {
    Write-Host ("FAIL S0 missing " + $backend) -ForegroundColor Red
    exit 1
}

$textOf = @{}
Get-ChildItem -LiteralPath $backend -Recurse -File |
    Where-Object { $_.Extension -in ".c", ".h", ".cpp", ".inc", ".hpp" } |
    ForEach-Object { $textOf[$_.FullName] = [System.IO.File]::ReadAllText($_.FullName) }

function Count-Pat([string]$pattern) {
    $n = 0
    foreach ($k in $textOf.Keys) { $n += @([regex]::Matches($textOf[$k], $pattern)).Count }
    return $n
}

# ---- 只认**代码行** (与 check_legacy_slot_key_owners.ps1 / check_legacy_view_arg_owners.ps1
#      同一把尺): 以 // 、/* 、* 开头的整行不算, 其余行裁掉行内 // 之后才算。
#      S4 的旧读数把两处**注释**也数进去了 (正文写「唯一出口仍是 ctrlObjectRefExpr (…)」),
#      所以这一格改成数代码行。
$codeOf = @{}
foreach ($k in $textOf.Keys) {
    $keep = New-Object System.Collections.Generic.List[string]
    foreach ($line in ($textOf[$k] -split "`r?`n")) {
        $t = $line.TrimStart()
        if ($t.StartsWith("//") -or $t.StartsWith("/*") -or $t.StartsWith("*")) { continue }
        $idx = $line.IndexOf("//")
        if ($idx -ge 0) { $line = $line.Substring(0, $idx) }
        $keep.Add($line)
    }
    $codeOf[$k] = $keep
}

function Count-CodePat([string]$pattern, [string]$fileName) {
    $n = 0
    foreach ($k in $codeOf.Keys) {
        if ($fileName -and ($k -notlike ("*" + $fileName))) { continue }
        foreach ($line in $codeOf[$k]) { $n += @([regex]::Matches($line, $pattern)).Count }
    }
    return $n
}

# ---- S1: 唯一出口的站点计数 ----
$s1 = Count-Pat 'emitSetObjectRhs\s*\('
# b984: With 块 Set 控件属性 (`With Pic: Set .Picture = LoadPicture("")`) 新增 1 个
# RHS 站点，仍走唯一出口 emitSetObjectRhs；13->14, 11->12。
# b996: Set Printer.Font = <StdFont> (PutRef) also goes through the single authority;
# 14->15, 12->13.
if ($s1 -ne 15) { $bad += ("S1 emitSetObjectRhs sites = " + $s1 + " (need exactly 15: decl + def + 13 Set RHS sites)") }
# 7 个发码点的形状也必须都还在 (全仓只有这一种调用写法); 少一处 = 某一类 Set 右值又绕过了唯一出口。
$s1c = Count-Pat 'emitSetObjectRhs\(node\.value(?:,\s*[^;]+)?\);'
if ($s1c -ne 13) { $bad += ("S1 emitSetObjectRhs(node.value) call sites = " + $s1c +
                            " (need exactly 13; a station that stopped asking the authority, or a second copy of it)") }

# ---- S2: Set 的右值不许再绕过唯一出口 ----
$setPropFile = Join-Path $root "src\backend\detail\stmt\cgen_setlet_set_prop.inc"
if (-not (Test-Path -LiteralPath $setPropFile)) {
    Write-Host ("FAIL S2 missing " + $setPropFile) -ForegroundColor Red
    exit 1
}
$setPropText = [System.IO.File]::ReadAllText($setPropFile)
$s2 = @([regex]::Matches($setPropText, 'emitExpr\(\s*\*node\.value\s*\)')).Count
if ($s2 -ne 0) { $bad += ("S2 Set RHS emitted outside the single authority: emitExpr(*node.value) x" + $s2 +
                          " in cgen_setlet_set_prop.inc (each one re-opens account 258)") }

# ---- S3: P16 的事后字符串手术不许回来 ----
$s3 = @([regex]::Matches($setPropText, 'value\.find\(\s*"vb6_hwnd_"\s*\)')).Count
if ($s3 -ne 0) { $bad += ("S3 the after-the-fact hwnd substring surgery is back (x" + $s3 +
                          ") -- that is the second copy of the answer this account removed") }

# ---- S4/S5: 句柄拼法那一份权威 ----
# S4: 「把这枚控件名当对象交出去」那一问 —— **剔除注释后** 5 处 = 声明 + 定义 + 三位消费点。
#   逐处点名 (台账 §56.38 A7 先例: 同问同一权威, 不是放宽):
#     · cgen_helpers.inc            = 1  声明
#     · cgen_util_ctrl.cpp          = 1  定义 (主人本体)
#     · cgen_expr_ident_symbol.inc  = 1  消费点 (suppressDefaultProp_ 那一支)
#     · cgen_expr_binary.cpp        = 1  消费点 (§52 `Is Nothing` 裸控件名, 提交 d879fc4e)
#     · cgen_call.cpp               = 1  消费点 (§53 未建模空操作接收者, 提交 67d4efeb)
#   后两处问的是**同一枚出口** (裸控件名要交成「控件对象」而不是「默认属性读数」),
#   不是第二份答案 —— 所以是登记的人多了, 不是权威破了。
$s4 = Count-CodePat 'ctrlObjectRefExpr\s*\(' ""
if ($s4 -ne 5) { $bad += ("S4 ctrlObjectRefExpr sites (comments excluded) = " + $s4 + " (need exactly 5: decl + def + 3 consumers)") }
$wantS4 = @{ 'cgen_helpers.inc' = 1; 'cgen_util_ctrl.cpp' = 1; 'cgen_expr_ident_symbol.inc' = 1;
             'cgen_expr_binary.cpp' = 1; 'cgen_call.cpp' = 1 }
foreach ($k in $wantS4.Keys) {
    $c = Count-CodePat 'ctrlObjectRefExpr\s*\(' $k
    if ($c -ne $wantS4[$k]) {
        $bad += ("S4 " + $k + ": ctrlObjectRefExpr sites = " + $c + " (want exactly " + $wantS4[$k] + ")")
    }
}

$identFile = Join-Path $root "src\backend\detail\expr\cgen_expr_ident_symbol.inc"
if (-not (Test-Path -LiteralPath $identFile)) {
    Write-Host ("FAIL S5 missing " + $identFile) -ForegroundColor Red
    exit 1
}
$identText = [System.IO.File]::ReadAllText($identFile)
$s5 = @([regex]::Matches($identText, '"vb6_hwnd_"\s*\+\s*cIdent\(\s*node\.name\s*\)')).Count
if ($s5 -ne 0) { $bad += ("S5 the suppress branch hand-concats vb6_hwnd_+node.name (x" + $s5 +
                          ") instead of asking ctrlObjectRefExpr") }
$s5b = @([regex]::Matches($identText, 'lastExpr_\s*=\s*ctrlObjectRefExpr\(')).Count
if ($s5b -ne 1) { $bad += ("S5 the suppress branch asks ctrlObjectRefExpr " + $s5b + " times (need exactly 1)") }

# ---- S6: 闸只开在整枚标识符上 ----
$setletFile = Join-Path $root "src\backend\stmt\cgen_setlet.cpp"
if (-not (Test-Path -LiteralPath $setletFile)) {
    Write-Host ("FAIL S6 missing " + $setletFile) -ForegroundColor Red
    exit 1
}
$setletText = [System.IO.File]::ReadAllText($setletFile)
$s6 = @([regex]::Matches($setletText, 'bareIdent\s*=\s*value\s*&&\s*value->kind\s*==\s*ASTNodeKind::IdentifierExpr')).Count
if ($s6 -ne 1) { $bad += ("S6 the suppress gate is keyed on the bare-identifier RHS " + $s6 +
                          " times (need exactly 1, otherwise it leaks into nested argument positions)") }

if ($bad.Count -ne 0) {
    foreach ($b in $bad) { Write-Host ("FAIL " + $b) -ForegroundColor Red }
    exit 1
}
Write-Host "PASS set_rhs_object_context (S1 9 sites = decl+def+7 calls, S2 no bypass, S3 no P16 surgery, S4 5 hwnd-authority sites (comments excluded: decl+def+3 consumers), S5 suppress branch asks it, S6 gate is identifier-only)"
