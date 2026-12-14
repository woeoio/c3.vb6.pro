#!/usr/bin/env powershell
# check_ctrlparam_member_authority.ps1 - 账 #305 第399刀 结构哨兵 (控件类型形参/变量的成员访问)
#
# 症状 (CheckBoxCombo 1.4.1 demo, 用户反馈): 点 optSort -> 原生化 exe 崩溃 (exit 9 -> 修读后
#   0xC0000005)。根因: 控件按 `ByVal lBx As ListBox` 传形参后, 声明名不携带具体类型 ->
#   成员访问落泛型 host COM -> 拿原生 ListBox 的裸 HWND 当 IDispatch -> #438 / OLEAUT32 AV。
#
# 修法 (本哨兵锁的不变量): 声明期把 `As <标准控件类>` 形参/局部登记进 ctrlVarType_, 五个消费点
#   一律认它 + 用裸变量名 (形参就是 HWND), 路由到具体 RTL 访问器。
#   1) 登记单一权威: state 里 ctrlVarType_ map + ctrlVarTypeOf 辅助各一枚。
#   2) 三个声明入口 (Sub/Function/Property) 各自登记 + 过程末擦除 (对称, 防跨过程同名形参泄漏)。
#   3) 消费点各一枚: 成员读 + .hWnd + .Clear (obj_dispatch), 索引读 + 方法 (callee_withm),
#      索引写 (assign), makeCtrlHwndArg 裸名返回 (util)。
#   反向钉: 方法拦截只对「非 knownFormControls 的控件变量」开门 (设计期控件走原路, 逐字节不变)。
#
# 运行时 (demo optSort 不崩 + b809 全针) 由 tests\b809_ctrlparam_members 活靶验 (Test-Vbp);
# 本哨兵锁发码形状, 防将来重构把某一 facets 静默退回泛型。PS5.1 可解析, 由 run_tests [STATIC] 片调用。
param(
    [string]$RepoRoot = (Split-Path -Parent $PSScriptRoot)
)
$ErrorActionPreference = 'Stop'
$fail = @()
$sep = [IO.Path]::DirectorySeparatorChar

function Load([string]$rel) {
    $p = Join-Path $RepoRoot ($rel.replace('/', $sep))
    if (-not (Test-Path $p)) { Write-Output ('FAIL: missing ' + $p); exit 1 }
    return [IO.File]::ReadAllText($p).Replace("`r`n", "`n")
}
function CodeOf([string]$txt) {
    $out = New-Object System.Text.StringBuilder
    foreach ($ln in $txt.Split([char]10)) {
        $cut = $ln.IndexOf('//')
        if ($cut -ge 0) { [void]$out.Append($ln.Substring(0, $cut)) } else { [void]$out.Append($ln) }
        [void]$out.Append([char]10)
    }
    return $out.ToString()
}
function C([string]$lit, [string]$txt) { return ([regex]::Matches($txt, [regex]::Escape($lit))).Count }
function Want([string]$rule, [int]$got, [int]$expect, [string]$why) {
    if ($got -ne $expect) { $script:fail += ($rule + ' = ' + $got + ' (want ' + $expect + '): ' + $why) }
}

# ---- 1) 登记单一权威: map + helper 各一枚 --------------------------------------------
$state = CodeOf (Load 'src/backend/detail/util/cgen_state.inc')
Want 'A1-map'    (C 'std::unordered_map<std::string, FrmControlType> ctrlVarType_;' $state) 1 'ctrlVarType_ member declared exactly once'
Want 'A1-helper' (C 'FrmControlType ctrlVarTypeOf(const std::string& nameLower) const {' $state) 1 'ctrlVarTypeOf accessor defined exactly once (single reader)'

# ---- 2) 三个声明入口各自登记 + 各自擦除 ---------------------------------------------
$declProc = CodeOf (Load 'src/backend/decl/cgen_decl_proc.cpp')
$declFunc = CodeOf (Load 'src/backend/decl/cgen_decl_func.cpp')
$declProp = CodeOf (Load 'src/backend/decl/cgen_decl_prop.cpp')
$declAll  = $declProc + $declFunc + $declProp
Want 'A2-register-399' (C 'ctrlVarType_[pLower] = cvc399; ctrlVarFormals_.insert(pLower);' $declAll) 3 'each of Sub/Function/Property registers one control-typed formal'
Want 'A2-detect'      (C 'FrmControlType cvc399 = controlTypeFromName(simpleP.name);' $declAll) 3 'detection goes through the single controlTypeFromName authority'
Want 'A2-erase-399'   (C 'ctrlVarFormals_) ctrlVarType_.erase(cvf399);' $declAll) 3 'each proc erases its own formals at entry (symmetric, no cross-proc leak)'

# ---- 3) 消费点各一枚 ------------------------------------------------------------------
$obj = CodeOf (Load 'src/backend/detail/expr/cgen_expr_member_obj_dispatch.inc')
Want 'B1-hwnd' (C 'ctrl-typed var .hWnd (b399)' $obj) 1 '.hWnd of a ctrl var emitted once as bare-pointer cast'
Want 'B1-clear'(C 'ctrl-var .Clear (b399)' $obj) 1 '.Clear of a ctrl var emitted once as vb6_ClearList'
$callee = CodeOf (Load 'src/backend/detail/expr/cgen_expr_call_callee_withm.inc')
Want 'C1-indexread' (C 'if (cvVar131) {' $callee) 1 'indexed read branch for ctrl var gated once'
Want 'C2-additem'  (C 'ctrl-var .AddItem (b399)' $callee) 1 '.AddItem of a ctrl var routed to vb6_AddItemAt once'
Want 'C2-removeitem'(C 'ctrl-var .RemoveItem (b399)' $callee) 1 '.RemoveItem of a ctrl var routed to vb6_RemoveItem once'
$assign = CodeOf (Load 'src/backend/detail/stmt/cgen_assign_stmt_special.inc')
Want 'D1-indexwrite' (C 'const bool ipIsVar =' $assign) 1 'indexed write facet for ctrl var defined once (single gate)'
$util = CodeOf (Load 'src/backend/cgen_util_ctrl.cpp')
Want 'E1-barename' (C '!knownFormControls_.count(ctrlNameLower) && ctrlVarType_.count(ctrlNameLower)' $util) 1 'makeCtrlHwndArg returns the bare variable for a ctrl var (single site)'

# ---- 4) 反向钉: 方法拦截只对非 knownFormControls 的控件变量开门 -----------------------
Want 'R1-gate' (C 'if (!knownFormControls_.count(cvLower) && !knownClassVars_.count(cvLower)) {' $callee) 1 'method interceptor opens only for ctrl vars, so design-control emits stay byte-identical'

# ---- 5) 本哨兵自己的登记 --------------------------------------------------------------
$rt = Load 'tests/run_tests.ps1'
Want 'R7-self-def' (C 'function Test-CtrlParamMemberAuthority' $rt) 1 'one owner function'
Want 'R7-self-inv' (C 'Test-CtrlParamMemberAuthority' $rt) 2 'one definition + one call site'

if ($fail.Count -gt 0) {
    foreach ($m in $fail) { Write-Output ('FAIL ' + $m) }
    Write-Output ('FAIL check_ctrlparam_member_authority: ' + $fail.Count + ' rule(s) broken')
    exit 1
}
Write-Output 'PASS check_ctrlparam_member_authority: map=1 helper=1 reg=3 erase=3 hwnd=1 clear=1 idxread=1 add=1 rem=1 idxwrite=1 bare=1 gate=1 self=1/2'
exit 0
