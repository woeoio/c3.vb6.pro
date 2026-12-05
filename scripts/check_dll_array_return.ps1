# check_dll_array_return.ps1 — 第403格附3 静态哨兵
#
# 钉住两件事（改一处就会静默回归）：
#   R1/R2  ActiveX DLL 的 dispatch 桩：数组返回值必须装箱成 VT_ARRAY（vb6_VariantArray），
#          且**排在** VT_I4 指针兜底之前。改前实测（真 VB6 客户端调 C3 编的 DLL）：
#          `v = o.Encode("abc")` → TypeName "Long"、IsArray=False、UBound 无数组。
#   R3     生成器值语境的“对象出口 → 主 VARIANT 出口”换乘两个站都在：
#          wrapVariantValue（赋 Variant）与 boxToVariant（实参）—— 漏一站就是
#          `v = o.Prop.Method(...)` 与 `f(o.Prop.Method(...))` 两种答案。
#   R4     宿主/VBMAN e2e 的读数仍在：run_host.bas 有 utf8=OK 针脚，默认期望 ok=14。
#
# 退出码：0 全过；1 有红（每条红打一行，带期望/实际）。

$ErrorActionPreference = "Stop"
$Root = Split-Path -Parent $PSScriptRoot
$bad = @()

$dllInc = Join-Path $Root "src\backend\detail\util\cgen_util_dllentry_collect.inc"
$ctrlCpp = Join-Path $Root "src\backend\cgen_util_ctrl.cpp"
$hostBas = Join-Path $Root "tests\vbman_host\run_host.bas"
$runner = Join-Path $Root "tests\run_vbman_test.ps1"

function Read-AllText($p) {
    if (-not (Test-Path $p)) { return $null }
    return [IO.File]::ReadAllText($p)
}

# --- R1/R2: dll_entry 桩的数组档 ---
$inc = Read-AllText $dllInc
if ($null -eq $inc) {
    $bad += "R0 缺文件: src/backend/detail/util/cgen_util_dllentry_collect.inc"
} else {
    $arr = "vb6_VARIANT _rv = vb6_VariantArray((void*)_r);"
    $n = ([regex]::Matches($inc, [regex]::Escape($arr))).Count
    if ($n -ne 1) {
        $bad += "R1 数组返回值装箱站应恰好 1 处，实际 $n 处：$arr"
    }
    $fallback = "((VARIANT*)result)->vt = VT_I4; ((VARIANT*)result)->lVal = (int32_t)(intptr_t)_r;"
    $nf = ([regex]::Matches($inc, [regex]::Escape($fallback))).Count
    if ($nf -ne 1) {
        $bad += "R2a VT_I4 指针兜底应恰好 1 处，实际 $nf 处（兜底被删 = 未知档没有出口）"
    }
    $ia = $inc.IndexOf($arr)
    $if_ = $inc.IndexOf($fallback)
    if ($ia -lt 0 -or $if_ -lt 0 -or $ia -gt $if_) {
        $bad += "R2b 数组档必须排在 VT_I4 兜底之前（数组落在兜底里就是 Long）"
    }
}

# --- R3: 两个值语境装箱站都换主 VARIANT 出口 ---
$cc = Read-AllText $ctrlCpp
if ($null -eq $cc) {
    $bad += "R0 缺文件: src/backend/cgen_util_ctrl.cpp"
} else {
    $twin = 'return "vb6_VariantFromComResult(vb6_ComCall(" + cExpr.substr'
    $nt = ([regex]::Matches($cc, [regex]::Escape($twin))).Count
    if ($nt -lt 2) {
        $bad += "R3 值语境换乘应至少 2 站（wrapVariantValue / boxToVariant），实际 $nt"
    }
    $obj = 'vb6_ComCallObject('
    $no = ([regex]::Matches($cc, [regex]::Escape($obj))).Count
    if ($no -lt 2) {
        $bad += "R3b comCallObject 判据只应保留前缀匹配用法，实际出现 $no 处（<2 = 判据被删）"
    }
}

# --- R4: 宿主读数仍在 ---
$hb = Read-AllText $hostBas
if ($null -eq $hb) {
    $bad += "R0 缺文件: tests/vbman_host/run_host.bas"
} elseif ($hb.IndexOf('vbman-host:utf8=OK') -lt 0) {
    $bad += "R4a run_host.bas 缺 utf8=OK 针脚"
}
$rt = Read-AllText $runner
if ($null -eq $rt) {
    $bad += "R0 缺文件: tests/run_vbman_test.ps1"
} elseif ($rt.IndexOf('vbman-host:ok=14') -lt 0) {
    $bad += "R4b run_vbman_test.ps1 默认期望不是 vbman-host:ok=14"
}

if ($bad.Count -gt 0) {
    $bad | ForEach-Object { Write-Host ("  " + $_) }
    exit 1
}
Write-Host "  dll_array_return: R1-R4 全过"
exit 0
