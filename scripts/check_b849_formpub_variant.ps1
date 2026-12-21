# check_b849_formpub_variant.ps1 - form public dispatcher 返回 Variant 须直传 (账 #b849)
#
# 病因 (vbman demo2 回归, b828-b845 form public dispatch 引入): Form1.frm `Public Function builder() As Variant`
#   → vb6_formpub_call_Form1 里 emitVariantFromVar 缺 variant 分支, 落默认 (int32_t) 强转一个已返回
#   vb6_VARIANT 的函数 → Form1.c(166) C2440 (vb6_VARIANT→int32_t)。
# 修法: emitVariantFromVar 加 `if (l == "variant") return expr;` (expr 已是 vb6_VARIANT)。
#
# 判据 (回退防护):
#   R1 emitVariantFromVar 有 variant 直通分支。
#   R2 夹具 B849.vbp 在位 + run_tests 正针 (*(vb6_VARIANT*)outV = vb6_pv();) + 反针 ((int32_t)(vb6_pv()。
#
# 用法: powershell -File scripts\check_b849_formpub_variant.ps1 ; 退出码 0=全绿

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
if ($env:C3_CHECK_ROOT) { $root = $env:C3_CHECK_ROOT }

$disp   = Join-Path $root 'src\backend\detail\module\cgen_form_public_dispatch.inc'
$runner = Join-Path $root 'tests\run_tests.ps1'
$vbp    = Join-Path $root 'tests\b849_formpub_variant\B849.vbp'

$script:red = 0
function Read-Text($p) { return [System.IO.File]::ReadAllText($p) }
function Has($what, $cond) {
    if ($cond) { Write-Host ("  ok   " + $what) -ForegroundColor Green }
    else { Write-Host ("  RED  " + $what) -ForegroundColor Red; $script:red++ }
}

Has "R1 emitVariantFromVar variant 直通" ((Read-Text $disp).Contains('if (l == "variant") return expr;'))
Has "R2 B849.vbp 在位" (Test-Path -LiteralPath $vbp)
$rt = Read-Text $runner
Has "R2 run_tests 登记夹具" ($rt.Contains('b849_formpub_variant\B849.vbp'))
Has "R2 run_tests 正针" ($rt.Contains('*(vb6_VARIANT*)outV = vb6_pv();'))
Has "R2 run_tests 反针" ($rt.Contains('(int32_t)(vb6_pv()'))

if ($script:red -gt 0) { Write-Host ("FAILED (" + $script:red + " 项)") -ForegroundColor Red; exit 1 }
Write-Host "PASS: b849 formpub Variant 直传 + 夹具/登记在位" -ForegroundColor Green
exit 0
