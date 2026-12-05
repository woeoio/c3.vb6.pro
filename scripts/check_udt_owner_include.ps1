# check_udt_owner_include.ps1 - §56.58: 跨模块 UDT 的定义方 .h 必须留在用到它的 TU 里
#
# 病灶 (PhotoDemon dialog_AutosaveWarning.c 的 7 条 C2059): `Type AutosaveXML` 声明在
# AutosaveEngine.bas，窗体持其数组并在正文里用 `vb6_type_AutosaveXML`
# (VB6_SA_AT / sizeof / Fix 178 深拷贝助手)。该类型**不在任何原型里**，所以窗体的 .h
# 不带它的定义块。trimCrossModuleIncludes() 过去只按 Variable/Constant/Enum/Class 的形态
# 认引用，看不见 `vb6_type_<X>` ⇒ 把 AutosaveEngine.h 裁成 init 前向声明 ⇒ 类型不可见 ⇒
# `vb6_type_X*` 被 cl 判 C2059。同一坑还让 Fix 178 助手落在 (被裁后) include 段之前。
#
# 钉两条 (改坏就红):
#   R1 裁头判据只许在 cgen_base.cpp 的 trimCrossModuleIncludes 里认 UDT: 外部符号 kind
#      过滤含 SymbolKind::UserDefinedType (恰 1 处)，且按 `"vb6_type_" + bare` 整 token 认
#      (恰 1 处)。别处再认一次 = 「哪个头该留」有第二位主人。
#   R2 Fix 178 助手的落点必须越过错行 + 裁头产物: 那段 while 里 `b >= eol` (空行) 与
#      `"vb6_mod_"` (被裁 include 的 init 前向声明) 各恰 1 处，且只住在
#      cgen_base_generate_epilogue.inc。
#
# 用法: powershell -File scripts\check_udt_owner_include.ps1 [-Root <副本目录>]  (PASS = exit 0)

param([string]$Root = "")

$ErrorActionPreference = 'Stop'
if (-not $Root) { $Root = Split-Path -Parent $PSScriptRoot }

$trim = Join-Path $Root "src\backend\cgen_base.cpp"
$epi = Join-Path $Root "src\backend\detail\base\cgen_base_generate_epilogue.inc"
foreach ($p in @($trim, $epi)) {
    if (-not (Test-Path -LiteralPath $p)) { Write-Host ("FAIL missing path: " + $p); exit 1 }
}

function Count-Match([string]$text, [string]$pattern) {
    return ([regex]::Matches($text, $pattern)).Count
}

$trimText = [IO.File]::ReadAllText($trim)
$epiText = [IO.File]::ReadAllText($epi)
$fail = @()

# R1: 裁头判据认 UDT (kind 过滤 1 处 + vb6_type_ 整 token 1 处)
$kindGate = Count-Match $trimText ([regex]::Escape("sym->kind != SymbolKind::UserDefinedType"))
if ($kindGate -ne 1) {
    $fail += ("R1 kind 过滤含 UserDefinedType = " + $kindGate + " 处 (要恰好 1 —— 否则裁头看不见跨模块 UDT)")
}
$udtToken = Count-Match $trimText ([regex]::Escape('tokens.count("vb6_type_" + bare)'))
if ($udtToken -ne 1) {
    $fail += ("R1 vb6_type_ 整 token 认引用 = " + $udtToken + " 处 (要恰好 1)")
}

# R1 唯一性: 这两条判据全 src 只许住在 cgen_base.cpp
$srcFiles = Get-ChildItem -LiteralPath (Join-Path $Root "src") -Recurse -File |
    Where-Object { $_.Extension -in @(".cpp", ".inc", ".h") }
foreach ($pair in @(
        @{ Pat = 'tokens.count("vb6_type_" + bare)'; Name = "UDT token 判据" })) {
    $hitFiles = @()
    foreach ($f in $srcFiles) {
        if ((Count-Match ([IO.File]::ReadAllText($f.FullName)) ([regex]::Escape($pair.Pat))) -gt 0) {
            $hitFiles += $f.Name
        }
    }
    if (($hitFiles -join ',') -ne 'cgen_base.cpp') {
        $fail += ("R1 " + $pair.Name + " 的住家 = " + ($hitFiles -join ',') + " (要只住 cgen_base.cpp)")
    }
}

# R2: 助手落点越过空行 + 裁头产物
$skipBlank = Count-Match $epiText ([regex]::Escape('if (b >= eol) { at = eol + 1; continue; }'))
if ($skipBlank -ne 1) {
    $fail += ("R2 跳过空行那一格 = " + $skipBlank + " 处 (要恰好 1 —— 否则跨模块 include 前的空行会把助手挡在 include 之前)")
}
$skipModInit = Count-Match $epiText ([regex]::Escape('"vb6_mod_"'))
if ($skipModInit -ne 1) {
    $fail += ("R2 跳过裁头 init 声明 = " + $skipModInit + " 处 (要恰好 1 —— 被保留的 include 可能排在被裁行之后)")
}

if ($fail.Count -gt 0) {
    foreach ($m in $fail) { Write-Host ("FAIL " + $m) }
    exit 1
}
Write-Host ("UDT-OWNER-INCLUDE OK (R1 kind=1 + token=1 住 cgen_base.cpp; R2 空行=1 + mod-init=1 住 epilogue)")
