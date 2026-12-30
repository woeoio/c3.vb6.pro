# check_created_object_typename.ps1 - Account #611: CreateObject product answers its coclass name
#
# VB6 TypeName(CreateObject("Scripting.Dictionary")) = "Dictionary", not "Object".
# JSonWrite.Serialize gates on TypeName(objRef) = "Dictionary"; answering "Object"
# made it raise "Unsupported object type: Object" (JSonFast button 7 died).
# The fix deliberately tags ONLY objects returned by vb6_CreateObject, using the
# last segment of the ProgID (the coclass name). A generic ITypeInfo lookup would
# change TypeName for every external IDispatch and break existing corpus.
#
# Usage: pwsh -File scripts\check_created_object_typename.ps1   (PASS = exit 0)

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot

function Read-Ascii([string]$rel) {
    $p = Join-Path $root $rel
    if (-not (Test-Path -LiteralPath $p)) { Write-Host ("FAIL missing: " + $rel); exit 1 }
    return [System.IO.File]::ReadAllText($p)
}

$com  = Read-Ascii 'src\rtl\core\vb6com\vb6com.c'
$conv = Read-Ascii 'src\rtl\core\vb6rtl\vb6rtl_conv.c'
$fix  = Read-Ascii 'tests\jsonfast_611\CreatedObjectTypeName.bas'
$bad = @()

# ---- R1: one tagger definition, exactly four tag sites (all CreateObject returns) ----
# C30-10 第二十六刀：内置 Dictionary 与内置 RegExp 都从 vb6_CreateObject 返回，
# 且都实现在别的编译单元里（vb6com_dict.c / vb6com_regexp.c），
# 所以 vb6_ComRememberProgID 由 static 改为跨单元可见（声明在 vb6com_internal.h）。
# 判据跟着这个事实走：定义处不再带 static，tag site 从 3 处增到 4 处。
$nTagDef = @([regex]::Matches($com, '(?m)^void vb6_ComRememberProgID\s*\(')).Count
if ($nTagDef -ne 1) { $bad += ("R1 tagger definitions = " + $nTagDef + " (want 1)") }
# Needles copied verbatim from all CreateObject success returns:
#   vb6_ComRememberProgID(re, progId);            (C30-10 内置 VBScript.RegExp 抢先拦截)
#   vb6_ComRememberProgID(dd, progId);            (C30-10 内置 Scripting.Dictionary 抢先拦截)
#   vb6_ComRememberProgID(fo, progId);            (C30-11 内置 Scripting.FileSystemObject 抢先拦截)
#   vb6_ComRememberProgID(p, progId);             (local ComLib activation)
#   vb6_ComRememberProgID((void*)pDisp, progId);  (CoCreateInstance)
# Count the bare identifier occurrences: 1 definition + 5 tag sites = 6.
# 五个 tag site 都是同一类（从 CreateObject 返回的对象），不是漏改：
# 内置对象的 TypeName 也必须答 "Dictionary"/"RegExp"/"FileSystemObject"，与真组件一致。
# 判据跟着事实改，但只改这两条计数，R2..R5 不动。
# 【第 349 刀】第六个 tag site：vb6_NewObjectClsid（`Dim rs As New Recordset` 那条腿，
# 按 CLSID 建对象）也要登记类名 —— filterList 的 `If TypeName(rs) <> "Recordset"` 是类型门，
# 答 "Object" 时整条加载静默退出。这一处交的是 VB 类名（className 形参），不再是 ProgID 尾段。
# 【QuickJS ScriptControl 刀】第七个 tag site：内置 MSScriptControl.ScriptControl
# （vb6com_script.c，CreateObject 抢先路由），同样必须登记类名 "ScriptControl"。
# 判据：1 定义 + 7 tag site = 8。
$nTagUse = @([regex]::Matches($com, 'vb6_ComRememberProgID\s*\(')).Count
if ($nTagUse -ne 8) {
    $bad += ("R1 CreateObject tag sites = " + ($nTagUse - 1) + " (want 7: 内置 RegExp + 内置 Dictionary + 内置 FileSystemObject + 内置 ScriptControl + local ComLib + CoCreateInstance + NewObjectClsid)")
}
# ---- R2: the ProgID's last segment (the coclass name), not the whole ProgID ----
if (-not $com.Contains("wcsrchr(progId, L'.')")) {
    $bad += "R2 tagger no longer takes the last ProgID segment"
}

# ---- R3: one lookup definition + one consumer in vb6_TypeName ----
$nGetDef = @([regex]::Matches($com, 'BSTR vb6_ComCreatedTypeNameBStr\s*\(')).Count
if ($nGetDef -ne 1) { $bad += ("R3 lookup definitions = " + $nGetDef + " (want 1)") }
$nGetUse = @([regex]::Matches($conv, 'vb6_ComCreatedTypeNameBStr\s*\(')).Count
if ($nGetUse -ne 2) {
    $bad += ("R3 lookup references in vb6rtl_conv.c = " + $nGetUse + " (want 2: extern declaration + call site)")
}

# ---- R4: the generic "Object" answer must still be there (no broad rewrite) ----
if (-not $conv.Contains('case vb6_vtDispatch: return L"Object";')) {
    $bad += "R4 generic VT_DISPATCH -> Object answer was removed"
}

# ---- R5: fixture keeps the real shape ----
if (-not $fix.Contains('CreateObject("Scripting.Dictionary")')) { $bad += "R5 fixture lost CreateObject" }
if (-not $fix.Contains('TypeName(d)')) { $bad += "R5 fixture lost TypeName(d)" }

if ($bad.Count -gt 0) {
    Write-Host "FAIL created_object_typename" -ForegroundColor Red
    $bad | ForEach-Object { Write-Host ("  " + $_) -ForegroundColor Red }
    exit 1
}
Write-Host "PASS created_object_typename" -ForegroundColor Green
exit 0
