# check_objptr_vtbl_stub_authority.ps1
# Static gate for blade-400 (ledger #305 #400): vb6_ObjPtr's safe-vtable stub must be
# POINTER-WIDTH so the VTableHandle / self-subclasser "CopyMemory <vtable>, ByVal ObjPtr(Me),
# PTR_SIZE" reads a full pointer on x64. Blade #386 introduced this stub as uint32_t, which is
# correct only on x86 (32-bit pointers). On x64 a pointer stored in a uint32_t slot loses its
# high dword; VTableHandle then reads 24 bytes from 0x00000000_xxxxxxxx -> RtlMoveMemory AV ->
# 0xC000041D (VBFlexGridDemo UserControl_Initialize, GA t2 shard). Deterministic repro:
# tests/b400_objptr_vtbl_stub.
#
# Output is ASCII (console is GBK). File must be UTF-8 BOM so PS 5.1 does not fold the trailing
# CJK-free lines into a comment (see ai/C3_FIX_HANDOFF.md sentinel notes).
param(
    [string]$Root = (Split-Path -Parent $PSScriptRoot)
)
$ErrorActionPreference = "Continue"
$src = Join-Path $Root "src\rtl\core\vb6rtl\vb6rtl_compat.c"
$viol = @()
if (-not (Test-Path $src)) { Write-Host "FAIL source missing: $src"; exit 1 }

$lat = [System.Text.Encoding]::GetEncoding(28591)
$raw = $lat.GetString([System.IO.File]::ReadAllBytes($src))

function Count-Pat([string]$text, [string]$pat) { return @([regex]::Matches($text, $pat)).Count }

# 1) The stub storage must be pointer-width (uintptr_t), NOT a fixed 32-bit type.
$goodDecl = Count-Pat $raw '(?m)^\s*static\s+uintptr_t\s+g_vb6VtblSafeStub\s*\['
if ($goodDecl -ne 1) { $viol += ("STUB-DECL: expected 1 'static uintptr_t g_vb6VtblSafeStub[', found {0}" -f $goodDecl) }

# 2) The buggy 32-bit declaration must be gone (it silently truncates pointers on x64).
$badDecl = Count-Pat $raw '(?m)^\s*static\s+(uint32_t|unsigned\s+long|DWORD)\s+g_vb6VtblSafeStub\s*\['
if ($badDecl -ne 0) { $viol += ("STUB-DECL-32BIT: found {0} pointer-narrowing stub declaration(s) (must be uintptr_t)" -f $badDecl) }

# 3) The self-reference initializer must cast to (uintptr_t), never truncate to a 32-bit type.
$goodInit = Count-Pat $raw 'g_vb6VtblSafeStub\[0\]\s*=\s*\(uintptr_t\)&g_vb6VtblSafeStub\[1\]'
if ($goodInit -ne 1) { $viol += ("STUB-INIT: expected 1 '(uintptr_t)&g_vb6VtblSafeStub[1]' self-reference, found {0}" -f $goodInit) }
$badInit = Count-Pat $raw 'g_vb6VtblSafeStub\[0\]\s*=\s*\(uint32_t\)'
if ($badInit -ne 0) { $viol += ("STUB-INIT-32BIT: found {0} (uint32_t) truncation initializer(s)" -f $badInit) }

# 4) vb6_ObjPtr must still be the owner of the stub path (single authority, no second copy).
$objDef = Count-Pat $raw '(?m)^uintptr_t\s+vb6_ObjPtr\s*\('
if ($objDef -ne 1) { $viol += ("OBJPTR-DEF: expected 1 'uintptr_t vb6_ObjPtr(' definition, found {0}" -f $objDef) }

if ($viol.Count -gt 0) {
    Write-Host ("FAIL: objptr-vtbl-stub sentinel, {0} issue(s)" -f $viol.Count)
    foreach ($v in $viol) { Write-Host ("  " + $v) }
    exit 1
}
Write-Host "OK: ObjPtr safe-vtable stub is pointer-width (x64-safe); no 32-bit truncation"
exit 0
