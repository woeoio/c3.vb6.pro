# check_objptr_vtbl_stub_authority.ps1
# Static gate (ledger #305 #400 + b810). vb6_ObjPtr's safe-vtable stub must stay:
#   (a) POINTER-WIDTH (uintptr_t) with a FULL-pointer self-reference, and
#   (b) ONE STUB PER UC INSTANCE with an owner reverse-map (vb6_VtblStubOwner), so __vbaObj* can
#       reconstruct the real instance inside WM_PAINT.
# History this pins against:
#   - blade-400: #386 first added the stub as uint32_t; on x64 that truncated the pointer's high
#     dword, so VTableHandle's 8/24-byte reads hit 0x00000000_xxxxxxxx -> RtlMoveMemory AV ->
#     0xC000041D (VBFlexGridDemo UserControl_Initialize). Fix: uintptr_t. Repro: tests/b400_objptr_vtbl_stub.
#   - b810: a SINGLE shared stub aliased every UC to one pointer, so FlexSubclassProc reverse-lookup
#     returned the wrong instance -> DrawGrid saw Rows/Cols==0 -> blank grid (no lines, no data).
#     Fix: per-instance stub + reverse-map. Repro: tests/b810_uc_objptr_roundtrip.
# So this sentinel fails if a future edit (i) truncates the stub/self-ref to 32-bit, (ii) drops the
# per-instance owner registry / reverse-map, or (iii) forks a second vb6_ObjPtr.
# Output is ASCII (console is GBK). File must be UTF-8 BOM so PS 5.1 keeps trailing lines as comments.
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

# 1) Stub allocation must be pointer-width: calloc(0x200, sizeof(uintptr_t)).
$alloc = Count-Pat $raw 'calloc\(\s*0x200\s*,\s*sizeof\(\s*uintptr_t\s*\)\s*\)'
if ($alloc -lt 1) { $viol += ("STUB-ALLOC: expected calloc(0x200, sizeof(uintptr_t)) pointer-width stub, found {0}" -f $alloc) }

# 2) Self-reference stored as a FULL pointer (uintptr_t), never truncated to a 32-bit type.
$selfref = Count-Pat $raw '\w+\[0\]\s*=\s*\(uintptr_t\)&\w+\[1\]'
if ($selfref -lt 1) { $viol += ("STUB-SELFREF: expected <stub>[0] = (uintptr_t)&<stub>[1] full-pointer self-reference, found {0}" -f $selfref) }
$trunc = Count-Pat $raw '\w+\[0\]\s*=\s*\(\s*(uint32_t|unsigned\s+long|DWORD)\s*\)&'
if ($trunc -ne 0) { $viol += ("STUB-TRUNC: found {0} 32-bit-truncating self-reference(s) (reintroduces x64 AV)" -f $trunc) }

# 3) Per-instance ownership record + reverse-map must exist (b810 blank-grid fix).
$rectype = Count-Pat $raw '\bvb6_VtblStubRec\b'
if ($rectype -lt 1) { $viol += ("STUB-OWNERREC: vb6_VtblStubRec owner record missing (per-instance stub registry)") }
$revmap = Count-Pat $raw '\bvb6_VtblStubOwner\s*\('
if ($revmap -lt 1) { $viol += ("STUB-REVMAP: vb6_VtblStubOwner reverse-map missing (stub->instance restore for __vbaObj*)") }
$forfn = Count-Pat $raw 'vb6_vtblStubFor\s*\('
if ($forfn -lt 1) { $viol += ("STUB-ALLOCFN: vb6_vtblStubFor (per-instance alloc/lookup) missing") }

# 4) vb6_ObjPtr remains the single owner of the stub path.
$objDef = Count-Pat $raw '(?m)^uintptr_t\s+vb6_ObjPtr\s*\('
if ($objDef -ne 1) { $viol += ("OBJPTR-DEF: expected 1 'uintptr_t vb6_ObjPtr(' definition, found {0}" -f $objDef) }

# 5) No leftover global shared 32-bit stub spelling from the old buggy form.
$oldBad = Count-Pat $raw 'static\s+(uint32_t|unsigned\s+long|DWORD)\s+g_vb6VtblSafeStub'
if ($oldBad -ne 0) { $viol += ("LEGACY-32BIT-STUB: old global uint32_t stub still present ({0})" -f $oldBad) }

if ($viol.Count -gt 0) {
    Write-Host ("FAIL: objptr-vtbl-stub sentinel, {0} issue(s)" -f $viol.Count)
    foreach ($v in $viol) { Write-Host ("  " + $v) }
    exit 1
}
Write-Host "OK: ObjPtr stub is pointer-width, per-instance, reverse-mapped; no 32-bit truncation"
exit 0
