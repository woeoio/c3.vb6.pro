# check_b974_newenumof.ps1 - static gate for b974: NewEnumOf(Me) generic enumerator (ledger #308, cut 549)
#
# Fixture tests\b974_newenumof\B974.vbp: EItems.cls with Count / Item (VB_UserMemId=0) / Add, and
#   Public Function NewEnum() As IEnumVARIANT  (VB_UserMemId = -4, VB_MemberFlags = "40")
#       Set NewEnum = NewEnumOf(Me)
# i.e. no Collection, no hand-built vtable (VTableHandle.bas style) - just the one-line builtin.
#
# Asserts:
#   (1) fixture builds (x86 ActiveX DLL)
#   (2) EItems.c emits the generic-enumerator call: vb6_EnumVariant_FromDispatchOwned( ... FromBorrowedInstance(FindCoClassDesc("EItems"), me) )
#   (3) dll_entry.c IDispatch table keeps NewEnum -> -4 and Item -> 0 (same numbers as the .tlb)
#   (4) runtime (best effort, needs regsvr32): a 32-bit VBScript For Each over CreateObject("B974.EItems") yields count=3 iterated=3
param([string]$Root = "")
$ErrorActionPreference = 'Stop'
if ([string]::IsNullOrEmpty($Root)) { $Root = Split-Path -Parent $PSScriptRoot }
$c3 = Join-Path $Root ".build\C3.exe"
$vbp = Join-Path $Root "tests\b974_newenumof\B974.vbp"
$outDir = Join-Path $Root "output"
if (-not (Test-Path -LiteralPath $c3)) { Write-Host "[FAIL] no C3.exe at $c3"; exit 1 }
if (-not (Test-Path -LiteralPath $vbp)) { Write-Host "[FAIL] no fixture at $vbp"; exit 1 }
$prevEap = $ErrorActionPreference
$ErrorActionPreference = 'Continue'
$out = & $c3 $vbp --arch x86 --output-dir $outDir --keep-for-debug 2>&1
$ErrorActionPreference = $prevEap
if ($LASTEXITCODE -ne 0) {
    Write-Host ("[FAIL] fixture build exit=" + $LASTEXITCODE)
    $out | Select-Object -Last 15 | ForEach-Object { Write-Host $_ }
    exit 1
}
$genDir = $null
foreach ($line in $out) {
    $t = "$line"
    $at = $t.IndexOf("intermediates kept at: ")
    if ($at -ge 0) { $genDir = $t.Substring($at + 23).Trim(); break }
}
if (-not $genDir) { Write-Host "[FAIL] no intermediates dir in output"; exit 1 }
$eItemsC = Join-Path $genDir "EItems.c"
$dllEntryC = Join-Path $genDir "dll_entry.c"
if (-not (Test-Path -LiteralPath $eItemsC)) { Write-Host "[FAIL] no EItems.c under $genDir"; exit 1 }
if (-not (Test-Path -LiteralPath $dllEntryC)) { Write-Host "[FAIL] no dll_entry.c under $genDir"; exit 1 }
$cText = [IO.File]::ReadAllText($eItemsC)
$dText = [IO.File]::ReadAllText($dllEntryC)
$fail = 0
function Check([string]$what, [bool]$ok, [string]$needle) {
    if ($ok) { Write-Host ("  ok   " + $what) }
    else { Write-Host ("  FAIL " + $what + "  <- " + $needle); $script:fail++ }
}
$n1 = 'vb6_EnumVariant_FromDispatchOwned((void*)vb6_ComObject_FromBorrowedInstance(vb6_FindCoClassDesc("EItems"), (void*)(me)))'
Check "EItems.c: NewEnumOf emits generic enumerator call" ($cText.IndexOf($n1) -ge 0) $n1
$n2 = 'vb6_EnumVariant_FromDispatchOwned'
Check "EItems.c: no leftover Collection path" ($cText.IndexOf("vb6_ComGetObjectProp(me->m_coll") -lt 0) "m_coll"
$n3 = '{ L"NewEnum", -4, 1, vb6_disp_EItems_NewEnum_invoke'
Check "dll_entry.c: NewEnum dispId -4" ($dText.IndexOf($n3) -ge 0) $n3
$n4 = '{ L"Item", 0, 2, vb6_disp_EItems_Item_get_invoke'
Check "dll_entry.c: Item dispId 0 (DISPID_VALUE)" ($dText.IndexOf($n4) -ge 0) $n4
# optional runtime proof: register x86 DLL and let 32-bit VBScript drive For Each (IEnumVARIANT from our kernel)
$dll = Join-Path $outDir "B974.dll"
if (Test-Path -LiteralPath $dll) {
    $regsvr = Join-Path $env:WINDIR "SysWOW64\regsvr32.exe"
    $cscript = Join-Path $env:WINDIR "SysWOW64\cscript.exe"
    if ((Test-Path -LiteralPath $regsvr) -and (Test-Path -LiteralPath $cscript)) {
        $prevEap2 = $ErrorActionPreference
        $ErrorActionPreference = 'Continue'
        & $regsvr /s $dll | Out-Null
        $rc = $LASTEXITCODE
        if ($rc -eq 0) {
            $vbs = Join-Path $env:TEMP "c3_b974_enum_probe.vbs"
            $body = "Dim o, x, n`r`nSet o = CreateObject(""B974.EItems"")`r`no.Add o : o.Add o : o.Add o`r`nn = 0`r`nFor Each x In o`r`n  n = n + 1`r`nNext`r`nWScript.Echo ""count="" & o.Count & "" iterated="" & n`r`n"
            [IO.File]::WriteAllText($vbs, $body, [Text.Encoding]::ASCII)
            $runOut = (& $cscript //nologo $vbs 2>&1 | Out-String).Trim()
            & $regsvr /s /u $dll | Out-Null
            $ErrorActionPreference = $prevEap2
            Check ("runtime For Each: " + $runOut) ($runOut -eq "count=3 iterated=3") "count=3 iterated=3"
        } else {
            $ErrorActionPreference = $prevEap2
            Write-Host ("  skip runtime: regsvr32 exit=" + $rc)
        }
    } else {
        Write-Host "  skip runtime: no 32-bit regsvr32/cscript"
    }
} else {
    Write-Host "  skip runtime: no B974.dll in output dir"
}
if ($fail -ne 0) { Write-Host ("[FAIL] b974 newenumof: " + $fail + " assertion(s)"); exit 1 }
Write-Host "[OK] b974 newenumof"
exit 0
