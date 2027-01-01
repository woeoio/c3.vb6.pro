# check_b984_hyperion_compat.ps1 - static gate for b984 (Hyperion.vbg C3 compile compatibility)
#
# Regression: compiling C:\...\DesktopSearchEngine\Hyperion.vbg (Engine DLL + Hyperion EXE)
# exposed these C3 gaps:
#   (1) String array element + Chr$ stayed numeric: `aKeys(i) + Chr$(30)` emitted
#       `VB6_SA_AT(BSTR,...) + vb6_CDbl(Chr$(30))` (BSTR + double, C2110/C2296) and a
#       Variant Add nested inside another Add lost Null semantics.
#   (2) Same-class Property Get returning Collection: `Items.Item(1)` / `Items.Remove 1`
#       emitted `vb6_Cls_prop_get_Items.Item((void*)me, 1)` (invalid C) because receiver
#       property getter was evaluated with asCallCallee_=true (bare getter name).
#   (3) `With Pic: Set .Picture = LoadPicture("")` fell into lvalue path taking address
#       of vb6_GetControlPicture(...) -> C2102/C2106.
#   (4) `For Each pic In picPanel` (control array) emitted vb6_hwnd_picPanel (C2065).
#   (5) Bare `Forms` in `If Forms = 1 Then` emitted undefined identifier Forms (C2065).
#   (6) Single-arg `GetObject("winmgmts:")` omitted the NULL progId arg (C2198) and the
#       chained `.ExecQuery` was not recognized as late-bound COM dispatch.
#   (7) Missing DI stubs for 21 Win32/COM APIs used by Hyperion/Engine.
#
# Assert generated code shapes + RTL stub presence; fixture builds x86.
param([string]$Root = "")
$ErrorActionPreference = 'Stop'
if ([string]::IsNullOrEmpty($Root)) { $Root = Split-Path -Parent $PSScriptRoot }
$c3 = Join-Path $Root ".build\C3.exe"
$vbp = Join-Path $Root "tests\b984_hyperion_compat\B984.vbp"
$outDir = Join-Path $Root "output\b984_hyperion_compat"
if (-not (Test-Path -LiteralPath $c3)) { Write-Host "[FAIL] no C3.exe at $c3"; exit 1 }
if (-not (Test-Path -LiteralPath $vbp)) { Write-Host "[FAIL] no fixture at $vbp"; exit 1 }
if (-not (Test-Path -LiteralPath $outDir)) { New-Item -ItemType Directory -Force -Path $outDir | Out-Null }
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
$fail = 0
function Check([string]$what, [bool]$ok, [string]$needle) {
    if ($ok) { Write-Host ("  ok   " + $what) }
    else { Write-Host ("  FAIL " + $what + "  <- " + $needle); $script:fail++ }
}
$exe = Join-Path $outDir "B984HyperionCompat.exe"
Check "build emits B984HyperionCompat.exe" (Test-Path -LiteralPath $exe) "B984HyperionCompat.exe"
$formC = Join-Path $genDir "Form984.c"
$classC = Join-Path $genDir "Class984.c"
if (-not (Test-Path -LiteralPath $formC)) { Write-Host "[FAIL] no Form984.c"; exit 1 }
if (-not (Test-Path -LiteralPath $classC)) { Write-Host "[FAIL] no Class984.c"; exit 1 }
$formText = [IO.File]::ReadAllText($formC)
$classText = [IO.File]::ReadAllText($classC)
Check "string array element + Chr$ emits BSTR_Concat" ($formText.IndexOf('vb6_BSTR_Concat(VB6_SA_AT(BSTR, aKeys, 1), vb6_Chr(30))') -ge 0) "BSTR_Concat(VB6_SA_AT(BSTR..."
Check "nested Variant Add emits nested vb6_VarAddV" ($formText.IndexOf('vb6_VarAddV(vb6_VarAddV(') -ge 0) "nested vb6_VarAddV"
Check "no BSTR + CDbl invalid Add" ($formText.IndexOf('VB6_SA_AT(BSTR, aKeys, 1) + vb6_CDbl') -lt 0) "no BSTR + CDbl"
Check "same-class Collection prop .Item uses getter receiver" ($classText.IndexOf('vb6_Class984_prop_get_Items((void*)me), L"Item"') -ge 0) "getter receiver + L\"Item\""
Check "same-class Collection prop .Remove uses getter receiver" ($classText.IndexOf('vb6_Class984_prop_get_Items((void*)me), L"Remove"') -ge 0) "getter receiver + L\"Remove\""
Check "With .Items.Add emits vb6_ComCall (not 3-arg ComGetProp)" ($formText.IndexOf('vb6_ComCall(vb6_Class984_prop_get_Items(') -ge 0 -and $formText.IndexOf('vb6_ComGetProp(vb6_Class984_prop_get_Items(') -lt 0) "vb6_ComCall(vb6_Class984_prop_get_Items(...), L\"Add\", ...)"
Check "no prop_get_X.Item literal" ($classText.IndexOf('prop_get_Items.Item') -lt 0) "no prop_get_Items.Item"
Check "With .Picture Set emits SetControlPictureFromCom" ($formText.IndexOf('vb6_SetControlPictureFromCom(_vb6_with_') -ge 0) "SetControlPictureFromCom"
Check "For Each control array emits InitCtrlArr(&vb6_arr_pic)" ($formText.IndexOf('vb6_ForEach_InitCtrlArr(&vb6_arr_pic)') -ge 0) "vb6_ForEach_InitCtrlArr(&vb6_arr_pic)"
Check "bare Forms emits vb6_Forms_Count()" ($formText.IndexOf('vb6_Forms_Count() == 1') -ge 0) "vb6_Forms_Count() == 1"
Check "GetObject single arg gets NULL progId" ($classText.IndexOf('vb6_GetObject(_own_2, NULL)') -ge 0) "vb6_GetObject(_own_2, NULL)"
Check "GetObject chain ExecQuery uses COM dispatch" ($classText.IndexOf('vb6_ComCallObject(vb6_GetObject(') -ge 0 -and $classText.IndexOf('L"ExecQuery"') -ge 0) "vb6_ComCallObject(vb6_GetObject(...), L\"ExecQuery\""
$diText = ""
foreach ($f in Get-ChildItem (Join-Path $Root "src\rtl\core\di") -Filter "*.c") {
    $diText += [IO.File]::ReadAllText($f.FullName) + "`n"
}
$diSyms = @(
    "vb6_di_SetThreadPriority", "vb6_di_SetPriorityClass", "vb6_di_GetCurrentThread", "vb6_di_CoLockObjectExternal",
    "vb6_di_RegEnumKeyExA", "vb6_di_GetFileVersionInfoSizeA", "vb6_di_GetFileVersionInfoA", "vb6_di_VerQueryValueA",
    "vb6_di_OpenSCManagerA", "vb6_di_OpenServiceA", "vb6_di_StartServiceA", "vb6_di_ControlService",
    "vb6_di_CloseServiceHandle", "vb6_di_QueryServiceStatus", "vb6_di_ChangeServiceConfigA",
    "vb6_di_GetDiskFreeSpaceExA", "vb6_di_RoundRect", "vb6_di_lstrcatA", "vb6_di_SHGetPathFromIDList",
    "vb6_di_GetFileInformationByHandle", "vb6_di_MsgWaitForMultipleObjects"
)
$missingDi = @($diSyms | Where-Object { $diText.IndexOf($_) -lt 0 })
Check "all 21 Hyperion DI stubs present" ($missingDi.Count -eq 0) ($missingDi -join ",")
if ($fail -ne 0) { Write-Host ("[FAIL] b984 hyperion compat: " + $fail + " assertion(s)"); exit 1 }
Write-Host "[OK] b984 hyperion compat"
exit 0
