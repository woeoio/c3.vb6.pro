# check_crossform_ctrl_list_authority.ps1
# Locks the AnimationForm demo fix (ledger #305, cut 65):
#   R1 single-select ListBox Selected(i) uses LB_SETCURSEL/LB_GETCURSEL;
#      multi-select keeps LB_SETSEL/LB_GETSEL
#   R2 host GetProp answers ListBox/ComboBox ListIndex/ListCount/NewIndex from
#      the same RTL owners (vb6_GetListIndex / vb6_GetListCount / vb6_GetNewIndex)
#   R3 host SetProp answers ListBox/ComboBox ListIndex via vb6_SetListIndex
#   R4 cross-form bare control in value context folds to its default property
#      (Val(frmMain.txtTime) -> vb6_GetControlText(vb6_form_ctrl_...()))
#   R5 Set RHS / object-arg / With guards keep handing the control object itself
#   R6 live fixture b816 + needles registered in tests/run_tests.ps1
#   R7 the host GetProp 438 tail is still the fallback for unknown members
# Usage: powershell -File scripts\check_crossform_ctrl_list_authority.ps1
# Exit: 0 = green, 1 = red

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$bad = @()

function Read-Utf8([string]$rel) {
    $p = Join-Path $root $rel
    if (-not (Test-Path -LiteralPath $p)) { return $null }
    return [IO.File]::ReadAllText($p, [Text.Encoding]::UTF8)
}

$listTxt = Read-Utf8 'src\rtl\core\vb6forms\vb6forms_list.c'
$getTxt  = Read-Utf8 'src\rtl\core\vb6forms\uc\detail\uc_hostmodel_getprop.inc'
$setTxt  = Read-Utf8 'src\rtl\core\vb6forms\uc\detail\uc_hostmodel_setprop.inc'
$formTxt = Read-Utf8 'src\backend\detail\expr\cgen_expr_member_form_builtin.inc'
$setletTxt = Read-Utf8 'src\backend\stmt\cgen_setlet.cpp'
$argTxt  = Read-Utf8 'src\backend\detail\expr\cgen_expr_call_arg_emit.inc'
$withTxt = Read-Utf8 'src\backend\stmt\cgen_with.cpp'
$runTxt  = Read-Utf8 'tests\run_tests.ps1'

foreach ($pair in @(
    @('vb6forms_list.c', $listTxt),
    @('uc_hostmodel_getprop.inc', $getTxt),
    @('uc_hostmodel_setprop.inc', $setTxt),
    @('cgen_expr_member_form_builtin.inc', $formTxt),
    @('cgen_setlet.cpp', $setletTxt),
    @('cgen_expr_call_arg_emit.inc', $argTxt),
    @('cgen_with.cpp', $withTxt),
    @('tests/run_tests.ps1', $runTxt))) {
    if ($null -eq $pair[1]) { $bad += ('missing source ' + $pair[0]) }
}
if ($bad.Count -gt 0) {
    $bad | ForEach-Object { Write-Host ('FAIL ' + $_) -ForegroundColor Red }
    exit 1
}

# ---- R1: single-select Selected(i) read/write ----
$mGet = [regex]::Match($listTxt, '(?s)int vb6_GetSelected\(void\* hwnd, int index\)\s*\{.*?\r?\n\}')
if (-not $mGet.Success) {
    $bad += 'R1 vb6_GetSelected function body not found'
} else {
    $b = $mGet.Value
    if ($b -notmatch 'LBS_MULTIPLESEL' -or $b.IndexOf('SendMessageW((HWND)hwnd, LB_GETCURSEL') -lt 0 -or $b.IndexOf('SendMessageW((HWND)hwnd, LB_GETSEL') -lt 0) {
        $bad += 'R1 vb6_GetSelected must branch single-select (LB_GETCURSEL) vs multi-select (LB_GETSEL)'
    }
}
$mSet = [regex]::Match($listTxt, '(?s)void vb6_SetSelected\(void\* hwnd, int index, int selected\)\s*\{.*?\r?\n\}')
if (-not $mSet.Success) {
    $bad += 'R1 vb6_SetSelected function body not found'
} else {
    $b = $mSet.Value
    if ($b -notmatch 'LBS_MULTIPLESEL' -or $b.IndexOf('SendMessageW((HWND)hwnd, LB_SETCURSEL') -lt 0 -or $b.IndexOf('SendMessageW((HWND)hwnd, LB_SETSEL') -lt 0 -or $b -notmatch 'else if \(selected\)') {
        $bad += 'R1 vb6_SetSelected must use LB_SETCURSEL for single-select and keep LB_SETSEL for multi-select'
    }
}

# ---- R2: host GetProp ListBox/ComboBox members ----
if ($getTxt -notmatch '_wcsicmp\(clsLstN, L"ListBox"\)' -or $getTxt -notmatch '_wcsicmp\(clsLstN, L"ComboBox"\)') {
    $bad += 'R2 host GetProp missing ListBox/ComboBox class gate (clsLstN)'
}
foreach ($needle in @('L"ListIndex"', 'L"ListCount"', 'L"NewIndex"',
                      'vb6_GetListIndex(obj)', 'vb6_GetListCount(obj)', 'vb6_GetNewIndex(obj)')) {
    if ($getTxt.IndexOf($needle) -lt 0) { $bad += ('R2 host GetProp missing ' + $needle) }
}

# ---- R3: host SetProp ListBox/ComboBox ListIndex ----
if ($setTxt -notmatch '_wcsicmp\(clsLstS, L"ListBox"\)' -or $setTxt -notmatch '_wcsicmp\(clsLstS, L"ComboBox"\)') {
    $bad += 'R3 host SetProp missing ListBox/ComboBox class gate (clsLstS)'
}
if ($setTxt.IndexOf('vb6_SetListIndex(obj') -lt 0 -or $setTxt.IndexOf('L"ListIndex"') -lt 0) {
    $bad += 'R3 host SetProp missing ListIndex -> vb6_SetListIndex(obj, ...)'
}

# ---- R4: cross-form bare control default-prop fold ----
$mFold = [regex]::Match($formTxt, '(?s)if \(extCtrl\) \{.*?getDefaultPropertyName\(extCtrl->controlType\).*?lastExpr_ = acc;')
if (-not $mFold.Success) {
    $bad += 'R4 external control arm has no default-property fold'
} else {
    $fb = $mFold.Value
    if ($fb -notmatch 'getControlPropReadFn\(extCtrl->controlType, defProp\)') {
        $bad += 'R4 default-prop fold must resolve the reader through getControlPropReadFn'
    }
    if ($fb -notmatch '!inMemberObjectEmit_' -or $fb -notmatch '!suppressDefaultProp_' -or $fb -notmatch '!memberLvalue_' -or $fb -notmatch '!suppressVirtDispatch_') {
        $bad += 'R4 default-prop fold must be guarded by inMemberObjectEmit/suppressDefaultProp/memberLvalue/suppressVirtDispatch'
    }
}

# ---- R5: object-context guards ----
if ($setletTxt -notmatch 'bool extFormCtrl = false;' -or $setletTxt -notmatch 'findExternalFormControl\(formSetE, maSetE\.memberName\)' -or $setletTxt -notmatch 'bareIdent \|\| ctrlArrElem \|\| extFormCtrl') {
    $bad += 'R5 Set RHS guard for cross-form control missing (cgen_setlet.cpp)'
}
if ($argTxt -notmatch 'maArg387' -or $argTxt -notmatch 'findExternalFormControl\(formArg387, maArg387\.memberName\)') {
    $bad += 'R5 object-arg guard for cross-form control missing (cgen_expr_call_arg_emit.inc)'
}
if ($withTxt -notmatch 'bool withExtCtrlX = false;' -or $withTxt -notmatch 'withCtrlArrX \|\| withExtCtrlX') {
    $bad += 'R5 With-target guard for cross-form control missing (cgen_with.cpp)'
}

# ---- R6: fixture + registration ----
foreach ($rel in @('tests\b816_crossform_ctrl_members\B816.vbp',
                   'tests\b816_crossform_ctrl_members\Fr816Main.frm',
                   'tests\b816_crossform_ctrl_members\Fr816Test.frm')) {
    if (-not (Test-Path -LiteralPath (Join-Path $root $rel))) { $bad += ('R6 missing fixture ' + $rel) }
}
if ($runTxt.IndexOf('b816_crossform_ctrl_members') -lt 0) {
    $bad += 'R6 tests/run_tests.ps1 does not register b816_crossform_ctrl_members'
}
foreach ($needle in @('B816-SEL0=1', 'B816-SEL1=0', 'B816-IDX0=0', 'B816-COUNT=2', 'B816-STILL=0',
                      'B816-XIDX=0', 'B816-XCOUNT=2', 'B816-XVAL=11', 'B816-XSET=1', 'B816-DONE')) {
    if ($runTxt.IndexOf($needle) -lt 0) { $bad += ('R6 run_tests.ps1 missing needle ' + $needle) }
}

# ---- R7: unknown members still fall through to 438 ----
if ($getTxt.IndexOf('vb6_ho_report438(L"GetProp", name, obj)') -lt 0) {
    $bad += 'R7 host GetProp lost the 438 fallback tail'
}

if ($bad.Count -gt 0) {
    Write-Host ('FAIL crossform_ctrl_list_authority: ' + $bad.Count + ' violation(s)') -ForegroundColor Red
    $bad | ForEach-Object { Write-Host ('  - ' + $_) -ForegroundColor Red }
    exit 1
}
Write-Host 'PASS crossform_ctrl_list_authority (R1..R7)' -ForegroundColor Green
exit 0
