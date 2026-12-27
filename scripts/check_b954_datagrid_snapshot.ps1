# check_b954_datagrid_snapshot.ps1 - MSDataGridLib.DataGrid ADO snapshot + late-bind gates
#
# Rules:
#   R1 RTL pseudo IDispatch: dgGetIDs has REFIID; Columns.Item returns a Column through
#      dgGetObjFor so lpVtbl is installed; Column.Width (DISPID 1) is not shadowed by
#      the default-member branch (only DISPID_VALUE 0).
#   R2 RTL snapshot/host surface: SetDataSourceObj, hWnd/Bookmark/Columns/SelBookmarks,
#      RowContaining/RowBookmark/ColContaining/Scroll, design props, legacy Bind kept.
#   R3 cgen/late-bind fixes: Variant wrappers, DataGrid DataSource object, UC design
#      child creation, UDT object-field calls, SendMessageA WM_SETTEXT ANSI bridge,
#      constant arithmetic folding.
#   R4 fixture + harness: tests\b954_datagrid_ado_snapshot + x64/x86 Test-Vbp needles.
#
# Usage: powershell -File scripts\check_b954_datagrid_snapshot.ps1 [-Root <dir>]  (PASS = exit 0)

param([string]$Root = "")
$ErrorActionPreference = 'Stop'
if ($Root -eq "") { $Root = Split-Path -Parent $PSScriptRoot }
$fail = @()

function Read-Root([string]$rel) {
    $p = Join-Path $Root $rel
    if (-not (Test-Path -LiteralPath $p)) { $script:fail += ("missing " + $rel); return "" }
    return [System.IO.File]::ReadAllText($p)
}
function Need-AtLeast([string]$what, [string]$t, [string]$lit, [int]$n) {
    if ($t.Length -eq 0) { $script:fail += ("$what source empty"); return }
    $c = ([regex]::Matches($t, [regex]::Escape($lit))).Count
    if ($c -lt $n) { $script:fail += ("$what expected >=$n occurrence(s) of [$lit], got $c") }
}
function Need-Absent([string]$what, [string]$t, [string]$lit) {
    if ($t.Length -eq 0) { return }
    if ($t.IndexOf($lit) -ge 0) { $script:fail += ("$what forbidden text still present: [$lit]") }
}

$gridC = Read-Root 'src\rtl\core\vb6forms\vb6forms_grid.c'
$propCtrlH = Read-Root 'src\rtl\core\vb6forms\vb6forms_prop_ctrl.h'
$user32Stubs = Read-Root 'src\rtl\core\di\vb6_di_user32_stubs.c'
$cgenCall = Read-Root 'src\backend\stmt\cgen_call.cpp'
$cgenForm = Read-Root 'src\backend\module\cgen_form.cpp'
$cgenMember = Read-Root 'src\backend\detail\expr\cgen_expr_call_callee_member.inc'
$cgenBin = Read-Root 'src\backend\expr\cgen_expr_binary.cpp'
$cgenBinUtil = Read-Root 'src\backend\expr\cgen_expr_binary_util.cpp'
$classtype = Read-Root 'src\backend\cgen_util_classtype.cpp'
$ctrlCpp = Read-Root 'src\backend\cgen_util_ctrl.cpp'
$semReg = Read-Root 'src\semantics\semantic_analyzer_register.cpp'
$hostCallInc = Read-Root 'src\rtl\core\vb6forms\uc\detail\uc_hostmodel_call.inc'
$hostGetInc = Read-Root 'src\rtl\core\vb6forms\uc\detail\uc_hostmodel_getprop.inc'
$hostSetInc = Read-Root 'src\rtl\core\vb6forms\uc\detail\uc_hostmodel_setprop.inc'
$driverCompile = Read-Root 'src\driver\driver_compile.cpp'
$fixture = Read-Root 'tests\b954_datagrid_ado_snapshot\B954Form.frm'
$vbgFixture = Read-Root 'tests\b954_datagrid_ado_snapshot\B954DataGrid.vbg'
$noOcxVbp = Read-Root 'tests\b954_datagrid_ado_snapshot\B954DataGridNoOcx.vbp'
$harness = Read-Root 'tests\run_tests.ps1'

# R1 pseudo IDispatch / Column vtable / DISPID collision
Need-AtLeast 'R1 fake vtbl' $gridC 'static const IDispatchVtbl g_dgObjVtbl' 1
Need-AtLeast 'R1 GetIDs has REFIID' $gridC 'static HRESULT STDMETHODCALLTYPE dgGetIDs(IDispatch* self, REFIID riid' 1
Need-AtLeast 'R1 GetObjFor forward decl' $gridC 'static DgObj* dgGetObjFor(struct vb6_Grid* g, int kind, int index);' 1
Need-AtLeast 'R1 GetObjFor installs vtbl' $gridC 'o->lpVtbl = &g_dgObjVtbl;' 1
Need-AtLeast 'R1 Column via GetObjFor' $gridC 'dgSetObj(res, dgGetObjFor(g, DG_KIND_COLUMN, idx));' 1
$colStart = $gridC.IndexOf('static HRESULT dgColInvoke')
$colEnd = $gridC.IndexOf('static HRESULT STDMETHODCALLTYPE dgInvoke')
if ($colStart -ge 0 -and $colEnd -gt $colStart) {
    $colBody = $gridC.Substring($colStart, $colEnd - $colStart)
    if ($colBody.IndexOf('|| id == 1') -ge 0) {
        $script:fail += 'R1 Column default member must not shadow Width (DISPID 1)'
    }
} else {
    $script:fail += 'R1 dgColInvoke block not found'
}
Need-AtLeast 'R1 Column.Width case' $gridC 'case 1: /* Width */' 1
Need-AtLeast 'R1 Column default only' $gridC 'if (id == DISPID_VALUE) {' 1
Need-AtLeast 'R1 SelBookmarks kind' $gridC '#define DG_KIND_SELBOOKMARK' 1

# R2 snapshot + host dispatch
Need-AtLeast 'R2 snapshot cells' $gridC 'cells[VB6_GRID_MAXROW][VB6_GRID_MAXCOL][VB6_GRID_CELLW]' 1
Need-AtLeast 'R2 DataSource object setter' $gridC 'void vb6_DataGrid_SetDataSourceObj(void* hwnd, void* obj)' 1
Need-AtLeast 'R2 HostGetProp' $gridC 'int32_t vb6_DataGrid_HostGetProp(void* obj, const wchar_t* name, void* outV)' 1
Need-AtLeast 'R2 HostSetProp' $gridC 'int32_t vb6_DataGrid_HostSetProp(void* obj, const wchar_t* name, const void* inV)' 1
Need-AtLeast 'R2 HostCall' $gridC 'int32_t vb6_DataGrid_HostCall(void* obj, const wchar_t* name, int32_t argc, void** argv, void* outV)' 1
Need-AtLeast 'R2 hWnd prop' $gridC '_wcsicmp(name, L"hWnd") == 0' 1
Need-AtLeast 'R2 Columns prop' $gridC '_wcsicmp(name, L"Columns") == 0' 1
Need-AtLeast 'R2 SelBookmarks prop' $gridC '_wcsicmp(name, L"SelBookmarks") == 0' 1
Need-AtLeast 'R2 Bookmark set' $gridC '_wcsicmp(name, L"Bookmark") == 0' 2
Need-AtLeast 'R2 RowBookmark method' $gridC '_wcsicmp(name, L"RowBookmark") == 0' 1
Need-AtLeast 'R2 RowContaining method' $gridC '_wcsicmp(name, L"RowContaining") == 0' 1
Need-AtLeast 'R2 ColContaining method' $gridC '_wcsicmp(name, L"ColContaining") == 0' 1
Need-AtLeast 'R2 Scroll method' $gridC '_wcsicmp(name, L"Scroll") == 0' 1
Need-AtLeast 'R2 design props' $gridC 'void vb6_DataGrid_SetDesignProps(' 1
Need-AtLeast 'R2 legacy Bind' $gridC 'void vb6_DataGrid_Bind(' 1
Need-AtLeast 'R2 header HostCall' $propCtrlH 'vb6_DataGrid_HostCall' 1
Need-AtLeast 'R2 header SetDataSourceObj' $propCtrlH 'vb6_DataGrid_SetDataSourceObj' 1

# R3 cgen / late-bind / ANSI bridge / constants
Need-AtLeast 'R3 DataSource object type' $ctrlCpp 'if (p == "datasource") return Vb6Type::Object;' 1
Need-AtLeast 'R3 DataSource getter' $ctrlCpp '"vb6_DataGrid_GetDataSourceObj"' 1
Need-AtLeast 'R3 DataSource setter' $ctrlCpp '"vb6_DataGrid_SetDataSourceObj"' 1
Need-AtLeast 'R3 control field ctype' $classtype 'if (controlTypeFromName(tn) != FrmControlType::Unknown) return "void*";' 1
Need-AtLeast 'R3 UDT obj method expr' $cgenMember 'UDT' 1
Need-AtLeast 'R3 UDT raw-vtable guard expr' $cgenMember 'udtFieldIsRawVtableCom(ownerUdt, Symbol::toLower(inner.memberName))' 1
Need-AtLeast 'R3 UDT noarg call' $cgenCall '/* UDT' 1
Need-AtLeast 'R3 UDT raw-vtable guard stmt' $cgenCall 'udtFieldIsRawVtableCom(ownerUdt, Symbol::toLower(innerSt.memberName))' 1
Need-AtLeast 'R3 raw-vtable helper decl' (Read-Root 'src\backend\detail\util\cgen_helpers.inc') 'bool udtFieldIsRawVtableCom(const std::string& udtCType' 1
Need-AtLeast 'R3 raw-vtable helper impl' $classtype 'bool CCodeGen::udtFieldIsRawVtableCom(' 1
Need-AtLeast 'R3 raw-vtable symbol guard' $classtype 'isRawVtableSymbol(refSym)' 1
Need-AtLeast 'R3 wrap prefix ComCall' $cgenBin 'e.rfind("vb6_ComCall(", 0) == 0 || e.rfind("vb6_ComCallByDispid(", 0) == 0' 2
Need-AtLeast 'R3 VariantFromComResult' $cgenBin 'return "vb6_VariantFromComResult(" + e + ")";' 1
Need-AtLeast 'R3 SelStart Variant unwrap' $cgenBinUtil 'vb6_VariantToLong(vb6_VariantFromValue(' 1
Need-AtLeast 'R3 UC DataGrid child' $cgenForm 'child.controlType == FrmControlType::DataGrid' 1
Need-AtLeast 'R3 UC DataGrid class' $cgenForm 'vb6_RegisterDataGridClass' 1
Need-AtLeast 'R3 UC DataGrid design' $cgenForm 'vb6_DataGrid_SetDesignProps' 1
Need-AtLeast 'R3 SendMessageA WM_SETTEXT' $user32Stubs 'wMsg == 12 && lParam' 1
Need-AtLeast 'R3 SendMessageA ANSI' $user32Stubs 'WideCharToMultiByte(CP_ACP, 0, (const wchar_t*)lParam' 1
Need-AtLeast 'R3 constant arithmetic fold' $semReg 'case BinaryOp::IntDiv: v43 = l43 / r43; break;' 1
Need-AtLeast 'R3 UC host call DataGrid' $hostCallInc 'vb6_DataGrid_HostCall' 1
Need-AtLeast 'R3 UC host get DataGrid' $hostGetInc 'vb6_DataGrid_HostGetProp' 1
Need-AtLeast 'R3 UC host set DataGrid' $hostSetInc 'vb6_DataGrid_HostSetProp' 1
Need-AtLeast 'R3 DataGrid method fallback' $ctrlCpp 'if (ctrlType == FrmControlType::DataGrid)' 1
Need-AtLeast 'R3 DataGrid RowBookmark method' $ctrlCpp 'memberLower == "rowbookmark"' 1
Need-AtLeast 'R3 DataGrid RowContaining method' $ctrlCpp 'memberLower == "rowcontaining"' 1
Need-AtLeast 'R5 vbg startup key' $driverCompile 'key == "startupproject"' 1
Need-AtLeast 'R5 vbg project fallback' $driverCompile 'startup = firstProject;' 1
Need-AtLeast 'R5 vbg extension' $driverCompile '".VBG"' 1

# R4 fixture + harness needles
Need-AtLeast 'R4 fixture DataGrid' $fixture 'Begin MSDataGridLib.DataGrid DG' 1
Need-AtLeast 'R4 fixture ADO recordset' $fixture 'Set rs = New ADODB.Recordset' 1
Need-AtLeast 'R4 fixture DataSource set' $fixture 'Set DG.DataSource = rs' 1
Need-AtLeast 'R4 fixture rows' $fixture 'For i = 0 To 20' 1
Need-AtLeast 'R4 fixture columns count' $fixture 'DG.Columns.Count' 1
Need-AtLeast 'R4 fixture selbookmarks' $fixture 'sb.Add 3' 1
Need-AtLeast 'R4 fixture done' $fixture 'B954-DONE' 1
Need-Absent 'R4 no-OCX fixture omits MSDATGRD typelib' $noOcxVbp 'MSDATGRD.OCX'
Need-AtLeast 'R4 no-OCX fixture form' $noOcxVbp 'Form=B954Form.frm' 1
Need-AtLeast 'R4 vbg startup' $vbgFixture 'StartupProject=B954DataGrid.vbp' 1
Need-AtLeast 'R4 harness x64' $harness "Test-Vbp 'b954_datagrid_ado_snapshot'" 1
Need-AtLeast 'R4 harness x86' $harness '"$Tests\b954_datagrid_ado_snapshot\B954DataGrid.vbp" $b954Needles -Arch ''x86''' 1
Need-AtLeast 'R4 harness vbg' $harness 'b954_datagrid_vbg_group' 2
Need-AtLeast 'R4 harness no-ocx x64' $harness "Test-Vbp 'b954_datagrid_no_ocx_tlb'" 1
Need-AtLeast 'R4 harness no-ocx x86' $harness "Test-Vbp 'b954_datagrid_no_ocx_tlb_x86'" 1
Need-AtLeast 'R4 harness needles' $harness "'B954-SB2=3'" 1
Need-AtLeast 'R4 harness static' $harness 'Test-DataGridSnapshotCompat' 2

if ($fail.Count -gt 0) {
    $fail | ForEach-Object { Write-Host ("FAIL: " + $_) }
    Write-Host ("b954_datagrid_snapshot: FAIL (" + $fail.Count + ")")
    exit 1
}
Write-Host "b954_datagrid_snapshot: PASS"
exit 0