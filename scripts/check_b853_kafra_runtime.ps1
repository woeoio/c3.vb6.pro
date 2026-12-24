# check_b853_kafra_runtime.ps1 - KafraDesk 本地运行期阻塞修复 (账 #b853)
#
# 病因 (逐项试跑暴露):
#   - modAFS.SetAlwaysOnTop(target As Form): target.Left / 15 被 inferExprType 误判为
#     内置 Left$ 字符串函数 ⇒ vb6_NumVal(vb6_ComGetIntProp(...)) ⇒ 运行期错误 13;
#   - Form_Activate 早于 0x7FF0 延迟 Form_Load ⇒ frmPopup 的 me/curMsg 未就绪;
#   - 窗体 Implements WinSubHook.iSubclass + `Subclass Me.hWnd, Me`: 接口单例缺失且 Me
#     发成 &vb6_hwnd_<F> ⇒ cSubclass 里 ObjPtr(Owner) 解引用 HWND 崩 AV;
#   - 宿主模型缺 Icon / Picture 读侧、ScaleMode 写侧、ListView.Arrange、ByRef String
#     形态的 Parent.Controls(name) 查找 ⇒ 438/丢失皮肤资源。
#
# 判据:
#   R1 As Form 形参属性类型推断 (formObjFormals_) 不把 Left 当字符串函数;
#   R2 WM_ACTIVATE 派发前等 vb6_formLoaded_<F> (Form_Load 存在时);
#   R3 窗体 legacy COM 接口单例 + Me 实参改交 vb6_comiface_<F>_<I>;
#   R4 宿主模型运行期补口 (Icon/Picture/ScaleMode/Controls ByRef/ListView.Arrange);
#   R5 夹具 b853_kafra_runtime 在位且 run_tests.ps1 已登记静态门与 emit 正/反针。
#
# 用法: powershell -File scripts\check_b853_kafra_runtime.ps1 ; 退出码 0=全绿

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
if ($env:C3_CHECK_ROOT) { $root = $env:C3_CHECK_ROOT }

$state    = Join-Path $root 'src\backend\detail\util\cgen_state.inc'
$utilCtrl = Join-Path $root 'src\backend\cgen_util_ctrl.cpp'
$declProc = Join-Path $root 'src\backend\decl\cgen_decl_proc.cpp'
$declFunc = Join-Path $root 'src\backend\decl\cgen_decl_func.cpp'
$declProp = Join-Path $root 'src\backend\decl\cgen_decl_prop.cpp'
$dispatch = Join-Path $root 'src\backend\detail\module\cgen_form_wndproc_dispatch.inc'
$ifaceCpp = Join-Path $root 'src\backend\module\cgen_iface_vtbl.cpp'
$helpers  = Join-Path $root 'src\backend\detail\util\cgen_helpers.inc'
$openInc  = Join-Path $root 'src\backend\detail\base\cgen_base_generate_c_open.inc'
$argEmit  = Join-Path $root 'src\backend\detail\expr\cgen_expr_call_arg_emit.inc'
$ucDir    = Join-Path $root 'src\rtl\core\vb6forms\uc\detail'
$getprop  = Join-Path $ucDir 'uc_hostmodel_getprop.inc'
$setprop  = Join-Path $ucDir 'uc_hostmodel_setprop.inc'
$callInc  = Join-Path $ucDir 'uc_hostmodel_call.inc'
$lvC      = Join-Path $root 'src\rtl\core\vb6forms\vb6forms_listview.c'
$runner   = Join-Path $root 'tests\run_tests.ps1'
$vbp      = Join-Path $root 'tests\b853_kafra_runtime\B853.vbp'
$frm      = Join-Path $root 'tests\b853_kafra_runtime\F.frm'
$bas      = Join-Path $root 'tests\b853_kafra_runtime\b853.bas'
$cls      = Join-Path $root 'tests\b853_kafra_runtime\CHookShim.cls'
$tlb      = Join-Path $root 'tests\b853_kafra_runtime\WinSubHook.tlb'

$script:red = 0
function Read-Text($p) { return [System.IO.File]::ReadAllText($p) }
function Has($what, $cond) {
    if ($cond) { Write-Host ("  ok   " + $what) -ForegroundColor Green }
    else { Write-Host ("  RED  " + $what) -ForegroundColor Red; $script:red++ }
}

$st = Read-Text $state
Has "R1 cgen_state 登记 formObjFormals_" ($st.Contains('formObjFormals_'))
$uc = Read-Text $utilCtrl
Has "R1 ctrlTypeOfMemberObject 识别 As Form 形参" ($uc.Contains('formObjFormals_.count(name)'))
$dp = Read-Text $declProc
$df = Read-Text $declFunc
$dr = Read-Text $declProp
Has "R1 三个过程入口登记/清空 formObjFormals_" (
    $dp.Contains('formObjFormals_.clear()') -and $df.Contains('formObjFormals_.clear()') -and
    $dr.Contains('formObjFormals_.clear()') -and $dp.Contains('formObjFormals_.insert') -and
    $df.Contains('formObjFormals_.insert') -and $dr.Contains('formObjFormals_.insert'))

$ds = Read-Text $dispatch
Has "R2 WM_ACTIVATE 派发门等 vb6_formLoaded_<F>" (
    $ds.Contains('case WM_ACTIVATE: {') -and $ds.Contains('if (!vb6_formLoaded_" + cIdent(formName) + ") break;'))

$iv = Read-Text $ifaceCpp
Has "R3 emitFormLegacyComIfaceImplTables 定义 (legacy 单例 + stdcall thunk + vtable)" (
    $iv.Contains('void CCodeGen::emitFormLegacyComIfaceImplTables(') -and
    $iv.Contains('vb6_comiface_') -and $iv.Contains('vb6_comobj_') -and $iv.Contains('vb6_comvtbl_'))
$hl = Read-Text $helpers
Has "R3 cgen_helpers 声明 emitFormLegacyComIfaceImplTables" ($hl.Contains('emitFormLegacyComIfaceImplTables'))
$op = Read-Text $openInc
Has "R3 generate_c_open 调用 legacy form iface 发射" (
    $op.Contains('emitFormLegacyComIfaceImplTables(module)') -and $op.Contains('isFormModule_'))
$ae = Read-Text $argEmit
Has "R3 Me 传给 legacy COM 接口形参改交共享单例" (
    $ae.Contains('vb6_comiface_') -and $ae.Contains('cParamTypedComIfaceCType(calleeParams[i])'))
Has "R3 Me 实参分支按末段名匹配 Implements (WinSubHook.iSubclass)" (
    $ae.Contains('ifaceShortLow') -and $ae.Contains('formImplIfaces_'))

$gp = Read-Text $getprop
Has "R4 宿主 GetProp 支持 Icon" ($gp.Contains('L"Icon"') -and $gp.Contains('WM_GETICON'))
Has "R4 宿主 GetProp 支持 Picture (AddRef IPictureDisp)" (
    $gp.Contains('L"Picture"') -and $gp.Contains('vb6_GetControlPicture(obj)') -and $gp.Contains('AddRef'))
$sp = Read-Text $setprop
Has "R4 宿主 SetProp 支持 ScaleMode (与读侧成对)" ($sp.Contains('L"ScaleMode"') -and $sp.Contains('vb6_SetScaleMode'))
Has "R4 宿主 SetProp 支持 ListView.Arrange" ($sp.Contains('vb6_ListView_SetArrange'))
$gp2 = $gp
Has "R4 宿主 GetProp 支持 ListView.Arrange" ($gp2.Contains('vb6_ListView_GetArrange'))
$ci = Read-Text $callInc
Has "R4 宿主 Controls(name) 改走 variantToBstr (认 ByRef BSTR)" (
    $ci.Contains('vb6_ho_variantToBstr(a)') -and $ci.Contains('vb6_UC_ControlsItemByName'))
$lv = Read-Text $lvC
Has "R4 ListView Arrange 存属性并下发 LVM_ARRANGE" (
    $lv.Contains('vb6_ListView_SetArrange') -and $lv.Contains('LVM_ARRANGE') -and
    $lv.Contains('vb6_ListView_GetArrange'))

Has "R5 B853.vbp 在位" (Test-Path -LiteralPath $vbp)
Has "R5 F.frm 在位" (Test-Path -LiteralPath $frm)
Has "R5 b853.bas 在位" (Test-Path -LiteralPath $bas)
Has "R5 CHookShim.cls 在位" (Test-Path -LiteralPath $cls)
Has "R5 vendored WinSubHook.tlb 在位" (Test-Path -LiteralPath $tlb)
$rt = Read-Text $runner
Has "R5 run_tests 登记静态门" ($rt.Contains('check_b853_kafra_runtime.ps1'))
Has "R5 run_tests 登记夹具" ($rt.Contains('b853_kafra_runtime\B853.vbp'))
Has "R5 run_tests 正针 legacy Me 实参/加载门/类型推断" (
    $rt.Contains('vb6_b853_HookIt(&vb6_comiface_F_iSubclass);') -and
    $rt.Contains('static vb6_ComIface_iSubclass* vb6_comiface_F_iSubclass') -and
    $rt.Contains('if (!vb6_formLoaded_F) break;') -and
    $rt.Contains('vb6_Num_Div((double)(vb6_ComGetIntProp((*target), L"Left")), (double)(15))'))
Has "R5 run_tests 反针 (旧 HWND 实参 / 旧 NumVal 误判)" (
    $rt.Contains('vb6_b853_HookIt(&vb6_hwnd_F)') -and
    $rt.Contains('vb6_NumVal(vb6_ComGetIntProp((*target)'))

if ($script:red -gt 0) { Write-Host ("FAILED (" + $script:red + " 项)") -ForegroundColor Red; exit 1 }
Write-Host "PASS: b853 KafraDesk 运行期修复 + 夹具/登记在位" -ForegroundColor Green
exit 0