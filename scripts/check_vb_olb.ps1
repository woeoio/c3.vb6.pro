# check_vb_olb.ps1 - VB6 runtime type library "VB" (vb6.olb) coverage + 64-bit handle width (b990)
#
# Source of truth: C:\Program Files (x86)\VB6Mini\bin\vb6.olb (the library VB6 Object
# Browser shows as "VB", 98 types: VBGlobal/Global, Licenses/LicenseInfo,
# VBControlExtender/_VBControlExtender, Control, ___MSJetSQLHelp and the design-time
# control interfaces). The runtime surface added in b990:
#   - VB.<member> and VB.Global lower to the same runtime globals / Global coclass
#     singleton (16 VBGlobal members in src/common/vb_global_members.hpp).
#   - Licenses 1-based collection (Add/Count/Item/Remove/Clear, LicenseInfo.ProgId/Key).
#   - 64-bit pointer width: handles/pointers (hWnd/hDC/hInstance/ActiveControl/ActiveForm/
#     Clipboard.GetData/StdPicture.Handle) are pointer-wide on x64, never VB6's 32-bit Long.
#
# Rules:
#   R1 vb_global_members.hpp is the single 16-member authority (vb/vb6 qualifier).
#   R2 semantic/type resolution: vb/vb6 qualifier accepted; vb6.olb object types -> Object.
#   R3 codegen lowering: VB.<member>, VB.Global, Licenses object/call, legacy aliases.
#   R4 RTL: VBGlobal dispatch covers all 16 members; Licenses/LicenseInfo singletons.
#   R5 64-bit handle width: Screen/Printer handle types, LongPtr COM pack, LongPtr VarCmp,
#      App.hInstance VT_I8, Clipboard.GetData/StdPicture.Handle VT_I8, host model hWnd/hDC/Icon.
#   R6 fixture + harness registration.
#   R7 b992 VB.Global late-bound Screen/Printer/Forms/Printers IDispatch singletons
#      (handles x64 VT_I8; TypeName Screen/Printer/Forms/Printers; fixture b992).
#   R8 b993 Forms/Printers _NewEnum: DISPID -4 handled by named dispatch, IEnumVARIANT
#      results (Forms = wrapped host objects, Printers = Printer singleton); fixture b993.
#   R9 b994 remaining boundaries: Licenses._NewEnum, late-bound Printer draw methods
#      (PSet/Line/Circle/Point/Cls), raw Set x = Screen/Printer/Printers returning
#      IDispatch singletons, Printers.Count/Item/_NewEnum via EnumPrintersW with
#      per-index Printer objects; fixture b994.
#   R10 b995 _Printer optional members (KillDoc/PaintPicture/ScaleX/ScaleY/
#      TextWidth/TextHeight) static + late-bound; fixture b995.
#   R11 b996 _Printer remaining read-only properties (Page/FontCount/Fonts/
#      TwipsPerPixelX/Y/DriverName) + Scale custom coordinate system (Scale method,
#      ScaleLeft/Top/Width/Height, ScaleMode read/write) + Font*/drawing/setup props,
#      static Printer.<member> and late-bound IDispatch; fixture b996.
#   R12 b997 remaining boundary fixes: per-slot Printer state for Printers(i) pool
#      objects (own device/DC/job/state via printerDispInvoke slot switch), setup props
#      -> DEVMODE + Zoom world transform, DrawStyle/FillStyle/FillColor/DrawMode
#      consumed by PSet/Line/Circle, Font HFONT in drawing/PaintPicture, Set x = Forms
#      -> Forms collection object; fixture b997.
#   R13 b998 remaining bounds: per-device Printer Fonts/FontCount cache,
#      IPicture Zoom raster layer (get_Type split, master 32bpp DIB, resampled
#      cache, HALFTONE/GDI+ Bicubic/nearest, 150ms refine, scroll offset,
#      metafile + printer DC exceptions), wide-pen DrawStyle dashed self-draw;
#      fixture b998.
#
# Usage: powershell -File scripts\check_vb_olb.ps1   (PASS = exit 0)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot

function Read-Text([string]$rel) {
    $p = Join-Path $root $rel
    if (-not (Test-Path -LiteralPath $p)) { Write-Host ("FAIL missing: " + $rel); exit 1 }
    return [System.IO.File]::ReadAllText($p)
}

$bad = @()
$memH   = Read-Text 'src\common\vb_global_members.hpp'
$semU   = Read-Text 'src\semantics\semantic_analyzer_util.cpp'
$typeSys = Read-Text 'src\semantics\type_system.cpp'
$fnInc  = Read-Text 'src\semantics\builtin\builtin_funcs.inc'
$memCpp = Read-Text 'src\backend\expr\cgen_expr_member.cpp'
$callCpp = Read-Text 'src\backend\expr\cgen_expr_call.cpp'
$identTbl = Read-Text 'src\backend\detail\expr\cgen_expr_ident_builtin_table.inc'
$identDisp = Read-Text 'src\backend\detail\expr\cgen_expr_ident_dispatch.inc'
$formInc = Read-Text 'src\backend\detail\expr\cgen_expr_member_form_builtin.inc'
$calleeInc = Read-Text 'src\backend\detail\expr\cgen_expr_call_callee_ident.inc'
$retTbl = Read-Text 'src\backend\detail\expr\cgen_builtin_return_type_table.inc'
$utilCom = Read-Text 'src\backend\cgen_util_com.cpp'
$utilType = Read-Text 'src\backend\cgen_util_type.cpp'
$binCpp = Read-Text 'src\backend\expr\cgen_expr_binary.cpp'
$rtlCom = Read-Text 'src\rtl\core\vb6rtl\vb6rtl_com.c'
$rtlRuntimeH = Read-Text 'src\rtl\core\vb6rtl\vb6rtl_runtime.h'
$rtlC = Read-Text 'src\rtl\core\vb6rtl\vb6rtl.c'
$rtlArrayH = Read-Text 'src\rtl\core\vb6rtl\vb6rtl_array.h'
$rtlSystem = Read-Text 'src\rtl\core\vb6rtl\vb6rtl_system.c'
$rtlConv = Read-Text 'src\rtl\core\vb6rtl\vb6rtl_conv.c'
$rtlBuiltinH = Read-Text 'src\rtl\core\vb6rtl\vb6rtl_builtin.h'
$comPackC = Read-Text 'src\rtl\core\vb6com\vb6com_pack.c'
$comH = Read-Text 'src\rtl\core\vb6com\vb6com.h'
$classComH = Read-Text 'src\rtl\core\vb6rtl\vb6rtl_class_com.h'
$hostGet = Read-Text 'src\rtl\core\vb6forms\uc\detail\uc_hostmodel_getprop.inc'
$gridC = Read-Text 'src\rtl\core\vb6forms\vb6forms_grid.c'
$axC = Read-Text 'src\rtl\core\vb6forms\vb6forms_axcontainer.c'
$rt = Read-Text 'tests\run_tests.ps1'
$comBindInc = Read-Text 'src\backend\detail\expr\cgen_expr_call_com_bind.inc'
$fixupInc = Read-Text 'src\backend\detail\expr\cgen_expr_call_builtin_fixup.inc'
$canvasH = Read-Text 'src\common\canvas_drawing.hpp'
$callStmtCpp = Read-Text 'src\backend\stmt\cgen_call.cpp'
$assignSpecialInc = Read-Text 'src\backend\detail\stmt\cgen_assign_stmt_special.inc'
$setletCpp = Read-Text 'src\backend\stmt\cgen_setlet.cpp'
$classFallbackInc = Read-Text 'src\backend\detail\expr\cgen_expr_member_class_fallback.inc'
$withmInc = Read-Text 'src\backend\detail\expr\cgen_expr_call_callee_withm.inc'
$drawC = Read-Text 'src\rtl\core\vb6forms\vb6forms_draw.c'
$picProp = Read-Text 'src\rtl\core\vb6forms\vb6forms_picture_prop.c'

# ---- R1: member authority ----
$wantMembers = @('load','unload','app','screen','clipboard','printer','printers',
    'forms','loadresstring','loadresstringold','loadrespicture','loadresdata',
    'loadpicture','loadpictureold','savepicture','licenses')
foreach ($m in $wantMembers) {
    if ($memH -notmatch ('"' + $m + '"')) { $bad += ('R1 VBGlobal member missing in vb_global_members.hpp: ' + $m) }
}
if ($memH -notmatch 'lower == "vb" \|\| lower == "vb6"') { $bad += 'R1 vbGlobalQualifierLower must accept vb and vb6' }
if (-not $memH.Contains('vbGlobalMemberLower')) { $bad += 'R1 vbGlobalMemberLower missing' }

# ---- R2: semantic / type resolution ----
if (-not $semU.Contains('lk == "vb" || lk == "vb6"')) { $bad += 'R2 semantic analyzer does not accept vb/vb6 qualifier' }
foreach ($t in @('"vbcontrolextender"','"_vbcontrolextender"','"licenses"','"licenseinfo"','"global"','"app"','"screen"','"printer"','"clipboard"')) {
    if (-not $typeSys.Contains($t)) { $bad += ('R2 type_system vb6.olb object type missing: ' + $t) }
}
if (-not $fnInc.Contains('addObj("Licenses")')) { $bad += 'R2 semantic builtin Licenses object registration missing' }

# ---- R3: codegen lowering ----
if (-not $memCpp.Contains('vbGlobalQualifierLower') -or -not $memCpp.Contains('vbGlobalMemberLower')) {
    $bad += 'R3 cgen_expr_member.cpp VB.<member> lowering missing'
}
if (-not $memCpp.Contains('"vb6_VB_Global"')) { $bad += 'R3 VB.Global -> vb6_VB_Global lowering missing' }
if (-not $callCpp.Contains('vbGlobalQualifierLower')) { $bad += 'R3 VB.<member>(...) callee normalization missing' }
if (-not $memCpp.Contains('Symbol::toLower(gWrap.memberName) == "global"')) { $bad += 'R3 VB.Global.<member> chain lowering missing' }
if (-not $callCpp.Contains('Symbol::toLower(gWrapC.memberName) == "global"')) { $bad += 'R3 VB.Global.<member>(...) callee lowering missing' }
if (-not $identTbl.Contains('"loadresstringold", "vb6_LoadResString"')) { $bad += 'R3 LoadResStringOld alias row missing' }
if (-not $identTbl.Contains('"loadpictureold",   "vb6_LoadPictureEx"')) { $bad += 'R3 LoadPictureOld alias row missing' }
if (-not $identDisp.Contains('vb6_Licenses_Object()')) { $bad += 'R3 bare Licenses dispatch missing' }
if (-not $formInc.Contains('objLower == "licenses"')) { $bad += 'R3 Licenses member access marker missing' }
if (-not $calleeInc.Contains('vb6_ComCallObject(vb6_Licenses_Object(), L\"Item\"')) { $bad += 'R3 Licenses(i) default Item call lowering missing' }
if (-not $retTbl.Contains('"loadresstringold"') -or -not $retTbl.Contains('"loadpictureold"')) { $bad += 'R3 builtin return type rows for legacy aliases missing' }

# ---- R4: RTL VBGlobal + Licenses ----
if (-not $rtlCom.Contains('void* vb6_VB_Global = &g_vbGlobalObj;')) { $bad += 'R4 vb6_VB_Global singleton missing' }
foreach ($m in @('LoadResData','LoadResPicture','LoadResString','Load','Unload','App','Screen','Clipboard','Printer','Forms','Printers','LoadResStringOld','LoadPictureOld','SavePicture','LoadPicture','Licenses')) {
    if ($rtlCom -notmatch ('_wcsicmp\(n, L"' + $m + '"\)')) { $bad += ('R4 VBGlobal GetIDsOfNames missing: ' + $m) }
}
if (-not $rtlCom.Contains('void* vb6_Licenses_Object(void)')) { $bad += 'R4 vb6_Licenses_Object missing' }
if (-not $rtlCom.Contains('vb6_LicenseInfoObj')) { $bad += 'R4 LicenseInfo object missing' }
if (-not $rtlCom.Contains('ProgId') -or -not $rtlCom.Contains('LicenseKey')) { $bad += 'R4 LicenseInfo properties missing' }
if (-not $rtlCom.Contains('#define VBL_D_NEWENUM')) { $bad += 'R4 Licenses _NewEnum registration missing' }
if (-not $rtlRuntimeH.Contains('extern void* vb6_VB_Global;')) { $bad += 'R4 vb6rtl_runtime.h missing vb6_VB_Global declaration' }
if (-not $rtlRuntimeH.Contains('void* vb6_Licenses_Object(void);')) { $bad += 'R4 vb6rtl_runtime.h missing vb6_Licenses_Object declaration' }

# ---- R5: 64-bit handle / pointer width ----
if (-not $formInc.Contains('(intptr_t)vb6_Screen_ActiveControl()')) { $bad += 'R5 Screen.ActiveControl must keep intptr_t width' }
if (-not $formInc.Contains('(intptr_t)vb6_Screen_ActiveForm()')) { $bad += 'R5 Screen.ActiveForm must keep intptr_t width' }
if ($formInc.Contains('(int32_t)(intptr_t)vb6_Screen_ActiveControl') -or $formInc.Contains('(int32_t)(intptr_t)vb6_Screen_ActiveForm')) {
    $bad += 'R5 Screen.ActiveControl/ActiveForm still truncate to int32_t'
}
if (-not $utilType.Contains('if (memLower == "activecontrol" || memLower == "activeform") return Vb6Type::LongPtr;')) {
    $bad += 'R5 Screen.ActiveControl/ActiveForm type inference must be LongPtr'
}
if (-not $utilType.Contains('if (memLower == "hdc") return Vb6Type::LongPtr;')) { $bad += 'R5 Printer.hDC type inference must be LongPtr' }
if (-not $comPackC.Contains('void* vb6_ComPackLongPtr(intptr_t val)')) { $bad += 'R5 vb6_ComPackLongPtr definition missing' }
if (-not $comH.Contains('void* vb6_ComPackLongPtr(intptr_t val);')) { $bad += 'R5 vb6com.h missing vb6_ComPackLongPtr declaration' }
if (-not $classComH.Contains('void* vb6_ComPackLongPtr(intptr_t val);')) { $bad += 'R5 vb6rtl_class_com.h missing vb6_ComPackLongPtr declaration' }
if (-not $utilCom.Contains('{ Vb6Type::LongPtr, "vb6_ComPackLongPtr" }')) { $bad += 'R5 comPack tier for LongPtr missing' }
if (-not $utilCom.Contains('packFn == "vb6_ComPackLongPtr"')) { $bad += 'R5 comMarkerValueForWrite LongPtr hint missing' }
if ($utilCom -notmatch 'knownLongPtrVars_\.count\(lower\)\) return "vb6_ComPackLongPtr"') { $bad += 'R5 comPackExpr LongPtr fallback missing' }
if (-not $rtlC.Contains('int32_t vb6_VarCmpLongPtrEq(vb6_VARIANT* a, intptr_t b)')) { $bad += 'R5 vb6_VarCmpLongPtrEq definition missing' }
if (-not $rtlArrayH.Contains('int32_t vb6_VarCmpLongPtrEq(vb6_VARIANT* a, intptr_t b);')) { $bad += 'R5 vb6rtl_array.h missing vb6_VarCmpLongPtr declarations' }
if (-not $binCpp.Contains('vb6_VarCmpLongPtr')) { $bad += 'R5 variant vs LongPtr comparison must use vb6_VarCmpLongPtr*' }
if (-not $rtlBuiltinH.Contains('intptr_t vb6_App_hInstance(void);')) { $bad += 'R5 vb6_App_hInstance must return intptr_t' }
if (-not $rtlSystem.Contains('pVarResult->vt = VT_I8;') -or -not $rtlSystem.Contains('LONGLONG)(intptr_t)vb6_App_hInstance()')) {
    $bad += 'R5 App.hInstance late-bound result must be VT_I8 on x64'
}
if (-not $rtlSystem.Contains('vb6_VariantLongLong((int64_t)(intptr_t)hData)')) { $bad += 'R5 Clipboard.GetData must return pointer-wide handle on x64' }
if (-not $rtlSystem.Contains('else if (v.vt == (vb6_vartype)VT_I8)')) { $bad += 'R5 Clipboard IDispatch Invoke must forward VT_I8 handle result' }
if (-not $rtlC.Contains('v->llVal = (LONGLONG)(intptr_t)picHandle;')) { $bad += 'R5 StdPicture.Handle must keep pointer width on x64' }
if (-not $hostGet.Contains('vb6_ho_setVariantLongPtr(out, obj); return 1;')) { $bad += 'R5 host model hWnd/hWndUserControl must use vb6_ho_setVariantLongPtr' }
if (-not $hostGet.Contains('vb6_ho_setVariantLongPtr(out, (void*)GetDC((HWND)obj))')) { $bad += 'R5 host model hDC must use vb6_ho_setVariantLongPtr' }
if (-not $hostGet.Contains('vb6_ho_setVariantLongPtr(out, (void*)vb6_iconH)')) { $bad += 'R5 host model Icon must use vb6_ho_setVariantLongPtr' }
if ($hostGet.Contains('vb6_ho_setVariantLong(out, (int32_t)(intptr_t)obj)')) { $bad += 'R5 host model hWnd still truncates to int32' }
if (-not $gridC.Contains('dgSetLongPtr')) { $bad += 'R5 DataGrid hWnd must use dgSetLongPtr' }
if (-not $axC.Contains('axSetLongPtr')) { $bad += 'R5 AX container hWnd must use axSetLongPtr' }
if ($axC.Contains('axSetI4(out, (int32_t)(intptr_t)')) { $bad += 'R5 AX container still truncates hWnd to int32' }

# ---- R6: fixture + harness registration ----
foreach ($f in @('tests\b990_vb_olb\vb990.vbp','tests\b990_vb_olb\Mod990.bas','tests\b990_vb_olb\PtrProbe.bas')) {
    if (-not (Test-Path -LiteralPath (Join-Path $root $f))) { $bad += ('R6 fixture missing: ' + $f) }
}
if (-not $rt.Contains('b990_vb_olb\vb990.vbp')) { $bad += 'R6 fixture vbp not registered in tests/run_tests.ps1' }
if (-not $rt.Contains('b990_vb_olb_ptr_shape')) { $bad += 'R6 PtrProbe codegen-note not registered in tests/run_tests.ps1' }
if (-not $rt.Contains('check_vb_olb.ps1')) { $bad += 'R6 sentinel not referenced in tests/run_tests.ps1' }

# ---- R7: b992 VB.Global late-bound Screen/Printer/Forms/Printers objects ----
foreach ($sym in @('vb6_Screen_Dispatch','vb6_Printer_Dispatch','vb6_Forms_Dispatch','vb6_Printers_Dispatch')) {
    if (-not $rtlSystem.Contains('void* ' + $sym + '(void)')) { $bad += ('R7 ' + $sym + ' definition missing') }
    if (-not $rtlRuntimeH.Contains('void* ' + $sym + '(void);')) { $bad += ('R7 ' + $sym + ' declaration missing') }
    if (-not $rtlCom.Contains($sym + '()')) { $bad += ('R7 vbglobal_Invoke does not return ' + $sym) }
}
if (-not $rtlSystem.Contains('out->vt = VT_I8; out->llVal = (LONGLONG)(intptr_t)p;')) { $bad += 'R7 late-bound handle result must be VT_I8 on x64' }
if (-not $rtlSystem.Contains('vb6_ndSetHostObj')) { $bad += 'R7 host object wrap helper missing' }
if (-not $rtlConv.Contains('v.pdispVal == vb6_Screen_Dispatch()')) { $bad += 'R7 TypeName Screen dispatch recognition missing' }
if (-not $rtlConv.Contains('v.pdispVal == vb6_Printer_Dispatch()')) { $bad += 'R7 TypeName Printer dispatch recognition missing' }
if (-not $rtlConv.Contains('v.pdispVal == vb6_Forms_Dispatch()')) { $bad += 'R7 TypeName Forms dispatch recognition missing' }
if (-not $rtlConv.Contains('v.pdispVal == vb6_Printers_Dispatch()')) { $bad += 'R7 TypeName Printers dispatch recognition missing' }
if ($rtlCom.Contains('不能安全放进 VT_DISPATCH 结果槽')) { $bad += 'R7 vbglobal_Invoke still returns Empty for Screen/Printer/Forms/Printers' }
foreach ($f in @('tests\b992_vbglobal_objects\b992.vbp','tests\b992_vbglobal_objects\Mod992.bas','tests\b992_vbglobal_objects\Form992.frm')) {
    if (-not (Test-Path -LiteralPath (Join-Path $root $f))) { $bad += ('R7 fixture missing: ' + $f) }
}
if (-not $rt.Contains('b992_vbglobal_objects\b992.vbp')) { $bad += 'R7 fixture vbp not registered in tests/run_tests.ps1' }

# ---- R8: b993 Forms / Printers _NewEnum (IEnumVARIANT, DISPID -4) ----
if (-not $rtlSystem.Contains('vb6_NamedDispNewEnumFn')) { $bad += 'R8 named-dispatch _NewEnum callback type missing' }
if (-not $rtlSystem.Contains('_wcsicmp(rgszNames[i], L"_NewEnum") == 0')) { $bad += 'R8 GetIDsOfNames does not map _NewEnum to DISPID -4' }
if (-not $rtlSystem.Contains('dispIdMember == (DISPID)-4 && o->newEnum')) { $bad += 'R8 Invoke does not dispatch DISPID -4 to newEnum' }
if (-not $rtlSystem.Contains('ND_FORMS_ITEM, formsDispInvoke, formsNewEnum')) { $bad += 'R8 Forms dispatch does not wire formsNewEnum' }
if (-not $rtlSystem.Contains('ND_FORMS_ITEM, printersDispInvoke, printersNewEnum')) { $bad += 'R8 Printers dispatch does not wire printersNewEnum' }
if (-not $rtlSystem.Contains('IID_IEnumVARIANT')) { $bad += 'R8 collection enumerator does not implement IID_IEnumVARIANT' }
if (-not $rtlSystem.Contains('vb6_CollEnumNew(VB6_CE_FORMS, vb6_Forms_Count())')) { $bad += 'R8 Forms _NewEnum does not snapshot Forms count' }
if (-not $rtlSystem.Contains('vb6_CollEnumNew(VB6_CE_PRINTERS, vb6_Printers_Count())')) { $bad += 'R8 Printers _NewEnum does not snapshot Printers count' }
foreach ($f in @('tests\b993_coll_newenum\b993.vbp','tests\b993_coll_newenum\Mod993.bas','tests\b993_coll_newenum\Form993.frm')) {
    if (-not (Test-Path -LiteralPath (Join-Path $root $f))) { $bad += ('R8 fixture missing: ' + $f) }
}
if (-not $rt.Contains('b993_coll_newenum\b993.vbp')) { $bad += 'R8 fixture vbp not registered in tests/run_tests.ps1' }
if (-not $rt.Contains('B993-FE=1|Form993:Form993;')) { $bad += 'R8 B993 expected output missing in tests/run_tests.ps1' }

# ---- R9: b994 remaining boundaries (Licenses._NewEnum / Printer draw / raw Set / EnumPrinters) ----
if (-not $rtlCom.Contains('case VBL_D_NEWENUM:')) { $bad += 'R9 Licenses _NewEnum dispatch missing' }
if (-not $rtlCom.Contains('vb6_LicensesEnumNew()')) { $bad += 'R9 Licenses enumerator constructor missing' }
if (-not $rtlCom.Contains('pVarResult->punkVal = (IUnknown*)e;')) { $bad += 'R9 Licenses _NewEnum must return VT_UNKNOWN IEnumVARIANT' }
if (-not $rtlSystem.Contains('EnumPrintersW(PRINTER_ENUM_LOCAL | PRINTER_ENUM_CONNECTIONS')) { $bad += 'R9 Printers count must use EnumPrintersW' }
if (-not $rtlSystem.Contains('GetDefaultPrinterW(')) { $bad += 'R9 Printer.DeviceName default lookup missing' }
if (-not $rtlSystem.Contains('L"PSet", L"Line", L"Circle", L"Point", L"Cls"')) { $bad += 'R9 Printer named dispatch draw methods missing' }
if (-not $rtlSystem.Contains('vb6_Printer_Line(0, has1, x1, y1, 0, 1, x2, y2, hasColor, color, style);')) { $bad += 'R9 Printer.Line handler missing' }
if (-not $rtlSystem.Contains('vb6_Printer_Circle(0, 1, cx, cy, cr, hasColor, color,')) { $bad += 'R9 Printer.Circle handler missing' }
if (-not $rtlSystem.Contains('vb6_Printer_Point(px, py)')) { $bad += 'R9 Printer.Point handler missing' }
if (-not $rtlSystem.Contains('void* vb6_Printer_At(int32_t index)')) { $bad += 'R9 per-index Printer objects missing' }
if (-not $rtlSystem.Contains('void* vb6_Printer_Object(void) {')) { $bad += 'R9 Printer_Object missing' }
if (-not $rtlSystem.Contains('vb6_Printer_Dispatch();')) { $bad += 'R9 Printer_Object must return dispatch singleton' }
if (-not $rtlSystem.Contains('vb6_Screen_Dispatch();')) { $bad += 'R9 Screen_Object must return dispatch singleton' }
if (-not $rtlSystem.Contains('return vb6_Printers_Dispatch();')) { $bad += 'R9 Printers_Collection must return Printers dispatch' }
if (-not $rtlSystem.Contains('vb6_ndSetObj(out, pr);')) { $bad += 'R9 Printers.Item must return per-index Printer object' }
if (-not $rtlConv.Contains('vb6_Printer_IsDispatch(v.pdispVal)')) { $bad += 'R9 TypeName must recognize per-index Printer objects' }
if (-not $rtlRuntimeH.Contains('vb6_Printer_IsDispatch')) { $bad += 'R9 vb6_Printer_IsDispatch declaration missing' }
foreach ($f in @('tests\b994_vb_boundaries\b994.vbp','tests\b994_vb_boundaries\Mod994.bas')) {
    if (-not (Test-Path -LiteralPath (Join-Path $root $f))) { $bad += ('R9 fixture missing: ' + $f) }
}
if (-not $rt.Contains('b994_vb_boundaries\b994.vbp')) { $bad += 'R9 fixture vbp not registered in tests/run_tests.ps1' }
if (-not $rt.Contains('B994-LIC=2|Alpha.Lib=K1;Beta.Lib=K2;|True')) { $bad += 'R9 B994 expected output missing in tests/run_tests.ps1' }

# ---- R10: b995 _Printer remaining optional members (KillDoc/PaintPicture/ScaleX/ScaleY/TextWidth/TextHeight) ----
foreach ($d in @('void   vb6_Printer_KillDoc(void);','double vb6_Printer_TextWidth(BSTR text);','double vb6_Printer_TextHeight(BSTR text);','double vb6_Printer_ScaleX(double x, int32_t fromScale, int32_t toScale);','double vb6_Printer_ScaleY(double y, int32_t fromScale, int32_t toScale);','void   vb6_Printer_PaintPictureAt(int argc, void** argv);')) {
    if (-not $rtlBuiltinH.Contains($d)) { $bad += ('R10 vb6rtl_builtin.h declaration missing: ' + $d) }
}
foreach ($d in @('void vb6_Printer_KillDoc(void) {','AbortDoc(g_printerDC);','static int vb6_Printer_MeasureText(BSTR text, int wantWidth)','double vb6_Printer_ScaleX(double x, int32_t fromScale, int32_t toScale) {','return vb6_ScaleUnitX(x, fromScale, toScale);','static void vb6_Printer_PaintPictureV(','void vb6_Printer_PaintPictureAt(int argc, void** argv) {')) {
    if (-not $rtlSystem.Contains($d)) { $bad += ('R10 vb6rtl_system.c implementation missing: ' + $d) }
}
if (-not $rtlSystem.Contains('L"KillDoc", L"PaintPicture", L"ScaleX", L"ScaleY", L"TextWidth", L"TextHeight"')) { $bad += 'R10 Printer named dispatch table missing optional members' }
if (-not $rtlSystem.Contains('case ND_PRINTER_KILLDOC:')) { $bad += 'R10 Printer KillDoc Invoke arm missing' }
if (-not $rtlSystem.Contains('case ND_PRINTER_PAINT:')) { $bad += 'R10 Printer PaintPicture Invoke arm missing' }
if (-not $rtlSystem.Contains('case ND_PRINTER_SCALEX:') -or -not $rtlSystem.Contains('case ND_PRINTER_SCALEY:')) { $bad += 'R10 Printer ScaleX/ScaleY Invoke arms missing' }
if (-not $rtlSystem.Contains('case ND_PRINTER_TEXTW:') -or -not $rtlSystem.Contains('case ND_PRINTER_TEXTH:')) { $bad += 'R10 Printer TextWidth/TextHeight Invoke arms missing' }
if (-not $rtlSystem.Contains('vb6_ndSetR4(out, vb6_Printer_ScaleX(')) { $bad += 'R10 Printer ScaleX Invoke must return R4 result' }
if (-not $rtlSystem.Contains('vb6_Printer_TextWidth(s)') -or -not $rtlSystem.Contains('vb6_Printer_TextHeight(s)')) { $bad += 'R10 Printer TextWidth/TextHeight Invoke forwarding missing' }
if (-not $rtlSystem.Contains('vb6_Printer_PaintPictureV(a[0], a[1], a[2], a[3], a[4], a[5], a[6], a[7], a[8]);')) { $bad += 'R10 Printer PaintPicture Invoke forwarding missing' }
foreach ($d in @('if (memLower == "killdoc") { lastExpr_ = "vb6_Printer_KillDoc"; return; }','if (memLower == "textwidth") { lastExpr_ = "vb6_Printer_TextWidth"; return; }','if (memLower == "textheight") { lastExpr_ = "vb6_Printer_TextHeight"; return; }','if (memLower == "scalex") { lastExpr_ = "vb6_Printer_ScaleX"; return; }','if (memLower == "scaley") { lastExpr_ = "vb6_Printer_ScaleY"; return; }','if (memLower == "paintpicture") {')) {
    if (-not $formInc.Contains($d)) { $bad += ('R10 static Printer.<member> mapping missing: ' + $d) }
}
if (-not $comBindInc.Contains('const bool ppIsPrinter = (comObjExpr_ == "Printer");')) { $bad += 'R10 PaintPicture com_bind Printer marker missing' }
if (-not $comBindInc.Contains('vb6_Printer_PaintPictureAt(" + std::to_string(ppArgc)')) { $bad += 'R10 static Printer.PaintPicture sink call missing' }
if (-not $utilType.Contains('{"vb6_Printer_TextWidth", {"BSTR"}}')) { $bad += 'R10 cgen_util_type Printer.TextWidth arg kind missing' }
if (-not $utilType.Contains('{"vb6_Printer_ScaleX", {"double", "int32_t", "int32_t"}}')) { $bad += 'R10 cgen_util_type Printer.ScaleX arg kinds missing' }
if (-not $fixupInc.Contains('const bool prnScale = callee.compare(0, 17, "vb6_Printer_Scale") == 0;')) { $bad += 'R10 Printer ScaleX omitted toScale default (ScaleMode=1) missing' }
foreach ($f in @('tests\b995_printer_optional\b995.vbp','tests\b995_printer_optional\Mod995.bas','tests\b995_printer_optional\Shape995.bas')) {
    if (-not (Test-Path -LiteralPath (Join-Path $root $f))) { $bad += ('R10 fixture missing: ' + $f) }
}
if (-not $rt.Contains('b995_printer_optional\b995.vbp')) { $bad += 'R10 fixture vbp not registered in tests/run_tests.ps1' }
if (-not $rt.Contains('b995_printer_optional_shape')) { $bad += 'R10 Shape995 codegen-note not registered in tests/run_tests.ps1' }
if (-not $rt.Contains('B995-KD=True|True')) { $bad += 'R10 B995 expected output missing in tests/run_tests.ps1' }

# ---- R11: b996 _Printer remaining properties + Scale coordinate system ----
foreach ($d in @(
    'int32_t vb6_Printer_Page(void);',
    'int32_t vb6_Printer_FontCount(void);',
    'BSTR    vb6_Printer_Fonts(int32_t index);',
    'float   vb6_Printer_TwipsPerPixelX(void);',
    'float   vb6_Printer_TwipsPerPixelY(void);',
    'BSTR    vb6_Printer_DriverName(void);',
    'void    vb6_Printer_SetScaleMode(int32_t mode);',
    'void    vb6_Printer_ApplyScale(int32_t hasXY, double x1, double y1, double x2, double y2);',
    'void*   vb6_Printer_FontObj(void);',
    'int32_t vb6_Printer_DrawGetStyle(void);',
    'int32_t vb6_Printer_Orientation(void);',
    'int32_t vb6_Printer_TrackDefault(void);')) {
    if (-not $rtlBuiltinH.Contains($d)) { $bad += ('R11 vb6rtl_builtin.h declaration missing: ' + $d) }
}
foreach ($d in @(
    'static int32_t vb6_Printer_PaperTwips(int vert)',
    'int32_t vb6_Printer_Page(void) { return g_printerPage; }',
    'void vb6_Printer_SetScaleMode(int32_t mode) {',
    'void vb6_Printer_ApplyScale(int32_t hasXY, double x1, double y1, double x2, double y2) {',
    'float vb6_Printer_TwipsPerPixelX(void) { return (float)vb6_Printer_TwipsPerPixel(0); }',
    'int32_t vb6_Printer_FontCount(void)',
    'BSTR vb6_Printer_Fonts(int32_t index) {',
    'BSTR vb6_Printer_DriverName(void) { return vb6_PrinterDriverAt(-1); }',
    'void* vb6_Printer_FontObj(void) { return (void*)vb6_Printer_FontState(); }',
    'static HFONT vb6_Printer_FontHFont(HDC dc)',
    'int32_t vb6_Printer_Orientation(void) { return g_printerOrientation; }')) {
    if (-not $rtlSystem.Contains($d)) { $bad += ('R11 vb6rtl_system.c implementation missing: ' + $d) }
}
# b997: the Printer draw-state getter/setter bodies moved from vb6forms_draw.c to
# vb6rtl_system.c (state is per Printer slot now) - same three symbols, new owner.
foreach ($d in @('int32_t vb6_Printer_DrawGetStyle(void)','void    vb6_Printer_DrawSetFillStyle(int32_t v)','int32_t vb6_Printer_DrawGetMode(void)')) {
    if (-not $rtlSystem.Contains($d)) { $bad += ('R11 vb6rtl_system.c draw-state getter/setter missing: ' + $d) }
}
if (-not $drawC.Contains('int32_t vb6_Printer_DrawGetStyle(void);')) { $bad += 'R11 vb6forms_draw.c draw-state getter declaration missing' }
foreach ($n in @('L"Page"','L"FontCount"','L"Fonts"','L"TwipsPerPixelX"','L"TwipsPerPixelY"',
    'L"DriverName"','L"FontName"','L"FontSize"','L"FontBold"','L"FontItalic"','L"FontStrikethru"',
    'L"FontUnderline"','L"FontTransparent"','L"ScaleLeft"','L"ScaleTop"','L"ScaleWidth"',
    'L"ScaleHeight"','L"DrawStyle"','L"FillStyle"','L"FillColor"','L"DrawMode"','L"Orientation"',
    'L"PaperSize"','L"Zoom"','L"PaperBin"','L"ColorMode"','L"Duplex"','L"TrackDefault"',
    'L"Font"','L"RightToLeft"','L"Scale"')) {
    if (-not $rtlSystem.Contains($n)) { $bad += ('R11 Printer dispatch name missing: ' + $n) }
}
foreach ($c in @('case ND_PRINTER_PAGE:','case ND_PRINTER_FONTCOUNT:','case ND_PRINTER_FONTS:',
    'case ND_PRINTER_TWIPSPX:','case ND_PRINTER_DRIVERNAME:','case ND_PRINTER_FONTNAME:',
    'case ND_PRINTER_FONTBOLD:','case ND_PRINTER_SCALELEFT:','case ND_PRINTER_SCALEMODE:',
    'case ND_PRINTER_DRAWSTYLE:','case ND_PRINTER_ORIENTATION:','case ND_PRINTER_FONT:',
    'case ND_PRINTER_SCALE_M:')) {
    if (-not $rtlSystem.Contains($c)) { $bad += ('R11 Printer dispatch Invoke arm missing: ' + $c) }
}
if (-not $rtlSystem.Contains('static void vb6_ndSetBool(VARIANT* out, int v)')) { $bad += 'R11 Printer BOOL properties must return VT_BOOL' }
if (-not $formInc.Contains('if (memLower == "page") { lastExpr_ = "vb6_Printer_Page()"; return; }')) { $bad += 'R11 static Printer.Page mapping missing' }
if (-not $formInc.Contains('if (memLower == "fontcount") { lastExpr_ = "vb6_Printer_FontCount()"; return; }')) { $bad += 'R11 static Printer.FontCount mapping missing' }
if (-not $formInc.Contains('if (memLower == "fonts") { lastExpr_ = "vb6_Printer_Fonts"; return; }')) { $bad += 'R11 static Printer.Fonts mapping missing' }
if (-not $formInc.Contains('if (memLower == "drivername") { lastExpr_ = "vb6_Printer_DriverName()"; return; }')) { $bad += 'R11 static Printer.DriverName mapping missing' }
if (-not $formInc.Contains('if (memLower == "twipsperpixelx") { lastExpr_ = "vb6_Printer_TwipsPerPixelX()"; return; }')) { $bad += 'R11 static Printer.TwipsPerPixelX mapping missing' }
if (-not $formInc.Contains('if (memLower == "font") { lastExpr_ = "vb6_Printer_FontObj()"; return; }')) { $bad += 'R11 static Printer.Font mapping missing' }
if (-not $formInc.Contains('if (memLower == "scaleleft") { lastExpr_ = "vb6_Printer_ScaleLeft()"; return; }')) { $bad += 'R11 static Printer.ScaleLeft mapping missing' }
if (-not $formInc.Contains('if (memLower == "scale") {')) { $bad += 'R11 static Printer.Scale marker branch missing' }
if (-not $formInc.Contains('if (memLower == "orientation") { lastExpr_ = "vb6_Printer_Orientation()"; return; }')) { $bad += 'R11 static Printer.Orientation mapping missing' }
if (-not $assignSpecialInc.Contains('if (memName == "scaleleft") { c_.emitLine("vb6_Printer_SetScaleLeft((double)(" + lastExpr_ + "));"); return; }')) { $bad += 'R11 AssignmentStmt Printer.ScaleLeft write missing' }
if (-not $assignSpecialInc.Contains('if (memName == "fontname") { std::string v = wrapToBSTR(lastExpr_, *node.value); c_.emitLine("vb6_Printer_SetFontName(" + v + ");"); return; }')) { $bad += 'R11 AssignmentStmt Printer.FontName write missing' }
if (-not $setletCpp.Contains('if (memName == "scaleleft") { c_.emitLine("vb6_Printer_SetScaleLeft((double)(" + lastExpr_ + "));"); return; }')) { $bad += 'R11 LetStmt Printer.ScaleLeft write missing' }
if (-not $setletCpp.Contains('if (memName == "fontname") { std::string v = wrapToBSTR(lastExpr_, *node.value); c_.emitLine("vb6_Printer_SetFontName(" + v + ");"); return; }')) { $bad += 'R11 LetStmt Printer.FontName write missing' }
if (-not $setletCpp.Contains('if (memName == "orientation") { c_.emitLine("vb6_Printer_SetOrientation((int32_t)(" + lastExpr_ + "));"); return; }')) { $bad += 'R11 LetStmt Printer.Orientation write missing' }
if (-not $canvasH.Contains('{"scale",  CR_CANVAS_PRINTER, CANVAS_OWNER_DRAW,   "vb6_Printer_ApplyScale"},')) { $bad += 'R11 canvas table Printer scale row missing' }
if (-not $withmInc.Contains('call = cvDrawFn + "(" + hx + ", "')) { $bad += 'R11 withm Printer.Scale receiver-less call missing' }
if (-not $callStmtCpp.Contains('if (comObjExpr_ == "Printer" && Symbol::toLower(comMemberName_) == "scale") {')) { $bad += 'R11 no-paren Printer.Scale statement handler missing' }
if (-not $classFallbackInc.Contains('obj == "vb6_Printer_FontObj()"')) { $bad += 'R11 Printer.Font member chain special-case missing' }
if (-not $classFallbackInc.Contains('((vb6_ComIface_Font*)vb6_Printer_FontObj())->')) { $bad += 'R11 Printer.Font member chain field access missing' }
if (-not $utilType.Contains('{"vb6_Printer_Fonts", {"int32_t"}}')) { $bad += 'R11 cgen_util_type Printer.Fonts arg kind missing' }
foreach ($f in @('tests\b996_printer_props\b996.vbp','tests\b996_printer_props\Mod996.bas','tests\b996_printer_props\Shape996.bas')) {
    if (-not (Test-Path -LiteralPath (Join-Path $root $f))) { $bad += ('R11 fixture missing: ' + $f) }
}
if (-not $rt.Contains('b996_printer_props\b996.vbp')) { $bad += 'R11 fixture vbp not registered in tests/run_tests.ps1' }
if (-not $rt.Contains('b996_printer_props_shape')) { $bad += 'R11 Shape996 codegen-note not registered in tests/run_tests.ps1' }
if (-not $rt.Contains('B996-PAGE=True|True|True|True')) { $bad += 'R11 B996 expected output missing in tests/run_tests.ps1' }
if (-not $rt.Contains('B996-DONE')) { $bad += 'R11 B996-DONE expected output missing in tests/run_tests.ps1' }

# ---- R12: b997 per-slot Printer state + DEVMODE/Zoom/draw wiring + Set x = Forms ----
foreach ($d in @(
    'typedef struct vb6_PrinterState {',
    'static vb6_PrinterState g_printerStates[VB6_MAX_PRINTERS + 1];',
    'static int g_printerActSlot = 0;',
    'static int vb6_PrinterResolveDevice(BSTR* outDev, BSTR* outPort)',
    'static DEVMODEW* vb6_PrinterBuildDevMode(vb6_PrinterState* s, const wchar_t* dev)',
    'DocumentPropertiesW(NULL, NULL, (LPWSTR)dev, dm, NULL, DM_OUT_BUFFER)',
    'CreateDCW(L"WINSPOOL", dev, port, dm)',
    'dm->dmOrientation = (short)s->orientation;',
    'fields |= DM_ORIENTATION;',
    'fields |= DM_PAPERSIZE;',
    'fields |= DM_DEFAULTSOURCE;',
    'fields |= DM_COLOR;',
    'fields |= DM_DUPLEX;',
    'static void vb6_PrinterApplyZoom(HDC dc)',
    'SetWorldTransform(dc, &xf)',
    'SetBkMode(g_printerDC, g_printerFontTransparent ? TRANSPARENT : OPAQUE)',
    'SetTextAlign(g_printerDC, TA_LEFT | TA_RTLREADING)',
    'void* vb6_Printer_FontHandle(void* dc)',
    'void* vb6_Forms_Collection(void) {',
    'static HRESULT printerDispInvokeBody(',
    'g_printerActSlot = pidx < 0 ? 0 : (pidx + 1);',
    'int32_t vb6_Printer_DrawGetStyle(void) { return vb6_PrinterCur()->drawStyle; }',
    'void    vb6_Printer_DrawSetFillStyle(int32_t v) {',
    'vb6_PrinterCur()->fillExplicit = 1;',
    'int32_t vb6_Printer_GetFillExplicit(void) { return vb6_PrinterCur()->fillExplicit; }',
    'if (v && s->pinnedDevice) { SysFreeString(s->pinnedDevice); s->pinnedDevice = NULL; }',
    'static int vb6_PrinterSuppressVirtual(const wchar_t* dev)',
    'env = getenv("C3_NO_PRINT_DIALOG");',
    'if (vb6_PrinterSuppressVirtual(dev)) { SysFreeString(dev); return 0; }')) {
    if (-not $rtlSystem.Contains($d)) { $bad += ('R12 vb6rtl_system.c missing: ' + $d) }
}
if ($rtlSystem.Contains('static int32_t g_prnDrawX')) { $bad += 'R12 old static Printer draw state still in vb6rtl_system.c' }
foreach ($d in @(
    'static int vb6_PrnRop2(int32_t mode)',
    'case 7:  return R2_XORPEN;',
    'case 13: return R2_COPYPEN;',
    'static DWORD vb6_PrnPenStyle(int32_t drawStyle, int w)',
    'case 1:  return PS_DASH;',
    'case 2:  return PS_DOT;',
    'case 5:  return PS_NULL;',
    'static HBRUSH vb6_PrnFillBrush(int32_t fillStyle, int32_t fillColor)',
    'case 0: return CreateSolidBrush(fc);',
    'case 6: return CreateHatchBrush(HS_CROSS, fc);',
    'case 7: return CreateHatchBrush(HS_DIAGCROSS, fc);',
    'SetROP2(dc, vb6_PrnRop2(vb6_Printer_DrawGetMode()))',
    'vb6_Printer_FontHandle((void*)dc)',
    'if (vb6_Printer_GetFillExplicit()) br = vb6_PrnFillBrush(fs, fc);',
    'else br = CreateSolidBrush(c);')) {
    if (-not $drawC.Contains($d)) { $bad += ('R12 vb6forms_draw.c missing: ' + $d) }
}
if ($drawC.Contains('static int32_t g_prnDrawX')) { $bad += 'R12 old static Printer draw state still in vb6forms_draw.c' }
if ($drawC.Contains('int32_t vb6_Printer_DrawGetStyle(void) {')) { $bad += 'R12 Printer draw getter body must live in vb6rtl_system.c (per-slot state)' }
foreach ($d in @('void*  vb6_Forms_Collection(void);', 'void*  vb6_Printer_FontHandle(void* dc);')) {
    if (-not $rtlBuiltinH.Contains($d)) { $bad += ('R12 vb6rtl_builtin.h declaration missing: ' + $d) }
}
foreach ($d in @('if (formsLower == "forms"', 'lastExpr_ = "vb6_Forms_Collection()";')) {
    if (-not $setletCpp.Contains($d)) { $bad += ('R12 cgen_setlet.cpp Set x = Forms lowering missing: ' + $d) }
}
foreach ($f in @('tests\b997_printer_wiring\b997.vbp','tests\b997_printer_wiring\Mod997.bas','tests\b997_printer_wiring\Shape997.bas')) {
    if (-not (Test-Path -LiteralPath (Join-Path $root $f))) { $bad += ('R12 fixture missing: ' + $f) }
}
if (-not $rt.Contains('b997_printer_wiring\b997.vbp')) { $bad += 'R12 fixture vbp not registered in tests/run_tests.ps1' }
if (-not $rt.Contains('b997_printer_wiring_shape')) { $bad += 'R12 Shape997 codegen-note not registered in tests/run_tests.ps1' }
if (-not $rt.Contains('B997-FORMS=True|True|True|True')) { $bad += 'R12 B997 expected output missing in tests/run_tests.ps1' }
if (-not $rt.Contains('B997-DONE')) { $bad += 'R12 B997-DONE expected output missing in tests/run_tests.ps1' }
if (-not $rt.Contains('$env:C3_NO_PRINT_DIALOG = "1"')) { $bad += 'R12 run_tests.ps1 must export C3_NO_PRINT_DIALOG=1 (virtual prompt printers)' }

# ---- R13: b998 per-device font cache + Zoom raster layer + wide dashed pen ----
foreach ($d in @(
    'typedef struct vb6_PrinterFontCache {',
    'static vb6_PrinterFontCache g_printerFontCaches[VB6_MAX_FONT_CACHES];',
    'static int g_printerFontCacheHit = 0;',
    'static int CALLBACK vb6_PrinterFontEnumProc(',
    'static vb6_PrinterFontCache* vb6_PrinterFontsEnsure(const wchar_t* dev)',
    'static vb6_PrinterFontCache* vb6_PrinterFontsForCur(void)',
    'vb6_PrinterResolveDevice(&dev, &port)',
    '[C3_FONT] keyHash=%u count=%d reused=%d')) {
    if (-not $rtlSystem.Contains($d)) { $bad += ('R13 vb6rtl_system.c missing: ' + $d) }
}
if ($rtlSystem.Contains('static BSTR g_printerFontNames[')) { $bad += 'R13 process-wide printer font cache still present' }
foreach ($d in @(
    'typedef struct vb6_ZoomRaster {',
    '#define VB6_ZOOM_REFINE_MS 150u',
    'pPic->lpVtbl->get_Type(pPic, &picType);',
    '32bpp top-down DIB',
    'vb6_ZoomBuildMaster',
    'SetStretchBltMode(dstMem, HALFTONE);',
    'SetStretchBltMode(dstMem, COLORONCOLOR);',
    'g_vb6ZoomGdiPlus.setInterp(g, 7);',
    'VB6_ZOOM_Q_NEAREST',
    'BitBlt(dc, x, y, r->cacheW, r->cacheH, mem, 0, 0, SRCCOPY);',
    'if (GetDeviceCaps(dc, TECHNOLOGY) != DT_RASDISPLAY) return 0;',
    'if (picType != 1 /*PICTYPE_BITMAP*/ && picType != 3 /*PICTYPE_ICON*/) return 0;',
    'SetTimer(hw, VB6_ZOOM_TIMER_ID, VB6_ZOOM_REFINE_MS + 10u, NULL);',
    'vb6_ZoomRefine(hwnd);',
    '[C3_ZOOM] master=%dx%d bpp=%d cache=%dx%d q=%d scroll=%d,%d ref=%d')) {
    if (-not $picProp.Contains($d)) { $bad += ('R13 vb6forms_picture_prop.c missing: ' + $d) }
}
foreach ($d in @(
    'static const int vb6_PrnDashUnits[5][8]',
    'static void vb6_PrnDrawDashedPath(',
    'CreatePen(PS_SOLID, w, c)',
    'if (vb6_PrnWideDashed(w, ds))')) {
    if (-not $drawC.Contains($d)) { $bad += ('R13 vb6forms_draw.c missing: ' + $d) }
}
if (-not $rtlBuiltinH.Contains('int  vb6_ZoomRenderPicture(')) { $bad += 'R13 vb6rtl_builtin.h ZoomRenderPicture declaration missing' }
foreach ($f in @('tests\b998_zoom_fonts_dash\b998.vbp','tests\b998_zoom_fonts_dash\Form998.frm',
                 'tests\b998_zoom_fonts_dash\Mod998.bas','tests\b998_zoom_fonts_dash\Shape998.bas',
                 'tests\b998_zoom_fonts_dash\red998.bmp')) {
    if (-not (Test-Path -LiteralPath (Join-Path $root $f))) { $bad += ('R13 fixture missing: ' + $f) }
}
if (-not $rt.Contains('b998_zoom_fonts_dash\b998.vbp')) { $bad += 'R13 fixture vbp not registered in tests/run_tests.ps1' }
if (-not $rt.Contains('b998_zoom_fonts_dash_shape')) { $bad += 'R13 Shape998 codegen-note not registered in tests/run_tests.ps1' }
if (-not $rt.Contains('B998-DONE')) { $bad += 'R13 B998-DONE expected output missing in tests/run_tests.ps1' }
if (-not $rt.Contains('C3_ZOOM_TRACE=1')) { $bad += 'R13 run_tests.ps1 must set C3_ZOOM_TRACE=1 for b998' }

# ---- R14: b999 Zoom 8-slot LRU + SSE2 resampler + source-pixel fingerprint ----
foreach ($d in @(
    '#define VB6_ZOOM_MAX_CACHE   8',
    'static void vb6_ZoomClearCaches(vb6_ZoomRaster* r)',
    'static int vb6_ZoomFindCache(vb6_ZoomRaster* r, int w, int h, int q,',
    'static int vb6_ZoomPutCache(vb6_ZoomRaster* r, HBITMAP bmp, int q,',
    'static int vb6_ZoomSse2Available(void)',
    'static int vb6_ZoomResampleSSE2(int taps, const unsigned char* srcBits,',
    'vb6_ZoomMakeTaps(vb6_ZoomMapCoord(x, dw, srcW), srcW, taps, &xt[x]);',
    'vb6_ZoomResampleSSE2(4, (const unsigned char*)r->masterBits,',
    'vb6_ZoomResampleSSE2(2, (const unsigned char*)r->masterBits,',
    'getenv("C3_NO_ZOOM_GDIPLUS")',
    'static unsigned vb6_ZoomSampleBitmapBits(HBITMAP hbm, int w, int h)',
    'static int vb6_ZoomSourceSig(IPicture* pPic, void** outHandle,',
    'vb6_ZoomSourceSig(pPic, &hNow, &wNow, &hNow2, &sigNow);',
    'hit=%d lru=%d/%d sse=%d redec=%d')) {
    if (-not $picProp.Contains($d)) { $bad += ('R14 vb6forms_picture_prop.c missing: ' + $d) }
}
$rc999Text = Get-Content -LiteralPath (Join-Path $root 'src\driver\c3rtl.rc') -Raw
if (-not $rc999Text.Contains('re-embed touch b999')) { $bad += 'R14 c3rtl.rc re-embed note missing' }
foreach ($f in @('tests\b999_zoom_cache_sig\b999.vbp','tests\b999_zoom_cache_sig\Form999.frm',
                 'tests\b999_zoom_cache_sig\Mod999.bas','tests\b999_zoom_cache_sig\Shape999.bas',
                 'tests\b999_zoom_cache_sig\red999.bmp')) {
    if (-not (Test-Path -LiteralPath (Join-Path $root $f))) { $bad += ('R14 fixture missing: ' + $f) }
}
$form999Path = Join-Path $root 'tests\b999_zoom_cache_sig\Form999.frm'
if (Test-Path -LiteralPath $form999Path) {
    $form999Text = Get-Content -LiteralPath $form999Path -Raw
    foreach ($d in @('p.Handle', 'SetPixel memDC, 0, 0, &H00FF00&')) {
        if (-not $form999Text.Contains($d)) { $bad += ('R14 Form999.frm missing: ' + $d) }
    }
}
if (-not $rt.Contains('b999_zoom_cache_sig\b999.vbp')) { $bad += 'R14 fixture vbp not registered in tests/run_tests.ps1' }
if (-not $rt.Contains('b999_zoom_cache_sig_shape')) { $bad += 'R14 Shape999 codegen-note not registered in tests/run_tests.ps1' }
if (-not $rt.Contains('C3_NO_ZOOM_GDIPLUS=1')) { $bad += 'R14 GDI+ off run not registered in tests/run_tests.ps1' }
if (-not $rt.Contains('hit=1 lru=3/8')) { $bad += 'R14 LRU hit needle missing in tests/run_tests.ps1' }
if (-not $rt.Contains('B999-DONE')) { $bad += 'R14 B999-DONE expected output missing in tests/run_tests.ps1' }

if ($bad.Count -ne 0) {
    foreach ($b in $bad) { Write-Host ("FAIL " + $b) -ForegroundColor Red }
    exit 1
}
Write-Host "PASS vb_olb (R1 16 VBGlobal members, R2 semantics/types, R3 lowering, R4 RTL dispatch/Licenses, R5 64-bit pointer width, R6 fixture, R7 late-bound objects, R8 _NewEnum, R9 remaining boundaries, R10 Printer optional members, R11 Printer remaining properties + Scale, R12 per-slot Printer/DEVMODE/draw wiring + Set Forms collection, R13 per-device font cache + Zoom raster layer + wide dashed pen, R14 Zoom LRU/SSE2/source fingerprint)"
exit 0
