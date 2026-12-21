# check_b851_tlb_dllimport.ps1 - typelib TKIND_MODULE [dllimport] 函数登记为全局 Declare (账 #b851)
#
# 病因 (KafraDesk 簇 D/E/A3/A4):
#   - WinSubHook.tlb 的 TKIND_MODULE 函数带 [dllimport] 入口, C3 只登记了枚举/常量, 函数未登记为
#     Declare 符号 ⇒ 裸名/库名限定调用退成 vb6_WinSubHook_<F> 或隐式 VARIANT, 实参不取址 (C2172/C2440);
#   - 跨模块 Public Declare 的无括号裸调用 (ReleaseCapture) 在 projPubProcs 里缺 DeclareDecl;
#   - typelib 接口形参的 ObjPtr 被误当 Variant 包 vb6_VariantToObjectVal (C2440);
#   - 跨窗体控件数组 UBound 与跨窗体 PopupMenu 缺代码生成 (C2198 / LNK2019)。
#
# 判据 (回退防护):
#   R1 TLB 解析 + driver 登记: hasDllEntry/GetDllEntry, typelibDiTarget/typelibDiProto,
#      makeTypelibDllImportSymbol, DeclareDecl 进 projPubProcs, char* 进 ANSI 名单。
#   R2 cgen 消费: typelibDiTarget 的 Declare 分支 + 库限定分支(含本模块同名 Declare 遮蔽时取共享层),
#      原型 ensure/guard, A4 ObjPtr 挡板, 控件数组 UBound, 跨窗体 PopupMenu。
#   R3 RTL: 10 个新增 DI 桩 + vb6_MenuTrackPopupProxy + di_stubs_manifest 登记。
#   R4 夹具 b851_tlb_dllimport 在位且 run_tests.ps1 已登记静态门与 emit 正/反针。
#
# 用法: powershell -File scripts\check_b851_tlb_dllimport.ps1 ; 退出码 0=全绿

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
if ($env:C3_CHECK_ROOT) { $root = $env:C3_CHECK_ROOT }

$tlbHpp  = Join-Path $root 'src\com\typelib_parser.hpp'
$tlbCpp  = Join-Path $root 'src\com\typelib_parser_parse.cpp'
$symHpp  = Join-Path $root 'src\semantics\symbol_table.hpp'
$drv     = Join-Path $root 'src\driver\driver_semantics.cpp'
$epi     = Join-Path $root 'src\backend\detail\base\cgen_base_generate_epilogue.inc'
$identB  = Join-Path $root 'src\backend\detail\expr\cgen_expr_ident_builtin.inc'
$m22     = Join-Path $root 'src\backend\detail\expr\cgen_expr_member_m22_module.inc'
$calleeP = Join-Path $root 'src\backend\detail\expr\cgen_expr_call_callee_params.inc'
$utilT   = Join-Path $root 'src\backend\cgen_util_type.cpp'
$memberC = Join-Path $root 'src\backend\expr\cgen_expr_member.cpp'
$callC   = Join-Path $root 'src\backend\stmt\cgen_call.cpp'
$user32  = Join-Path $root 'src\rtl\core\di\vb6_di_user32_stubs.c'
$win32   = Join-Path $root 'src\rtl\core\di\vb6_di_win32_stubs.c'
$com     = Join-Path $root 'src\rtl\core\di\vb6_di_com_stubs.c'
$menuC   = Join-Path $root 'src\rtl\core\vb6forms\vb6forms_menuproxy.c'
$manifest= Join-Path $root 'scripts\di_stubs_manifest.txt'
$runner  = Join-Path $root 'tests\run_tests.ps1'
$vbp     = Join-Path $root 'tests\b851_tlb_dllimport\B851.vbp'
$bas     = Join-Path $root 'tests\b851_tlb_dllimport\b851.bas'
$declbas = Join-Path $root 'tests\b851_tlb_dllimport\b851decl.bas'
$frm     = Join-Path $root 'tests\b851_tlb_dllimport\F.frm'
$tlb     = Join-Path $root 'tests\b851_tlb_dllimport\WinSubHook.tlb'

$script:red = 0
function Read-Text($p) { return [System.IO.File]::ReadAllText($p) }
function Has($what, $cond) {
    if ($cond) { Write-Host ("  ok   " + $what) -ForegroundColor Green }
    else { Write-Host ("  RED  " + $what) -ForegroundColor Red; $script:red++ }
}

$th = Read-Text $tlbHpp
Has "R1 解析器记录 hasDllEntry/dllEntry" ($th.Contains('hasDllEntry') -and $th.Contains('dllEntry'))
$tc = Read-Text $tlbCpp
Has "R1 parseModule 调 GetDllEntry" ($tc.Contains('GetDllEntry('))
$sh = Read-Text $symHpp
Has "R1 Symbol 带 typelibDiTarget/typelibDiProto" ($sh.Contains('typelibDiTarget') -and $sh.Contains('typelibDiProto'))
$dr = Read-Text $drv
Has "R1 driver 造 DI 符号" ($dr.Contains('makeTypelibDllImportSymbol') -and $dr.Contains('typelibAbiToVb6') -and $dr.Contains('typelibDiProtoType'))
Has "R1 driver 调 helper 登记 [dllimport]" ($dr.Contains('if (!func.hasDllEntry || func.dllEntry.empty()) continue;'))
Has "R1 ANSI 名单含 dllimport char* 形参" ($dr.Contains('collectDeclareAnsiNames') -and $dr.Contains('abiType == "char*"'))
Has "R1 projPubProcs 收 DeclareDecl" ($dr.Contains('case ASTNodeKind::DeclareDecl'))

$ep = Read-Text $epi
Has "R2 头文件注入 TLB DI 原型 guard" ($ep.Contains('VB6_TLBDI_'))
$ib = Read-Text $identB
Has "R2 裸名 Declare 分支优先 typelibDiTarget" ($ib.Contains('!sym->typelibDiTarget.empty()'))
$mm = Read-Text $m22
Has "R2 库限定分支发 typelibDiTarget" ($mm.Contains('!bs848->typelibDiTarget.empty()'))
Has "R2 共享层优先 (本模块同名 Declare 遮蔽时)" ($mm.Contains('symTab_.sharedScope()') -and $mm.Contains('shSym851'))
$cp = Read-Text $calleeP
Has "R2 库限定 callee 保形参表" ($cp.Contains('!funcSym->typelibDiTarget.empty()'))
Has "R2 库限定 callee 共享层优先" ($cp.Contains('knownTypelibLibNames_.count(qualLowerT)') -and $cp.Contains('tlSymT'))
Has "R2 库限定 ANSI 编组判定" ($cp.Contains('isDeclareAnsiCall'))
$ut = Read-Text $utilT
Has "R2 A4 ObjPtr 挡板 knownTypedComVars_" ($ut.Contains('knownTypedComVars_'))
$mc = Read-Text $memberC
Has "R2 跨窗体控件数组 UBound" ($mc.Contains('external ctrl array UBound') -and $mc.Contains('external ctrl array LBound'))
$cc = Read-Text $callC
Has "R2 跨窗体 PopupMenu 代理调用" ($cc.Contains('vb6_MenuTrackPopupProxy'))

$u32 = Read-Text $user32
Has "R3 user32 桩 DefWindowProcA/RegisterClassExA/UnregisterClassA" (
    $u32.Contains('vb6_di_DefWindowProcA') -and $u32.Contains('vb6_di_RegisterClassExA') -and $u32.Contains('vb6_di_UnregisterClassA'))
Has "R3 user32 桩 GetRegionData/ExtCreateRegion" ($u32.Contains('vb6_di_GetRegionData') -and $u32.Contains('vb6_di_ExtCreateRegion'))
$w32 = Read-Text $win32
Has "R3 win32 桩 FindResourceA/LoadLibraryExA" ($w32.Contains('vb6_di_FindResourceA') -and $w32.Contains('vb6_di_LoadLibraryExA'))
$cst = Read-Text $com
Has "R3 com 桩 RegCreateKeyExA/RegDeleteValueA/RegSetValueExA" (
    $cst.Contains('vb6_di_RegCreateKeyExA') -and $cst.Contains('vb6_di_RegDeleteValueA') -and $cst.Contains('vb6_di_RegSetValueExA'))
$mn = Read-Text $menuC
Has "R3 MenuTrackPopupProxy 定义 (非 RETURNCMD + PostMessage WM_NULL)" (
    $mn.Contains('void vb6_MenuTrackPopupProxy(') -and $mn.Contains('PostMessageW') -and $mn.Contains('SetForegroundWindow'))
$mf = Read-Text $manifest
Has "R3 di_stubs_manifest 登记 10 个新桩" (
    $mf.Contains('vb6_di_DefWindowProcA') -and $mf.Contains('vb6_di_RegisterClassExA') -and
    $mf.Contains('vb6_di_UnregisterClassA') -and $mf.Contains('vb6_di_GetRegionData') -and
    $mf.Contains('vb6_di_ExtCreateRegion') -and $mf.Contains('vb6_di_FindResourceA') -and
    $mf.Contains('vb6_di_LoadLibraryExA') -and $mf.Contains('vb6_di_RegCreateKeyExA') -and
    $mf.Contains('vb6_di_RegDeleteValueA') -and $mf.Contains('vb6_di_RegSetValueExA'))

Has "R4 B851.vbp 在位" (Test-Path -LiteralPath $vbp)
Has "R4 b851.bas 在位" (Test-Path -LiteralPath $bas)
Has "R4 b851decl.bas 在位" (Test-Path -LiteralPath $declbas)
Has "R4 F.frm 在位" (Test-Path -LiteralPath $frm)
Has "R4 vendored WinSubHook.tlb 在位" (Test-Path -LiteralPath $tlb)
$rt = Read-Text $runner
Has "R4 run_tests 登记静态门" ($rt.Contains('check_b851_tlb_dllimport.ps1'))
Has "R4 run_tests 登记夹具" ($rt.Contains('b851_tlb_dllimport\B851.vbp'))
Has "R4 run_tests 正针 typelib DI 调用" (
    $rt.Contains('t = vb6_di_GetTickCount();') -and $rt.Contains('x = vb6_di_CallWindowProcA(0, 0, 0, 0, 0);') -and
    $rt.Contains('vb6_di_GetWindowRect(0, (void*)&(rc));'))
Has "R4 run_tests 正针限定 CopyMemory/PopupMenu/UBound/ObjPtr" (
    $rt.Contains('vb6_di_RtlMoveMemory((void*)&(x), (void*)&(t), 4);') -and
    $rt.Contains('vb6_MenuTrackPopupProxy(vb6_form_ctrl_F_m1(), (void*)vb6_form_hwnd_F());') -and
    $rt.Contains('external ctrl array UBound') -and
    $rt.Contains('q = vb6_ChkLong(vb6_ObjPtr((*o)));'))
Has "R4 run_tests 反针 (无 vb6_WinSubHook_/无 VariantToObjectVal)" (
    $rt.Contains('vb6_WinSubHook_CopyMemory') -and $rt.Contains('vb6_VariantToObjectVal((*o))'))

if ($script:red -gt 0) { Write-Host ("FAILED (" + $script:red + " 项)") -ForegroundColor Red; exit 1 }
Write-Host "PASS: b851 typelib [dllimport] 全局 Declare + 夹具/登记在位" -ForegroundColor Green
exit 0