# check_b861_declare_alias_order.ps1 - 跨模块 Declare 别名目标全工程预登记 (账 #b861)
#
# 病因 (KafraDesk frmPopup.OpenFolder):
#   modAPI.bas 声明 `Public Declare Function ShellExecute Lib "shell32" Alias "ShellExecuteA" ...`，
#   但调用方 frmPopup.frm 在 .vbp 模块序里排在 modAPI 之前。旧实现要等声明模块的 header
#   在模块循环里被访问时才 registerDeclareDiTarget，调用点先发码必然 miss → 退裸 VB 名
#   `ShellExecute(...)`；该名被 Windows SDK /DUNICODE 展开为 ShellExecuteW，而调用点已按
#   VB6 语义生成 char* ANSI 缓冲 → 窄缓冲交给宽 API，ShellExecute 静默失败。
#
# 修法: 模块循环前按全工程 DeclareDecl 预登记别名路 DI 目标；调用点直接发 vb6_di_<导出>。
#
# 判据:
#   R1 CCodeGen 新增公共静态 preRegisterDeclareAliasTargets 声明/实现，复用别名路命名规则。
#   R2 driver 模块循环在 for (size_t i...) 之前收集全部 DeclareDecl 并调用预登记。
#   R3 夹具 b861_xmod_alias_ansi: Form1.frm 排在 DeclApi.bas 之前，DeclApi 声明
#      GetModuleHandle Alias "GetModuleHandleA" (SDK 通用宏名)，Form1 调用并检查句柄非 0。
#   R4 run_tests 登记静态门 / emit 正针(直发 vb6_di_GetModuleHandleA) / emit 反针(无裸名) /
#      双架构运行期。
#
# 用法: powershell -File scripts\check_b861_declare_alias_order.ps1 ; 退出码 0=全绿

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
if ($env:C3_CHECK_ROOT) { $root = $env:C3_CHECK_ROOT }

$api = Join-Path $root 'src\backend\decl\cgen_decl_api.cpp'
$apiDecl = Join-Path $root 'src\backend\detail\util\cgen_api.inc'
$loop = Join-Path $root 'src\driver\detail\driver_codegen_module_loop.inc'
$runner = Join-Path $root 'tests\run_tests.ps1'
$dir = Join-Path $root 'tests\b861_xmod_alias_ansi'
$vbp = Join-Path $dir 'B861.vbp'
$frm = Join-Path $dir 'Form1.frm'
$bas = Join-Path $dir 'DeclApi.bas'

$script:red = 0
function Read-Text($p) { return [System.IO.File]::ReadAllText($p) }
function Has($what, $cond) {
    if ($cond) { Write-Host ("  ok   " + $what) -ForegroundColor Green }
    else { Write-Host ("  RED  " + $what) -ForegroundColor Red; $script:red++ }
}

$ac = Read-Text $api
Has "R1 preRegisterDeclareAliasTargets 实现存在且调用 registerDeclareDiTarget" (
    $ac.Contains('void CCodeGen::preRegisterDeclareAliasTargets(const std::vector<const DeclareDecl*>& decls)') -and
    $ac.Contains('registerDeclareDiTarget(funcLower, cLinkIdent);'))
$ad = Read-Text $apiDecl
Has "R1 cgen_api 公开声明 preRegisterDeclareAliasTargets" (
    $ad.Contains('static void preRegisterDeclareAliasTargets(const std::vector<const DeclareDecl*>& decls);'))

$lc = Read-Text $loop
$preIdx = $lc.IndexOf('CCodeGen::preRegisterDeclareAliasTargets(declareAliasDecls);')
$loopIdx = $lc.IndexOf('for (size_t i = 0; i < modules_.size(); i++)')
Has "R2 driver 模块循环前调用预登记 (pre=$preIdx loop=$loopIdx)" (
    $preIdx -gt 0 -and $loopIdx -gt $preIdx -and
    $lc.Contains('ASTNodeKind::DeclareDecl') -and
    $lc.Contains('static_cast<const DeclareDecl*>(d.get())'))

Has "R3 夹具 B861.vbp / Form1.frm / DeclApi.bas 在位" (
    (Test-Path -LiteralPath $vbp) -and (Test-Path -LiteralPath $frm) -and (Test-Path -LiteralPath $bas))
$vc = Read-Text $vbp
$frmPos = $vc.IndexOf('Form=Form1.frm')
$basPos = $vc.IndexOf('Module=DeclApi; DeclApi.bas')
Has "R3 夹具调用模块排在声明模块之前 (frm=$frmPos bas=$basPos)" (
    $frmPos -ge 0 -and $basPos -gt $frmPos)
$bc = Read-Text $bas
Has "R3 声明模块使用 SDK A/W 通用名 + Alias A" (
    $bc.Contains('Declare Function GetModuleHandle Lib "kernel32" Alias "GetModuleHandleA"') -and
    $bc.Contains('ByVal lpModuleName As String'))
$fc = Read-Text $frm
Has "R3 调用模块实际调用并检查非 0" (
    $fc.Contains('GetModuleHandle("kernel32.dll") <> 0') -and
    $fc.Contains('B861-HANDLE-OK=True') -and
    $fc.Contains('B861-DONE'))

$rt = Read-Text $runner
Has "R4 run_tests 登记静态门脚本" ($rt.Contains('check_b861_declare_alias_order.ps1'))
Has "R4 run_tests 登记夹具 emit 正针" (
    $rt.Contains('b861_xmod_alias_ansi_shape') -and $rt.Contains('vb6_di_GetModuleHandleA('))
Has "R4 run_tests 登记夹具 emit 反针" ($rt.Contains('b861_xmod_alias_ansi_no_bare'))
Has "R4 run_tests 登记双架构运行期" (
    $rt.Contains("Test-Vbp 'b861_xmod_alias_ansi'") -and
    $rt.Contains("Test-Vbp 'b861_xmod_alias_ansi_x86'"))

# KafraDesk 实证：modAPI 的 Shell_NotifyIconA / LoadCursorFromFileA 也因调用模块前置
# 改走 DI 直发，RTL 必须有对应转发桩，否则 LNK2019。
$u32 = Read-Text (Join-Path $root 'src\rtl\core\di\vb6_di_user32_stubs.c')
$sh = Read-Text (Join-Path $root 'src\rtl\core\di\vb6_di_shell_stubs.c')
Has "R5 RTL 补齐跨模块别名直发所需桩 LoadCursorFromFileA / Shell_NotifyIconA" (
    $u32.Contains('vb6_di_LoadCursorFromFileA(BSTR lpFileName)') -and
    $u32.Contains('LoadCursorFromFileA)(lpFileName)') -and
    $sh.Contains('vb6_di_Shell_NotifyIconA(int32_t dwMessage, void* lpData)') -and
    $sh.Contains('Shell_NotifyIconA)(dwMessage, lpData)'))

if ($script:red -gt 0) { Write-Host ("FAILED (" + $script:red + " 项)") -ForegroundColor Red; exit 1 }
Write-Host "PASS: b861 跨模块 Declare 别名目标全工程预登记 + 夹具/登记在位" -ForegroundColor Green
exit 0