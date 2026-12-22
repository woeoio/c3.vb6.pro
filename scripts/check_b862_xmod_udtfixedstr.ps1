# check_b862_xmod_udtfixedstr.ps1 - 跨模块 UDT 定长串字段赋值的符号表长度兜底 (账 #b862)
#
# 病因 (KafraDesk frmTray.Form_Load 托盘 tooltip):
#   modAPI.bas 声明 `Type NOTIFYICONDATA: szTip As String * 64`，但调用方 frmTray.frm
#   在 .vbp 模块序里排在 modAPI 之前。发码侧 udtFixedStrFieldLen_ 在生成每个模块前
#   清空，跨模块时 fixedStrLenOfExpr 查不到 .szTip 的定长长度 → 目标按动态 BSTR 落
#   vb6_BSTR_AssignMove(&_vb6_with_0->szTip, ...)，把 4 字节 BSTR 指针写进 char[64]
#   起始处，Shell_NotifyIcon 注册的 tooltip 变成乱码（同时 RTL vb6_FixedStrAssign
#   遇内嵌 vbNullChar 会截在第一个 NUL，补齐时丢终止符）。
#
# 修法:
#   R1 符号表 UdtMemberInfo 增加 fixedStringLen，声明模块 Pass1 注册 Const 后由
#      fillTypeMemberFixedBounds 补折定长串长度 N。
#   R2 fixedStrLenOfExpr 对 MemberAccessExpr / WithMemberExpr 查 udtFixedStrFieldLen_
#      未命中时回退 symbols 的 udtMembers.fixedStringLen。
#   R3 RTL vb6_FixedStrAssign 按完整 ANSI 长度拷贝（保留内嵌 NUL），不再遇 NUL 即停。
#   R4 夹具 b862_xmod_udtfixedstr 的 Form1 排在 DeclType.bas 之前，直接与 With 两种
#      赋值都要发 vb6_FixedStrAssign*，运行期读回 NUL 位置/前缀/Len。
#
# 用法: powershell -File scripts\check_b862_xmod_udtfixedstr.ps1 ; 退出码 0=全绿

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
if ($env:C3_CHECK_ROOT) { $root = $env:C3_CHECK_ROOT }

$sym = Join-Path $root 'src\semantics\symbol_table.hpp'
$sem = Join-Path $root 'src\semantics\semantic_analyzer_decl_type.cpp'
$cgen = Join-Path $root 'src\backend\cgen_util_classtype.cpp'
$bstr = Join-Path $root 'src\rtl\core\vb6rtl\vb6rtl_bstr.h'
$runner = Join-Path $root 'tests\run_tests.ps1'
$dir = Join-Path $root 'tests\b862_xmod_udtfixedstr'
$vbp = Join-Path $dir 'B862.vbp'
$frm = Join-Path $dir 'Form1.frm'
$bas = Join-Path $dir 'DeclType.bas'

$script:red = 0
function Read-Text($p) { return [System.IO.File]::ReadAllText($p) }
function Has($what, $cond) {
    if ($cond) { Write-Host ("  ok   " + $what) -ForegroundColor Green }
    else { Write-Host ("  RED  " + $what) -ForegroundColor Red; $script:red++ }
}

$sc = Read-Text $sym
Has "R1 符号表 UdtMemberInfo 带 fixedStringLen" (
    $sc.Contains('int32_t fixedStringLen = 0;') -and
    $sc.Contains('bool isFixedString = false;'))

$sm = Read-Text $sem
Has "R1 fillTypeMemberFixedBounds 补折定长串长度并写 fixedStringLen" (
    $sm.Contains('ASTNodeKind::FixedStringTypeRef') -and
    $sm.Contains('mi.fixedStringLen = (int32_t)fsLen;') -and
    $sm.Contains('evalEnumMemberConstInt(fsType.length.get(), fsLen'))

$cc = Read-Text $cgen
Has "R2 fixedStrLenOfExpr 查符号表 fixedStringLen 兜底" (
    $cc.Contains('mi.isFixedString && mi.fixedStringLen > 0') -and
    $cc.Contains('return std::to_string(mi.fixedStringLen);'))
Has "R2 MemberAccess / WithMember 两处都走 lookupFixedStrLen" (
    $cc.Contains('return lookupFixedStrLen(objUdt, ma.memberName);') -and
    $cc.Contains('return lookupFixedStrLen(vit->second, wmFs.memberName);'))

$bc = Read-Text $bstr
$fsStart = $bc.IndexOf('static inline void vb6_FixedStrAssign(char* buf, int32_t cap, BSTR value)')
$fsEnd = $bc.IndexOf('static inline void vb6_FixedStrAssignFree', $fsStart)
$fsBody = if ($fsStart -ge 0 -and $fsEnd -gt $fsStart) { $bc.Substring($fsStart, $fsEnd - $fsStart) } else { '' }
Has "R3 vb6_FixedStrAssign 按完整 ANSI 长度拷贝 (保留内嵌 NUL)" (
    $fsBody.Contains('vb6_BSTR_ToANSILen(value)') -and
    $fsBody.Contains('int32_t n = srcLen < cap ? srcLen : cap;') -and
    $fsBody.Contains('memcpy(buf, src, (size_t)n);') -and
    -not $fsBody.Contains("src[n] != '\0'"))

Has "R4 夹具 B862.vbp / Form1.frm / DeclType.bas 在位" (
    (Test-Path -LiteralPath $vbp) -and (Test-Path -LiteralPath $frm) -and (Test-Path -LiteralPath $bas))
$vc = Read-Text $vbp
$frmPos = $vc.IndexOf('Form=Form1.frm')
$basPos = $vc.IndexOf('Module=DeclType; DeclType.bas')
Has "R4 夹具调用模块排在声明模块之前 (frm=$frmPos bas=$basPos)" (
    $frmPos -ge 0 -and $basPos -gt $frmPos)
$dc = Read-Text $bas
Has "R4 声明模块导出 UDT 定长串字段 String * 64" (
    $dc.Contains('Public Type TNotif') -and $dc.Contains('szTip As String * 64'))
$fc = Read-Text $frm
Has "R4 调用模块直接赋值与 With 块赋值均存在" (
    $fc.Contains('r.szTip = "abc" & vbNullChar') -and
    $fc.Contains('.szTip = "xyz" & vbNullChar') -and
    $fc.Contains('InStr(r.szTip, vbNullChar)') -and
    $fc.Contains('InStr(.szTip, vbNullChar)'))

$rt = Read-Text $runner
Has "R5 run_tests 登记静态门脚本" ($rt.Contains('check_b862_xmod_udtfixedstr.ps1'))
Has "R5 run_tests 登记夹具 emit 正针" (
    $rt.Contains('b862_xmod_udtfixedstr_shape') -and
    $rt.Contains('vb6_FixedStrAssignFree(r.szTip, 64, ') -and
    $rt.Contains('vb6_FixedStrAssignFree(_vb6_with_0->szTip, 64, '))
Has "R5 run_tests 登记夹具 emit 反针" ($rt.Contains('b862_xmod_udtfixedstr_no_bstrmove'))
Has "R5 run_tests 登记双架构运行期" (
    $rt.Contains("Test-Vbp 'b862_xmod_udtfixedstr'") -and
    $rt.Contains("Test-Vbp 'b862_xmod_udtfixedstr_x86'"))

if ($script:red -gt 0) { Write-Host ("FAILED (" + $script:red + " 项)") -ForegroundColor Red; exit 1 }
Write-Host "PASS: b862 跨模块 UDT 定长串字段符号表长度兜底 + 夹具/登记在位" -ForegroundColor Green
exit 0