# check_b859_dir_attributes.ps1 - Dir() 无参续读 + attributes 属性过滤 (账 #b859)
#
# 病因 (KafraDesk frmPopup.ShowItems 存储列表):
#   - 第一趟 `Dir(curPath & "\*.*", vbDirectory)` 收目录, 第二趟 `Dir(..., vbNormal)` 收文件;
#   - 旧发码把 `a = Dir` (无参续读) 发成函数指针 `vb6_Dir` 交给 vb6_BSTR_Assign ⇒
#     第一项之后就读不到下一条 (每趟只列首项);
#   - RTL vb6_Dir 完全没看 attributes 位 ⇒ vbNormal 那趟把子目录也交出来, 储存列表里
#     同一目录出现两次 (\Testdir 来自 vbDirectory 那趟, Testdir 来自 vbNormal 那趟)。
#
# 判据:
#   R1 ident 路径仅在非 callee 上下文的裸 Dir 发 vb6_Dir(NULL, 0);
#      调用路径 (asCallCallee_=true) 仍发裸 vb6_Dir 让外层拼实参。
#   R2 RTL vb6_DirAccept 按 VB6 口径比 Hidden/System/Directory 位, 首调缓存 attributes,
#      继续搜索走同一过滤; vb_Dir 新搜索/续读两处都过它。
#   R3 夹具 b859_dir_attributes (vbDirectory / vbNormal 两趟点名) + run_tests 静态门/
#      emit 针/双架构运行期已登记。
#
# 用法: powershell -File scripts\check_b859_dir_attributes.ps1 ; 退出码 0=全绿

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
if ($env:C3_CHECK_ROOT) { $root = $env:C3_CHECK_ROOT }

$ident = Join-Path $root 'src\backend\detail\expr\cgen_expr_ident_builtin.inc'
$rtl = Join-Path $root 'src\rtl\core\vb6rtl\vb6rtl_system.c'
$runner = Join-Path $root 'tests\run_tests.ps1'
$dir = Join-Path $root 'tests\b859_dir_attributes'
$vbp = Join-Path $dir 'B859.vbp'
$mod = Join-Path $dir 'ModB859.bas'

$script:red = 0
function Read-Text($p) { return [System.IO.File]::ReadAllText($p) }
function Has($what, $cond) {
    if ($cond) { Write-Host ("  ok   " + $what) -ForegroundColor Green }
    else { Write-Host ("  RED  " + $what) -ForegroundColor Red; $script:red++ }
}

$ic = Read-Text $ident
Has "R1 ident 裸 Dir 分支标记 b859 且认 asCallCallee_" (
    $ic.Contains('b859:') -and $ic.Contains('if (lower == "dir" && !asCallCallee_)'))
Has "R1 ident 裸 Dir 发续读调用 vb6_Dir(NULL, 0)" ($ic.Contains('lastExpr_ = "vb6_Dir(NULL, 0)";'))
Has "R1 调用路径保持裸 vb6_Dir (不让外层拼实参变形)" (
    $ic.Contains('lastExpr_ = it->second;'))

$rc = Read-Text $rtl
Has "R2 RTL 新增 vb6_DirAccept 过滤函数" (
    $rc.Contains('static int vb6_DirAccept(const WIN32_FIND_DATAW* fd, int32_t attributes)'))
Has "R2 属性位按 Hidden/System/Directory 三枚比请求 attributes" (
    $rc.Contains('FILE_ATTRIBUTE_DIRECTORY | FILE_ATTRIBUTE_HIDDEN | FILE_ATTRIBUTE_SYSTEM') -and
    $rc.Contains('(~(DWORD)attributes)') -and $rc.Contains('== 0;'))
Has "R2 首调缓存 attributes 且新搜索/续读都过 vb6_DirAccept" (
    $rc.Contains('vb6_dir_attributes = attributes;') -and
    $rc.Contains('while (!vb6_DirAccept(&vb6_dir_data, vb6_dir_attributes))') -and
    $rc.Contains('if (!vb6_DirAccept(&vb6_dir_data, vb6_dir_attributes))'))
Has "R2 继续搜索仍跳过 . 和 .." ($rc.Contains('wcscmp(fd->cFileName, L".") == 0'))
Has "R2b 精确路径查询保留存在性语义 (无通配符跳过属性过滤)" (
    $rc.Contains('vb6_dir_exact = 1;') -and
    $rc.Contains('if (vb6_dir_exact)') -and
    $rc.Contains('if (dc == L''*'' || dc == L''?'') { vb6_dir_exact = 0; break; }'))
Has "R2b 通配符扫描走 BSTR 长度索引 (owned_temp_keeps 静态门口径)" (
    $rc.Contains('int dirPathLen = vb6_BSTR_Len(pathname);') -and
    -not $rc.Contains('for (const wchar_t* p = pathname'))

Has "R3 B859.vbp / ModB859.bas 在位" ((Test-Path -LiteralPath $vbp) -and (Test-Path -LiteralPath $mod))
$mc = Read-Text $mod
Has "R3 ModB859 同时点名 vbDirectory 与 vbNormal 两趟" (
    $mc.Contains('Dir(d & "\*.*", vbDirectory)') -and $mc.Contains('Dir(d & "\*.*", vbNormal)') -and
    $mc.Contains('a = Dir'))
Has "R3 夹具打印三格判据" (
    $mc.Contains('B859-DIRATTR dir=') -and $mc.Contains('B859-NORMAL dir=') -and $mc.Contains('B859-DONE'))

$rt = Read-Text $runner
Has "R3 run_tests 登记静态门脚本" ($rt.Contains('check_b859_dir_attributes.ps1'))
Has "R3 run_tests 登记夹具 emit 正针" (
    $rt.Contains('b859_dir_attributes_shape') -and $rt.Contains('vb6_Dir(NULL, 0)'))
Has "R3 run_tests 登记夹具 emit 反针" ($rt.Contains('b859_dir_attributes_no_bare_fnptr'))
Has "R3 run_tests 登记双架构运行期" (
    $rt.Contains("Test-Vbp 'b859_dir_attributes'") -and $rt.Contains("Test-Vbp 'b859_dir_attributes_x86'"))

if ($script:red -gt 0) { Write-Host ("FAILED (" + $script:red + " 项)") -ForegroundColor Red; exit 1 }
Write-Host "PASS: b859 Dir() 续读 + attributes 过滤 + 夹具/登记在位" -ForegroundColor Green
exit 0
