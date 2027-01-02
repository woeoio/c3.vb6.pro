# gen_builtin_mscomct2_sigs.ps1 - 生成 src\com\builtin_mscomct2_sigs.inc (P242)
#
# 这张表是**生成物**，用途见 TypeLibParser::registerBuiltinMscomct2Typelib()：
# 没有注册（甚至没有安装）MSCOMCT2.OCX 的机器上，VB6 工程里的
#   Object={86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0; MSCOMCT2.OCX
# 仍要拿到与有库时完全相同的期绑定类型，完全脱离 OCX 依赖。
#
# 两步:
#   1) 用编译器把本机真库吐成 TSV（只读诊断，不改任何代码）:
#        .build\C3.exe <任一.bas> --typelib "C:\Program Files (x86)\VB6Mini\lib\microsoft\MSCOMCT2.OCX" --dump-com-sigs MSComCtl2 > mscomct2_sigs.tsv
#      （注意 filter 大小写敏感；写 MSComCtl2 才命中全部 coclass / 枚举 / 事件源）
#   2) 跑本脚本:  pwsh -File scripts\gen_builtin_mscomct2_sigs.ps1 [-Tsv <路径>]
#
# 验收口径（不要跳过）: powershell -File scripts\check_b1003_mscomct2_typelib.ps1
#   有库/无库（C3_TEST_NO_MSCOMCT2_TLB=1）两种编译的发码必须一致；
#   本库 IAnimation/IUpDown/IMonthView/IDTPicker/IFlatSB 的 hWnd 为 OLE_HANDLE/LongPtr（get/param 共 8 槽），x86/x64 宽度必须正确。
param(
    [string]$Tsv = (Join-Path $env:TEMP 'c3_mscomct2_sigs.tsv')
)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
Set-Location $root

if (-not (Test-Path -LiteralPath $Tsv)) {
    Write-Host ("FAIL 找不到 TSV: " + $Tsv)
    Write-Host "     先跑: .build\C3.exe <任一.bas> --typelib "C:\Program Files (x86)\VB6Mini\lib\microsoft\MSCOMCT2.OCX" --dump-com-sigs MSComCtl2 > " + $Tsv
    exit 1
}

$lines = Get-Content -LiteralPath $Tsv -Encoding UTF8

$ifaces = [ordered]@{}
$ifaceOrder = New-Object System.Collections.ArrayList
$classes = New-Object System.Collections.ArrayList
$classSeen = @{}
$enums = [ordered]@{}
$enumOrder = New-Object System.Collections.ArrayList
$ifMeta = @{}

$curIface = $null
$curMember = $null
$tlbPath = ''

function ParseOptBool([string]$s) { return ($s -eq 'opt=1') }

foreach ($ln in $lines) {
    if ([string]::IsNullOrWhiteSpace($ln)) { continue }
    $f = $ln -split "`t"
    switch ($f[0]) {
        'TL' {
            if ($f.Count -ge 4) { $tlbPath = $f[3] }
            break
        }
        'IF' {
            # IF <cls> <iface> <iid> dual=.. dispatch=.. default=..
            $ifName = $f[2]
            if (-not $ifMeta.ContainsKey($ifName)) {
                $dual = $false; $disp = $false; $dflt = ''
                foreach ($part in $f[3..($f.Count - 1)]) {
                    if ($part -like 'dual=*') { $dual = ($part -eq 'dual=1') }
                    elseif ($part -like 'dispatch=*') { $disp = ($part -eq 'dispatch=1') }
                    elseif ($part -like 'default=*') { $dflt = $part.Substring(8) }
                }
                $ifMeta[$ifName] = @{ dual = $dual; dispatch = $disp; dflt = $dflt }
            }
            break
        }
        'CC' {
            $cls = $f[1]
            if ($classSeen.ContainsKey($cls)) { break }
            $classSeen[$cls] = $true
            $src = ''
            if ($f.Count -gt 6) {
                foreach ($part in $f[6..($f.Count - 1)]) {
                    if ($part -like 'source=*') { $src = $part.Substring(7) }
                }
            }
            [void]$classes.Add([ordered]@{
                cls = $cls; progId = $f[2]; clsid = $f[3]; iface = $f[4]; source = $src
            })
            break
        }
        'IS' {
            # IS <iface> <iid> dual=.. dispatch=..
            $ifName = $f[1]
            if (-not $ifaces.Contains($ifName)) {
                $meta = if ($ifMeta.ContainsKey($ifName)) { $ifMeta[$ifName] } else {
                    $dual = ($f[3] -eq 'dual=1'); $disp = ($f[4] -eq 'dispatch=1')
                    @{ dual = $dual; dispatch = $disp; dflt = '' }
                }
                $obj = [ordered]@{
                    name = $ifName; iid = $f[2]
                    dual = [bool]$meta.dual; dispatch = [bool]$meta.dispatch
                    dfltName = [string]$meta.dflt; dfltReal = ''
                    members = New-Object System.Collections.ArrayList
                }
                $ifaces[$ifName] = $obj
                [void]$ifaceOrder.Add($obj)
                $curIface = $obj
            } else {
                $curIface = $ifaces[$ifName]
            }
            $curMember = $null
            break
        }
        'MS' {
            if (-not $curIface) { break }
            # MS <iface> <real> <kind> <ret> <memid> <vtbl> <nparams> [name=<returnTypeName>]
            $m = [ordered]@{
                real = $f[2]; kind = $f[3]; ret = $f[4]
                retName = ''; memid = [int64]$f[5]; vtbl = [int64]$f[6]
                nparams = [int]$f[7]
                params = New-Object System.Collections.ArrayList
            }
            if ($f.Count -gt 8) {
                foreach ($part in $f[8..($f.Count - 1)]) {
                    if ($part -like 'name=*') { $m.retName = $part.Substring(5) }
                }
            }
            [void]$curIface.members.Add($m)
            $curMember = $m
            break
        }
        'PS' {
            if (-not $curMember) { break }
            # PS <iface> <real> <paramName> <type> <dir> opt=0/1 [name=<typeName>]
            $pa = [ordered]@{
                name = $f[3]; type = $f[4]; dir = $f[5]
                opt = ($f[6] -eq 'opt=1'); typeName = ''
            }
            if ($f.Count -gt 7) {
                foreach ($part in $f[7..($f.Count - 1)]) {
                    if ($part -like 'name=*') { $pa.typeName = $part.Substring(5) }
                }
            }
            [void]$curMember.params.Add($pa)
            break
        }
        'EN' {
            # EN <enumName> <count>
            $enName = $f[1]
            if (-not $enums.Contains($enName)) {
                $eo = [ordered]@{
                    name = $enName
                    members = New-Object System.Collections.ArrayList
                }
                $enums[$enName] = $eo
                [void]$enumOrder.Add($eo)
            }
            break
        }
        'EM' {
            # EM <enumName> <memberName> <int64Value>
            $enName = $f[1]
            if (-not $enums.Contains($enName)) {
                $eo = [ordered]@{
                    name = $enName
                    members = New-Object System.Collections.ArrayList
                }
                $enums[$enName] = $eo
                [void]$enumOrder.Add($eo)
            }
            [void]$enums[$enName].members.Add([ordered]@{
                name = $f[2]; value = [int64]$f[3]
            })
            break
        }
    }
}

if ($ifaceOrder.Count -eq 0 -or $classes.Count -eq 0) {
    Write-Host "FAIL TSV 里没有解析到任何接口或 coclass，检查 --dump-com-sigs 输出是否完整"
    exit 1
}

# 默认成员名（dump 的 IF 行给的是小写 name）还原成接口成员表里的真实大小写
foreach ($iface in $ifaceOrder) {
    if ($iface.dfltName) {
        foreach ($m in $iface.members) {
            if ($m.real -ieq $iface.dfltName) { $iface.dfltReal = $m.real; break }
        }
    }
}

$ifaceIndex = @{}
for ($i = 0; $i -lt $ifaceOrder.Count; $i++) {
    $ifaceIndex[$ifaceOrder[$i].name] = $i
}

$sb = [System.Text.StringBuilder]::new()
function W([string]$s) { [void]$sb.AppendLine($s) }
function Esc([string]$s) {
    if ($null -eq $s) { return '' }
    return $s.Replace('\', '\\').Replace('"', '\"')
}
function BoolLit([bool]$b) { if ($b) { 'true' } else { 'false' } }

W '// ============================================================'
W '// 本文件是**生成物** —— 不要手改。'
W '//'
W '// 用途: TypeLibParser::registerBuiltinMscomct2Typelib() 的内建签名表。'
W '//       没有注册/安装 MSCOMCT2.OCX 的机器上，VBP 的'
W '//       Object={86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0; MSCOMCT2.OCX'
W '//       仍拿到与真库完全相同的 coclass / 接口 / 成员 / 枚举 / 事件源。'
W '//'
W '// 来源: `C3.exe --typelib MSCOMCT2.OCX --dump-com-sigs MSComCtl2` 的输出,'
W '//       再由 scripts\gen_builtin_mscomct2_sigs.ps1 机械转换。'
W ('//       生成时间: ' + (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'))
W ('//       源库: ' + $tlbPath)
W '//'
W '// 64 位: IAnimation/IUpDown/IMonthView/IDTPicker/IFlatSB 的 hWnd 为 OLE_HANDLE,'
W '//         经 TypeLibParser::mapTypeDesc 投影为 LongPtr(共 8 槽), x86/x64 宽度正确。'
W '//'
W '// 验收: scripts\check_b1003_mscomct2_typelib.ps1 —— 同一份夹具在「默认」与'
W '//       C3_TEST_NO_MSCOMCT2_TLB=1 两种编译下，发出的 C 必须逐字节相同。'
W '// ============================================================'
W ''
W 'struct BuiltinParam { const char* name; Vb6Type type; ComParamDir dir; bool opt; const char* typeName; };'
W 'struct BuiltinMember { const char* real; ComMemberKind kind; Vb6Type ret; const char* retName; int32_t memid; int32_t vtbl; int nparams; const BuiltinParam* params; };'
W 'struct BuiltinIface { const char* name; const char* iid; const char* dfltName; const char* dfltReal; bool dual; bool dispatch; int nmembers; const BuiltinMember* members; };'
W 'struct BuiltinClass { const char* cls; const char* progId; const char* clsid; int ifaceIdx; int sourceIdx; };'
W 'struct BuiltinEnumMember { const char* name; int64_t value; };'
W 'struct BuiltinEnum { const char* name; int nmembers; const BuiltinEnumMember* members; };'
W ''

$totalMembers = 0
for ($ii = 0; $ii -lt $ifaceOrder.Count; $ii++) {
    $iface = $ifaceOrder[$ii]
    $mi = 0
    $memberRows = New-Object System.Collections.ArrayList
    foreach ($m in $iface.members) {
        $pname = 'nullptr'; $pcount = 0
        if ($m.params.Count -gt 0) {
            $pname = "kMSP_$($ii)_$mi"
            W "static const BuiltinParam $pname[] = {"
            foreach ($p in $m.params) {
                W ("    { `"$(Esc $p.name)`", Vb6Type::$($p.type), ComParamDir::$($p.dir), $(BoolLit $p.opt), `"$(Esc $p.typeName)`" },")
            }
            W '};'
            $pcount = $m.params.Count
        }
        $retNameLit = if ($m.retName) { "`"$(Esc $m.retName)`"" } else { 'nullptr' }
        [void]$memberRows.Add("    { `"$(Esc $m.real)`", ComMemberKind::$($m.kind), Vb6Type::$($m.ret), $retNameLit, $($m.memid), $($m.vtbl), $pcount, $pname },")
        $mi++
        $totalMembers++
    }
    if ($memberRows.Count -eq 0) {
        # C++ 不允许零长数组；放一条空成员占位并让 nmembers=0 忽略它
        [void]$memberRows.Add('    { "", ComMemberKind::Method, Vb6Type::Variant, nullptr, 0, 0, 0, nullptr },')
    }
    W "static const BuiltinMember kMSM_$ii[] = {"
    foreach ($row in $memberRows) { W $row }
    W '};'
    W ''
}

W 'static const BuiltinIface kMscomct2Ifaces[] = {'
for ($ii = 0; $ii -lt $ifaceOrder.Count; $ii++) {
    $iface = $ifaceOrder[$ii]
    W ("    { `"$(Esc $iface.name)`", `"$(Esc $iface.iid)`", `"$(Esc $iface.dfltName)`", `"$(Esc $iface.dfltReal)`", $(BoolLit $iface.dual), $(BoolLit $iface.dispatch), $($iface.members.Count), kMSM_$ii },")
}
W '};'
W ''

W 'static const BuiltinClass kMscomct2Classes[] = {'
foreach ($c in $classes) {
    $ifIdx = if ($ifaceIndex.ContainsKey($c.iface)) { $ifaceIndex[$c.iface] } else { -1 }
    $srcIdx = -1
    if ($c.source -and $ifaceIndex.ContainsKey($c.source)) { $srcIdx = $ifaceIndex[$c.source] }
    if ($ifIdx -lt 0) { Write-Host ("WARN 类 $($c.cls) 的默认接口 $($c.iface) 不在 IS 段里") }
    if ($c.source -and $srcIdx -lt 0) { Write-Host ("WARN 类 $($c.cls) 的事件源接口 $($c.source) 不在 IS 段里") }
    W ("    { `"$(Esc $c.cls)`", `"$(Esc $c.progId)`", `"$(Esc $c.clsid)`", $ifIdx, $srcIdx },")
}
W '};'
W ''

$totalEnumMembers = 0
for ($ei = 0; $ei -lt $enumOrder.Count; $ei++) {
    $en = $enumOrder[$ei]
    W "static const BuiltinEnumMember kMSE_$ei[] = {"
    if ($en.members.Count -eq 0) {
        W '    { "", 0LL },'
    }
    foreach ($em in $en.members) {
        W ("    { `"$(Esc $em.name)`", $($em.value)LL },")
        $totalEnumMembers++
    }
    W '};'
    W ''
}

W 'static const BuiltinEnum kMscomct2Enums[] = {'
for ($ei = 0; $ei -lt $enumOrder.Count; $ei++) {
    $en = $enumOrder[$ei]
    W ("    { `"$(Esc $en.name)`", $($en.members.Count), kMSE_$ei },")
}
W '};'

New-Item -ItemType Directory -Force -Path 'src\com' | Out-Null
Set-Content -Path 'src\com\builtin_mscomct2_sigs.inc' -Value $sb.ToString() -Encoding UTF8
Write-Output ("生成完成: src\com\builtin_mscomct2_sigs.inc, {0} 接口 / {1} 成员 / {2} 类 / {3} 枚举({4} 成员), 源库={5}" -f $ifaceOrder.Count, $totalMembers, $classes.Count, $enumOrder.Count, $totalEnumMembers, $tlbPath)
