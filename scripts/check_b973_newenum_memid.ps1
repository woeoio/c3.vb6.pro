# check_b973_newenum_memid.ps1 - 账 #308 · 第五百四十八刀 static gate
#
# 断言 ActiveX DLL 夹具 tests\b973_newenum_memid\B973.vbp 的 .tlb 里:
#   NewEnum -> memid = -4 (DISPID_NEWENUM) + FUNCFLAG_FHIDDEN(0x40)
#   Item    -> memid = 0  (DISPID_VALUE, default member)
#   Count = 1, Add = 2    (带 Attribute 的成员不消耗 dispid 计数)
#
# 为什么要这枚门: 在 #612 之前 TypeLib 生成器一律从 1 起顺序编号, 过程体里的
# `Attribute <M>.VB_UserMemId = -4` / `VB_MemberFlags = "40"` 完全没被读 ->
# 编出来的 DLL 里 NewEnum 是一枚普通方法, VB6 客户端 For Each 按 -4 找不到。
# 只断"编译通过"抓不到这个 (编译一直是通的), 必须把 tlb 读回来验身份。
param([string]$Root = "")
$ErrorActionPreference = 'Stop'
if ([string]::IsNullOrEmpty($Root)) { $Root = Split-Path -Parent $PSScriptRoot }
$c3 = Join-Path $Root ".build\C3.exe"
$vbp = Join-Path $Root "tests\b973_newenum_memid\B973.vbp"
$outDir = Join-Path $Root "output"
if (-not (Test-Path -LiteralPath $c3)) { Write-Host "[FAIL] no C3.exe at $c3"; exit 1 }
if (-not (Test-Path -LiteralPath $vbp)) { Write-Host "[FAIL] no fixture at $vbp"; exit 1 }

# 5.1 下 2>&1 会把子进程 stderr 当 NativeCommandError 抛, 临时降级 EAP 接住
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
$tlb = Join-Path $genDir "B973.tlb"
if (-not (Test-Path -LiteralPath $tlb)) {
    $found = @(Get-ChildItem -LiteralPath $genDir -Filter *.tlb -ErrorAction SilentlyContinue)
    if ($found.Count -eq 0) { Write-Host "[FAIL] no .tlb under $genDir"; exit 1 }
    $tlb = $found[0].FullName
}

$code = @"
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
// .NET Framework 里 TYPEATTR/FUNCDESC 是 internal, .NET Core 里才是 public ——
// 所以这里不碰那两枚结构体, 只用公开的 ITypeLib/ITypeInfo 接口 + 按架构偏移读两枚字段。
// FUNCDESC 里我们只要 memid(offset 0) 和 wFuncFlags:
//   x86: 4+4+4 +4+4+4 +2*4 = 32 -> ELEMDESC 16 -> wFuncFlags@48
//   x64: 4+pad+8+8 +4+4+4 +2*4 = 48 -> ELEMDESC 32 -> wFuncFlags@80
// 偏移写错会立刻被 memid/flag 断言抓住 (下面的 ok/FAIL 就是它的校准)。
public class C3TlbMemidProbe {
  [DllImport("oleaut32.dll", CharSet = CharSet.Unicode, PreserveSig = false)]
  public static extern void LoadTypeLibEx(string name, int regkind, out ITypeLib tlb);
  public static List<string> Rows(string path) {
    ITypeLib tlb; LoadTypeLibEx(path, 2, out tlb);
    var res = new List<string>();
    int flagOff = (IntPtr.Size == 8) ? 80 : 48;
    for (int i = 0; i < 512; i++) {
      ITypeInfo ti;
      try { tlb.GetTypeInfo(i, out ti); } catch { break; }
      if (ti == null) break;
      string tn, ds, hf; int hc;
      try { ti.GetDocumentation(-1, out tn, out ds, out hc, out hf); } catch { tn = "?"; }
      for (int f = 0; f < 4096; f++) {
        IntPtr pf;
        try { ti.GetFuncDesc(f, out pf); } catch { break; }
        if (pf == IntPtr.Zero) break;
        int memid = Marshal.ReadInt32(pf, 0);
        int flags = (int)Marshal.ReadInt16(pf, flagOff);
        string fn, fs, fh; int fhc;
        try { ti.GetDocumentation(memid, out fn, out fs, out fhc, out fh); } catch { fn = "?"; }
        res.Add(tn + "|" + fn + "|" + memid + "|" + flags);
      }
    }
    return res;
  }
}
"@
Add-Type -TypeDefinition $code
$rows = [C3TlbMemidProbe]::Rows($tlb)

$fail = 0
function Check([string]$needle, [bool]$ok, [string]$what) {
    if ($ok) { Write-Host ("  ok   " + $what) }
    else { Write-Host ("  FAIL " + $what + "  <- " + $needle); $script:fail++ }
}
$map = @{}
foreach ($row in $rows) {
    $p = $row.Split('|')
    if ($p.Count -eq 4) { $map[$p[1]] = $p }
}
Check "NewEnum" ($map.ContainsKey("NewEnum") -and $map["NewEnum"][2] -eq "-4") "NewEnum memid = -4 (DISPID_NEWENUM)"
Check "NewEnum" ($map.ContainsKey("NewEnum") -and (([int]$map["NewEnum"][3] -band 0x40) -ne 0)) "NewEnum FUNCFLAG_FHIDDEN (0x40)"
Check "Item" ($map.ContainsKey("Item") -and $map["Item"][2] -eq "0") "Item memid = 0 (DISPID_VALUE)"
Check "Count" ($map.ContainsKey("Count") -and $map["Count"][2] -eq "1") "Count memid = 1"
Check "Add" ($map.ContainsKey("Add") -and $map["Add"][2] -eq "2") "Add memid = 2 (attribute member consumed no id)"

if ($fail -ne 0) { Write-Host ("[FAIL] b973 newenum memid: " + $fail + " assertion(s)"); exit 1 }
Write-Host "[OK] b973 newenum memid"
exit 0