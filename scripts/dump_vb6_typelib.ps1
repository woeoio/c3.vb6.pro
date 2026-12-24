# dump_vb6_typelib.ps1 - 遍历 VB6.OLB TypeLib，产出控件属性/事件/枚举清单 (ai/111 刀B schema 素材)
# 用法: pwsh/powershell scripts/dump_vb6_typelib.ps1 [-Tlb <路径>] [-OutDir <目录>]
# 输出: <OutDir>/vb6_ctlprops.json  (机器可读, 喂 schema 生成)
#       <OutDir>/vb6_ctlprops.md    (人读对照表: 每控件属性/事件 + 枚举可选值)
# 默认 Tlb: C:\Program Files (x86)\VB6Mini\bin\VB6.OLB (回退 msvbvm60.dll 内嵌 VBRUN)
param(
    [string[]]$Tlb = @("C:\Program Files (x86)\VB6Mini\bin\VB6.OLB",
                       "C:\Windows\SysWOW64\msvbvm60.dll"),
    [string]$OutDir = ""
)
$ErrorActionPreference = 'Stop'
$Tlb = @($Tlb | Where-Object { Test-Path -LiteralPath $_ })
if ($Tlb.Count -eq 0) { $Tlb = @((Join-Path $env:SystemRoot "SysWOW64\msvbvm60.dll")) }
if ([string]::IsNullOrEmpty($OutDir)) {
    $root = Split-Path -Parent $PSCommandPath | Split-Path -Parent
    $OutDir = Join-Path $root "docs"
}
if (-not (Test-Path -LiteralPath $OutDir)) { New-Item -ItemType Directory -Path $OutDir | Out-Null }

Add-Type -TypeDefinition @"
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Text;

public class TlbDump {
    [DllImport("oleaut32.dll", CharSet = CharSet.Unicode, PreserveSig = false)]
    public static extern void LoadTypeLibEx(string name, int regkind, out ITypeLib tlb); // 2=REGKIND_NONE

    static string Doc(ITypeInfo ti, int mem) {
        try { string n, d, f; int c; ti.GetDocumentation(mem, out n, out d, out c, out f); return n; }
        catch { return ""; }
    }

    // 全部枚举/常量: TKIND_ENUM + TKIND_MODULE 的 var。行 "EnumName\tmember=val,..."
    public static List<string> DumpEnums(string path) {
        ITypeLib tlb; LoadTypeLibEx(path, 2, out tlb);
        var res = new List<string>();
        int n = tlb.GetTypeInfoCount();
        for (int i = 0; i < n; i++) {
            ITypeInfo ti; tlb.GetTypeInfo(i, out ti);
            IntPtr pa; ti.GetTypeAttr(out pa);
            var ta = (TYPEATTR)Marshal.PtrToStructure(pa, typeof(TYPEATTR));
            if (ta.typekind != TYPEKIND.TKIND_ENUM && ta.typekind != TYPEKIND.TKIND_MODULE) { ti.ReleaseTypeAttr(pa); continue; }
            if (ta.cVars == 0) { ti.ReleaseTypeAttr(pa); continue; }
            var sb = new StringBuilder(); sb.Append(Doc(ti, -1)).Append('\t');
            bool first = true;
            for (int v = 0; v < ta.cVars; v++) {
                IntPtr pv; ti.GetVarDesc(v, out pv);
                var vd = (VARDESC)Marshal.PtrToStructure(pv, typeof(VARDESC));
                string[] names = new string[1]; int pc;
                ti.GetNames(vd.memid, names, 1, out pc);
                long lv = 0;
                try { lv = Convert.ToInt64(Marshal.GetObjectForNativeVariant(vd.desc.lpvarValue)); } catch {}
                if (!first) sb.Append(',');
                sb.Append(names[0]).Append('=').Append(lv);
                first = false;
                ti.ReleaseVarDesc(pv);
            }
            ti.ReleaseTypeAttr(pa);
            res.Add(sb.ToString());
        }
        return res;
    }

    // CoClass 的 props/events dispatch 接口成员:
    // 行 "cls\tiface(props|events)\tkind(get|put|putref|func)\tname\tvt\tnParams\tdispid"
    public static List<string> DumpControls(string path) {
        ITypeLib tlb; LoadTypeLibEx(path, 2, out tlb);
        var res = new List<string>();
        int n = tlb.GetTypeInfoCount();
        for (int i = 0; i < n; i++) {
            ITypeInfo ti; tlb.GetTypeInfo(i, out ti);
            IntPtr pa; ti.GetTypeAttr(out pa);
            var ta = (TYPEATTR)Marshal.PtrToStructure(pa, typeof(TYPEATTR));
            if (ta.typekind != TYPEKIND.TKIND_COCLASS) { ti.ReleaseTypeAttr(pa); continue; }
            string cls = Doc(ti, -1);
            IntPtr pa2; ti.GetTypeAttr(out pa2);
            var ta2 = (TYPEATTR)Marshal.PtrToStructure(pa2, typeof(TYPEATTR));
            for (int j = 0; j < ta2.cImplTypes; j++) {
                int href; ti.GetRefTypeOfImplType(j, out href);
                IMPLTYPEFLAGS flags; ti.GetImplTypeFlags(j, out flags);
                bool isSource  = (flags & IMPLTYPEFLAGS.IMPLTYPEFLAG_FSOURCE)  != 0;
                bool isDefault = (flags & IMPLTYPEFLAGS.IMPLTYPEFLAG_FDEFAULT) != 0;
                ITypeInfo sub; ti.GetRefTypeInfo(href, out sub);
                IntPtr sb2; sub.GetTypeAttr(out sb2);
                var sa = (TYPEATTR)Marshal.PtrToStructure(sb2, typeof(TYPEATTR));
                bool isDisp = sa.typekind == TYPEKIND.TKIND_DISPATCH
                           || sa.typekind == TYPEKIND.TKIND_INTERFACE;  // VB6OLB 控件接口是 dual interface
                int nf = sa.cFuncs;
                sub.ReleaseTypeAttr(sb2);
                if (!isDisp) continue;   // 不要求 FDEFAULT: VB6OLB 控件接口未必标默认位
                string iface = isSource ? "events" : "props";
                for (int f2 = 0; f2 < nf; f2++) {
                    IntPtr pf; sub.GetFuncDesc(f2, out pf);
                    var fd = (FUNCDESC)Marshal.PtrToStructure(pf, typeof(FUNCDESC));
                    int inv = (int)fd.invkind;
                    string kind = inv == 2 ? "get" : (inv == 4 ? "put" : (inv == 8 ? "putref" : "func"));
                    string[] names = new string[1]; int pc;
                    sub.GetNames(fd.memid, names, 1, out pc);
                    res.Add(cls + "\t" + iface + "\t" + kind + "\t" + names[0] + "\t"
                          + fd.elemdescFunc.tdesc.vt + "\t" + fd.cParams + "\t" + fd.memid);
                    sub.ReleaseFuncDesc(pf);
                }
            }
            ti.ReleaseTypeAttr(pa2);
        }
        return res;
    }
}
"@

$enumLines = New-Object System.Collections.ArrayList
$ctlLines  = New-Object System.Collections.ArrayList
foreach ($t in $Tlb) {
    foreach ($l in [TlbDump]::DumpEnums($t)) { [void]$enumLines.Add($l) }
    foreach ($l in [TlbDump]::DumpControls($t)) { [void]$ctlLines.Add($l) }
}
Write-Output ("typelib=" + ($Tlb -join "; ") + "  enums=" + $enumLines.Count + "  coclassMembers=" + $ctlLines.Count)

# ---- JSON (机器可读)
$controls = @{}
foreach ($l in $ctlLines) {
    $f = $l -split "`t"; $cls = $f[0]; $iface = $f[1]
    if (-not $controls.ContainsKey($cls)) { $controls[$cls] = @{ properties = @(); put = @(); methods = @(); events = @() } }
    if ($iface -eq "events") {
        $controls[$cls].events += @{ name = $f[3]; nParams = $f[5]; dispid = $f[6] }
    } elseif ($f[2] -eq "get") {
        $controls[$cls].properties += @{ name = $f[3]; vt = $f[4]; nParams = $f[5]; dispid = $f[6] }
    } elseif ($f[2] -eq "put" -or $f[2] -eq "putref") {
        $controls[$cls].put += @{ name = $f[3]; vt = $f[4]; nParams = $f[5]; dispid = $f[6] }
    } else {
        $controls[$cls].methods += @{ name = $f[3]; nParams = $f[5]; dispid = $f[6] }
    }
}
$jsonPath = Join-Path $OutDir "vb6_ctlprops.json"
@{ typelib = ($Tlb -join "; "); enums = @{}; controls = $controls } | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $jsonPath -Encoding UTF8
$enumHash = @{}
foreach ($l in $enumLines) { $f = $l -split "`t"; $enumHash[$f[0]] = $f[1] }
@{ typelib = ($Tlb -join "; "); enums = $enumHash; controls = $controls } | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $jsonPath -Encoding UTF8

# ---- Markdown (人读)
$byCls = @{}
foreach ($l in $ctlLines) {
    $f = $l -split "`t"; $cls = $f[0]
    if (-not $byCls.ContainsKey($cls)) { $byCls[$cls] = New-Object System.Collections.ArrayList }
    [void]$byCls[$cls].Add($l)
}
$md = New-Object System.Text.StringBuilder
[void]$md.AppendLine("# VB6 TypeLib 控件属性/事件/枚举清单 (scripts/dump_vb6_typelib.ps1 自动生成)")
[void]$md.AppendLine("")
[void]$md.AppendLine("来源: $Tlb  — ai/111 刀B kDesignPropSchema 的权威素材。属性名以 typelib 为准，可选值以枚举为准。")
[void]$md.AppendLine("")
[void]$md.AppendLine("## 控件属性与事件")
foreach ($kv in ($byCls.GetEnumerator() | Sort-Object Key)) {
    [void]$md.AppendLine("")
    [void]$md.AppendLine("### " + $kv.Key)
    [void]$md.AppendLine("")
    [void]$md.AppendLine("| iface | kind | name | vt | nParams | dispid |")
    [void]$md.AppendLine("|---|---|---|---|---|---|")
    foreach ($l in ($kv.Value | Sort-Object)) {
        $f = $l -split "`t"
        [void]$md.AppendLine("| " + $f[1] + " | " + $f[2] + " | " + $f[3] + " | " + $f[4] + " | " + $f[5] + " | " + $f[6] + " |")
    }
}
[void]$md.AppendLine("")
[void]$md.AppendLine("## 枚举 (可选值)")
foreach ($kv in ($enumHash.GetEnumerator() | Sort-Object Key)) {
    [void]$md.AppendLine("")
    [void]$md.AppendLine("### " + $kv.Key)
    [void]$md.AppendLine("")
    [void]$md.AppendLine($kv.Value)
}
$mdPath = Join-Path $OutDir "vb6_ctlprops.md"
[System.IO.File]::WriteAllText($mdPath, $md.ToString(), [System.Text.UTF8Encoding]::new($true))
Write-Output ("wrote " + $jsonPath)
Write-Output ("wrote " + $mdPath)
