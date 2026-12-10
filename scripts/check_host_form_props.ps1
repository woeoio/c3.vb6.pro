#!/usr/bin/env powershell
# check_host_form_props.ps1 - 结构哨兵: 宿主模型必须答齐 7 个窗体标准属性的**晚绑定**
#   读 (ScaleLeft / ScaleTop / CurrentX / CurrentY / DrawWidth / ScaleWidth / ScaleHeight)
#   + 3 个的**晚绑定**写 (CurrentX / CurrentY / DrawWidth)。
#   账 (b733 第三十二刀 / b734 第三十三刀 / b735 第三十四刀)。
#
# 背景 (实测):
#   b727 补完窗体标准属性 WindowState 之后**亲手挂下**前 5 枚 —— 它们在宿主模型三门
#   (uc_hostmodel_getprop.inc / uc_hostmodel_setprop.inc / uc_hostmodel_call.inc) 里
#   **一个都没有** ⇒ 晚绑定读落到末尾 vb6_ho_report438 ⇒ 抛 VB6 原生 438。
#   b733 把那 5 枚接上; b734 再把 **ScaleWidth / ScaleHeight** 两枚接上, 并把它们的
#   **出口型别**从 int32_t 翻成 float (VB6 里这两枚是 **Single** —— 晚绑定与强类型
#   两路于是同时答 Single, 与 VB6 对齐)。
#   b735 收掉**同一族的下一格**: **ScaleLeft / ScaleTop** 的出口型别也翻成 float
#   (VB6 里它们也是 Single) ⇒ 这一族四个数在 VB6 里全是 Single, 本仓两路现在也全是。
#
# 本哨兵钉八头:
#   R1 读侧 (getprop 门): 7 个名字逐个有臂, 且臂里调用的**读函数**与
#      src/common/form_pseudo.hpp 的 kFormPseudoRows 那 7 行的 readFn **逐字一致**
#      —— 「一个事实一个答复」: 晚绑定那一路不许自摆一套实现。
#   R2 读侧 (call 门, As Object 接收者): 同样 7 个名字逐个有臂 (零参 + IsWindow 形状)。
#   R3 写侧 (setprop 门, 晚绑定): CurrentX / CurrentY / DrawWidth 三枚有臂, 且调用的写函数
#      在 RTL 头里真有其人。
#   R4' (b741) 写侧**必须**出现 ScaleLeft / ScaleTop / ScaleWidth / ScaleHeight 四枚:
#      晚绑定 setprop 门有臂 (同 R3), 且强类型 cgen 写表 getControlPropWriteFn 的 Form 臂
#      把名字映射到同一 setter (两路成对, 否则 `Me.ScaleLeft = v` 会 C2106, 见 b739 §十)。
#      setter 与读侧同一权威 (vb6_SetScale* 读-改-写 vb6_UserScaleOf, 未挂坐标系按派生值),
#      「接错比没接更糟」的告诫仍在: 不许凭空造一个读不回来的数。
#      (b740 一手实测 `VB6_SCALE_PROBE §十一`: VB6 里这四枚在默认/Twips/vbUser/Scale 之后再写
#       四种前置下**全是 read/write、保小数、互独立** ⇒ b733/b735 那句「运行时只读」**不成立**,
#       本门据此从「禁止写臂」翻成「要求写臂 + 强类型写表成对」。)
#   R5 型别: **由出口型别派生** —— 读函数的 RTL 出口是 float ⇒ 读侧必须走 Single 档
#      (vb6_ho_setVariantSingle); 出口是 int32_t ⇒ 走 Long 档。门里**不抄**一份名单:
#      出口一改, 这一格自动跟着走 (否则「出口翻回 int32_t」会静默地造出 Long/Single
#      的分叉 —— 答错档 = 同一个事实两个答复)。
#   R6 vb6_ho_setVariantSingle 必须在 RTL 里**有声明** (vb6forms_uc_internal.h) 且
#      **有定义** (uc_hostmodel.c), 且那枚定义的型别档是 vb6_vtSingle。
#   R7 (b734 + b735): ScaleLeft / ScaleTop / ScaleWidth / ScaleHeight 的出口**必须**
#      是 float (vb6forms_prop_form.h)。这一条把「VB6 里这一族四个数都是 Single」钉成
#      字面 —— 出口翻回 int32_t 即判红。
#   R8 (b734): 宿主模型**不许**再自摆那套「客户区恒按缇」的值源 (vb6_ho_clientTwips):
#      它已从 uc_hostmodel.c 删除, 也不许以任何形式回来 (改前那一臂就是靠它 ⇒ 值源
#      与强类型那一路不是同一处权威, 挂了用户坐标系时两路给不同的数)。
#   R9 (b736): 这一族四个读出口上的 **vbUser 那一档不许再截断** (出口那一句话里不许有
#      int32_t 强转)。b733 / b734 / b735 只改**型别**, 内部那处 `(int32_t)` 原样留着 ——
#      值源本来就是 float (vb6_SetUserScale 存 float 的位图案), 截断只发生在**出口**。
#      b736 把它去掉 ⇒ 读出来的是用户设出来的那个**小数**。真 VB6 6.00.9782 编译探针实测:
#      `Me.Scale (10.5, 20.25)-(100.5, 100.5)` 之后 ScaleLeft=10.5 / ScaleTop=20.25 /
#      ScaleWidth=90 / ScaleHeight=80.25 —— 本仓改前答 10 / 20 / 90 / 80。
#      判据只看 `vb6_UserScaleOf(` 那一句话: 客户区像素/缇那一档的
#      `(int32_t)vb6_ScalePxToUser(...)` 原样留着 —— 那里的整数性是**值域**本身的,
#      不是精度截断, 两回事, 不许一起判红。出口函数名**不抄名单** (同 R7, 从表里来)。
#
# 输出一律 ASCII (控制台是 GBK, 中文读数在重定向文件里不可 grep)。文件必须带
# UTF-8 BOM: PS 5.1 无 BOM 时按 ANSI 读, 行尾中文字节会吃掉换行 ⇒ param() 被并进
# 注释、参数全空、ParserError。
# 用法: powershell -File scripts\check_host_form_props.ps1 [-Root <检出根>]   (PASS => exit 0)
param(
    [string]$Root = (Split-Path -Parent $PSScriptRoot)
)
$ErrorActionPreference = "Continue"

$viol = @()
$lat2 = [System.Text.Encoding]::GetEncoding(28591)

function Read-Latin([string]$rel) {
    $p = Join-Path $Root $rel
    if (-not (Test-Path -LiteralPath $p)) { return $null }
    return $lat2.GetString([System.IO.File]::ReadAllBytes($p))
}

# ---------- 1) 权威表: kFormPseudoRows 里那 7 行 ----------
$tblRel = "src\common\form_pseudo.hpp"
$tbl = Read-Latin $tblRel
if (-not $tbl) { Write-Host ("FAIL missing " + $tblRel); exit 1 }

# 7 个名字 + 各自的写函数 (写函数的权威在 RTL 头里, 表里只有读侧的 readFn)
$props = @(
    @{ Name = "ScaleLeft";   Writable = $true;  Setter = "vb6_SetScaleLeft" },
    @{ Name = "ScaleTop";    Writable = $true;  Setter = "vb6_SetScaleTop" },
    @{ Name = "CurrentX";    Writable = $true;  Setter = "vb6_SetCurrentX" },
    @{ Name = "CurrentY";    Writable = $true;  Setter = "vb6_SetCurrentY" },
    @{ Name = "DrawWidth";   Writable = $true;  Setter = "vb6_Form_DrawSetWidth" },
    @{ Name = "ScaleWidth";  Writable = $true;  Setter = "vb6_SetScaleWidth" },
    @{ Name = "ScaleHeight"; Writable = $true;  Setter = "vb6_SetScaleHeight" }
)

# 从表里解析 readFn (门里不许再抄一份)
$readFn = @{}
foreach ($p in $props) {
    $rx = '\{\s*"' + [regex]::Escape($p.Name.ToLower()) + '"\s*,\s*"([A-Za-z_]\w*)"'
    $m = [regex]::Match($tbl, $rx)
    if (-not $m.Success) {
        $viol += ("TABLE-ROW-MISSING: kFormPseudoRows has no row for " + $p.Name)
    } else {
        $readFn[$p.Name] = $m.Groups[1].Value
    }
}

# ---------- 2) 三个门 ----------
$getRel = "src\rtl\core\vb6forms\uc\detail\uc_hostmodel_getprop.inc"
$setRel = "src\rtl\core\vb6forms\uc\detail\uc_hostmodel_setprop.inc"
$callRel = "src\rtl\core\vb6forms\uc\detail\uc_hostmodel_call.inc"
$get = Read-Latin $getRel
$set = Read-Latin $setRel
$call = Read-Latin $callRel
$cgen = Read-Latin "src\backend\cgen_util_ctrl.cpp"
if (-not $get) { $viol += ("MISSING " + $getRel) }
if (-not $set) { $viol += ("MISSING " + $setRel) }
if (-not $call) { $viol += ("MISSING " + $callRel) }

# 取「臂文本」: 从匹配那一行起, 连上后面几行 (call 门那一臂是**多行**写法:
#   if (...) {
#       <调用>
#       return 1;
#   }
# ⇒ 只看那一行会看不见权威函数与档位助手。
function Arm-Text([string]$text, [string]$propName) {
    $rx = 'if\s*\(\s*_wcsicmp\(name,\s*L"' + [regex]::Escape($propName) + '"\)\s*==\s*0'
    $lines = $text -split "`r?`n"
    for ($i = 0; $i -lt $lines.Count; $i++) {
        if ($lines[$i] -match $rx) {
            # 单行臂 (那一行自带 '}') 就只取那一行 —— 多带几行会把**相邻臂**的
            # 权威函数与档位助手吞进来, 于是「这一臂用错了档」会被邻臂顶住而假绿
            # (负控 NC4 实测踩到过)。多行臂连到第一个含 '}' 的行为止。
            if ($lines[$i] -match '\}') { return $lines[$i] }
            $sb = New-Object System.Text.StringBuilder
            [void]$sb.Append($lines[$i])
            for ($k = 1; $k -le 4 -and ($i + $k) -lt $lines.Count; $k++) {
                [void]$sb.Append("`n")
                [void]$sb.Append($lines[$i + $k])
                if ($lines[$i + $k] -match '\}') { break }
            }
            return $sb.ToString()
        }
    }
    return $null
}

# ---------- 3) RTL 侧: 读函数的**出口型别** (R5 的依据 / R7 的落点) ----------
$rtlHdrs = @(Get-ChildItem -Path (Join-Path $Root "src\rtl") -Recurse -Include *.h -ErrorAction SilentlyContinue |
             ForEach-Object { $lat2.GetString([System.IO.File]::ReadAllBytes($_.FullName)) }) -join "`n"

function Find-ReturnType([string]$headers, [string]$fn) {
    if (-not $fn) { return $null }
    $rx = '(?m)^[ \t]*(int32_t|float|double|int64_t|uint32_t|int)[ \t]+' + [regex]::Escape($fn) + '[ \t]*\('
    $m = [regex]::Match($headers, $rx)
    if (-not $m.Success) { return $null }
    return $m.Groups[1].Value
}

# 出口型别 → 档位助手。出口是 float ⇒ Single; 其余 ⇒ Long。
# **不抄名单**: 出口改了, 这一格自动跟着 (抄名单的话, 出口翻回 int32_t 就会静默
# 造出「宿主模型答 Single / 强类型答 Long」的分叉 —— 同一个事实两个答复)。
$wantOf = @{}
foreach ($p in $props) {
    $fn = $readFn[$p.Name]
    $rt = Find-ReturnType $rtlHdrs $fn
    if ($rt) {
        $wantOf[$p.Name] = if ($rt -eq "float") { "vb6_ho_setVariantSingle" } else { "vb6_ho_setVariantLong" }
    }
}

if ($get -and $call) {
    foreach ($p in $props) {
        $fn = $readFn[$p.Name]
        $want = $wantOf[$p.Name]
        if (-not $want) {
            $viol += ("RTL-READ-MISSING: " + $fn + " is not declared in any src/rtl header (型别无从派生)")
            continue
        }
        # R1 读侧 (getprop)
        $g = Arm-Text $get $p.Name
        if (-not $g) {
            $viol += ("GETPROP-ARM-MISSING: no arm for " + $p.Name + " in " + $getRel)
        } else {
            if ($fn -and ($g -notmatch [regex]::Escape($fn + "(obj)"))) {
                $viol += ("GETPROP-AUTHORITY: " + $p.Name + " arm must call " + $fn + "(obj) (same authority as kFormPseudoRows)")
            }
            if ($g -notmatch [regex]::Escape($want)) {
                $viol += ("GETPROP-TYPE: " + $p.Name + " arm must answer with " + $want)
            }
        }
        # R2 读侧 (call 站)
        $c = Arm-Text $call $p.Name
        if (-not $c) {
            $viol += ("CALL-ARM-MISSING: no arm for " + $p.Name + " in " + $callRel)
        } else {
            if ($fn -and ($c -notmatch [regex]::Escape($fn + "(obj)"))) {
                $viol += ("CALL-AUTHORITY: " + $p.Name + " arm must call " + $fn + "(obj)")
            }
            if ($c -notmatch 'argc\s*==\s*0') {
                $viol += ("CALL-ARGC: " + $p.Name + " arm must be a zero-arg read (argc == 0)")
            }
            if ($c -notmatch 'IsWindow') {
                $viol += ("CALL-ISWINDOW: " + $p.Name + " arm must check IsWindow like the sibling WindowState arm")
            }
            if ($c -notmatch [regex]::Escape($want)) {
                $viol += ("CALL-TYPE: " + $p.Name + " arm must answer with " + $want)
            }
        }
    }
}

# ---------- 4) 写侧 ----------
if ($set) {
    foreach ($p in $props) {
        $s = Arm-Text $set $p.Name
        if ($p.Writable) {
            if (-not $s) {
                $viol += ("SETPROP-ARM-MISSING: no arm for " + $p.Name + " in " + $setRel)
            } elseif ($s -notmatch [regex]::Escape($p.Setter + "(obj")) {
                $viol += ("SETPROP-AUTHORITY: " + $p.Name + " arm must call " + $p.Setter + "(obj...)")
            }
        } else {
            # R3 (b741 起): 全部 7 枚都可写。原 R4 的「Scale 写侧不得应答」是基于
            # b733/b735「运行时只读」假设 —— 该假设已被 b740 真 VB6 分档一手实测推翻
            # (VB6_SCALE_PROBE §十一: 四枚在默认/Twips/vbUser/Scale 之后全 read/write)。
            # 所以这里不再判「只读」, 改由下面 [4b] 钉死强类型写表。
        }
    }
}

# ---------- 4b) R4' (b741): 强类型写表 getControlPropWriteFn 必须把 4 枚 Scale 写到 setter ----------
# 晚绑定 setprop 门 (上面 R3) 只覆盖 `对象.ScaleLeft = v`; 强类型 `Me.ScaleLeft = v` 走
# cgen 的 getControlPropWriteFn。两路都要成对, 否则「晚绑定写得了、强类型写挂 C2106」
# (b739 §十 实测的正是强类型这一路的 C2106)。
if ($cgen) {
    foreach ($p in $props) {
        if (-not $p.Writable) { continue }
        if ($p.Name -notlike "Scale*") { continue }   # 本条专钉 b741 新接的 4 枚 Scale (Current/DrawWidth 属既有, 不在此列)
        if ($cgen -notmatch ('propLower == "' + $p.Name.ToLower() + '"')) {
            $viol += ("CGEN-WRITETBL-MISSING: getControlPropWriteFn must map scale prop " + $p.Name + " -> " + $p.Setter)
        } elseif ($cgen -notmatch ('propLower == "' + $p.Name.ToLower() + '"\s*\)\s*return\s*"' + [regex]::Escape($p.Setter) + '"')) {
            $viol += ("CGEN-WRITETBL-NAME: " + $p.Name + " arm must return exactly " + $p.Setter)
        }
    }
}

# ---------- 5) 写函数也得真有其人 ----------
foreach ($p in $props) {
    $fn = $readFn[$p.Name]
    if ($fn -and ($rtlHdrs -notmatch ('\b' + [regex]::Escape($fn) + '\s*\('))) {
        $viol += ("RTL-READ-MISSING: " + $fn + " is not declared in any src/rtl header")
    }
    if ($p.Setter -and ($rtlHdrs -notmatch ('\b' + [regex]::Escape($p.Setter) + '\s*\('))) {
        $viol += ("RTL-WRITE-MISSING: " + $p.Setter + " is not declared in any src/rtl header")
    }
}

# ---------- 5b) R (b748): 窗体 paint 类属性写侧成对 (晚绑定 host setprop) ----------
# b747 现场: C3 版 PD 起窗后 stderr 仍刷 C3_HOST_MEMBER_MISS site=SetProp BackColor/MouseIcon/
# MousePointer/Icon (写侧落 L243 reportUnknown、值被忽略; 不崩但刷屏)。b748 把纯数值三枚接到
# 既有 setter (与读侧 getprop L371-375 同一份 vb6forms_ctrl.c 存储, 读写成对); Icon/MouseIcon 是
# IPictureDisp 对象属性, 本刀刻意不伪造落地 (见 setprop.inc 注释, b730「接错比没接更糟」), 仅显式
# 收下名字、不再 reportUnknown。此门钉住这套写侧, 防被后续刀静默删回。
if ($set) {
    $paintWriters = @(
        @{ Name='BackColor';    Setter='vb6_SetControlBackColor'  },
        @{ Name='ForeColor';    Setter='vb6_SetControlForeColor'  },
        @{ Name='MousePointer'; Setter='vb6_SetMousePointer'      }
    )
    foreach ($pw in $paintWriters) {
        $s = Arm-Text $set $pw.Name
        if (-not $s) {
            $viol += ("PAINT-SETPROP-MISSING: no write arm for " + $pw.Name + " in " + $setRel)
        } elseif ($s -notmatch [regex]::Escape($pw.Setter + "(")) {
            $viol += ("PAINT-SETPROP-AUTHORITY: " + $pw.Name + " arm must call " + $pw.Setter)
        }
    }
    # Icon / MouseIcon: 必须被显式收下 (认名字并 return 1, 走 kTvKnown 同一「收下暂不实现」手法),
    # 否则又落回 reportUnknown 兜底、恢复 miss 刷屏。
    foreach ($nm in 'Icon','MouseIcon') {
        if (-not (Arm-Text $set $nm)) {
            $viol += ("PAINT-SETPROP-SINK-MISSING: " + $nm + " must be explicitly accepted (return 1) in " + $setRel)
        }
    }
}

# ---------- 6) R6: Single 档那枚助手: 有声明、有定义、型别档对 ----------
$hdrRel = "src\rtl\core\vb6forms\vb6forms_uc_internal.h"
$hdr = Read-Latin $hdrRel
if (-not $hdr) {
    $viol += ("MISSING " + $hdrRel)
} elseif ($hdr -notmatch 'void\s+vb6_ho_setVariantSingle\s*\(\s*vb6_VARIANT\*\s*out\s*,\s*float\s+v\s*\)\s*;') {
    $viol += "SINGLE-DECL-MISSING: vb6_ho_setVariantSingle(vb6_VARIANT*, float) is not declared in " + $hdrRel
}
$hmRel = "src\rtl\core\vb6forms\uc\uc_hostmodel.c"
$hm = Read-Latin $hmRel
if (-not $hm) {
    $viol += ("MISSING " + $hmRel)
} else {
    $mDef = [regex]::Match($hm, 'void\s+vb6_ho_setVariantSingle\s*\(\s*vb6_VARIANT\*\s*out\s*,\s*float\s+v\s*\)\s*\{(?<body>[^}]*)\}')
    if (-not $mDef.Success) {
        $viol += "SINGLE-DEF-MISSING: vb6_ho_setVariantSingle has no definition in " + $hmRel
    } elseif ($mDef.Groups['body'].Value -notmatch 'vb6_vtSingle') {
        $viol += "SINGLE-VT: vb6_ho_setVariantSingle must answer vt = vb6_vtSingle (VT_R4) to match the float authority"
    }
    # DrawWidth 那一族住在 vb6forms_draw.h —— uc_hostmodel.c 必须把它带进来, 否则 C2065
    if ($hm -notmatch '#include\s+"vb6forms_draw\.h"') {
        $viol += "DRAW-HEADER-ABSENT: " + $hmRel + " must include vb6forms_draw.h (vb6_Form_DrawGet/SetWidth live there)"
    }
    # R8 (b734): 宿主模型不许再自摆「客户区恒按缇」那套值源
    # 只看**代码里**的调用/定义 (符号后面跟着 '(') —— 注释里提到这个名字是**删除记录**,
    # 不是调用 (第一版 R8 直接搜名字 ⇒ 把自己写的删除记录也判红了 ⇒ 收紧成「符号 + 左括号」)。
    if ($hm -match 'vb6_ho_clientTwips\s*\(') {
        $viol += "OLD-VALUE-SOURCE: " + $hmRel + " must not keep vb6_ho_clientTwips (b734 deleted it - the host model must not roll its own twips value source)"
    }
}
if ($get -and ($get -match 'vb6_ho_clientTwips\s*\(')) {
    $viol += "OLD-VALUE-SOURCE: " + $getRel + " must not call vb6_ho_clientTwips any more"
}

# ---------- 7) R7 (b734): ScaleWidth / ScaleHeight 的出口必须是 float ----------
$formHdrRel = "src\rtl\core\vb6forms\vb6forms_prop_form.h"
$formHdr = Read-Latin $formHdrRel
if (-not $formHdr) {
    $viol += ("MISSING " + $formHdrRel)
} else {
    foreach ($n in @("ScaleLeft", "ScaleTop", "ScaleWidth", "ScaleHeight")) {
        $fn = $readFn[$n]
        if (-not $fn) { continue }
        if ($formHdr -notmatch ('(?m)^[ \t]*float[ \t]+' + [regex]::Escape($fn) + '[ \t]*\(')) {
            $viol += ("SCALE-TYPE: " + $n + " must be declared as float in " + $formHdrRel +
                      " (VB6: the whole Scale family is Single - an int32_t exit boxes into a Long Variant)")
        }
    }
}

# ---------- 7b) R9 (b736): vbUser 那一档的读出口不许再截断 ----------
$rtlCs = @()
foreach ($f in (Get-ChildItem -Path (Join-Path $Root "src\rtl") -Recurse -Include *.c -ErrorAction SilentlyContinue)) {
    $rtlCs += @{ Rel = $f.FullName.Substring($Root.Length + 1); Text = $lat2.GetString([System.IO.File]::ReadAllBytes($f.FullName)) }
}
foreach ($n in @("ScaleLeft", "ScaleTop", "ScaleWidth", "ScaleHeight")) {
    $fn = $readFn[$n]
    if (-not $fn) { continue }
    $found = $false
    foreach ($f in $rtlCs) {
        $m = [regex]::Match($f.Text, '(?m)^[ \t]*(?:float|double|int32_t|int64_t)[ \t]+' + [regex]::Escape($fn) + '[ \t]*\([^)]*\)[ \t]*\{')
        if (-not $m.Success) { continue }
        $found = $true
        # 函数体 = 从签名到**行首**的 '}' (嵌套的 '}' 都带缩进 ⇒ 不会提前收口)
        $bodyEnd = $f.Text.IndexOf("`n}", $m.Index)
        if ($bodyEnd -lt 0) { $bodyEnd = $f.Text.Length }
        $body = $f.Text.Substring($m.Index, $bodyEnd - $m.Index)
        $k = $body.IndexOf("vb6_UserScaleOf(")
        if ($k -lt 0) {
            $viol += ("SCALE-TRUNC: " + $n + " : " + $fn + " no longer asks vb6_UserScaleOf (the vbUser value source moved - this gate pins the authority too)")
            break
        }
        # 只看 vb6_UserScaleOf( 那一**句话** (到下一个 ';') —— 像素/缇那一档的整数化不在其中
        $semi = $body.IndexOf(";", $k)
        if ($semi -lt 0) { $semi = $body.Length }
        $stmt = $body.Substring($k, $semi - $k)
        if ($stmt -match 'int32_t') {
            $viol += ("SCALE-TRUNC: " + $n + " : the vbUser read of " + $fn + " truncates to int32_t (" + $stmt.Trim() +
                      ") - VB6 keeps the fraction (ScaleLeft=10.5 / ScaleTop=20.25 / ScaleHeight=80.25)")
        }
        break
    }
    if (-not $found) {
        $viol += ("SCALE-TRUNC: " + $n + " : cannot find the RTL definition of " + $fn + " under src\rtl")
    }
}

# ---------- 8) 报告 ----------
if ($viol.Count -gt 0) {
    foreach ($v in $viol) { Write-Host ("FAIL " + $v) }
    Write-Host ("FAIL check_host_form_props: " + $viol.Count + " violation(s)")
    exit 1
}
Write-Host "OK check_host_form_props: R1..R9 (7 form standard properties answered by the host model read/write/call gates; authority = kFormPseudoRows; type derived from the RTL exit (float => Single); all 7 writable incl the 4 Scale props (b741 - b740 first-hand VB6 refuted b733's read-only premise), both the late-bound setprop arm and the strong-type getControlPropWriteFn entry present; the old twips value source is gone; the vbUser read of that family keeps the fraction - no int32 truncation on the exit)"
exit 0
