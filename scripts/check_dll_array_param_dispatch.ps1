# check_dll_array_param_dispatch.ps1 — 第404格 静态哨兵
#
# 钉住三件事（改一处就会静默回归）：
#   R1/R2  ActiveX DLL 的 dispatch 桩：数组形参**取槽不重转**。适配器
#          (vb6comserver_obj.c ComObj_Invoke) 已经把 DISPPARAMS 里的真 SAFEARRAY
#          换成我们的描述符并放进 vb6_VarSlot；桩里再调一次 vb6_VariantBorrowIntoSlot
#          就会把自家描述符当真 SAFEARRAY 去 SafeArrayAccessData —— cLocks 那一格是
#          elemType，转完数据全 0（实测 FindByteArray 恒答 0）。
#   R3     收尾那一站只把指针放回槽（回写/回收归适配器 §B222/§B162）。
#   R4     Byte 比较两档：vb6_VarToDouble_internal 与 vb6_VarIsNumber 必须有 VT_UI1。
#          改前 Byte 在比较面被抹成 0.0 ⇒ `b1 <> b2` 对任何两个 Byte 都答 False。
#   R5     宿主读数仍在：run_host.bas 有 findbyte / typedarr 针脚，run_vbman_test.ps1 默认 ok=18。
#   R6     typed-array 接收站：发码对 `vb6_ComCall` 一族必须走 vb6_ArrayAssignFromComResult，
#          不许再把 `void*`（堆上 VARIANT*）交给 vb6_ArrayAssign1D 的第二形参。
#   R7     RTL 里那枚出口的声明与定义都在。
#
# 退出码：0 全过；1 有红（每条红打一行，带期望/实际）。

$ErrorActionPreference = "Stop"
$Root = Split-Path -Parent $PSScriptRoot
$bad = @()

$dllInc  = Join-Path $Root "src\backend\detail\util\cgen_util_dllentry_collect.inc"
$rtlC    = Join-Path $Root "src\rtl\core\vb6rtl\vb6rtl.c"
$hostBas = Join-Path $Root "tests\vbman_host\run_host.bas"
$runner  = Join-Path $Root "tests\run_vbman_test.ps1"

function Read-AllText($p) {
    if (-not (Test-Path $p)) { return $null }
    return [IO.File]::ReadAllText($p)
}

# --- R1/R2/R3: dll_entry 桩的数组形参三站 ---
$inc = Read-AllText $dllInc
if ($null -eq $inc) {
    $bad += "R0 缺文件: src/backend/detail/util/cgen_util_dllentry_collect.inc"
} else {
    $pro = '(void*)((vb6_VARIANT*)args['
    $np = ([regex]::Matches($inc, [regex]::Escape($pro))).Count
    if ($np -lt 1) {
        $bad += "R1 数组形参入站站应至少 1 处（从槽里取 parray），实际 $np 处"
    }
    $double = 'vb6_VariantBorrowIntoSlot((VARIANT*)args['
    $nd = ([regex]::Matches($inc, [regex]::Escape($double))).Count
    if ($nd -ne 0) {
        $bad += "R2 桩里不得再转一次数组形参（适配器已转），实际 $nd 处: $double"
    }
    $back = '->parray = (struct vb6_SafeArray1D*)_vb6_ap'
    $nb = ([regex]::Matches($inc, [regex]::Escape($back))).Count
    if ($nb -lt 1) {
        $bad += "R3 数组形参收尾应把指针放回槽，实际 $nb 处"
    }
}

# --- R4: Byte (VT_UI1) 的比较两档 ---
$rc = Read-AllText $rtlC
if ($null -eq $rc) {
    $bad += "R0 缺文件: src/rtl/core/vb6rtl/vb6rtl.c"
} else {
    $cmp = 'case (vb6_vartype)VT_UI1: return (double)v->bVal;'
    $nc = ([regex]::Matches($rc, [regex]::Escape($cmp))).Count
    if ($nc -lt 1) {
        $bad += "R4a vb6_VarToDouble_internal 缺 VT_UI1 档（Byte 比较会全判等）"
    }
    $isNum = '((vb6_vartype)v->vt)'
    if ($rc.IndexOf('static int32_t vb6_VarIsNumber') -lt 0) {
        $bad += "R4b 缺 vb6_VarIsNumber"
    } else {
        $seg = $rc.Substring($rc.IndexOf('static int32_t vb6_VarIsNumber'))
        if ($seg.IndexOf('case (vb6_vartype)VT_UI1:') -lt 0) {
            $bad += "R4c vb6_VarIsNumber 缺 VT_UI1 档"
        }
        $null = $isNum
    }
}

# --- R5: 宿主读数仍在 ---
$hb = Read-AllText $hostBas
if ($null -eq $hb) {
    $bad += "R0 缺文件: tests/vbman_host/run_host.bas"
} elseif ($hb.IndexOf('vbman-host:findbyte=OK') -lt 0) {
    $bad += "R5a run_host.bas 缺 findbyte=OK 针脚"
}
$rt = Read-AllText $runner
if ($hb -and $hb.IndexOf('vbman-host:typedarr=OK') -lt 0) {
    $bad += "R5c run_host.bas 缺 typedarr=OK 针脚"
}
if ($null -eq $rt) {
    $bad += "R0 缺文件: tests/run_vbman_test.ps1"
} elseif ($rt.IndexOf('vbman-host:ok=18') -lt 0) {
    $bad += "R5b run_vbman_test.ps1 默认期望不是 vbman-host:ok=18"
}

# --- R6/R7: typed-array 接收站 ---
$typeCpp = Join-Path $Root "src\backend\cgen_util_type.cpp"
$tc = Read-AllText $typeCpp
if ($null -eq $tc) {
    $bad += "R0 缺文件: src/backend/cgen_util_type.cpp"
} else {
    if ($tc.IndexOf('vb6_ArrayAssignFromComResult(') -lt 0) {
        $bad += "R6a wrapWholeArrayAssign 缺 com 结果出口（会退回把 VARIANT* 当描述符读）"
    }
    foreach ($p in @('vb6_ComCall(', 'vb6_ComGetProp(', 'vb6_ComCallByDispid(')) {
        if ($tc.IndexOf('"' + $p + '"') -lt 0) {
            $bad += "R6b 发码的 com 生产者名单缺 $p"
        }
    }
}
$arrH = Read-AllText (Join-Path $Root "src\rtl\core\vb6rtl\vb6rtl_array.h")
$comC = Read-AllText (Join-Path $Root "src\rtl\core\vb6rtl\vb6rtl_com.c")
if ($null -eq $arrH -or $arrH.IndexOf('vb6_ArrayAssignFromComResult') -lt 0) {
    $bad += "R7a vb6rtl_array.h 缺 vb6_ArrayAssignFromComResult 声明"
}
if ($null -eq $comC -or $comC.IndexOf('vb6_SafeArray1D* vb6_ArrayAssignFromComResult(') -lt 0) {
    $bad += "R7b vb6rtl_com.c 缺 vb6_ArrayAssignFromComResult 定义"
}

if ($bad.Count -gt 0) {
    $bad | ForEach-Object { Write-Host ("  " + $_) }
    exit 1
}
Write-Host "  dll_array_param_dispatch: R1-R7 全过"
exit 0
