# 第390格：`Print #` 直递数字排版复查（无缺陷）+ `Debug.Print` 的口径

## 背景

第389格收尾时记了一条「`Print #`/`Debug.Print` 直递数字带空格」的疑点：夹具里
`Debug.Print "G="; 5` 给 `G=5`，而真机（用 `Print #` 写盘取证）给 `G= 5 `。

## 复查：`Print #` 本来就对

探针 `.temp\q390`（15 行覆盖 Integer/Long/Double/Boolean/String/Variant/Empty/字面量/负数/
多分量），真机 VB6Mini `/run` 写盘与 C3 x64 逐字相同：

```
[A 5 ] [B 1234567 ] [C 1.5 ] [DTrue] [Eabc] [F 7 ] [G 5 ] [H-3 ]
[I 0 ] [J 1.25 ] [KTrue] [L] [M 3  4 ] [Nx 8 ] [Q390-DONE]
```

规则与真机一致：正数前后各一空格、负数只补尾空格、Boolean 不带空格、Empty 不出字、
多个数字之间双空格。**这一档没有缺陷，不需要改码。**

## `Debug.Print` 的口径（用户澄清）

**C3 是 CLI，没有 Immediate 窗口**：`Debug.Print` 就是 stdout（`vb6_DebugPrintStr` →
`vb6_ConWriteOutW`），所以它的排版不能用「VB6 Immediate 窗口里长什么样」当判据 ——
那一侧在本机也取不到可读文本（试过 `EnumChildWindows` + `WM_GETTEXT`，VB6Mini IDE 停在
设计态，输出不落任何可读控件）。

因此第387~389 格的夹具统一用**拼串取值**（`"[" & x & "]"`）避开直递排版这一档；上一格文档里
「C3 的 Print 排版错」的说法已改成「`Debug.Print` 无真机读数，不动」。

## 下一步撞到的新缺口（未修，在册）

把 VBMAN 宿主的运行期覆盖从 `Version()` 扩到「属性返回对象 + 晚绑定方法调用」时，暴露一条
**新的运行期缺口**（`tests/run_vbman_test.ps1` 的宿主里 4 条新断言全 FAIL）：

```vb
v = vm.ToolsBase64.Encode("abc")      ' 期望 "YWJj"，实得 ""
v = vm.ToolsBase64.Decode("YWJj")     ' 期望 "abc"，实得 ""
If vm.ToolsStr.IsEmptyEx("") = True Then ...  ' 期望 True，实得 False
```

读数（`tests/_vb6ref_run/run-20261204-115950/x86/host.stdout.txt`）：

```
vbman-host:begin
vbman-host:create=OK
vbman-host:version=OK
vbman-host:b64=FAIL0        ← FAIL，且 Err.Number=0
vbman-host:b64rt=FAIL0
vbman-host:strempty=FAIL0
vbman-host:create2=OK
vbman-host:ok=3
```

`Err.Number=0` 是关键：**没有抛 COM 错误，只是结果为空**。三种可能，尚未分离：

1. `vm.ToolsBase64` 这个 `Public ... As New cToolsBase64` 的属性 GET 在 C3 产 DLL 里返回了
   Nothing（但 `On Error Resume Next` 之后 Err 仍 0，说明连「对象变量未设置」也没抛）；
2. 宿主侧「属性 GET 之后再 Invoke」的链式晚绑定把调用发到了错的 dispatch（返回 VT_EMPTY）；
3. 方法本身返回空（Base64 实现依赖某个成员未初始化）。

**没有继续修的边界**：分离这三条要么改宿主打 `TypeName(vm.ToolsBase64)` / `Len` 再跑一轮
（每轮 ~4 分钟，需重编 DLL），要么用独立 32 位 COM 客户端直连 DLL —— 本机 64 位 PowerShell
走 `regsvr32` 会撞位数（`0x80040154`，显式用 `SysWOW64\regsvr32` 后仍要用 32 位客户端），
本轮没在预算内做完。

宿主扩展已**撤回**（`run_host.bas` 与 `run_vbman_test.ps1` 恢复 `ok=3`），保持 GA 绿；
这条缺口作为下一格（391）的入口，探针与读数都已留在册。