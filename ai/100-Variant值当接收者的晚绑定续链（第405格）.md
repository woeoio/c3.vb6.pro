# 第405格：Variant 值当接收者的晚绑定续链（VBMAN demo 全量覆盖）

## 1. 起因

把 gitcode 的 `vbman-demo` 全量纳入编译覆盖后，`Helloworld` 第一个红：

```
bHello.c(13): error C2039: "QueryString": 不是 "vb6_VARIANT" 的成员
bHello.c(19): error C2039: "Text":       不是 "vb6_VARIANT" 的成员
```

源码是 VBMAN 文档里的标准写法：

```vb
Public Sub Hello(ctx As cHttpServerContext)
    Dim ID As Long: ID = ctx.Request.QueryString("id")
    ctx.Response.Text "hello vbman..." & ID
End Sub
```

## 2. 读数：这不是类型库缺失

用 `ITypeInfo` 直接 dump `VBMAN.dll`（gitcode `8afc2b0`）：

```
_cHttpServerContext.Request   invkind=2(PROPERTYGET) ret=VT_VARIANT params=0
_cHttpServerContext.Response  invkind=2(PROPERTYGET) ret=VT_VARIANT params=0
_cHttpServerRequest.QueryString invkind=2 ret=VT_VARIANT params=0
_cHttpServerResponse.Text     invkind=1(METHOD)     ret=VT_VOID    params=1
```

VB6 的**公有对象字段**在类型库里就是 `VT_VARIANT` 属性——所以
`vb6_VariantFromComResult(vb6_ComGetProp((*ctx), L"Request"))` 这一发完全正确，
错的是**下一层**：`generic_access` 只认 `vb6_ComCall(` / `vb6_ComGetProp(` 开头，
认不出外面还包着 `vb6_VariantFromComResult(` 的「算好的 VARIANT 值」，
于是落到结构体文本兜底 `obj.Member` ⇒ `vb6_VARIANT` 上取成员。

## 3. 修法

`cgen_expr_member_generic_access.inc` 两处（标记态解析完 / 无标记态）都补同一档：

```cpp
if (objExpr.rfind("vb6_VariantFromComResult(", 0) == 0
    || objExpr.rfind("vb6_VariantFromStackVARIANT(", 0) == 0) {
    comObjExpr_ = variantReceiverToObject(objExpr);   // vb6_VariantToObjectVal(...)
    comMemberName_ = node.memberName;
    isComMarker_ = true;
    ...
}
```

判据只说「Variant 值当接收者」，与既有 `variantReceiverToObject` 同一句口径
（那条早就写明 `vb6_VariantFromComResult(...)` 这一族要取对象层），不新增名单。

修后发码：

```c
ID = vb6_ChkLong(vb6_ComCallInt(vb6_VariantToObjectVal(
        vb6_VariantFromComResult(vb6_ComGetProp((*ctx), L"Request"))),
        L"QueryString", (void*[]){vb6_ComPackBSTR(...)}, 1));
```

## 4. 夹具

`tests/b645_variant_member_chain`（不依赖 VBMAN，用 `Scripting.Dictionary` 造同形链）：

```vb
d.Item("k").Add "a", 1          ' 属性读 → 对象 → 方法
h("child").Add "b", 2           ' 默认成员读 → 对象 → 方法
d.Item("k").Remove "a"          ' 属性读 → 对象 → 带参方法
```

x64 / x86 读数一致：

```
B645-1=1
B645-2=Dictionary
B645-3=2
B645-4=1
B645-DONE
```

已登记进 `tests/run_tests.ps1`（`b645_variant_member_chain` / `_x86` 两发）。

## 5. CI 覆盖：gitcode vbman-demo 全量

- 新脚本 `scripts/run_vbman_demo_matrix.ps1`：发现 `<DemoRoot>` 下所有 `.vbp`
  （大小写不敏感），逐个 `--arch x86` 编译、按 VBP 的 `Name=` 判产物、写
  Markdown 汇总 + JSON 结果；支持基线 `tests/vbman_demo_baseline.json`
  （只对「新失败」与「基线里已消失的工程」判红）。
- `ci_vbman.yml`：
  - `schedule: '0 2 * * *'`（UTC，北京 10:00）每日一次；
  - 新增「物化 VBMAN.dll 到 demo 期望的各深度路径」——上游各工程相对深度不统一
    （3/4/5 级、`vbman-demo\vbman`、`demos\_bin\DLL`、写死 `C:\VBMANLIB` 两处）；
  - 新增「编译全部 demo（矩阵, 基线比对）」步，结果进 `GITHUB_STEP_SUMMARY`；
  - Helloworld 的 HTTP 环回断言保留为**阻塞**断言：CI（47518474958）实测 49 工程矩阵全绿的同时，环回拿到 `hello vbman`。

本机基线（gitcode vbman `8afc2b0` + 本格 C3，x86）：**49 工程 / 通过 35 / 已知失败 14**。
CI 基线（run `47518474958`，同一提交）：**49 工程 / 通过 37 / 已知失败 12 / 回归 0 / 基线过期 0**
（`Database`、`SSE2` 在 CI 环境转绿，已从基线移除）。
`Helloworld`、`HelloworldExe`、`HttpServer\RouteParams`、`StatisticsDashboard`、
`LuosiRecord`、`Multiprocessor2` 等此前 C2039 的工程全部转绿。

## 6. 未闭合

- 基线里 12 个工程对应的编译缺口（`Access`/`ListView1` 未声明、`vb6_AddItemAt`
  实参、`vb6_FileAttr` 参数过多、`LNK2019 _main` 等）留作后续格。
- 本机会话里的 `Start 800` 假成功（端口不监听）未在 CI 复现：CI `47518474958` 的
  Helloworld 环回断言实际通过，故该步保持阻塞。
