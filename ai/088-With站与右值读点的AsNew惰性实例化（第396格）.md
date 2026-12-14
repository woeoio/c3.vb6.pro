# 088 With 站与右值读点的 As New 惰性实例化（第396格）

- 日期：2026-12-04
- 分支：`dev`，结案提交（见文末「提交」一节）
- 前置：第392格（`36a0aec3` / 登记 `c70b218a`，GA `47322201492` 23/23）

## 一、这一格要回答的问题

第392格把 `memberLvalue_` 罩在**整条** `Set` / 赋值语句上，用来挡住「三元不是左值」。
它挡住了 `Set o.F = x` 的目标侧，但也把同一语句的**右值读点**连坐成左值：

| 形 | 392 之后的行为 |
|---|---|
| `Debug.Print .Inner.X`（With 体内） | With 站仍传 `lazyAsNew=false`，裸字段 |
| `v = .Inner.X` / `v = o.Inner.X` | 赋值语句整条置位，右值裸读 |
| `Set t = .Inner` / `Set t = o.Inner` | Set 整条置位，右值裸读 |

As New 字段为 NULL 时，裸读之后就是空指针调用（`0xC0000005`）。
第392格的夹具 b635 没抓到，是因为它先由 `Debug.Print` 把字段实例化了，后面的
`Set t = o.Inner` 才读得到值。

## 二、探针（先量，再改）

`.temp/k396b`：`K396Inner` 有 `Public N As Long`，`Bump()` 读实例状态（不是纯函数，
NULL 接收者不可能「看起来正常」）；`K396Outer` 有 `Public Inner As New K396Inner`。

改前（x64）：编译 rc=0，运行 `exit=-1073741819`（0xC0000005），**第一行输出都没有**。

改后（x64）：

```
K396A=[1]   ' With o : .Inner.Bump()
K396B=[2]   ' 第二次仍是同一实例
K396C=[3]   ' Set t = .Inner（右值读点）
K396D=[5]   ' .Count = 5（左值写点）
K396E=[4]   ' v = .Inner.Bump()（赋值右值）
K396F=[1]   ' Set .Inner = Nothing 后重实例化
K396G=[1]   ' 同上，经赋值右值
K396H=[1]   ' 非 With 对照 o.Inner.Bump()
```

## 三、改法

1. **With 站开右值档**（`cgen_expr_with.cpp:445`）：
   `classFieldReadExpr(..., "With class", /*lazyAsNew=*/true)`，
   与 `class_fallback` ×2 / `voidptr_com` ×1 同一口径。
2. **左值档下移到目标表达式**：删掉 `visit(SetStmt&)` / `visit(AssignmentStmt&)`
   入口的语句级 RAII，改在五处 `emitExpr(*node.target)` 前后置位/还原：

   | 站点 | 语句 |
   |---|---|
   | `cgen_assign_com_prop.inc:481` | 赋值通用目标 |
   | `cgen_setlet_set_prop.inc:130` | Set 目标（Nothing/属性分支内的通用路） |
   | `cgen_setlet_set_prop.inc:724` | Set 目标（通用路） |
   | `cgen_setlet.cpp`（LetStmt） | Let 目标 |
   | `cgen_setlet.cpp`（MidStmt） | Mid 目标（取地址的槽） |

   `classFieldReadExpr` 内部的 `lazyAsNew && !memberLvalue_` 判据不变：
   目标期仍发裸字段，`Set o.F = x` 的 `&o->F` 照旧是左值。

生成 C 的正证（`B636.c`）：

```c
// 读点：三元
vb6_B636Inner_Bump((vb6_cls_B636Inner*)(_vb6_with_0->Inner ? _vb6_with_0->Inner
    : (_vb6_with_0->Inner = (struct vb6_cls_B636Inner*)vb6_cls_B636Inner_New()))
    /* With class .Inner As New auto */)
// Set 目标：裸字段
vb6_cls_B636Inner* __clsold2 = _vb6_with_0->Inner  /* With class .Inner field */;
```

## 四、夹具与闸

- 新夹具 `tests/b636_with_asnew_field/`（`B636A..B636H` + `B636-DONE`，双架构），
  已登记 `tests/run_tests.ps1`（`b636_with_asnew_field` / `_x86`）。
- 本机：x64 / x86 都 `rc=0`，读数与上面一致；b633/b634/b635 原读数不变。
- 真实回归闸：`archive\vbman\src\VBMAN.vbp --arch x86` rc=0；
  宿主 `tests\run_vbman_test.ps1 -Arch x86` → `vbman-host:ok=6`（与 392 结案时相同）。

## 五、仍然留着的口子

- `With o` 的**接收者本身**是 `As New` 变量（不是字段）时，`_vb6_with_0 = o` 仍是裸读；
  本格只处理 `.F` 这一侧。
- `Private` / 外部 COM 类的 As New 字段仍不在 `classNewFieldMap` 里
  （第392格登记口径未变）。
- 目标表达式内部的嵌套读点（如 `Set a(i).F = x` 里的 `i`）仍在左值档内。

## 六、提交

- 代码 + 夹具：`72f14005`
- 文档：见 `git log -- ai/088`。