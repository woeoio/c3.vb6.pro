# 第386格：`Set d.Item("k") = New X` 不能被对象打包再套一层

## 撞见

第385格把 Pattern A（`<接收者>.Item(...) = <值>` → `vb6_ComSetPropArg`）的 `Set` 分支
一律换成 `vb6_ComPackObject`，用于修「工程类实例变量被当裸指针递出」。随后按上一格
结尾记下的清单做探针（`.temp\q386\`），把四种相邻形状摆在一起：

```vb
' P1: Object 变量握工程类实例
Dim o As Object: Set o = New Q386Obj: Set d.Item("kA") = o
' P2: 立即 New
Set d.Item("kB") = New Q386Obj
' P3: 早期绑定接收者
Dim dd As Scripting.Dictionary: Set dd.Item("kC") = o
' P4: 默认成员（无 .Item）
Set d("kD") = o
```

真机（VB6Mini `/run` 写文件）四行全对：`A-err=0 A=A A2=A / B-err=0 B=B / C-err=0 C=A / D-err=0 D=A`。
C3 侧修前：P1 / P3 / P4 各自 `exit=0` 且读数与真机一致，**只有 P2 `exit=-1073741819`**。

## 诊断

P2 的生成码是：

```c
vb6_ComSetPropArg(d, L"Item", (void*[]){vb6_ComPackBSTR(vb6_BSTR_FromStr(L"kB"))}, 1,
                  vb6_ComPackObject((vb6_cls_Q386Obj_New())));
```

`comPackExpr(NewExpr)` 对**本工程类**早就答出按类生成的 `vb6_ComPack_Q386Obj`
（`cgen_com.cpp` 的 `emitClassFactory` → `vb6_ComPackVB6InstanceRaw`：先经 `__comObj`
把实例包装成真 IDispatch，再转 VARIANT，并把实例销毁权一并交出去）。
它**本身就是一个完整调用**，第385格却把 `packFn` 当成"打包器名字"，套成
`vb6_ComPackObject(<实例>)` —— 于是又被当裸 `vb6_cls_X*` 递出，AV 与第385格那处同因。

也就是说：第385格修对了「变量」那一档，却顺手把「按类打包」那一档打坏。

## 修法

`src/backend/cgen_util_comwrite.cpp` Pattern A 块加一条前缀判据：

```cpp
const bool classFactoryPack385 = packFn.rfind("vb6_ComPack_", 0) == 0;   // 下划线紧跟 Pack
const std::string packed = valueExpr
    ? packArgValue(classFactoryPack385 ? packFn : (isSet ? "vb6_ComPackObject" : packFn),
                   value, valueExpr)
    : (packFn + "(" + value + ")");
```

- `vb6_ComPack_<类>` 这一族**原样直发**（连同它的实参）；只有"单值打包器"
  （`vb6_ComPackValue` / `ComPackVariant` / `ComPackObject` / `ComPackInt` …）在 `Set` 时换档。
- 判据用下划线区分：通用打包器名里 `Pack` 后面跟的是字母（`PackValue`），按类那一族是
  `Pack_` + 类标识符。
- 所有权对得上：`vb6_ComSetPropArg` 的末参就是"堆上 VARIANT*"，RTL 里的
  `vb6_ComSetPropArgRcv` 在 put 之后 `free(value_void)`；`vb6_ComPack_<类>` 交回的正是这一枚。

## 读数

- 探针 `.temp\q386\`（四形状合一份 + VB6Mini 真机 `res.txt` 对照）：

  | 形状 | 真机 | C3 x64 修前 | C3 x64 修后 |
  |---|---|---|---|
  | P1 `Set d.Item("kA") = o`（`o As Object`） | `A` | `A`, exit 0 | `A`, exit 0 |
  | P2 `Set d.Item("kB") = New Q386Obj` | `B` | **0xC0000005** | `B`, exit 0 |
  | P3 `dd As Scripting.Dictionary` | `A` | `A`, exit 0 | `A`, exit 0 |
  | P4 `Set d("kD") = o` | `A` | `A`, exit 0 | `A`, exit 0 |

  合并探针修后整份读数与真机逐字相同：`A-err=0 / A=A / A2=A / B-err=0 / B=B / C-err=0 / C=A / D-err=0 / D=A / Q386-DONE`。
- 新夹具 `tests/b629_setitem_new_instance/`（工程名 `B629Proj`，模块 `B629`，类 `B629Obj`）：
  - ① 立即 New → `B629A=B`（先 `Set` 再写 `.Name`，证明拿到的是真对象）；
  - ② 早期绑定 `Scripting.Dictionary` → `B629B=A`；
  - ③ 默认成员 `Set d("kD") = o` → `B629C=A`；
  - ④ `Set o = Nothing` 之后 `dd.Item("kC").Name` 仍 → `B629D=A`；
  - `B629-DONE`。真机读数（`.temp\b629ref`）与 C3 x64 / x86 逐字相同，exit 0。
- 回归核对：`tests/b628_setitem_borrow`（第385格）x64/x86 读数不变、exit 0；
  `tests/b626_setnothing_qualopt` 读数不变。
- 编译面：VBMAN x86 / x64 编译错误 **0 / 0**，`rc=0`（第384格清完后未回退）。
- 夹具 census：478 个 / 入册 469 / 挂账 9 / 两头不靠 0。
- 发码清单：CI 自动登记提交 `eb271013`（`+2` 行，只有新夹具两份输入）；
  本地 `check_manifest_coverage.ps1` = `inputs=1166 registered=1166 sets equal`。
- GA：`47223410471`（`06e822b1`）22/23，唯一红 `manifest_coverage`（新夹具未登记）；
  登记后 `workflow_dispatch` 补跑 **23/23 全绿**。

## 顺带记下（未开刀）

- **`vb6_ComPack_<类>` 与 `vb6_ComPackXxx` 是两族，不能按"前缀 vb6_ComPack"合并判断。**
  这一格的开销全部来自把"打包器名字"当成"必须再套一层调用"的默认假设。
  同一处若将来再加 `ComPack` 家族，判据要跟 `cgen_com.cpp` 的按类工厂同源。
- **Pattern A 的 `Set`/`Let` 区分仍然只在打包函数这一层。** `vb6_ComSetPropArg` 内部固定
  走 `DISPATCH_PROPERTYPUT`（`vb6com_invoke.c` 的 `vb6_ComSetPropArgRcv`），
  对 Dictionary 这类 put 语义够用；`PUTREF` 语义的组件（例如 `Set x = <接口属性>`）
  是否也该换 `vb6_ComSetRef`，目前没有失败样本，不开刀。
- **探针 P3/P4 说明另两条路本来就好**：早期绑定接收者的 `Item` 写走的仍是同一个
  Pattern A（值同样是对象），默认成员写则发 `vb6_ComSetPropArg(d, 0, ...)`（成员名 NULL
  → DISPID_VALUE）。这两条入册在 `b629`，往后改动由 GA 兜着。