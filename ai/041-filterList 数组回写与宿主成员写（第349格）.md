# filterList 端到端刀（第 349 格）：数组回写 / CLSID TypeName / 对象 ByRef Variant / 宿主成员写

本格的目标是让**原始未打补丁**的 filterList 在 C3 x86 产物里跑出与 VB6 相同的结果：
点 `Load Recordset` → 3 行、列头 `name | id | test1 | test2`、`id` 列 = 21 / 55 / 66、
无崩溃无弹窗。结果已达成（`.temp/k349/verify27/after_click.png`）。

## 一、先说一条会误导后续所有排查的构建事实

**RTL 源码是编译进 `c3.exe` 的**（`src/driver/rtl_embedded.cpp` 把它作为字符串嵌进二进制，
运行 `--output-dir` 时再落到 `%TEMP%\C3C\<id>\rtl\*.c` 编进产品）。

⇒ 改 `src/rtl/**` 之后**必须重建 `c3` 目标**：

```powershell
cmd /c 'call "D:\Program Files (x86)\Microsoft Visual Studio\2019\Community\VC\Auxiliary\Build\vcvars64.bat" >nul && cmake --build .build --target c3'
```

只重跑 `.build\C3.exe <vbp>` 会链接**旧的** RTL 副本。本轮为此白丢了大量时间：给
`vb6forms_memberobj.c` 加的所有 trace 一次都没出现，表现成「PUT 根本没到宿主模型」，
实际是**补丁根本没进产物**。判定方法：把一条 `#error` 或一枚可 grep 的字符串塞进目标
RTL 文件，重建 c3 → 若产物里没有它，就是这条坑（`.build\C3.exe` 里 grep 字符串即可）。

## 二、五处缺陷与修法

| # | 缺陷 | 修法 |
|---|---|---|
| A | 无型数组回写：`Sub push(ary, v)` 里 `ReDim Preserve ary(...)` + 逐格写没落回调用方数组 | RTL 加 `vb6_VariantArrayWriteBack` / `vb6_sa_keep` 哨兵 / `vb6_SafeArrayReDim[Preserve]1D` 认 keep；`cgen_redim` 对 Variant 目标改发 `vb6_VariantArrayReDim[Preserve](&v, lb, ub)` |
| B | 前期绑定 COM 接口变量递给无型 Variant 形参时按 `&argVal` 交出（指针槽当 16 字节 Variant） | `cgen_expr_call_arg_emit.inc` 加 `knownTypedComVars_` 判据（与 `cgen_with.cpp` Fix 043b 同口径） |
| C | 数组实参装箱吃 `inferExprType`（过程内 `Dim f() As String` 答 Variant）⇒ 被调方建成 Variant()，回写后按 BSTR 步长读 = AV | 元素档改问 `resolveReDimElemType`（`arrayElemTypes_`，与访问侧同一张表），装箱走 `vb6_VariantArrayTyped` |
| D | 数组回写落在**调用之前** | `addPostLine` 的语义是「下一条 emitLine 之后」，实参提升临时量恰好在那之前；改挂 `comPropWrites_`（语句位置在 `visit(CallStmt)` 调用行之后发），表达式位置仍走旧道 |
| E | `rs(x)`（Variant 槽加下标）当数组下标读 | `variantSlotElemRead` 对串/变体/未知下标档改发 `vb6_VariantSlotIndexGet`（对象 → 默认成员，否则数组读） |
| F | `TypeName(rs)` 答 "Object" ⇒ `LoadRecordset` 的类型门静默退出 | `vb6_NewObjectClsid` 登记类名（与 CreateObject 同口径） |

宿主模型（`vb6forms_memberobj.c`）两处：

- `memVariantToI4` 认 `VT_BYREF`：参数化属性的下标在 MSComctlLib 里是 ByRef
  （发码侧包成 `vb6_ComPackIntegerRef(&i)` = `VT_BYREF|VT_I2`），旧口径落到 default 答 0
  ⇒ `if (sub >= 1)` 永不成立 ⇒ **`id` 列整列空白**且不报错。
- `memArgStr` 不再用 oleaut32 `VariantChangeType` 兜底：`Set li.Tag = Me`
  （VT_DISPATCH 递进 String 形参）实测在 OLE 内部直接 0xC0000005。改成自己按标签转
  （BSTR/BYREF BSTR/VARIANT 解引用/整数族/浮点/Bool），认不出的档返 NULL。

另有一处是**加入本轮改动后新暴露的**：`wrapConstArgForByRef` 对「按值交回的 vb6_VARIANT」
仍按字面量初始化 BSTR，发成 `(&(BSTR){vb6_VariantSlotIndexGet(...)})` ⇒ VBFlexGridDemo x86
的 C2440 ×10（VBFlexGrid.c:12106 一族）。改发 `vb6_VariantToString(...)`。

## 三、夹具（三枚，x64 + x86 都跑）

| 夹具 | 钉什么 | 读数 |
|---|---|---|
| `tests/b615_push_variant_array` | `push` 家族无型数组回写（UBound 抛错 → init: ReDim ary(0)） | `615-a=2|0|11,22,33` / `615-b=1|a,b|String` / `615-c=1|x|42|Integer` / `615-d=0|after-erase` |
| `tests/b616_typename_newobject` | `CreateObject` 出来的对象 `TypeName` | `616-a=Dictionary` / `616-c=Nothing` / `616-d=Dictionary|9` |
| `tests/b617_object_byref_variant` | 对象变量递进无型 ByRef 形参（早绑定接口 + 晚绑定 Object） | `617-in-vt=9|tn=Dictionary` / `617-a=1|7` / `617-b=2|2|7` |

## 四、静态门跟着事实走（不是放宽，是把新消费者登记上）

- `check_sa_access.ps1`
  - A9：`vb6_sa_variant` 字面量 3 → 2（Variant 槽的 Preserve 不再由后端写死档，改由
    `vb6_VariantArrayReDim[Preserve]` 在 RTL 认档）；
  - A17：前向表 5 → 7、反向表 3 → 4（两个新运行期入口按**同一张表**重打标签 / 从标签反推）；
  - A18：`arrArg92y` 1 → 2、`arrRaw92y` 2 → 3（元素档解析与回写目标）。
- `check_created_object_typename.ps1`：tag site 5 → 6（`vb6_NewObjectClsid` 也登记类名）。
- `cgen_variant_slot_prefixes.inc`：重跑 `scripts\gen_variant_slot_prefixes.ps1` 派生（+`vb6_VariantSlotIndexGet`）。

## 五、提交与 CI

| 提交 | 内容 | CI |
|---|---|---|
| `632dc904` | 五处缺陷 + 三夹具 + 门禁注册 | `46848269367` **红**：A9/A17/A18、`builtin_slot_returns`、`created_object_typename`、K1、FlexGridX86 (compile) |
| `769a848d` | `wrapConstArgForByRef` 的槽读装箱 + 三个静态门跟着事实走 + 派生表 | `46852366325` 只剩 K1（新夹具未登记哈希） |
| `989080d5` | `emit-manifest.expected.txt` 重登记（改写 4 / 新增 6，来源 = CI 那台二进制交回的清单） | `46854596518` **23/23 绿** |

## 六、验收证据

- filterList（原始源码副本 `.temp\k349\src`，x86）：`verify27` 截图 = 3 行、列头
  `name|id|test1|test2`、`id` = 21/55/66、`dialogs=0`。
- 运行前**进程内**补环境变量（HKLM 的 `Session Manager\Environment` 缺
  `CommonProgramFiles`/`ProgramFiles`/`ProgramData` 等，`msadce.dll` 展开失败 `0x8007007E`）。
  这是机器侧缺件，VB6 原版同样跑不起来，与本刀无关。
- 三份夹具 x64 读数见上表；VBFlexGridDemo x86 编过（EXE-OK）。

## 七、未完成（相邻缺口，已定位未修）

1. 早绑定 `rs(x)` 把结果当 `.bstrVal` 装 → RS2 探针 `0xC0000005`（`.temp/k349/rs2`）。
2. Variant 形参成员链 `rs.Fields.Count` 发 `vb6_ComGetObjectProp(rs, …)` → C2172（`rs3` 编译不过）。
3. PhotoDemon 只能走 CI `probe/photodemon-emit`（本机不编译）；PdParentSem / VeUnits 打不开待查。