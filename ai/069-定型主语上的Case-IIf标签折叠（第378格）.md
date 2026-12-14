# 第378格：定型主语上的 `Case IIf(...)` 被当成结构体比较（VBMAN ActiveX DLL）

## 一、读数

VBMAN（`archive\vbman\src\VBMAN.vbp`，x86）在上一刀后仍有 **93** 条 C 错误，其中
`C2088`（“==”: 对于 struct 非法）**14 条**，全部落在 `ToolsTlsThunks.c`。

生成码长这样（`_vb6_select_80` 是 `Select Case` 的定型主语临时量）：

```c
} else if ((_vb6_select_80 == vb6_IIfVariant((((-(_vb6_with_77->ProtocolVersion == 771))) != 0),
                                             vb6_VariantLong((int32_t)(12)), vb6_VariantInt((int16_t)(-1))))) {
```

对应 VB 原文（`Socket\mdTlsThunks.bas`）：

```vb
Select Case ...            ' 主语是 Long 档
    Case IIf(.ProtocolVersion = TLS_PROTOCOL_VERSION_TLS13, TLS_HANDSHAKE_SERVER_KEY_EXCHANGE, -1)
```

本轮修完：**93 → 79**，`C2088` 清零。

## 二、根因

两件事各自都对，凑在一起才红：

1. `IIf` 两支档不一致时（这里是 Long 常量 vs Integer 字面量 `-1`），C3 按 C30-10 第四十二刀
   的口径发 **`vb6_IIfVariant(...)`** —— 这是对的：真 VB6 的 `IIf` 答「被选中那一支自己的
   子类型」，用 `vb6_IIfLong` 会把 Integer `-1` 之外的那一档压平。
2. `Select Case` 的**定型**承载链（主语不是 Variant 槽）在精确匹配 / `Case Is` / `Case lo To hi`
   三处都直接发 `主语临时量 <op> 标签文本`，没有问过标签的 C 形是不是结构体。

于是 `int32_t == vb6_VARIANT`，MSVC 只认 `C2088`。

## 三、修法

`src/backend/stmt/cgen_select.cpp` 新增一个标签侧折叠 `iifScalar378`，挂在同一条链的三处
比较出口上（第四十一刀的「唯一定型比较出口」仍只有一条链，没有另开分档）：

- 只认文本以 `vb6_IIfVariant(` 起头的标签（其余标签逐字节不变）；
- 主语是浮点档 ⇒ `vb6_VariantToDouble(...)`，其余数值档 ⇒ `vb6_VariantToLong(...)`。

**三条边界故意不折**，理由都来自真机口径：

| 边界 | 为什么不折 |
|---|---|
| 串主语 | 两支是串时 `IIf` 走的是 `vb6_IIfBSTR`，根本落不到变体箱；若强折会把 BSTR 解成数 |
| 任一支是 `Null` 字面量 | 真机是「不命中」（`Select Case` 与 Null 相比只得 Null）；折成 0 会**误命中** `Case 0` |
| Variant 主语 | 走的是整枚承载 + `vb6_VarCmp*` 那条链，不经这里 |

## 四、真机对照

VB6Mini 编译出来的 exe **不执行 `Sub Main`**（`/make` 报成功、exe 退出码 0，但文件一行没写；
最小工程复现），所以真机读数改走 `VB6.EXE /run <vbp>`，读数落文件：

| 针脚 | VB 代码 | 真机 | C3 x64 | C3 x86 |
|---|---|---|---|---|
| A1 | `n=12`，`Case IIf(True, K_Long, -1)` | hit | hit | hit |
| A2 | `n=5`，同一条标签 | miss | miss | miss |
| A3 | `n=-1`，`flag=False` | hit | hit | hit |
| A4 | `n=7`，`Case Is >= IIf(False, 9, 1)` | ge | ge | ge |
| A5 | `n=5`，`Case IIf(False,K,2) To IIf(False,K,3)` | out | out | out |

A1~A3 走变体箱（两支档不一致），A4/A5 走 `vb6_IIfLong`；两条路都在表里。

## 五、回归夹具

`tests/b621_select_iif/`（`B621.vbp` + `B621.bas`，`Type=Exe` + `Sub Main`），针脚就是上表五条。
登记进 `tests/run_tests.ps1` 的 vbp 段两臂（`b621_select_iif` / `b621_select_iif_x86`），
GA 的回归矩阵按 `category=vbp` 取模收用例，`ci.yml` 无需按名字改。

## 六、门禁

`scripts/check_select_carrier_authority.ps1` 的 R3 原本要求「三条解包出口各恰 1 处」，
它守的是**主语**解包只许一处。本刀新增的是**标签侧**折叠，是另一件事，于是把 Long/Double
的期望从 1 提到 2（主语 1 + 标签 1），`VariantToString` 仍是 1（串主语那条链不走标签折叠），
并在脚本头部把这条口径写清楚 —— 再长出第三处仍然是红。

## 七、GA

首推 `a850572e` 那一轮（`47100634938`）只有 `Tests (compile #1)` 红，红点是
`manifest_coverage`：新夹具的两个输入还没进形状清单 —— 编译分片先跑、bless 后推的**时序**。
bless 提交 `1fed0a4d` 落了 B621 两行；随后按 yml 头部第 4 条对 `1fed0a4d` dispatch 复核：
**run `47102757410` = 23/23 全绿**（`manifest_coverage` 在这一跑里是绿的）。