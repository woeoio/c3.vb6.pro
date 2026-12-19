# Currency 参数 ABI 探针（32位 VB6 + 64位 VBA7）

> **2026-12-19 已在本机 VB6Mini 6.x 全绿实测**：`VB6.EXE /MAKE` 通过（Sub Main 版 + Form1 启动版各编一次），编译产物运行读数见下方「实测读数」，判据全部命中 scaled i64。

## 实测读数（VB6 32 位，本机 `%TEMP%\cur_abi_probe.txt` 原样）

```
环境: VBA6 / VB6 IDE (32-bit), VarPtr=Long
Currency 值本身定宽 LenB(c) = 8 (恒=8, 与位数无关)

[1] c=1.2345@      VarPtr(c) 头8字节 = 0000000000003039   ' 12345 定点 ✓
                   当 double 解读   = 6.09924039791019E-320 ' 乱数 => 不是 double ✓
[2] ByRef callee  头8字节 = 0000000000003039 (同一地址)；callee 写回 2.5@
    caller c=2.5, 头8字节 = 00000000000061A8              ' 25000, 回写生效 ✓
[3] ByVal  头8字节 = 00000000000061A8                      ' 副本仍是 scaled i64 ✓
[4] 接口 vtable ByRef: callee &cur = 0000000000003039 (i64* 非 double*)
    callee +100@ 回写 => caller a=101.2345, 头8字节 = 00000000000F7279 ' 1012345 ✓
[5] 1.5@ = 0000000000003A98 ; -0.0001@ = FFFFFFFFFFFFFFFF (=-1)
    100000000000000@ = 0DE0B6B3A7640000 (1e18 定点)
    CCur(1E+15) => Err=6 (溢出, VB6 原生即越 Currency 上限, §13.10 说法吻合)
```

**结论：32 位 VB6 本地存储、ByRef、ByVal、接口 vtable 四种位置 Currency 全是 8 字节 scaled i64（VT_CY）。接口 ByRef Currency 的槽 ABI 就是 `i64*`。** VBA7/Win64 下 `#If VBA7` 分支把地址类型换成 LongPtr，Currency 本体仍是 8 字节定点（Office 里跑一次即可复核）。

## 本机调试踩过的坑（如果你的 IDE 也报，同样修法）

1. **`Len(ByVal x)` 非法**：`ByVal` 传参技巧只对 `Declare` 语句有效，喂给内置函数（如 `Len`）直接编译错误。本探针已改为 `LenB`/直接打印。
2. **接口成员命名**：`Implements IAcct` 的骨架成员名 = `接口类名_成员名`。所以接口里声明 `Public Sub Apply(...)`，实现类里写 `Private Sub IAcct_Apply(...)`（成员名别再带 `IAcct_` 前缀，否则期望骨架变成 `IAcct_IAcct_Apply`）。
3. **接口类属性**：接口类要 `VB_Creatable = False`、`VB_Exposed = False`。
4. **`.cls` 文件必须带 `VERSION 1.0 CLASS` 头 + CRLF**，且 `Class=<名>; <文件>` 与 `Attribute VB_Name` 一致；纯 LF 会报「无法加载」。
5. 手工「添加类」粘贴代码时 `Attribute VB_Name` 不生效，**模块名要在属性窗口 (Name) 里改**（本目录用 .cls/.bas 导入则自动带上）。

目的：**实测** VB6 32 位 与 Office 64 位 VBA 里，`Currency` 在内存 / `ByVal` / `ByRef` 三种位置到底传的是什么编码——是 **64 位定点整数 `i64`（VT_CY，scaled ×10000）** 还是 **IEEE-754 `double`**。这直接对应 §12#2 / §4 那条残留「接口组合表 ByRef Currency 发 `double*` 还是 `i64*`」。

## 文件

| 文件 | 放哪 | 作用 |
|---|---|---|
| `ModProbe.bas` | 标准模块 | 主探针 `RunAllProbes`（模块级存储 / ByVal / ByRef / 接口 / 基准点） |
| `IAcct.cls` | 类模块（接口，只签名） | 带一个 `ByRef cur As Currency` 的接口方法 |
| `CAcct.cls` | 类模块（`Implements IAcct`） | 在接口 vtable 被调时对那 8 字节做字节级窥视 + 回写 |

## 怎么跑

- **VB6（32 位）**：新建标准 EXE 工程 → 导入 `ModProbe.bas`；`工程 > 添加类模块`，把 `IAcct.cls`、`CAcct.cls` 分别以对应名字加入。立即窗口（Ctrl+G）输入 `RunAllProbes` 回车。看“立即窗口”输出。
- **Office 64 位 VBA**：Alt+F11 → 导入 `ModProbe.bas`；插入两个类模块，把 `IAcct.cls`/`CAcct.cls` 代码贴进去（模块名保持 `IAcct`/`CAcct`）。Alt+F8 运行 `RunAllProbes`。
- 同一份代码用 `#If VBA7 / #If Win64` 兼容 VBA6 与 VBA7，不用改。

## 判读基准

`Currency 1.2345@` 的定点整数 = 12345 = **`0000000000003039`**。

| 你看到的 `[1] 本地存储 / ByRef / 接口` 头 8 字节 | 结论 |
|---|---|
| `0000000000003039` | VB6/VBA 存的是 **scaled i64（VT_CY）**；ByRef 指针指的是定点整数 → 原生 ABI 是 **`i64*`** |
| `3FB3D70A3D70A3D7` | 存的是 **double**（若真这样，才支持“发 double\*”的说法） |

配套看“当 double 解读”那行：如果是 `~6.09E-320` 之类的乱数（而不是 `1.2345`），就**反证**了这 8 字节不是 double。

## 预期读数（VB6 32 位 与 VBA 64 位 应当一致）

```
环境: VBA6 / VB6 IDE (32-bit)              ' 或 VBA7 / 64-bit
指针宽度 Len(ByVal VarPtr(c)) = 4          ' x64 则为 8
Currency 值本身定宽 LenB(c)    = 8

==================== [1] 本地存储 ====================
c (按 Currency 显示)   = 1.2345
VarPtr(c) 头8字节 hex  = 0000000000003039
  -> 期望 ...3039
同8字节当 double 解读  = ~6.09E-320        ' 乱数 => 不是 double
同8字节再当 Currency 读回= 1.2345

==================== [2] ByRef 传参 ====================
callee: ByRef cur 头8字节 hex= 0000000000003039   ' 与 caller 同一地址
callee: 同8字节当 double 解读= 乱数
callee 内写回 2.5@ 之后 caller 的 c = 2.5          ' 回写生效 => 指针指向可写 8 字节
caller 端 c 头8字节 hex= 00000000000061A8          ' 25000

==================== [4] 接口 vtable 的 ByRef Currency ==============
  [callee] &cur 头8字节 hex  = 0000000000003039
  [callee] 同8字节当 double  = 乱数           ' => 接口槽传的是 i64*，不是 double*
  [callee] 回写 +100@ 后 cur = 101.2345
接口调用回写后 a = 101.2345
caller 端 a 头8字节 hex= 00000000000F7279       ' 1012345
```

（十六进制按高位在前打印；`0x...3039`=12345、`0x...61A8`=25000、`0x...F7279`=1012345。）

## 这条探针能证明什么、不能证明什么

- **能证明**：VB6 32 位、VBA 64 位里 Currency 的**表示与 ByRef/接口传参都是 8 字节 scaled i64**（VT_CY），因此一个合法的 ByRef Currency vtable 形参，被调方拿到的指针应当按 **`__int64*`** 读写。这正是 C3 组合表当前发 `double*` 与之不符的地方 → 佐证 §4 选项 ii 的方向。
- **不能证明**（需外部 caller）：真正决定成败的是「**C++/手写字节码 caller 经接口 vtable 调进 C3 的 `Implements` 方法时，C3 那个槽收/写的指针是什么类型**」。VB 内部 `Implements` 自调用两头都是 VB 编码，天然自洽，看不到 C3 侧的错配。要抓到 C3 那一面，需要：拿 C3 编出的 `Implements` 类，暴露其组合表指针，用一个外部 C/ASM 按 `i64*` 约定去调那个槽，再看 C3 实现读到的值 / 写回的值。这一步是 C3 侧的发码验证，不是本 VB 探针能覆盖的——本探针先把「VB6/VBA 侧标准答案 = i64 定点」钉死，作为 C3 应当对齐的靶。

## 备注

- 若你的 `IAcct` 想更贴近 C3 的 `Implements` 场景，可在 `ModProbe` 里加一个非 Currency 的 ByRef 形参（如 `ByRef s As String`）做对照，看字符串指针 vs 定点指针的字节差异。
- 探针只读内存、不改系统；可直接跑。
