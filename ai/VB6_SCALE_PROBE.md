# VB6 一手取证：`ScaleLeft` / `ScaleTop` / `ScaleWidth` / `ScaleHeight`

> 这份底稿是 **第三十三～三十五刀（b733 / b734 / b735）** 的**一手**证据。
> 那三刀都把同一个问题挂在证据上：**VB6 里这一族四个属性到底是什么型别、能不能写？**
> b735 之前用的是**二手口径**（Access / VBA 的同名属性文档 + VB6 社区文档），
> 本轮用**本机真 VB6** 编译探针**实测** ⇒ 二手口径全部换成一手读数，
> 并且**顺带量出三条此前没人量过的分叉**。

## 一、工具与命令形状

| 项 | 值 |
|---|---|
| 编译器 | `C:\Program Files (x86)\VB6Mini\bin\VB6.EXE`（版本 **6.00.9782** = SP6） |
| 编译命令 | `VB6.EXE /make <proj>.vbp /out <build.log>` |
| 跑命令 | 直接跑同目录产出的 `<Name>.exe` |

**四个踩过的坑（人工复现时照抄）**

1. **`.vbp` 里窗体模块必须写 `Form=Form1.frm`**。写成 `Module=Form1; Form1.frm`
   （C3 那边宽松、收这种写法）⇒ VB6 把 `.frm` 当普通代码模块解析 ⇒ 报
   **「无效外部过程」**。
2. **`.frm` 必须是纯 CRLF**。LF 行尾 ⇒ 报 **「不能加载文件 Form1.frm」**。
3. **`/out` 是日志路径**（不是 exe 路径；exe 名由 `.vbp` 的 `ExeName32` 定）。
   这台 VB6 **不认 `/nologo`** ⇒ 会弹一个命令行参数对话框。
4. **编译日志是 GBK 编码**（用 `Encoding.GetEncoding(936)` 解）。
   ⚠ **b737 订正**：本条原来写「窗体级错误的细节不在 `build.log` 里，而在**窗体自己的
   `Form1.log`** 里」—— **已被实测推翻**：**语法错误就落在 `build.log` 里**
   （形如「文件 '…\Form1.frm' 编译错误, 行 8 : 语法错误」），而 **`Form1.log` 压根不存在**
   （b737 那轮 14 支探针逐支查过：报语法错误时窗体目录下**没有** `Form1.log`）。
   ⇒ 读错误只读 `build.log` 一处，别再去等 `Form1.log`。

另外：**编译成 EXE 之后 `Debug.Print` 不落 stdout** ⇒ 探针一律把读数
`Print #` 写进一个文件，跑完再读那个文件。

## 二、探针（源码）

探针代码放在**窗体模块**里（`Me.*` 引用），与仓里 C3 夹具同形；
从标准模块里用 `Form1.X` 跨模块引用窗体属性，真实 VB6 比 C3 严格。

**读侧（型别 + 值）**

```vb
VERSION 5.00
Begin VB.Form Form1
   Caption         =   "M0"
   ClientHeight    =   1500
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3200
   LinkTopic       =   "Form1"
   ScaleHeight     =   1500
   ScaleWidth      =   3200
   StartUpPosition =   2  'CenterScreen
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    Dim mOut As Integer
    Dim v As Variant

    mOut = FreeFile
    Open "C:\...\read_out.txt" For Output As #mOut

    ' 每次读都先装进 Variant —— 与 C3 侧装箱口 (vb6_VariantFromValue 按 C 类型分派) 同形
    v = Me.ScaleLeft
    Print #mOut, "SL-TYPE=" & TypeName(v) & " VT=" & CStr(VarType(v)) & " VALUE=" & CStr(v)
    v = Me.ScaleTop
    Print #mOut, "ST-TYPE=" & TypeName(v) & " VT=" & CStr(VarType(v)) & " VALUE=" & CStr(v)
    v = Me.ScaleWidth
    Print #mOut, "SW-TYPE=" & TypeName(v) & " VT=" & CStr(VarType(v)) & " VALUE=" & CStr(v)
    v = Me.ScaleHeight
    Print #mOut, "SH-TYPE=" & TypeName(v) & " VT=" & CStr(VarType(v)) & " VALUE=" & CStr(v)

    Print #mOut, "DONE"
    Close #mOut
    Unload Me
End Sub
```

**写侧（能不能写）** —— 单独一个工程（若 VB6 在**编译期**就拒写，读侧那个工程必须还能独立编译）：

```vb
    On Error Resume Next
    Err.Clear
    Me.ScaleLeft = 123
    Print #mOut, "WRITE-SL-ERR=" & CStr(Err.Number) & " DESC=" & Err.Description
    Err.Clear
    Me.ScaleTop = 456
    Print #mOut, "WRITE-ST-ERR=" & CStr(Err.Number) & " DESC=" & Err.Description
    Err.Clear
    Me.ScaleWidth = 789
    Print #mOut, "WRITE-SW-ERR=" & CStr(Err.Number) & " DESC=" & Err.Description
    Err.Clear
    Me.ScaleHeight = 321
    Print #mOut, "WRITE-SH-ERR=" & CStr(Err.Number) & " DESC=" & Err.Description
    On Error GoTo 0

    ' 写一枚再读回（VB6 里四枚互相独立 ⇒ 只动自己那一枚）
    v = Me.ScaleLeft
    Print #mOut, "AFTER-SL=" & CStr(v) & " TYPE=" & TypeName(v)
    v = Me.ScaleTop
    Print #mOut, "AFTER-ST=" & CStr(v) & " TYPE=" & TypeName(v)
    v = Me.ScaleWidth
    Print #mOut, "AFTER-SW=" & CStr(v) & " TYPE=" & TypeName(v)
    v = Me.ScaleHeight
    Print #mOut, "AFTER-SH=" & CStr(v) & " TYPE=" & TypeName(v)
```

**值 + 写后读回（把坐标系挂上再读）** —— `Scale` 的写法要挑 VB6 **真正认**的那一种：

```vb
Private Sub Form_Load()
    Dim mOut As Integer
    Dim v As Variant

    mOut = FreeFile
    Open "C:\...\value_out.txt" For Output As #mOut

    ' 真 VB6 只认点对点写法这一种：`Me.Scale (10, 20)-(100, 100)`
    ' （`Me.Scale 10, 20, 100, 100` 在真 VB6 是编译期语法错误；
    '   `Call Me.Scale(10, 20, 100, 100)` 能编译但**静默无效** —— 坐标系不动）
    Me.Scale (10, 20)-(100, 100)

    v = Me.ScaleLeft
    Print #mOut, "SL-AFTER=" & CStr(v) & " TYPE=" & TypeName(v)
    v = Me.ScaleTop
    Print #mOut, "ST-AFTER=" & CStr(v) & " TYPE=" & TypeName(v)
    v = Me.ScaleWidth
    Print #mOut, "SW-AFTER=" & CStr(v) & " TYPE=" & TypeName(v)
    v = Me.ScaleHeight
    Print #mOut, "SH-AFTER=" & CStr(v) & " TYPE=" & TypeName(v)

    ' 写一枚，再读回
    On Error Resume Next
    Err.Clear
    Me.ScaleLeft = 123
    Print #mOut, "W-SL-ERR=" & CStr(Err.Number) & " DESC=" & Err.Description
    On Error GoTo 0
    v = Me.ScaleLeft
    Print #mOut, "SL-AFTER-WRITE=" & CStr(v)
    v = Me.ScaleTop
    Print #mOut, "ST-AFTER-WRITE=" & CStr(v)

    Print #mOut, "DONE"
    Close #mOut
    Unload Me
End Sub
```

`.vbp`（注意 `Form=`，不是 `Module=`）：

```
Type=Exe
Form=Form1.frm
Startup="Form1"
Name="M0"
ExeName32="M0.exe"
```

## 三、真 VB6 的读数

**型别**（`VarType` = 4 = `vbSingle`）：

| 属性 | `TypeName` | `VarType` |
|---|---|---|
| `ScaleLeft` | **Single** | 4 |
| `ScaleTop` | **Single** | 4 |
| `ScaleWidth` | **Single** | 4 |
| `ScaleHeight` | **Single** | 4 |

⇒ **b733 / b734 / b735 三刀把出口翻成 `float` 这件事的前提，一手坐实。**

**值**（`Me.Scale (x1,y1)-(x2,y2)` 之后）：

| 原点 / 尺度 | ScaleLeft | ScaleTop | ScaleWidth | ScaleHeight |
|---|---|---|---|---|
| 不调 `Scale`（基线） | 0 | 0 | 3195 | 1500 |
| `(10, 20)-(100, 100)` | **10** | **20** | 90 | 80 |
| `(10.5, 20.25)-(100.5, 100.5)` | **10.5** | **20.25** | 90 | **80.25** |
| `(-10, -20)-(100, 100)` | **-10** | **-20** | 110 | 120 |

⇒ **VB6 保留小数**（`ScaleLeft` 可以是 `12.75`），**负原点也成立**。

**写侧**：四枚**各自独立可写**，`Err.Number = 0`（无运行时拒绝）：

| 写 | 结果 | 读回 |
|---|---|---|
| `ScaleLeft = 123` | 无错 | `ScaleLeft=123`，其余三枚**不动** |
| `ScaleTop = 456` | 无错 | 只动 `ScaleTop` |
| `ScaleWidth = 789` | 无错 | `ScaleWidth=**788.9999**`（单位换算的尾数），其余不动 |
| `ScaleHeight = 321` | 无错 | 只动 `ScaleHeight` |

⇒ **「VB6 里这四枚是 read/write Single」一手坐实**；且**四枚互相独立**
（改一个不动另外三个）⇒ 「坐标系是四个数一整套」这个说法**只对 `Scale` 方法成立**，
**对属性本身不成立**。

## 四、`Scale` 方法的调用形式（真 VB6）

> **第三十六刀（b737）订正并扩写**：本节原来只有四行，其中「静默无效」那一格**已被实测推翻**
> （真 VB6 那一形是**复位**，不是「什么也不做」—— 两者读数**恰好一样**，当初才被记错）。
> b737 用 **14 支真 VB6 探针**把这一族**一次量全**（逐支读数见 §九）：
> 真 VB6 里 `Scale` 是**保留字**，合法调用形态**只有三种**，其余全是**编译期错误**。

| 写法 | 真 VB6 6.00.9782 | C3（b737 之后） |
|---|---|---|
| `Me.Scale`（裸写，语句位） | **收** ⇒ 复位 | 收 ⇒ 复位 ✓ |
| `Me.Scale (10, 20)-(100, 100)`（点对点，语句位） | **收** ⇒ 10/20/90/80 | 收 ⇒ 10/20/90/80 ✓ |
| `Call Me.Scale(10, 20, 100, 100)` | **收**，但把四个参数**丢掉** ⇒ **复位**（0/0/3195/1500） | 收 ⇒ **复位** ✓（b737 改前是「照参数设」⇒ 与 VB6 **方向相反**） |
| `Call Me.Scale (10, 20, 100, 100)`（带空格） | **收**，同上 ⇒ **复位** | 收 ⇒ 复位 ✓ |
| `Me.Scale 10, 20, 100, 100` | **编译期语法错误** | **编译期语法错误** ✓（b737 改前：收） |
| `Me.Scale (10, 20, 100, 100)` | **编译期语法错误** | **编译期语法错误** ✓（b737 改前：收） |
| `Me.Scale (10, 20), (100, 100)` | **编译期语法错误** | **编译期语法错误** ✓ |
| `Me.Scale()` / `Me.Scale ()`（空括号） | **编译期语法错误** | **编译期语法错误** ✓（b737 改前：收） |
| `Call Foo(Me.Scale(1, 2, 3, 4))`（嵌在**别人**的实参表里） | **编译期错误**（缺少函数或变量） | **编译期错误** ✓（b737 改前：放过） |
| `Call Me.Scale (10, 20)-(100, 100)`（点对点形在 Call 位） | **编译期语法错误** | **编译期语法错误** ✓（b737 改前：收） |
| `v = Me.Scale (10, 20)-(100, 100)`（点对点形在**表达式位**） | **编译期语法错误** | **仍收** ⇒ 本刀**挂账**（§九） |
| `v = Me.Scale`（裸写写在表达式位） | **编译期错误**（必选参数） | **仍收** ⇒ 本刀**挂账**（§九） |
| `Call Me.Scale` / `Call Me.Scale()`（Call 位零实参） | **编译期错误**（必选参数） | **仍收** ⇒ 本刀**挂账**（§九） |

⇒ 真 VB6 里**真正生效的只有两种**：点对点形（设坐标系）与裸写形（复位）；
第三种「`Call` + 逗号实参表」**能编译但把参数丢掉** ⇒ 等价于复位。
文档写的正是点对点形。

**「`Scale` 是保留字」这一条是一手实测**（b737 battery11）：真 VB6 里
`Public Sub Scale` ⇒ 「缺少: 标识符」；对照组 `Public Sub Foo(a, b, c, d)`
（普通用户方法，**带逗号实参表**）⇒ **编译成功** ⇒ 说明真 VB6 拒的是**保留字**本身，
不是「逗号实参表」这个形状 ⇒ **本仓按名字判红不会误伤合法 VB6 代码**。

## 五、C3 ↔ VB6 逐格对照（同一段探针代码，两边各跑一遍）

| 场景 | 真 VB6 6.00.9782 | C3（dev） | 判定 |
|---|---|---|---|
| 四枚的**型别** | 全 **Single**（VT=4） | 全 **Single** | 一致 ✓（b735 主张） |
| 不调 `Scale`（基线） | 0 / 0 / 3195 / 1500 | 0 / 0 / 3195 / 1500 | 一致 ✓ |
| `Scale (10,20)-(100,100)` | 10 / 20 / 90 / 80 | 10 / 20 / 90 / 80 | 一致 ✓ |
| `Scale (-10,-20)-(100,100)` | -10 / -20 / 110 / 120 | -10 / -20 / 110 / 120 | 一致 ✓ |
| **小数**原点 `(10.5,20.25)` | **10.5 / 20.25** | **10 / 20**（截断） | **分叉 ③** |
| `Me.Scale 10, 20, 100, 100` | **语法错误** | **语法错误**（b737 起） | **分叉 ① 已收口** |
| `Call Me.Scale(10,20,100,100)` | **复位**（参数被丢掉） | **复位**（b737 起） | **分叉 ② 已收口** |
| 四枚**写侧** | 各自可写（Err=0） | 两路都写不了（`MEMBER_MISS`） | 已知差 ⇒ 另立一刀 |

## 六、这轮量出来的**三条新分叉**（此前没人量过）

1. **分叉 ①（调用形式的语法）**：真 VB6 **不接受** `Me.Scale 10, 20, 100, 100`
   （编译期语法错误），C3 接受且行为与 VB6 的点对点写法一致
   ⇒ **C3 的解析比 VB6 宽松**（**但只在这两种写法上** —— 补测：C3 与 VB6 **一致**地拒绝 `Me.Scale (10, 20), (100, 100)`）⇒ 本仓夹具里那个写法**真 VB6 编译不过**
   （b735 夹具 `tests/b735_scale_pos/Form1.frm` 就是这一种）⇒ **另立一刀**。
   ⇒ **b737 已收口**（第三十六刀）：逗号实参表**两处建调用点**都判编译期语法错误，
   另补两处形态（空括号零实参形、Call 位的点对点形）；真 VB6 侧读数见 §四 / §九。
2. **分叉 ②（`Call` 形式的行为）**：真 VB6 里 `Call Me.Scale(10,20,100,100)`
   **能编译但把四个参数丢掉** ⇒ 等价于**复位**（坐标系回到默认 0/0/3195/1500，
   **不是**「什么也不做」—— 两者读数恰好一样，当初才被记成「静默无效」）；
   C3 里它**照参数设** ⇒ **与 VB6 方向相反** ⇒ **另立一刀**。
   ⇒ **b737 已收口**（第三十六刀）：发码侧照 VB6 **复位**。
3. **分叉 ③（值精度）**：真 VB6 的 `ScaleLeft` / `ScaleTop` **保留小数**
   （`10.5` / `20.25` / `12.75` 都能读回来）；本仓那处截断（`(int32_t)uLeft` /
   `(int32_t)uTop`）把它变成 `10` / `20` ⇒ **型别对齐了，精度还没对齐**
   ⇒ **另立一刀**（b735 只改型别、不改精度，这一条是它**刻意**留下的边界）。

## 七、对既有三刀的影响

- b733 §五 / b734 §五 / b735 §五 / b735 §九 里那四处 **「二手口径 ⇒ 待一手核实」**
  ⇒ 全部换成**一手读数**（本文第三、四节）。
- b733 §五 / b735 §五 里 **「坐标系是四个数一整套」** 这个**理由** ⇒ 订正：
  VB6 里四枚**互相独立**；本仓写不了它们的真实理由是
  **「RTL 对这四枚只有读出口（唯一那个写入口是 `Scale` 方法）」**，
  **不是**「它们必须一整套设」。
- b735 §九 的**「分数精度」**那条挂账 ⇒ 从「可以带小数（推断）」升级为
  **一手实测**（VB6 `10.5` vs 本仓 `10`）。
- b733 / b734 / b735 三刀**改出口型别**这件事的前提（VB6 里是 Single）⇒ **一手坐实**。

## 八、复现清单（人工跑）

1. 把第二节的两个探针各存成一个工程（`.vbp` + `.frm`，**纯 CRLF**）；
2. `VB6.EXE /make <proj>.vbp /out <build.log>`；
3. 跑同目录的 `<Name>.exe`；
4. 读探针写出来的那个 `.txt`；
5. 要复现 §九 的矩阵，把 `.temp/b737/vb6probe/battery*.ps1` 里的变体各存成一个工程
   （**注意 §九 表里那三支探针自身的坑**：`.vbp` 的形状、`.bas` 的 `Attribute VB_Name`、
   PowerShell 形参必须写 `[string[]]`）。

## 九、第三十六刀 b737 的实测矩阵（14 支探针）与本刀**挂账**

**14 支探针**（源码在 `.temp/b737/vb6probe/battery*.ps1`，不入库；
每支一个变体，`.vbp` + `.frm` **纯 CRLF**，读数一律 `Print #` 写文件）：

| 探针 | 变体 | 关键读数 |
|---|---|---|
| battery / battery2 | 12 变体 + 6 变体 | 逗号实参表全族、零实参族、点对点族、`Call` 族的**效果**读数 |
| battery3 / battery4 | 行号平移 + 最小复现 | 错误**行号**随语句平移（⇒ 真的是被解析器拒，不是别的） |
| battery5 / battery6 / battery7 | 探针**自身**有缺陷 | ① `.vbp` 写 `Module=Form1; Form1.frm` ⇒ 真 VB6 报「无效外部过程」；② 形参写 `[string]$basBody` ⇒ PowerShell 把数组**压成一行** ⇒ 全变体假失败；③ `.bas` 首行缺 `Attribute VB_Name` ⇒ 整文件解析坏 |
| battery8 | 7 变体 | 表达式位 / 语句位 / Call 位的**接受矩阵** |
| battery9 / battery10 | 形状矩阵 | `.bas` 必须带 `Attribute VB_Name`；`.vbp` 必须 `Form=Form1.frm` + `Module=Mod1; Mod1.bas` |
| battery11 | 6 变体 | **`Scale` 是保留字**（`Public Sub Scale` ⇒ 「缺少: 标识符」；对照组 `Public Sub Foo(a,b,c,d)` **编译成功**） |
| battery12 / battery13 | 4 + 4 变体 | `Call` 参数位嵌套、`Call` 无括号 / 带空格 / 带括号三种形态 |
| **battery14** | 6 变体 | `Call Me.Scale (10,20,100,100)` 的**效果**（**复位**）、`Call Me.Scale()` 与 `Me.Scale ()`（**语法错误**）、`v = Me.Scale`（**必选参数**）、点对点形在表达式位 / Call 位（**语法错误**） |

**本刀**（b737）**挂账**（三处，都是「C3 比 VB6 宽松」，要收需要「值上下文」判据，
本仓的 parser 没有 ⇒ 另立一刀）：

| 形状 | 真 VB6 | 本仓现状 |
|---|---|---|
| `v = Me.Scale (10, 20)-(100, 100)`（点对点形在表达式位） | 编译期语法错误 | 仍收 |
| `v = Me.Scale`（裸写在表达式位） | 编译期错误（必选参数） | 仍收 |
| `Call Me.Scale` / `Call Me.Scale()`（Call 位零实参） | 编译期错误（必选参数） | 仍收 |

**注**：第三条是 **`Call` 语句**的一般规则（VB6 里 `Call` 必须带实参表），
不是 `Scale` 专属 ⇒ 它与前两条不同族。

本文所有读数都是这么来的；探针源文件在 `.temp/b737/vb6probe/`（**不入库**，
按本仓惯例 `.temp/` 在 `.gitignore` 里），本文已把关键源码**抄全**，可照抄复现。

---

## 十、第三十八刀 b739 一手对读 —— 写侧 ground truth + 分叉③（小数精度）现状复核

> harness 与 §八 同源，代码逐字相同，两侧各跑一遍：
> VB6 侧 `.temp/b739/vbprobe.ps1`（`VB6.EXE /make … /out build.log`，GBK 936 读日志）；
> C3 侧 `.temp/b739/c3probe.ps1`（现有 `C3.exe`，`scripts/c3_build.ps1`，跑 `<Name>.exe` 读 `Print #` 文本）。

- **VB6 `w1_write_each`**（先 `Me.ScaleMode = 3`，再逐枚写、逐枚读回）：
  `SL=12.75 ; ST=-3.5 ; SW=200.25 ; SH=100.5`
  ⇒ 一手坐实：四枚属性 **各自可写、互相独立、保留小数**（§六 那句「写侧另立一刀」的 VB6 侧读数，以前是二手推断）。
- **VB6 `dec_method`**（`Me.Scale (10.5, 20.25)-(110.75, 120.5)`）：
  `SL=10.5 ; ST=20.25 ; SW=100.25 ; SH=100.25`（`SW=110.75-10.5`、`SH=120.5-20.25`）。
- **C3 `dec_method`（同段代码）**：`SL=10.5 ; ST=20.25 ; SW=100.25 ; SH=100.25`
  ⇒ **与真 VB6 逐字一致**。**订正**：§五 L242 / §六 分叉③ 那条「`Scale` 小数被 C3 截断（10/20）」**已陈旧** —— b736 起本仓**已保留小数**，此格现判「一致 ✓」（本文按 b739 一手实测订正；§六 分叉③ 视作**已收口**）。
- **C3 `w1_write_each`（写侧）**：**编译失败** —— 发码 `Form1.c` 把 `Me.ScaleLeft = 12.75` 发成
  `vb6_GetScaleLeft(vb6_hwnd_Form1) = 12.75;`（给函数返回值赋值），报
  `error C2106: '=': left operand must be l-value`（ScaleLeft/ScaleTop/ScaleWidth/ScaleHeight 各一条）。
  ⇒ 写侧缺的是**「`vb6_SetScale*` setter + cgen 把宿主模型属性写路由到 setter 调用」**，
  而**「给 getter 返回值赋值」的发码本身就是 bug**（不只是 Scale，任何被当成 read-only getter 又允许写目标的宿主成员都会 C2106）。
  这是**改发码形状**的活 ⇒ 触发形状门（emit-manifest）登记、须走 CI 23/23 + PD 冒烟 ⇒ **另立一刀 b740**（**不要当纯 RTL 顺手做**，那是 b730 的坑）。

---

## 十一、第三十九刀 b740 —— Scale 属性**写侧**的 VB6 分档一手矩阵（**推翻** b733「运行时只读」）

> b733 在 `uc_hostmodel_setprop.inc` 留了一条**刻意决定**：「ScaleLeft / ScaleTop 在 VB6 里**运行时只读**，
> 故宿主模型写侧**刻意不接**」。本刀用真 VB6 6.00.9782 **分四档实测**这一说法。
> harness 同 §八 / §十；探针 `.temp/b740/`（不入库）。每支同一段：
> `On Error Resume Next` 后 `Me.ScaleLeft = 5.05`、`Me.ScaleWidth = 77.75`，各读回并打 `Err.Number`。

| 前置（写入之前） | VB6 `/make` | `Me.ScaleLeft` 读回 | `Me.ScaleWidth` 读回 |
|---|---|---|---|
| 默认（不设 ScaleMode，form 缺省 Twips） | 编译过、run=0 | `err=0 read=5.05` | `err=0 read=77.75` |
| `Me.ScaleMode = 1`（Twips） | 过 | `err=0 read=5.05` | `err=0 read=77.75` |
| `Me.ScaleMode = 3`（vbUser） | 过 | `err=0 read=5.05` | `err=0 read=77.75` |
| 先 `Me.Scale (10,20)-(100,100)` 再写 | 过 | `err=0 read=5.05` | `err=0 read=77.75` |

**结论（一手）**：真 VB6 里 **ScaleLeft / ScaleTop / ScaleWidth / ScaleHeight 四枚属性是 read/write、保留小数、互独立，且与 ScaleMode 无关**（默认 / Twips / vbUser / Scale 之后再写，四种全接受、全读回原值）。

- ⇒ **b733「ScaleLeft/ScaleTop 运行时只读」这一前提被推翻**（那是未经验证的假设）。写侧在 VB6 里**确实可写**，而本仓 C3 一律 `error C2106`（见 §十）⇒ **写侧是真缺口**，不是「VB6 也不给写所以本仓不该写」。
- b733 那句「**接错比没接更糟**」的告诫**仍成立** ⇒ 补 setter 时**必须与读侧同一权威**（读-改-写 `vb6_UserScaleOf` 那套四元，不得凭空造一个能读回的数）。
- 据此，§五 L245 / §六「写侧另立一刀」正式落定为 **b741 实现刀**（RTL setter + `getControlPropWriteFn` Form 臂 + `uc_hostmodel_setprop.inc` 晚绑定臂 + 夹具 + emit-manifest 登记），且本刀已一手核实 **PD / vbman 无 Scale 属性写** ⇒ 属**纯增量**、存量发码逐字不变、PD 冒烟应逐字节相同。

---

> AI生成
