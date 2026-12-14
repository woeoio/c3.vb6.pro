# 058 Font.Weight 写回被 Bold 遮住，Weight/Charset 交 Integer（第 366–367 格）

## 一、第 366 格：先量，再判 —— 那个「≈210 B/轮」的假设作废了

上一格留下的待办里有一条：「`Font.Name` / `Font.Bold` 走 `Debug.Print` 仍会现造代理，≈210 B/轮」。
本格先量这两条读法的峰值（20,000 轮，每轮 `Load Form2 / 读 / Unload Form2`，10 ms 采 `WorkingSet64`）：

| 读法 | 峰值 |
|---|---|
| `Debug.Print Form2.Label1.Font.Name` | **15,212 KB** |
| `Debug.Print Form2.Label1.Font.Bold` | **14,832 KB** |
| 基线（不做字体读） | 14,304 KB |

两条都在基线附近，**不再随轮数增长**。原因是第 363 格已经收掉了真正的漏：每轮建控件都会造一张 HFONT，
窗口销毁时从不删，GDI 句柄顶到进程上限 10,000 之后 `CreateFontIndirectW` 失败、退回系统字体 ——
当时看到的「内存慢慢涨」是这条链的伴生现象，不是代理结构本身。

结论：代理仍然会现造，但每次都在登记表容量内被回收，**不值得再为它改一处判定逻辑**。
这条待办按「实测推翻」结案，不再作为缺陷挂着。

## 二、第 367 格：`Font.Weight = 400` 写不回去

探针 `.temp/probe_fontwc`（单个 Label，读写都走 `Font.Weight` / `Font.Charset`），修前：

```
w0=400  cs0=1
tnw=Long  tncs=Long
Label1.Font.Weight = 700
w1=700  bold=True
Label1.Font.Charset = 134
cs1=134
Label1.Font.Weight = 400
w2=700        ← 应该是 400
```

### 根因

组 LOGFONT 的那一档口径是：

```c
lf->lfWeight = (f && f->Bold) ? 700 : ((f && f->Weight) ? f->Weight : 400);
```

`Bold` 在前。写 `Weight = 700` 之后窗口的 `lfWeight` 变成 700，下一次读的 `vb6_UC_FontSyncFromOwner`
把 `f->Bold` 刷成 1；再写 `Weight = 400` 时，这一行仍然先看 `Bold`（=1），于是**又发了一次 700**。
读回来自然还是 700。VB6 里这两个属性是同一个 `lfWeight` 的两面：写 Weight 就是写 lfWeight，
Bold 只是 `>= 700` 的读数。

### 修

`vb6_UC_FontCommit` 的 Weight/Charset 档，在整块发窗口**之前**先把两格对齐：

```c
if (_wcsicmp(name, L"Weight") == 0)      f->Bold = (f->Weight >= 700) ? -1 : 0;
else if (_wcsicmp(name, L"Bold") == 0)  f->Weight = f->Bold ? 700 : 400;
vb6_UC_ApplyFontToWindow(hwnd, f);
```

### 顺带：`TypeName` 交错了类型

`Weight` / `Charset` 在 `vb6_UC_FontField` 里是 `kind = 3`（int32 存储），读口落到 `default: VT_I4`，
于是 `TypeName` 答 `Long`。VB6 的 `IFont.Weight` / `IFont.Charset` 都是 **Short**，答道 `Integer`。
存储不动（八档结构体那格仍是 int32），只把交出档改成 `VT_I2`：

```c
default:
    if (propName && (_wcsicmp(propName, L"Weight") == 0 || _wcsicmp(propName, L"Charset") == 0)) {
        res->vt = VT_I2;  res->iVal = (int16_t)*(int32_t*)fp;
    } else { res->vt = VT_I4;  res->lVal = *(int32_t*)fp; }
```

## 三、验收（修后同探针）

```
w0=400  cs0=1
tnw=Integer  tncs=Integer
w1=700  bold=True
cs1=134
w2=400  bold2=False  w2b=400
```

四条都落在 VB6 的口径上：`Integer`、700 抬 Bold、Charset 落到窗口、400 能把 Bold 一起压回去。

## 四、门禁

- `ucslider_px`：`A1.bg=0.899 A2.knobPngBlue=1135 B.slider4PureBlack=0 D.dragGreen=1781->1781` **PASS**
- `check_com_latebind_guard.ps1` **PASS**
- GA `47029929449`（`a135e23e`，push 自动触发）**23/23 success**

## 五、仍未结

- `IIf` 的条件实参是**对象**（不是标量/属性链）时的口径未验。
- `Font` 代理在 `Debug.Print` 路径上仍会现造（本格实测不涨，暂不处理）。