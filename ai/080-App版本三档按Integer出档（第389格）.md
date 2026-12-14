# 第389格：`App.Major/Minor/Revision` 按 Integer、`hInstance` 按 LongPtr 出档

## 撞见

第388格补 `App.PrevInstance` 的类型时，同一张 `App` 成员类型表还漏着版本三档：它们折成
`vb6_App_Major()` 等调用，`inferExprType` 答不出档，拼串/`TypeName` 就按 `int32_t` 装箱。

探针 `.temp\q389`（真机 VB6Mini `/run` 写盘）：

```
A=Integer   B=Integer   C=Integer   D=Long      ← TypeName(Major/Minor/Revision/hInstance)
E=2         F=2         G= 5         H=8       ← 拼串 / 落 Integer / 直递 Print / +1
```

C3 修前：`A/B/C` 答 `Long`（D 已是 Long），其余文本相同。

## 修法

`cgen_util_type.cpp` 的 `App` 成员表（第387/388格同一处）：

- `major` / `minor` / `revision` → `Vb6Type::Integer`；
- `hinstance` / `hinstancehnd` → **`Vb6Type::LongPtr`**（不是 Long）。

`hInstance` 那一档第一版写成了 `Long`（按 VB6 的声明），用户当场纠正：**C3 同时出
x86/x64，句柄/指针在 x64 上是 64 位，按 Long 截断会丢高 32 位**；VB6 的 `Long` 是它只有
32 位的历史，C3 的兼容是语义兼容、不是位宽自残。已记入长期记忆（`MEMORY.md`：指针/句柄档
一律 `LongPtr`）。

连带：这类值的 `TypeName` 会随架构变，夹具不钉 `TypeName(hInstance)`，改钉
`(App.hInstance <> 0)`。

## 读数

- 探针 `.temp\q389`：C3 x64 与真机逐字相同（版本三档 = Integer、E=2、F=2、H=8）。
- 新夹具 `tests/b632_app_version_type/`（`MajorVer=2 MinorVer=5 RevisionVer=7`）：
  `B632A=Integer / B632B=Integer / B632C=Integer / B632D=True / B632E=2 / B632F=2 /
  B632G=[5] / B632H=8 / B632-DONE`。真机读数由写盘孪生体（`.temp\b632ref`）取得，九行逐字相同；
  C3 x64 与 x86 也逐字相同（`D` 是架构无关的非零判据，不是 `TypeName`）。
- **第一次跑 CI 红了，两只 vbp 分片同一条**：`b632_app_version_type`（x86/x64 各一格）。
  两类错都在夹具/登记面，不是产品：
  1. 夹具里那句「直递 Print」的改写没有真正落到文件（替换串不匹配，静默未改），于是针脚是
     `B632G=[5]` 而产物是 `B632G=5`（直递 Print 的数字排版本来就不带括号）；
  2. `B632D` 当时钉的是 `TypeName(hInstance)=Long`，而按用户口径应改 `LongPtr`，
     `TypeName` 随架构变 ⇒ 夹具改钉 `(App.hInstance <> 0)`。
  两条都改在夹具这一侧，产品侧只改「`hinstance` → `LongPtr`」一行。
- 形状门：本刀只改类型表 ⇒ 用到 `App.Major` 的存量语料（Photodemon 的 `VB_Hacks.bas`、
  VBFlexGridDemo 的 `Common.bas`）发码形状随之更新，逐行看过（由 `int32` 装箱改为 Integer
  档）后随本刀登记。
- 夹具 census：481 个 / 入册 472 / 挂账 9 / 两头不靠 0；`check_manifest_coverage`
  `inputs=1172 registered=1172 sets equal`。

## 顺带记下（未开刀）

- **`Print #` 的直递数字排版已经与真机逐字相同（本格复查）。** 探针 `.temp\q390` 用 15 行
  覆盖 Integer/Long/Double/Boolean/String/Variant/Empty/字面量/负数/多分量，真机与 C3
  完全相同：正数前后各一空格（`[A 5 ]`）、负数只补尾空格（`[H-3 ]`）、Boolean 无空格
  （`[DTrue]`）、Empty 不出字、多个数字之间双空格（`[M 3  4 ]`）。
- **仍然没读数的是 `Debug.Print` 的数字排版。** 第387~389 格夹具里的 `Debug.Print ...; 5`
  给的是 `5` 而不是 ` 5 `；真机那一侧只能用 `Print #` 写盘取证（VB6Mini 的 Immediate 窗口
  拿不到文——试过 EnumChildWindows + WM_GETTEXT，IDE 处于设计态、输出不落可读控件）。
  没有真机读数就不动它：夹具一律用拼串取值（`"[" & x & "]"`），避开这一档。
- **`hInstance` 的真实值在 x64 上仍是截断到 `VT_I4`**（第387格在册）：档位现在是 `LongPtr`，
  但 `vb6_App_hInstance()` 交给 Variant/COM 时是 `intptr_t`；若经晚绑定把它装箱成 `VT_I4`，
  高位仍会丢。今天没有语料把它当句柄传给 API；真要用时走 `LongPtr` 档即可，不需要新折法。