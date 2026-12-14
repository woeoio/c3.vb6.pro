# VBMAN 矩阵排除上游不可编译的 HttpServer\bs（第415格）

## 结论

`demos/HttpServer/bs/bs.vbp` 不是 C3 的缺口，是**上游工程本身不可编译**：VB6 IDE 真机同样报
「变量未定义」。从 `tests/vbman_demo_baseline.json` 的 `knownFailures` 移到 `exclude`，
不再参与 VBMAN 链路验证；`scripts/run_vbman_demo_matrix.ps1` 支持 `exclude` 清单，
分片与汇总两侧同口径跳过。

## 真机读数

VB6Mini `/make bs.vbp /out build.out`（VBMANLIB 已按仓库 `_bin\DLL\VBMAN.dll` 注册）：

```
文件 '...\Form1.frm' 中的行 12: 变量未定义
'bs.exe' 编译失败。
```

第 12 行是代码区第 12 行，即 `If Not DB.Init(...)`。`DB` 由 `Insts.bas` 声明，
而 `Insts.bas` 并未写进 `bs.vbp` 的 `Module=` 列表（只有 `Config.bas`）。

## 上游源级缺陷（C3 与 VB6 同报）

1. `Insts.bas` 在目录里但没进工程：
   - `Form1.frm:45/46/49` 裸 `DB`；`bAuth.cls:32` `Insts.DB`；
   - `bAuth.cls:41/66/67`、`mAuth.cls:43/50` 的 `Config.TokenCache`，`TokenCache` 实际声明在
     `Insts.bas`，`Config.bas` 只有 `SERVER_PORT`。
2. `cDB.cls:91` `salt` 在 `Option Explicit` 下未声明（`SeedData` 内，`GenerateSalt()` 才存在）。
3. `SHA256`（`bAuth.cls:102`、`cDB.cls:214`）是旧版 VBMANLIB 的枚举名；仓库随附的
   `_bin\DLL\VBMAN.dll`（e1.1）只有 `HASH_ALG_SHA256`。
4. `bUsers.cls:33` `VBMANLIB.InstJson` 是标准模块 `Tools.bas` 的模块级变量，类型库里不导出
   （`_bin` 的 typelib 里 0 个 TKIND_MODULE），只有「工程引用源码」时 VB6 才看得见。

因此即使补齐 1–2，仍要按新版 API 重写 3–4 才能编译，属于上游 demo 过期，不在 C3 侧修。

## 改动

- `scripts/run_vbman_demo_matrix.ps1`
  - 读 `baseline.exclude`，按相对 `DemoRoot` 的路径（正/反斜杠归一）在**分片之前**过滤，
    保证各分片取模的清单一致；
  - 汇总摘要多一行「已排除（不参与验证）」；
  - `staleBaseline` 判定跳过 `exclude` 条目（排除项不算「基线过期」）。
- `tests/vbman_demo_baseline.json`
  - `knownFailures` 清空，新增 `exclude: ["demos/HttpServer/bs/bs.vbp"]`，`_comment` 记录本格原因。

## 本机验证

- 迷你树 `.temp\k415t`：`demos/HttpServer/bs/bs.vbp`（故意不可编译）+ `demos/ok/Ok.vbp`，
  `-DemoRoot` 指到树根：输出 `排除 1/2 ...`，只编译 `demos\ok\Ok.vbp`，`通过 1/1`，`exit=0`。
- 汇总模式 `-AggregateFrom` 读同一份 shard JSON：`汇总 1 份分片 -> 1 个工程`，`exit=0`。
- 真矩阵由 CI 跑（48 工程 / 4 片）。

## 判据

排除只对「上游工程本身不可编译、且已用 VB6 真机确认」的工程使用；C3 侧能修的仍按基线逐格修，
不因排除而放宽。