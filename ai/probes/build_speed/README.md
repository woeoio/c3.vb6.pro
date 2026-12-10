# build_speed 性能探针笔记 —— cl+link 阶段固定开销定位（RTL "rest" 批无 PCH）

测量于 dev `47604931`，C3.exe 自带 `C3_TIMING=1` 阶段计时 + `TIMING link`(=cl+link 合段)。

## 现象
- 极小工程 `b675_event_handler_case`(4 模块)：
  - 经 `c3_build.ps1`（父环境 x64，arch x64）：总 wall ≈ **4s**，`TIMING link ≈ 2.4s`。
  - 干净 x86 环境（vcvarsall x86，`VSCMD_ARG_TGT_ARCH=x86` 匹配 ⇒ **不触发 vcvars 再捕获**）连编 3 次：`TIMING link = 34.6s / 27.4s / 27.1s`。
- ⇒ **x86 编一个 4 模块工程要 ~27s cl+link**，且不随重复构建下降（objcache 没兜住这条）。

## 已排除（别在这些上白费劲）
- **vcvars 重复捕获**：`buildVcvarsPrefix`（`msvc_driver_discovery.cpp:202`）**T30-C 已修**——每进程每架构只捕获一次、注入本进程 env，后续短路（L203 注释：旧"每次 call vcvarsall"实测 1.3~5s/遍已消除）。上面 x86 测试里父 env 已 x86 ⇒ 走 L213 早退，无捕获。所以 27s **不是** vcvars。
- **RTL 每次全重编**：objcache 存在（`%LOCALAPPDATA%\C3\objcache`，内容寻址，2GiB 上限，`msvc_driver_incremental.cpp`）。

## 定位到的真瓶颈（高置信）
`src/backend/msvc_driver.cpp` PCH 分路：
- L709 建 PCH（每组 `/Yc`）、L730 各组编译（`/FI + /Yu`，**有 PCH**）——这些是**窗体模块**。
- **L754「编其余 TU（RTL + driver 自产 .c）」——`/c /Fo`，明确 WITHOUT `/Yu`/`/FI`（L754 标题即"不用 PCH"）**。84+ 枚 RTL `.c` 每枚都重新解析 `windows.h`+RTL 头（巨型），`/MP` 并行也扛不住 → 这是 27s 的主因。
- 且重复构建不降 ⇒ **这条无-PCH 的 rest 批似乎没走 objcache 命中**（需确认 objcache key 是否覆盖 rest 批 / x86 obj）。

## 建议的正解（专门一刀，谨慎 + 全回归验证）
1. 先**精确插桩**：分别在 L711(PCH建库)/L735(组编译)/L761(rest)/L824(link) 用 `c3PhaseMark` 打点（现统一走 `executeCommand` 不好归因；上一版在 `executeCommand` 按 token 猜标签不可靠——见"Windows/set"误标）。定死 27s 里 rest-cl vs 组-cl vs link 各占。
2. 候选优化（按预期收益）：
   a. **给 RTL rest 批也上 PCH**：为 RTL 头做一个 `/Yc` PCH，rest 批 `/Yu` 复用 → 84 枚 .c 不必各解析 SDK 头。这是最大潜在项。**但 PCH 与 RTL 头一致性/正确性敏感**，须逐 TU 验证发码不变（`--emit-c` 逐字比对 + `check_rtl_embedded`）。
   b. **确认 objcache 覆盖 rest 批**：若 rest 批 .obj 没进 store，接上（让重复构建命中）。
   c. 若 x86 明显比 x64 慢：查是否 x86 命中同一 store、有无 arch 维度 key 缺失导致每 arch 各冷编。
3. 每步：`C3_TIMING` 前后对比 + 产物 exe/.c 逐字一致（纯提速不改结果）+ CI 全绿（gui continue-on-error，红先看总结论/重跑——b757 教训）。

## 一句话
编译慢的主因是 **RTL 那批 .c 不走 PCH、疑似也不走 objcache，每 arch 每进程冷编 ~27s**。优化点明确（RTL PCH / objcache 覆盖），但都在脆弱的增量/PCH 机器上，须专刀 + 严格"产物不变"回归，勿盲改。
