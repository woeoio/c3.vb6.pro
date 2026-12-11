# RTL 预编 obj 内嵌 —— 实施蓝图（b759 专刀，待实现）
> **SUPERSEDED / 未开工 (2026-12-11): 见同目录 README 顶部状态块。** 提速主力已由 ai/030 T30-A(objcache)+CI 缓存发货(GA -37%),
> PD 全量 32× 见 ai/C3_PD_BUILD_PERF_HANDOFF.md。本蓝图 = ai/030 §6 **T30-D**, 撞 ai/024 永久边界、需单独拍, 尚未获授权,
> 故 **未接 CMake/driver**。build_rtl_libs.ps1 仍 additive(编 95 obj 但无人调)。T30-E(auto-typelib)实测 ~0, 未做。**下一步: 关线或另择, 见 handoff 第五十八刀。**


目标：冷构建不再现编 96 枚 RTL .c（实测 `cl:rest 30s`），改为链接**随 C3.exe 内嵌的预编 RTL .lib**。warm 已由 objcache 到 ~2s，本刀专治冷路径。

## RTL 源清单（= rest 批里可整体前编的固定部分）
`src/driver/driver_link.cpp:30 addFormsSources()` 显式列（约 96 枚）：
- vb6forms*.c、ax_*.c、uc_*.c、vb6rtl*.c、vb6com*.c、vb6_di_*_stubs.c、vb6comserver*.c。
- 这些都随 `c3rtl.rc`（176 RCDATA，含 .c 与 .h）内嵌、`driver_compile.cpp:872 unpack-rtl` 解到 `rtlDir`、再 push 进 `sourceFiles`。

## 要改的四处
1. **C3.exe 构建期预编 RTL → per-arch .lib**
   - 新增 CMake 步骤（或 `scripts/build_rtl_libs.ps1`，纳入 c3build）：对上面清单跑 `cl /c <flags> *.c` + `lib /OUT:c3rtl_<arch>.lib *.obj`，**x86 与 x64 各一份**。
   - flags 必须与项目 rest 批逐字一致：`/Od /std:c11 /DUNICODE /D_UNICODE /utf-8 /D_CRT_SECURE_NO_WARNINGS /W3 /D_WIN32_IE=0x0600 /Gy` + runtime：x86 `/MT`（`C3_DEBUG_CRT` 时 `/MTd /D_DEBUG`）、`/I<rtl 头目录>`。
   - 产物 `c3rtl_x86.lib` / `c3rtl_x64.lib` / `c3rtl_x86d.lib`(debug-CRT 变体) 作 RCDATA 加进 `c3rtl.rc`（或旁置资源 id）。
2. **driver：命中时链接预编 lib、不再现编 RTL .c**
   - `addFormsSources` 改为：若存在匹配 arch+CRT 的内嵌 RTL lib → 抽出到 objDir → `msvcOpts.extraLibs/lib 输入` 加上它，且**不再** push RTL .c 到 sourceFiles（只保留 driver 自产 .c 进 rest）。
   - 仍要 unpack RTL **.h**（driver/user .c 依赖）；只省 .c 编译。
   - 无匹配 lib（如罕见 CRT 组合）→ 回退现有"现编 RTL .c"路（保证不破）。
3. **版本一致性**：RTL .c 源哈希必须与内嵌 .lib 对应的源一致，否则 lib 过期。
   - 扩 `check_rtl_embedded.ps1`：除现有"磁盘 RTL .c == C3.exe 内嵌 .c"外，加"c3rtl_<arch>.lib 内对象 == 用当前 RTL 源在 CI flag 下重编的 obj"（或至少记录 lib 内嵌的 RTL 源哈希，构建时校验）。
4. **链接序/符号**：预编 RTL lib 与 `vb6rtl_bcl.lib`、driver .c obj、用户 .obj 的先后与去重（`/DEFAULTLIB` 或显式列 .lib，避免 LNK2005 重复/LNK2019 缺符号）。

## 正确性门（必须全过才落）
- **产物逐字不变**：选代表性工程（含 PD、ComCtls、ucSegmented、一个 DLL/OCX、一个用 debug-CRT 的）在 x86+x64 上，比对"本改法产出的 .c/.obj/最终 exe" 与现路**逐字节一致**（`--emit-c` 比对 + `certutil -hashfile` 对 exe）。任何差异 = PCH/flag/链接序 不一致，停。
- **冷建计时**：`C3_TIMING` 前后对 `cl:rest`（应从 ~30s → 秒级）。
- 全 `check_*` 门 + CI 23/23（gui continue-on-error，红先看总结论/重跑，b757 教训）。

## 风险与分步
- 最大风险：flag/链接序 差异导致产物不同 → 用"逐字比对"当硬闸，先在一两个小工程验证再推广。
- 分步 PR：①先加 CMake 预编 + 内嵌 lib（不改 driver，仅证明 lib 与现编 obj 逐字同）→ ②driver 条件链接（小工程验证产物一致）→ ③扩 check_rtl_embedded → ④全量 + CI + PD/ComCtls 回归。
- 每步都可回退（driver 无匹配 lib 即回退现编），不破坏现有正确性。

## 现状（本会话）
已核查：RTL-PCH 死路（异构 include）；本 embed-lib 方案是唯一大收益项。上面是可直接开工的蓝图。**尚未动手改代码**（此改动正确性底线极高，宜在专注、可充分回归的环境落地，勿仓促半成）。


## PR① 工具实测(2026-12-10)
- `build_rtl_libs.ps1` 已跑通: x64 下把 95 枚 RTL .c 编成 c3rtl_x64.lib(3.9MB), exit 0。
- 两个必须照做的点(踩过): ① cl/lib 经 **@rsp**(UTF-8 BOM)传参——直接 splat 带引号路径会触发 C2025? 实为 D9024「无法识别文件类型」; ② `-RtlDir` 必须是 **unpack-rtl 的真实布局**(.c + .h + **全部 .inc**, 因 uc_host.c 等 include 裸名 .inc)。真接 CMake 时直接喂 unpack 出的 rtlDir 即可。
- 下一步(PR① 收尾/PR②): 把该 lib 的 obj 与真实构建 rest 批的 obj **逐字节比对**(证 flag 一致) → 再接 CMake 预编+内嵌 + driver 条件链接 + 扩 check_rtl_embedded + 全量/CI/PD/ComCtls 验产物逐字不变。


## PR① 静态字节对齐审计(2026-12-11) — 结论: obj 级成立
逐 token 比对 compileFlagsFor(isRtl=true)(msvc_driver_incremental.cpp:167-192) 与 build_rtl_libs.ps1: /I 引号内 rtlDir、/Od、/std:c11、/DUNICODE、/D_UNICODE、/utf-8、/D_CRT_SECURE_NO_WARNINGS、/D_CRT_NONSTDC_NO_WARNINGS、/W3、C3_V6_VERSION_DEFS=/D_WIN32_IE=0x0600(hpp:25)、/Gy、x86=/MT(或 C3_DEBUG_CRT 时 /MTd /D_DEBUG)、x64 无附加 — **完全一致**且同序。
关键: isRtl 分支**不产出 /Zi 也不产出 /Z7**(调试信息只在 else 分支的 o.debugInfo 下加)⇒ obj 不含源路径/调试流 ⇒ obj 与绝对路径无关(印证 objcache key 只用 flags|toolset|srcHash|deps|stem 而**不含路径**)。故同 toolchain+同头文件时, cl 确定性 ⇒ RTL obj **逐字节一致**, 无需真跑全量构建即在构造层证明。
残留风险(唯一, 属 PR②): 链接层 —— 用 c3rtl_<arch>.lib + /OPT:REF/ICF 链出的最终 exe, 与现路 rest .obj 直链是否逐字一致(archive 成员拉取规则/COMDAT 折叠顺序)。此项必须在全量构建/CI runner 上经验证 exe 逐字相同后才可接线进构建管线。

## PR1 实测纠偏(2026-12-11) — 两条硬结论
1. 已提交脚本其实是坏的: b762 的 ASCII 重写丢了括号。PowerShell 里 @(...) 内逗号优先级高于 +, 于是 /Fo 那条被拆成三段、.rsp 里分行 -> cl 拿到空 /Fo -> 0 obj -> lib LNK1181。已改为先构 incFlag / foLine / srcLine 变量再入数组。修后 powershell 5.1 直跑 x64: 95 obj、两份 lib 均成, check_ps51_joinpath 绿, 两头 ParseFile=0。教训: 别信"上次跑过", E1 抓到的正是这个。
2. obj 逐字节可复现 = 伪目标: 同一命令跑两次, 差异只在 COFF 头 offset 4..7 的 TimeDateStamp(及极小非复现区); 换 /Fo 目录并加 /Brepro 仍差约 13 字节、大小相同 -> 是元数据(时间戳/小哈希), 非内嵌路径。故 exe 逐字节一致这条硬闸既达不到, 也非本仓真实不变量。现路 objcache 本就按 flags|toolset|srcHash|deps|stem (不含路径/时间) 跨会话复用 obj —— 服务预编 obj 与之同类。

## 据此修正 PR2 的正确性闸
- 成功标准从 exe 逐字节相同 改为 行为等价: 全 check_* 门 + CI 23/23 + emit-manifest 形状(首轮不红) + PD smoke + ComCtls 全绿(与前数十刀同一闸)。
- 内嵌容器存 obj 原始字节即可(zip/lib 皆可, 取出即原样); 链接期把取出的 obj 放进当前 rest 批原本喂链接器的同一 obj 输入位(addFormsSources 走 opts.sourceFiles -> 松散 obj), 命中则不再把 RTL .c push 进 sourceFiles; 无匹配回退现编。
- 计时验收: 冷建 cl:rest 应从 ~30s -> 秒级(C3_TIMING)。
