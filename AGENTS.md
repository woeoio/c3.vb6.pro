# Project instructions

## 修复工作流（每刀必守）

一次修复 (fix) 从开刀到收线**必须**依次走完全程，任一步缺失即视为修复未完成：

1. **加测试文件 / 夹具**：每刀都要有能真复现 bad 形态的靶 (`tests/bNNN_*/` + `run_tests.ps1` 里的 `Test-CodegenNote` / `Test-Vbp` / `[STATIC]` 静态检任一)。A/B 实证：旧编译器复现 bad、新编译器通过。仅改码不锁 = 未完成。
2. **本地探针 / 夹具 / 小范围受影响测试先过**：throwaway stderr 探针定位机制、目标夹具 (`b7xx`) 全针绿、`rebless_emit_manifest.ps1` 只看分类无 hermetic 回归、PS 5.1 解析 / ASCII / `check_ps51_joinpath` 全绿、涉及的 `check_*_authority.ps1` 全绿。**不本地跑全量测试套件**（GA 已跑，重复浪费时间；见用户规则）。
 3. **推 GA 全量**：`fix(cgen): bNNN ...` 提交先推 `github/dev` 触发 GA (compile + run + syntax + emit-manifest 形状 + static gates 全跑)；纯 `ai/*.md` 文档提交带 `[skip ci]`。**⚠ 合入 dev 的非文档改动会自动触发 GA，无需再 `gh workflow run ci.yml --ref dev` 手动 dispatch（否则同一份代码白跑两遍）**；手动 dispatch 只用于纯文档提交后需强制验证、或重跑既有红门这类场景。（风险/架构刀走独立 `blade-NNN` 分支时，分支 push 不自动跑，那条验证 run 可 `--ref blade-NNN` dispatch；ff-merge 回 dev 后仍由 push 自动触发 dev GA，同样别再手动补一发。）
4. **bless**（如发码变）：CI 出了权威 `ci/emit-manifest` 分支工件后跑 `pwsh scripts/rebless_emit_manifest.ps1 -Bless`，从 CI 那份清单登记 hermetic 变更行，`bNNN bless: ...` 提交（**不**带 `[skip ci]`，让 bless 后 GA 复跑一次形状门确认）。
5. **GA 全绿后补账**：`ai/C3_FIX_HANDOFF.md` 追加"账 #NNN 第NNN刀"一行（沿用文件既有 CRLF/BOM 结构，字节级追加，绝不重写既有行），`docs(handoff): 补 账 #NNN 第NNN刀 ... [skip ci]` 提交推送。
6. **收线**：以上五步全部落地才算这一刀完成。任何"代码改了但夹具没锁 / 夹具锁了但账本没记"的状态都是半成品，不合规。

**为什么这么定**：本仓 c3.vb6.pro 是 VB6→C 编译器，任何"类型 oracle / 装箱 / 档位选择 / 状态生命周期"类的宽改动都可能悄悄回归到其他 100+ 个语料工程。只有"每刀带活靶 + 静态源检 + GA 全量 + bless + 账本"这条闭环才能既保住修好的行为、又保住"没改坏别的"。历史教训见 `ai/C3_FIX_HANDOFF.md` 账 #305 与 `ai/probes/`。

## CI

- 纯文档提交（只改 `ai/` 等说明性文件、对编译器产物零影响）推送时在提交信息里带 `[skip ci]`，不跑 GA。
- 动了编译器源码 / 夹具 / `emit-manifest.expected.txt` 的提交照旧跑，且**先推代码提交**、等 CI 起来再推文档提交——否则后一条的 `[skip ci]` 会让整次推送都不跑。

## WinAPI DI 补桩约定（必须同时兼容 32/64 位）

给 VB6 `Declare ... Lib "x"` 补 `vb6_di_*` 导入桩（`src/rtl/core/di/*_stubs.c`）时：

- **签名要 x86 与 x64 都成立，不能按单一架构的字节宽写死。** 判据是**逐字对齐 C3 为该 Declare 实际生成的原型**（`--emit-c`/`--keep-for-debug` 看 `*.h` 里那条 `extern <ret> __stdcall vb6_di_<name>(...)`），而不是凭记忆套类型。
- **不要依赖已作废的 Fix 081e "Declare 里 `ByVal As Long` / `As Long` 自动加宽为 `intptr_t`"约定**（它违反 VBA/TwinBASIC：`Long` 恒 32 位，句柄/指针的 64 位完整性应由源码显式 `As LongPtr` 获得）。当前 C3 对 `ByVal Long` 形参发 `int32_t`；只有显式 `LongPtr`/`LongLong` 才是 `intptr_t`/`int64_t`。返回值宽度按真实 API（句柄类返回 `intptr_t`，纯 32 位错误码/数值按语义处理）。
- **转发体用 MSDN 原型做函数指针 cast**，保证被调 API 的真实形参/返回宽度正确（如 `SetWindowsHookExA` → `(int, HOOKPROC, HINSTANCE, DWORD)` 返回 `HHOOK`）。
- **落点**：生成器（`scripts/gen_di_stubs.ps1`）从 canonical 全量语料 session 的头冻结族文件 `vb6_di_<family>_stubs.c`；build-gated / 未进那次 session 的桩要补到手写档 `vb6_di_stubs.c`（生成器跳过它，不重复不覆盖）。补完跑 `pwsh scripts/check_di_stubs.ps1 -Update` 把新符号收进 `scripts/di_stubs_manifest.txt` 基线（`check_di_stubs` 是 `[STATIC]` 门）。
- **锁**：链接期才暴露的缺口（LNK2019/LNK1120）用 `Test-VbpBuild` 夹具锁（编译+链接、不运行），别只用 `Test-CodegenNote`（那只看发码，看不见链接失败）。
- 若日后要改 C3 的 Declare→C 加宽映射本身（全语料级），单开一刀并全量 bless + 逐个 build 门验。


## 脚本约定

- **所有 PowerShell 脚本（`scripts/*.ps1`、CI 与本地调用的 .ps1）必须同时兼容 Windows PowerShell 5.1 与 pwsh 7。** CI 的 `check_ps51_joinpath` 门用 5.1 解析器扫每一份 .ps1；5.1 编不过 = Tests (compile #1) 直接红。
- **文件编码：ASCII 正文 + UTF-8 BOM + CRLF。** 5.1 无 BOM 会按 ANSI/GBK 读——注释或字符串里的 em-dash、箭头等多字节字符会破坏引号闭合，触发 `Unexpected token ... in expression or statement` 这类解析失败（本仓 build_rtl_libs.ps1 就栽过一次）。最稳：正文只用 ASCII，破折号写 ASCII 连字符。
- **只用 5.1 与 7 都有的语法/参数名**（对齐 check_ps51_joinpath）：
  - Join-Path 不要传第三个子路径或 -AdditionalChildPath（那是 7 才有的名字）；要拼多级路径就写显式内插，如 "$dir\$child\$leaf"。
  - 不用 7 独有特性：三元 ? : 、空合 ?? 、管道链 && / || 、-Parallel、Get-Error、-noinfo 之类。
  - 别把 bash/cmd 习惯混进 pwsh（如 %% 当命令、sed 当 cmdlet）。
- **改完两头都验再提交**：用 powershell.exe（5.1）与 pwsh（7）分别 [Parser]::ParseFile 得 0 错误，再跑 pwsh scripts/check_ps51_joinpath.ps1 必须绿。


## Debug.Print 与运行时环境变量（每刀都会用到）

**VB6 的 `Debug.Print` 在 C3 编译产物里的落点**（账 #305 第四百十八刀 blade-424 起）：

- cgen 把 `Debug.Print x, "lit", y` 拆成若干 `vb6_DebugWriteBSTR` / `_Long` / `_Double`，最后一条 `vb6_DebugWriteNewline`。落点在 `src/rtl/core/vb6rtl/vb6rtl_conv.c: vb6_debug_write_piece`。
- **stdout 那一路照旧写**（`vb6_ConWriteOutW` + `fflush(stdout)`），与旧版行为一字不差。**任何老用例 / CI / 依赖 stdout 的判据不受影响。**
- **额外一路**：只有当被调 exe 的进程环境里设了 `C3_DEBUG_FILE=<绝对路径>`，才在同一枚 `vb6_debug_write_piece` 里 utf-8 追加一行到该文件；未设 = 零开销、零行为变化。
- **为什么加这一路**：C3 编出的 GUI exe 默认没分配控制台，`wprintf` / `ConWriteOutW` 到 stdout 就丢了；VB6 IDE 里 `Debug.Print` 走 `OutputDebugString` 又只能被 DbgView 抓到。开一个环境变量把 UC/Form 的 `Debug.Print` 落盘，本机能直接 `Get-Content` 追现场（账 #305 第四百十八刀定位 McListBox `ScanPath` err=5 就是靠这个）。
- **用法**：
  ```powershell
  $env:C3_DEBUG_FILE = "$env:TEMP\trace.log"
  .\SomeExe.exe
  Get-Content $env:C3_DEBUG_FILE
  ```
  `Start-Process` 时子进程默认继承，PowerShell `$env:` 就够；.NET `ProcessStartInfo.EnvironmentVariables['C3_DEBUG_FILE'] = ...` 也行。
- **回退 / 移除**：不设变量 = 完全走老路径；这枚 sink 不改 `vb6_Debug_Print` / `vb6_DebugPrintStr` 两枚旧接口（cgen 不走那两路，动它们会触发 `owned_temp_keeps` K5 快照漂移，第一次 CI 就红在这）。

**其他运行时环境变量清单（都是可选，未设 = 原行为）**：

| 变量 | 生效面 | 用途 |
|------|--------|------|
| `C3_DEBUG_FILE=<path>` | VB 层 `Debug.Print` | 副出口写文件（本刀新加） |
| `C3_CRASH_TRACE=1` | 未处理异常 | dbghelp 栈回溯 + SEH 现场（历史约定，见 README 九、C3_FIX_HANDOFF §C2） |
| `C3_COM_TRACE=1` | `vb6_com_*` | CreateObject / ProgID / 装箱决策追踪 |
| `C3_ERR_TRACE=1` | 错误 raise 站 | `Err.Raise` / longjmp 落点栈 |
| `C3_FORMS_TRACE=1` | `vb6forms.c` | CreateFormWindow / RegisterClassEx 现场 |
| `C3_BAG_TRACE=1` | `uc_propbag.c` | PropBag 的 ReadProperty / WriteProperty 命中表 |
| `C3_UCP_TRACE=1` | UC 生命周期 | UserControl 装载 / Terminate 序列 |
| `C3_HOST_MEMBER_MISS` / `C3_HOST_438` / `C3_LATEBIND_MISS` | 宿主成员晚绑定 | 缺臂点名（stderr 直出，无需开关，出现即知） |
| `C3_OCX_TRACE=1` | Ocx 装载 | 外部 OCX 装载路径 |
| `C3_SA_TRACE=1` | SafeArray 边界 | 数组越界 / 类型不匹配现场 |
| `C3_PAGEHEAP=1` | GDI/USER 页堆 | 打开 Application Verifier 风格的页堆（配合崩溃复现） |

**排查一刀的推荐路径**（账 #305 通用姿势）：
1. 先跑 `Start-Process` + 设 `C3_DEBUG_FILE` 抓 VB 侧 `Debug.Print`；
2. 若 VB 层看不到关键，`--emit-c --keep-for-debug` 或 `--dump-symbols` 看发码；
3. 若怀疑晚绑定 / PropBag / UC 装载，加对应 `C3_*_TRACE=1` 再跑一次；
4. 崩了就叠 `C3_CRASH_TRACE=1` 拿栈。

## 本地增量构建「改了没生效」（中文 MSVC + ninja deps 失效）

本机 MSVC 只有中文(2052)语言包、无英文(1033) MUI → ninja `deps=msvc` 解析不了中文 `注意: 包含文件:` → **所有 `.cpp.obj` 头依赖记成 0** → 改共享头 / `.inc` 片段 / PCH 类头（`cgen.hpp`→`cgen_helpers.inc`）都不触发依赖 TU 重编，用陈旧 obj（症状：报「no matching member / 不是成员 / 找不到标识符」，且编译器把声明指到编辑前行号；`ninja` 直接 `no work to do`）。**仅本机增量受影响**，CI（英文 MSVC+clean）与全量构建无碍。

- 诊断 / 兜底（opt-in，不改 build.bat/CI）：`pwsh scripts/check_stale_build.ps1`（判 `#deps` 0/低 → 失效，exit 1；可信 → no-op）。
- 改过头/片段后，强制下次构建一定吃到：`pwsh scripts/check_stale_build.ps1 -Fix`（只 touch 全部 `.cpp` + 各 `cmake_pch.hxx` 的 mtime，不删文件），再跑 `build.bat`；或一步到位 `-Fix -Build`。
- 临时手操：touch 受影响的父 `.cpp`（`.inc` 由某 `.cpp` 体内 `#include`）或直接删该 obj 再 build。
- 彻底修（需本人）：给 VS 装英文语言包后构建环境 `set VSLANG=1033`，增量自愈。详见 `ai/C3_DISPATCHABLE_OBJPTR_ARCH.md` §13.15。

## 编译新工程时的属性/事件补齐方法论（禁止硬编码）

编译 VB6 工程时，设计器（.frm/.frx）声明的**属性与事件缺什么必须补什么**，且一律走通用路径，不许再往 `cgen_form_ctrl_style_apply.inc` 加一次性特判硬编码：

1. **权威清单**：每控件的全部属性/事件/枚举见 `ai/112`（总量表）与 `docs/vb6_ctlprops.{json,md}`（typelib 导出，脚本 `scripts/dump_vb6_typelib.ps1`）。缺什么以 typelib 为准，不靠语料猜。
2. **缺口发现**：编译期 `[C3_DESIGN_PROP_UNHANDLED cls=… name=… value=…]`（stderr）就是补齐队列——新工程出现即对照 ai/112 第三节登记，然后补。
3. **补齐姿势**：按 `ai/111` 三层管线设计推进——正交属性走表驱动（`{属性名, 类谓词, 发射器}`），样式位走归一表，异型集合（Panels/Tabs/List+ItemData）才留分支；新属性先查 RTL 有没有 setter，没有就补 RTL 再接表，**不做只服务单个工程的点杀**。
4. **事件同理**：控件事件缺口对照 ai/112 事件列逐项核对；补事件走 wndproc 分发通用机制，不逐个硬编码。
5. **完成后**：更新 ai/112 进度表（✔/◐/☐/✘）并在缺口列留 UNHANDLED 证据；受 `.inc` 影响的重构建走 `check_stale_build.ps1 -Fix -Build`。
