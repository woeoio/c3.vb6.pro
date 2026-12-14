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
