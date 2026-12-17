# 可分派 ObjPtr / VB6 组合 vtable · 独立架构专项设计

- 日期：2026-12-17 · 关联：blade-437（dev tip `f743e080`）、spike 报告 `ai/C3_CTIMERDEMO_RUNTIME_SPIKE.md`、账 #305
- 状态：**设计稿（未落地，未开 blade）**。评审通过前不改任何 src/RTL/生成码；仅 P0 实证允许只读探针。
- 定位：CTimerDemo 的运行时分派依赖「可分派 ObjPtr + VB6 单张组合 vtable 精确偏移 + Currency 定点入参」，与 C3 现行「ObjPtr 交回全零安全扫描桩」的 AV-safe 边界冲突。本专项要回答：**能否在不破坏 b400/b810 扫描桩族的前提下，让「实现接口的普通对象」获得一张 VB6 可分派布局**，以及怎么分阶段做、怎么进 CI。

---

## 0. 一句话主张

不做「全量复刻 VB6 对象模型」，而是**按对象人群分治**：

- **UC 自扫描族**（CheckBoxCombo / LaVolpe / VBFlexGrid 一类，靠 `zProbe` 扫字节签名）→ **保持现有全零安全桩**，语义零改动。
- **实现接口的普通 Form/Class**（CTimerDemo 的 `MainForm Implements ITimer`）→ 新增一条「可分派布局」通道，让 `ObjPtr` 结果的首字指向一张 **scan-safe 空槽 + VB6-canonical 偏移处放真 trampoline** 的混合 vtable。

依据：RTL 里这套混合布局**已经跑通**——桩表 `s[490]`（= VB6 0x7A4 消息钩子槽）放的是真函数 `vb6_uc_msgHookSlotStub`，其余槽仍全零喂扫描器。专项是把「在指定 VB6 偏移放真 trampoline」从这一条硬编码槽推广成「对实现了某接口的对象，按接口→偏移映射生成可分派表」，且**只对非 UC-扫描人群启用**。

## 1. 关键实证事实（本设计据以下列，均已读源确认）

1. **ObjPtr 分众**（`src/rtl/core/vb6rtl/vb6rtl_compat.c:820` `vb6_ObjPtr`）：
   ```c
   if (obj) { void* first = *(void**)obj;
       if (first == NULL && vb6_uc_findByInstance(obj)) { ... 返回扫描桩 ... } }
   return (uintptr_t)obj;   // 普通 Class/Form 原样返回裸指针
   ```
   - 「全零扫描桩」只对**已注册 UC 实例 + 首字 NULL**生效。CTimerDemo 的 `Owner`（Form）**不在 `vb6_ucRecs`**，故它当前**很可能落 `return obj` 这条裸指针支路**，而非全零桩。→ 见 §2 P0 必须先钉死这条，否则整个偏移分析对象搞错。
2. **桩表槽可放真函数**：`vb6_vtblStubFor` 里 `s[0]=(uintptr_t)&s[1]`（自引用，使首字可读非零），`s[490]=(uintptr_t)&vb6_uc_msgHookSlotStub`（0x7A4 消息钩子，`ret 32` callee 清栈），其余全零。混合布局先例成立。
3. **shellcode 落点**（spike §2）：`mov eax,[obj]`（=`&s[1]` 或 form 首字）→ `call [eax+0x1C]` → 索引 `s[1+7]=s[8]`。VB6 组合 vtable 第 7 槽（字节 0x1C）= `ITimer_Timer`。
4. **Implements 生成码走 COM 正典**（spike §3(b)）：每接口一张小 vtable，`vb6_ivtbl_ITimer.timer` 在**槽 0**；实现体 `vb6_iimpl_MainForm_ITimer_timer(self, BSTR Key, double ElapsedTime)` 转调 `vb6_MainForm_ITimer_Timer`。与 VB6「单张组合 vtable、Timer 在 0x1C」不同源不同偏移。
5. **Currency 建模为 `double`**（spike §3(c)）：接口形参 `double`、落库 `vb6_CStrDbl(ElapsedTime)`；shellcode 传 `elapsed_ms*10000` 的 **i64 定点**。即便 call 命中，`double` 收 i64 位模式 → 数值错（VB6 `4000` vs C3 `40000000` 量级）。

## 2. P0 实证（开工第一步，只读，先于任何编码）

在写第一行 RTL/cgen 前，用现有 blade-437 后的 CTimerDemo 产物钉死三件事：

- **P0-1**：`vb6_ObjPtr(Owner)`（Owner=Form）**实际走哪一支**——扫描桩（命中 `vb6_uc_findByInstance`）还是裸 `return obj`？加临时 trace（`getenv("C3_OBJPTR_TRACE")`）打印 `obj`、`first`、`findByInstance` 结果，跑一次 A 按钮。决定后续要扩的人群与首字语义。
- **P0-2**：该对象首字 `*(void**)obj` 当前指向什么（`__comObj`？某接口 vtable？NULL？），`[首字+0x1C]` 现在是 0 还是野值——确认「call 0 / call 野地址」的确切失败形态（spike 只推断了「call 0」，对裸支路未必成立）。
- **P0-3**：`SetTimer(NULL, lpTimerFunc)` 回调在 C3 消息泵里**是否确被 OS 派发**（`hWnd=0` 的 `WM_TIMER`→`lpTimerFunc`）。若连派发都没有，vtable 修好也 moot。可用 trace 打印回调入口。
- 交付：把三条结论**追加回 `ai/C3_CTIMERDEMO_RUNTIME_SPIKE.md` 的「§8 P0 实证回填」**，作为设计定稿前置。任一结论与本文 §1 假设冲突，先改设计再编码。

## 3. 落地方案对比

| 方案 | 做法 | 与扫描族兼容 | 工作量 | 推荐 |
|---|---|---|---|---|
| **A. 分众可分派表** | 只对「实现接口的非 UC 对象」，按 `接口方法→VB6 组合 vtable 偏移` 生成一张混合表（空槽保 scan-safe、目标偏移放 stdcall trampoline 转调既有 `vb6_iimpl_*`）；ObjPtr 对该人群交回此表首字 | 高（UC 人群零改动，按 §2 P0-1 的分众门） | 中 | **✓ 首选** |
| **B. 并行新通道** | 不改 `vb6_ObjPtr`，新增 `vb6_ObjDispatchPtr(obj)` 或对象属性；但这**要求 shellcode 调的就是新入口**——而 VB6 手写字节码钉死 `ObjPtr`，我们改不了 VB6 侧 | — | 小 | ✗ 对「复刻既有 VB6 手写字节码」无效，仅对「我们新写的、可控调用的」场景有意义 |
| **C. 全量复刻 VB6 对象布局** | 所有类实例首字即完整 VB6 组合 vtable（IUnknown+IDispatch+_Class+接口），逐字节对齐 | 低（UC 扫描族首字语义大变，高回归） | 大 | ✗ 与 COM 正典路线相反、脆弱 |

选 **A**。B 的致命问题：目标 demo 的调用方是**外部手写字节码**，只认 `ObjPtr`，无法引到新入口。C 把 AV-safe 边界整体掀掉。

### 3.A 方案细化（设计，非实现）

- **人群判定**：复用/扩 §2 P0-1 的分众门。对「实现 ≥1 个接口的普通对象」标记 `dispatchableVtbl`。UC-自扫描人群**继续走现有全零桩**（含 `s[490]` 特例），不动。
- **表构造**：为该类 mint 一张 `uintptr_t*` 组合 vtable：
  - 前段（IUnknown/IDispatch 槽）按需放真 QueryInterface/AddRef/Release trampoline，或先放 scan-safe 空槽（demo 只调 0x1C，可先不铺满）。
  - 目标接口方法：`接口→偏移` 映射（VB6 组合 vtable 布局：IUnknown 3 槽 + IDispatch 7 槽 = 基线 10 槽 = 0x28 起接口方法…… 0x1C 落在 IDispatch 段内某槽）。**具体槽号必须由 P0 实测 + VB6 参考 exe 反汇编钉死，不得凭文档推断**。trampoline = stdcall、隐藏 this、按 §4 处理 Currency 入参，转调既有 `vb6_iimpl_<Cls>_<Itf>_<method>`。
  - 其余槽保持 0（scan-safe）。
- **ObjPtr 收口**：对 `dispatchableVtbl` 人群，`vb6_ObjPtr` 交回该表首字地址（使 `[obj]→表`、`[表+0x1C]→trampoline`）。普通对象维持 `return obj`。
- **回归护栏（关键）**：新增守门用例，断言「UC 自扫描族」ObjPtr 结果与改造前逐字节等价（b810/b400 既有 fixture 不动其桩路径）；「实现接口对象」ObjPtr 结果首字可读、`[+0x1C]` 命中 trampoline、其余扫描位仍 miss。

## 4. Currency 编组子问题（可分派后仍要过）

- shellcode 按 i64 定点（`elapsed_ms*10000` 高:低两 dword 入栈）传 `ElapsedTime`。trampoline 形参须按 **i64（VB6 Currency 原始编码）**收，再在转调 `vb6_MainForm_ITimer_Timer` 处转成 C3 现有 `double`（÷10000）**或**让该实现体直接吃定点。
- 设计决策点（评审定）：
  - 选项 i：trampoline 收 `__int64`，转 `double v=(double)raw/10000.0` 再调现有 `double` 实现体（改动局部、风险低）。**推荐先做 i**。
  - 选项 ii：把接口 Currency 形参在 cgen 层建模为定点 i64（跨类型波及大，本专项**不做**，留作更远期）。
- 清栈：stdcall callee 清 `(this,BSTR,ElapsedTime)` 实参字节，须与 shellcode 侧 `push` 数量对齐（P0-2 时一并核 shellcode 后续是否再 `add esp`/`C3`）。

## 5. SetTimer 回调派发

- 依赖 §2 P0-3。若 OS 在 C3 泵中已派发 `hWnd=0` 的 `WM_TIMER→lpTimerFunc`，则本专项不动派发层，只修 vtable+Currency。若未派发，需查 user32 DI 透传 / 消息循环是否 `TranslateMessage`+`DispatchMessage` 到位——属另一子项，先记录不预设改动。

## 6. CI 确定性门禁策略（避免 spike §5 的脆弱面）

**核心原则：绝不在 CI 里对「手写字节码命中的功能输出」做像素/OCR 断言，也不把 `0x1C` 之类字节偏移写成脆断言。**

- **emit-shape 门禁（主）**：新增 `--emit-c` fixture，断言：实现接口的普通对象，生成码里出现可分派表构造 + 目标偏移 trampoline + 转调 `vb6_iimpl_*`；UC 自扫描族生成码**逐字节不变**。参照 McListBox tabswitch 先例（emit-shape 锁、像素脚本优雅 SKIP rc=2）。
- **RTL 单元级（次）**：在轻量 native 用例里，对一个受控的最小「实现接口对象」，直接调 `vb6_ObjPtr`→按 P0 钉死的偏移解引用→确认落在 trampoline 且 Currency 数值正确；对受控「UC 实例」确认 ObjPtr 仍是全零桩（`s[490]` 之外皆 0）。不依赖真实 shellcode/VirtualAlloc。
- **A/B 运行时**：仅本机一次性验收（点 A→OCR 见 `CTimerA: 4000`），**不入 CI**（DPI/字体/真点按钮桌面不稳，spike §5）。

## 7. 回归面与守门清单

- `vb6_ObjPtr`：`src:88 / tests:203` 引用。**分众门**保证只有「实现接口的非 UC 对象」行为变化；UC 族逐字节守门。开工前先跑全量 ObjPtr 相关 fixture 基线留档。
- b400（x64 指针截断）、b810（每实例反查 `vb6_VtblStubOwner`）：确保新增 dispatchable 表**不进入**反查表逻辑，或反查对两种表都自洽。
- 改到 `src/common/host_pseudo.hpp`（双 include）或加 CCodeGen 数据成员 → 删 `.build/CMakeFiles` + `build.bat --clean` 全量重编。
- 若新表槽涉及 desc 追加 → 按约定只追加结构末尾、cgen 条件发、无接口对象补 0、emit 逐字节不变；发码变则本地 `rebless_emit_manifest.ps1 -Bless` 登记。

## 8. 分阶段计划（评审通过后，每阶段独立可回退）

1. **S0 P0 实证**（§2）：只读探针，结论回填 spike §8。产出「人群 + 首字语义 + 偏移槽号 + 回调是否派发」四条钉死事实。
2. **S1 Currency 局部**（§4 选项 i）：若 S0 表明可分派后卡在 Currency，先单点验证「trampoline 收 i64→转 double」使数值正确（可先在本机最小夹具验，不依赖完整 shellcode）。
3. **S2 分众可分派表**（§3.A）：为「实现接口非 UC 对象」生成混合表 + trampoline；ObjPtr 收口；emit-shape + RTL 单元门禁齐上；跑全量 ObjPtr 基线比对。
4. **S3 端到端本机验收**：CTimerDemo 本机 A/B OCR 见 `CTimerA: 4000`；确认不入 CI。
5. 每阶段一个 blade（若确需改码），`blade-NNN` 走 github→GA 全绿→gitcode→ff-merge dev；本专项整体建议 ≤2–3 个 blade（S1 可并入 S2）。

## 9. 风险 / 回退 / 不做什么

- **脆弱性**：0x1C 等偏移由 VB6 版本内部布局决定，若 S0 显示偏移随版本漂移 → 该「精确复刻」路线不成立，退化为「只支持我们可控生成码调用的可分派 ObjPtr」（即放弃复刻外部手写字节码 demo）。届时如实标注 CTimerDemo 为「依赖 VB6 内部布局的手写字节码特例，暂不支持」并归档本设计。
- **不做**：不全面复刻 VB6 对象模型（方案 C）；不改 Currency 全局建模（§4 选项 ii）；不为单个 demo 引入跨类型大改。
- **回退**：`dispatchableVtbl` 由环境/编译期开关隔离（类比 `C3_HOOK_SLOT_OFF`），S2 若致 UC 族回归，关开关即回旧行为。

## 10. 结论

- **可行方向存在且已有 RTL 先例支撑**（`s[490]` 混合槽），前提是**严格分众**（UC-扫描族不动，仅扩「实现接口的普通对象」）+ **P0 先把人群/偏移/回调三事实钉死**。
- **最大不确定性 = 外部手写字节码对 VB6 内部偏移的硬依赖**：若 S0 证明偏移不可稳定复刻，则本专项对 CTimerDemo 这类 demo 到此为止（保持编译层通过），仅沉淀「可控可分派 ObjPtr」能力供新代码使用。
- 评审焦点：是否接受 §3 选 A、§6 门禁以 emit-shape 为准（放弃运行时像素断言）、§8 分阶段先做 S0。

## 11. 索引
- `ai/C3_CTIMERDEMO_RUNTIME_SPIKE.md`（四重错配 + §待补 P0 回填）
- `src/rtl/core/vb6rtl/vb6rtl_compat.c`：`vb6_ObjPtr:820` / `vb6_vtblStubFor:777`（`s[0]` 自引用、`s[490]` 真 trampoline 先例）/ `vb6_VtblStubOwner:809`
- `tests/CTimerDemo/`：`CTimer.cls`（shellcode）/ `MainForm.frm`（`Implements ITimer`）/ `ITimer.cls`
- blade-437 生成码：`vb6_ivtbl_ITimer`（timer 槽 0）/ `vb6_iimpl_MainForm_ITimer_timer`（double）
- 先例：McListBox tabswitch（emit-shape 锁 + 像素优雅 SKIP）、b400/b810（扫描桩族回归面）
