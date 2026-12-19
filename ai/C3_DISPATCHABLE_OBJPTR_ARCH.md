# 可分派 ObjPtr / VB6 组合 vtable · 独立架构专项设计

- 日期：2026-12-17 · 关联：blade-437（dev tip `f743e080`）、spike 报告 `ai/C3_CTIMERDEMO_RUNTIME_SPIKE.md`、账 #305
- 状态：**✅ 已闭环（2026-12-17）**。S0 P0 实证 → 设计 → S2 落地（**blade-438**，GA `49960062951` 23/23 全绿，ff-merge dev，双端同步）→ S3 本机 A/B → 残留 #1–#5 逐项验证。**收线总结见 §14**（S0–S3 + 各残留结论一张表）。本文档为专项最终记录。
- 定位：CTimerDemo 的运行时分派依赖「可分派 ObjPtr + VB6 单张组合 vtable 精确偏移 + Currency 定点入参」，与 C3 现行「ObjPtr 交回全零安全扫描桩」的 AV-safe 边界冲突。本专项要回答：**能否在不破坏 b400/b810 扫描桩族、且不动正常 COM 派发的前提下，让「静态类型为接口、经 `ObjPtr` 收到的 ivref」这一窄人群获得一张 VB6 可分派布局**，以及怎么分阶段做、怎么进 CI。

---

## 0. 一句话主张

不做「全量复刻 VB6 对象模型」，而是**按对象人群分治**：

- **UC 自扫描族**（CheckBoxCombo / LaVolpe / VBFlexGrid 一类，靠 `zProbe` 扫字节签名）→ **保持现有全零安全桩**，语义零改动。
- **接口类型的 ObjPtr**（CTimerDemo 的 `ObjPtr(Owner)`，`Owner As ITimer`；S0 证实 `vb6_ObjPtr` 收到的是 `vb6_ivref_ITimer*` 裸址）→ 在**发码侧**分流走新入口 `vb6_ObjPtrDispatchable`，交回一枚 shadow 句柄，其首字指向一张 **VB6 组合布局表（scan-safe 空槽 + 目标方法槽放真 trampoline 转调 `vb6_iimpl_*`）**；**正常 COM 派发的裸接口表原样不动**。

依据：RTL 里这套混合布局**已经跑通**——桩表 `s[490]`（= VB6 0x7A4 消息钩子槽）放的是真函数 `vb6_uc_msgHookSlotStub`，其余槽仍全零喂扫描器。专项是把「在指定 VB6 偏移放真 trampoline」从这一条硬编码槽推广成「对接口类型的 `ObjPtr`，按 VB6 组合槽位另 mint 一张可分派表」，且**只对接口类型 ObjPtr 启用、与 UC-扫描人群彻底分流**（S0 后进一步把分众从运行期门移到发码侧，见 §3.A）。

## 1. 关键实证事实（本设计据以下列，均已读源确认）

1. **ObjPtr 分众**（`src/rtl/core/vb6rtl/vb6rtl_compat.c:820` `vb6_ObjPtr`）：
   ```c
   if (obj) { void* first = *(void**)obj;
       if (first == NULL && vb6_uc_findByInstance(obj)) { ... 返回扫描桩 ... } }
   return (uintptr_t)obj;   // 普通 Class/Form 原样返回裸指针
   ```
   - 「全零扫描桩」只对**已注册 UC 实例 + 首字 NULL**生效。CTimerDemo 的 `Owner` 是 `As ITimer` 接口引用（`&vb6_ivref_ITimer_for_MainForm`），不在 `vb6_ucRecs`、首字非 NULL → **S0 已确认落 `return obj` 这条裸支路，返回 ivref 地址本身**（见 spike §8 P0-1），非全零桩。
2. **桩表槽可放真函数**：`vb6_vtblStubFor` 里 `s[0]=(uintptr_t)&s[1]`（自引用，使首字可读非零），`s[490]=(uintptr_t)&vb6_uc_msgHookSlotStub`（0x7A4 消息钩子，`ret 32` callee 清栈），其余全零。混合布局先例成立。
3. **shellcode 落点**（spike §2/§8 P0-2）：`obj`=`&vb6_ivref_ITimer_for_MainForm` → `mov eax,[obj]`=`Owner->vt`=`&vb6_ivtbl_ITimer_for_MainForm`（**16 字节裸接口表，仅 4 槽**）→ `call [eax+0x1C]` = **槽 7**，越过该表尾 → 读后续 .rdata → **野指针调用**。VB6 侧 `ITimer_Timer` 本在组合 vtable 槽 7（0x1C）。
4. **Implements 生成码走 COM 正典**（spike §3(b)/§8 P0-2，S0 更正）：`vb6_ivtbl_ITimer` = **IUnknown 3 槽 + `timer`，共 4 槽（x86 16B）**，故 C3 的 `timer` 在 **槽 3（+0x0C）**（非初稿误写的槽 0）；实现体 `vb6_iimpl_MainForm_ITimer_timer(self, BSTR Key, double ElapsedTime)` 转调 `vb6_MainForm_ITimer_Timer`。与 VB6「单张组合 vtable（含 IDispatch）、Timer 在 0x1C」**不同源不同偏移**——这正是 P0-2 根因。
5. **Currency 建模为 `double`**（spike §3(c)）：接口形参 `double`、落库 `vb6_CStrDbl(ElapsedTime)`；shellcode 传 `elapsed_ms*10000` 的 **i64 定点**。即便 call 命中，`double` 收 i64 位模式 → 数值错（VB6 `4000` vs C3 `40000000` 量级）。

## 2. P0 实证（S0 · **已完成**，结论见 spike §8/§9）

只读探针，未改任何 src/RTL/生成码。三事实结论（初判被更正在括号内）：

- **P0-1 ✅**：`vb6_ObjPtr(Owner)` 走 `return obj` 裸支，返回 `&vb6_ivref_ITimer_for_MainForm`（接口引用地址本身）。**更正初稿「全零桩」——那条只适用已注册 UC 人群**。
- **P0-2 ✅**：C3 `vb6_ivtbl_ITimer` = 4 槽裸表（`timer`@**+0x0C / 槽 3**）；shellcode 要 `+0x1C`（槽 7）→ 越表尾 → 野 call。根因 = VB6 组合表含 IDispatch（接口方法自槽 7 起）vs C3 每接口裸表无 IDispatch。
- **P0-3 ✅**：`vb6_di_SetTimer` 透传真 user32 + 主泵 `GetMessage`/`DispatchMessage` → 回调**确被 OS 派发**；live（x86 exe，BM_CLICK A，观察 6s）进程存活、`Label1` 恒 `CTimerA:` → 野 call 异常被顶层 SEH 吞、handler 不可达。**更正初稿「call 0」——实为野指针 fault 被吞**。
- 交付：已回填 `ai/C3_CTIMERDEMO_RUNTIME_SPIKE.md` §8/§9；本稿 §0/§1/§3/§5/§6/§7 据此更正。

## 3. 落地方案对比

| 方案 | 做法 | 与扫描族兼容 | 工作量 | 推荐 |
|---|---|---|---|---|
| **A. 发码侧分流 + shadow 组合表** | 分众移到**发码**：`ObjPtr(e)` 且 `e` 静态类型为接口时走新入口 `vb6_ObjPtrDispatchable`，交回一枚 shadow 句柄（首字=VB6 组合 vtable，目标方法槽放 stdcall trampoline 转调既有 `vb6_iimpl_*`）；**不改 `vb6_ObjPtr`、不碰正常 COM 派发的裸接口表**。203 处既有 ObjPtr 一字不变 | 高（UC 人群/普通 ObjPtr 零改动） | 中 | **✓ 首选（S0 收敛）** |
| **B. 并行新通道** | 不改 `vb6_ObjPtr`，新增 `vb6_ObjDispatchPtr(obj)` 或对象属性；但这**要求 shellcode 调的就是新入口**——而 VB6 手写字节码钉死 `ObjPtr`，我们改不了 VB6 侧 | — | 小 | ✗ 对「复刻既有 VB6 手写字节码」无效，仅对「我们新写的、可控调用的」场景有意义 |
| **C. 全量复刻 VB6 对象布局** | 所有类实例首字即完整 VB6 组合 vtable（IUnknown+IDispatch+_Class+接口），逐字节对齐 | 低（UC 扫描族首字语义大变，高回归） | 大 | ✗ 与 COM 正典路线相反、脆弱 |

选 **A**。B 的致命问题：目标 demo 的调用方是**外部手写字节码**，只认 `ObjPtr`，无法引到新入口。C 把 AV-safe 边界整体掀掉。

### 3.A 方案细化（设计，非实现；据 spike §8/§9 回灌）

> **S0 已定（见 spike §8）**：`vb6_ObjPtr(Owner)` 收到的是 **`vb6_ivref_<Itf>*`（接口引用）裸地址**（走 `return obj` 支，非 UC 全零桩）；C3 的 `timer` 落在 **+0x0C（槽 3）**，shellcode 要 **+0x1C（槽 7）**，越过 C3 那张**无 IDispatch 的裸接口表**。据此把初稿「在 `vb6_ObjPtr` 运行期改路」的设想，收敛为**发码侧分流 + shadow 组合表**——更低回归、完全不碰正常 COM 派发路径。

- **分众在发码（cgen），不在 `vb6_ObjPtr` 运行期门**：
  - `ObjPtr(e)`：当 `e` 的**静态类型是接口**（`As <Itf>`）→ 发码走新入口 `vb6_ObjPtrDispatchable(&ivref, <clsItfDesc>)`；其余（类实例 / UC / 仅作身份用的对象）仍发**原 `vb6_ObjPtr`**，一字不改。
  - 收益：**203 处既有 `vb6_ObjPtr` 调用点零回归**；新增行为只落在「接口类型的 ObjPtr」这一窄人群——恰是 CTimerDemo 的 `ObjPtr(Owner)`（`Owner As ITimer`）签名。
  - 与 UC 全零桩**严格分流**：UC 自扫描族走「类实例 ObjPtr + 首字 NULL → 桩」，与本支不同源，互不影响。
- **shadow「VB6 组合布局」表**：`vb6_ObjPtrDispatchable` 交回一枚**每(实例×接口)稳定**的 shadow 句柄；该句柄**首字 = 一张 VB6 组合 vtable `T`**：
  - 槽位照 VB6 组合布局：IUnknown 槽 0–2、IDispatch 槽 3–6、接口方法自**槽 7（0x1C）** 起 → `T[7] = trampoline(ITimer_Timer)`。
  - 前 3 槽放真 QueryInterface/AddRef/Release，IDispatch 段（3–6）放占位或真实现，**非目标方法槽 = 0（scan-safe，扫描位仍 miss）**。
  - trampoline = stdcall、`this` 收 shadow 句柄（单例 Form 可像现有 `vb6_iimpl_MainForm_ITimer_timer` 一样 `(void)self` 忽略）、按 §4 处理 Currency，转调既有 `vb6_iimpl_<Cls>_<Itf>_<method>`。
  - **不动 `vb6_ivtbl_<Itf>_for_<Cls>`**：正常 COM 接口调用 `itref->vt->timer`（槽 3）仍走这张裸表——「保留 COM 表、另发一张 shadow 组合表」是相对初稿（想改裸接口表 / 把 IDispatch 铺进 COM 表）的关键收敛，COM 路径零改动。
- **身份回环（必须保）**：shadow 句柄须能反查回实例（供 `__vbaObjAddRef`/比较/存储用途），且同一实例×接口两次 `vb6_ObjPtrDispatchable` 返回**同一地址**（保 `If ObjPtr(a As I) = ObjPtr(b As I)` 语义）。→ 新增 shadow↔instance 映射表（类比 `g_vb6VtblStubs`/`vb6_VtblStubOwner`），但**独立于** UC 桩表。
- **回归护栏**：emit-shape 断言「接口类型 ObjPtr」发 `vb6_ObjPtrDispatchable` + 组合表 + 槽 7 trampoline，「类实例 / UC」发原路逐字节不变；RTL 单元断言 shadow 句柄 `[0x1C]` 命中 trampoline、Currency 数值对、shadow→实例反查自洽。

## 4. Currency 编组子问题（可分派后仍要过）

- shellcode 按 i64 定点（`elapsed_ms*10000` 高:低两 dword 入栈）传 `ElapsedTime`。trampoline 形参须按 **i64（VB6 Currency 原始编码）**收，再在转调 `vb6_MainForm_ITimer_Timer` 处转成 C3 现有 `double`（÷10000）**或**让该实现体直接吃定点。
- 设计决策点（评审定）：
  - 选项 i：trampoline 收 `__int64`，转 `double v=(double)raw/10000.0` 再调现有 `double` 实现体（改动局部、风险低）。**推荐先做 i**。
  - 选项 ii：把接口 Currency 形参在 cgen 层建模为定点 i64（跨类型波及大，本专项**不做**，留作更远期）。
- 清栈：stdcall callee 清 `(this,BSTR,ElapsedTime)` 实参字节，须与 shellcode 侧 `push` 数量对齐（P0-2 时一并核 shellcode 后续是否再 `add esp`/`C3`）。

## 5. SetTimer 回调派发

- **S0 已确认成立（见 spike §8 / P0-3）**：`vb6_di_SetTimer` 透传真 user32 + 主泵标准 `GetMessage`+`DispatchMessage` → `hWnd=0` 线程计时器的 `lpTimerFunc` **确被 OS 派发**；live 显示回调进了 shellcode、野 `call [obj+0x1C]` 的异常被顶层 SEH **吞掉**（进程存活、Label 不更新）。→ **本专项不动派发层**，只修 §3.A 的 shadow 组合表 + §4 的 Currency。（唯一残留软点：SEH 的确切吞点属 S1 可选深查，不影响结论。）

## 6. CI 确定性门禁策略（避免 spike §5 的脆弱面）

**核心原则：绝不在 CI 里对「手写字节码命中的功能输出」做像素/OCR 断言，也不把 `0x1C` 之类字节偏移写成脆断言。**

- **emit-shape 门禁（主）**：新增 `--emit-c` fixture，断言：**静态类型为接口的 `ObjPtr(e)`** 发 `vb6_ObjPtrDispatchable` + VB6 组合表构造 + 槽 7 trampoline 转调 `vb6_iimpl_*`；**类实例 / UC / 普通对象的 `ObjPtr` 发码逐字节不变**（203 处既有站点零漂移）。参照 McListBox tabswitch 先例（emit-shape 锁、像素脚本优雅 SKIP rc=2）。
- **RTL 单元级（次）**：在轻量 native 用例里，对一个受控的最小「`As <Itf>` 形参」直接调 `vb6_ObjPtrDispatchable`→按 P0 钉死的组合表偏移解引用（`[shadow 首字+0x1C]`）→确认命中 trampoline 且 Currency 数值正确、shadow→实例反查自洽；对受控「UC 实例」确认 `vb6_ObjPtr` 仍是全零桩（`s[490]` 之外皆 0，支路不受影响）。不依赖真实 shellcode/VirtualAlloc。
- **A/B 运行时**：仅本机一次性验收（点 A→OCR 见 `CTimerA: 4000`），**不入 CI**（DPI/字体/真点按钮桌面不稳，spike §5）。

## 7. 回归面与守门清单

- **`vb6_ObjPtr` 本身不改**（S0 收敛点）：分众移到**发码侧**——只有「静态类型为接口的 `ObjPtr(e)`」新增发 `vb6_ObjPtrDispatchable`；`src:88 / tests:203` 的既有 `vb6_ObjPtr` 站点全部**一字不动**（原风险「改运行期门波及 203 引用」被这条收敛掉）。真正新增的风险面缩为两点：(a) 接口类型 ObjPtr 子人群的发码正确性；(b) shadow↔instance 身份回环（`If ObjPtr(a As I)=ObjPtr(b As I)`、`__vbaObj*` 反查）。开工前先跑全量 ObjPtr（**含接口类型 ObjPtr**）fixture 基线留档。
- **COM 派发零回归**：`vb6_ivtbl_<Itf>_for_<Cls>`（正常 `itref->vt->timer`，槽 3）保持不变；shadow 组合表是**另 mint 的一张**，只服务「被当 vtable 直调」的手写字节码场景。
- b400（x64 指针截断）、b810（每实例反查 `vb6_VtblStubOwner`）：UC 桩表 `g_vb6VtblStubs` **不动**；新增 shadow↔instance 表与之**独立**，各走各的反查，互不污染。
- 改到 `src/common/host_pseudo.hpp`（双 include）或加 CCodeGen 数据成员 → 删 `.build/CMakeFiles` + `build.bat --clean` 全量重编。
- 若新表槽涉及 desc 追加 → 按约定只追加结构末尾、cgen 条件发、无接口对象补 0、emit 逐字节不变；发码变则本地 `rebless_emit_manifest.ps1 -Bless` 登记。

## 8. 分阶段计划（评审通过后，每阶段独立可回退）

1. **S0 P0 实证 ✅ 已完成**（§2 → spike §8）：产出「走 `return obj` 裸支 / C3 `timer` 在 +0x0C 而 VB6 在 +0x1C / 回调被派发但野 call 被 SEH 吞」三事实，并据此回灌本稿。
2. **S1 Currency 局部**（§4 选项 i）：单点验证「trampoline 收 i64→转 double」使数值正确（本机最小夹具，不依赖完整 shellcode）；可与 S2 并一个 blade。
3. **S2 发码侧分流 + shadow 组合表**（§3.A）：`ObjPtr(接口类型)` 发 `vb6_ObjPtrDispatchable`；mint VB6 组合表（槽 7 trampoline 转调 `vb6_iimpl_*`）；shadow↔instance 身份回环表；**不动 `vb6_ObjPtr` / UC 桩 / 裸接口表**。emit-shape + RTL 单元门禁；跑全量 ObjPtr（**含接口类型**）基线比对。
4. **S3 端到端本机验收 ✅ 已完成**（见 §13）：CTimerDemo 本机 A/B——VB6 参考 `CTimerA: 4047@4s`（OCR） vs C3 `CTimerA: 6015@6s / 3046@4s`（GetWindowText），速率同为 1000ms/秒、Currency 数值口径一致；确认不入 CI。
5. 每阶段一个 blade（若确需改码），`blade-NNN` 走 github→GA 全绿→gitcode→ff-merge dev；本专项整体建议 ≤2–3 个 blade（S1 可并入 S2）。

## 9. 风险 / 回退 / 不做什么

- **脆弱性**：VB6 组合 vtable 偏移随版本 / 是否走 IDispatch 而变。S0 已在 CTimerDemo + 本机 VB6 参考上钉死 `ITimer_Timer`=槽 7（0x1C，含 IDispatch 布局）；但跨 VB6 版本 / 不同接口 arity 是否稳定，仍是本路线的主要风险——若漂移不可控，退化为「只支持可控生成码调用的可分派 ObjPtr」（放弃复刻外部手写字节码 demo），并如实标注 CTimerDemo 为「依赖 VB6 内部布局的手写字节码特例」归档。
- **不做**：不全面复刻 VB6 对象模型（方案 C）；不改 Currency 全局建模（§4 选项 ii）；不为单个 demo 引入跨类型大改；**不改 `vb6_ObjPtr` 运行期门、不铺 IDispatch 进 COM 裸接口表**（避免 203 引用与 COM 派发回归）。
- **回退**：`vb6_ObjPtrDispatchable` 由环境/编译期开关（类比 `C3_HOOK_SLOT_OFF`）隔离；因分众在发码侧且**不改 `vb6_ObjPtr` / UC 桩 / 裸接口表**，关开关即整条支路消失，回归面天然可控。

## 10. 结论

- **可行方向存在且已有 RTL 先例支撑**（`s[490]` 混合槽），且 **S0 已把人群/偏移/回调三事实钉死**：分众移到**发码侧**（仅接口类型 `ObjPtr` 走新入口），**UC 桩 / 普通 ObjPtr / COM 裸接口表全部不动** → 回归面天然可控。
- **最大不确定性 = 外部手写字节码对 VB6 内部偏移的硬依赖**：S0 已在本参考上钉死 0x1C；但若跨版本漂移不可稳定复刻，则本专项对 CTimerDemo 这类 demo 到此为止（保持编译层通过），仅沉淀「可控可分派 ObjPtr」能力供新代码使用。
- 评审焦点：是否接受 §3 选 A（发码侧分流 + shadow 组合表）、§6 门禁以 emit-shape 为准（放弃运行时像素断言）、以及 **S1/S2 是否开工**（S0 已完成）。

## 11. 索引
- `ai/C3_CTIMERDEMO_RUNTIME_SPIKE.md`（四重错配 + §8/§9 **P0 已回填**）
- `src/rtl/core/vb6rtl/vb6rtl_compat.c`：`vb6_ObjPtr:820` / `vb6_vtblStubFor:777`（`s[0]` 自引用、`s[490]` 真 trampoline 先例）/ `vb6_VtblStubOwner:809`
- `tests/CTimerDemo/`：`CTimer.cls`（shellcode）/ `MainForm.frm`（`Implements ITimer`）/ `ITimer.cls`
- blade-437 生成码：`vb6_ivtbl_ITimer`（**timer 槽 3 / +0x0C**，S0 更正非槽 0）/ `vb6_iimpl_MainForm_ITimer_timer`（double）/ 静态调用点 `vb6_CTimer_Create(…, &vb6_ivref_ITimer_for_MainForm, …)`
- 先例：McListBox tabswitch（emit-shape 锁 + 像素优雅 SKIP）、b400/b810（扫描桩族回归面）

## 12. S2 落地记录（blade-438，路线 B，dev tip `85262487`，GA `49960062951` 23/23 success）

- **发码**：
  - `cgen_expr_call_builtin_argtype.inc` 的 ObjPtr 支改用**唯一主人** `ifaceViewOfExpr(*expr)` 判新式 ivref（覆盖 CTimer.Owner 这类只进 `knownIvrefVars_`、不在 legacy `knownIfaceVars_` 的形参）；命中→`vb6_ObjPtrDispatchable((void*)<expr>)`；legacy 胖值 `.obj` 保持原 `vb6_ObjPtr` 一字不动。
  - `cgen_iface_vtbl.cpp` 新增 `emitVtbl6Shadow`：每个 (类/窗体 × Implements 接口) 在 tB 新式路径 mint 一张 `void* vb6_vtbl6_<id>_for_<cls>[]`（0-2 = IUnknown 三槽经 `vb6_ShadowToIface` 转真 iunk 包装、3-6 = IDispatch 占位 stub 每 TU #ifndef 去重、7+ = 每接口方法一枚 stdcall trampoline `vb6_v6t_<cls>_<id>_<slot>`），`#pragma section(".CRT$XCU")` + `__declspec(allocate)` 在模块 .c 静态初始化时 `vb6_RegisterVtbl6((const void*)&vb6_ivtbl_<id>_for_<cls>, vb6_vtbl6_<id>_for_<cls>)`；仅 MSVC 生效，非 MSVC 无注册 → ObjPtrDispatchable 回落原 ivref。
  - trampoline 形参表 = `ivParamsOf(*impl)` 逐位：ByVal Currency → `__int64 <name>`，其余走 `makeParamCType`；调用 `vb6_iimpl_*` 时 Currency 实参 `(double)<name> / 10000.0`，可选参 `_has_` 尾恒传 1（shellcode 递到 = 该实参存在，见 §3.A）。self 走 `vb6_ShadowToIface(self)` 还原 ivref → 单例 Form 沿用 `vb6_iimpl_*` 的 `(void)self` 忽略、多实例类沿既有 `offsetof(cls,__iv_I)` 回推路径。
  - **AddressOf 桩还原**（`cgen_delegate.cpp` 里 `thunkArgsFromParams` 新逻辑）：转发形参文本含 `vb6_ivref_` 前缀时，实参发成 `(vb6_ivref_I*)vb6_ShadowToIface((void*)nm)`；非 shadow 恒等 ⇒ 既有 AddressOf 工程发码一字不变。修 **b690** 与 PhotoDemon/VBFlexGrid 的 `SetWindowSubclass(...,ObjPtr(iface),...)` + `ByVal As ISubclass` 回调族。
  - **Set 站点还原**（`cgen_setlet_set_prop.inc` Fix 215 分支）：`target = (vb6_ivref_I*)value;` 包成 `(vb6_ivref_I*)vb6_ShadowToIface((void*)(value))`；检测条件加 `value.find("vb6_ObjPtrDispatchable(")`。
- **RTL**（`vb6rtl_compat.c` + `vb6rtl_builtin.h`）：`vb6_ObjPtrDispatchable / vb6_ShadowToIface / vb6_RegisterVtbl6`；shadow 记录 `{ void* vtbl6; void* ivref; }` 单独 `calloc` 保地址稳定，反查数组 `vb6ShadowRec**` 存指针（可 realloc）；`ivtbl→vtbl6` 与 `ivref→shadow` 两张 map 独立于 UC 桩表 `g_vb6VtblStubs`；未登记 → 恒等回落。
- **哨兵维护**：`check_iface_view_authority.ps1` ② 与 ③ 计数 7→8 并把 roster 比较从有序字符串改成 **集合比较**（`Compare-Object`）——本机 PS7 与 CI runner 的 `Sort-Object` 对 `.` vs `_` 文化排序不一致，字符串比较脆弱；集合比较既保「名单闭合」又免脆断。`cgen_expr_call_builtin_argtype.inc` / `cgen_delegate.cpp` 属同一权威 (`ifaceViewOfExpr` / 与 `cgen_base_type.cpp` 同族的文本前缀判法) 的**新合法消费者**，非第二权威。
- **登记面**：`emit-manifest.expected.txt` 本地 `compare_emit_manifest -Bless` 更新 32 行（所有 tB 新式接口工程：iface_* / itf_* / k* 视图族 / b315/b448/b651/b690/b722 / ComCtlsDemo / CTimerDemo / GUISample 等）。
- **CTimerDemo 端到端真机**（x86）：`LABEL1=[CTimerA: 6015]` / `6032`（对标 VB6 参考 4s→4000，观察 6s 时 6015/6032 一致）；进程无崩、无 AV 冒到外层。
- **本地定向回归**（build+run）：b690（含 B690-SUBCLASS=737） / b810 / b812 / b694 / k3100 全绿；23 个改形状工程里 22 个 build+run 全绿（cc_dll 是 DLL 工程，产 CoDll.dll 非 exe，rc=0 正常）。
- **残留 / 已知边界**（不阻塞本刀，S3/后续可查）：
  1. **接口 arity 槽位映射** — ✅ **已验（2026-12-17，多方法/变参夹具）**：一枚 `Implements` 接口有 5 个方法（arity 0/1/2/2/4），emit 出的 `vb6_vtbl6_IMath_for_MathImpl[]` = 0-2 IUnknown、3-6 IDispatch、**7 m0 / 8 m1 / 9 m2 / 10 m3 / 11 m4**——方法槽 = 声明序顺序递增，**与各方法参数个数无关**（0 参 m0 在 7、4 参 m4 在 11，不被挤动）。x86 偏移 m0@0x1C…m4@0x3C；x64 ×8。**结论**：单接口 arity 变化时槽位映射正确（emit-shape 确定性证据）—— ✅ **多接口 `Implements I1, I2` 已验（2026-12-17，`Multi` 夹具）**：C3 为每 (类×接口) **各 mint 一枚** `vb6_vtbl6_I1_for_Multi`（0-2 IUnknown/3-6 IDispatch/**7 m1a/8 m1b**）与 `vb6_vtbl6_I2_for_Multi`（0-2 IUnknown/3-6 IDispatch/**7 m2a/8 m2c**），各自注册到各自的裸 ivtbl；`ObjPtr(x As I1)`/`ObjPtr(y As I2)` 经各自 ivref→各自 ivtbl→各自组合表（运行 `p1<>p2`、exit 0）。**与 VB6「每接口视图各自一张 dual vtable（QI 得之，IUnknown3+IDispatch4+本接口方法@7）」结构一致**。**结论**：单接口 arity + 多接口各表 = 已验一致。**VB6 native 铁证（2026-12-17，VB6Mini 6.00.9782 `/make` + `dumpbin /disasm`）**：把同一 `Multi`（`Implements I1, I2`）写成 VB6 工程、Sub Main 里 `a.M1A 1 / r=a.M1B(2) / b.M2A 3 / b.M2C "x",5@`，VB6 原生编译产 `Probe.exe`（20480B，确为 native），反汇编四处调用 = `push 1; call [ecx+1Ch]` / `push 2; call [ecx+20h]` / `push 3; call [edx+1Ch]` / `push 401BDCh("x"); call [edx+20h]`。**I1 与 I2 的首方法都落槽 7（0x1C）**、次方法落槽 8（0x20）⇒ VB6 是「每接口各一张 dual vtable（IUnknown+IDispatch+本接口方法@7）」，**不是**单张把 I1/I2 拼接的大表（那会是 I2@0x24/0x2C）。与上文 C3 的 per-interface 组合表**逐槽一致**。**已闭环**：(b) per-interface ✅、(c) 非 class-default 拼接 ✅（至少 VB6 6.00.9782 + dual 接口）。**仅剩理论残留**：(a) 非-dual custom 接口 —— **实测 VB6 构造不出来**：VB6 作者手写的 .cls 接口恒 dual（本文两次 native 反汇编已证 I1/I2 均方法@7）；引外部 TLB 的非-dual 接口（试 `oleaut32` `IErrorInfo` 早绑定 `Dim ei As IErrorInfo`）被 VB6Mini 当**受限/未知类型**、`/make` 弹**模态编译错误框**挂起（无法作为手写字节码目标）。⇒ 对「VB6 作者 + 手写字节码」这一真实兼容人群，(a) **不可达**；C3 组合表写死 dual 布局（IDispatch@3-6、方法@7）即覆盖全部 VB6 可产接口。(b) 跨 VB6 版本 IDispatch 恒定性 —— **本机不可实测**：全盘只装了一枚 VB6（VB6Mini `6.00.9782`，系统目录无 vba5/vba6 可比），无第二版本可做 `/make`+反汇编对照。据以推定其稳定：dual 接口 vtable（IUnknown3+IDispatch4+方法@7）是 **VB 运行时（vba6.dll）后端**的固有产物、非某次编译器小版本的选择，VB5/VB6/SP 各代对 `Implements` 接口一律发 dual（这正是本文两次反汇编见 0x1C/0x20 的根因），跨版本偏移漂移的概率极低。要在**经验上**闭环 (b)，需再装一枚不同 VB6 SP 或 VB5 编同一探针比对 dumpbin 偏移——本机没有，故 (b) 维持「推理稳定、未实测」。任一未来实证漂移仍走 §9 退化。
  2. **ByRef Currency / 复杂形参 ABI** — ⚠ **确证不支持（2026-12-17 夹具）**：组合表 trampoline `vb6_v6t_MathImpl_IMath_m3(void* self, int32_t a, double* cur)`——ByRef Currency 发成 `double*`，而 VB6 native ByRef Currency = 「指向 64 位定点 i64 的指针」⇒ 只被手写 vtable 调用方命中该槽时数值/回写会错。运行期同一接口 `x.M3(21, c)`（裸 ivref 路径，非组合表、非本刀引入）回写 c 停在 100（期望 101），显示 **ByRef Currency 在 C3 本来就脆**（Currency 建模 double + 形参编组），blade-438 未触碰也未修复。ParamArray / Variant-by-ref 同样走原路。**结论**：本专项只支持 **ByVal Currency（→`__int64`，已验）**；ByRef Currency 若确有需要另开子刀（跨类型编组改造）。**⚠ 用户 VB6 实测样本（2026-12-17，见 §13.8）表明根因是「Currency 全局建模成 double」，范围远超组合表一处**：标量 ByRef 回写方向对但有精度漂移（133.4567→133.457）、括号强制 ByVal 未生效、ByRef Currency 数组回写错（2 vs 2.2）、Currency 装进 Variant 打成 `Double/VT_R8(5)` 而非 `Currency/VT_CY(6)`。→ 真正的 ByRef Currency 修复需走设计 §4 选项 ii（Currency 建成 64 位定点，跨类型大改），非本专项。**✅ 2026-12-19 刀 #461 已修（无需选项 ii）**：`ai/probes/currency_byref_abi` 真机钉死槽 ABI=`i64*` 后，v6t 组合表与 typelib-sink 桩都做 **边界适配**（槽 `__int64*`/`int64_t*` + `vb6_CurrencyUnscale/Scale` 折进折出 + CY propget 回读），模块级继续走 b459 的 double 建模——跨类型大改仍不需要；只剩跨接口 ParamArray / Variant-by-ref 另论。详见 §13.11。
  3. **x64 组合表 ABI** — ✅ **已验（2026-12-17）**：`CTimer.cls` `#If Win64` 分支 shellcode 反汇编 = `mov rax,[rcx]` / `call [rax+0x38]`（**槽 7**，7×8=0x38），args rcx=this / rdx=Key / r8=`imul …,10000` 的 Currency i64，末尾 `add rsp,0x38; ret`（caller-cleanup）。与本实现逐条吻合：组合表是 `void*[]`（x64 index7 = 0x38）、trampoline `(void* self,BSTR,__int64)` 在 MS x64 ABI 即 rcx/rdx/r8、`__stdcall` x64 忽略、self=shadow→`vb6_ShadowToIface`→ivref。C3 `--arch x64` 真机（exe 机器码 0x8664）：`LABEL1=[CTimerA: 6016]`、进程存活无崩。**注意**：VB6 无 64 位运行时，`#If Win64` 分支在真 VB6 里是死代码（仅 VBA7 64 位宿主激活），无 VB6 x64 参考 exe 可比，此项验的是「C3 x64 分支编出 + shellcode 命中组合表 + Currency 数值正确」的自洽，不是与 VB6 x64 A/B。
  4. **shadow 生命周期** — ⚠ **已验不回收，量级可控、无硬上限（2026-12-17 计时探针）**：代码无 Release 侧 free（`vb6rtl_compat.c` 只 calloc 不 free），与 `g_vb6VtblStubs` 同口径。实测 x86：80000 个**不同 ivref** 各 ObjPtr 一次 = **5.6s**，再 80000 个（缓存已 80000）= **17.9s**（同计数慢 ~3.2×）⇒ 每次 `vb6_ObjPtrDispatchable` 线性扫 `g_shadowNodes` → **累积 O(N²)**；160000 节点仍 **exit 0 无崩无上限**（realloc 无界增长到 OOM）；节点 = 2 指针（x86 ≈8B + malloc 头）→ ~10 万节点几 MB。**影响判定**：真实 VB6 里接口 ObjPtr 是**低频**（子类化/timer 类几个点），且**同一 ivref 命中缓存**（不重复长）→ 常规 app 缓存只数十项、开销可忽略；只有「对海量**不同**短命接口实例反复 ObjPtr」才会撞 O(N²) 时间 + 几 MB/10万 滞留。属**低风险、非崩溃**残留。**未做（按需）**：接 Release 侧或按 ivref 弱引用回收；或用哈希表替代线性扫描消 O(N²)。
  5. **`vb6_ComIsDispatchable` 视角** — ✅ **已验（2026-12-17，emit + RTL 读实）**：shadow 首字 = 组合表，槽 [0 QI/1 AR/2 Rel/5 gdin/6 invoke] 全是代码函数指针 ⇒ `vb6_ComIsDispatchable(shadow)`（判据 `vb6com_invoke.c:60`：IsWindow=否 + 首字可读 + slot[0,1,2,5,6] 在可执行页）**返回 1，shadow 被误判为「真 IDispatch」**。但喂进晚绑定的实际行为是**优雅失败非内存损坏**：slot[0-2] 是我发的 **shadow-aware 包装**（`vb6_ShadowToIface(self)`→ivref→真 iunk）⇒ AddRef/Release/QI **引用计数回环正确**；slot[3-6] IDispatch 桩 = `gtic` 返 S_OK(*pc=0)、`gti` 返 **E_NOTIMPL(0x80004002)**、`gdin` 返 **DISP_E_UNKNOWNNAME(0x80020006)**、`invoke` 返 **E_NOTIMPL(0x80004001)** ⇒ 任何 `o.Foo` 晚绑定成员名解析 → 438「Object doesn't support…」，`TypeName(o)` → 退化（不崩）。**结论**：#5 最坏 = 静默错值 / 438（与 C3 晚绑定护栏「响亮失败而非 exit」同取向），不是崩溃。**未做（按需）**：若将来要让 shadow 直喂晚绑定也能命中成员，可在 IDispatch 桩里加 `vb6_ShadowToIface` 再委托真对象 QI/GetTypeInfo（本专项不需要，因为已知 subclassing 族都走 PtrToObj/Fix215 还原、不经此路）。
- **下一动作**：~~S3 本机 A/B~~ **S3 已完成**（见 §13）。剩余可选：§12 残留 1–5 深查 / 按需推广到更多手写字节码 demo。

## 13. S3 本机 A/B 收线（2026-12-17，仅本机验收，不入 CI）

- **VB6 参考**（`Desktop\curl\CTimerDemo.exe`，28672B x86）：起进程→EnumChildWindows 4 枚 `ThunderRT6CommandButton`（Label 无窗口，spike §1 已记）→`PostMessage BM_CLICK`「Create CTimer A」→ 等 4000ms→`PrintWindow`→PNG→OCR：**`CTimerA: 4047`** / `CTimerB:`（未点 B）。
- **C3 构建**（`.build\_s0_x86\CTimerDemo.exe`，752640B，blade-438 后 C3.exe）：同样点击流程→**`GetWindowTextW`** 读 `STATIC` 子窗（C3 把 Label 渲成真窗口，spike §1）→多次采样：@4s `CTimerA: 3046`、@6s `CTimerA: 6015` / `6032`；进程存活、无 AV 冒出、Label2 恒 `CTimerB:`。
- **判读**：两侧 `CTimerA: <n>` 中 n 均为「距 StartTimer 的毫秒数」，速率 ≈ **1000ms/秒** 完全一致；单次读数差 ~1000ms 属 tick 相位 × 采样时刻（VB6 采样恰在 tick 4.047s、C3 采样恰在 tick 3.046s）。**功能上 C3 == VB6**，Currency 数值口径 `/10000.0 → double` 正确。
- **不入 CI** 依据：VB6 侧只能 OCR（Label 无窗口 + 本机 Administrator 会话自动化 BitBlt 废帧，spike §1）；真点按钮的整套在 GA 桌面不稳（参 McListBox tabswitch 恒 SKIP 先例）。设计 §6 明确：CI 走 emit-shape + RTL 单元；运行时读数留本机。本刀 CI（GA `49960062951`）已由 `iface_view_authority` + `Emit manifest (shape oracle)` + asm/vbp/… 22 job 覆盖代码形与运行时回归。

### 13.1 探针（`.build` 下，非交付）
- `_s3_ab.ps1`：起两端 exe、`PostMessage BM_CLICK`、C3 侧 `GetWindowTextW`、VB6 侧 `PrintWindow`→PNG。
- `_s3_vb6_4s.png`：VB6 4s 截图（OCR 输入）。
- `_s0_probe.ps1`：C3 单侧采样（现支持 `C3_PROBE_EXE` 环境变量指定 exe 路径，用于切 x86/x64）。
- `_s0_x86\CTimerDemo.exe`：blade-438 后 x86 构建产物。

### 13.2 x64 验证（2026-12-17，仅本机，不入 CI；§12 残留 #3）
- `C3.exe --arch x64` 编 `tests\CTimerDemo` → `.build\_x64\CTimerDemo.exe`（868864B，PE 机器码 **0x8664** 已核对为真 x64；同探针跑 x86 版机器码 0x14c 对照）。
- emit-c：`vb6_vtbl6_ITimer_for_MainForm[]` 的 timer 落 **index 7 = 0x38**；trampoline `vb6_v6t_MainForm_ITimer_timer(void* self, BSTR Key, __int64 ElapsedTime)`；`ObjPtr(Owner)`→`vb6_ObjPtrDispatchable((void*)Owner)`。
- 真机：点「Create CTimer A」→ 观察 6s → **`LABEL1=[CTimerA: 6016]`**、进程存活无崩、Label2 恒 `CTimerB:`。
- **结论**：CTimerDemo 自带的 `#If Win64` 分支在 C3 x64 下经 shadow 组合表 + MS x64 ABI trampoline **分派正确、Currency 数值正确**。因 VB6 无 64 位运行时，无 VB6 x64 参考 exe 做端到端 A/B——本项验的是 C3 x64 自洽（偏移/寄存器/清栈与 shellcode 对齐），非与 VB6 对表。

### 13.3 多方法 / 变 arity 夹具验证（§12 残留 #1/#2，2026-12-17，仅本机验证，不改线 / 不入 CI）
- 夹具（`.build\_b438_arity\`，非交付、未进 tests/ 清单）：`IMath.cls`（5 方法：arity 0/1/2/2/4，含 ByVal + ByRef Currency）+ `MathImpl.cls`（`Implements IMath`）+ `ModA.bas`（`ObjPtr(x As IMath)` 触发 dispatchable）+ `Arity.vbp`。x86 + x64 均 `--emit-c` rc=0。
- **#1 槽位映射（emit-shape）**：`vb6_vtbl6_IMath_for_MathImpl[]` = 0-2 QI/AR/Rel、3-6 IDispatch、**7 m0、8 m1、9 m2、10 m3、11 m4**——顺序递增、与 arity 无关；trampoline 形参逐个匹配各方法签名（`m1(self,int32_t)` / `m2(self,BSTR,__int64)` / `m4(self,uint8_t,int16_t,int32_t,void**)`）。**单接口 arity 变化时映射正确**。
- **#2 ByRef Currency（emit-shape + run）**：`m3(self,int32_t,double* cur)` ⇒ ByRef Currency 发成 `double*`（非 VB6 的 `i64*`）→ 组合表路径**不支持**；运行期裸 ivref 路径 `x.M3(21,c)` 返回 42 正确但回写 c 停 100（期望 101）→ **ByRef Currency 在 C3 基线就脆**（非本刀引入、本刀未改）。
- **判定**：残留 #1 单接口 arity ✅ 通过（跨版本/多接口复合布局仍开放，见 §12#1）；残留 #2 ByRef Currency ⚠ 确证不支持（ByVal Currency ✅）。均为验证，未改任何生产/线/CI。

### 13.4 多接口 `Implements I1, I2` 夹具验证（§12 残留 #1 续，2026-12-17，仅本机，不改线/不入 CI）
- 夹具（`.build\_b438_multi\`，非交付、未进 tests 清单）：`I1.cls`（M1A 0 参 / M1B Long→Long）、`I2.cls`（M2A 0 参 / M2C String+Currency）、`Multi.cls`（`Implements I1` + `Implements I2`，四成员 `I1_M1A/I1_M1B/I2_M2A/I2_M2C`）、`ModB.bas`（`Set a As I1 = New Multi`、`Set b As I2 = o`、各 `ObjPtr`）、`Multi.vbp`。x86 emit-c rc=0，x64 待同法。
- **emit-shape**：两枚**独立**裸表 `vb6_ivtbl_I1_for_Multi` / `vb6_ivtbl_I2_for_Multi` + 两枚**独立**组合表 `vb6_vtbl6_I1_for_Multi[]`（7 m1a/8 m1b）与 `vb6_vtbl6_I2_for_Multi[]`（7 m2a/8 m2c）+ 两条独立注册（各 ivtbl→其组合表）；`ObjPtr(a)`/`ObjPtr(b)` 各发 `vb6_ObjPtrDispatchable`。
- **run**（x86）：`MULTI-P1=True / P2=True / P1NE-P2=True / M1B=105 / DONE`，exit 0。⇒ 两个接口视图各自解析到各自组合表、p1≠p2、普通多方法调用未坏。
- **判定**：多接口「每接口各 mint 一张 dual 组合表（方法@7）」与 VB6 每接口视图布局**结构一致**。
- **✅ VB6 native 反汇编证实（2026-12-17，补）**：另建该 `Multi` 的 VB6 工程（`.build\_vb6probe\`，CRLF 换行、非 VBA7 用 `Long`），`VB6Mini 6.00.9782 /make` → `Probe.exe`(20480B, native) → `dumpbin /disasm`：Sub Main 四处接口调用 vtable 偏移 = `a.M1A→[ecx+1Ch] / a.M1B→[ecx+20h] / b.M2A→[edx+1Ch] / b.M2C→[edx+20h]`。**I1 与 I2 首方法同在槽 7（0x1C）** ⇒ VB6 = per-interface 各一张 dual vtable、非单张拼接，与 C3 组合表逐槽吻合（p-code 不会有这类 `call [reg+off]`，故确认 native）。
- **收敛后真实残留**：仅剩 (a) 非-dual custom 接口（VB6 类接口恒 dual、无样本）与 (b) 跨 VB6 版本 IDispatch 恒定性；(c) class-default 拼接已被反汇编排除。

### 13.5 残留 #1(a) 非-dual 接口验证（2026-12-17，仅本机，不改线）
- 目标：证 VB6 对非-dual custom 接口是否把首方法放槽 3（无 IDispatch）。
- 做法：`.build\_vb6nondual\NonDual.bas/.vbp`（CRLF）——`Private Declare Function GetErrorInfo Lib "oleaut32.dll" (ByVal reserved As Long, pperrinfo As IErrorInfo)`，`Dim ei As IErrorInfo: GetErrorInfo 0, ei: ei.GetDescription s`，`VB6.EXE /make`。
- **结果**：`/make` **挂起**（模态编译错误框，IErrorInfo 在 stdole2/「OLE Automation」里是 restricted/受限，VB6 拒绝早绑定），未产 exe。对照上一步 `Multi`（dual）能正常 `/make` ⇒ VB6 无问题，是**非-dual TLB 接口不能作为 VB6 早绑定/手写字节码目标**。
- **判定**：VB6 作者手接口恒 dual（已两次反汇编证实）+ TLB 非-dual 接口 VB6 不接纳 ⇒ (a) 场景在「VB6 + 手写字节码」真实人群里**构造不出**；C3 组合表固定 dual 布局因此对本人群正确。通用 COM 里非-dual 确为「IUnknown+方法@3」，若将来要支持「外部 TLB 非-dual 接口 + 手写 vtable」需按 dual/non-dual 分流（本专项不做，见 §12#1(a) 与 §9）。
- ⚠ 教训：`VB6 /make` 遇**编译错误弹模态框**会挂起（不像 C3 返回码）——后续 VB6 取证要用**已验证能过编译**的源、且给足超时 + 主动 `Stop-Process VB6` 兜底。

### 13.6 残留 #5（shadow 直喂 vb6_ComIsDispatchable / 晚绑定）验证（2026-12-17，仅本机，不改线）
- 探针：`.build\_vb5_probe\`（I5.cls/C5.cls/Mod5.bas/Proj5.vbp）。emit-c 读 `vb6_vtbl6_I5_for_C5[]` = 0 QI/1 AR/2 Rel/3 gtic/4 gti/5 gdin/6 invoke/7 setx/8 m1b（全代码指针）→ 套 `vb6_ComIsDispatchable`（`vb6com_invoke.c:60`）判据 ⇒ **返回 1**，shadow 被判可分派。
- 桩返回（emit 逐行读）：`gtic`=S_OK/*pc0、`gti`=E_NOTIMPL、`gdin`=DISP_E_UNKNOWNNAME(0x80020006)、`invoke`=E_NOTIMPL；slot[0-2] 是 `vb6_v6tu_*` shadow-aware 包装（→ShadowToIface→真 iunk）。
- **判定**：shadow 被误判 dispatchable 但晚绑定成员访问 → `gdin` UNKNOWNNAME → **VB 438 / TypeName 退化，非内存损坏**；IUnknown 三槽正确回环。即 #5 = 「静默错值/438，不崩」，符合 C3 晚绑定护栏取向。
- 附带发现（**与本专项无关的既有小缺口**）：VB6 级 `Set o As Object = PtrToObj(ObjPtr(x))` 链接期报 `LNK2019: unresolved PtrToObj`（`As Object` 那条 Set 路径把 `PtrToObj` 发成未映射名）——非 blade-438 引入，不影响 #5 的确定性判定（#5 由表内容+谓词+桩返回值这些编译期事实定死），留作日后单独看的一枚线外小账。

### 13.7 残留 #4（shadow 节点不回收的累积/上限）验证（2026-12-17，仅本机，不改线）
- 探针 `.build\_vb4_probe\`（I4/C4/Mod4/Proj4，**`--arch x86`**——注：默认 x64 下探针用 `Dim p As Long` 接 64 位指针触发 **VB 运行时错误 #6 Overflow**，改 x86 或 `LongPtr` 即可，属探针写法非产品）。用文件日志（`Open/Print/Close`）绕开「重定向 stdout 块缓冲 + 非零退出丢缓冲」。
- **计时**：`objptr 80000 distinct(冷) = 5609 ms`；`objptr 80000 more(缓存已80000) = 17890 ms`（同计数慢 ~3.2×）⇒ 每次 `vb6_ObjPtrDispatchable` 线性扫 `g_shadowNodes`，累积 **O(N²)**。`160000 节点仍 exit 0 无崩无上限`（realloc 无界到 OOM）。节点 = 2 指针（x86 ~8B+头）→ ~10 万节点几 MB。`churn 20000 after free = 0 ms` 因同 ivref 命中首缓存项 O(1)，**不**代表回收；「不回收」由 batch1/2 扫描把上一批算进 + 代码无 free 路径证。
- **判定**：#4 = 不回收（无上限、不崩、O(N²) 累积）；真实 VB6 接口 ObjPtr 低频 + 同 ivref 命中 → 常规 app 缓存数十项、开销可忽略；仅「海量不同短命接口实例反复 ObjPtr」才退化。**非崩溃级**，低风险。
- **后续更新（blade-442）**：上述 O(N²) 时间退化已由 **blade-442** 消除——`vb6rtl_compat.c` 把 `g_shadowNodes` 线性数组换成两张指针→指针开放寻址哈希（`g_shadowByIvref`/`g_shadowByRec`，均摊 O(1) 前向+反向）。本机同 80k 规模：冷 **47ms**（旧 5609ms）、再 80k **47ms**（旧 17890ms，两批等速＝缓存规模无关＝真线性）。rec 结构布局不变 → **发码零变化 → 无 emit-manifest bless**；仅嵌入 RTL，故 `c3rtl.rc` 加 re-embed touch + `check_rtl_embedded` 验字节一致；反向由 `tests/b690_form_implements`（B690-SUBCLASS=737）CI 绿覆盖。GA `50018032088` 23/23 → ff-merge dev `fb9589af`。**仍未做**：节点「不回收」（内存滞留，需 Release 侧/弱引用钩子，非本刀）。
- **附带作用域发现（重要）**：探针中 `ObjPtr(arr(i))`（`arr(i)` 是 IndexOrCallExpr）**不走** dispatchable 支（该支按 fix-108c-3 只认 `IdentifierExpr`），回落 `vb6_ObjPtr` 原样返回 ivref → 不经 shadow/组合表。⇒ blade-438 的可分派 ObjPtr **仅覆盖裸标识符接口实参**（`ObjPtr(Owner)`/`ObjPtr(x)`/`ObjPtr(Me 若标识符)` 之类）；`ObjPtr(<表达式>)`/`ObjPtr(o.Prop)`/`ObjPtr(coll(i))` 不接。CTimer 的 `ObjPtr(Owner)` 是标识符 → 生效。若日后要覆盖更宽实参，需扩该支的匹配（本专项未做，属设计内窄面）。

### 13.8 ByRef Currency VB6 真机 A/B（用户提供样本 `Desktop\byref_currency`，2026-12-17，不改线）
- 工程是**纯模块级 ByRef Currency 语义**（无接口/ObjPtr/shellcode），比 §12#2 的「组合表 double*」更贴近根因。C3 副本编（x86，需把 Demo5 一枚**空参 `Debug.Print`** 替成 `Debug.Print ""` 绕开 `vb6_DebugPrint()` C2198——又一线外小缺口）。
- **A/B（数值为准）**：

  | 用例 | VB6 | C3 | |
  |---|---|---|---|
  | ByRef | 133.4567 | 133.457 | ⚠ 回写对，double 精度漂移 |
  | 隐式 ByRef / ByVal | 143.4567 | 143.457 | ⚠ 同上 |
  | d 未回写 / v | 1.5 / 12.5 | 1.5 / 12.5 | ✅ |
  | 加括号（强制 ByVal）| 1 | **11** | ❌ 括号未强制 ByVal |
  | Call AddTen(c) | 11 | 21 | ❌ 被上步带偏 |
  | total/ok | 59.9997 True | 59.9997 True | ✅ |
  | ScaleArr（ByRef 数组）| 2.2 4.4 6.6 | 2 4 6（且分行）| ❌ 数组元素回写 + 尾分号不换行 |
  | Variant 装 Currency | Currency 6 | Double 5 | ❌ VT_CY 未产出 |

- **判定**：#2 实为「Currency 建模 double」的全局问题（精度、括号 ByVal、ByRef 数组、Variant VT_CY 装箱、Debug.Print 尾分号 多处发散），**远大于**组合表那处 `double*`。真修需设计 §4 选项 ii（Currency 建成 64 位定点跨类型改造）——**本专项明确不做**，此样本作为「若日后立项修 Currency」的现成 A/B 靶保留。
- **注（后续更新 2026-12-17）**：上表「括号强制 ByVal」一行（❌）中的**数值标量面**已由 **blade-441** 修复（见 §13.9：PAREN 11→1、CALL 21→11）。`Debug.Print` 空参/尾分号由 blade-439 修。
- **注（后续更新 2026-12-19，账 #305 第59/60刀 b459 / b460）**：本表其余 ❌ / ⚠ **全部转绿**。`tests/byref_currency` 从「emit-shape / compile 守门件」转正为运行期夹具（x64 + x86），按真机逐格钉：ByRef / 隐式 / ByVal = `133.4567` / `143.4567`（Debug.Print 站补了 Currency 档，主人 `vb6_CStrCur`：定点 4 位、去尾零、不受 15 位 Double 口径约束）；ScaleArr = `2.24.46.6`（数组元素回写 + 尾分号；唯一的约定差是 Debug.Print 不仿 VB6 数字的前导 / 尾随空格，所以读回不是 ` 2.2  4.4  6.6 `）；Variant 装 Currency = `Currency/6`（`@` 字面量与 Currency 表达式装箱走 VT_CY）。**模块级** Currency 语义（出字 / 装箱 / 字面量 / 定标）由 b459 修，全类型的数值出字口径（Debug.Print 的 Double / Single 档 + 定点↔指数分界 + Print # 并入同一主人）由 b460 修；真机探针、读数与残留见 **§13.10**。**组合表那一面（§12 / §14.2 的 #2）已由刀 #461 修复**（见 §13.11）——本段最后一句「未动的仍只有组合表」自 2026-12-19 起过时：ByRef Currency 的 v6t 组合表 + typelib-sink 桩边界已按 VB6 原生 CY(`i64*`) 适配并有双 runtime 夹具；仍开放的只剩跨接口 **ParamArray / Variant-by-ref**（不属 CY 边界，另论）。

### 13.9 括号强制 ByVal 缺陷 + blade-441 修复（独立线，非 §12#1 arity）（2026-12-17）
- **澄清编号**：本节「括号强制 ByVal」是 §13.8 用户样本暴露的**独立语义缺陷**（`SubName (x)` 应强制 ByVal），**不是** §12/§14.2 里指 arity 槽位映射的那个「#1」。§13.8 曾把它记为 ❌（`括号 VB6=1 / C3=11`、连带 `Call AddTen 11→21`）。
- **blade-441 修（数值标量窄门）**：Expr 加 `parenthesized`；`parseParenthesizedExpr` 标 `(expr)` 分组；`parser_stmt_assign` 末尾把**语句级带括号裸调用**（`SubName(x)`/`obj.M(x)`，无 `Call`）的位置实参标 parenthesized；`cgen_expr_call_arg_emit.inc` 在 isByRef 且非数组且 parenthesized 且**简单可寻址实参**(Identifier/Member/WithMember)且形参 C 值为**数值标量**(int*/uint*/float/double/bool) 时发 `&(T){x}` 副本地址。A/B(`tests/byref_currency` x86)：**PAREN 11→1、CALL 21→11（对齐 VB6）**，其余不变。
- **踩坑（关键教训）**：**首版门过宽**（凡 `mapType` 无 `vb6_`/`*` 即吃）把 **BSTR/String + Variant 表达式实参**也纳入 ⇒ `&(BSTR){variantExpr}` 绕过既有 Variant→BSTR 转换 ⇒ **VBFlexGrid x86 `C2440 vb6_VARIANT→BSTR` 编译挂**、连带 gui job 红。**收窄到数值标量 + 简单 lvalue** 后 VBFlexGrid build rc=0。⇒ 教训：改动共享 byref 发射路时，BSTR/Variant/Object/数组/UDT 各有引用语义与拥有权，不可统一按「值副本」处理。
- **GA**：run `50011389469` **23/23 全绿**（含此前红的 **Tests (gui)**）；emit-manifest `-Bless` 仅 5 输入变形状，其余 ~1428 零漂移；ff-merge dev `d6e0921d`（台账 commit `8fa120d4`），双端同步。
- **未闭合（另开子刀）**：非数值 byref 形参（String/Variant/Object/数组）的括号 ByVal、数组元素 `Foo(arr(i))` 括号 ByVal（浅拷贝风险）——本刀刻意留原路；`Call AddTen` 的 21 亦属 §13.8 Currency 精度链，未在此刀根修（**2026-12-19 更新**：这一条已由 b459 根修，见 §13.10）。

### 13.10 Currency 与数值出字的真机 A/B + b459 / b460 修复（账 #305 第59/60刀，2026-12-19）

本节是 §13.8 那三条 ❌ 的收口记录。做法与 §13 一致：**先在真 VB6 上采读数，再拿同一份源码过旧 / 新编译器 A/B**；读数本身不入库，结论钉进夹具。

**探针（均 `.temp\` 下，gitignore，不入库）**
- `.temp/cur_real`（371 行）：Currency 的字面量 / 变量 / 表达式 / ByRef / 装箱 / CStr / Str / Print # / Format / 定标。vb6 半用 `VB6.EXE /make` 编出原生 exe，`Print #` 落盘读回；c3 半用 `Debug.Print` 出到 stdout。**注意原生 exe 里未处理的运行时错误会静默退出且 exit code = 0**，所以每行都要包 `On Error Resume Next`——首轮就是死在 `CCur(1E+15)` 的错误 6 上（那是 Currency 的正常值域检查，不是什么怪癖）。
- `.temp/numprobe`（357 行）：Double / Single 的 `CStr` / 裸数（Print #）/ `Str` 三路口径，逐位扫定点↔指数的边界。

**dev `53b5d114` 实测（先测再修）**：§13.8 表里「括号强制 ByVal」「Call AddTen」「Debug.Print 空参 / 尾分号」已被 blade-441 / blade-439 修掉；**仍在**的是：① Debug.Print 站没有 Currency 档——`c + 10@` / `c * k` / `a(0)` / `CCur(d)` / `-c` 一路落到 `vb6_DebugWriteLong((int32_t))` 被截成 `133` / `271` / `1`，被函数名前缀表接走的按 `%g` 打六位 `123.457`；② Currency 字面量被后端 oracle 答成 Double（`TypeName(12.34@) = "Double"`），且不在编译期圈 4 位（`0.00015@` 打 `0.00025`）；③ `vb6_CurrencyScale` 整数部走 double 乘法，≥ 9.0e11 起定标整数偏几十到几百个单位（`100000000000000@` 打 `-2147483648`），真平局远离零（`1.03125@` 打 `1.0313`）；④ `vb6_DebugWriteDouble` 是 `swprintf "%g"`——6 位有效数字 + 小写 e：`2 / 3` 打 `0.666667`（真机 `0.666666666666667`）、`1E+15` 打 `1e+15`、`100000.5` 打 `100000`、`CSng(2) / 3` 打 `0.666667`（真机 `0.6666667`）。

**b459（第59刀）：Currency 的出字 / 装箱 / 字面量 / 定标**
- 出字唯一主人 `vb6_CStrCur` → `vb6_CurScaledTextA`（定点、最多 4 位小数、去尾零、**不受 15 位有效数字约束**：`922337203685477.5807`、`100000000000000`、`123456789012.3456`）。Debug.Print 站补 Currency 档（排在 Double 支之前，因为那一支的 `isDoubleExpr` 是文本前缀判定会先接走）；`wrapToBSTR` / CStr 分派 / `Str` / `Print #` / `Write #` / `Format`（无格式串与「通用数值」）/ Variant 转串全部改问这位主人。
- 字面量档：词法的 `@` 后缀票面在解析点建 `LiteralKind::Currency`，并在**编译期**按十进制串半到偶折成 4 位常量（不是拿 double 去折）；oracle 对它答 Currency ⇒ `TypeName(12.34@)` / `TypeName(c + 10@)` = `Currency`，装箱走 `vb6_VariantCur`（VT_CY）。
- 定标主人 `vb6_CurrencyScale` 两处修正：整数部改在 int64 里放大（不再 `ip * 10000.0`）；小数部改**半到偶**，并用 `fma(fp, 10000.0, -r)` 识别「假平局」——乘积因 double 舍入恰好落在 k+0.5 而真值并不在平局上（`0.00025` → `0.0002`、`0.00005` → `0`，真机 `0.0003` / `0.0001`）。新增 `vb6_CurrencyUnscale` 作为回换主人（`(double)scaled / 10000.0` 在 ≥ 9.0e11 处丢第 4 位小数）。
- A/B（`tests/b459_currency_text`，58 行，x64 = x86）：旧编译器 `T1=133 T2=123.457 T3=271 T4=1 T5=123 T6=-123 T7=123.457 T9=1e+14 T10=9.22337e+14 V1–V4=Double/5 V8=Double L1=0.00025 L2=1.00005 L3=1.23465 L4=5e-05 L5=-1.00005 L6=12345.7 S1–S6/S9=123456789012.346 K1–K3=-2147483648 K4=1.23457e+14 K5=1.0313 K6=-1.0313`；新编译器 58 行与真机逐格相同。`tests/byref_currency` 旧 `133.457 / 143.457 / 143.457 / 246 / Double/5` → 新全中。
- 大探针（321 行版，260 行可比）：旧 113 行不符 → b459 后 61 行 → b460 后 25 行；补进 J 段后的 371 行版同样剩 25 行（全是下面的残留）。

**b460（第60刀）：全类型的数值出字口径**
- 真机规则（`.temp/numprobe` A 段 78 格 / D 段 41 格钉死）：设 P = 有效位数（Double 15 / Single 7），把值舍到 P 位有效数字并去尾零，记 nsig = 剩下的有效数字位数、decpt = exp10 + 1，则 **定点 ⇔ decpt ≤ P 且 nsig − decpt ≤ P（小数点后需要 ≤ P 位），否则指数（大写 E + 至少两位）**。边界各对一格：Double `0.000123456789012` 定点 / `0.0001234567890123` → `1.234567890123E-04`、`0.000012345678901` 定点 / `0.0000123456789012` → `1.23456789012E-05`、`0.123456789012345` 定点 / `0.0123456789012345` → `1.23456789012345E-02`、`1E-15` 定点 / `1.5E-15` 指数、`999999999999999` 定点 / `999999999999999.9`、`1E+15` 指数；Single `0.0001234!` 定点 / `0.00012345!` → `1.2345E-04`、`0.0000001!` 定点 / `0.00000001!` → `1E-08`、`1234567!` 定点 / `12345678!` → `1.234568E+07`。
- 改前 C3 里**有两份实现、各错一半**：CStr 一路的 `vb6_NumToBSTRDefault` 按「指数区间 [-15, 14]」判（C30-10 那轮只量了 `1E-5` / `1E-15` 这种只有 1 位有效数字的值），对「数值小 + 有效数字多」判错——`CStr(0.000123456789012345)` 打定点、`CStr(1E-20!)` 打 21 位小数；Print # 一路的 `vb6_file_fmt_number` 是「最短往返」搜索，指数分支用 `%.*g`（`%g` 对指数 -1..-4 自己又选回定点）、定点支不剥尾零、`floor(log10())` 在 10 的幂下方差一位——`Print # 0.0001!` 打 `0.00010`、`Print # 0.0123456789012345` 打定点。
- 修：主人收成**一个** `vb6_NumToTextA`（窄字符核心），`vb6_NumToBSTRDefault`（CStr / Str / Format 的 BSTR 出口）、`vb6_FileNumText`（Print # / Write #）、`vb6_DebugWriteDouble` / 新增 `vb6_DebugWriteSingle`（Debug.Print 片段，栈上出字不铸 BSTR）都调它。Debug.Print 站在 Currency 档之后、Double 支之前补 **Single 档**（以前 Single 变量 / 表达式被 Double 支的 `isDoubleExpr` 接走）；`vb6_DebugWriteSingle` 实参按 double 传——float → double 是精确拓宽，而 Single 参与的算术在发码侧本来就留在 double 里算，**不在出字处再 `(float)` 截一次**（那是二进制 24 位 + 十进制 7 位两次舍入，相对精度同量级，偶发翻第 7 位）。
- 顺带修 `Str` 的 64 位整数档：LongLong / ULongLong 落 `vb6_Str(int32_t)` 被截成 32 位（`Str(999999999999999)` 打 `-1530494977`，而同值的 `CStr` 是对的）→ `vb6_StrLongLong` / `vb6_StrULongLong`（与变体位 `vb6_StrV` 的 VT_I8 一格同文）。
- A/B（`tests/b460_debugprint_number`，151 行 + 收尾，x64 = x86）：旧编译器 **106 行不符**（`D02=0.666667 D04=1e+15 D17=1.23457e+06 H01=0.666667 D24=0.333333 R02=0.000123457 K02=[0.0001234567890123] K05=[0.0000000000000015] K09=[0.00000000000000000001] P13=[ 0.00010 ] L04=[-1530494977]` …）→ 新 **0 行**。`.temp/numprobe` 357 行：旧 99 行不符 → 新 6 行（全是残留 4 的字面量定型）。期望值里 143 行是真机读数；L 组 8 行（`Str` 的 LongLong / ULongLong 档）VB6 没有对应类型，钉的是本仓自己的 64 位整数语义。
- 爆炸半径：`Debug.Print` 的浮点出字从 `%g` 六位改成 15 / 7 位，理论上会动到全语料每一行浮点 Debug.Print。扫过 `run_tests.ps1` 的针与 211 份期望文件：**没有一条期望依赖六位截断或小写指数**（6 位有效数字的针全是 Currency / Format / `|` 拼接走 CStr 的精确短值），所以既有期望零改动；发码形状变（每一行 Single 的 `vb6_DebugWriteDouble((double)(x))` → `vb6_DebugWriteSingle((double)(x))`）由 emit-manifest bless 登记。

**残留（都不在本两刀内，按需另开）**
1. **16 位票面的 Currency 字面量过不了 double 载体**：`123456789012345.6789@` 打 `…6719`（真机 `…6789`）、`100000000000000.0001@` 打 `100000000000000`（真机 `.0001`）、`Format(cu, "0.0000")` 对大值丢第 16 位——这是 §4 选项 ii（Currency 建成 64 位定点）才能根治的那一层；15 位以内全对。
2. **字符串 → Currency 走 double**：`CCur("0.00015")` → `0.0001`（真机 `0.0002`）、`cu = "…"` 发的是 `vb6_Dbl_AssignFromBSTR`、`CCur("lit")` 是 `vb6_CCur(vb6_NumVal(…))`；真机是 `VarCyFromStr` 的十进制半到偶。探针 B31 / I01 / I06–I12 / I45 / I48 / I51。
3. **§11.165 溢出边界**：`.5807` / `.5808` 两档真机都正常，C3 都 raise 6（B28 / B29 / E03 / I52 / I55）。
4. **票面溢出 Long 的无后缀整数字面量定型**：`1234567890123456` 真机判 Double（`1.23456789012346E+15`），C3 判 LongLong（`1234567890123456`）；连带 `-2147483648` 在 C3 是 LongLong 而不是 Long。字面量定型是全语料级的事，没动。
5. **Debug.Print 站每一片都不回收**：字面量片是 `vb6_DebugWriteBSTR(vb6_BSTR_FromStr(L"…"))`、转换片是 `vb6_DebugWriteBSTR(vb6_CStrXxx(…))`，`vb6_DebugWriteBSTR` 不放实参——这一站的既有约定，b459 的 Currency 档只是沿用；要治得整站改成 hoist + free（仓里 `_dbg_com_bstr` 那个样子），会动 K5 快照，另议。
6. **DI 桩里的 Currency 换算**（PD 第十刀那 14 枚，`llround(v*10000)` / `raw/10000.0`）与 `vb6_CurrencyScale` 的「半到偶 + 整数定标」不是同一口径，只在平局点分叉；桩族是生成文件，要改得从 canonical session 重生成。
7. **PD 第十刀的动态（非桩）Declare Currency x64 ByVal 缺口**原样挂着，本两刀没碰 Declare 边界。

### 13.11 组合表 / typelib-sink 的 ByRef Currency = CY(`i64*`) 边界适配（账 #305 第61刀 blade-461，2026-12-19）

- **标准答案先行（探针，非推断）**：`ai/probes/currency_byref_abi/`（`ModProbe.bas` + `IAcct/CAcct` 接口对）在 **VB6Mini 真机**（`/make` 原生 exe + IDE 两路）实测：Currency `1.2345@` 的 8 字节在 **本地存储 / ByVal 形参 / ByRef 形参 / 接口 vtable 调用** 四个位置全是 `0000000000003039`（=12345，scaled i64/VT_CY），当 double 解读是 `6.099E-320` 乱数；ByRef 回写、接口 `+100@` 往返精确（`00000000000F7279`）；顺带钉 `CCur(1E+15)` 原生即 Err 6。**⇒ ByRef Currency 的槽 ABI 是 `i64*`，`double*` 是错的**——§12#2 的假设从「推理稳定」升级为真机实证。
- **修（四处发码，全在既有边界函数内）**：
  1. `cgen_iface_vtbl.cpp` `emitVtbl6Shadow`（v6t 组合表）：形参新增 ByRef Currency 档 `__int64*`，桩体 `vb6_CurrencyUnscale(*p)` 折进本地 double、转调 `vb6_iimpl_*`、出桩 `vb6_CurrencyScale` 写回（有返回值槽先落 `__br461` 再写回）；**无 ByRef CY 形参的槽逐字节不变**（ByVal 档沿用 438 刀）。
  2. `tvParamCType`（typelib-sink 桩 + 契约 typedef 同源）：CY 形参 `→ int64_t`（ByVal）/ `int64_t*`（ByRef），替换原先经 `mapType` 落 `double/double*` 的路径。
  3. B3d 方法桩：转调用实现体前折进、返回后写回（同上口径）；B3c propget：CY retval 经 `*(int64_t*)value = vb6_CurrencyScale(prop_get(me))` 交回原生定点。
  4. `cgen_util_raw_vtable.cpp` raw 客户端 propget hidden-out：`returnType==Currency` 读回走 `vb6_CurrencyUnscale`（补上 CY getter 的另一半；此前 visible in/out 的 `vb6_RawArgCur`/postActions 已具备）。
- **双 runtime 靶（进 CI）**：`tests/b461_vtbl_cur_byref`（`.cls` 接口 + `ObjPtr` → v6t shadow，原生 host `b461host.c` 按 `(int, CY*)` / `(CY, CY*)` 调槽 7/8：`M3_OUT=180000 / M4_OUT=125000 / REF_DELTA=1 / VBV=6`——修前 host 的整数值位形被按 IEEE-754 误读、回写写脏）；`tests/b461_tv_cur_sink`（`D:\Windows Kits\10\...\midl.exe` 造纯 vtable `b461_sink.tlb`：`M3([in] long,[in,out] CY*) / propget Amt(CY) / S4([in] CY,[in,out] CY*)`，`Declare` 交规范薄指针 + `b461shost.c` 真 QI{9B610002-…} + 槽调用：`M3_OUT=180000 / AMT_OUT=72500 / S4_OUT=125000`）。另两形状门 `b461_v6t_cur_shape` / `b461_tv_cur_shape` 锁 `__int64*` / `int64_t*` + Unscale/Scale 桩体、禁 `double*` 回归。
- **零漂移实证**：bless 读数「改写 0 / 新增 4」——WebView2 族（无 CY 成员）、b451/b458 全对、211 份既有期望逐字节不变；GA run（见台账第61刀行）全绿后，§14.2 的 #2 只剩 **跨接口 ParamArray / Variant-by-ref**（非 CY 边界，另行立项）——**该项已由第62刀a 收口边界桩半边，见 §13.12**。

### 13.12 Variant / ParamArray 的 v6t + typelib-sink 边界（账 #305 第62刀a blade-462a，2026-12-19）

承 §13.11，把组合表/sink 桩族剩下的两类形参收口（同「探针先行」纪律）：

- **真机铁证**：
  1. VB6Mini 原生 `b462vb` + `dumpbin /disasm`：`VByRef: lea ecx,[x]; push ecx`（VARIANT*，与 C3 现行一致）；**`VByVal: sub esp,10h 构 16B 临时后 push 指针`**（VB6-native 的 ByVal Variant 也是**指针 wire**，非 MIDL 式 16 字节 struct 入栈）；**`PA: push &psa`（LPSAFEARRAY* 双指针）**。
  2. 自研 ITypeLib dumper 对 midl 造 tlb 钉 MIDL 侧：裸 `[in] VARIANT` = struct 按值；`[in,out]/[retval] VARIANT*` = `PTR→VT_VARIANT`；`SAFEARRAY(VARIANT)*` = `PTR→VT_SAFEARRAY(0x1B)+FOPT`；wqweto `VBWebView2Impl.tlb`（IVbCollection Add/Item）全走 `PTR→VARIANT` 指针链。
  ⇒ 两域**各配各的 caller 群**：v6t 按 VB6 wire（全指针），typelib-sink 按 MIDL 绑定（struct 按值 + 双指针数组）。
- **修**：parser 补 `isParamArray`/`isVariantRef`（`TypelibSinkParam` 同步、driver 传递；wqweto 型指针链不得降 struct）；`tvParamCType` 裸 Variant 按 `isByVal` 分档（修此前恒发 `vb6_VARIANT*` 的 MIDL-struct 错位）、PA→`SAFEARRAY**`；B3d PA 解层转调（`vb6_PA_*` 主人接手，callee 销毁=VB6 惯例）；B3c 新增 **Variant propget retval** 档直写槽；v6t trampoline：ByVal Variant `vb6_VARIANT*`+`vb6_VariantEmpty()` 拷入、PA `SAFEARRAY**` 解层、ByRef 直传保持。
- **靶（全进 CI，runtime+shape）**：`tests/b462_v6t_var_pa`（`b462vhost.c` 按 VB6 wire 调槽 7/8/9：`VRAW=WROTE / SNAP=V2.5|9 / REF_DELTA=1`）；`tests/b461_tv_cur_sink` 扩 VR/VB/PA（`b461shost.c` 按 MIDL wire：`VR_WRITE=1 / SNAP=2.5|102`），b461 原 M3/AMT/S4 三针零回归；形状门 `b462_v6t_varpa_shape` / `b462_tv_varpa_shape` 钉新线形并禁旧错形回潮。
- **GA**：run 50460692763 红仅常规两格 → bless 892a5c13（**改写 2 / 新增 2 / 存量 0**；b189 等命中只是普通模块函数，不在 v6t 成员上）→ run **50462362286 全绿**。
- **本刀刻意未动（= 462b 立项，已于第63刀 blade-462b 收口，见 §13.13）**：`.cls` **直调路径 caller 侧**——recon 实证 `o.VByVal 9` 发裸 int 进 `vb6_VARIANT` 形参（C2440）、`o.PA 4,5` 按散参发 `vt->pa(o,4,5)`（原型 arity 不符）。修向：`ivrefVtableCall`（cgen_iface_vtbl.cpp:1860 一带）接 `vb6_VariantFromValue` 装箱 + 复用 `cgen_expr_call_named_args.inc` 现成 `vb6_PA_Create/PA_Set*` 打包链；raw 客户端补同两档。§14.2 #2 的「边界桩」半边已由 462a 收口，462b 收「caller」半边。

### 13.13 `.cls` 直调 caller 侧的 Variant/ParamArray（账 #305 第63刀 blade-462b，2026-12-19）

承 §13.12 收「caller」半边。**目标域 = 薄 vtable（工程内 Interface，`.cls` 直调 `o.M args`），非 462a 的 VB6 组合线/typelib-sink**。薄 vtable 槽原型由 `ivParamDecls→makeParamCType` 铸：ByVal Variant=`vb6_VARIANT`（按值）、ParamArray=`SAFEARRAY*`（单参吞变长尾）、ByRef=`T*`。此前 `ivrefVtableCall` 把 `emitExpr` 裸文本直塞 ⇒ `o.VByVal 2` 发 `vbyval(o,2)`（C2440）、`o.PA 7,8,9` 发 `pa(o,7,8,9)`（C2198 arity）。

- **修**：① byval-variant caller 侧内联 `vb6_VariantFromValue(a)`（`vb6_VARIANT` 输入走 Fix 024 恒等档，纯表达式安全）；② ParamArray 把 `named_args.inc:313~526` 打包体**逐字节搬到唯一主人 `packParamArrayTail`**（CCodeGen 成员，落 cgen_expr_call.cpp），named-args 段与 `ivrefVtableCall` 共用同一主人（复用现成 `vb6_PA_Create/Set*` 链，非另立）；③ com_bind 两 ivref 臂传 `&node.positional`/`&node.omittedArgs`；④ `check_variant_unbox.ps1` R6 扫描目标从 `named_args.inc` 挪到 `packParamArrayTail`（判据不变，加反钉 nullptr AST 半）。
- **零漂移实证**：stash 前后 b458 module-PA emit 逐字节相同（5676B）——抽取字节保留；全仓唯一 ivref byval-variant/PA 直调只有新靶 ⇒ bless「改写 0 / 新增 2 / 退场 0」。
- **靶（全进 CI，runtime+shape）**：`tests/b462b_cls_direct_var_pa`（I4/C4/mod462b + B462C.vbp，`Sub Main` 直调薄 vtable：`VR=WROTE` ByRef 写回 / `SNAP=VB=2/4/2/6` ByVal 装箱 VT_I4=2 + PA 打包 a(0)=4,UBound=2,a(2)=6），x86+x64 全过；形状门 `b462b_caller_varpa_shape`（present `vb6_VariantFromValue`/`vb6_PA_Create(3)`/单 `pa(o,_pa_0)`，absent 旧 `vbyval(o,2)` 与 `pa(o,4,5,6)`）。
- **正交缺口（已由第64刀 blade-463 收口，见 §13.14）**：`gN = <Variant 表达式>` 模块全局 Variant→Long 赋值缺隐式折算（C2440），462a 的 b462_v6t 用类私有字段 `mN` 躲过；本靶当时 PA 结果改用 `CStr(...)&...` 落 String 全局避开（不混进 462b 的 caller 面）。
- **GA**：首跑 50466984580(fix) 红常规两格 → bless 5a06b7b7（改写 0 / 新增 2 / 退场 0）→ 二跑 50468433850 仅 R6 variant_unbox（主人挪落点）红 → 修门 f5b6628a → **GA run 50470908109 = 23/23 全绿**。github+gitcode 同步。**至此 §14.2 #2「跨接口 Variant/ParamArray」边界桩（462a）+ caller（462b）两半边全收口**。

### 13.14 跨模块全局写 `Mod.x = <Variant>` 的隐式折算（账 #305 第64刀 blade-463，2026-12-19）

承 §13.13 的正交缺口，独立一刀。**根因（throwaway 探针 b463probe 钉死）**：`cgen_assign_stmt_special.inc` 的 `Module.var` 支路（LHS 是跨模块限定 `Mod.x`，发码带 `/* Module.x */` 注释）此前一律裸发 `x = <valExpr>`；当 valExpr 是 `vb6_VARIANT` 而目标是 Long/Integer/Double/Single/Currency/Date/Boolean/String/LongPtr/Object 时全 **C2440**。对照：**同模块裸 `gN = <Variant>`（IdentifierExpr 目标）与局部/类字段**走 `cgen_assign_value_sem.inc` 那条主人**早已正确折算**（Double→`vb6_Dbl_AssignFromVariant`、Boolean→`vb6_Bool_AssignFromVariant`、String→`vb6_BSTR_AssignFromVariant`、Single→`vb6_VariantToDouble`、Currency→`vb6_CCur(vb6_VariantToDouble)`、Date→`vb6_CDate`、LongPtr→`vb6_VariantToLongPtr`、整型族→`narrowCheckAssign(vb6_VariantToLong)`）——只是跨模块限定那一支在 special.inc 提前 return 绕过了 value_sem。

- **修**：special.inc 那支按 `memSym->type` 逐族发**与局部主人同款**出口；`memSym` 从原 `isBstrVar` 的 `if(!isBstrVar)` 内层块上提复用（isBstrVar 判据一字不变）。整型族过 `narrowCheckAssign`（成为第 4 枚窄化store站）。
- **安全谓词与 value_sem 同口径**（`isVariantSlot(valExpr, value)` 文本为主 + 裸标识符补问 `knownVariantVars_` + 末了反钉 `isScalarComReadText(valExpr)`，§11.137/§11.139 纪律：信已经发出来的文本，不信声明）⇒ 只接管「此前必 C2440」的组合。
- **零漂移实证**：b458 emit stash 前后逐字节相同（5676B，跨 462b+463）；标量/字面/非-Variant 串仍裸发；bless「改写 0 / 新增 2 / 退场 0」。
- **门**：R15c `narrowCheckAssign` 站点计数登记 3→4（赋值两腿 + With + module-var-leg，`check_implicit_cstr_station.ps1`）。
- **靶（全进 CI，runtime+shape）**：`tests/b463_xmod_var_assign`（类方法 `Fill(ByVal v As Variant)` 写 `mm.gD/gS/gL`：`D=7 S=7 L=14`，含 Double←Variant / String←Variant / Long←`v*2` 变元式），x86+x64 全过；形状门 `b463_xmod_var_assign_shape`（present 三族折算出口，absent 旧裸发 `gD = v;` / `gL = (vb6_VarMulV(...));`）。
- **构建坑（复用）**：改 `.inc` 片段后 ninja 常不重编父 `.cpp`（依赖漏记，与 PCH 同类）→ 必须 touch 父 `.cpp`（本次 cgen_assign.cpp），否则用陈旧 obj、改动看似无效（本刀首两轮 emit 未变即栽在此）。**根因 + 兜底工具见 §13.15**（本机 MSVC 仅中文 2052、无英文 1033 MUI → ninja `deps=msvc` 解析不了中文 `注意: 包含文件:` → 全部 `.cpp.obj` `#deps=0` → 头/`.inc`/PCH 类头改动一律不触发依赖 TU 重编）。诊断/强修脚本：`pwsh scripts/check_stale_build.ps1 [-Fix [-Build]]`。
- **GA**：50476185043(fix) 红 3 格（含 compile#2 R15c）→ 登记门 68e57e6c 红常规两格 → bless 737a89f7 → **GA run 50478695926 = 全绿**。github+gitcode 同步。**至此 §14.3 #2 残留（跨接口 Variant/ParamArray + 模块全局 Variant→标量折算）全清**。

### 13.15 本地增量构建「改了没生效」的根因与兜底工具（账 #305 第64刀 附带，2026-12-19）

本会话多次遇到：改了共享头 / `.inc` 片段 / PCH 里的类头（`cgen.hpp`→`cgen_helpers.inc`），`build.bat` 却用**陈旧 obj**——报「no matching member / 不是 CCodeGen 成员 / 找不到标识符」级联，且编译器把声明指到**编辑前**的行号。touch 头文件也无效。

- **根因（实测坐实）**：`ninja -t deps <obj>` 显示所有 `cgen_*.cpp.obj` 的 `#deps=0`。CMake+Ninja 对 MSVC 用 `deps = msvc`（见 `.build/CMakeFiles/rules.ninja`）记录头依赖，靠解析 cl 的 `/showIncludes` 横幅；ninja（本机 1.10.2，且非英文支持至今未落地）**只认英文** `Note: including file:`。本机 MSVC 只有 **2052(中文)** 语言资源、无 **1033(英文)** MUI（`cl` 同级目录只有 `2052/`），输出「注意: 包含文件:」匹配不到 → 依赖恒 0。`VSLANG=1033` 无效（无英文包，落回 2052）。**复现**：只 touch 一个 `.inc` → 裸 `ninja vb6c3-cgen` 直接 `ninja: no work to do`。
- **影响面**：仅本机（中文 MSVC）的**增量**构建；CI（英文 MSVC + clean checkout）与全量构建不受影响。
- **兜底工具（opt-in，不改 build.bat/CI）**：`scripts/check_stale_build.ps1`
  - `pwsh -File scripts\check_stale_build.ps1` → 诊断（采样 `.cpp.obj` 的 `#deps`；任一为 0 或普遍 <20 → 判失效，exit 1；全 >=20 → 可信，exit 0 no-op，健康机器自动跳过）。
  - `... -Fix` → 只 touch mtime（全部 `src/**/*.cpp` + 各 target 的 `cmake_pch.hxx`），不删任何文件；下次 ninja 必重编 PCH 与全部 C++ obj。**实证**：`-Fix` 后 `ninja` 从「no work」变「[129/129] Linking C3.exe」。
  - `... -Fix -Build` → 再顺带跑一次 `build.bat`。
- **彻底修（需本人操作）**：给 VS2019 装英文语言包（出现 `1033/` MUI）后，在构建环境 `set VSLANG=1033` → cl 出英文横幅 → ninja 正常记录头依赖 → 增量自愈，无需兜底。
- **临时手操（无脚本时）**：改过头/片段后，touch 受影响的父 `.cpp`（`.inc` 是某 `.cpp` 体内 `#include` 的片段）或直接删该 obj 再 build。

---

## 14. 专项闭环总结（S0–S3 + 残留 #1–#5，2026-12-17）

**总判定：✅ 已闭环。** 路线 B 落地并经 GA 全绿（`49960062951`，23/23）+ 本机真机 + VB6 native 反汇编三重取证。CTimerDemo（x86 + x64）端到端分派正确、Currency 数值正确；subclassing/COM 派发/UC 全零桩零回归。

### 14.1 阶段
| 阶段 | 结论 | 证据锚点 |
|---|---|---|
| S0 P0 实证 | 钉死三事实 + 更正初判（非全零桩/非 call 0；实为 ObjPtr 返裸 ivref、C3 timer@+0x0C vs VB6@+0x1C、回调被派发但野 call 被 SEH 吞） | spike §8/§9；本稿 §2 |
| S1 Currency | 并入 S2（选项 i：trampoline 收 i64 /10000 转 double） | §4；§12 |
| S2 落地 | blade-438：`vb6_ObjPtrDispatchable`/`vb6_ShadowToIface`/`vb6_RegisterVtbl6` + 每(类×接口) VB6 组合表(方法@7) + AddressOf 桩/Fix215 还原；**不动** vb6_ObjPtr/UC桩/裸接口表；emit-manifest 32 行、`iface_view_authority` 集合序修 | §3.A/§12；GA `49960062951` |
| S3 本机 A/B | VB6 `CTimerA:4047@4s`(OCR) vs C3 `6015@6s/3046@4s`，速率同 1000ms/s、Currency 一致；不入 CI | §13 |

### 14.2 残留
| 残留 | 状态 | 关键证据 / 边界 |
|---|---|---|
| #1 arity 槽位映射 | ✅ | 单接口 5 方法(arity 0/1/2/2/4)：组合表 7..11 顺序、与 arity 无关 |
| #1 多接口 per-interface | ✅ | `Multi Implements I1,I2`：各一张组合表，方法各@7；**VB6 native `/make`+`dumpbin` 证实 a.M1A/b.M2A 都 [reg+1Ch]** |
| #1(c) class-default 拼接 | ✅ 排除 | VB6 反汇编=per-interface 非单张拼接 |
| #1(a) 非-dual 槽3 | ✅ 对 VB6 人群不可达 | VB6 手接口恒 dual；TLB 非-dual(IErrorInfo) VB6 拒绝早绑定(/make 模态挂) → 造不出该场景 |
| #1(b) 跨版本 | ⚠ 未实测 | 本机仅 VB6 6.00.9782 一枚；据 vba6 后端设计推定 dual 布局稳定 |
| #2 ByRef Currency | ✅ 已适配（刀 #461, 2026-12-19） | 探针真机钉槽 ABI=`i64*`（§13.11）；v6t 组合表 + typelib-sink 桩边界 `__int64*`/`int64_t*` + Unscale/Scale 折进折出 + CY propget 回读；双 runtime 靶 `tests/b461_vtbl_cur_byref` / `tests/b461_tv_cur_sink` 全中（180000/125000/72500）；历史：组合表曾发 `double*` 不支持（本行旧状）。模块级 ByRef Currency 已由 b459 修（§13.10）。**跨接口 Variant/ParamArray：边界桩半边（刀 #462a, §13.12：v6t 全指针 wire + sink MIDL 绑定 + `SAFEARRAY**` + Variant retval）+ caller 半边（刀 #462b, §13.13：薄 vtable `.cls` 直调 byval-variant 装箱 `vb6_VariantFromValue` / PA 打包复用 `packParamArrayTail`，靶 b462b 两 arch 全中，GA 50470908109 全绿）已全部收口** |
| 括号强制 ByVal（独立线，非 #1）| ✅ 数值标量面（blade-441）| `SubName (x)` 数值标量发副本地址，PAREN 11→1/CALL 21→11；BSTR/Variant/Object/数组/元素 刻意留原路（§13.9）|
| #3 x64 ABI | ✅ | C3 x64(machine 0x8664) `LABEL1=CTimerA:6016`；shellcode call[rax+0x38]=组合表 index7 |
| #4 shadow 不回收 | ⚠ 时间已优化/内存仍保留 | **blade-442**：反查换指针→指针哈希，O(N²)→O(1)（本机 80k 冷 5.6s→47ms、再80k 17.9s→47ms）；「不回收」语义未改（无 Release 侧钩子）|
| #5 直喂 ComIsDispatchable | ✅ 不崩 | shadow 被误判 dispatchable，但 IUnknown 槽 shadow-aware 回环正确、IDispatch 桩→438/退化非内存损坏 |

### 14.3 已知的实现边界（设计内，未做，按需另议）
1. **可分派 ObjPtr 仅覆盖 IdentifierExpr 实参**（`ObjPtr(裸接口变量)`）；`ObjPtr(表达式)/属性/元素` 回落原 vb6_ObjPtr（§13.7）。
2. ~~**ByRef Currency / ParamArray / Variant-by-ref 不适配**（只 ByVal Currency）（#2）~~（2026-12-19 更新：模块级 ByRef Currency 已修，b459，§13.10；**接口组合表 / typelib-sink 的 ByRef + ByVal + propget CY 已修，#461，§13.11**；**跨接口 ParamArray / Variant-by-ref 已全修：边界桩半边 #462a §13.12 + `.cls` 直调 caller 半边 #462b §13.13（GA 50470908109 全绿）；跨模块全局写 `Mod.x = <Variant>` 的隐式折算已修，#463 §13.14（GA 50478695926 全绿）**。）
3. **跨 VB6 版本、非-dual TLB 接口**未经验证（前者环境受限、后者 VB6 不可构造）（#1 b/a）。
4. **shadow 节点无回收**（内存滞留；O(N²) **时间**已由 blade-442 哈希索引消除，§13.7；「不回收」语义保留，如需再省内存可接 Release 侧回收）（#4）。
5. 线外小账：`Set o As Object = PtrToObj(...)` 的 LNK2019（与本专项无关）（§13.6）。
6. **括号强制 ByVal 仅数值标量面**（blade-441，§13.9）；非数值 byref 形参（String/Variant/Object/数组）与数组元素 `Foo(arr(i))` 的括号 ByVal 未做（浅拷贝/双释放风险，另议）。

### 14.4 一句话
可分派 ObjPtr / VB6 组合 vtable 作为**独立架构专项**，已在不破坏扫描桩族与 COM 派发、经全量 CI 绿 + 真机 + VB6 反汇编三证的前提下**闭环**；剩余项均为「已知边界 / 低风险 / 环境受限未测」，非缺陷，若需要各自另开子刀。

### 14.5 探针/产物索引（均 `.build\` 下，gitignore，非交付/不入 CI）
`_s0_*`(S0 live)·`_s3_ab.ps1`/`_s3_vb6_4s.png`(S3 A/B+OCR)·`_b438_arity\`(arity)·`_b438_multi\`(多接口)·`_vb6probe\`(VB6 native 反汇编)·`_x64\`(x64)·`_vb5_probe\`(#5)·`_vb4_probe\`/`_vb4_steps.log`(#4)·`_b441_fix\`/`_b441_flex\`(§13.9 blade-441 括号ByVal + VBFlexGrid 回归复验)·`_b442_probe\`/`_b442_steps.log`(§13.7 blade-442 shadow 哈希计时+稳定/唯一)。
