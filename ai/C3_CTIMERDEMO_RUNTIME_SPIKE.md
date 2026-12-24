# CTimerDemo 运行时对齐 · 可行性 spike（只读，未改任何代码）

- 日期：2026-12-17 · 关联：blade-437（dev tip `f743e080`，编译层已收口）、账 #305
- 目标：评估让 VB6 demo `CTimerDemo`（`Downloads\Compressed\CTimerDemo`，参考 exe `Desktop\curl\CTimerDemo.exe`）的**运行时**在 C3 下与 VB6 行为一致，需要改动哪些点、回归面多大、能否进 CI。
- 结论先行：**不作为 blade 实施**。该 demo 的运行时分派依赖 VB6 对象 vtable 的精确字节布局 + 可分派 ObjPtr，与 C3 现行「ObjPtr 返回全零安全扫描桩」的设计**根本冲突**，且叠加 Currency 建模为 double 的错配。属架构级、高回归面、且难做确定性门禁的改造，不建议为单个手写字节码 demo 去动。

---

## 1. A/B 事实（PrintWindow + OCR，功能口径）

| 动作 | VB6 参考 | C3 构建 |
|---|---|---|
| 点 `Create CTimer A`（Interval=1000）4s 后 | `CTimerA: 4000` | `CTimerA:`（无数字） |
| 点 `Create CTimer B`（+MsgBox） | `#32770` 出现 | `#32770 "CTimerDemo"` 出现 |

→ **按钮→`Command3_Click`→`VBA.MsgBox` 在 C3 是通的**（`PostMessage BM_CLICK` 对 C3/VB6 均有效；此前 `SendMessage BM_CLICK` 没弹出属手法问题）。缺口在 `CTimer.cls` 手写字节码 → `ObjPtr(Owner)` → `call [vtable+0x1C]` 调 `ITimer_Timer` 这条链。

注：VB6 的 `Label` 是**无窗口**控件（`EnumChildWindows`/UIA 只回 4 个 `ThunderRT6CommandButton`；C3 把 Label 渲成真 `STATIC` 子窗，是渲染模型差异）。故功能读数只能 OCR。

## 2. 存根到底要什么（x86 分支反汇编）

`CTimer.cls` 在 `VirtualAlloc` 出的可执行页里手写 shellcode，把 `ObjPtr(Owner)`、`StrPtr(Key)`、`GetTickCount()` 补丁进去，作为 `SetTimer(NULL,0,Interval, ASMWrapper)` 的回调。`WM_TIMER` 时关键序列：

```
mov  ecx, [ObjectPointer]        ; Owner
mov  eax, [esp+0x14]             ; dwTime
sub  eax, [StartTime]            ; elapsed_ms
mov  ecx, 10000 ; mul ecx        ; edx:eax = elapsed_ms * 10000  (VB6 Currency = 定点 i64)
push edx ; push eax              ; ElapsedTime (i64, 高:低)
push [Key]                       ; BSTR
mov  ecx, [ObjectPointer] ; push ecx   ; this
mov  eax, [ecx]                  ; "vtable" = *[ObjectPointer]
call [eax+0x1C]                  ; 调 VB6 类组合 vtable 第 7 槽 = ITimer_Timer
```

依赖三件事：(a) `ObjPtr(Owner)` 指回一个**首字即 vtable 指针**的对象；(b) 该 vtable 偏移 `0x1C` 处是一条 **stdcall 且接受 `(this, BSTR, Currency_i64)`** 的可分派地址；(c) `Currency` 以 64 位定点整数入参。

## 3. C3 现状（生成码 / RTL 实证）

**(a) `vb6_ObjPtr` 返回的是「全零安全扫描桩」，不可分派。**
`src/rtl/core/vb6rtl/vb6rtl_compat.c` 注释原话：

> 已知偏差：本桩非 VB6 对象真正的可分派 vtable（DispCallFunc 直接调）……返回的 stub 的 "vtable" 全零……stub 只喂「扫描器」的粗，不喂「可派发地址」的答案。

桩 = `calloc(0x200, sizeof(uintptr_t))`，仅 `[0]=(uintptr_t)&[1]` 自引用，其余全 0。故 `mov eax,[stub]; call [eax+0x1C]` 落到 `stub[8]=0` → `call 0`（AV，被吞或根本未触发）——**永远调不到 `ITimer_Timer`**。这是 blade-400/b810 为 VBFlexGrid 一族「按字节扫 vtable 找 hook」的用法专门立的 AV-safe 边界。

**(b) C3 接口 vtable 与 VB6 组合 vtable 布局不同。** 生成码：
```c
typedef struct vb6_ivtbl_ITimer { void(__stdcall *timer)(vb6_ivref_ITimer* self, BSTR Key, double ElapsedTime); } vb6_ivtbl_ITimer;
struct vb6_ivref_ITimer { const vb6_ivtbl_ITimer* vt; };
static void __stdcall vb6_iimpl_MainForm_ITimer_timer(vb6_ivref_ITimer* self, BSTR Key, double ElapsedTime){ ... vb6_MainForm_ITimer_Timer(Key, ElapsedTime); }
```
即 C3 走 **COM 正典**：每个接口一张小 vtable，`timer` 在**槽 0**。而 shellcode 按 **VB6 单张组合 vtable**（IUnknown+IDispatch+_Class+接口方法）第 **7 槽（0x1C）** 调。偏移与「哪张表」都不一致。

**(c) Currency 被建模成 `double`，不是 VB6 定点 i64。** 接口签名 `double ElapsedTime`，落库 `vb6_MainForm_ITimer_Timer` 用 `vb6_CStrDbl(ElapsedTime)`。而 shellcode 传的是 `elapsed_ms*10000` 的 **i64**（VB6 Currency 编码）。即便前两处修好、call 命中，`double` 形参会把 i64 位模式当浮点 → 数值全错（VB6 出 `4000`，C3 会出 `40000000` 量级）。

**(d) `SetTimer(NULL hwnd, lpTimerFunc)` 回调派发**：C3 的 user32 是 DI 透传（`vb6_di_SetTimer`/`DispatchMessage`），OS 会在消息泵里对 `hWnd=0` 的 `WM_TIMER` 调 `lpTimerFunc`。这条**可能天然成立**（回调是进程内真代码页），但因 (a) 直接 `call 0` 而不可用，属 moot。

## 4. 要对齐需要动什么（若坚持）

1. `vb6_ObjPtr(Owner)`：对 `Implements <接口>` 的类，改为返回**可分派**、且**逐字节复刻 VB6 组合 vtable 布局**（Timer 落在 0x1C、stdcall、this 隐藏参）的对象，而非全零扫描桩。
2. 为 implements 类生成 VB6 精确偏移的组合 vtable（不是现在的每接口小 vtable），并保证与 `__vbaObj*`/反查表（b400/b810）共存。
3. `Currency` 在接口形参/返回按 **64 位定点整数**编组（或至少让这条 shellcode 路径按 i64 收），并处理调用栈清尾。
4. 确认 (d) 主循环 + MsgBox 模态循环下回调确被派发。

## 5. 回归面 / 门禁难度

- **ObjPtr**：`src:88 / tests:203` 引用。全零桩是**有意为之**的 AV-safe 语义（b400 修 x64 指针截断、b810 修每实例反查）。改成可分派真 vtable，很可能让 VBFlexGrid / UC 自子类化那族「按签名扫描」的 demo 行为漂移（从「扫描必 miss」变成「扫到真表并 patch」）。风险高。
- **Currency→double**：是 C3 的既有类型建模选择，改编组波及面跨多类型/接口。
- **vtable 偏移**：手写字节码钉死 `0x1C`，等于要求 C3 复刻 VB6 内部布局，脆弱且与 COM 正典路线相反。
- **门禁**：唯一可观测输出是无窗口 Label 的数字 → 只能截图+OCR，DPI/字体/主题敏感；且要真点按钮触发（`PostMessage BM_CLICK` 虽在 C3 通了，但整套放进 CI 桌面不稳定，参 McListBox tabswitch 恒 SKIP 先例）。难进确定性断言。

## 6. 建议

- **推荐**：把「`ObjPtr` 提供全零安全桩、不支持可分派 vtable / VB6 组合布局」作为**已知架构边界**，连同本 spike 一起入台账；CTimerDemo 停在编译层（blade-437 已并入 dev）。此 demo 属「依赖 VB6 内部布局的手写字节码特例」，非通用 VB6 兼容缺陷。
- 若未来确有需求推动「可分派 ObjPtr / VB6 组合 vtable」，应作为**独立架构专项**立项：先出设计（如何与 b400/b810 扫描桩语义并存、Currency 编组、CI 如何确定性门禁），再小步实现 + 广回归，而非塞进一个 blade。

## 7. 证据索引（本机，blade-437 后 C3.exe）
- `tests/CTimerDemo/CTimerDemo.vbp` `--emit-c`（1079 行）：`vb6_ivtbl_ITimer` / `vb6_iimpl_MainForm_ITimer_timer` / `vb6_ObjPtr(Owner)` / `vb6_MainForm_ITimer_Timer` / `vb6_CStrDbl(ElapsedTime)`。
- `src/rtl/core/vb6rtl/vb6rtl_compat.c`：`vb6_vtblStubFor`/`vb6_ObjPtr`/`vb6_VtblStubRec` 全零安全桩 + 「不可分派」注释。
- 参考：`Desktop\curl\CTimerDemo.exe`（x86，28672B）`CTimerA:4000`；C3：`CTimerA:`。
- 探针脚本（`.build\` 下，非交付物）：`_ctimer_ab.ps1`/`_ctimer_shot.ps1` + OCR。

---

## 8. P0 实证回填（独立专项 S0，只读；2026-12-17）

依 `ai/C3_DISPATCHABLE_OBJPTR_ARCH.md` §2 执行。**三条事实全部钉死，且更正本文 §3(a)/§5 的初判**（CTimerDemo 走的不是「全零扫描桩 call 0」那条，而是另一条）：

**P0-1 · `vb6_ObjPtr(Owner)` 走「裸 `return obj`」支，返回的是接口引用地址本身。**
- CTimerDemo 的 `Owner` 形参类型是 **`As ITimer`（接口引用）**，不是裸对象。codegen（`--emit-c` x86）：
  - `vb6_CTimer_Create(vb6_cls_CTimer* me, vb6_ivref_ITimer* Owner, ...)`；`me->ShadowObjectPointer = vb6_ObjPtr(Owner);`（L418）
  - 调用点实参：`vb6_CTimer_Create(CTimerA, &vb6_ivref_ITimer_for_MainForm, ...)`（L1064/L1081）——传的是**静态全局 ivref** `&vb6_ivref_ITimer_for_MainForm`。
- 入口判定（`vb6rtl_compat.c:820`）：首字 `*(void**)Owner` = `Owner->vt` = `&vb6_ivtbl_ITimer_for_MainForm`（**非 NULL**）；且 ivref 不是 `vb6_ucRecs[]` 里的 UC 实例 → `vb6_uc_findByInstance` 返 NULL → **改路条件不成立 → `return obj` 原样返回 ivref 地址**。
- **更正**：本文 §3(a) 说「ObjPtr 返回全零安全扫描桩」——那是对**已注册 UC 实例**（CheckBoxCombo/VBFlexGrid 族）而言。CTimerDemo（Form implements 接口）不在此人群，返回的是 ivref 裸地址，非桩。

**P0-2 · C3 的 timer 在 `+0x0C`（槽 3），shellcode 要的 `+0x1C`（槽 7）越过表尾 → 野指针调用。**
- C3 生成的 `vb6_ivtbl_ITimer`（x86，4 槽 = 16 字节）：`QueryInterface`@0x00、`AddRef`@0x04、`Release`@0x08、**`timer`@0x0C**。
- shellcode（`CTimer.cls` `#Else` 分支）：`mov ecx,[obj]` → `mov eax,[ecx]`（= 表基址）→ `call [eax+0x1C]` = **槽 7** = 越过 16 字节表尾，落到紧随其后的只读段符号 → `call [野值]`。
- **根因（比 §3(b) 更精确）**：VB6 类对象是**单张组合 vtable**，含 IUnknown(3)+IDispatch(4)=7 槽在前，接口方法自**槽 7（0x1C）** 起 → `ITimer_Timer` 落 0x1C。C3 走 COM 正典「**每接口一张裸表、无 IDispatch**」→ `timer` 落**槽 3（0x0C）**。偏移与「哪张表」双重不一致，0x1C 处根本不是接口表内容。

**P0-3 · 回调确被派发；野 call 的异常被顶层 SEH 吞 → 进程不崩、handler 永不执行。**
- 源证：`vb6_di_SetTimer`（`di/vb6_di_user32_stubs.c:175`）4 参原样透传真 user32 `SetTimer`；主泵（`vb6forms.c:1230/1273`）标准 `GetMessage`+`TranslateMessage`+`DispatchMessage`（UI 线程）。hWnd=0 线程计时器 + lpTimerFunc 在 `DispatchMessage` 时被 OS 调用 = Win32 文档化行为 → **回调会被派发**（RTL 自身 `vb6forms.c:422` 注亦自证「拿到 0→线程计时器」）。
- live 证（本文新跑，非交付）：用 blade-437 后 `C3.exe --arch x86` 现编 `.build\_s0_x86\CTimerDemo.exe`（752640B，与 blade-437 记录一致）；`.build\_s0_probe.ps1` 起进程→EnumChildWindows 定位真 `Button`/`Static`（C3 把 Label 渲成真 `STATIC` 子窗，直接 `GetWindowTextW` 读数，免 OCR）→ `PostMessage BM_CLICK`「Create CTimer A」(interval 1000ms)→观察 6s：
  - **进程存活、未硬崩**（`PROC_STATE=ALIVE`，无 0xC0000005 退出）；
  - `Label1` 恒为 `CTimerA:`（**无数字**）、`Label2` 恒 `CTimerB:` → `ITimer_Timer` handler 从未执行。
- 判读：回调被派发并执行到 `call [obj+0x1C]`（野指针）→ 该异常被 C3 顶层 SEH **吞掉**（故无硬 AV 退出、无输出）。**更正**：本文 §3(a) 「落 `call 0`（AV，被吞或根本未触发）」——实际是**野指针 fault 被吞**，非 `call 0`；净效果同为「handler 不可达、Label 空」，与 §1 的 C3 `CTimerA:` 观测一致。

## 9. P0 对设计稿的影响（回灌 `ai/C3_DISPATCHABLE_OBJPTR_ARCH.md`）

- **分众门细化**：要扩的可分派人群不是泛「实现接口的对象」，而是精确「**经 `As <接口>` 形参/表达式传入、`vb6_ObjPtr` 收到 ivref 裸地址**」这一支；须与「已注册 UC 全零桩」人群严格分离（两者在 `vb6_ObjPtr` 入口即可分流）。
- **表构造**：要让 `[ivref 首字 + 0x1C]` 命中真 handler，二选一——(i) 把该接口 vtable **铺到 ≥8 槽**（IUnknown3 + IDispatch占位4 + 方法），把 `timer` 挪到 0x1C（改 COM 正典布局，风险高）；或 (ii) 让 ObjPtr 对该人群返回**另一张 VB6 组合布局表**（首字指向它、0x1C 放 trampoline 转调 `vb6_iimpl_*`），保留裸接口表给正常 COM 调用。设计倾向 (ii)，据 P0-2 更新 §3.A。
- **门禁**：P0 的「真机 Label 存活读数」印证设计 §6——CI 只能锁 emit-shape（断 ObjPtr 分众后发码形状 + ivtbl/组合表布局），运行时读数（`CTimerA:4000`）留本机一次性验收，不入 CI。
- **Currency**：不受 P0 影响，仍按选项 i（trampoline 收 i64÷10000 转 double）。
- **下一步**：据本节回灌设计稿 §3/§7 的分众与表构造措辞（设计层，非本 S0 刀），再进 S1/S2。S0 未改任何 src/RTL/生成码，仅 `--emit-c` + 现成 exe 真机读数。
