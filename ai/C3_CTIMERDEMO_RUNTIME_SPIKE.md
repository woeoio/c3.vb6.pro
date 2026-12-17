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
