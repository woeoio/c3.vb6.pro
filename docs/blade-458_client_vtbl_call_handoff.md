# blade-458 — 客户端 raw vtable 直调（WebView2 controller/webview 链）交接文档

> 状态：**已完成并入 dev**（`bfb89a29` 实现、`1e4b9dff` 修正、`a525de52` emit-manifest bless、`e05798d4` ParamArray 元素转发保真；最终 GA run `50363746869` 23/23 全绿）。原设计已按实际 ABI 演进为「类型化 raw vtable 发射器 + WebView2 客户端 ABI 表 + companion 接口桥接」，`TestBrowser_notl.vbp` 与原始 `test\TestBrowser.vbp` x86 端到端 UI smoke 均全绿（原始工程按 §5 harness 传 `--typelib <绝对路径>\VBWebView2Impl.tlb`）；详见 §9。
> 目标场景：让 C3 编译的 VB6 工程能**调用** WebView2 经回调返回给我们的**纯 vtable 接口对象**（`ICoreWebView2Environment/Controller/WebView/Settings`），打通 `CreateCoreWebView2Controller → get_CoreWebView2 → add_* → Navigate` 整条 controller/webview 链。

---

## 0. 当前进度（已上线，勿重复）

| blade | 做了什么 | 提交 |
|---|---|---|
| 455 | options `get_*` out-BSTR 改 `CoTaskMemAlloc`（`vb6_ComOutBSTR`）→ 消 `c0000374` 堆损坏 | `dev`，GA 绿 |
| 456 | options `get_*` 薄桩转调 VB 类 `prop_get_` 取真实值（不再交常量） | `dev`，GA 绿 |
| 457 | typelib-sink 类的 `ObjPtr(类实例)` / 类→接口形参转换改交**规范/指定接口薄指针**（对齐 native `EVENT_SINK`）→ **env-completion 端到端跑通**（`[C3_INVOKE] IVBWebView2CreateEnvironmentCompletedHandler -> Invoke`） | `dev fc909563`，GA 绿 |

**455–457 全是「服务端 sink」**（我们实现接口、外部 COM 调我们）。**458 是「客户端调用」**（我们调外部对象）——不同一层，此前 C3 **从没为"非 IDispatch 接口"做过客户端 vtable 直调**。

---

## 1. 取证结论（A：native ABI，已坐实）

**方法**：把原生 `C:\Users\Administrator\Desktop\curl\TestBrowser.exe`（VB6/MSVBVM60）拷到临时目录跑通（broker 起、`EBWebView` 生成），再 `cdb -pv -p <pid>` 反汇编其 `.text`（base `00400000`），搜早绑定 vtable 调用点。

**决定性判据 1（字符串）**：native exe 里**没有** `CreateCoreWebView2Controller` / `get_CoreWebView2` 的方法名字符串 → VB6 用**早绑定**（vtable 槽），不用 IDispatch 名字。（而 `CreateCoreWebView2EnvironmentWithOptions` 有字符串，是因为它是 `Declare … Lib "WebView2Loader"` 的 DLL 导入名，非 dispatch 名。）

**决定性判据 2（反汇编，0041d675–0041d683）**：
```asm
mov   eax,[ebp-28h]        ; obj (m_oEnvironment)
mov   ecx,[eax]            ; vtable = *obj
mov   edx,[ebp-28h]
push  edx                  ; this（此例是 0 参的 slot3 方法，仅压 this）
call  dword ptr [ecx+0Ch]  ; slot 3 (0x0C)，stdcall
mov   [ebp-3Ch],eax        ; eax = HRESULT（VB6 测符号 <0 → 错误上报）
```
`db e2`(`fnclex`) 是 VB6 调用后 FPU boilerplate；调用之后 `push 0Ch; push addr` 是 `__ErrObjVbk` 错误上报分支，**都不是传参**。

**黄金 ABI**（blade-458 必须复刻）：
```
push  argN .. arg1         ; 实参右到左
push  obj                  ; this 最后压
call  [ [obj] + slot*4 ]   ; slot = IUnknown(0/1/2) + 第 idx 个方法 → 3+idx
; eax = HRESULT
```
- ByRef / out 参数：`lea` 取地址再 push（判据2 的 A 处 `lea ecx,[ebp-3Ch]; push ecx`）。
- 接口对象参数：push 该接口的指针值。
- 返回：HRESULT（int32），非 VARIANT。

---

## 2. Seam：在哪分叉（客户端方法调用发射点）

文件 `src/backend/detail/expr/cgen_expr_call_com_bind.inc`：

- **line 774–808**：已有的**旁路范式**——`ivrefVtableCall(ifaceName, memberName, objExpr, callArgs)` 对「新式 ivref 薄指针接口 / legacy iface view」接收者做 vtable 直调并 `return`。这是要模仿的结构（在通用晚绑定之前拦截）。
  - 但它只认 `slotIsLegacyIfaceView` / `slotIvrefViewName`，**不认** `As IVBCoreWebView2Environment` 这种 `vb6_ComIface_<I>*`（预绑定类型库接口指针）。
- **line 811–958**：`isEarlyBoundCom_ && earlyBoundSym_` 分支 → `comSigViewOf` → `comTypedCallExpr(sv, callArgs)`。
- **`comTypedCallExpr`（`cgen_util_com.cpp:143–155`）**：即使 `sv.found`，最终仍发 `vb6_ComCallInt/BSTR/Object/Double(disp, L"name", (void*[]){vb6_ComPack*…}, argc)` —— **全是 IDispatch 按名晚绑定**。这就是对 WebView2 非-dispatch 接口 **AV 的根因**（拿 IDispatch 的 GetIDsOfNames 槽去调纯 vtable 对象）。

⇒ 458 在 **line ~774 之前**新增一档拦截：接收者是「tlb 纯 vtable 接口的 `vb6_ComIface_<I>`」时，发 raw vtable 直调并 `return`，不进 comTypedCallExpr。

---

## 3. 关键修正：为什么不能 gate 到 `typelibSinks_`

`typelibSinks_`（`driver_frontend.cpp:586-652`）经 `implIfaceSet` 过滤（line 612）：**只收"被某类 Implements 的接口"**。

- 探针 `cWebView2Callback.cls` 只 `Implements` 约 44 个 `IVBWebView2*Handler` / `IVBWebView2EnvironmentOptions*`（服务端 sink）。
- 而 controller 链要**调用**的是 `IVBCoreWebView2Environment{B96D755E-0319-4E92-A296-23436F46A1FC}`、`IVBCoreWebView2Controller{4D00C0D1-9434-4EB6-8078-8697A560334F}`、`IVBCoreWebView2{76ECEACB-0462-4D94-AC83-423A6793775E}`、`IVBCoreWebView2Settings{E562E4F0-D7FA-43AC-8D71-C05150499F00}`（tlb 里共 43 个 `IVBCoreWebView2*`，均 `dual=0/dispatch=0`）——它们是 WebView2 **返回给我们**的，**没有任何类 Implements** → 不在 `implIfaceSet` → **不在 `typelibSinks_`**。

⇒ 458 需要**新表**，不能复用 `typelibSinks_`。

---

## 4. 设计：`typelibCallIfaces_` 新表 + `tvRawVtblCall` 发射器

### 4.1 driver 新表 `typelibCallIfaces_`
位置：`driver_frontend.cpp`（紧挨 `typelibSinks_` 构建之后，line ~652）。
内容：遍历 `typelibParser_->cachedResults()` 中 `fromExplicitTypelib==true` 的库，收**全部**满足 `!isDispatch && !isDual && !iidStr.empty()` 的接口（**不做 implIfaceSet 过滤**），每项存：
- `name`、`iidStr`
- **按 tlb 声明顺序的成员列表**（含每个成员的：方法名 / `PropertyGet`/`PropertyPut`/`PropertyPutRef`/`Method` 档 / 返回类型 / 参数[名、类型、方向 In/Out、isByVal]）。
- **成员 → vtable slot = 3 + 该成员在接口成员表中的下标**（IUnknown 3 槽在前）。

注入 `CCodeGen`：仿 `setTypelibSinks`（`driver_codegen_module_loop.inc:167`）加 `setTypelibCallIfaces(...)`；`cgen_state.inc` 加成员指针。

> 注意：**客户端调用只需要成员"槽序"对齐，不需要 IID 匹配**（我们拿到的已是类型化指针，不经 QI）。但需**核对 tlb 里 `IVBCoreWebView2*` 的成员顺序 == raw MS `ICoreWebView2*` vtable 顺序**（wqweto tlb 应当镜像 MS 布局；若某接口含 `putref`/多个 put/get 变体，槽序易错，务必逐一对 MS SDK 校验）。这是 458 最大正确性风险点。

### 4.2 接收者 → 接口名 I 的解析
在 com_bind 分叉点，从接收者拿到其**静态类型名 I**：
- 接收者是局部/形参/模块级 `As IVBCoreWebView2Environment` → `symTab_.lookup(varName)->variableTypeName`。
- 判据：`I` 命中 `typelibCallIfaces_` 且纯 vtable → 走 4.3；否则完全不碰（保持现状）。
- 现 com_bind 处对 `vb6_ComIface_<I>` **没有现成取 I 的助手**（`slotIvrefViewName` 只认 ivref 薄视图），需新增（或扩 `knownTypedComVars_` 登记 tlb 接口类型变量）。

### 4.3 `tvRawVtblCall` 发射器
产出（recv 为 `vb6_ComIface_<I>*`，即裸 COM 对象指针）：
```c
((HRESULT (__stdcall *)(void*, <argc×void*>))((*(void**)(recv))[slot]))((void*)(recv), <raw1>, <raw2>, ...)
```
参数 raw 打包（按 `typelibCallIfaces_` 里该成员形参表）：
- 数值/句柄(Long/Dword/Bool/HWND) → `(void*)(intptr_t)<expr>`（x86 指针宽=4，与原生槽一致）。
- 接口对象入参：
  - 实参是类实例（`As SomeSinkClass`）→ 复用 blade-457 的 `vb6_tv_thin_<cls>_<iface>((void*)x)`（指定接口薄指针）。
  - 实参是接口变量 → `(void*)<ptrExpr>` 直传。
- **out / ByRef 形参** → 传地址 `&(<slot>)`；调用后按 tlb 返回类型解包（对象→已持指针，`Empty`→忽略，数值→读取）。
- 属性 get/put：`get_X` = slot 方法、把值写进 out 指针；`put_X` 同理。
- 返回 HRESULT：赋值给 C3 的 Err 通道或按调用上下文丢弃；<0 需走 VB6 错误语义（与 native 一致）。

---

## 5. minwb 复现靶（已就位，未跟踪，`.build/_wb_probe/`）

- `minm.bas` + `cMinHandler.cls` + `minwb.vbp`：`cMinHandler` 同时 `Implements` env-completed + controller-completed；env Invoke 里 `createdEnvironment.CreateCoreWebView2Controller GetDesktopWindow(), Me`。
- **当前现象**：`ENV Invoke hr=&H0 env=<有效>`（457 OK）→ `CALL CreateCoreWebView2Controller` 后 **0xC0000005 AV**（emit：`vb6_ComCallInt(createdEnvironment, L"CreateCoreWebView2Controller", (void*[]){vb6_ComPackInt(hwnd), vb6_ComPackValue(me)}, 2)`）。458 修好后应见 `CTRL Invoke hr=&H0`、且 `msedgewebview2` broker 起来、`c3minwb_udf\EBWebView` 生成。

### ⚠ harness 铁律（本 session 踩过）
- **`--typelib` 必须传绝对路径**：裸 `VBWebView2Impl.tlb`（含点、无路径分隔）被 `driver_frontend refKind()` 判成 ProgID → `loadByProgId` 静默失败 → `typelibSinks_` 空 → 类退回 legacy → 假 AV / 无薄 sink。
  ```
  ..\c3.exe minwb.vbp --arch x86 --typelib "<绝对路径>\VBWebView2Impl.tlb" --output-dir .
  ```
- `cMinHandler` 里**不要** `Declare ObjPtr/StrPtr Lib "msvbvm60"`（C3 内建；一 declare 就 `LNK2019 _vb6_di_ObjPtr`）。

---

## 6. 落地顺序与验证（每步都别跳）

1. **458a 最小集（方法调用）**：只处理「接收者=tlb 纯 vtable 接口 + 成员=Method（含 out）」的客户端调用；先把 `env.CreateCoreWebView2Controller(hwnd, handler)` 跑通。
   - 验证：绝对 `--typelib` 重建 minwb → 不再 AV、`CTRL Invoke hr=&H0`、broker 起、`EBWebView` 生成。
2. **458b 属性 + 事件**：扩到 `get_CoreWebView2`/`Settings` 属性读写、`webview.add_*` 事件注册、`Navigate`。
3. 回**大探针** `TestBrowser_notl.vbp`（绝对 `--typelib`）：`OnControllerCreated`→`m_oWebView`→`add_*`→`NavigateToString` 端到端，`[C3_INVOKE]` 见 controller/webview 侧回调。
4. **静态哨兵**：q1_alias_narrowing / objptr_vtbl_stub_authority / iface_view_authority / com_prop_type_authority（改了客户端调用可能牵动，跑一遍）。
5. **提交 dev 触发 GA**，重点看 **Emit manifest (shape-oracle)**：新表/分叉必须 gate 到「tlb 纯 vtable 接口接收者」，普通/注册表/dispatch/ComClass 语料逐字节不变 → 预期无 bless。全绿后同步 `gitcode(origin)`。

---

## 7. 风险与边界（务必守住）
- 这是**全工程客户端 COM 调用总线**的改动，暴面最大；`typelibCallIfaces_`/分叉一律 gate 到「fromExplicitTypelib tlb + 纯 vtable + 接收者静态类型命中」，任何不命中路径**零接触**。
- **外部 WebView2 runtime only**：controller/webview 端到端**不能进 CI 回归靶**（夹具铁律：不依赖外部运行期）。CI 只能钉静态 emit 形状（新表 gated 不漂移）；行为验证一律本机 minwb/大探针。
- 若发现 tlb 成员顺序与 raw MS vtable 顺序有出入（尤其带 `putref`/多 get 变体的接口），**先以 MS SDK 实际 vtable 为准**校正 `typelibCallIfaces_` 槽序，再谈发射，否则会把 AV 变成静默错槽。

---

## 8. 关键坐标速查
- 分叉文件：`src/backend/detail/expr/cgen_expr_call_com_bind.inc`（774 旁路范式 / 954 comTypedCallExpr 兜底）。
- `comTypedCallExpr`：`src/backend/cgen_util_com.cpp:143`。
- 接收者类型标记：`src/backend/detail/expr/cgen_expr_member_obj_dispatch.inc:284-303`（现置 `isEarlyBoundCom_=false`）。
- 新表构建位：`src/driver/driver_frontend.cpp:586-652`（仿此加 `typelibCallIfaces_`，**去掉 implIfaceSet 过滤**）；注入 `src/driver/detail/driver_codegen_module_loop.inc:167`；成员 `src/backend/detail/util/cgen_state.inc`（`typelibSinks_`/`tvSinkClasses_` 旁）。
- sink 薄指针/per-interface thin：`src/backend/module/cgen_iface_vtbl.cpp`（`vb6_tv_thin_<cls>` / `vb6_tv_thin_<cls>_<id>`，blade-457）。
- 账本：`ai/C3_FIX_HANDOFF.md` 第 #305 第54–56刀（455/456/457）。
- native 基准/页堆取证脚本与文档：`scripts/b454_repro_and_capture.ps1`、`docs/blade-454_cdb_capture.md`（均未跟踪，本地工具）。

---

## 9. 实际落地与验证（blade-458）

设计稿 §4 的 `typelibCallIfaces_` + 单一 `tvRawVtblCall` 方向保留，但根据真实 WebView2 ABI 拆成了可复用的类型化版本：

- **ABI 表**：`scripts/gen_webview2_client_abi.py` 从 WebView2 SDK/typelib 生成 `src/backend/detail/util/webview2_client_abi.inc`（70 个客户端接口 / 428 个方法），由 `src/backend/webview2_client_abi.{hpp,cpp}` 加载查询；`src/backend/cgen_util_webview2.cpp` 负责按参数真实宽度、Currency、`VARIANT*`、optional/out 参数和接口返回类型发射 raw vtable 直调。
- **接收者与类型推断**：`knownTypedComVars_` / `isWebView2RawSymbol` 标记 WebView2 客户端接收者；`cgen_util_type.cpp` 对成员读取返回 TLB 声明的真实返回类型（修复 `m_oWebView.DocumentTitle` 被误判成本类同名 String 属性，导致 `vb6_NumVal`/Type mismatch）。
- **companion 接口桥接**：`IVbCollection` / `IVBDispatch` / `IVBStream` 通过 `vb6_IVbCollectionRawCall`（`vb6rtl.h`、`uc_collection_api.inc`）及 `vb6com_collection.c` 的 companion vtable/QI 接入。
- **ParamArray Variant 打包**：`cgen_expr_call_named_args.inc` 在 ParamArray 分支先用 `comPackExpr` 判断，对象/Collection 改走 `vb6_ComPackObject` 并通过 `vb6_ComVarClear` 平衡临时引用（修复 `SinkWebResourceResponseReceived` 中内部 `vb6_CollRec` 被当裸 `VT_DISPATCH` 触发 AV）。`e05798d4` 进一步识别转发的 `vb6_PA_GetVariant(...)` 元素：保留运行期 Variant 标签（`"6 * 7"` 不能经 `VariantToLong` 截成 `6`），同时保留 `GetL()` 的既有 `variant_unbox_shapes` 形状。
- **配套修复**：`cgen_expr_call.cpp` 恢复 `pvAddressOf*` 方法地址发射；`vb6rtl_compat.c` 的 `vb6_ObjPtr` 解包 `VBInstance` 包装器；`driver_semantics.cpp` 补 `ParameterInfo` 元数据与 `APIRECT/APIPOINT` 注入；`driver_frontend.cpp` 将 handler Q1 alias 校正为真实 IID `{4E8A3389-C9D8-4BD2-B6B5-124FEE6CC14D}`（`check_q1_alias_narrowing.ps1` 同步收紧）。
- **静态夹具**：新增 `tests/b458_webview2_raw_call/{B458.vbp,mod458.bas}` 与 `tests/run_tests.ps1` 的 `Test-CodegenNoteTypelib`；只检查 emit 形状（需 `tests/b451_tv_sink/VBWebView2Impl.tlb`，不依赖 WebView2 runtime），锁定 raw 发码、Collection 桥接、ParamArray 打包并禁止 `vb6_NumVal`/`vb6_ComCall`/`vb6_ComSetProp` 回退。

**最终验证（本机）**：
- `C3.exe` 重新构建通过；`TestBrowser_notl.vbp --arch x86 --typelib <绝对路径>\VBWebView2Impl.tlb` 编译 exit 0（仅既有 3 条 VB3003 warning）。
- `.build\_wb_probe\ui_smoke.ps1` 全绿：`Dark` 切换 `ColorScheme=2`；`HTML` 到 `about:blank`（标题/内容更新、`Complete (about:blank)`、`ReadyState=4`）；`JS` 返回 `jsRun(6*7)=42 | len(HTML)=207`；`Shot` 生成 `screenshot.png`（11810 bytes）；`PDF` 生成 `page.pdf`（35739 bytes）；进程保持运行，stderr 为空。
- x64 编译 `TestBrowser_notl.vbp --arch x64` exit 0。
- `b458` 静态发射形状 needles 全命中、反向 needles 全缺失；`check_vbp_fixture_census`、`check_test_helper_integrity`、`check_ps51_joinpath`、PS 5.1/pwsh 7 解析、`check_q1_alias_narrowing`、`check_owned_temp_keeps`、`check_rtl_embedded`、`check_rtl_proto_arity`、`check_static_sentinel_registration`、`check_objptr_vtbl_stub_authority`、`check_iface_view_authority`、`check_com_prop_type_authority`、`check_typelib_payload_writers`、`check_crossmod_udt_members`、`check_variant_unbox` 均通过；`test_host_decimal` x64/x86 在 Collection 保留 Variant 数组后确认 `B165-arr=8195|Long()`（原 `0|Empty` 负证人按新行为更新）。
- 原始 `...\VB6-WebBrowser-v1.0\test\TestBrowser.vbp` 用最新 C3 x86 + `--typelib <绝对路径>\VBWebView2Impl.tlb` 编译 exit 0；UI smoke 初始页加载、`Dark`→`ColorScheme=2`、`HTML`→`Complete (about:blank) ReadyState=4`、`JS`→`jsRun(6*7)=42 | len(HTML)=207`、`Shot`→`screenshot.png`（11810 bytes）、`PDF`→`page.pdf`，进程存活且 stderr 空；x64 编译 exit 0。
- **CI**：最终 GA run `50363746869` **23/23 全绿**（含 shape-oracle、compile/run/bas/vbp/gui/smoke）；早前 run `50359231440` 对应 `a525de52` 的 emit-manifest `-Bless`：1440 行，改写 14 / 新增 2，覆盖门复算绿。

**边界**：外部 WebView2 runtime 仍只用于本机端到端验证，CI 只跑静态 emit 形状与编译/静态门；新夹具两个输入已在 `a525de52` 完成 emit-manifest 登记。`test_host_decimal` 的 `B165-arr` 负证人同步改为真值（Collection.Add 现在保留整枚 Variant 数组，事件队列/脚本结果需要）。

---

## 10. 2026-12-19 通用 TypeLib 驱动改造（移除 WebView2 专用编译器层）

> 本节覆盖前面“硬编码 WebView2 ABI 表”的实现说明：编译器层不再按库/产品名写入 vtable ABI。

- 删除专用层：`src/backend/webview2_client_abi.{hpp,cpp}`、`src/backend/cgen_util_webview2.cpp`、`src/backend/detail/util/webview2_client_abi.inc`、`scripts/gen_webview2_client_abi.py`，以及 `driver_frontend.cpp` 的 Q1 handler alias 硬编码表、`driver_semantics.cpp` 的 WebView2 专用 record 注入、RTL 的 `APIRECT/APIPOINT` 硬编码 typedef。
- TypeLib 通用元数据：解析 `TKIND_RECORD` 字段布局与大小、基接口 IID、`TYPEDESC` 还原的 `abiType`/返回 ABI/HRESULT 标记；新增通用 `--abi-typelib <真实 ABI TypeLib>`，按 IID/继承链与 `--typelib <声明 TypeLib>` 配对，记录布局同构匹配（如 `tagRECT` ↔ `APIRECT`），不按产品名特判。
- 通用 raw vtable 发码器：`src/backend/cgen_util_raw_vtable.cpp` 按 TypeLib ABI 表生成客户端纯 vtable 调用；覆盖标量/指针/接口/字符串/Currency/Variant*/optional/out/hidden retval/HRESULT/属性写/record 按值展开；处理 MIDL `[out]` 缓冲区被声明侧 `ByVal Long` 携带地址、Currency 缩放 out 回写、record 字段大小写按 UDT 符号规范化；按使用到的 TypeLib record 自动生成 C 结构体定义（不再依赖 RTL 手写结构）。
- 调用方式（不修改原始 VB 工程源码）：
  `C3.exe TestBrowser.vbp --arch x86 --typelib <path>\VBWebView2Impl.tlb --abi-typelib <sdk>\WebView2.tlb --output-dir <out>`
  运行目录需放 x86 `WebView2Loader.dll`。
- 通用夹具：`tests/b458_generic_raw_vtable/` 提供无 WebView2 名称的 synthetic 声明/ABI TypeLib 对（`fake_decl.tlb`/`fake_abi.tlb`）和 VB 工程 `B458G.vbp`；`tests/run_tests.ps1` 增加 codegen shape + `Test-VbpBuild` 用例；`scripts/check_q1_alias_narrowing.ps1` 更新为禁止产品名/IID 硬编码别名表。
- 验收：C3 重建通过；原始 `C:\Users\Administrator\Downloads\Compressed\VB6-WebBrowser-v1.0\test\TestBrowser.vbp` x86 编译 exit 0；UI smoke 通过初始加载、Dark、HTML→about:blank、JS(6*7)=42、Shot(screenshot.png 11810B)、PDF(page.pdf 35759B) 且进程存活 stderr 空；fake 通用夹具 x86 编译/运行 exit 0；既有 `b451_tv_sink` headless 仍 exit 0。

## 11. blade-458 系列 GA 收线 + 本次 emit-manifest bless（2026-12-19）

- **红**：本刀 `5f2a6913` 的 push GA run `50401953607` 红两格——`Emit manifest (shape oracle)`（新夹具 `tests/b458_generic_raw_vtable/{B458G.vbp,mod458g.bas}` 2 份未登记哈希 + 1 份 env 档 `VBFlexGridDemo` 漂移）与 `Tests (compile #1)` 的 `[STATIC] manifest_coverage ... FAIL`（同一根因，登记表少这 2 行；非发码回归）。
- **bless**：按台账 §B99/§11.302，`pwsh scripts/rebless_emit_manifest.ps1 -Bless` 吃 CI 那台 `ci/emit-manifest`（head=5f2a6913 核对通过）的清单——净增 2 行夹具哈希 + 1 行 env 档重基线（注册表相关，只报不判）。本机复算 hermetic 全等、`check_manifest_coverage` K1..K3 绿（inputs=1442=registered=1442，sets equal）。
- **绿**：bless commit `c34c023e`（dev，github+gitcode 已同步）触发复验 **GA run `50405246295` = 23/23 全绿**（含 shape-oracle、compile#1/#2、bas/vbp/gui/smoke/asm/syntax）。
- **本机独立复验**（§5/§6 判据）：minwb（绝对 `--typelib`）→ `ENV Invoke hr=&H0` → `CreateCoreWebView2Controller` **不再 0xC0000005 AV** → `CTRL Invoke hr=&H0 ctrl=<有效>` → broker 起、`c3minwb_udf\EBWebView` 生成；blade-457 env-completion 无回归。
