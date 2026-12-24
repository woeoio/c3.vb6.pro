# KAFRADESK 移植台账 (C3 x86)

工程: `C:\Users\Administrator\Desktop\DesktopAssistant\KafraDesk Orig.vbp`
- Type=Exe, Startup=frmMain, ExeName32="KafraDesk Original.exe"
- 外部依赖: **WinSubHook.tlb**(在工程目录, {5293DA82-FB26-406A-A31B-76AE1AA16A0E})、mscomctl.ocx、scrrun(Windows Scripting Runtime)、stdole2
- 形态: 桌面助手/桌宠。窗体子类化/Hook(cSubclass/modWndProc)、DIB/区域/分层窗口(cDIBSection*、.rgn、modLayered)、UserControl(ucShadow/RagButton2/RagButtonResource)
- 21→110 文件级复杂度远高于 SnowCalcBox

## 验收流程 (用户口径, 每刀必走)
修复 → **夹具/静态门 guard** → 推 GA 全绿 → 补文档 → 才进下一刀。x86 编译(C3.exe 自身 x64 交叉产出)。

## typelib 加载 (已验证现成支持, 无需改)
- `.vbp` 引用 `Reference=*\G{LIBID}#..#<path>#`: `resolvePath`(vbp_parser.hpp:151) **绝对→原样、相对→按 .vbp 目录**解析, 命中即 `loadByPath`。
- 命令行 `--typelib <文件>` 手动加载; 还有 `--abi-typelib`/`--libid`/`--no-auto-typelib`。
- 实测: 相对 `WinSubHook.tlb`(工程目录) 与手动 `--typelib` 均加载 (mods=4/ifaces=4)。b847 夹具即用相对引用顺带守这条路。

## 首过错误landscape
前端: 71 VB2002/2003/2005 (全在 cWindow.cls 级联)。→ b846 清零。
codegen: 55 C 错 → b847 后 47。

## ✅ b846 (Class 软关键字)
cWindow.cls 用 VB6 宽松的 `Class` 作成员/参数/变量名 (`Public Property Get Class()`, `Optional Class As ...`, `Select Case Class`)。C3 把 class 词法成 TokenKind::Class, 但 isSoftKeyword 未含 → canBeName 拒 → 71 错级联。
修: `Parser::isSoftKeyword` 加 `case TokenKind::Class:` (VB6 无 Class 语句关键字; C3 仅有的 Class 消费点=泛型 `Class Name(Of T)`/`End Class` 走显式 kind==Class, 不经 canBeName)。同 CoClass。
守门: tests/b846_class_ident + Test-EmitcShape(vb6_Class1_prop_get/let_Class) + check_b846_class_ident.ps1。GA 绿, emit 既有语料硬漂移 0。

## ✅ b847 (typelib 模块常量, 簇 B)
`driver_semantics` 只登记 `tl->modules[].functions`, 漏 `mod->constants`; `parseVarDesc` 也没读 VAR_CONST 值 → ucShadow 裸用 `COL_SYS_MASK`(非工程定义, 来自 WinSubHook.tlb) C2065。
(注: ucShadow 里 `COL_APPWORKSPACE=12` 等是 `UserControl_Paint` **过程局部 Const**, 非 typelib; 唯 `COL_SYS_MASK` 是 typelib 模块常量。)
修三处: ComMemberInfo 加 `hasConstValue/constIntValue`; parseVarDesc VAR_CONST 分支抽整型值; driver_semantics 模块循环把 mod->constants 按裸 EnumMember 登记(镜像 b818 枚举), cgen 直接折值。非整型常量暂留(hasConstValue=false)。
证据: KafraDesk x86 **55→47**, COL_SYS_MASK 折成 `-2147483648`。
守门: tests/b847_tlb_mod_const(vendored WinSubHook.tlb + 相对引用) + Test-EmitcShape('v = -2147483648;') + check_b847_tlb_mod_const.ps1 + typelib_payload_writers 权威门登记 typelib_parser_desc.cpp。GA 绿, emit 既有语料硬漂移 0。

## ⏳ 剩余刀 (按序, 依赖: B 是 A 的裸登记底座)
- **A typelib 库限定符号** (~19 C2065 + 10 C2224): `WinSubHook.` 作可剥离限定前缀 → 4 子刀:
  - A1 常量 (`WinSubHook.MSG_BEFORE` / `WinSubHook.eWindowClass.X`)
  - A2 类型 (`As WinSubHook.eMsg`)
  - A3 函数 (`WinSubHook.CallWindowProc(...)`)
  - A4 `Implements WinSubHook.iSubclass/iWindow` (相关: cSubclass.c `iSubclass*→VARIANT` C2440)
- **C ReleaseCapture** (2, C2063): vbeclipse "名撞 Win32 宏→push_macro/#undef" 对零参真 API 裸调用误触发→退隐式变量。
- **D memcpy C2172** (~6): UDT/CopyMemory 传结构体当指针 (ucShadow/frmMain/frmPopup)。
- **E C2440 misc** (~7): 含 typelib UDT 编组 `vb6_type_tWNDCLASSEX → const WNDCLASSEXW*`(cWindow)。
- 收尾: vendoring KafraDesk 进 tests/ + `$script:GuiCases`(x86/close/标题) + **DEP/thunk WNDPROC**(cSubclass 汇编 thunk → CI DEP=OptOut 崩 0xC000041D, 需初始化起点 SetProcessDEPPolicy(0), 同 blade-422/McListBox)。

## ✅ b848 (typelib 库限定常量, 簇 A1 — 2 段)
`WinSubHook.MSG_BEFORE/ALL_MESSAGES/GWL_WNDPROC` 走 `cgen_expr_member_m22_module.inc` 的模块限定兜底; 其 qSym 扫描只认 `isExternal && sourceModule==mod` (typelib 枚举成员登记时未设) → 命中不到 → 发未声明 `vb6_WinSubHook_MSG_BEFORE` C2065。
修: `Driver::collectTypelibLibNames()`(库名/VB工程名/各模块名/tlb stem, 小写) → `cgen.setTypelibLibNames` (同 setFormModuleNames 的 3 处注入) → m22 兜底前加窄闸: modLower∈集合 且 裸成员有 hasConstValue 的 EnumMember/Constant → 内联值。仅集合非空+命中才激活 → 既有零漂移。
证据: KafraDesk 47→**38**。守门: tests/b848_tlb_libqual(vendored WinSubHook.tlb 相对引用) + Test-EmitcShape('v = 1;')+Test-EmitcAbsent(vb6_WinSubHook_MSG_BEFORE/AFTER) + check_b848_tlb_libqual.ps1。GA 绿, emit 硬漂移 0。

## ✅ b849 (vbman demo2 回归 — 非 b846-b848, 是 b828-b845 form public dispatch)
现象: `ci_vbman` run 50762445752 红 — `demos/Json/vbman-json-demo2` Form1.c(166) C2440 `vb6_VARIANT→int32_t`。
二分: 779ade01(b828-b845 前) demo2 **通过**; b846/b847/b848 树均**失败** → 回归来自 **b828-b845 的 cgen_form_public_dispatch.inc**, 非我四刀。
根因: `Public Function builder() As Variant` → formpub dispatcher 用 `emitVariantFromVar(retType, "vb6_Form1_builder()")`, 而该 lambda 无 variant 分支 → 落默认 `vb6_VariantFromValue((int32_t)(expr))` 强转一个已返回 vb6_VARIANT 的函数 → C2440。
修: `emitVariantFromVar` 加 `if (l=="variant") return expr;` (expr 已是 VARIANT, 直传)。numeric/object/string 分支不变 → 零漂移 (此前公共 Variant 形函数本就直接编不过)。
证据: vbman-json-demo2 x86 exit0 出 exe; ci_vbman run 50767302752 **success**; SnowCalcBox 仍 exit0 运行 OK; KafraDesk 仍 38。守门: tests/b849_formpub_variant + Test-EmitcShape('*(vb6_VARIANT*)outV = vb6_pv();')+Test-EmitcAbsent('(int32_t)(vb6_pv()') + check_b849_formpub_variant.ps1。
踩坑记录: b849 首登 expected.txt 时把 ascii256 手抄漏一位(`0553f4f0347`应为`0553f34f0347`) → 权威 compare 报"1 hermetic 语义变"红; 用 `scripts/compare_emit_manifest.ps1 -Manifest <CI tip> -Expect ...` 定位并修 (`1bec3eb9` 绿)。教训: bless 行须逐字符对齐 CI 实发清单, 别手敲哈希。

## 状态
HEAD `1bec3eb9`, ci.yml + ci_vbman 全绿, 三端同步。KafraDesk x86 剩 38 错: 主簇 A1-3段(A 未完: Lib.Enum.Member 折叠, 见 b850)/ A2类型/A3函数/A4Implements; 簇 C(ReleaseCapture)/D(memcpy)/E(tWNDCLASSEX)。

## ✅ b850 (typelib 3 段限定枚举成员, 簇 A1 续)
b848 只折 2 段 `Lib.Member`; 3 段 `WinSubHook.eWindowClass.PREDEFINED_BUTTON` 走 m22 时, 中间层 `WinSubHook.eWindowClass` 命中 EnumType (非 const), 发成未声明 `vb6_WinSubHook_eWindowClass.PREDEFINED_BUTTON` → C2224 (10 条)。
修: `visit(MemberAccessExpr&)` 入口加链顶闸: **仅 node.object 是成员访问(3+段)** 且 **链根标识符∈knownTypelibLibNames_** 且 **叶成员裸查为带 const 值 EnumMember/Constant** → 整链内联值。2 段仍走 b848/m22 (已证不伤 VBMAN.Json 等) → 零既有漂移。
证据: KafraDesk x86 **38→18**; cWindow 的 `eWindowClass.X` 全折 (AS_WINDOWCLASS=0 / PREDEFINED_BUTTON=1 / COMBOBOX=2 / EDIT=3 / LISTBOX=4 …); SnowCalcBox 仍 exit0 运行 OK。
守门: tests/b850_tlb_enumqual(vendored WinSubHook.tlb 相对引用, 三段限定) + Test-EmitcShape('b = 1;'/'c = 2;') + Test-EmitcAbsent('vb6_WinSubHook_eWindowClass') + check_b850_tlb_enumqual.ps1。GA run `04679d53` 全绿, emit 硬漂移 0, 三端同步。

## KafraDesk 剩余 (18 C 错)
- **A 未完**: A2 类型 (`As WinSubHook.eMsg`) / A3 函数 (`WinSubHook.CallWindowProc(...)` 6 条 C2063+C2198) / A4 `Implements WinSubHook.iSubclass` (+ 相关 `iSubclass*→VARIANT` C2440 2 条)。
- **C**: ReleaseCapture 零参裸 Sub 调用→退隐式变量 (2 条 C2063, 与 A3 部分重叠)。
- **D**: memcpy C2172 6 条 (ucShadow/frmMain/frmPopup 的 UDT/CopyMemory 传结构体当指针)。
- **E**: 其它 C2440 (含 typelib UDT 编组 `vb6_type_tWNDCLASSEX → const WNDCLASSEXW*`, `me->m_Style = vb6_ChkLong(vb6_VariantToLong(m_def_Style))` 里 long 赋给 Variant 字段 1 条)。

## ✅ b851 (typelib TKIND_MODULE [dllimport] 函数全局 Declare + 剩余 18 错清零)
诊断: 剩余簇 D/E/A3/A4 不是共享实参装箱/取址路径的问题 (cgen_expr_call_arg_emit.inc 的 isSimpleIdent/UDT field chain → `&` 逻辑本来完善), 而是 WinSubHook.tlb 的 TKIND_MODULE 函数带 `[dllimport]` 入口却未在 C3 登记为全局可调用 Declare 符号 → 裸名/库限定调用退成 `vb6_WinSubHook_<F>` 或隐式 VARIANT, 形参表不成立 → CopyMemory/GetWindowRect/RegisterClassEx(rc/OSV/wc) 的 C2172/C2440。共享 arg 路径未改。
实现:
- typelib_parser: parseModule 每函数调 `GetDllEntry` → `ComMemberInfo.hasDllEntry/dllName/dllEntry`。
- driver_semantics: `makeTypelibDllImportSymbol` / `typelibAbiToVb6` / `typelibDiProtoType` 按 ABI 映射 ParameterInfo (char*/wchar_t*→String ByVal, void*→Any, tXXX*→UDT ByRef, 标量指针→ByRef 标量, 接口→Object ByVal, 标量→ByVal) + DI target `vb6_di_<entry>` + extern 原型; 以 isBuiltin Declare 注册共享层 (全工程可见); char* 形参入口加入 `collectDeclareAnsiNames`; `projPubProcs` 补 `case ASTNodeKind::DeclareDecl` (跨模块零参 Public Declare Sub 裸调用 ReleaseCapture 不再退隐式 VARIANT)。
- cgen: 头文件注入 `VB6_TLBDI_<TARGET>_DEFINED` 原型 guard (`ensureTypelibDiProto`); 裸名 Declare 分支 + 库限定 m22 分支直发 `vb6_di_*`; 库限定查找优先共享层 typelib 符号 (本模块同名 Private Declare 遮蔽时, 如 cSubclass 的 CopyMemory, `WinSubHook.CopyMemory` 仍走 typelib 入口); callee_params 保留 typelib 形参表 + 库限定 MemberAccess 的 ANSI 编组; A4 ObjPtr: knownTypedComVars_ 标识符不算 definite Variant → 不再包 `vb6_VariantToObjectVal`; frmMain:911 跨窗体菜单控件数组 UBound/LBound 发 `count()-1`/`0`; 跨窗体 PopupMenu 发 `vb6_MenuTrackPopupProxy(proxy, ownerHwnd)`。
- RTL: 10 个 DI 桩 — user32: DefWindowProcA/RegisterClassExA/UnregisterClassA/GetRegionData/ExtCreateRegion; win32: FindResourceA/LoadLibraryExA; com: RegCreateKeyExA/RegDeleteValueA/RegSetValueExA; `di_stubs_manifest` 1142→1152 (check_di_stubs PASS); `vb6forms_menuproxy.c` 新增 `vb6_MenuTrackPopupProxy` (SetForegroundWindow + TrackPopupMenu 不带 TPM_RETURNCMD 走既有 WM_COMMAND 菜单派发 + PostMessageW WM_NULL)。
证据: KafraDesk x86 C 错 **18→3→0**; 最终 exit 0, 产出 `.build/probe_kafra/KafraDesk Original.exe` (2,400,768 bytes), 无 c3-error.log, 仅剩 VB3001 'WinSubHook' 未声明警告; 夹具 tests/b851_tlb_dllimport 实编实链 exit 0 出 B851.exe; 静态 census 门全绿。
守门: tests/b851_tlb_dllimport (vendored WinSubHook.tlb; b851.bas + b851decl.bas + F.frm) + Test-EmitcShape('b851_tlb_dllimport_shape', 10 针) + Test-EmitcAbsent('b851_tlb_dllimport_no_old_path') + check_b851_tlb_dllimport.ps1。GA run `57074291` 全绿, emit 硬漂移 0 (仅 +3 新行), 三端同步。
踩坑: ① Test-EmitcShape 跑默认架构 (x64), ObjPtr(Long) 赋 Long 有 `vb6_ChkLong(...)` 包裹; `--arch x86` 里才是裸 `vb6_ObjPtr` (首跑 vbp#1 因此红, 已对齐)。② check_crossmod_declare_ansi 对 `knownDeclareAnsi_.count(funcLower)` 的计数由 1 改 2 (裸名 + b851 库限定分支)。

## KafraDesk 当前状态 (b851 后)
- 编译链接: **0 C errors**, x86 完整出 exe (2,400,768 bytes), 无 c3-error.log; 仅剩 VB3001 未声明标识符 'WinSubHook' 警告 (不影响产物)。
- 下一步: 运行期验收 — vendoring KafraDesk 进 tests/ + GuiCases (x86/close/标题) + DEP/thunk WNDPROC 验证 (cSubclass 汇编 thunk → CI DEP=OptOut 崩 0xC000041D, 需初始化起点 SetProcessDEPPolicy(0), 同 blade-422/McListBox)。

## ✅ b852 (UDT 内联定长数组 UBound/LBound 折叠, 运行期错误 9)
首过出 exe 后试跑 exitCode=9: `cSubclass.Class_Initialize` 的 `With CodeBuf.Code: For i = ARRAY_LB To UBound(.Buf)` 发成 `vb6_UBound(_vb6_with_0->Buf, 1)`; UDT 字段 `Buf(ARRAY_LB To 272) As Byte` 在 C 侧是裸 `uint8_t Buf[273]`, 运行期却按 SafeArray1D* 读首字段 → 抛错误 9。`ARRAY_LB` 是模块级 `Private Const ARRAY_LB As Long = 1`, Type 预扫描早于 Const 注册。
- 修: `TypeMember::arrayLower` (ast_decl.hpp / parser_decl.cpp 保存 `lower To upper` 的下界 / ast_clone.cpp clone) → `UdtMemberInfo::fixedLBounds/fixedUBounds` → `SemanticAnalyzer::fillTypeMemberFixedBounds(TypeDecl&)` 在 `registerDecl` 之后折各维常量界; `cgen_expr_call_builtin_fixup.inc` 的 `vb6_UBound`/`vb6_LBound` 最前折叠 UDT 内联定长数组 (WithMember/MemberAccess、缺省维号 1、越界或动态维度回退旧路, 发 `/* udt fixed array UBound/LBound */` 注释)。
- 证据: KafraDesk x86 重新编译 exit=0, 越过错误 9; 夹具 emit `i = 272 /* udt fixed array UBound */;` / `j = 1 ... LBound` / `5` / `2`, 无 `vb6_UBound(_vb6_with_`。
- 守门: tests/b852_udt_fixed_bounds (B852.vbp + b852.bas) + scripts/check_b852_udt_fixed_bounds.ps1 + run_tests 静态门/正反针。

## ✅ b853 (KafraDesk 运行期阻塞批修复)
1. **错误 13 `As Form` 形参属性误命中内置 `Left`**: `modAFS.SetAlwaysOnTop(target As Form, ...)` 的 `target.Left / 15` 被 `inferExprType` 末尾 `lookupModule("Left")` 判成 String, 生成 `vb6_NumVal(vb6_ComGetIntProp((*target), L"Left"))` → 运行期把整数当 BSTR 解引用。修: `cgen_state.inc` 新增按过程登记的 `formObjFormals_`; proc/func/prop 三入口清空并在形参类型为 `Form/MDIForm/VB.Form` 时插入; `ctrlTypeOfMemberObject` 在已知窗体模块名分支后识别 `formObjFormals_` → `FrmControlType::Form` (只影响类型推断, 不改成员发码)。证据: `vb6_Num_Div((double)(vb6_ComGetIntProp((*target), L"Left")), (double)(15))`。
2. **Form_Activate 早于延迟 Form_Load**: `CreateWindowEx` 期间 `WM_ACTIVATE` 早于 0x7FF0 延迟 `Form_Load` 派发, frmPopup 的 `me/curMsg/数组` 未就绪 → 读未分配动态数组 `memo(0)` 错误 9。修: `cgen_form_wndproc_dispatch.inc` 的 `case WM_ACTIVATE:` 开头加与 WM_SIZE 同款门: 有 `Form_Load` 时发 `if (!vb6_formLoaded_<F>) break;`。既有 FrmEvents/SnowCalcBox 发码因此有意变化并已登记 (行为修正: 加载前不再派发 Activate)。
3. **AV: 窗体 `Implements WinSubHook.iSubclass` + `Subclass Me.hWnd, Me`**: 旧发码把窗体 `Me` 当 `&vb6_hwnd_frmPopup` (HWND 地址槽) 传给 `Owner As WinSubHook.iSubclass`, 壳代码 `ObjPtr(Owner)` 解引用 HWND 崩 AV; 且全限定接口名与工程级 legacy 形状表短键 `"isubclass"` (RagButton2.ctl `Implements iSubclass`) 不一致。修: 新增 `CCodeGen::emitFormLegacyComIfaceImplTables` (cgen_iface_vtbl.cpp; 跳过新式 ivref 接口; 形状表全名查不到时按末段再查; 用 canonical `ifaceSlotKeyNamed` 匹配 `<I>_<Slot>` 窗体成员; 发 `__stdcall` thunk + vtable 前 7 槽 NULL、槽 7/8 对应 After/Before (对齐 cSubclass 壳 call [eax+0x1C]/[eax+0x20]) + 静态 `vb6_comobj_<F>_<I>` 与 `vb6_comiface_<F>_<I>`), generate_c_open 在 `emitFormIfaceImplTables` 后调用; `cgen_expr_call_arg_emit.inc` 的 Me 实参分支改以 `cParamTypedComIfaceCType(calleeParams[i])` 判 COM 接口 (Qualified `WinSubHook.iSubclass` 的 `lookupTypeSymbol` 实际查不中, 是此前分支从未触发的原因), 全名或末段命中 `formImplIfaces_` 时 ByVal 传单例值 / ByRef 传 `&`。
   - 证据: KafraDesk bg.frm/frmPopup.frm 发 `vb6_cSubclass_Subclass(..., (&(int32_t){vb6_GetControlHwnd(...)}), &vb6_comiface_frmMain_iSubclass / ..._frmPopup_iSubclass);`; vtable 槽 7/8 = After/Before。
4. **宿主模型 RTL (`src/rtl/core/vb6forms/uc/detail/`)**:
   - `uc_hostmodel_getprop.inc`: 补 `Icon` (WM_GETICON / GetClassLongPtrW 回退, 修 frmTray.Form_Load Me.Icon 438), `Picture` (走既有 `vb6_GetControlPicture`, AddRef 后以 object variant 返回, 修 frmMain.Picture 读侧 438), `ListView.Arrange` (对称读侧); `uc_hostmodel_setprop.inc`: 补 `ScaleMode` (与读侧 `vb6_SetScaleMode` 成对) 与 `SysListView32 Arrange`; `uc_hostmodel_call.inc`: `Controls(name)` 用 `vb6_ho_variantToBstr(a)` 接受 ByRef BSTR 实参 (SuperRagButton `Parent.Controls(myRsrc)` 此前掉进数值下标分支报 438 且皮肤资源整批丢); `vb6forms_listview.c` + `vb6forms_prop_ctrl.h`: `Vb6ListView.arrange` + `vb6_ListView_Get/SetArrange` 同步 LVS_ALIGN* 样式与 `LVM_ARRANGE`。注意改动 RTL `.inc`/`.c` 后需 touch `src\rtl\core\vb6forms\uc\uc_hostmodel.c` 让 build.bat 重建 `c3rtl.rc.res` 并链接新 C3.exe。
- 运行证据: 最新 C3 重编 KafraDesk x86 exit=0, `KafraDesk Original.exe` (约 2,404,864 bytes) 在 `.build\runtime_kafra\` 带 `C3_CRASH_TRACE/C3_ERR_TRACE/C3_HOST_TRACE` 启动 3 秒保持运行, 无 `C3_HOST_438`/`C3_HOST_MEMBER_MISS`/`Unhandled`; PrintWindow 可抓到主窗 “桌面助手” / frmPopup / Form1 (“您有 2 个信息在记事簿中。”)。`err13.txt` 仍有约 708 条 `C3_LATEBIND_MISS` (未致命, 待诊断)。
- 守门: tests/b853_kafra_runtime (B853.vbp + F.frm + b853.bas + CHookShim.cls + vendored WinSubHook.tlb) + scripts/check_b853_kafra_runtime.ps1 + run_tests 静态门/正反针 (x64 默认 emit)。另更新既有 census: `check_legacy_slot_key_owners` P3 9→10 / cgen_iface_vtbl 2→3 (b853 用 canonical 槽键配窗体实现); `check_class_refcount_authority` legacyIfaceSlots 11→13 (全名/末段两次查槽)。

## 登记 / CI / 状态 (b852+b853)
- 提交: `262e1112` fix(cgen/b852-b853) (源码+夹具+静态门+census 计数); `4325ccb0` 登记 emit-manifest (新 b852/b853 四行 + FrmEvents/SnowCalcBox 因 WM_ACTIVATE 门的有意漂移, 其余 hermetic 0 漂移)。
- CI: GitHub run `50835609212` (head `4325ccb0`) **23/23 success** (Build/Emit manifest/compile #1-#2/vbp #1-#12/bas/gui/smoke/syntax/asm/baseline)。
- 本地 `run_tests.ps1 -Category compile` 196 pass / 5 fail: 4 个已解释并单独复跑绿 (builtin_com_sigs 被残留 session 清理提示污染 -> 重跑绿; legacy_view_arg_owners 因 src 下遗留 ignored `.bak` 被 `*.inc` 通配扫到, 移走后绿; legacy_slot_key_owners / class_refcount_authority 按新合法调用更新预期后绿); 剩 extender_global_census 本机 PhotoDemon 宿主 OOM (`bad allocation`, 既有测试脚本 owner 反查未排除 photodemon vbp 的本机环境问题, CI 绿)。干净工作树/CI 无此 `.bak`。
- 踩坑: ① `tests/run_tests.ps1` 原始文件是混合行尾 + UTF-8 BOM; 用全量读写编辑务必保留原行尾与单 BOM (否则 git diff 变整文件 43k 行或双 BOM 造成 ParserError)。② `tests/emit_manifest` 本地清单跑 ~10+ 分钟; 新夹具 4 行 + 2 个既有 WM_ACTIVATE 门漂移需 `scripts/rebless_emit_manifest.ps1 -Manifest .build\emit-manifest.new.txt -Bless` 登记。

## 下一步建议
- 继续运行期验收: 更深交互路径 (托盘/弹窗按钮/列表项/皮肤资源加载/cSubclass After-Before 回调/窗体关闭) 实际驱动并检查; 诊断 `C3_LATEBIND_MISS` (~708) 是否有实质失效。
- 旧台账挂账: vendoring KafraDesk 进 tests/ + `$script:GuiCases` (x86/close/标题) + **DEP/thunk WNDPROC** (cSubclass 汇编 thunk 在 CI DEP=OptOut 可能 0xC000041D, 需初始化起点 `SetProcessDEPPolicy(0)`, 同 blade-422/McListBox) 尚未验证/实施。

## ✅ b854 (运行期 C3_LATEBIND_MISS 708→0 + ImageList 设计图/皮肤链)
现象: b853 出 exe 后 `err13.txt` 有 708 条 `C3_LATEBIND_MISS`（354 `ListImages` + 354 `Draw`），frmPopup 按钮图标与 RagButtonResource 皮肤不显示。
根因（四条链路叠加）:
1. `RagButtonResource.ctl` 的 `Property Get ImageResource()` 没写 `As` 返回类型；`cgen_decl_prop.cpp:473` 原条件 `PropertyGet && node.returnType` 使它只赋 `vb6_ret_ImageResource = ...` 却没有 `return`，MSVC 返回未定义槽 → 调用方拿到空 Variant，`myImageList = Nothing`。
2. `.ctl` 设计面无窗口 `MSComctlLib.ImageList ImageList1` 从未在 `ucHostInit` 创建，`vb6_com_ImageList1` 恒 NULL，`.ctx` 设计图从未灌入。
3. `Vb6ImageList` 本体是裸 `HIMAGELIST` 开头结构体，不是 `IDispatch`；`ListImages` / `ListImage.Draw` 没有晚绑定入口，且 `ListImage` 成员表缺 `Draw`。
4. `frmPopup.ImageList1.ListImages("k")` 的窗体自身控件被当未知宿主属性发成 `vb6_ComGetObjectProp(vb6_hwnd_frmPopup, L"ImageList1")`（self-form 控件分支因 `inMemberObjectEmit_` 抑制）。
额外发现: `mid/midup` 设计图 2×20 小于 `ImageWidth=8, ImageHeight=20`，comctl32 `ImageList_Add` 失败导致旧行为只入 4 张图（`count=4`，`midup` 查不到）；且设计期 `.frx` 图 `entry.pic=NULL`，`ListImage.Picture` 挂不到按钮。
修:
- `src/backend/decl/cgen_decl_prop.cpp`: PropertyGet 统一补 `return currentReturnVar_;`（不再要求显式 returnType；无 `As` 时上方已补成默认 `vb6_VARIANT`）。
- `src/backend/detail/expr/cgen_expr_member_form_builtin.inc`: self-form 分支在 `inMemberObjectEmit_` 且控件类型为 `FrmControlType::ImageList` 时，以「对象值已就绪」空成员名标记直接交回 `makeCtrlHwndArg`（`vb6_com_X`）让外层续链 `ListImages`。
- `src/backend/module/cgen_form.cpp`: `.ctl` 的 `ucHostInit` 增加 `ImageList` 原生创建（`if (!vb6_com_X)` 保护，共享设计图资源），按 `ImageWidth/ImageHeight` 调 `vb6_ImageList_Create`，遍历 `Images/ListImages` 从 `.frx` 读 `Picture` 并调 `vb6_ImageList_AddDesignTimeImage`，同时登记 `imageListVars_`。
- `src/rtl/core/vb6forms/vb6forms_imagelist.c`: `Vb6ImageList` 首槽加 `IDispatch lpVtbl` + ref，实现 `il_*` COM 入口，暴露 `ListImages`（0 参集合 / 1 参 `vb6_MemberObj_ImageList_Item`）/`ImageWidth`/`ImageHeight`；`Destroy` 改 Release；`Vb6ImageEntry` 增 `orig/bw/bh`，小图入表失败时用 `il->w×il->h` 兼容位图占位保持下标对齐，`ListImage.Draw` 优先 `orig` 原尺寸 `BitBlt`，`ListImage.Picture` 对设计图现造 `IPicture`。
- `src/rtl/core/vb6forms/vb6forms_memberobj.c`: `kListImageNames` 加 `Draw`，`memInvokeListImage` 接 `DISPPARAMS*` 并分派 `vb6_ImageList_DrawAt`，新增导出 `vb6_MemberObj_ImageList_Item`；`vb6forms_prop_ctrl.h` 补声明。
运行证据: 去探针后的最终 `.build\C3.exe` 重编 KafraDesk x86 exit=0（仅剩 VB3001 WinSubHook 警告），无探针 exe 试跑 `err19.txt` 266 行：`C3_LATEBIND_MISS=0`（旧 err13=708）、`C3_438=0`、`Unhandled=0`；带探针版当时读数 6 张设计图 idx=1..6 全入、354 次 `ListImages`/`Draw` 全命中，resize 后 frmPopup 截图可见底部 `?`/记事/删除图标及皮肤底图。
守门: 新夹具 `tests/b854_imagelist_dispatch/`（B854.vbp + Mod854.bas + RagRes854.ctl + Frm854.frm）+ `scripts/check_b854_imagelist_dispatch.ps1`（PASS）+ `tests/run_tests.ps1` 静态门/emit 正反针；`emit-manifest.expected.txt` 已登记新夹具 2 行（硬漂移 0，ucTreeView env 档刷新）。本地 compile 回归结果与提交/CI 见下一条状态。
## 状态 (b854)
- 提交: `1f6c6a89` fix(cgen/b854) (源码+夹具+静态门+run_tests 登记); `653cc4fa` 登记 emit-manifest (+2 新行，硬漂移 0，ucTreeView env 档刷新)。
- 本地 `run_tests.ps1 -Category compile`: **197 PASS / 5 FAIL / 202**。4 项为本轮新文件守门问题且已修并单独复跑绿：`check_b854_imagelist_dispatch.ps1` 缺 UTF-8 BOM (PS5.1 解析失败，ps51_joinpath/test_helper_integrity/static_sentinel 三连带红 → 补 BOM 后 4 门全 PASS)、`emit-manifest.expected.txt` 混一行 LF (转纯 CRLF 后 K1..K3 PASS)。剩余 1 项为既有本机环境问题 `extender_global_census` (tests/photodemon/PhotoDemon.vbp `bad allocation`，CI 绿)。
- 踩坑: ① `tests/emit_manifest` 新增脚本必须带 UTF-8 BOM (CI 用 Windows PowerShell 5.1 解析)；② `emit-manifest.expected.txt` 必须纯 CRLF；③ `tests/run_tests.ps1` 仍保持字节级插入不改整文件行尾。
- CI: GitHub run `50881274918`（head `70881071`，workflow_dispatch）**23/23 success**（Build / Baseline / Emit manifest / compile #1-#2 / vbp #1-#12 / bas #1-#2 / gui / smoke / syntax / asm）。push 因末尾 docs 提交只动 ai/ 被 paths 白名单跳过，故手动 dispatch 补跑；github/origin 已同步 HEAD `70881071`。

## ✅ b855 (UC 设计期 PictureBox 事件接线 + 类 Me legacy COM 适配器)
现象: b854 清掉皮肤/ImageList 缺失后，运行期本地真实鼠标点击 frmPopup 的 Prev/Next（SuperRagButton）无任何切换反应（标签 `备忘 #2` 不变）。
根因（两处叠加）:
1. `RagButton2.ctl` 设计期 `picButtonMain`（VB.PictureBox）在 `.ctl` 的 `ucHostInit` 只创建 `vb6_UC_CreateDesignPicture`，未挂 WndProc 子类 → `picButtonMain_Click/MouseDown/MouseMove/MouseUp/DblClick` 全是死码，点击永远进不了 `UserControl_Click`。
2. 接通事件后暴露第二处缺陷: `UserControl_Initialize` 调 `mySubClass.Subclass picButtonMain.hWnd, Me` / `cClass.Subclass ..., Me`，生成代码原先传裸 `me`；`iSubclass` legacy COM 壳按真 COM 对象布局（`*self == vtbl`，槽 7/8 为 0x1c/0x20）调用，槽 8 读到 0 → 点击后/`WM_MOUSELEAVE` 崩在 eip=0。
修:
- `src/backend/module/cgen_form.cpp`: 把设计子控件事件循环扩展到 PictureBox，生成 `vb6_<Ctl>_ucDesignPicProc_<child>`，PictureBox 分支用 `vb6_InstallControlSubclass` 挂接，经 `vb6_UC_DesignCtrlOwner` 反查 UC 实例；PictureBox 不接 `Key*`/`Change`，不参与 `designNotify`。
- `src/backend/module/cgen_com.cpp` / `cgen_base_generate_c_open.inc`: 类/UC 模块的 legacy COM 接口在类结构体追加每实例持久 `vb6_iface_<I> __legacy_com_<I>` 槽；`emitInterfaceVtable` 生成 7 空槽 + 0x1c/0x20 adapter thunks 的 `vb6_comvtbladapter_<Cls>_<I>`（thunk 从 `iface->obj` 取回 `me` 再调实现成员）及 `vb6_legacy_com_iface_<Cls>_<I>(me)` helper；限定接口名（如 `WinSubHook.iSubclass`）在 shape/slots 表按末段短名回退，`ucShadow` 也获得 adapter。
- `src/backend/detail/expr/cgen_expr_call_arg_emit.inc`: 类/UC 模块把 `Me` 传给 legacy COM 接口形参时改交持久适配视图指针（ByRef 用 compound literal `&(vb6_ComIface_<I>*){ ... }`）。共享 arg 装箱路径未改。
守门: `tests/b855_uc_design_picture_events/`（B855.vbp + PicCtl855.ctl 设计期 VB.PictureBox `picMain` + CSink855.cls + Mod855.bas + vendored WinSubHook.tlb）+ `scripts/check_b855_uc_design_picture_events.ps1`（BOM+CRLF）+ `tests/run_tests.ps1` 静态门/emit 正反针；`scripts/check_class_refcount_authority.ps1` legacyIfaceSlots 13→18 处 / 7→9 文件。夹具 cl 编译 exit 0；`--emit-c` 含 `vb6_PicCtl855_ucDesignPicProc_picMain`、安装子类、`vb6_legacy_com_iface_PicCtl855_iSubclass(me)`。
运行期证据: 重编 KafraDesk x86 exit=0，无探针 exe 试跑 PID 4088，frmPopup 激活/置顶后真实鼠标点 Prev Static `0x90420` 标签 `备忘 #2`→`备忘 #1`，点 Next Static `0x90430` 切回 `备忘 #2`，进程保持响应，无崩溃栈；`err22.txt` 约 278 行，仅新增 `C3_ERR_LEDGER`，`C3_LATEBIND_MISS=0`、`C3_438=0`、`Unhandled=0`，`memos.txt` 仍 2 条未被点击改动；验收后已停止 PID 4088。
登记 / CI / 状态:
- 提交: `de5894fe` fix(cgen/b855)（源码+夹具+静态门+census 计数）；`00820a54` 登记 emit-manifest（新增 B855.vbp/Mod855.bas 2 行，b189_gate/K481_sat/b451_tv_sink/b461_tv_cur_sink/b853 因类 legacy COM adapter 形状更新，纯 CRLF+BOM）。github/origin 已同步 HEAD `00820a54`。
- CI: GitHub run `50904890559`（head `00820a54`）**23/23 success**。
- 本地 `run_tests.ps1 -Category compile`: **200 PASS / 3 FAIL / 203**；`static_sentinel_registration`（新调用行缺 4 空格缩进）与 `class_refcount_authority`（legacyIfaceSlots 计数）已修并单独复跑绿（修复后等效 202/203）；剩 `extender_global_census` 为本机 PhotoDemon OOM 已知环境问题（CI 绿）。
- 未覆盖 / 后续: `ucShadow`/`cWindow` 的 `Set .Owner = Me`（`iWindow` 接口）仍发 `vb6_cWindow_prop_set_Owner(..., &(void*){me})`，iWindow 无 legacy shape 表，是后续潜在运行期缺陷；更深 frm 按钮/右键菜单/ListView/memos.txt 保存/关闭重开/托盘与 DEP thunk 仍未全部验收。

## ✅ b856 (.frm 容器内嵌设计期 ImageList 创建 — frmAbout ImageList1)
现象: 运行期点 frmPopup「关于」打开 frmAbout 后，`ImageList1.ListImages("closeoff")` 等全部 `C3_LATEBIND_MISS`（一轮 12 条，disp=00000000 kind=null），frmAbout 的关闭/最小化/按钮图片均丢。
根因: `frmAbout.frm` 的 `Begin MSComctlLib.ImageList ImageList1` 嵌在 `Visible=False` 的 `VB.PictureBox picPopup` 内；`.frm` 顶层创建循环只扫 `formDesc.formControl.children`（直系），容器子控件 `emitChildControls` 对 `controlTypeToWin32Class()==NULL` 的 ImageList 直接 `continue` → `vb6_com_ImageList1` 恒 NULL（声明/访问器存在但创建与设计期加图全缺）。
修:
- `src/backend/detail/module/cgen_form_create_controls.inc`: 把顶层 ImageList 创建+frx 设计图片灌入抽成 lambda `emitNativeImageListInit(ilCtrl)`，顶层 ImageList 分支改为调用。
- `src/backend/detail/module/cgen_form_frame_menu.inc`: `emitChildControls` 在 `findUserControlSpec` 工程内 UC 判定**之后**、`childClass==NULL` 判定之前认领 `FrmControlType::ImageList`，走同一 lambda 并 `childCtrlId++`。注意顺序必须在工程 UC 判定之后：`b406_nested_imagelist_uc_slot` 的工程 `.ctl` 名为 `MyImageList` 也会被归成 ImageList，首版放前面会误伤 b406（发码硬漂移 1），已纠正后硬漂移 0。
守门: `tests/b856_nested_imagelist/`（`B856.vbp`、`Frm856.frm` 含 `Begin VB.PictureBox picHolder` + 内嵌 `Begin MSComctlLib.ImageList ImageList1` + `Picture = "Frm856.frx":0F63`、`Frm856.frx`、`Mod856.bas`）+ `scripts/check_b856_nested_imagelist.ps1`（BOM+CRLF）+ `tests/run_tests.ps1` 静态门/emit shape/absent 针；fixture emit 输出含 `vb6_ImageList_Create((void**)&vb6_com_ImageList1, 9, 9);` 与 `vb6_ImageList_AddDesignTimeImage((void*)vb6_com_ImageList1, L"k", vb6_frx_imglist_Frm856_ImageList1_1, ...)`。
运行期证据: 重建 KafraDesk x86 exit=0；启动实例激活 frmPopup 后点 About（id=109, `0x18043C`）→ 顶层出现 `VB6_Form_frmAbout`，`err26.txt` 中 `C3_LATEBIND_MISS=0`（修前每轮 12 条），进程存活；另验证 Add→Cancel：点新建进入红字「正在写备忘文件 #2」，点取消恢复「备忘 #1」，memos.txt 与验收前逐行一致，进程存活、misses=0；验收后进程已停。
登记 / CI / 状态:
- 提交: `d4d1d69b` fix(cgen/b856)（源码+夹具+静态门+run_tests）；`943cc4c9` 登记 emit-manifest（仅新增 b856 两行；存量硬漂移 0 / env 0；b406 工程 UC 不再误伤）。github/origin 已同步 HEAD `943cc4c9`。
- CI: GitHub run `50921975161`（head `943cc4c9`）**23/23 success**。
- 本地 `tests\run_tests.ps1 -Category compile`: **203 PASS / 1 FAIL / 204**；唯一 FAIL 为本机 `extender_global_census` 的 PhotoDemon.vbp 已知 OOM 环境问题（手动终止涨到 9.6GB 的 C3 后记为 emitted 0 bytes；CI 绿），b856 静态门与所有其他用例全绿。
- 备注: frmPopup 的布局在 120 DPI 下被 `modAFS` 0.8 缩放、窗口宽度小于子控件绝对 X 时（如 Delete id=112）点击坐标落在窗口外，属于已挂账高 DPI 布局问题，不是按钮事件未接线；必要验收前先 activate 再 topmove 拉到 360x420 可点到。

## ✅ b857 (裸 PopupMenu <OtherForm>.<Menu> 跨窗体菜单代理 — frmMain 右键菜单)
现象: b856 运行验收中主窗体右键无菜单弹出。`bg.frm` (VB_Name = frmMain) 自身没有 `VB.Menu`, 但 `Form_MouseDown` 写 `PopupMenu mnuForm.mnu1`, 菜单挂在隐藏窗体 mnuForm 上。
根因: 旧裸 `PopupMenu` 分支只取首实参成员短名 `mnu1`, 再按当前模块生成 `GetSubMenu(GetMenu(frmMain), 0)`; frmMain 无菜单 → `GetMenu` 返回 NULL, `TrackPopupMenu` 无可弹菜单。b851 只覆盖了限定式 `mnuForm.PopupMenu ...`。
修: `src/backend/stmt/cgen_call.cpp` 的裸 `PopupMenu` 分支在旧短名回落前识别首实参 `MemberAccessExpr` (`<窗体名>.<菜单名>`); 宿主名经 `knownFormTypeVars_` 别名归一后 ∈ `knownFormModuleNames_` 且非当前模块 → 发 `{ /* PopupMenu <Owner>.<Menu> */ vb6_MenuTrackPopupProxy(vb6_form_ctrl_<Owner>_<Menu>(), (void*)vb6_form_hwnd_<Owner>()); }`, 与 b851 限定式路径同构, 选中项由宿主窗体 WndProc 的 `WM_COMMAND` 派发 Click。
守门: `tests/b857_crossform_popupmenu/` (B857.vbp + F1.frm 无自有菜单/`PopupMenu F2.m1` + F2.frm 拥有 m1 + Mod857.bas 模块级同式) + `scripts/check_b857_crossform_popupmenu.ps1` (BOM+CRLF) + `tests/run_tests.ps1` 静态门/emit shape/absent 针。
证据: KafraDesk `--emit-c` 的 `frmMain_Form_MouseDown` 发出 `vb6_MenuTrackPopupProxy(vb6_form_ctrl_mnuForm_mnu1(), (void*)vb6_form_hwnd_mnuForm());`; 运行期右键后 `#32768` 菜单窗口出现。

## ✅ b858 (typelib 限定枚举类型数组 —— 修右键菜单「关闭」后运行期 error 450)
现象: b857 后右键菜单能弹出, 选底部「关闭」项 → VB 运行错误 450 (Wrong number of arguments or invalid property assignment), frmMain 未卸载; `err29.txt` 记录 `Unhandled error 450` / `pump caught err=450`。
根因: `err30` 探针 + `KafraDesk Original.map` 符号化定位到 `vb6_ObjectRequireScalar` (450 对象转标量), 调用来自 `vb6_ObjectScalarDouble`; 生成码对应 `cSubclass.DelMsgSub` 的 `aMsgTblB(i)` 读取。`cSubclass.cls` 声明 `Private aMsgTblB() As WinSubHook.eMsg` (`eMsg` 为 WinSubHook.tlb 的 TKIND_ENUM); driver 只按裸名登记 `eMsg` 为 EnumType(Long), `resolveArrayElemType` 拿整串 `WinSubHook.eMsg` 查符号 miss → 数组元素退 Object ⇒ 字段发成 `vb6_sa_ptr` (Object 数组), 元素里存的消息号整数被 `vb6_ObjectScalarDouble` 当非空活对象解引用 → 450; 关闭菜单 `Unload frmMain` → `Form_Unload` → cSubclass.DelMsg 触发。形参数组 `aMsgTbl()` 同样退成 `VB6_SA_AT(void*, ...)`。
修: `src/backend/expr/cgen_expr_array.cpp` 的 `resolveArrayElemType` 增加窄门控: `SimpleTypeRef.name` 含点号、前缀 ∈ `knownTypelibLibNames_` 且最后一个点后的裸名在类型符号表中为 `SymbolKind::EnumType` → 返回 `Vb6Type::Long`。不改动共享参数装箱路径; 仅限类型库限定枚举数组。
守门: `tests/b858_tlb_enum_array/` (B858.vbp + C858.cls 含类字段数组 `Private aTbl() As WinSubHook.eMsg` / `aTblB()` 与形参数组 `PutInto(aArg() As WinSubHook.eMsg)` + Mod858.bas + vendored WinSubHook.tlb) + `scripts/check_b858_tlb_enum_array.ps1` (BOM+CRLF) + `tests/run_tests.ps1` 静态门/emit shape/absent 针。
证据: 新 C3 重编 KafraDesk x86 exit=0; `kafra_emit_b858.txt` 发 `vb6_SafeArray1D* aMsgTblB; /* Long array */`、`VB6_SA_AT(int32_t, (*aMsgTbl), nEntry)` 等, 不再有 `vb6_ObjectScalarDouble` 于该路径; 运行副本实测右键 → 点菜单底部「关闭」项 → 进程干净退出 (`err33.txt` 无 `Unhandled`/`C3_ERR unhandled`/`pump caught err`, PID 已退)。
登记 / CI / 状态:
- 提交: `d0c3ab79` fix(cgen/b857-b858) (源码+夹具+静态门+run_tests 登记); `4fdc8f9f` chore(emit) 登记 emit-manifest (+4 新行: b857 2 + b858 2, 硬漂移 0 / env 仅编码差 341 未动 / 纯 CRLF+BOM)。github/origin 已同步 HEAD `4fdc8f9f`。
- CI: GitHub run `50936046913` (head `4fdc8f9f`) **23/23 success**。
- 本地 `tests\run_tests.ps1 -Category compile`: 首跑 **204 PASS / 2 FAIL / 206** (`extender_global_census` 本机 PhotoDemon OOM 已知环境问题 + `manifest_coverage` 首跑尚未登记 4 新行); Bless 后 `check_manifest_coverage.ps1` K1..K3 PASS (inputs=1514), 等效仅剩已知 PhotoDemon OOM 1 项 (CI 绿)。
- 下一步: frmPopup Delete 确认（MsgBox，先备份/恢复 memos.txt）、Mini/Exit/Nothing、ListView 项切换、mnuOptions/mnuFolder 菜单、mnuExplore、保存/新建/删除、关闭重开、托盘等仍在运行期验收清单; `ucShadow` 的 `Set .Owner = Me` (`iWindow`) 与高 DPI 0.8 缩放仍为挂账项。

## ✅ b859 (Dir() 无参续读 + attributes 过滤 — frmPopup 存储列表重复目录)
现象: 新建 `Storage\TestDir` 后 frmPopup 存储列表出现两条（`\Testdir` 与 `Testdir`），原因是 `ShowItems` 先 `Dir(curPath & "\*.*", vbDirectory)` 收目录、再 `Dir(..., vbNormal)` 收文件；旧发码把无参 `a = Dir` 发成函数指针 `vb6_Dir`，第一项之后读不到后续项，且 RTL `vb6_Dir` 完全忽略 attributes 位，`vbNormal` 那趟又交出目录。
修:
- `src/backend/detail/expr/cgen_expr_ident_builtin.inc`: 裸 `Dir`（非 callee 上下文）发 `vb6_Dir(NULL, 0)` 续读；调用路径保留裸 `vb6_Dir` 交给外层拼实参。
- `src/rtl/core/vb6rtl/vb6rtl_system.c`: `vb6_DirAccept` 按 VB6 口径比较 Hidden/System/Directory 位（`vbNormal=0` 拒目录/隐藏/系统，`vbDirectory=16` 放行目录与常规文件），首调缓存 attributes，新搜索/续读都过过滤；精确路径查询（`pathname` 无 `*`/`?`，如 `Len(Dir(folderPath)) > 0`）保留旧存在性语义，直接放行并跳过 `.`/`..`，避免破坏 `test_nonascii_fileio`；扫描用 `vb6_BSTR_Len(pathname)` 长度索引，避免直接解引用形参触发 `owned_temp_keeps` K12/K5 分类漂移（`vb6_Dir|0` 保持 keeps=0 / `handoff-reads:vb6_BSTR_Len`）。
守门: `tests/b859_dir_attributes/`（B859.vbp + ModB859.bas）+ `scripts/check_b859_dir_attributes.ps1`（BOM+CRLF；含精确路径语义与 BSTR 索引扫描检查）+ `tests/run_tests.ps1` 静态门/emit 正反针/双架构运行期登记。
证据: 夹具双架构输出 `B859-DIRATTR dir=1 file=1 / B859-NORMAL dir=0 file=1 / B859-DONE`；`test_nonascii_fileio` 全 Y；KafraDesk 新构建 ListView `LVM_GETITEMCOUNT=1`、状态 `已存储1 个项目.`；`check_owned_temp_keeps.ps1` PASS（305 行，keeps 0/1/U = 251/53/1，K12/K5 恢复）。
登记 / CI / 状态:
- 提交: `5b3fa569` fix(cgen/b859)（源码+夹具+静态门+run_tests）；`84c5a579` 登记 emit-manifest（b859 两行）；回补 `67d76401` fix(rtl/b859) 精确路径存在性语义；`e1169a16` fix(rtl/b859) 扫描改 BSTR 长度索引修 `owned_temp_keeps`；`8a773b8c` chore(b859) 静态门补检查。github/origin 已同步 HEAD（含 b860 提交 `320a37e1`）。
- CI: GitHub run `50958657430`（head `320a37e1`）**23/23 success**；前序 run `50958213118`（head `e1169a16`）亦 **23/23 success**（含 compile #1）。

## ✅ b860 (ListView.SelectedItem 对象链 + 原生选中同步 — frmPopup 双击目录)
现象: 继续实测 frmPopup 存储列表双击目录时 `[C3_HOST_438 #1] site=GetProp name="SelectedItem" obj=... isWin=1 cls=SysListView32`；旧发码是 `vb6_ComGetProp(vb6_ComGetObjectProp(vb6_hwnd_ListView1, L"SelectedItem"), L"Text")`，把 HWND 当 IDispatch 查属性；RTL 也缺 SelectedItem 出口，且 `vb6_ListView_GetSelectedIndex` 只读内部 `items[].selected`，用户鼠标点击后不同步。
修:
- `src/backend/detail/util/cgen_state.inc`: `memberCollectionObjectExpr` 增加 `selecteditem` 分支，经 `listViewHwndExprOf(hostExpr)` 发 `vb6_ListView_SelectedItem((void*)<lvHwnd>)`；`isObjectReturningCallText293` 识别该前缀。
- `src/backend/detail/expr/cgen_expr_member_generic_access.inc`: 两处链式接收者前缀清单增加 `vb6_ListView_SelectedItem(`。
- `src/rtl/core/vb6forms/vb6forms_listview.c`: `vb6_ListView_GetSelectedIndex` 先 `SendMessageW(LVM_GETNEXTITEM, -1, LVNI_SELECTED)` 取原生选中行，拿不到再回退内部 `items[].selected`。
- `src/rtl/core/vb6forms/vb6forms_memberobj.c` / `vb6forms_prop_ctrl.h`: 新增导出 `void* vb6_ListView_SelectedItem(void* hwnd)`（索引<1 返回 NULL，否则 `vb6_ListView_ListItemAt`）。
守门: `tests/b860_lv_selecteditem/`（B860.vbp + Form1.frm：选中前/后 `Is Nothing`、`SelectedItem.Text/Index`、清选后 `Is Nothing`）+ `scripts/check_b860_listview_selecteditem.ps1`（BOM+CRLF）+ `tests/run_tests.ps1` 静态门/emit 正反针/双架构运行期登记。
证据: 夹具 x64/x86 输出 `B860-PRE-NOTHING=True / B860-POST-NOTHING=False / B860-SEL-TEXT=beta / B860-SEL-INDEX=2 / B860-CLEAR-NOTHING=True / B860-DONE`；KafraDesk `--emit-c` 中 `If ListView1.SelectedItem Is Nothing` 发 `vb6_ListView_SelectedItem((void*)vb6_hwnd_ListView1) == NULL`，`SelectedItem.Text/Index` 走 `vb6_ComGetStringProp/ComGetProp(...)`，旧 `vb6_ComGetObjectProp(vb6_hwnd_ListView1, L"SelectedItem")` 消失；运行期实测单击选中行后双击成功进入 `Storage\TestDir`（状态 `已存储1 个项目.`→`已存储0 个项目.`，无 `C3_HOST_438/C3_LATEBIND_MISS/Unhandled`），`mnuOptions` 存储复位后状态恢复 `已存储1 个项目.`；无选中时 `SelectedItem.Text` 报错符合原码行为。
登记 / CI / 状态:
- 提交: `9e8c4ff3` fix(cgen/b860)（源码+夹具+静态门+run_tests）；`320a37e1` 登记 emit-manifest（新增 B860.vbp 1 行，硬漂移 0）。github/origin 已同步 HEAD `320a37e1`。
- CI: GitHub run `50958657430`（head `320a37e1`）**23/23 success**（Build / Baseline / Emit manifest / compile #1-#2 / vbp #1-#12 / bas #1-#2 / gui / smoke / syntax / asm）。
- 备注: `.build\b860_comctls_emit.txt` 为旧 C3 进程产物，ComCtlsDemo MainForm.ListView1 是工程内 UC 树，SelectedItem 仍走 `vb6_ListView_prop_get_SelectedItem`，与新分支不冲突；`EnsureVisible` 未登记仍是既有挂账。运行验收补充（b860 新构建，PID 9964，`err40.txt` 204 行：`C3_HOST_438=0 / C3_LATEBIND_MISS=0 / Unhandled=0`）：frmAbout 点击关于打开（`VB6_Form_frmAbout`，含 txtInfo 与 `About KDA`）并点右上关闭按钮正常卸载；删除当前备忘弹出原生 `#32770「删除备忘」` 对话框，点「否」memos 不变；Add 模式写入 `B861 runtime memo` 保存后 label `备忘 #3`、memos 增为 3 行；再点删除选「是」label 回 `备忘 #2`，此时 memos 尚未落盘符合原码（删除不调用 SaveMsg，只在 `Form_Unload` 保存）；`WM_CLOSE` 关闭主窗体触发 `frmPopup.Form_Unload` 后 memos 与备份逐字节一致（2 行）；重启后 `已存储1 个项目.`、`备忘 #2` 正常加载。第二轮验收（PID 7780，`err42.txt` 234 行：`C3_HOST_438=0 / C3_LATEBIND_MISS=0 / Unhandled=0`）：ListView 上右键 `PopupMenu mnuForm.mnuFolder` 弹出 `#32768` 两项菜单；选 `New Trunk` 打开模态 `VB6_Form_frmNewTrunk`；输入 `bad?name` 点 OK 弹出原生 `#32770` 提示含 `无效的路径符!`，未创建目录；改输入 `TestDirNew` 点 OK 创建 `Storage\TestDirNew` 并卸载窗体，重新激活 frmPopup 后列表状态刷新为 `已存储2 个项目.`（`mnuNewTrunk_Click` 本身不显式 Refresh，依赖 owner 激活时 `Form_Activate`→`ShowItems`）；测试后已删除 `TestDirNew`、memos 哈希与备份一致并关闭进程。第三轮验收（PID 11020，`err43.txt` 190 行：`C3_HOST_438=0 / C3_LATEBIND_MISS=0 / Unhandled=0`）：向 frmMain 投递 WM_RBUTTONDOWN/UP 弹出主右键菜单 `#32768`（185x206），WM_KEYDOWN ESC 可正常取消；向 frmTray 投递 `PK_TRAYICON(&H401)` 且 lParam=`WM_LBUTTONDBLCLK` 两次，首次 `frmMain.HideKafra` 使 `frmMain vis=False`，再次 `ShowKafra` 使 `vis=True`，进程存活无崩溃（托盘 WndProc 回调链通）；frmPopup Add 后点 Delete（Cancel）回到查看态，无错误，label 显示 `备忘 #1` 与原码 `lblMemo.Caption = "备忘 #" & curMsg` 口径一致（原码本身在这个分支少 +1，非 C3 回归）；测试后进程关闭、memos 哈希与备份一致、Storage 仅剩 `TestDir`。仍未覆盖项：`mnuFolder &Explore`、`OpenFolder` 实际资源管理器行为、主菜单子项选中行为、真实系统托盘图标点击。

第四轮验收（b860 新构建，PID 9708，`err44.txt` 202 行：`C3_HOST_438=0 / C3_LATEBIND_MISS=0 / Unhandled=0`）：向 frmMain 投递 WM_RBUTTONDOWN/UP 弹出主右键菜单 `#32768`，用 `VK_END`/多次 `VK_DOWN`/`VK_RETURN` 导航选中底部「关闭(&C)」项，进程干净退出、memos 哈希与备份一致，验证了主菜单项选择派发与 `mnux_Click→Unload frmMain→SaveMsg`。

## ✅ b861 (跨模块 Declare 别名目标全工程预登记 — frmPopup OpenFolder/ShellExecute 静默失败)
现象: 第四轮后继续验证 `mnuFolder &Explore`/`OpenFolder` 实际资源管理器行为：选中 `Storage\TestDir` 后向 mnuForm 发 `WM_COMMAND 1019`（`WM_COMMAND 1016` 可正常打开 frmAbout，确认派发链通），但无新的 `CabinetWClass` 窗口出现（直接 P/Invoke `ShellExecuteA("explore", "...Storage\\TestDir")` 返回 42 并成功打开，排除路径/环境问题）。
根因: `.vbp` 模块序中调用方 `frmPopup.frm` 排在声明模块 `modAPI.bas` 之前。modAPI 写 `Public Declare Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" ...`。旧逻辑要等声明模块自己的 header 在模块循环里被访问时才 `registerDeclareDiTarget`，frmPopup 先发码时查表 miss → 退裸 VB 名 `ShellExecute(...)`；`shellapi.h` 在 `/DUNICODE` 下已把 `ShellExecute` 宏展开为宽版 `ShellExecuteW`，而调用点按 VB6 语义已生成 `char* _ansi_*` ANSI 编组 → 窄缓冲交给宽 API，`ShellExecuteW` 静默返回失败。全工程预登记落地后同时暴露 modAPI 的 `Shell_NotifyIconA` / `LoadCursorFromFileA` 调用首次真实走 `vb6_di_*`，但 RTL 缺这两枚转发桩（x86 LNK2019 `_vb6_di_LoadCursorFromFileA@4` / `_vb6_di_Shell_NotifyIconA@8`）。
修:
- `src/backend/decl/cgen_decl_api.cpp` 新增 `CCodeGen::preRegisterDeclareAliasTargets(const std::vector<const DeclareDecl*>&)`：按与 `visit(DeclareDecl&)` 相同的库分类/导出名清洗/dynThunk 规则计算 `cLinkIdent`，用 `registerDeclareDiTarget` 做全工程 first-wins 登记，不改共享 arg 装箱路径；`src/backend/detail/util/cgen_api.inc` 公开声明。
- `src/driver/detail/driver_codegen_module_loop.inc`: 在模块 `for (size_t i...)` 发码循环之前遍历 `modules_` 的全部 `DeclareDecl` 调用预登记，消除调用/声明模块顺序依赖。
- `src/rtl/core/di/vb6_di_user32_stubs.c` 增 `vb6_di_LoadCursorFromFileA(BSTR)`；`src/rtl/core/di/vb6_di_shell_stubs.c` 增 `vb6_di_Shell_NotifyIconA(int32_t, void*)`（后者按 `NOTIFYICONDATAA` 内存布局透传，x86/x64 参数均在寄存器/栈上原样转发）。
守门: `tests/b861_xmod_alias_ansi/`（`B861.vbp` 中 `Form1.frm` 排在 `DeclApi.bas` 之前；`DeclApi.bas` 声明 `GetModuleHandle Alias "GetModuleHandleA"`（SDK A/W 通用宏名），`Form1.frm` 调用并检查非 0，输出 `B861-HANDLE-OK=True` / `B861-DONE`）+ `scripts/check_b861_declare_alias_order.ps1`（BOM+CRLF；检查预登记实现/声明/循环前调用/夹具模块顺序/run_tests 登记/RTL 两枚补桩）+ `tests/run_tests.ps1` 静态门、emit 正针（`vb6_di_GetModuleHandleA(_ansi_0) != 0`）、emit 反针（无裸 `GetModuleHandle(_ansi_0)`/`GetModuleHandleW(_ansi_0)`）与 x64/x86 运行期登记。
证据: 夹具双架构输出 `B861-HANDLE-OK=True / B861-DONE`；`--emit-c` 调用点直发 `vb6_di_GetModuleHandleA(_ansi_0)`；KafraDesk 新构建 x86 exit=0，`.build\k861_emit.txt` 的 `vb6_frmPopup_OpenFolder` 直发 `vb6_di_ShellExecuteA(...)`，不再有裸 `ShellExecute(...)`；运行期验收 PID 9788（b861 构建）：启动落在备忘录态，向 RagButtonMemo 的 Static 子窗（`0x3C0502`）投递 WM_LBUTTONDOWN/UP 切到查看态后 ListView 可见，物理点击第 0 行（`LVM_GETNEXTITEM=0`），向 mnuForm（`0x250622`）投递 `WM_COMMAND 1019` 后新 `CabinetWClass` 窗口 `0x320508` 标题为 `...\.build\runtime_kafra\Storage\TestDir - 文件资源管理器`，原有 explorer `0x301E0` 未受影响；验收后关闭新 explorer 与 frmMain，PID 9788 退出，`err46.txt` 202 行（`C3_HOST_438=0 / C3_LATEBIND_MISS=0 / Unhandled=0`），`memos.txt` 哈希与 `memos.pre_b861.txt` 一致，`Storage` 仅 `TestDir`。
登记 / CI / 状态:
- 提交: `37a29a9d` fix(cgen/b861)（源码+夹具+静态门+run_tests+RTL 补桩）；`e79939cb` chore(emit/b861) 登记 emit-manifest（新增 b861 2 行 + 22 行跨模块别名直发更新，数据行 1517→1519；`check_manifest_coverage` PASS inputs=1519 [.vbp=672 .bas=847]）。github/origin 已同步 HEAD `e79939cb`。
- CI: GitHub run `50973496124`（head `e79939cb`）**23/23 success**。
- 本地: `check_b861_declare_alias_order.ps1` / `check_b859_dir_attributes.ps1` / `check_b860_listview_selecteditem.ps1` / `check_owned_temp_keeps.ps1` / `check_manifest_coverage.ps1` / `check_vbp_fixture_census.ps1`（672 夹具/660 入册/12 基线/0 两头不靠）/ `check_static_sentinel_registration.ps1`（197 sentinels）全部 PASS；`run_tests.ps1 -Category syntax` 236 PASS / 0 FAIL。
- 备注: 未覆盖项仍包括主菜单子项选中（除关闭项外）、真实系统托盘图标点击、完整本地 compile 分片（本机 PhotoDemon `extender_global_census` 已知大内存卡住，CI compile #1/#2 全绿）；b861 运行验收中额外发现高 DPI 下 frmPopup 子控件坐标与实际窗口 rect 可能不一致（历史挂账），验收时通过子窗 hwnd 消息点击规避，不是 `OpenFolder` 路径缺陷。

## ✅ b862 (跨模块 UDT 定长串字段符号表长度兜底 + RTL FixedStrAssign 保内嵌 NUL — frmTray 托盘 tooltip)
现象: 用户手动验收托盘图标不显示。诊断出两条独立事实: ① `.build` 目录继承 `Mandatory Label\Medium Mandatory Level`，其下 exe 进程为 Medium 完整性而本机 Explorer/pwsh 为 High，`Shell_NotifyIconA` 返回 0 / `GetLastError()=5 (ERROR_ACCESS_DENIED)`；把同一 exe 复制到正常目录后进程为 High 且托盘图标项可注册。② 正常目录下同一 exe 托盘项 `InitialTooltip=湦e` 为乱码: `frmTray.Form_Load` 的 `With nid: .szTip = "桌面助手 Ver 2.31" & vbNullChar` 把跨模块声明于 `modAPI.bas` 的 `NOTIFYICONDATA.szTip As String * 64` 发成 `vb6_BSTR_AssignMove(&_vb6_with_0->szTip, ...)`，4 字节 BSTR 指针覆盖 `char[64]` 起始处；同时 RTL `vb6_FixedStrAssign` 遇第一个 NUL 即停，赋 `text & vbNullChar` 时会丢掉终止符并用空格填满。
修:
- `src/semantics/symbol_table.hpp`: `Symbol::UdtMemberInfo` 增加 `int32_t fixedStringLen = 0`；`src/semantics/semantic_analyzer_decl_type.cpp` 的 `fillTypeMemberFixedBounds` 在声明模块 Const 注册后补折标量 `As String * N` 长度并写入 `mi.fixedStringLen`（跨模块符号表拷贝自动携带）。
- `src/backend/cgen_util_classtype.cpp`: `fixedStrLenOfExpr` 提取 `lookupFixedStrLen`：先查本模块 `udtFixedStrFieldLen_`，未命中回退 `symTab_` 的 `udtMembers.fixedStringLen`；`MemberAccessExpr` 与 `WithMemberExpr` 两站共用，跨模块/声明模块后置时 `.szTip` 正确走 `vb6_FixedStrAssignFree(_vb6_with_0->szTip, 64, ...)`。
- `src/rtl/core/vb6rtl/vb6rtl_bstr.h`: `vb6_FixedStrAssign` 改用 `vb6_BSTR_ToANSILen` 取完整 ANSI 字节数并拷贝 `min(srcLen, cap)` 字节，保留内嵌 `vbNullChar`，余位仍补空格。
守门: `tests/b862_xmod_udtfixedstr/`（`B862.vbp` 中 `Form1.frm` 排在 `DeclType.bas` 之前；`DeclType.bas` 声明 `Public Type TNotif: szTip As String * 64: uID As Long`；`Form1.frm` 直接 `r.szTip = "abc" & vbNullChar` 与 `With r: .szTip = "xyz" & vbNullChar`，运行期输出 `B862-DIRECT-POS=4 / B862-DIRECT-LEFT=abc / B862-WITH-POS=4 / B862-WITH-LEFT=xyz / B862-WITH-UID=1 / B862-LEN=64 / B862-DONE`）+ `scripts/check_b862_xmod_udtfixedstr.ps1`（BOM+CRLF；检查符号表字段/补折/回退/RTL 保留内嵌 NUL/夹具模块顺序/run_tests 登记）+ `tests/run_tests.ps1` 静态门、emit 正针（`vb6_FixedStrAssignFree(r.szTip, 64, `、`vb6_FixedStrAssignFree(_vb6_with_0->szTip, 64, `）与反针（无 `vb6_BSTR_AssignMove(&r.szTip,` / `vb6_BSTR_AssignMove(&_vb6_with_0->szTip,`）、x64/x86 运行期登记。
证据: b862 夹具双架构手动编译运行输出均匹配上述 7 行；`--emit-c` 精确包含两条 `vb6_FixedStrAssignFree(..., 64, ...)`，旧 `vb6_BSTR_AssignMove` 消失。KafraDesk 用最终 C3 重建 `--arch x86` exit=0，`.build\probe_kafra\KafraDesk Original.exe` 2,415,616 bytes（2026-12-22 13:57:32）；复制到正常交付目录 `C:\Users\Administrator\DoubaoWork\chats\2026-12-21\new-chat\kafra_runtime\`（附 `Cursors/Storage/Original Data/Sakura Edition Data/RC`）启动 PID 5332，进程 High 完整性，`HKCU:\Control Panel\NotifyIconSettings` 新增键 `15501396665877744726`，`Uid=1`、`InitialTooltip=桌面助手 Ver 2.31`、`ExecutablePath=C:\Users\Administrator\DoubaoWork\chats\2026-12-21\new-chat\kafra_runtime\KafraDesk Original.exe`；验收后进程已停止。手动验收注意: 不要从 `.build` 下直接运行 exe（子目录继承 Medium 标签会导致 Shell_NotifyIcon Access Denied），请使用 `kafra_runtime` 等普通高完整性目录。
登记 / CI / 状态:
- 提交: `d8c63eb5` fix(cgen/b862)（源码+RTL+夹具+静态门+run_tests）；`57868c2c` chore(emit/b862) 登记 emit-manifest（新增 b862 2 行 B862.vbp/DeclType.bas，数据行 1519→1521，硬漂移 0，仅编码差 323 未动）。github/origin 已同步 HEAD `57868c2c`。
- CI: GitHub run `50985874046`（head `57868c2c`）**23/23 success**。
- 本地: `run_tests.ps1 -Category syntax` **236 PASS / 0 FAIL**；`check_b862_xmod_udtfixedstr.ps1` / `check_owned_temp_keeps.ps1` / `check_manifest_coverage.ps1`（inputs=1521 [.vbp=673 .bas=848]）/ `check_vbp_fixture_census.ps1`（674 夹具/662 入册/12 基线/0 两头不靠）/ `check_static_sentinel_registration.ps1`（198 sentinels）全部 PASS；本机完整 compile 分片仍受 `extender_global_census` PhotoDemon 大内存卡住已知环境问题影响（CI compile #1/#2 全绿）。
- 备注: 托盘图标真实鼠标点击、主右键菜单除关闭项外其余子项、高 DPI 下 frmPopup 坐标、`ucShadow`/`cWindow` 的 `Set .Owner = Me`、`vkListItemNames EnsureVisible` 等仍属后续运行期验收挂账。

## ✅ b863 (Form.ShowInTaskbar 解析 + BorderStyle=0 不再硬挂 WS_EX_APPWINDOW — 任务栏三个缩略图)
现象: 用户手动验收托盘图标恢复正常后反馈：运行时任务栏出现三个图标缩略图；按 Windows 常规一个软件只显示一个，主窗口之外的子窗体不应出现在任务栏。
诊断: C3 版 KafraDesk 的可见顶层窗体为 `frmPopup` / `frmMain` / `frmBlurb`（均 BorderStyle=0），exStyle 为 `0xC0008` / `0xC0000` / `0xC0000` —— `vb6forms.c` 的 `vb6_CreateFormWindowB` 对所有 BorderStyle=0 窗体硬挂 `WS_EX_APPWINDOW`，且 `cgen_form_prelude.inc` / `cgen_form_show.inc` 完全没有解析 `.frm` 的 `ShowInTaskbar`。三份 `.frm` 实际都写 `ShowInTaskbar = 0 'False`。对照原版 VB6 参考 exe（复制到 `C:\Windows\Temp\kafra_orig_ref` 运行枚举后终止）：三扇可见窗 exStyle 均 `0x80008`（`WS_EX_LAYERED|WS_EX_TOPMOST`，无 `WS_EX_APPWINDOW`），真实 owner 为隐藏的 `ThunderRT6Main`；`frmTray`/`mnuForm` 隐藏但保留默认 `WS_EX_APPWINDOW`。即原版这三扇窗本来就不上任务栏/Alt+Tab（托盘常驻型应用）。
修:
- `src/backend/detail/module/cgen_form_prelude.inc`: 解析 `ShowInTaskbar`（缺省 1；`intValue != 0` 为显示）写入 `formShowInTaskbar`。
- `src/backend/detail/module/cgen_form_show.inc`: 普通窗体创建按 `formShowInTaskbar` 在 `vb6_CreateFormWindowB(` 与 `vb6_CreateFormWindowEx(..., 0)` 间切换。
- `src/rtl/core/vb6forms/vb6forms_window.h` / `vb6forms.c`: 新增 `vb6_CreateFormWindowEx(..., int showInTaskbar)`；`showInTaskbar=0` 时 `exStyle &= ~WS_EX_APPWINDOW; exStyle |= WS_EX_TOOLWINDOW;`，仍不设真 owner —— 改设 `ThunderMain` 会让 `.NET Process.MainWindowHandle`（要求无主+可见）认不出主窗、宿主 GUI 套件集体超时（§56.73 旧实测）；`vb6_CreateFormWindowB` 改为转发 `showInTaskbar=1` 的包装。
守门: `tests/b863_showintaskbar/`（`B863.vbp` 三窗体：`FrmHidden` BorderStyle=0 + ShowInTaskbar=0、`FrmDefault` BorderStyle=0 不写 ShowInTaskbar、`FrmDialog` BorderStyle=3 + ShowInTaskbar=0；`FrmHidden.Form_Load` 用 `GetWindowLong(..., -20)` 输出 `B863-HIDE-APPWIN=0 / B863-HIDE-TOOLWIN=1 / B863-DEF-APPWIN=1 / B863-DEF-TOOLWIN=0 / B863-DLG-APPWIN=0 / B863-DLG-TOOLWIN=1 / B863-DONE`）+ `scripts/check_b863_showintaskbar.ps1`（BOM+CRLF；检查 cgen 解析/分支、头文件与 RTL 位操作/包装、不设 owner、夹具属性与 run_tests 登记）+ `tests/run_tests.ps1` 静态门、emit 正针（`FrmHidden`/`FrmDialog` 走 `CreateFormWindowEx` 且末参 0，`FrmDefault` 走 `CreateFormWindowB`）与反针（`FrmDefault` 不得走 Ex）、x64/x86 运行期登记。
证据: 夹具双架构手动编译运行输出均匹配上述 7 行。KafraDesk 新构建 x86 exit=0，`.build\probe_kafra\KafraDesk Original.exe` 2,415,616 bytes（2026-12-22 14:24:41，sha256 前 16 位 `2EF2C88560A12DA5`），已复制到 `C:\Users\Administrator\DoubaoWork\chats\2026-12-21\new-chat\kafra_runtime\`；`emit_only` 确认 `frmMain/frmPopup/frmAbout/frmNewTrunk/frmBlurb` 走 `vb6_CreateFormWindowEx`，`frmTray`/`mnuForm` 保持 `vb6_CreateFormWindowB`。启动新 exe 枚举：`frmPopup` ex=0x80088、`frmMain` ex=0x80080、`frmBlurb` ex=0x80080，三窗均 `appwin=False toolwin=True`（无 `WS_EX_APPWINDOW`），且 `Process.MainWindowHandle=0x4E03BC`（title `frmPopup`）仍非零，结论：任务栏缩略图 3→0，与原版 VB6 参考 exe 的 tray-only 行为一致。若后续希望主窗口保留 1 个任务栏按钮，需源工程把 `bg.frm`（frmMain）的 `ShowInTaskbar` 改为默认/True（其余两窗仍 False），不是 C3 侧缺陷。验收后进程已停止。
登记 / CI / 状态:
- 提交: `9b589d12` fix(cgen/b863)（源码+RTL+夹具+静态门+run_tests）；`e2efe84c` chore(emit/b863) 登记 emit-manifest（新增 b863 1 行 B863.vbp，数据行 1521→1522；2 份存量硬变化均为 legit `ShowInTaskbar=0` 的窗由 B 切 Ex：`tests/b817_form_bg_dpi/B817.vbp`、`tests/SnowCalcBox/SnowCalcBox.vbp`，另 4 份 env 档随登记、323 仅编码差未动）。github/origin 已同步 HEAD `e2efe84c`。
- CI: GitHub run `50993093472`（head `e2efe84c`）**23/23 success**。
- 本地: `run_tests.ps1 -Category syntax` 236 PASS / 0 FAIL；`check_b863_showintaskbar.ps1` / `check_owned_temp_keeps.ps1` / `check_manifest_coverage.ps1`（inputs=1522 [.vbp=674 .bas=848]）/ `check_vbp_fixture_census.ps1`（675 夹具/663 入册/12 基线/0 两头不靠）/ `check_static_sentinel_registration.ps1`（199 sentinels）全部 PASS；本机完整 compile 分片仍受 PhotoDemon `extender_global_census` 大内存卡住已知环境问题影响（CI compile #1/#2 全绿）。
- 备注: 主右键菜单除关闭项外其余子项、真实系统托盘图标点击、高 DPI 下 frmPopup 子控件坐标偏移、`ucShadow`/`cWindow` 的 `Set .Owner = Me`、`vkListItemNames EnsureVisible` 等仍属后续运行期验收挂账。
## ✅ b864 (遗留无清单 .res 工程保持 DPI-unaware + UC 设计面 ARDC/Cls/Font/ImageList/隐藏激活 — 记事簿缩小与按钮缺失)
现象: 用户手动验收反馈托盘右键「记事簿」后 `frmPopup` 每点一次越来越小（VB6 原版正常），且 C3 版底部 `<<`/`>>`、右侧三图标、`存储`/`关闭` 按钮缺失/空白。
诊断:
- 缩小: Kafra `modAFS.SetAlwaysOnTop` 按 `target.Left / 15` 写死 15 缇/像素；原版 VB6 exe 无清单、DPI-unaware（`GetProcessDpiAwareness=0`，96dpi 虚拟化）。C3 对带用户 `.res` 但无 `#1` 清单的工程仍注入 `<dpiAware>true</dpiAware>`，当前 120dpi 机上 `Left/Width` 是 12 缇/像素，`/15` 得到 0.8x 物理像素，每次 `Form_Activate`→`SetAlwaysOnTop` 再缩 0.8。
- 按钮空白: `RagButton2.ctl` 设计期 `picButtonMain` 设了 `AutoRedraw=-1`/`AutoSize=-1`，初始化里 `DrawBG` 往 `.hdc` 画 ImageList 皮肤并 `Refresh`；C3 `.ctl` 设计子控件分支只发 `vb6_UC_CreateDesignPicture`，没有应用这两个设计属性，也没有 ARDC 的 `WM_PAINT`/`WM_PRINTCLIENT` 贴屏。ARDC 记忆 DC 未同步控件 Font/ForeColor/BkMode；宿主 `Cls` 只清屏幕 DC 不清 ARDC；`ImageList.Draw` 的 x/y 是缇，C3 直接当像素传给 BitBlt（中段从 120px 起笔，53px 按钮只见 left 8px）。
- 额外发现: 启动时同线程显示其它窗体，Windows 给尚未可见的 `frmPopup` 送 `WM_ACTIVATE(WA_ACTIVE)`，C3 未查可见性就执行 `Form_Activate`，Kafra 的 `SWP_SHOWWINDOW` 把本应隐藏的记事簿提前弹出。
修:
- `src/driver/driver_link.cpp`: 识别 `legacyUserResNoManifest`（用户 `.res` 可解析但没有 #1 清单）；内置清单仍补 comctl6，但不写 `dpiAware` 段，保持经典 VB6 DPI-unaware 语义。
- `src/backend/module/cgen_form.cpp`: `.ctl` 设计期 PictureBox 在 `UserControl_Initialize` 前发射 `vb6_SetPictureAutoSize`/`vb6_SetAutoRedraw`（按设计属性）；AutoRedraw 设计 PictureBox 纳入子类化，其 proc 处理 `WM_PAINT`/`WM_PRINTCLIENT`，从 `VB6_AutoRedrawDC` 整幅 BitBlt 上屏。
- `src/backend/detail/module/cgen_form_wndproc_dispatch.inc`: `WM_ACTIVATE` 仅在 `IsWindowVisible(hwnd)` 时调用 `Form_Activate`。
- `src/rtl/core/vb6forms/uc/detail/uc_hostmodel_call.inc`: 宿主 `Cls` 对存在 `VB6_AutoRedrawDC` 的控件调 `vb6_ControlCls`，清记忆位图。
- `src/rtl/core/vb6forms/vb6forms_ctrl.c`: `vb6_GetControlHDC` 的 ARDC 分支 `SelectObject` 控件 Font、`SetTextColor` 控件 ForeColor、`SetBkMode(TRANSPARENT)`。
- `src/rtl/core/vb6forms/vb6forms_imagelist.c`: `vb6_ImageList_DrawAt` 入口按目标 DC 的 `GetDeviceCaps(LOGPIXELSX/Y)` 用 `MulDiv(x, dpi, 1440)`/`MulDiv(y, dpi, 1440)` 将缇转成像素。
守门: `tests/b864_legacy_dpi_uc/`（`B864.vbp` 含 `ResFile32="B864.res"`（无 #1 清单）、`Frm864.frm`（`GetDeviceCaps(GetDC(0), 88)` 输出 PPI；Load 隐藏 `FrmLazy864` 后发 `WM_ACTIVATE WA_ACTIVE` 验证不触发；再 Show 验证触发）、`FrmLazy864.frm`、`Mod864.bas`、`Uc864.ctl`（设计期 PictureBox AutoRedraw/AutoSize，`Cls`+`SetPixel .hdc` 红像素回读）双架构输出 `B864-PIC-AR=-1 / B864-PIC-AS=-1 / B864-ARDC-RED=1 / B864-DPI-PPI=96 / B864-HIDDEN-ACT=0 / B864-ACT=1 / B864-SHOWN-ACT=1 / B864-DONE`）+ `scripts/check_b864_legacy_dpi_uc.ps1`（BOM+CRLF；检查六文件源码、夹具与 run_tests 登记）+ `tests/run_tests.ps1` 静态门、emit 正针（`/* design AutoSize */`、`/* design AutoRedraw */`、WM_PRINTCLIENT ARDC、可见性 WM_ACTIVATE）与反针（旧无 `IsWindowVisible` 的 Activate 行）、x64/x86 运行期登记。
证据: b864 夹具手动双架构编译 exit=0 且输出与上述 8 行一致；`.build\C3.exe`（build6，2026-12-22 16:15）重建 x86 Kafra 产物 `.build\unaware_out\KafraDesk Original.exe` exit=0，manifest 日志 `user .res has no #1 (17 条资源，无 #1 清单) -> injecting the built-in one (comctl6 only, DPI-unaware legacy VB6)`；`measure_popup.ps1 -Clicks 3` 实测 PID 5336：`awareness=0`，startup `frmPopup vis=False size=350x399`，click 1/2/3 均 `vis=True size=350x399@(831,498)-(1181,897)` 稳定不缩；截图 `.build\final_popup3.png` 显示标题栏、备忘录白区、右侧三图标、`<<`/`>>`/`存储`/`关闭` 完整，对齐 `C:\Users\Administrator\Pictures\150828.png`。最终 exe 2,415,616 bytes（2026-12-22 16:27:40，sha256 前 16 位 `8986A32EEA0582A4`）已复制替换 `C:\Users\Administrator\DoubaoWork\chats\2026-12-21\new-chat\kafra_runtime\KafraDesk Original.exe`（源工程未改；编译使用等价参考路径的 `.build\diag_kafra\KafraDesk Orig.vbp`）。
登记 / CI / 状态:
- 提交: `4f5d87e4` fix(cgen/rtl/b864)（源码+夹具+静态门+run_tests）；`9480c81b` chore(emit/b864) 登记 emit-manifest（新增 b864 2 行 B864.vbp/Mod864.bas，数据行 1522→1524；6 行改写中 3 行 GUISample env 档，3 行为合法设计期 PictureBox/窗口生成形状变化：`tests/frmevents/FrmEvents.vbp`、`tests/b853_kafra_runtime/B853.vbp`、`tests/b855_uc_design_picture_events/B855.vbp`）。
- CI: GitHub run `51013260904`（head `0143b513`）**23/23 success**（Build / Baseline / Emit manifest / compile #1-#2 / vbp #1-#12 / bas #1-#2 / gui / smoke / syntax / asm）。
- 本地: `run_tests.ps1 -Category syntax` 236 PASS / 0 FAIL；`check_b864_legacy_dpi_uc.ps1` / `check_owned_temp_keeps.ps1` / `check_manifest_coverage.ps1`（inputs=1524 [.vbp=675 .bas=849]）/ `check_vbp_fixture_census.ps1`（675 夹具/663 入册/12 基线）/ `check_static_sentinel_registration.ps1`（200 sentinels）全部 PASS。
## ✅ b865 (ImageList 设计期 8bpp BM 图标按 bfOffBits 解码 — 记事簿三图标黑块/hover 全黑)
现象: 用户手动验收反馈记事簿存储/关闭按钮上方三个图标带黑色方块，鼠标 hover 时整个图标变黑。
诊断:
- `frmPopup.frx` 里 ImageList2 的设计期图标是**带 `BM` 文件头的 8bpp BMP**（26x20，`clrUsed=55`，`bfOffBits=274`，调色板在 40B 信息头后、有 55 项）。`src/rtl/core/vb6forms/vb6forms_imagelist.c` 的 `IlBitmapFromMem` 对 BM 路径把像素起点写死成 `d + 14 + bh->biSize`（=54），把调色板字节当像素喂给 `CreateDIBitmap`，8bpp 图标被解码成残缺/黑块；`addover/deleteover/aboutover` 同理整块全黑。常驻（off）与 hover（over）图都经 `ListImages(key).Picture` 赋给 `picBtnAdd/picBtnDelete/picBtnAbout`，所以两态都坏。
- 对照截图：原版 VB6 `KafraDesk Original.exe`（菜单命令 ID=2）与 C3 版（ID=1000）同位置抓图，C3 基态三图标黑块/半截、hover 对应按钮整块黑，原版图标完整且 hover 为整块淡蓝高亮背景。
修:
- `src/rtl/core/vb6forms/vb6forms_imagelist.c` `IlBitmapFromMem` 的 BM 文件头分支改为从 `BITMAPFILEHEADER.bfOffBits`（`d + 10`）取像素起点，校验 `off >= 14 + biSize && off < size`，调色板仍随 `bh` 传给 `CreateDIBitmap`。b864 的 ImageList.Draw 缇转像素保留不变。
守门: `tests/b865_imagelist_bmp_palette/`（`make_frx.py` 生成 `B865.frx`：ImageList 记录 + `BM` 头 + 4x4 8bpp + `clrUsed=55` + `bfOffBits=274` + 调色板[1]=红，像素索引全 1；`Frm865.frm` `Set Picture1.Picture = ListImages("p8").Picture` 与 `ListImages("p8").Draw Picture2.hdc` 两路 `GetPixel` 均断言红 `255`；旧解码两路均为 `0`）+ `scripts/check_b865_imagelist_bmp_palette.ps1`（BOM+CRLF；锁 RTL 读 `d+10`、禁止 `bits = d + 14 + bh->biSize`、校验 frx 二进制字段、锁 run_tests 登记）+ `tests/run_tests.ps1` b865 静态函数/静态分片、emit 正针（`vb6_ImageList_AddDesignTimeImage(... L"p8"` / `Create 4,4`）、x64/x86 运行期针 `B865-PIC=255 / B865-DRAW=255 / B865-DONE`。
证据: 双架构手动编译 exit=0，运行输出均 `B865-PIC=255 / B865-DRAW=255 / B865-DONE`；`.build\C3.exe`（2026-12-22 17:12:41）重建 x86 Kafra 产物，`.build\probe_icons.ps1` 对 `KafraFix865.exe` 抓基态+三按钮 hover：三个图标基态与原版一致（问号/记事/垃圾桶清晰无黑块），hover 分别淡蓝高亮无黑底，逐张对照原版同位置截图一致；`measure_popup.ps1 -Clicks 3` 仍 `awareness=0`、启动隐藏、三次点击 `350x399` 稳定。最终 exe 2,415,616 bytes（2026-12-22 17:13:56，sha256 前 16 位 `6AB54DDE4368CBD1`）已复制替换 `C:\Users\Administrator\DoubaoWork\chats\2026-12-21\new-chat\kafra_runtime\KafraDesk Original.exe`（Kafra 源码未改）。
登记 / CI / 状态:
- 提交: `085e6285` fix(rtl/b865)（RTL+夹具+静态门+run_tests）；`bf8dfa10` chore(emit/b865) 登记 emit-manifest（数据行 1524→1525，新增 `tests/b865_imagelist_bmp_palette/B865.vbp` 1 行，改写 0 / 退场 0 / hard drift 0）。
- 本地: `run_tests.ps1 -Category syntax` 236 PASS / 0 FAIL；`check_b865_imagelist_bmp_palette.ps1` / `check_b864_legacy_dpi_uc.ps1` / `check_owned_temp_keeps.ps1` / `check_manifest_coverage.ps1`（inputs=1525 [.vbp=676 .bas=849]）/ `check_vbp_fixture_census.ps1` / `check_static_sentinel_registration.ps1`（201 sentinels）全部 PASS。
- CI: GitHub run ``51022781573``（head ``bf8dfa10``）**23/23 success**。