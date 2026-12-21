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