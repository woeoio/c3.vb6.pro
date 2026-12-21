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
