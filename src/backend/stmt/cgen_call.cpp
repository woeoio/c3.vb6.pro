#include "backend/cgen.hpp"
#include "common/canvas_drawing.hpp"  // b996: Printer.Scale reset asks the canvas table
#include "common/reserved_stmt_keyword.hpp"  // 账 §56.50: 保留语句关键字顶不掉 (与语义层同一处权威)
#include <algorithm>
#include <cctype>
#include <iostream>
#include <functional>

namespace vb6c3 {

// --- cgen_call.cpp: 调用与数组语句生成 (Call / ReDim / Erase) ---

void CCodeGen::visit(CallStmt& node) {
    // 账 §11.291: VB 的 `PopupMenu <菜单>[, flags][, X][, Y][, bold]` 语句。
    //
    // 以前它只是一枚“未识别的调用” —— 发成 `PopupMenu(mnuPopup);` / `PopupMenu(me->mnuTools);`
    // （C2065 / C2039），运行期压根没有弹出。真实语义：在鼠标位置弹出该菜单，
    // 等用户选一项，按命令 ID 调对应的 `<菜单项>_Click`（用户取消 ⇒ 什么也不发生）。
    // RTL 侧 = vb6_MenuTrackPopup（TrackPopupMenu + TPM_RETURNCMD）；本处负责找 HMENU 与派发。
    // 账 #b851 (KafraDesk modWndProc: `mnuForm.PopupMenu mnuForm.mnu1` → LNK2019 _PopupMenu):
    //   跨窗体菜单弹出。限定式 callee 解析成
    //   IndexOrCallExpr(callee=MemberAccessExpr(<窗体>, PopupMenu), positional=[<菜单>])。
    //   菜单归另一窗体所有: 用该窗体的菜单代理访问器 vb6_form_ctrl_<Form>_<Menu>() 取
    //   (HMENU,id) 令牌, 由 RTL vb6_MenuTrackPopupProxy 在该窗体上弹出 —— **不取
    //   TPM_RETURNCMD**: 选中项由 Windows 发 WM_COMMAND 回该窗体 WndProc, 走它既有的
    //   菜单命令派发调 Click 处理器 (跨模块的私有 Click 处理器是 static, 本模块直调不到)。
    //   同模块/裸名 PopupMenu 仍走下面 §11.291 那条精确派发路, 发码不变。
    if (node.callee && node.callee->kind == ASTNodeKind::IndexOrCallExpr) {
        auto& iocX = static_cast<IndexOrCallExpr&>(*node.callee);
        if (iocX.callee && iocX.callee->kind == ASTNodeKind::MemberAccessExpr
            && !iocX.positional.empty() && iocX.positional[0]) {
            auto& maX = static_cast<MemberAccessExpr&>(*iocX.callee);
            if (Symbol::toLower(maX.memberName) == "popupmenu"
                && maX.object && (maX.object->kind == ASTNodeKind::IdentifierExpr
                                  || maX.object->kind == ASTNodeKind::MeExpr)) {
                std::string ownerFormX = maX.object->kind == ASTNodeKind::MeExpr
                    ? moduleName_
                    : static_cast<IdentifierExpr&>(*maX.object).name;
                if (Symbol::toLower(ownerFormX) == "me" && !isDesignerModule_) ownerFormX = moduleName_;
                auto itFtvX = knownFormTypeVars_.find(Symbol::toLower(ownerFormX));
                if (itFtvX != knownFormTypeVars_.end()) ownerFormX = itFtvX->second;
                const std::string ownerFormLowerX = Symbol::toLower(ownerFormX);
                if ((ownerFormLowerX == Symbol::toLower(moduleName_)
                     || (ownerFormLowerX != Symbol::toLower(moduleName_) && knownFormModuleNames_.count(ownerFormLowerX)))
                    && !isDesignerModule_) {
                    const ASTNode* aX = iocX.positional[0].get();
                    std::string menuNameX;
                    if (aX->kind == ASTNodeKind::IdentifierExpr) {
                        menuNameX = static_cast<const IdentifierExpr&>(*aX).name;
                    } else if (aX->kind == ASTNodeKind::MemberAccessExpr) {
                        menuNameX = static_cast<const MemberAccessExpr&>(*aX).memberName;
                    }
                    if (!menuNameX.empty()) {
                        const std::string accX = "vb6_form_ctrl_" + cIdent(ownerFormX) + "_"
                                               + cIdent(menuNameX);
                        c_.emitLine("{  /* PopupMenu " + ownerFormX + "." + menuNameX + " */");
                        c_.indent();
                        c_.emitLine("vb6_MenuTrackPopupProxy(" + accX + "(), (void*)vb6_form_hwnd_"
                                    + cIdent(ownerFormX) + "());");
                        c_.dedent();
                        c_.emitLine("}");
                        return;
                    }
                }
            }
        }
    }
    if (node.callee) {
        IdentifierExpr* pmIdent291 = nullptr;
        std::vector<ExprPtr>* pmArgs291 = nullptr;
        if (node.callee->kind == ASTNodeKind::IdentifierExpr) {
            pmIdent291 = static_cast<IdentifierExpr*>(node.callee.get());
        } else if (node.callee->kind == ASTNodeKind::IndexOrCallExpr) {
            auto& ioc291 = static_cast<IndexOrCallExpr&>(*node.callee);
            if (ioc291.callee && ioc291.callee->kind == ASTNodeKind::IdentifierExpr) {
                pmIdent291 = static_cast<IdentifierExpr*>(ioc291.callee.get());
                pmArgs291 = &ioc291.positional;
            }
        }
        if (pmIdent291 && Symbol::toLower(pmIdent291->name) == "popupmenu"
            && pmArgs291 && !pmArgs291->empty()) {
        const ASTNode* a0 = (*pmArgs291)[0].get();
        // b857: 裸 `PopupMenu mnuForm.mnu1` 的菜单实参带窗体限定 (KafraDesk bg.frm / frmMain
        // 自身没有菜单, mnu1 挂在隐藏窗体 mnuForm 上)。以前只取 memberName 再用当前窗体
        // GetMenu(frmMain) → NULL, 右键弹不出任何东西。与 b851 的 `mnuForm.PopupMenu ...`
        // 同路: 走该菜单宿主窗体的 proxy 访问器 + 该窗体 WndProc 的 WM_COMMAND 派发。
        if (a0 && a0->kind == ASTNodeKind::MemberAccessExpr) {
            auto& maArg = static_cast<const MemberAccessExpr&>(*a0);
            if (maArg.object && maArg.object->kind == ASTNodeKind::IdentifierExpr
                && !maArg.memberName.empty()) {
                std::string ownerForm = static_cast<const IdentifierExpr&>(*maArg.object).name;
                auto itFtv = knownFormTypeVars_.find(Symbol::toLower(ownerForm));
                if (itFtv != knownFormTypeVars_.end()) ownerForm = itFtv->second;
                const std::string ownerFormLower = Symbol::toLower(ownerForm);
                if (ownerFormLower != Symbol::toLower(moduleName_)
                    && knownFormModuleNames_.count(ownerFormLower)) {
                    const std::string acc = "vb6_form_ctrl_" + cIdent(ownerForm) + "_"
                                          + cIdent(maArg.memberName);
                    c_.emitLine("{  /* PopupMenu " + ownerForm + "." + maArg.memberName + " */");
                    c_.indent();
                    c_.emitLine("vb6_MenuTrackPopupProxy(" + acc + "(), (void*)vb6_form_hwnd_"
                                + cIdent(ownerForm) + "());");
                    c_.dedent();
                    c_.emitLine("}");
                    return;
                }
            }
        }
        std::string menuName;
        if (a0 && a0->kind == ASTNodeKind::IdentifierExpr) {
            menuName = static_cast<const IdentifierExpr&>(*a0).name;
        } else if (a0 && a0->kind == ASTNodeKind::MemberAccessExpr) {
            menuName = static_cast<const MemberAccessExpr&>(*a0).memberName;
        }
        const std::string menuLower = Symbol::toLower(menuName);
        std::string rootExpr;
        if (!menuLower.empty()) {
            auto itRoot = knownMenuItemRootExpr_.find(menuLower);
            if (itRoot != knownMenuItemRootExpr_.end()) rootExpr = itRoot->second;
            else if (!knownMenuRootExpr_.empty()) rootExpr = knownMenuRootExpr_;
        }
        if (!rootExpr.empty()) {
            std::string popupTarget;
            std::string ownerExpr;
            if (isDesignerModule_) {
                // UserControl: 菜单根本就是一枚 popup HMENU（MenuInit 建好的设计期槽）。
                popupTarget = "(void*)(" + rootExpr + ")";
                ownerExpr = "vb6_UC_HwndOf((void*)me)";
            } else {
                // 窗体: 菜单栏里的 MF_POPUP 项，按位置取子菜单。
                int pos = 0;
                auto posIt = knownMenuPopupPos_.find(menuLower);
                if (posIt != knownMenuPopupPos_.end()) pos = posIt->second;
                ownerExpr = "(void*)" + knownMenuFormHwnd_;
                popupTarget = "(void*)vb6_MenuLookupPopup((void*)(" + rootExpr + "), "
                            + ownerExpr + ", " + std::to_string(pos) + ")";
            }
            const std::string idVar = "_pm" + std::to_string(tempCounter_++);
            c_.emitLine("{  /* PopupMenu " + menuName + " */");
            c_.indent();
            c_.emitLine("int " + idVar + " = vb6_MenuTrackPopup(" + popupTarget + ", "
                        + ownerExpr + ", -1, -1);");
            c_.emitLine("if (" + idVar + ") {");
            c_.indent();
            auto itItems = knownMenuContainerItems_.find(menuLower);
            if (itItems != knownMenuContainerItems_.end() && !itItems->second.empty()) {
                c_.emitLine("switch (" + idVar + ") {");
                c_.indent();
                for (const auto& pr : itItems->second) {
                    const std::string& itemName = pr.second;
                    Symbol* pmHandler = symTab_.lookupModule(itemName + "_Click");
                    if (!pmHandler) continue;
                    bool pmIndexArg = !pmHandler->P().params.empty();
                    int pmIndex = 0;
                    auto itBasePm = knownMenuArrayBaseIds_.find(Symbol::toLower(itemName));
                    if (itBasePm != knownMenuArrayBaseIds_.end()) {
                        pmIndex = pr.first - itBasePm->second;
                        if (!pmIndexArg) {
                            // 菜单控件数组处理器即使未显式声明 Index, 也按标准事件形参转发.
                            pmIndexArg = true;
                        }
                    }
                    std::string pmIndexLit = "(&(int16_t){" + std::to_string(pmIndex) + "})";
                    c_.emitLine("case " + std::to_string(pr.first) + ":");
                    c_.indent();
                    // 函数名以符号表里的真实声明拼写为准 (VB6 大小写不敏感, 源里
                    // 定义可能是 mnuquery_Click 而 PopupMenu 项叫 mnuQuery)。
                    const std::string pmCanonName = cIdent(pmHandler->name);
                    if (isDesignerModule_) {
                        c_.emitLine("vb6_" + cIdent(moduleName_) + "_" + pmCanonName
                                    + "((vb6_cls_" + cIdent(moduleName_) + "*)me"
                                    + (pmIndexArg ? ", " + pmIndexLit : std::string()) + ");");
                    } else {
                        c_.emitLine("vb6_" + cIdent(moduleName_) + "_" + pmCanonName
                                    + "(" + (pmIndexArg ? pmIndexLit : std::string()) + ");");
                    }
                    c_.emitLine("break;");
                    c_.dedent();
                }
                c_.emitLine("default: break;");
                c_.dedent();
                c_.emitLine("}");
            }
            c_.dedent();
            c_.emitLine("}");
            c_.dedent();
            c_.emitLine("}");
            return;
        }
        }
    }
    if (node.callee) {
        // Fix <vbeclipse>: 无括号语句式 `Parent.<方法>` (ucSplitBar.ctl:138
        // `Parent.Refresh`) 的 callee 是**裸 MemberAccessExpr** (无实参的 paren-less
        // 调用不进 IndexOrCallExpr, 见下方 Fix 090g 注释), 走到 emitExpr 时
        // asCallCallee_=true 只能交出函数名 → 落到 class_module.inc 优先级3 的
        // "模块名.成员" 回退 → `vb6_Parent_Refresh();` C2065 (ucSplitBar.c:205)。
        // `Parent` 是 VB6 内建的 As Object 宿主对象, 成员调用本就是 IDispatch
        // 后期绑定, 这里直接发 vb6_ComCall(vb6_UC_ParentObject(), L"<成员>", NULL, 0)。
        // (带实参的形态走 cgen_expr_call_callee_member.inc 的 IndexOrCallExpr 分支。)
        if (node.callee->kind == ASTNodeKind::MemberAccessExpr && isDesignerModule_) {
            auto& maParCs = static_cast<MemberAccessExpr&>(*node.callee);
            // 两种写法同一口径：裸 `Parent.<方法>` 与限定 `UserControl.Parent.<方法>`
            // （pdCommandBarMini.ctl:220 `UserControl.Parent.Hide` 走的是后者）。
            // 例外 `Move`：限定写法在 cgen_base.cpp 的 fixupUserControlParentChain 里
            // 已有专用通道 vb6_UC_ParentMove（VB 侧量纲换算也在 RTL 内），别再改派成
            // 运行期 COM 调用。
            bool isParentCs = false;
            const bool parentMoveCs = Symbol::toLower(maParCs.memberName) == "move";
            if (maParCs.object && maParCs.object->kind == ASTNodeKind::IdentifierExpr
                && !knownLocalVars_.count("parent")) {
                isParentCs = Symbol::toLower(
                    static_cast<IdentifierExpr&>(*maParCs.object).name) == "parent";
            } else if (maParCs.object
                       && maParCs.object->kind == ASTNodeKind::MemberAccessExpr) {
                auto& innerCs = static_cast<MemberAccessExpr&>(*maParCs.object);
                if (innerCs.object && innerCs.object->kind == ASTNodeKind::IdentifierExpr
                    && !knownLocalVars_.count("parent") && !parentMoveCs) {
                    isParentCs =
                        Symbol::toLower(static_cast<IdentifierExpr&>(*innerCs.object).name)
                            == "usercontrol"
                        && Symbol::toLower(innerCs.memberName) == "parent";
                }
            }
            if (isParentCs) {
                c_.emitLine("vb6_ComCall(vb6_UC_ParentObject(), L\""
                            + escapeWideCString(maParCs.memberName)
                            + "\", NULL, 0);  /* Parent.<method> */");
                return;
            }
        }
        // 账 #305 第四百卅九刀 (#3): 裸 `Debug.Print`（callee 是 MemberAccessExpr Debug.Print、
        // 无实参）此前落到下面 builtin 全局对象成员调用 (785) 拼成 `vb6_DebugPrint()` 0 参 →
        // C2198（RTL `vb6_DebugPrint` 签名要 1 个 BSTR）。VB6 语义是「打印一个空行」。带实参的
        // `Debug.Print x` 走上面 IndexOrCallExpr 分支（已逐参 + 末尾 vb6_DebugWriteNewline），
        // 不经过此拦截。裸形此前无法编译 ⇒ 全语料无人使用 ⇒ 零发码形状漂移。
        if (node.callee->kind == ASTNodeKind::MemberAccessExpr) {
            auto& maDbg39 = static_cast<MemberAccessExpr&>(*node.callee);
            if (maDbg39.object && maDbg39.object->kind == ASTNodeKind::IdentifierExpr
                && Symbol::toLower(static_cast<IdentifierExpr&>(*maDbg39.object).name) == "debug"
                && Symbol::toLower(maDbg39.memberName) == "print") {
                c_.emitLine("vb6_DebugWriteNewline();");
                return;
            }
        }
        // 检测 Debug.Print 调用: 特殊处理多参数输出
        if (node.callee->kind == ASTNodeKind::IndexOrCallExpr) {
            auto& call = static_cast<IndexOrCallExpr&>(*node.callee);
            if (call.callee && call.callee->kind == ASTNodeKind::MemberAccessExpr) {
                auto& member = static_cast<MemberAccessExpr&>(*call.callee);
                if (member.object && member.object->kind == ASTNodeKind::IdentifierExpr) {
                    auto& objIdent = static_cast<IdentifierExpr&>(*member.object);
                    std::string objLower = objIdent.name;
                    std::transform(objLower.begin(), objLower.end(), objLower.begin(), ::tolower);
                    std::string memLower = member.memberName;
                    std::transform(memLower.begin(), memLower.end(), memLower.begin(), ::tolower);

                    // Fix <vbeclipse>: 语句式 `Debug.Assert <expr>` —— VB6 **编译版**语义是
                    // 整句被移除且**条件不求值** (只有 IDE 里才求值). 这正是"用一个带 ByRef
                    // 出参的函数把函数自身返回值置 True"的经典写法所依赖的:
                    //   Private Function Subclass_InIDE() As Boolean
                    //       Debug.Assert zSetTrue(Subclass_InIDE)   ' zSetTrue 置 True, 返回 True
                    //   End Function
                    // 编译版必须返回 False (MagneticWnd 据此选择 SetWindowLongA 子类化路径);
                    // 若照常求值 → 返回 True → 走 IDE 分支用 vba6!EbMode 的地址(NULL, 因为
                    // 独立 EXE 没加载 vba6)去 patch 机器码桩 → 桩内 call 0 → 运行期
                    // 0xC0000005(实测读 0x784000) + 堆损坏 (VbEclipse play78.exe).
                    // 故此处只落一条注释, 实参一个都不 emit (求值即产生副作用).
                    if (objLower == "debug" && memLower == "assert") {
                        c_.emitLine("/* Debug.Assert <expr> removed (compiled-mode semantics) */");
                        return;
                    }

                    // Fix 161: Console.WriteLine/.Write 复用 Debug.Print 的"逐参转 BSTR
                    // 后输出"路径 (两者都是语句式输出调用, 参数需按 BSTR 转换; 区别仅在
                    // 换行/输出函数)。Console.Write 不换行, WriteLine 换行。
                    const bool isConsoleWrite = (objLower == "console" &&
                        (memLower == "writeline" || memLower == "write"));
                    const bool isConsoleWriteLine = (objLower == "console" && memLower == "writeline");

                    if ((objLower == "debug" && memLower == "print") || isConsoleWrite) {
                        // Debug.Print: 逐参数输出, 最后换行
                        // 每个参数转为BSTR后用vb6_DebugWriteBSTR输出
                        if (call.positional.empty()) {
                            c_.emitLine("vb6_DebugWriteNewline();");
                        } else {
                            // 已知返回BSTR的内置函数前缀
                            static const std::vector<std::string> bstrFuncs = {
                                "vb6_BSTR_FromStr", "vb6_Left", "vb6_Right", "vb6_Mid",
                                "vb6_UCase", "vb6_LCase", "vb6_UCase_str", "vb6_LCase_str",
                                "vb6_Trim", "vb6_LTrim", "vb6_RTrim", "vb6_Chr",
                                "vb6_Str", "vb6_CStr", "vb6_Format", "vb6_Hex", "vb6_Oct",
                                "vb6_Replace", "vb6_Space", "vb6_String", "vb6_StrReverse",
                                "vb6_BSTR_Concat", "vb6_BSTR_Empty", "vb6_App_Path", "vb6_App_EXEName", "vb6_App_Title", "vb6_App_HelpFile", "vb6_App_LogPath", "vb6_App_CompanyName", "vb6_App_ProductName", "vb6_App_FileDescription", "vb6_App_LegalCopyright", "vb6_App_LegalTrademarks", "vb6_App_Comments", "vb6_App_OleServerBusyMsgTitle", "vb6_App_OleServerBusyMsgText", "vb6_App_OleRequestPendingMsgTitle", "vb6_App_OleRequestPendingMsgText", "vb6_Command", "vb6_CurDir", "vb6_Environ", "vb6_Dir", "vb6_IIfBSTR", "vb6_GetControlText", "vb6_GetControlCaption",
                                "vb6_ComCallBSTR",  // Fix 160-com-byref: 早期绑定COM方法返回BSTR (StringOf/StringAt 等) — 按BSTR打印
                                "vb6_Console_ReadLine", "vb6_Console_ReadKey"  // Fix 161: Console 输入返回 BSTR
                            };
                            // <vbeclipse>: 名字前缀匹配必须紧跟 `(` 才算命中。
                            // 旧写法 expr.compare(0, size, prefix)==0 让短名字吞掉长名字:
                            //   "vb6_Str" 命中 "vb6_StrComp(" ⇒ Debug.Print StrComp(a,b)
                            //   被发成 vb6_DebugWriteBSTR(返回 1) → 把 1 当 BSTR 指针
                            //   → 段错误 (实测, 改动前后两版都崩; Len/InStr/Asc 因无短前缀
                            //   而正常, 所以整族只崩 StrComp 这一条)。
                            // 同一形状也保护 doubleFuncs ("vb6_Int" vs "vb6_Integer…")。
                            auto callNameHit = [](const std::string& expr,
                                                  const std::string& name) -> bool {
                                if (expr.compare(0, name.size(), name) != 0) return false;
                                return expr.size() > name.size() && expr[name.size()] == '(';
                            };
                            auto isBstrExpr = [&](const std::string& expr) -> bool {
                                for (auto& prefix : bstrFuncs) {
                                    if (callNameHit(expr, prefix)) return true;
                                }
                                // vb6_BSTR_ 开头的都是 BSTR
                                if (expr.compare(0, 8, "vb6_BSTR") == 0) return true;
                                // VB6_SA_AT(BSTR, ...) 也是 BSTR
                                if (expr.find("VB6_SA_AT(BSTR,") != std::string::npos) return true;
                                // 已知BSTR变量名 (小写匹配)
                                std::string lower = expr;
                                std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
                                if (knownBstrVars_.count(lower)) return true;
                                return false;
                            };

                            // 已知返回double的内置函数前缀
                            static const std::vector<std::string> doubleFuncs = {
                                "vb6_Sin", "vb6_Cos", "vb6_Tan", "vb6_Atn",
                                "vb6_Log", "vb6_Exp", "vb6_Sqr", "vb6_Rnd",
                                "vb6_Round", "vb6_Fix", "vb6_Int",
                                "vb6_CDbl", "vb6_CSng", "vb6_Val",
                                "vb6_Abs"
                            };
                            auto isDoubleExpr = [&](const std::string& expr) -> bool {
                                for (auto& prefix : doubleFuncs) {
                                    if (callNameHit(expr, prefix)) return true;
                                }
                                // 已知double变量名 (小写匹配)
                                std::string lower = expr;
                                std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
                                if (knownDoubleVars_.count(lower)) return true;
                                // 包含浮点字面量 (如 3.14)
                                // 检查是否包含小数点且不是函数调用
                                if (expr.find('.') != std::string::npos && expr.find('(') == std::string::npos) return true;
                                return false;
                            };

                            // Fix 091r: Debug.Print 参数是否为 Variant 值 —
                            // cExprIsVariant 只认 C 表达式前缀, 不认"Variant 变量名"
                            // (局部/模块级 knownVariantVars_ / 类字段 classVariantFields_).
                            // Demo 671: For Each 循环变量 x As Variant 被赋
                            // vb6_VariantFromStackVARIANT 后 Debug.Print x →
                            // DebugWriteLong((int32_t)(x)) C2440 (vb6_VARIANT→int32_t).
                            auto isVariantVal091r = [&](const std::string& e) -> bool {
                                if (isVariantSlot(e, nullptr)) return true;  // P1.3: ast 不可得 (lambda 形参)
                                std::string n091r = e;
                                std::string suffix091r;
                                size_t cmt091r = n091r.find("/*");
                                if (cmt091r != std::string::npos) {
                                    suffix091r = n091r.substr(cmt091r);
                                    n091r = n091r.substr(0, cmt091r);
                                }
                                while (!n091r.empty() && (n091r.back() == ' ' || n091r.back() == '\t')) {
                                    n091r.pop_back();
                                }
                                if (n091r.rfind("me->", 0) == 0) n091r = n091r.substr(4);
                                else if (n091r.size() > 4 && n091r[0] == '(' && n091r[1] == '*'
                                         && n091r.back() == ')') {
                                    n091r = n091r.substr(2, n091r.size() - 3);
                                }
                                std::string ln091r = Symbol::toLower(n091r);
                                if (knownVariantVars_.count(ln091r)
                                    || classVariantFields_.count(ln091r)) {
                                    return true;
                                }
                                return false;
                            };

                            for (size_t j = 0; j < call.positional.size(); j++) {
                                // `Debug.Print <数组名>` 是 VB6 的**运行期 13 号** (Type mismatch):
                                // 数组名/`A()` 整体引用在标量上下文里不求值, 真机打
                                // "Run-time error '13': Type mismatch" 后整句中止 (没有 On Error 时)。
                                // 以前这里按**元素档**继续往下走 (rnd 这类与内置同名的数组尤其明显) ——
                                // `Debug.Print rnd` 发成 DebugWriteDouble((double)(rnd)), 载体指针
                                // 转 double 直接 C2440; 元素是 String 时则是把指针当 BSTR 读。
                                // 判据用 isWholeArrayRef (与整枚数组赋值同一主人), 不新起名单。
                                // 整句中止: 直接 return, 后续实参不求值、末尾的换行也不发 (与
                                // On Error Resume Next 下 VB6 的"语句中止但不退出"同形)。
                                if (isWholeArrayRef(call.positional[j].get())) {
                                    c_.emitLine("vb6_RaiseError(13, vb6_BSTR_FromStr(L\"Type mismatch\"));");
                                    return;
                                }
                                emitExpr(*call.positional[j]);
                                std::string val = std::move(lastExpr_);

                                // COM属性读取 (P6.2): isComMarker_标志
                                if (isComMarker_) {
                                    isComMarker_ = false;
                                    // 使用一体化函数, 内部处理VARIANT清理
                                    // 账 #305 #474 (第一百七十八刀): 这一处本来就写着 BSTR 那一档 ——
                                    // 交给站F 那位读者判「接收者是视图且这一席同型吗」，不合就留原发。
                                    std::string dbgLate = "vb6_ComGetStringProp(" + comObjExpr_ + ", L\"" + comMemberName_ + "\")";
                                    std::string dbgView = legacyViewGetterReadExpr(comObjExpr_, comMemberName_, dbgLate);
                                    // 账 #305 (R4 收口): 同一个接收者的**新式**档 (薄指针) —— 与
                                    // cgen_util_com.cpp:414 那一位的次序一字不差, 只补这处漏问的站点。
                                    if (dbgView.empty())
                                        dbgView = ivrefViewGetterReadExpr(comObjExpr_, comMemberName_, dbgLate);
                                    std::string comPropCall = dbgView.empty() ? dbgLate : std::move(dbgView);
                                    /* 第三百六十二刀: `Debug.Print ctl.Font.Size` —— 直接量窗口,
                                       不造字体代理。
                                       病: 代理挂在宿主记录上, 记录回收时没人敢 free（交付的是借用
                                       指针）⇒ 每轮 `Load/Unload` 漏 ≈210B。探针 `.temp/probe_ho/p2`
                                       两万轮 18,992 KB, 而同工程改成赋值读（走另一条直发）只 14,672 KB。
                                       这里只接管 Size: 它是“量字”循环的绝对主力, 且
                                       `vb6_GetControlFontSize` 与代理由同一批主人给值
                                       (第 361 格已验: 同一 hwnd 上两路都是 8.25)。
                                       Name/Bold 等仍走原路 —— 它们的数据形状（BSTR 所有权 /
                                       Boolean 文本）另有一套口径, 不在这一刀里改。 */
                                    {
                                        static const char kFO[] = "vb6_ComGetObjectProp(";
                                        const size_t kFL = sizeof(kFO) - 1;
                                        if (comObjExpr_.compare(0, kFL, kFO) == 0) {
                                            const size_t comma = comObjExpr_.find(", L\"Font\"", kFL);
                                            if (comma != std::string::npos && comma > kFL
                                                && Symbol::toLower(comMemberName_) == "size") {
                                                std::string hwnd = comObjExpr_.substr(kFL, comma - kFL);
                                                comPropCall = "vb6_CStr(vb6_VariantFromValue((double)"
                                                              "vb6_GetControlFontSize(" + hwnd + ")))";
                                            }
                                        }
                                    }
                                    c_.emitLine("{");
                                    c_.indent();
                                    c_.emitLine("wchar_t* _dbg_com_bstr = " + comPropCall + ";");
                                    c_.emitLine("vb6_DebugWriteBSTR(_dbg_com_bstr);");
                                    c_.emitLine("vb6_BSTR_Free(_dbg_com_bstr);");
                                    c_.dedent();
                                    c_.emitLine("}");
                                    comObjExpr_.clear();
                                    comMemberName_.clear();
                                    continue;
                                }

                                if (isBstrExpr(val)
                                    || inferExprType(*call.positional[j]) == Vb6Type::String) {
                                    // 已经是BSTR, 直接输出
                                    // Fix 176: 前缀表只认内置函数名, **用户 Function 返回
                                    // String** (Debug.Print "x="; MyFunc()) 捡不到 → 落到
                                    // 下面的 DebugWriteLong((int32_t)(BSTR)) → 指针截断成
                                    // int32, 打印出 -150012728 这类垃圾数 (不是崩溃, 静默错)。
                                    // 补一条按 AST 的返回类型判定 (inferExprType 会查
                                    // symTab_ 里 Function 符号的返回类型)。
                                    // 账 #118 续: UDT 定长串字段 (r.f As String * N) 的 C 类型是
                                    // char[N] (内联 ANSI), 直接塞进 BSTR 形参会把 ANSI 字节按 UTF-16
                                    // 读 (test_fixedstr_decl 的 `Debug.Print r.f` 实测发成裸 r.f)。
                                    // 统一过一次 wrapToBSTR —— 普通 BSTR 原样返回, 只有成员定长串被换算。
                                    //
                                    // 2026-11-10 (k178 形状针): `Debug.Print x.Label` 走视图/getter 读时,
                                    // 形参拿到的是**刚刚分配**的 BSTR (vb6_*_prop_get_* 里 FromStr/ConcatFree
                                    // 的结果, 所有权在 caller)。vb6_DebugWriteBSTR 不吃所有权 (只读不 free),
                                    // 旧形在 isComMarker_ 那一路是显式 Free 的, 这里漏了 ⇒ 每打一行泄漏一只。
                                    // 只对这一族"会新分配"的读点补 Free; 变量/字面量不走这条, 免得误放别名。
                                    std::string dbgB = wrapToBSTR(val, *call.positional[j]);
                                    bool dbgOwned = dbgB.find("->vt->get_") != std::string::npos
                                                 || dbgB.find("_prop_get_") != std::string::npos;
                                    if (dbgOwned) {
                                        c_.emitLine("{");
                                        c_.indent();
                                        c_.emitLine("wchar_t* _dbg_com_bstr = " + dbgB + ";");
                                        c_.emitLine("vb6_DebugWriteBSTR(_dbg_com_bstr);");
                                        c_.emitLine("vb6_BSTR_Free(_dbg_com_bstr);");
                                        c_.dedent();
                                        c_.emitLine("}");
                                    } else {
                                        c_.emitLine("vb6_DebugWriteBSTR(" + dbgB + ");");
                                    }
                                } else if (inferExprType(*call.positional[j]) == Vb6Type::Date) {
                                    // Fix 175: Debug.Print d (d As Date) —— Date 变量同时
                                    // 登记在 knownDoubleVars_, isDoubleExpr 会抢先命中并
                                    // 打成序列号 46023; 按 VB6 应是短日期串。
                                    c_.emitLine("vb6_DebugWriteBSTR(vb6_CStrDate((double)(" + val + ")));");
                                } else if (inferExprType(*call.positional[j]) == Vb6Type::Currency) {
                                    // 账 #305 §11.296 (第四百五十九刀): Debug.Print 的 Currency 档。
                                    // Currency 在 C 侧是 double, 这一站以前没有它的格子: 被函数名前缀表
                                    // (vb6_Abs / vb6_Round / vb6_Int …) 或 knownDoubleVars_ 抢去的按 %g
                                    // 打六位 ("123.457"), 其余 (c + 10@ / c * k / a(0) / CCur(d) / -c) 一路
                                    // 落到最后的 DebugWriteLong((int32_t)) 被截成 "133" / "271" / "1"。
                                    // VB6 口径 = 定点 4 位 (真机 .temp/cur_real 的 A/B/G 段), 主人是
                                    // vb6_CStrCur。必须排在 Double 那一支之前: 那一支的 isDoubleExpr
                                    // 是文本前缀判定, 会把 Currency 档的表达式先接走。
                                    c_.emitLine("vb6_DebugWriteBSTR(vb6_CStrCur(" + val + "));");
                                } else if (inferExprType(*call.positional[j]) == Vb6Type::Single) {
                                    // 账 #305 §11.297 (第四百六十刀): Debug.Print 的 Single 档。
                                    // 以前 Single 变量 / 表达式被 Double 那一支接走 (isDoubleExpr 的
                                    // knownDoubleVars_ 里也登记着 Single), 而 vb6_DebugWriteDouble 当时
                                    // 是 "%g" 六位: CSng(2) / 3 打 "0.666667" (真机 "0.6666667")、
                                    // 10000000! 打 "1e+07" (真机 "1E+07")。VB6 的 Single 恒 7 位有效
                                    // 数字、1E+07 起才转指数, 与 CStr(single) 同一口径, 所以单独一格。
                                    // 实参按 double 传 (float → double 精确拓宽), 出字处不做二进制舍入。
                                    c_.emitLine("vb6_DebugWriteSingle((double)(" + val + "));");
                                } else if (isDoubleExpr(val)
                                    || inferExprType(*call.positional[j]) == Vb6Type::Double
                                    || inferExprType(*call.positional[j]) == Vb6Type::Single) {
                                    // 浮点数, 用DebugWriteDouble输出
                                    // <vbeclipse>: isDoubleExpr 是一张**函数名前缀清单**, 清单外的
                                    // 浮点表达式以前一律落到 DebugWriteLong((int32_t)(x)) ——
                                    // 实测 `Debug.Print CDbl(v)` (发的是 vb6_CDblV) 把 1.5 打成 1,
                                    // VB6 打 1.5。判定改按 AST 类型走 (同上面 BSTR/Date/Boolean
                                    // 三档已有的口径), 名字清单只当补充。
                                    c_.emitLine("vb6_DebugWriteDouble((double)(" + val + "));");
                                } else if (isVariantVal091r(val)) {
                                    // Fix 090x: Debug.Print x (x As Variant 变量 /
                                    // Variant 表达式) — 运行时值按字符串输出. 此前落入
                                    // DebugWriteLong((int32_t)(x)) → C2440 (无法从
                                    // vb6_VARIANT 转换 int32_t).
                                    // Fix 091r: 判定改用 isVariantVal091r (含
                                    // knownVariantVars_/类字段 兜底).
                                    c_.emitLine("vb6_DebugWriteBSTR(vb6_VariantToString(" + val + "));");
                                } else if (inferExprType(*call.positional[j]) == Vb6Type::Boolean) {
                                    // Fix 198: Debug.Print b (b As Boolean) 落到下面的
                                    // DebugWriteLong 会打成 -1/0 —— VB6 打 True/False,
                                    // 与 CStr / `&` 拼接同一口径 (同一个值两条路读数不同,
                                    // 正是 ai/022 待拍板 5 的那处不一致)。
                                    c_.emitLine("vb6_DebugWriteBSTR(vb6_CStrBool(" + val + "));");
                                } else if (inferExprType(*call.positional[j]) == Vb6Type::ULong) {
                                    // ai/032: Debug.Print u (u As ULong) —— 落到下面的
                                    // DebugWriteLong((int32_t)(u)) 会把 &HFFFFFFFF 打成 -1。
                                    // 与 CStr(u) 走同一条无符号格式化, 一个值两条路读数一致。
                                    c_.emitLine("vb6_DebugWriteBSTR(vb6_CStrULong(" + val + "));");
                                } else if (inferExprType(*call.positional[j]) == Vb6Type::ULongLong) {
                                    // ai/032: 同上, 64 位无符号 (2^32 不能在 32 位处截成 0)。
                                    c_.emitLine("vb6_DebugWriteBSTR(vb6_CStrULongLong(" + val + "));");
                                } else if (inferExprType(*call.positional[j]) == Vb6Type::LongLong) {
                                    // ai/032 rev2: Debug.Print x (x As LongLong) —— 落到下面的
                                    // DebugWriteLong((int32_t)(x)) 会把 64 位值截成 32 位。
                                    // 改前 LongLong 局部不在任何 known 表里 (类型答 Variant),
                                    // 于是这条路也走不到; 登记之后必须补上这一档。
                                    c_.emitLine("vb6_DebugWriteBSTR(vb6_CStrLongLong(" + val + "));");
                                } else if (cExprIsBareComResult(val)) {
                                    // C30-11 后记: `Debug.Print "标签"; <晚绑定调用>; "]"` ——
                                    // 裸晚绑定出口交回的是**堆上 VARIANT\*** (void*), 以前落进
                                    // DebugWriteLong((int32_t)(...)) 把那个指针当整数打
                                    // (实测打出 1503978576 这种地址), VB6 打的是值的字符串形。
                                    // 同一份源码里 `"标签"; v; "]"` (v 是 Variant 变量) 一直是对的。
                                    c_.emitLine("vb6_DebugWriteBSTR(vb6_VariantToString(vb6_VariantFromComResult(" + val + ")));");
                                } else if (val.compare(0, 17, "vb6_ComCallBool(") == 0) {
                                    // C30-11 后记: 前期绑定 Boolean 方法返回 (-1/0 int32) ——
                                    // VB6 打 True/False, 不是 -1/0。
                                    c_.emitLine("vb6_DebugWriteBSTR(vb6_CStrBool(" + val + "));");
                                } else if (!comCallObjectToVariant(val).empty()) {
                                    // 第394格: `Debug.Print ...; o.Prop.M()" —— Prop 是晚绑定属性
                                    // GET 时方法出口是 ComCallObject（IDispatch*）。方法实际答
                                    // 标量时它恒答 NULL，落下面那支会把指针当整数打（实测答 0）。
                                    // 换主 VARIANT 出口，与 cExprIsBareComResult 那一支同一読法。
                                    c_.emitLine("vb6_DebugWriteBSTR(vb6_VariantToString("
                                                "vb6_VariantFromComResult("
                                                + comCallObjectToVariant(val) + ")));");
                                } else {
                                    // 整数/布尔值, 用DebugWriteLong输出
                                    c_.emitLine("vb6_DebugWriteLong((int32_t)(" + val + "));");
                                }
                            }
                            // Fix 161: Console.Write 不换行; Debug.Print / Console.WriteLine 换行
                            // 账 #305 第四百卅九刀 (#4): `Debug.Print x;` 尾分号 → 抑制本行换行。
                            if ((!isConsoleWrite || isConsoleWriteLine) && !call.printTrailingSemi) {
                                c_.emitLine("vb6_DebugWriteNewline();");
                            }
                        }
                        return;
                    }
            }
        }
    }

        // Fix 015: 标记 callee 上下文, 让 visit(MemberAccessExpr) 的 Fix 015 路径
        // 把链式对象参数通过 pendingChainObj_ 交付, 而不是直接合成 func(wrappedObj)
        // (那样会让下面的 bare-call 判定 callExpr.find('(') != npos 错过 padding).
        // 第一百零二刀 (§11.80): 语句位置的调用实参。真机 I 族（I1 gN=0 / I2 gN=1）
        // 量到「命中即整句中止」—— 坏实参之后的不再求值、之前的照常求值、调用跳过。
        // 逐实参提升 + 每次求值前比序号可同时满足两条；由 CallArgScope102 统一收尾。
        struct CallArgScope102 {
            CCodeGen* g;
            ~CallArgScope102() {
                g->stmtCallArgSerial_.clear();
                g->stmtCallArgEmitted_ = false;
                g->stmtCallArgLastRaise_ = -1;
                g->stmtCallArgVarTemps_.clear();
                g->comPropWrites_.clear();
                g->comPropWriteWindow_ = false;
            }
        } callArgScope102_{this};
        // 第一百九十一刀 (§11.174): 开闸条件从「实参含晚绑定 COM 读」放宽到「实参可能 raise」。
        // 真机 A7/A8 (.temp/k191p/P217.bas) 量的口径与 §11.80 的 I 族同一条: 坏实参之后的
        // 实参不求值、之前的恰好求值一次、被调方不进入 —— 只是暴雷源不限于晚绑定读。
        // 改前 `Take2 FEscape(), LogTag(2)` 两个实参都求值且被调方进去了 (hits=1002 vs 真机 0)。
        if (node.callee && node.callee->kind == ASTNodeKind::IndexOrCallExpr) {
            auto& c102 = static_cast<IndexOrCallExpr&>(*node.callee);
            int last102 = -1;
            for (size_t i102 = 0; i102 < c102.positional.size(); i102++) {
                if (c102.positional[i102]
                    && (exprHasLateBoundComRead(c102.positional[i102].get())
                        || exprCanRaiseStmt(c102.positional[i102].get()))) {
                    last102 = (int)i102;
                }
            }
            if (last102 >= 0) {
                stmtCallArgLastRaise_ = last102;
                stmtCallArgSerial_ = "_eg" + std::to_string(tempCounter_++);
            }
        }
        pendingChainObj_.clear();
        /* b954: 无括号无参语句 `pData.PictureCtl.Refresh` —— parser 交 CallStmt(callee 是
           裸 MemberAccessExpr), 不进 IndexOrCallExpr。UDT 控件字段 (void*) 上没有 C
           结构体方法, 必须走晚绑定 vb6_ComCall；类型库 COM 接口字段仍保留 raw vtable 快路。 */
        if (node.callee && node.callee->kind == ASTNodeKind::MemberAccessExpr) {
            auto& maSt = static_cast<MemberAccessExpr&>(*node.callee);
            if (maSt.object && maSt.object->kind == ASTNodeKind::MemberAccessExpr) {
                auto& innerSt = static_cast<MemberAccessExpr&>(*maSt.object);
                if (innerSt.object) {
                    std::string ownerUdt = inferUdtTypeOfExpr(*innerSt.object);
                    if (ownerUdt.empty() && innerSt.object->kind == ASTNodeKind::IdentifierExpr) {
                        const Symbol* vs = symTab_.lookup(
                            static_cast<const IdentifierExpr&>(*innerSt.object).name);
                        if (!vs) vs = symTab_.lookupModule(
                            static_cast<const IdentifierExpr&>(*innerSt.object).name);
                        if (vs && !vs->variableTypeName.empty()) {
                            const Symbol* ts = lookupTypeSymbol(vs->variableTypeName);
                            if (ts && ts->kind == SymbolKind::UserDefinedType)
                                ownerUdt = "vb6_type_" + cIdent(vs->variableTypeName);
                        }
                    }
                    if (!ownerUdt.empty()) {
                        const std::string fldCType = udtFieldObjCType(
                            ownerUdt, Symbol::toLower(innerSt.memberName));
                        if (fldCType == "void*" &&
                            !udtFieldIsRawVtableCom(ownerUdt, Symbol::toLower(innerSt.memberName))) {
                            emitExpr(*maSt.object);
                            std::string objExpr = std::move(lastExpr_);
                            c_.emitLine("vb6_ComVarFree((void*)vb6_ComCall(" + objExpr
                                        + ", L\"" + escapeWideCString(maSt.memberName)
                                        + "\", NULL, 0));  /* UDT 对象字段无参方法 (晚绑定) */");
                            return;
                        }
                    }
                }
            }
        }
        bool savedAsCallCallee = asCallCallee_;
        // 账 #305 §11.147/§11.148: 只有语句位置这棵被调方表达式树里，属性读当 ByRef
        // 实参才登记读-改-写（下面那条尾巴有“调用前/调用后”两个位置）。
        comPropWriteWindow_ = true;
        asCallCallee_ = true;
        emitExpr(*node.callee);
        comPropWriteWindow_ = false;
        asCallCallee_ = savedAsCallCallee;
        // 第一百一十四刀 (§11.96): 语句位置的 `With <UDT>: .ObjField.Method args`。
        // 外层成员访问 (cgen_expr_member_generic_access.inc 的 ST-GEN3 支) 把接收者交成
        // 「已解好的对象字段 + 方法名」的标记; 语句路这里不许再拼 `field.Method(args)`
        // —— 那是 C 结构体方法调用形 (编不过 / 语义全错; 实测 `.Prop.Add 1, "k"`
        // 被拼成 `_vb6_with_0->Prop.Add(1, _own_1)`)。直接发晚绑定 ComCall。
        if (isComMarker_ && !comMemberName_.empty() && node.callee
            && node.callee->kind == ASTNodeKind::IndexOrCallExpr
            && !static_cast<IndexOrCallExpr&>(*node.callee).positional.empty()) {
            auto& call114 = static_cast<IndexOrCallExpr&>(*node.callee);
            const std::string objSt114 = comObjExpr_;
            const std::string memSt114 = comMemberName_;
            isComMarker_ = false;
            comObjExpr_.clear();
            comMemberName_.clear();
            std::vector<std::string> packed114;
            for (size_t i114 = 0; i114 < call114.positional.size(); i114++) {
                const std::string packFn114 = comPackExpr(*call114.positional[i114]);
                emitExpr(*call114.positional[i114]);
                { std::string r114 = resolveComMarkerForPack(packFn114);
                  if (!r114.empty()) lastExpr_ = r114; }
                packed114.push_back(packArgValue(packFn114, lastExpr_, call114.positional[i114].get()));
            }
            std::string arr114 = packed114.empty() ? std::string("NULL") : std::string("(void*[]){");
            for (size_t i114 = 0; i114 < packed114.size(); i114++) {
                if (i114 > 0) arr114 += ", ";
                arr114 += packed114[i114];
            }
            if (!packed114.empty()) arr114 += "}";
            c_.emitLine("vb6_ComVarFree((void*)vb6_ComCall((void*)" + objSt114 + ", L\""
                        + escapeWideCString(memSt114) + "\", " + arr114 + ", "
                        + std::to_string(packed114.size())
                        + "));  /* With UDT 对象字段方法 (晚绑定) */");
            return;
        }
        // 语句级调用: 确保表达式被求值(即使是void调用)
        // 如果结果是函数名(不含括号), 自动添加()调用
        std::string callExpr = lastExpr_;
        /* ucTreeView: `cTE.Init TVP, "*.*"` 这类语句级调用里, 实参 TVP 是 UC 控件
           实例名, 生成 C 只有 vb6_hwnd_TVP。有些发射路径直接发 `&TVP` ⇒ C2065
           (Form2.c:240)。这里对整条调用串做一次收敛改写 (幂等)。 */
        fixUCInstanceAddrInExpr(callExpr);

        // Fix 150 (Fix 146 回归补全 / T2 ExtShow): 无括号无参语句 `Frm.Show` —
        // parser 对行尾无参数的成员调用直接交付 CallStmt(callee=MemberAccessExpr)
        // (parser_stmt_assign 收尾), 不经过 IndexOrCallExpr; 而 form_builtin 的
        // external form show 转发只交付 vb6_form_show_<Form>(NULL) 半成品
        // (modal 实参由 com_bind 拆包路径追加), 语句形态原样 emit → 1 参调用
        // 对 2 参签名 (void* hMDIClient, int modal) → C2198。
        // 账 #305 第三百零九刀: 这里**补哪几枚**不再手拼 ", 0" —— 形参表问它的唯一作者
        // formShowForwarderParams，缺省值那一档走 defaultArgForParam（和命名实参补齐同
        // 一条出口）。无参 Show = modeless 这条 VB6 语义因此只有表里一份。
        // ⚠ 只补**半成品**那一形（尾巴是 `(NULL)`，即只有 hMDIClient、mode 还欠）：
        //   带实参的语句 `Frm.Show vbModal` 到这里时 callee 已经发成完整调用，
        //    arity 归表达式路（callee_params 答形参表 + named_args 截 / opt_pad 补）管，
        //   这里再补一发就是三个参数打两个槽（实测读数 (NULL, 1, 0)）。
        {
            static const std::string kHalfTail = "(NULL)";
            std::vector<ParameterInfo> fsParams309;
            if (callExpr.size() >= kHalfTail.size()
                && callExpr.compare(callExpr.size() - kHalfTail.size(),
                                    kHalfTail.size(), kHalfTail) == 0
                && formShowForwarderParams(callExpr, fsParams309)) {
                for (const auto& p309 : fsParams309) {
                    const std::string def309 = defaultArgForParam(
                        p309.type, p309.isByVal,
                        p309.hasDefaultValue ? p309.defaultValueExpr : std::string());
                    callExpr = callExpr.substr(0, callExpr.size() - 1) + ", " + def309 + ")";
                }
            }
        }

        // COM调用检测 (P6.2): isComMarker_标志
        if (isComMarker_) {
            isComMarker_ = false;
            // b996: no-paren `Printer.Scale` statement resets the custom coordinate system.
            // Entry name comes from the canvas table (S9: no entry names outside it).
            if (comObjExpr_ == "Printer" && Symbol::toLower(comMemberName_) == "scale") {
                comObjExpr_.clear();
                comMemberName_.clear();
                const char* prnScaleFn = canvasDrawEntry("scale", CR_CANVAS_PRINTER);
                if (prnScaleFn && *prnScaleFn)
                    c_.emitLine(std::string(prnScaleFn) + "(0, 0, 0, 0, 0);  /* Printer.Scale (reset) */");
                return;
            }
            // P20-39: ImageList 原生复刻 —— **无实参**的 `ImageList1.ListImages.Clear`
            // 走不到 visit(IndexOrCallExpr&), 是在这条语句路径上收尾的。这里必须同样拦一道,
            // 否则掉回 vb6_ComCall(vb6_ComGetObjectProp(...), L"Clear", NULL, 0) 的假 IDispatch。
            // (cgen_expr_call_com_bind.inc 那条管带实参的 Add/Remove, 两条并行, 别只挂一头。)
            // 账 #278 §B72 第十四刀: 认不认与叫什么一起问那张表（表里 (ImageList, clear) 那一行）。
            std::string fnIl = imageListNameOfExpr(comObjExpr_) != ""
                ? controlZeroArgMethod(FrmControlType::ImageList,
                                       Symbol::toLower(comMemberName_))
                : std::string();
            if (!fnIl.empty()) {
                std::string ilSlot = "vb6_com_" + imageListNameOfExpr(comObjExpr_);
                comObjExpr_.clear();
                comMemberName_.clear();
                c_.emitLine(fnIl + "((void*)" + ilSlot + ");");
                return;
            }
            // 账 #278 §B124: 语句码头那一格 recordset 直译同代同因，撤掉 (判据恒假)。
            // P20-40: 同款 —— `StatusBar1.Panels.Clear` 无实参, 也必须在这条语句路径收尾。
            // 账 #278 §B72 第十四刀: 同上 —— 表里 (StatusBar, clear) 那一行。
            std::string fnSb = statusBarNameOfExpr(comObjExpr_) != ""
                ? controlZeroArgMethod(FrmControlType::StatusBar,
                                       Symbol::toLower(comMemberName_))
                : std::string();
            if (!fnSb.empty()) {
                std::string sbHwnd = "vb6_hwnd_" + statusBarNameOfExpr(comObjExpr_);
                comObjExpr_.clear();
                comMemberName_.clear();
                c_.emitLine(fnSb + "((void*)" + sbHwnd + ");");
                return;
            }
            // C30-2: 同款 —— `TabStrip1.Tabs.Clear` **无实参**，也在这条语句路收尾。
            // 带实参的 Add/Remove 走 cgen_expr_call_com_bind.inc 那一条；只挂一头就棳回
            // `vb6_ComCall(vb6_ComGetObjectProp(…, L"Tabs"), L"Clear", NULL, 0)`
            // —— 拿 HWND 当 IDispatch，编得过、跑起来真弹 438
            // （tests/ctrltabstrip 的 TS10 就是那条红的证人：exit=438，TS10-clear 一行未出）。
            {
                // 句柄文本两种接收者都认（单枚 / 控件数组元素）—— 与 Add/Remove 同一条出口
                std::string tsHwnd = tabStripHwndTextOfExpr(comObjExpr_);
                std::string mTs = Symbol::toLower(comMemberName_);
                std::string fnTs = tsHwnd != ""
                    ? controlZeroArgMethod(FrmControlType::TabStrip, mTs) : std::string();
                if (!fnTs.empty()) {
                    comObjExpr_.clear();
                    comMemberName_.clear();
                    c_.emitLine(fnTs + "((void*)" + tsHwnd + ");"
                                "  /* TabStrip.Tabs." + mTs + " (原生 tab 控件) */");
                    return;
                }
            }
            // D6 / C29-9: 无括号的 `CommonDialog1.ShowOpen` —— 与 List1.Clear 同一条
            // 语句路。不接这里的话会落到下面 `vb6_ComCall(dl1, L"ShowOpen")`：既编不过
            // (裸控制名)，也正是本批要拆掉的 OCX 形状。
            {
                auto itCd = knownFormControls_.find(comObjExpr_);
                std::string mCd = Symbol::toLower(comMemberName_);
                // 账 #278 §B72 第十四刀: 六档名单与六个出口名一起交回表（从前这里既写名单又现拼名字）
                std::string fnCd = itCd != knownFormControls_.end()
                    && itCd->second == FrmControlType::CommonDialog
                    ? controlZeroArgMethod(FrmControlType::CommonDialog, mCd) : std::string();
                if (!fnCd.empty()) {
                    std::string hwndCd = cIdent(knownFormControlOriginalNames_.count(comObjExpr_)
                        ? knownFormControlOriginalNames_[comObjExpr_] : comObjExpr_);
                    comObjExpr_.clear();
                    comMemberName_.clear();
                    c_.emitLine(fnCd + "((void*)vb6_hwnd_" + hwndCd + ");"
                                "  /* CommonDialog." + mCd + " (原生 comdlg32) */");
                    return;
                }
            }
            // C29-WS-a/b: 无实参的 Winsock 方法（`Winsock1.Close` / `.Listen` / `Winsock1.Connect`）
            // 也走这条语句路 —— 与上面 CommonDialog.Show* 同族。带实参那四条（Bind / SendData /
            // GetData / PeekData / Accept）在 cgen_expr_call_callee_withm.inc 收尾，两边都缺一头就是
            // `vb6_ComCall(wsa, L"close", NULL, 0)`：裸控制名 ⇒ C2065，或者更糟 —— 编得过、
            // 运行期一声不响（本线踩过三次的那同一条）。
            {
                // C29-WS-arr: 控件数组零实参方法（Me.wskSocket(idx).Close / .Listen）
                // 接收者已被成员预检落成 vb6_CtrlArr_GetAt(&vb6_arr_...) 表达式，这里按数组名回认 Winsock。
                if (comObjExpr_.rfind("vb6_CtrlArr_GetAt(&vb6_arr_", 0) == 0) {
                    static const std::string kWsArrPrefix = "vb6_CtrlArr_GetAt(&vb6_arr_";
                    size_t p0 = kWsArrPrefix.size();
                    size_t p1 = comObjExpr_.find(',', p0);
                    if (p1 != std::string::npos && p1 > p0) {
                        std::string arrNameC = comObjExpr_.substr(p0, p1 - p0);
                        auto itArr = knownFormControls_.find(Symbol::toLower(arrNameC));
                        if (itArr != knownFormControls_.end()
                            && itArr->second == FrmControlType::Winsock) {
                            std::string mWsArr = Symbol::toLower(comMemberName_);
                            int argcWsArr = 0;
                            std::string fnWsArr = controlWinsockMethod(mWsArr, &argcWsArr);
                            if (!fnWsArr.empty() && argcWsArr == 1) {
                                std::string hwndWsArr = comObjExpr_;
                                comObjExpr_.clear();
                                comMemberName_.clear();
                                c_.emitLine(fnWsArr + "((void*)" + hwndWsArr + ");"
                                            "  /* Winsock array." + mWsArr + " */");
                                return;
                            }
                        }
                    }
                }
                auto itWs = knownFormControls_.find(comObjExpr_);
                std::string mWs = Symbol::toLower(comMemberName_);
                // 账 #278 §B72 第十三刀: 名字改问那张表。这一形**手里一枚实参都没有**，所以只许
                // 拿表里「个数 == 1」的那几档（close / listen / connect）；其余成员照旧落到下面
                // 那条通用兜底，由带实参的那条码头 (withm) 收尾。从前这件事靠手写名单维持,
                // 现在靠表交出的个数 —— 谁给某枚出口加一枚形参, 这一头会自动不再接它。
                std::string fnWs;
                if (itWs != knownFormControls_.end() && itWs->second == FrmControlType::Winsock) {
                    int argcWs = 0;
                    fnWs = controlWinsockMethod(mWs, &argcWs);
                    if (argcWs != 1) fnWs.clear();
                }
                if (!fnWs.empty()) {
                    std::string hwndWs = cIdent(knownFormControlOriginalNames_.count(comObjExpr_)
                        ? knownFormControlOriginalNames_[comObjExpr_] : comObjExpr_);
                    comObjExpr_.clear();
                    comMemberName_.clear();
                    c_.emitLine(fnWs + "((void*)vb6_hwnd_" + hwndWs + ");"
                                "  /* Winsock." + mWs + " (原生 Winsock2) */");
                    return;
                }
            }
            // 账 #278 §B72: 这一族从前在 Fix 086 里又硬编码了一遍 (类型判据 +
            // `vb6_ClearList` 字面量)。表 controlZeroArgMethod 今天照样答 ListBox/ComboBox 的
            // clear 这一行, 而语句码头在下方 C29-SL-l 那一格已经问它 —— 两份答案住两处,
            // 改名字或改实参个数时必有一份落后。所以这里删掉, 由表答。
            // 账 #185 / 账 #232②: 画布家族的**语句码头**（不写括号那一形）。
            // 接收者问 `formCtrlSlot`（裸小写名与 `vb6_hwnd_X` 都认，窗体自己那枚也认），
            // 名字与出口问 `controlCanvasMethod`（cls / print 两档）—— 与表达式码头
            // (`cgen_expr_call_callee_withm.inc`) 共用同一张表。以前这一处把类型和名字
            // 都硬编码成 `PictureBox` + `cls|print`，于是 `Me.Cls` 留下
            // `vb6_ComCall(vb6_hwnd_<窗体>, L"Cls", NULL, 0)` 这种运行期 no-op。
            {
                FrmControlType cvTypeS = FrmControlType::Unknown;
                std::string cvHwndS;
                std::string cvMemS = Symbol::toLower(comMemberName_);
                std::string cvFnS = (cvMemS == "cls" || cvMemS == "print")
                    && formCtrlSlot(comObjExpr_, cvTypeS, cvHwndS)
                    ? controlCanvasMethod(cvTypeS, cvMemS) : std::string();
                if (!cvFnS.empty()) {
                    std::string cvLabelS = cvTypeS == FrmControlType::Form
                        ? "Form" : "PictureBox";
                    comObjExpr_.clear();
                    comMemberName_.clear();
                    c_.emitLine(cvMemS == "cls"
                        ? (cvFnS + "((void*)" + cvHwndS + ");  /* " + cvLabelS + ".Cls */")
                        : (cvFnS + "((void*)" + cvHwndS + ", 0);  /* " + cvLabelS + ".Print */"));
                    return;
                }
            }
            // C29-SL-l（账 #143）: **不带括号**的控件零实参方法 —— `Text1.SetFocus` /
            // `Slider1.ClearSel` 这一形由 parser 直接交付 CallStmt(callee=MemberAccessExpr)，
            // 到不了上面那条表达式路，所以在这里用同一张表再拦一次（`controlZeroArgMethod`）。
            // 不接这头的形状是 `vb6_ComCall(裸 HWND, L"SetFocus", NULL, 0)`：对假 IDispatch 发
            // Invoke ⇒ 编得过、链接过、跑起来一声不响，零诊断。
            {
                std::string zaHwnd;
                FrmControlType zaType = FrmControlType::Unknown;
                std::string zaMem = Symbol::toLower(comMemberName_);
                if (formCtrlSlot(comObjExpr_, zaType, zaHwnd)) {
                    std::string zaFn = controlZeroArgMethod(zaType, zaMem);
                    if (!zaFn.empty()) {
                        comObjExpr_.clear();
                        comMemberName_.clear();
                        c_.emitLine(zaFn + "((void*)" + zaHwnd + ");  /* " + zaMem + " */");
                        return;
                    }
                }
            }
            // 账 #305 新账 #471 (第一百七十五刀) 站D: 接收者是一枚 legacy 接口**视图**（值结构体
            // `vb6_iface_<I> { vtbl; obj }`）时，那一发不许进下面的 COM 兜底 —— `vb6_ComCall` 的第一
            // 个槽是 `void*`，整枚结构体递过去 = cl **C2172 实参不是指针**（探针实测；外部真语料里
            // 24 行 / 去重 8 份文件）。形状交给表达式路那位主人（P6.4 这一臂刚提成 `legacyViewCallExpr`），
            // 站点不自己拼。带实参那两形（`x.M 5` / `x.M(5)`）本就由表达式路收尾，所以这一头只接
            // 「零实参 + 无括号」那一臂 —— 与账 #143/C29-SL-l 那条「语句路也要问一次」同因同治。
            {
                const std::string viewCallS = legacyViewCallExpr(comObjExpr_, comMemberName_, {});
                if (!viewCallS.empty()) {
                    comObjExpr_.clear();
                    comMemberName_.clear();
                    c_.emitLine(viewCallS + ";  /* 视图.vtbl->方法 (站D 零实参裸形) */");
                    return;
                }
            }
            // 账 #305 (R4 收口) 同一站的**新式**档: 接收者是薄指针 `vb6_ivref_<I>*` 时同上,
            // 那一发也不许进 COM 兜底 (对一枚不是 IDispatch 的薄指针发 Invoke: 编得过、
            // 跑起来一声不响 —— k175/k177 实测)。形状仍问那位唯一主人 ivrefVtableCall。
            {
                const std::string ifaceR4s = slotIvrefViewName(Symbol::toLower(comObjExpr_));
                if (!ifaceR4s.empty()) {
                    const std::string callR4 =
                        ivrefVtableCall(ifaceR4s, comMemberName_, comObjExpr_, {});
                    if (!callR4.empty()) {
                        comObjExpr_.clear();
                        comMemberName_.clear();
                        c_.emitLine(callR4 + ";  /* 新式视图 ->vt->方法 (站D 零实参裸形) */");
                        return;
                    }
                }
            }
            // 无括号的COM方法调用: obj.Method → vb6_ComCall(obj, L"Method", NULL, 0)
            // 账 042 (RS3): 接收者是 Variant 槽 (`rs.MoveNext` 的 `(*rs)`) 时先取对象指针,
            // 否则 vb6_ComCall 收整只 vb6_VARIANT ⇒ C2172。口径同 variantReceiverToObject。
            // blade-458: WebView2 raw 接口的零参无括号语句 (m_oController.Notify...) 必须
            // 走 SDK vtable, 不能对非 IDispatch 的裸接口指针发 vb6_ComCall。
            {
                bool rawStmtHandled = false;
                if (earlyBoundSym_ && isRawVtableSymbol(earlyBoundSym_)) {
                    ComSigView svRawStmt = comSigViewOf(earlyBoundSym_, comMemberName_);
                    std::string rawCallStmt;
                    if (svRawStmt.found && svRawStmt.sig
                        && emitRawVtableCallExpr(earlyBoundSym_, comObjExpr_, comMemberName_,
                                                   svRawStmt.sig, {}, rawCallStmt)) {
                        callExpr = rawCallStmt;
                        isEarlyBoundCom_ = false;
                        earlyBoundSym_ = nullptr;
                        isComMarker_ = false;
                        rawStmtHandled = true;
                    }
                }
                if (!rawStmtHandled) {
                    callExpr = "vb6_ComCall(" + variantReceiverToObject(comObjExpr_) + ", L\""
                             + comMemberName_ + "\", NULL, 0)";
                }
            }
            comObjExpr_.clear();
            comMemberName_.clear();
        } else if (callExpr == "0") {
            // M22: void function call returned 0 (no-value), discard entire statement
            return;
        } else if (callExpr.find('(') == std::string::npos) {
            // Fix 010m: Bare call (no parentheses) — build complete arg list
            // Handle: me-prepend for class methods, ParamArray, Optional padding, _has_ flags
            bool calleeHasPA = false;
            std::vector<ParameterInfo> calleeParams;
            // Fix 030b: 跟踪 builtin 状态 — builtin 跳过 padding/IsMissing 尾叜
            bool calleeIsBuiltin = false;

            if (node.callee && node.callee->kind == ASTNodeKind::IdentifierExpr) {
                auto& idExpr = static_cast<IdentifierExpr&>(*node.callee);
                Symbol* sym = symTab_.lookupModule(idExpr.name);
                if (!sym || (sym->kind != SymbolKind::Sub && sym->kind != SymbolKind::Function
                    && sym->kind != SymbolKind::PropertyGet && sym->kind != SymbolKind::PropertyLet
                    && sym->kind != SymbolKind::PropertySet)) {
                    sym = symTab_.lookup(idExpr.name);
                }
                if (sym && (sym->kind == SymbolKind::Sub || sym->kind == SymbolKind::Function
                    || sym->kind == SymbolKind::PropertyGet || sym->kind == SymbolKind::PropertyLet
                    || sym->kind == SymbolKind::PropertySet)
                    // 账 §56.50: 保留语句关键字 (Randomize/Kill/Load/Unload) 的**空形参表**
                    // 不能当成被调方 —— 那枚**用户成员**顶不掉内建语句 (裸写永远是内建),
                    // 采用它的形参表会让这一格补出多余的缺省实参。口径与语义层/表达式层
                    // 同一处 (common/reserved_stmt_keyword.hpp)。⚠ 只挡用户符号:
                    // `Load`/`Unload` 语义层本来就登记成内置, 那两份登记不动。
                    && !(isReservedStmtKeyword(idExpr.name) && !sym->isBuiltin)) {
                    calleeParams = sym->P().params;
                    calleeIsBuiltin = sym->isBuiltin;
                }
            }
            // Fix 015: Call X.Y(args).Z (无尾括号) 形态下 node.callee 是 .Z MemberAccessExpr.
            // 此时 Fix 015 emit 出的 lastExpr_ 是裸函数名 "vb6_cDataBase_Exec",
            // 对象参数通过 pendingChainObj_ 传递. 这里需要按成员名查找参数签名,
            // 才能正确填充 Optional 默认参数.
            else if (node.callee && node.callee->kind == ASTNodeKind::MemberAccessExpr) {
                auto& maExpr = static_cast<MemberAccessExpr&>(*node.callee);
                // Fix 092z 姊妹路 (见 cgen_expr_call_callee_params.inc 同名清单) ——
                // VB6 内置全局对象的成员调用不来自当前模块，若拿 lookupModule(memberName)
                // 要形参表会命中同名模块符号 (VBFlexGrid.Public Sub Clear(Optional Where,
                // Optional What))，把 bare `vb6_Clipboard_Clear` 补成 `(0,0,0,0)` → C2197。
                // 两条 padding 路径共用同一张表；改动请同步另一侧的 builtinGlobalObjs092z。
                bool builtinGlobalObjCS = false;
                if (maExpr.object && maExpr.object->kind == ASTNodeKind::IdentifierExpr) {
                    static const std::unordered_set<std::string> builtinGlobalObjsCS = {
                        "clipboard", "screen", "printer", "forms", "debug", "err",
                        "app", "controls", "console"};
                    builtinGlobalObjCS = builtinGlobalObjsCS.count(
                        Symbol::toLower(static_cast<IdentifierExpr&>(*maExpr.object).name)) > 0;
                }
                if (builtinGlobalObjCS) {
                    calleeIsBuiltin = true;
                } else {
                // Fix 254: **类感知优先** —— 接收者的类推断得出来时, 该类的成员签名
                // 压过 lookupModule(memberName); 类感知拿不到才退回模块作用域。
                // 反例 (本 Fix 修的那一格): ComCtlsDemo 里 12 个集合类各有一枚 `Add`,
                // 模块作用域 `lookupModule("add")` 交回的是注册最早的那一份
                // (CbrBands.Add, 7 形参), 而 StatusBar.ctl:518 `Me.Panels.Add` /
                // TabStrip.ctl:654 `Me.Tabs.Add` 是无括号无实参的语句调用 → 按
                // CbrBands 的 7 参补齐 = 1(链对象) + 7 默认值 + 7 _has_ 标志 = 15 实参,
                // 其中 `Visible As Boolean = True` 的 -1 与两枚 vb6_VariantEmpty()
                // 顶到 SbrPanels_Add 的 (int32_t Style, int _has_*) 槽
                // ⇒ C2440 "vb6_VARIANT → int32_t" / "vb6_VARIANT → int"
                //    (StatusBar.c 766 ×2)、"vb6_VARIANT → int" (TabStrip.c 1105)。
                // 判据就交给既有唯一出口 findClassMemberCallParams (与 Fix 033/042b 同源),
                // 不另立一套尺; 它答不出 (成员不属于该类 / 接收者不是工程类) 时逐字回落原路径。
                bool byClassCS254 = false;
                if (maExpr.object) {
                    // G4/M1: 与 Fix 033/042b 共用**唯一的类感知采纳点** —— 接收者类解析
                    // = inferClassTypeOfExpr + 控件/控件数组 → 工程 UserControl 类
                    // (无括号语句式 `ddWhichFrame(1).AddItem ...` 的 object 是
                    // IndexOrCallExpr, 旧路径推不出类 ⇒ 落到 class-unaware 兜底,
                    // 命中跨类同名成员形参表 ⇒ 多发 Optional 缺省 + `_has_` 尾叜 ⇒ C2197)。
                    std::vector<ParameterInfo> clsParams254;
                    bool clsBuiltin254 = false;
                    if (tryAdoptReceiverClassParams(*maExpr.object, maExpr.memberName,
                                                    clsParams254, clsBuiltin254)) {
                        calleeParams = std::move(clsParams254);
                        calleeIsBuiltin = clsBuiltin254;
                        byClassCS254 = true;
                    }
                }
                // Fix 084y-3 (原逻辑): 链式调用对象方法时 (X.Y(args).Z) 取类方法签名 ——
                // 类感知已在上面先跑, 此处只剩"类推得出来但该类没这枚成员"的兜底,
                // 以及"接收者不是 IdentifierExpr/推断不出类"时的原 lookupModule 行为。
                if (!byClassCS254) {
                Symbol* sym = nullptr;
                // C2197 §56.29: 跨窗体语句调用 `frmX.Proc` (无括号) 先问模块限定二级键
                // `<form>_<proc>` —— 与 cgen_expr_call_callee_params.inc 同一张表
                // (driver_crossmod 的 formQualifiedSyms)。多窗体同名过程时裸键
                // lookupModule 命中的是注册最早那家, 缺省补齐按它算 ⇒ 实参比真正的
                // 被调方多 (PD #9 options_*/layerpanel_* 一族 20 站 42 行)。
                if (maExpr.object && maExpr.object->kind == ASTNodeKind::IdentifierExpr) {
                    const std::string qFormCS = Symbol::toLower(
                        static_cast<IdentifierExpr&>(*maExpr.object).name);
                    // 账 §56.57（C2198 族）: 标准模块限定调用 `Menus.UpdateAgainstCurrentTheme`。
                    // 裸键 lookupModule(memberName) 会先命中**本模块同名的零参过程**
                    // （MainWindow.frm 自己也有一枚 `UpdateAgainstCurrentTheme()`），
                    // 于是 calleeParams 空 ⇒ 一个缺省值/`_has_` 都不补 ⇒ 实参 0 个，
                    // 而发码名仍是 Menus 的 2 参定义 ⇒ C2198。
                    // 先问模块限定二级键（driver_crossmod 给撞名各家注入 `<mod>$x$<key>`）。
                    if (qFormCS != Symbol::toLower(moduleName_)) {
                        if (Symbol* qSymX = symTab_.lookupQualifiedProc(
                                qFormCS, Symbol::toLower(maExpr.memberName))) {
                            sym = qSymX;
                        }
                    }
                    // 跨窗体语句调用 `frmX.Proc` 的旧路径（formQualifiedSyms 注入键）。
                    if (!sym && qFormCS != Symbol::toLower(moduleName_)
                        && symTab_.moduleScope()
                        && knownFormModuleNames_.count(qFormCS)) {
                        Symbol* qSymCS = symTab_.moduleScope()->lookupLocal(
                            qFormCS + "_" + Symbol::toLower(maExpr.memberName));
                        if (qSymCS && qSymCS->isExternal
                            && (qSymCS->kind == SymbolKind::Sub
                                || qSymCS->kind == SymbolKind::Function)) {
                            sym = qSymCS;
                        }
                    }
                }
                if (!sym) sym = symTab_.lookupModule(maExpr.memberName);
                if (sym && (sym->kind == SymbolKind::Sub || sym->kind == SymbolKind::Function
                    || sym->kind == SymbolKind::PropertyGet || sym->kind == SymbolKind::PropertyLet
                    || sym->kind == SymbolKind::PropertySet)) {
                    calleeParams = sym->P().params;
                    calleeIsBuiltin = sym->isBuiltin;
                }
                }
                }
            }
            // Fix 090s: With 块内无括号类方法调用 (.Start — callee=WithMemberExpr,
            // callExpr 裸函数名, 与 Fix 015 MAE 同协议). visit(WithMemberExpr)
            // asCallCallee_ 已不再拼完整调用而是交付 pendingChainObj_ → 此处
            // 解析形参表才能做 Optional padding, 否则 .Start 声明带 4 个
            // Optional 参只传 this → C2198 参数太少.
            else if (node.callee && node.callee->kind == ASTNodeKind::WithMemberExpr) {
                auto& wmExpr90s = static_cast<WithMemberExpr&>(*node.callee);
                if (!withObjectInfoStack_.empty()) {
                    const auto& wmInfo90s = withObjectInfoStack_.back();
                    if (wmInfo90s.kind == WithObjKind::ClassInstance
                        && !wmInfo90s.className.empty()) {
                        std::vector<ParameterInfo> wmParams90s;
                        bool wmBuiltin90s = false;
                        if (findClassMemberCallParams(wmInfo90s.className,
                                                      wmExpr90s.memberName,
                                                      wmParams90s, wmBuiltin90s)) {
                            calleeParams = wmParams90s;
                            calleeIsBuiltin = wmBuiltin90s;
                        }
                    }
                }
            }

            // Check for ParamArray
            int paIndex = -1;
            for (size_t i = 0; i < calleeParams.size(); i++) {
                if (calleeParams[i].isParamArray) { paIndex = (int)i; calleeHasPA = true; break; }
            }

            // P6.6: 类模块中调用同类方法, 需要自动添加me作为第一个参数
            // 但链式调用 (`Holder.GetA.LockIn`) 的接收者是 pendingChainObj_, 此时
            // 再补 me 会多发一个实参 ⇒ C2197 (pdSelection.c: LockIn 2 args).
            std::string bareArgList;
            if (isClassModule_ && currentProc_ && pendingChainObj_.empty()) {
                std::string modPrefix = "vb6_" + cIdent(moduleName_) + "_";
                if (callExpr.find(modPrefix) == 0) {
                    bareArgList = "(void*)me";
                }
            }

            // Fix 015: 链式调用对象参数前置 — 由 visit(MemberAccessExpr).Fix015 交付
            if (!pendingChainObj_.empty()) {
                if (!bareArgList.empty()) bareArgList += ", ";
                bareArgList += pendingChainObj_;
                pendingChainObj_.clear();
            }

            if (calleeHasPA) {
                // ParamArray: pass NULL SAFEARRAY*
                if (!bareArgList.empty()) bareArgList += ", ";
                bareArgList += "NULL";
            } else if (calleeParams.size() > 0 && !calleeIsBuiltin) {
                // Pad all params with default values (bare call = 0 args)
                // Fix 030b: builtin 跳过 padding/IsMissing 路径 (RTL C 签名不接受尾叜)
                for (size_t i = 0; i < calleeParams.size(); i++) {
                    const auto& param = calleeParams[i];
                    if (!bareArgList.empty()) bareArgList += ", ";
                    std::string defVal;
                    if (param.hasDefaultValue && !param.defaultValueExpr.empty()) {
                        defVal = param.defaultValueExpr;
                    } else {
                        // ucTreeView: 类形参 (typeRefName 有值、type 已折成 Variant) 省略时
                        // VB6 语义是 Nothing ⇒ 调用侧该给 NULL; defaultValue(Variant) 会给
                        // vb6_VariantEmpty() ⇒ C2440 (Form3.c:149/156, Form6.c:432)。
                        defVal = defaultValueForParam(param);
                    }
                    if (param.isByVal) {
                        bareArgList += defVal;
                    } else {
                        // ByRef: pass address of compound literal
                        std::string cPt = cParamClassPtrType(param);
                        std::string cType = cPt.empty() ? mapType(param.type) : cPt;
                        if (param.type == Vb6Type::Variant || param.type == Vb6Type::Empty ||
                            param.type == Vb6Type::Null || param.type == Vb6Type::Object) {
                            bareArgList += "&(" + cType + "){0}";
                        } else {
                            bareArgList += "&(" + cType + "){" + defVal + "}";
                        }
                    }
                }
                // Append _has_ flags for Optional params (all 0 since none passed)
                for (size_t i = 0; i < calleeParams.size(); i++) {
                    if (calleeParams[i].isOptional && !calleeParams[i].isParamArray) {
                        if (!bareArgList.empty()) bareArgList += ", ";
                        bareArgList += "0";
                    }
                }
            }
            // Fix 034 / Fix RND-SEQ: 裸 `Randomize` 不是 `Randomize 0` —— 真 VB6 走
            // rtcRandomize 的缺参分支: Timer → Single 位型 → 折半 XOR 播种。RTL 有专名。
            if (callExpr == "vb6_Randomize" && bareArgList.empty()) {
                callExpr = "vb6_RandomizeTimer";
            }
            callExpr += "(" + bareArgList + ")";
            // 窗体裸名 `ZOrder` (= `Me.ZOrder`): `.frm` 里不带接收者写 `ZOrder` 是窗体自己
            // 的方法 (Outlook2013 frmInbox:753/895/964, 弹菜单前提到最前), 而这个名字在符号表
            // 里查不到 —— 从前发成裸 `ZOrder()`。事件连接点接上后处理器第一次被引用, 这条未解析
            // 外部符号才浮出水面 (frmInbox.obj: LNK2019 _ZOrder)。RTL 出口见 vb6forms_prop.h。
            if (isFormModule_ && !knownFormName_.empty()
                && node.callee && node.callee->kind == ASTNodeKind::IdentifierExpr
                && Symbol::toLower(static_cast<IdentifierExpr&>(*node.callee).name) == "zorder"
                && !symTab_.lookupModule("zorder")) {
                // 本窗体的 hwnd 槽名取原大小写 (knownFormName_ 是小写键; 与
                // cgen_expr_ident_symbol.inc 同一取法, 否则发成 vb6_hwnd_frminbox ⇒ C2065)
                std::string zoSelfHwnd;
                auto itZo = knownFormControlOriginalNames_.find(knownFormName_);
                if (itZo != knownFormControlOriginalNames_.end()) {
                    zoSelfHwnd = "vb6_hwnd_" + cIdent(itZo->second);
                } else {
                    zoSelfHwnd = "vb6_hwnd_" + moduleName_;
                }
                callExpr = "vb6_FormZOrder(" + zoSelfHwnd + ", "
                         + (bareArgList.empty() ? "0" : bareArgList) + ")";
            }
            // 窗体裸零参内建方法 `Hide` / `Refresh` / `SetFocus` (= Me.Hide 等)：
            // 标识符在符号表查不到，此前发成裸 `Hide()` → LNK2019 _Hide。走与
            // Me.Hide 相同的 COM 宿主调用出口（uc_hostmodel_call.inc 按名应答）。
            if (isFormModule_ && !knownFormName_.empty()
                && node.callee && node.callee->kind == ASTNodeKind::IdentifierExpr
                && bareArgList.empty()) {
                auto& idFm = static_cast<IdentifierExpr&>(*node.callee);
                std::string fmLower = Symbol::toLower(idFm.name);
                if ((fmLower == "hide" || fmLower == "refresh" || fmLower == "setfocus")
                    && !knownLocalVars_.count(fmLower) && !symTab_.lookupModule(idFm.name)) {
                    std::string fmSelfHwnd;
                    auto itFm = knownFormControlOriginalNames_.find(knownFormName_);
                    if (itFm != knownFormControlOriginalNames_.end())
                        fmSelfHwnd = "vb6_hwnd_" + cIdent(itFm->second);
                    else
                        fmSelfHwnd = "vb6_hwnd_" + moduleName_;
                    callExpr = "vb6_ComCall(" + fmSelfHwnd + ", L\"" + idFm.name + "\", NULL, 0)";
                }
            }
        }

        // Fix 090g: fallback 合成 (visit MemberAccessExpr asCallCallee_ → func(obj)
        // 完整调用) 产生的单 this 语句调用 — 无括号 MAE 语句 (如 Response.State403,
        // State403 声明 (Optional Say As String) → C 签名 (me, BSTR*, int _has_Say)),
        // callExpr 只含 this → C2198 参数太少. 检测括号内无顶层逗号 (单 this
        // 实参, 用户实参由 IndexOrCallExpr 承载不会以 MAE 形态到此) 后按形参表
        // 重建: this + 各形参默认值 + Optional _has_ 标志 (同 bare-call padding).
        if (node.callee && node.callee->kind == ASTNodeKind::MemberAccessExpr) {
            auto& maExpr090g = static_cast<MemberAccessExpr&>(*node.callee);
            std::string cls090g = inferClassTypeOfExpr(*maExpr090g.object);
            std::vector<ParameterInfo> params090g;
            bool builtin090g = false;
            // Fix <vbeclipse>: 类实例上不存在该方法 (ucPerspective.ctl:1837
            //   `l_ucFolder.ZOrder` — l_ucFolder As ucFolder, UserControl 类的
            //   struct 实例), 成员路径发成 `l_ucFolder->ZOrder /* class var ...
            //   field */` + 调用括号 → C2223 "-> 左侧必须指向结构/联合". 类里没有
            //   该成员函数就根本没有正确 C 形态 (没有 HWND, ZOrder 于容器 z-序不可
            //   建模), 发安全空操作并保留引用, 避免静默丢引用/未用告警.
            if (!cls090g.empty()
                && params090g.empty() && !builtin090g
                && resolveClassMemberCall(cls090g, maExpr090g.memberName).empty()) {
                emitExpr(*maExpr090g.object);
                // 账 §53: 接收者是**本窗体的设计期控件**时, 裸名不是 C 标识符 ——
                // 它是"控件对象", 唯一出口仍是 ctrlObjectRefExpr (与 With 块 /
                // `Is Nothing` / 对象形参同一答)。整编实测 FormExportLayers.c:754
                // `cmdExportSettings.SetFocus` 落到这个空操作腿, 发成
                // `(void)cmdExportSettings;` ⇒ C2065。
                std::string recv090g = lastExpr_;
                if (maExpr090g.object
                    && maExpr090g.object->kind == ASTNodeKind::IdentifierExpr) {
                    const auto& idR090g = static_cast<const IdentifierExpr&>(*maExpr090g.object);
                    const std::string lowR090g = Symbol::toLower(idR090g.name);
                    if (!knownLocalVars_.count(lowR090g)
                        && knownFormControls_.count(lowR090g)) {
                        recv090g = ctrlObjectRefExpr(lowR090g, idR090g.name);
                    }
                }
                c_.emitLine("(void)" + recv090g + ";  /* vbeclipse: "
                            + maExpr090g.memberName
                            + " 未建模于 " + cls090g + ", 空操作 */");
                return;
            }
            if (!cls090g.empty()
                && findClassMemberCallParams(cls090g, maExpr090g.memberName,
                                             params090g, builtin090g)
                && !params090g.empty() && !builtin090g) {
                size_t p090g = callExpr.find('(');
                if (p090g != std::string::npos && callExpr.size() >= 3
                    && callExpr.back() == ')') {
                    bool topComma090g = false;
                    int depth090g = 0;
                    for (size_t k090g = p090g; k090g < callExpr.size(); k090g++) {
                        char ch090g = callExpr[k090g];
                        if (ch090g == '(') depth090g++;
                        else if (ch090g == ')') {
                            depth090g--;
                            if (depth090g == 0) break;
                        } else if (ch090g == ',' && depth090g == 1) {
                            topComma090g = true;
                            break;
                        }
                    }
                    if (!topComma090g) {
                        std::string thisArg090g = callExpr.substr(p090g + 1,
                                                                  callExpr.size() - p090g - 2);
                        std::string fullArg090g = thisArg090g;
                        bool anyPad090g = false;
                        for (size_t i090g = 0; i090g < params090g.size(); i090g++) {
                            const auto& prm090g = params090g[i090g];
                            if (prm090g.isParamArray) continue;
                            std::string defVal090g;
                            if (prm090g.hasDefaultValue && !prm090g.defaultValueExpr.empty()) {
                                defVal090g = prm090g.defaultValueExpr;
                            } else {
                                // 同上: 类形参省略 = Nothing (NULL), 不是 vb6_VariantEmpty()
                                defVal090g = defaultValueForParam(prm090g);
                            }
                            if (prm090g.isByVal) {
                                fullArg090g += ", " + defVal090g;
                            } else {
                                std::string cPl090g = cParamClassPtrType(prm090g);
                                std::string cT090g = cPl090g.empty() ? mapType(prm090g.type) : cPl090g;
                                if (prm090g.type == Vb6Type::Variant
                                    || prm090g.type == Vb6Type::Empty
                                    || prm090g.type == Vb6Type::Null
                                    || prm090g.type == Vb6Type::Object) {
                                    fullArg090g += ", &(" + cT090g + "){0}";
                                } else {
                                    fullArg090g += ", &(" + cT090g + "){" + defVal090g + "}";
                                }
                            }
                            anyPad090g = true;
                        }
                        for (size_t i090g = 0; i090g < params090g.size(); i090g++) {
                            if (params090g[i090g].isOptional
                                && !params090g[i090g].isParamArray) {
                                fullArg090g += ", 0";
                            }
                        }
                        if (anyPad090g) {
                            callExpr = callExpr.substr(0, p090g) + "("
                                       + fullArg090g + ")";
                        }
                    }
                }
            }
        }

        // C30-5: Adodc / DataGrid 的方法**不是 COM 方法**（这两枚是 C3 自己实现的控件），
        // 但 `Adodc1.Refresh` 这类无参调用走到这里时已经被拼成
        // `vb6_ComCall(vb6_hwnd_X, L"Refresh", NULL, 0)` —— 在 HWND 上做 IDispatch 调用，
        // 实测后果：一声不响（Adodc 的 Opened=0 / 行数=0；DataGrid 不重画）。
        // 只就地换这三个名字，且**控件类对得上**才换；其余原样放行。
        {
            const std::string kHd = "vb6_ComCall(vb6_hwnd_";
            if (callExpr.compare(0, kHd.size(), kHd) == 0) {
                size_t nameEnd = callExpr.find(", L\"", kHd.size());
                if (nameEnd != std::string::npos) {
                    size_t methStart = nameEnd + 4;                 // 跳过 `, L"`
                    size_t methEnd = callExpr.find('"', methStart);
                    if (methEnd != std::string::npos) {
                        std::string ctrlNm = callExpr.substr(kHd.size(), nameEnd - kHd.size());
                        std::string meth = callExpr.substr(methStart, methEnd - methStart);
                        std::string ctrlLow = ctrlNm;
                        std::transform(ctrlLow.begin(), ctrlLow.end(), ctrlLow.begin(), ::tolower);
                        auto ctIt = knownFormControls_.find(ctrlLow);
                        if (ctIt != knownFormControls_.end()) {
                            std::string rtlFn;
                            if (ctIt->second == FrmControlType::Adodc && meth == "Refresh")
                                rtlFn = "(void)vb6_Adodc_Refresh";
                            else if (ctIt->second == FrmControlType::DataGrid) {
                                if (meth == "Refresh")            rtlFn = "vb6_DataGrid_Refresh";
                                else if (meth == "ReBind")        rtlFn = "vb6_DataGrid_ReBind";
                                else if (meth == "ClearSelRows")   rtlFn = "vb6_DataGrid_ClearSelRows";
                            }
                            // C30-6: MSHFlexGrid —— 同样的三条无参方法（Clear/ClearStructure 也是
                            // 语句形态，VB6 里不写括号）。
                            else if (ctIt->second == FrmControlType::MshFlexGrid) {
                                if (meth == "Refresh")          rtlFn = "vb6_MshFlexGrid_Refresh";
                                else if (meth == "Clear")        rtlFn = "vb6_MshFlexGrid_Clear";
                                else if (meth == "ClearStructure") rtlFn = "vb6_MshFlexGrid_ClearStructure";
                            }
                            if (!rtlFn.empty()) {
                                callExpr = rtlFn + "((void*)vb6_hwnd_" + ctrlNm + ")";
                            }
                        }
                    }
                }
            }
        }

        const bool guard102 = !stmtCallArgSerial_.empty() && stmtCallArgEmitted_;
        // 账 #305 §11.147: 读那一半 —— 临时量在调用前起手（先把属性值拷出来，再递它的地址）。
        for (auto& pw147 : comPropWrites_) c_.emitLine(pw147.decl);
        if (guard102) {
            // §11.245 (第二百六十三刀): 守卫问 vb6_ErrSame —— callee 里被接住的错误不算本语句 raise。
            c_.emitLine("if (vb6_ErrSame(" + stmtCallArgSerial_ + ")) {");
        }
        if (callExpr.find("vb6_ComCall(") == 0
            || callExpr.find("vb6_ComCallByDispid(") == 0) {
            // ComCall返回可能含对象的VARIANT*, 用VarFree避免Release对象
            c_.emitLine("vb6_ComVarFree((void*)" + callExpr + ");  /* COM call, discard result */");
        } else if (callExpr.find("vb6_ComGetProp(") == 0) {
            c_.emitLine("vb6_ComVarClear((void*)" + callExpr + ");  /* COM prop get, discard result */");
        } else {
            c_.emitLine(callExpr + ";");
        }
        // 账 #305 §11.147: 写回那一半 —— 调用回来经 Let 写回。放在守卫**里**：
        // 「命中即整句中止」时调用被跳过，属性也不该变。
        for (auto& pw147w : comPropWrites_) c_.emitLine(pw147w.setter);
        if (guard102) {
            c_.emitLine("}");
        }
        // 账 #305 §11.149 (第一百六十七刀): String 那一档临时量的归还。
        // 放在守卫**外**: 守卫没放行时调用被跳过, 临时量里仍是 prop_get 新分配的那枚串,
        // 更得退。标量五档没有这一行。
        for (auto& pw149 : comPropWrites_) {
            if (!pw149.release.empty()) c_.emitLine(pw149.release);
        }
        // 第一百零五刀 (§11.83): 聚合实参临时量的归还。守卫没放行时它仍是空的，
        // vb6_VariantClear 对空值是一次空转，故无条件发。
        for (size_t i105 = 0; i105 < stmtCallArgVarTemps_.size(); i105++) {
            c_.emitLine("vb6_VariantClear(&" + stmtCallArgVarTemps_[i105] + ");");
        }

        // M22: ANSI临时变量释放由emitStmtList统一处理, 此处不再单独清理
    }
}


} // namespace vb6c3
