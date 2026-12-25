#include "backend/cgen.hpp"
#include "common/host_pseudo.hpp"   // 账 #257 第十九层: kHostPseudoRows / HPF_METHOD / HPF_CHANNEL
#include <algorithm>
#include <cctype>
#include <iostream>
#include <functional>
#include <cstdio>

namespace vb6c3 {

// --- cgen_expr_with.cpp: WithMemberExpr 求值（With 块成员访问） ---

// 账 #257 第十九层: `With UserControl` / `With PropertyPage` 体内的 `.成员` 走内建
// 全局而不走 COM 派发的唯一判定 (契约见 cgen_helpers.inc 的声明)。
bool CCodeGen::withHostPseudoIntrinsic(const std::string& pseudoObj,
                                       const std::string& memberName,
                                       std::string& outRtl) {
    outRtl.clear();
    if (pseudoObj.empty() || memberName.empty()) return false;
    if (!hostPseudoIsObject(pseudoObj)) return false;
    const HostPseudoRow* row = hostPseudoFind(pseudoObj, memberName);
    if (!row) return false;
    if ((row->flags & (HPF_METHOD | HPF_CHANNEL)) != 0) return false;
    // 撞名才改道: 当前模块 (.ctl/.pag) 自己声明了同名公开属性/方法。
    Symbol* own = symTab_.lookupModule(memberName);
    if (!own) own = symTab_.lookup(memberName);
    if (!own) return false;
    if (own->kind != SymbolKind::PropertyGet && own->kind != SymbolKind::PropertyLet
        && own->kind != SymbolKind::PropertySet) return false;
    outRtl = hostPseudoRtlSymbol(pseudoObj, memberName);
    return !outRtl.empty();
}

void CCodeGen::visit(WithMemberExpr& node) {
    // P17.1: With块内 .Member — 根据对象类型分发
    if (withObjectVars_.empty() || withObjectInfoStack_.empty()) {
        lastExpr_ = "/* .Member outside With */";
        return;
    }

    const auto& info = withObjectInfoStack_.back();
    const std::string& tempVar = withObjectVars_.back();
    std::string memLower = node.memberName;
    std::transform(memLower.begin(), memLower.end(), memLower.begin(), ::tolower);

    // 账 #257 第十九层: `With UserControl` 体内的 `.成员` 若与控件自己声明的公开属性
    // 撞名, 必须按**内建**成员发 (vb6_UserControl_Picture), 不能打 COM 标记 —
    // 打了就被派发到控件自己的 Property Set, 而它末尾 Call DrawFrame ⇒ 无限互递归
    // (ComCtlsDemo FrameW 实测栈溢出)。放在最前面: 这一档的答案与 WithObjKind 无关。
    {
        std::string hpRtlW;
        if (withHostPseudoIntrinsic(info.hostPseudoObj, node.memberName, hpRtlW)) {
            isComMarker_ = false;
            comObjExpr_.clear();
            comMemberName_.clear();
            // Fix 296 / 4a: 与 Property Get 那一条同一个出口 —— hpRtlW 是 vb6_Extender_*
            // 时换实例感知读入口。withHostPseudoIntrinsic 只答"这个成员该发哪个内建符号",
            // 换道放在**读**的消费点, 于是 Set 那条 (cgen_setlet_set_prop.inc) 的形状不动。
            lastExpr_ = extenderMemberReadExpr(hpRtlW);
            return;
        }
    }

    switch (info.kind) {
    case WithObjKind::FormControl: {
        // Fix 110a: Unknown 类型控件 (工程内 UserControl 实例 / 第三方 ActiveX)
        // 没有 Win32 属性表 → 走 COM 晚绑定 (与 cgen_expr_member 的
        // `itCtrl->second != Menu` 分支一致). 否则会发射 tempVar.member →
        // C2039 ("BackColorOpacity": 不是 "HWND__" 的成员).
        if (info.ctrlType == FrmControlType::Unknown) {
            comObjExpr_ = tempVar;
            comMemberName_ = node.memberName;
            isComMarker_ = true;
            isEarlyBoundCom_ = false;
            earlyBoundSym_ = nullptr;
            lastExpr_ = tempVar + "  /* With COM ." + node.memberName + " */";
            return;
        }
        // Fix <vbeclipse>: With <CommonDialog> 块内的 .ShowOpen / .ShowSave / …
        // 与成员侧 cgen_expr_member 的 CD 那一刀同构：打 com 标记（这里存的是
        // With 临时变量名，消费侧见 cgen_expr_call_callee_withm.inc）。不接的
        // 话落到 warn 兜底 → `tempVar.ShowOpen()` → C2039 "不是 HWND__ 的成员"。
        if (info.ctrlType == FrmControlType::CommonDialog) {
            if (memLower == "showopen" || memLower == "showsave" || memLower == "showcolor"
                || memLower == "showfont" || memLower == "showprinter" || memLower == "showabout") {
                comObjExpr_ = tempVar;
                comMemberName_ = node.memberName;
                isComMarker_ = true;
                isEarlyBoundCom_ = false;
                earlyBoundSym_ = nullptr;
                lastExpr_ = tempVar + "  /* With CD ." + node.memberName + " */";
                return;
            }
        }
        // .Property → vb6_GetControlXxx(tempVar) or Menu prop
        std::string readFn = getControlPropReadFn(info.ctrlType, node.memberName);
        if (!readFn.empty()) {
            if (info.ctrlType == FrmControlType::Menu) {  // P20-36: Menu uses (hmenu, menuId) args
                std::string mnuLower = info.ctrlOrigName;
                std::transform(mnuLower.begin(), mnuLower.end(), mnuLower.begin(), ::tolower);
                lastExpr_ = readFn + "(" + makeCtrlHwndArg(mnuLower, info.ctrlType) + ")  /* With menu .Property */";
            } else {
                lastExpr_ = readFn + "(" + tempVar + ")  /* With ctrl .Property */";
            }
            return;
        }
        // C29-SL-m（账 #150）: With 块里的控件**零实参方法** —— `With sldA : .ClearSel : End With`。
        // 以前成员名不分属性还是方法，方法也落到下面那条"未知属性"兜底，发成
        // `tempVar.方法名()` —— HWND 是 struct 指针，那是**编译错**（实测构建失败 exit 2，
        // 伴 VB4001），不是运行期静默空转。表与两条码头共用（controlZeroArgMethod），
        // 控件类型直接用 With 入口那一帧记着的 ctrlType，不再回头查名字。
        std::string zaFnW = controlZeroArgMethod(info.ctrlType, memLower);
        if (!zaFnW.empty()) {
            // 两形都要照顾：带括号的 `.SetFocus()` 走到这里时 asCallCallee_=true，
            // 直接交付完整调用文本会被调用点再补一对括号 ⇒ `f(hwnd)()`（实测过，非法 C）。
            // 所以照 ClassInstance 那条 Fix 090s 的协议：交付裸函数名 + pendingChainObj_，
            // 由调用点把 this（就是 With 入口那枚 HWND）拼进实参表。
            if (asCallCallee_) {
                pendingChainObj_ = "(void*)" + tempVar;
                lastExpr_ = zaFnW;
            } else {
                lastExpr_ = zaFnW + "(" + tempVar + ")  /* With ctrl .Method */";
            }
            return;
        }
        // 账 #196: With 块里的**一个实参方法** —— `With picA : .TextHeight(Text)`。
        // 同一条 Fix 090s 协议：交裸名 + pendingChainObj_，由调用点把 With 入口那枚 HWND
        // **前置**到实参表前面（`vb6_ControlTextHeight((void*)_vb6_with_0, text)`，见
        // cgen_expr_call_com_bind.inc 的 classMethodObjArg → cgen_expr_call_opt_pad.inc 的拼接）。
        // 只有带括号那一形有实参表，所以这里只看 asCallCallee_；没进这一支的成员继续往下走。
        std::string oaFnW = asCallCallee_ ? controlOneArgMethod(info.ctrlType, memLower)
                                          : std::string();
        if (!oaFnW.empty()) {
            pendingChainObj_ = "(void*)" + tempVar;
            lastExpr_ = oaFnW;
            return;
        }
        // 账 #196 第三条: With 块里那枚控件的 `ScaleX`/`ScaleY`（三个实参）。以前这一形落到下面
        // 那条"未知属性"兜底 ⇒ 发成 `_vb6_with_N.ScaleX(...)` = **编译不过**（#150 同一族，
        // 实测读数 `_vb6_with_2.ScaleX(1440, 1, 3)` + VB4001）。
        // 与零/一实参那两形唯一的差别是: 这一对的换算**不吃接收者句柄**（两个单位都是显式参数），
        // 所以这里刻意**不**交 pendingChainObj_ —— 调用点只在它非空时前置 this，留空正好得到
        // `vb6_ScaleUnitX(1440, 1, 3)` 这个形状（见 cgen_expr_call_opt_pad.inc 的 classMethodObjArg）。
        std::string scFnW = asCallCallee_ ? controlScaleMethod(info.ctrlType, memLower)
                                          : std::string();
        if (!scFnW.empty()) {
            pendingChainObj_.clear();
            lastExpr_ = scFnW;
            return;
        }
        // Fix 263: With 块里的**画布动词** `.Cls`（Form / PictureBox 的清屏）。
        // 出口问 `controlCanvasMethod` —— 名字只许出自 src/common/canvas_drawing.hpp
        // 那张表（哨兵 form_draw_state S9 与 rtl_proto_arity R3/R5 钉着这条；
        // 写进零实参表 `controlZeroArgMethod` 会同时踩 R3 的"行数恰好 23"）。
        // 为什么必须有: 三张方法表都没登记就落下面那条"未知控制属性"兜底，
        // 发 `_vb6_with_N.Cls()` —— HWND 是结构体指针，取成员 = C2039
        // "Cls 不是 HWND__ 的成员"（实测 ComCtlsDemo PPStatusBarPanels.pag:1163
        // `With PictureDraw : .Cls`）。这一形**不吃接收者句柄**吗？
        // 吃 —— 与两条 COM 码头同形（`vb6_ControlCls((void*)hwnd)`）。
        std::string cvFnW263 = (memLower == "cls") ? controlCanvasMethod(info.ctrlType, memLower)
                                                   : std::string();
        if (!cvFnW263.empty()) {
            pendingChainObj_.clear();
            if (asCallCallee_) {
                // 带括号的 `.Cls()`: 交裸名 + pendingChainObj_，由调用点把 With 入口
                // 那枚 HWND 拼进实参表（同上面零实参那条 Fix 090s 协议）。
                pendingChainObj_ = "(void*)" + tempVar;
                lastExpr_ = cvFnW263;
            } else {
                lastExpr_ = cvFnW263 + "((void*)" + tempVar + ")  /* With ctrl .Cls */";
            }
            return;
        }
        // 账 #305 第383刀: With 块里控件的**未知成员**（既不在属性读表、也不在零/一/三参方法表、
        // 又非遗留画布动词）此前发 `tempVar.成员` 裸成员访问。HWND 是 struct 指针、没有成员
        // → `_vb6_with_40.Refresh()` = C2039 "Refresh 不是 HWND__ 的成员"（demo With
        // lstListCheckBox 的 .Refresh, 行 2362）。这跟上面 Unknown-ctrlType 那一格、以及非-With
        // 侧 cgen_expr_member_form_builtin `itCtrl->second != Menu` 分支是同一件事, 权威应当一致:
        // 打 COM 晚绑定标记, 交下一跳发 vb6_ComCall(tempVar, L"成员", …) / vb6_ComGetDispProp。
        // Menu 例外（其成员另有 (hmenu,id) 拼法），维持原 warn+裸成员兜底。
        if (info.ctrlType != FrmControlType::Menu) {
            comObjExpr_ = tempVar;
            comMemberName_ = node.memberName;
            isComMarker_ = true;
            isEarlyBoundCom_ = false;
            earlyBoundSym_ = nullptr;
            pendingChainObj_.clear();
            lastExpr_ = tempVar + "  /* With ctrl .Member (late-bind) */";
            return;
        }
        diag_.warn(DiagnosticID::CodeGenUnsupportedFeature, SourceLocation{},
            std::string("P17.1: Unknown control property '.'") + node.memberName + "' in With block");
        lastExpr_ = tempVar + "." + cIdent(node.memberName);
        return;
    }
    case WithObjKind::WithEventsCtrl: {
        // .Property → vb6_GetControlXxx(ctrlOrigName)
        std::string readFn = getControlPropReadFn(info.ctrlType, node.memberName);
        if (!readFn.empty()) {
            lastExpr_ = readFn + "(" + info.ctrlOrigName + ")  /* With WE ctrl .Property */";
            return;
        }
        lastExpr_ = info.ctrlOrigName + "." + cIdent(node.memberName);
        return;
    }
    case WithObjKind::COMObject: {
        // 账 #305 第二百六十一刀「甲」: With 接收者是宿主伪对象 (With UserControl /
        // With PropertyPage) 时, 体内成员先问那张宿主伪表 —— 表里登记了答案的两档
        // 以前**从没被问到**, 一律打了 COM 标记交给晚绑定, 而晚绑定那一头对宿主句柄
        // 只有「宿主模型认得的成员」才有答。262 刀量到的 25 条宿主缺口
        // (GetProp "Extender" ×18 / Call "ScaleY" ×5 / Call "ScaleX" ×2) 全在这一格。
        // 改道判据与「为什么只接这两档」写在 cgen_util_com.cpp 那两条出口上。
        //   .Extender → (&vb6_UserControl_Extender)：vb6_UC_IsExtender 认的唯一身份,
        //     晚绑定出口据此把成员读写岔进 vb6_UC_ExtenderField 那条 per-instance 通道
        //     ⇒ `With UserControl` 里的 `.Extender.Width` 与 `With UserControl.Extender`
        //     里的 `.Width`、以及写侧 Fix 294 一直在发的那一枚, 从此同一个答复。
        //   .ScaleX/.ScaleY → 裸名 + 清空 this：换算不吃接收者 (与 #196 控件那半同形)。
        // 两形都刻意**不打** marker —— 留着 marker 就是让下一跳去 Invoke 一枚假 IDispatch。
        if (!info.hostPseudoObj.empty() && hostPseudoIsObject(info.hostPseudoObj)) {
            std::string hpObj261, hpCallee261;
            const bool isExt261 =
                hostPseudoExtenderObjExpr(info.hostPseudoObj, node.memberName, hpObj261);
            const bool isScl261 = !isExt261 && asCallCallee_
                && hostPseudoScaleCall(info.hostPseudoObj, node.memberName, hpCallee261);
            if (isExt261 || isScl261) {
                isComMarker_ = false;
                isEarlyBoundCom_ = false;
                earlyBoundSym_ = nullptr;
                comObjExpr_.clear();
                comMemberName_.clear();
                pendingChainObj_.clear();
                lastExpr_ = isExt261 ? hpObj261 : hpCallee261;
                return;
            }
        }
        // 账 #305 第二百九十二刀: `With UserControl` 体内**答得出**的成员按宿主伪表发。
        // 此前只接了 Extender/ScaleX/ScaleY 两档, 其余 (`.Cls` / `.AutoRedraw` …) 全
        // 落 vb6_ComCall/vb6_ComSetProp —— 接收者是 hWnd, 晚绑定必然落空; FrameW 的
        // DrawFrame 因此既清不了屏也开不了 AutoRedraw, 第二页整块白板。
        // 判据 = 那张表 (hostPseudoHasScalarRow / HPF_METHOD), 答不出的成员维持原样。
        if (!info.hostPseudoObj.empty() && hostPseudoIsObject(info.hostPseudoObj)) {
            const HostPseudoRow* hpRow292 = hostPseudoFind(info.hostPseudoObj, node.memberName);
            if (hpRow292) {
                const bool isMethod292 = (hpRow292->flags & (HPF_METHOD | HPF_CHANNEL)) != 0;
                if (isMethod292 && asCallCallee_) {
                    std::string hpChan292;
                    if (hostPseudoChannel(info.hostPseudoObj, node.memberName, hpChan292)) {
                        lastExpr_ = hpChan292;
                    } else {
                        lastExpr_ = "vb6_" + std::string(hpRow292->obj) + "_" + hpRow292->rtl;
                    }
                    isComMarker_ = false;
                    isEarlyBoundCom_ = false;
                    earlyBoundSym_ = nullptr;
                    comObjExpr_.clear();
                    comMemberName_.clear();
                    pendingChainObj_.clear();
                    return;
                }
                if (!isMethod292 && hpRow292->type != Vb6Type::Unknown) {
                    std::string hpRtl292 = hostPseudoRtlSymbol(info.hostPseudoObj, node.memberName);
                    if (!hpRtl292.empty()) {
                        isComMarker_ = false;
                        isEarlyBoundCom_ = false;
                        earlyBoundSym_ = nullptr;
                        comObjExpr_.clear();
                        comMemberName_.clear();
                        pendingChainObj_.clear();
                        lastExpr_ = extenderMemberReadExpr(hpRtl292);
                        return;
                    }
                }
            }
        }

        // 账 #305 第三百六刀: `With New <窗体>` 的接收者是窗体默认实例的 HWND, 不是
        // IDispatch。必须排在通用 COM 标记之前 —— 否则 `.Show` 发成
        // vb6_ComCall(HWND, L"Show", …), 运行期 C3_LATEBIND_MISS (disp=0) 静默, 窗体
        // 不弹 (ComCtlsDemo 三枚按钮实测)。两条出口与外部窗体那条
        // (`Frm.Show` → cgen_expr_member_form_builtin.inc) 同一个拼法:
        //   .Show [modal] → vb6_form_show_<窗体>(NULL)  (欠的那一枚 mode 由形参表的
        //                     唯一作者 formShowForwarderParams 交出：拆包后补/截)
        //   标量属性       → 控件读表 getControlPropReadFn(Form, …)(tempVar)
        if (info.ctrlType == FrmControlType::Form && !info.ctrlOrigName.empty()) {
            if (memLower == "show") {
                // 不可带尾注释: 上层 com_bind 靠 callee 以 ')' 结尾拆包追加 modal。
                lastExpr_ = "vb6_form_show_" + info.ctrlOrigName + "(NULL)";
                return;
            }
            std::string readFnF306 = getControlPropReadFn(FrmControlType::Form, node.memberName);
            if (!readFnF306.empty()) {
                lastExpr_ = readFnF306 + "(" + tempVar + ")  /* With form .Property */";
                return;
            }
        }

        // Fix 161f-extlist: With 目标是 ListView 槽 (形参/局部) —— `.View` / `.hWnd`
        // / `.Sorted` 等标量属性走控件读表, 不让它落 COM 晚绑定
        // (vb6_ComGetStringProp(_vb6_with_N, L"hWnd") = 拿 HWND 当 IDispatch →
        //  hWnd 读回 Empty ⇒ 下游 SendMessage 全打 0; extlist MListViewEx 实测)。
        // 集合成员 (.ListItems/.ColumnHeaders) 不在这张表, 保持 COM 标记链
        // (下游 cgen_expr_call_com_bind.inc 的 listViewHwndExprOf 会认这枚 temp)。
        if (info.ctrlType == FrmControlType::ListView) {
            std::string readFnLv = getControlPropReadFn(FrmControlType::ListView, node.memberName);
            if (!readFnLv.empty()) {
                lastExpr_ = readFnLv + "((void*)" + tempVar + ")  /* With ListView slot .Property */";
                return;
            }
        }
        // 账 #305 第一百九十三刀: With 临时量装的是 legacy 接口视图时 (`viewIface177`
        // 那一档已按名字登记进 knownIfaceVars_), 体内**零参属性读** (`.Has`) 是视图槽的
        // 读, 不是 IDispatch —— 写侧由站F 写读者接住, 带括号的由调用站接住, 缺的正是
        // 这一形 (`With <视图>: x = .成员`)。槽表与名字主人与第一百九十刀同一份。
        if (!asCallCallee_) {
            const std::string ifaceVW193 = slotLegacyIfaceViewName(Symbol::toLower(tempVar));
            if (!ifaceVW193.empty()) {
                const Symbol* ifSym193 = symTab_.lookup(ifaceVW193);
                if (ifSym193 && ifSym193->kind == SymbolKind::Class && ifSym193->isInterface) {
                    const std::string resolved193 = resolveClassMemberCall(ifSym193->name, node.memberName);
                    const std::string want193 = cIdent(node.memberName);
                    for (const LegacyIfaceSlot& s193 : legacyIfaceSlots(ifSym193->name)) {
                        if (s193.field != want193 || !s193.params.empty()) continue;
                        if (resolved193 != "vb6_" + cIdent(ifSym193->name) + "_" + s193.field) break;
                        lastExpr_ = legacyIfaceSlotCallFn(ifSym193->name, s193.field) + "(" + tempVar + ")";
                        isComMarker_ = false;
                        return;
                    }
                }
            }
        }
        // 账 #305 (R4 收口): 同一问的**新式**那一臂 —— 临时量在 knownIvrefVars_ 里时,
        // `.Has` 是薄指针槽读, 不是 IDispatch。只认读档 (裸名 Function / `get_`), 形参
        // 必须为空; 不合就落下面 COM 兜底 (不掩盖)。
        // 左值语境 (suppressVirtDispatch_，见 cgen_setlet_set_prop 置空那站) 不换发:
        // 那里要的是「目标 + COM 标记」，由写读者接手，不是把 getter 当左值。
        if (!asCallCallee_ && !suppressVirtDispatch_) {
            const std::string ifaceIVW = slotIvrefViewName(Symbol::toLower(tempVar));
            if (!ifaceIVW.empty()) {
                const IfaceView* ivW = ivLookupIface(ifaceIVW);
                if (ivW) {
                    const std::string keyW = ivSlotKeyForMember(*ivW, node.memberName);
                    const bool isReadW = !keyW.empty()
                        && (keyW == Symbol::toLower(node.memberName) || keyW.compare(0, 4, "get_") == 0);
                    if (isReadW) {
                        for (const IfaceSlotView& sW : ivW->slots) {
                            if (sW.key != keyW) continue;
                            if (!ivParamDeclsRef(sW.sig).empty()) break;
                            if (ivSlotRetType(sW.sig) == "void") break;
                            lastExpr_ = ivrefVtableCall(ifaceIVW, sW.key, tempVar,
                                                        std::vector<std::string>());
                            isComMarker_ = false;
                            return;
                        }
                    }
                }
            }
        }
        // .Property → 设置COM标记，让下游(IndexOrCallExpr/AssignmentStmt)处理
        // §11.282 (第三百刀): 主体是 Object 槽时接收者先过「已设」闸（Nothing ⇒ 91）。
        comObjExpr_ = info.objSlotSubject
            ? "(void*)vb6_ObjectRequireSet((void*)(" + tempVar + "))" : tempVar;
        comMemberName_ = node.memberName;
        isComMarker_ = true;
        isEarlyBoundCom_ = false;
        earlyBoundSym_ = nullptr;
        lastExpr_ = tempVar + "  /* With COM ." + node.memberName + " */";
        return;
    }
    case WithObjKind::ClassInstance: {
        // .Method/Property → 类方法调用 funcName(tempVar)
        // .DataMember → 尝试查找属性/方法, 找不到则用COM后期绑定
        // Fix 011r-1: 若className已知, 优先用resolveClassMemberCall精确解析该类成员
        // 避免symTab_.lookupModule捡错模块(Pattern A2)
        if (!info.className.empty()) {
            const std::string directFnW = resolveClassMemberCall(info.className, node.memberName);
            // 类虚表 (tB, ai/022 B08e): `With b : b.M() 写成 .M()` 与 `b.M()` 是同一个调用,
            // 接收者就是 With 入口那个类实例 temp (纯读变量名) → 必须按 __cvtbl 派发, 否则
            // `With up As InhBase`（up 持派生实例）会静默绑回基类实现 = B08d 修掉的切片。
            // 属性写方向不改写: 3.4b 不给 Let/Set 建槽 (D33-7), 改派到会拿到 Get 的槽。
            std::string funcName = directFnW;
            if (!directFnW.empty()
                && !suppressVirtDispatch_
                && directFnW.find("_prop_let_") == std::string::npos
                && directFnW.find("_prop_set_") == std::string::npos) {
                const std::string dispatchFnW = virtDispatchCallee(
                    info.className, node.memberName, tempVar, /*mustDispatch=*/true, node.loc);
                if (!dispatchFnW.empty()) funcName = dispatchFnW;
            }
            if (!funcName.empty()) {
                // Fix 044a: When used as standalone expression (!asCallCallee_),
                // pad Optional params (value + _has_ flags). When used as callee
                // in IndexOrCallExpr (asCallCallee_=true), the IndexOrCallExpr
                // will handle padding via Fix 044b.
                if (!asCallCallee_) {
                    std::vector<ParameterInfo> params;
                    bool isBuiltin = false;
                    bool gotParams = false;
                    // b918: Property Get 与 Property Set 同名且 Get 无参
                    // (vkSysTray.ctl `Property Get Icon() As Picture` /
                    //  `Property Set Icon(NewPic As Picture)`) 时，
                    // findClassMemberCallParams 在跨模块符号链上会拿到写方向
                    // (Set) 的形参表，给无参 getter 硬补一枚 `&(void*){0}`：
                    //   vb6_vkSysTray_prop_get_Icon(with) → prop_get_Icon(with, &(void*){0})
                    // 随后 SetStmt 的 Pattern C/D2 把这段文本改写成
                    //   prop_set_Icon(with, &(void*){0}, <Picture>)
                    // 被调方把第 2 实参当 NewPic（= NULL）→ tPic 永远 Nothing，
                    // LAUNCH ME 点“托盘1/托盘2” AddToTray 在 `If tPic Is Nothing`
                    // 处静默退出，托盘图标不出现。读方向必须问读方向主人
                    // findClassMemberGetParams（与 Fix 240b 同一条尺）。
                    if (funcName.find("_prop_get_") != std::string::npos) {
                        gotParams = findClassMemberGetParams(info.className,
                                                             node.memberName, params);
                    } else {
                        gotParams = findClassMemberCallParams(info.className,
                                                              node.memberName,
                                                              params, isBuiltin);
                    }
                    if (gotParams && !params.empty() && !isBuiltin) {
                        std::string argList = tempVar;
                        for (size_t i = 0; i < params.size(); i++) {
                            const auto& param = params[i];
                            argList += ", ";
                            std::string defVal;
                            if (param.hasDefaultValue && !param.defaultValueExpr.empty()) {
                                defVal = param.defaultValueExpr;
                            } else {
                                defVal = defaultValue(param.type);
                            }
                            if (param.isByVal) {
                                argList += defVal;
                            } else {
                                std::string cType = mapType(param.type);
                                if (param.type == Vb6Type::Variant
                                    || param.type == Vb6Type::Empty
                                    || param.type == Vb6Type::Null
                                    || param.type == Vb6Type::Object) {
                                    argList += "&(" + cType + "){0}";
                                } else {
                                    argList += "&(" + cType + "){" + defVal + "}";
                                }
                            }
                        }
                        for (size_t i = 0; i < params.size(); i++) {
                            const auto& param = params[i];
                            if (param.isOptional && !param.isParamArray) {
                                argList += ", 0";
                            }
                        }
                        lastExpr_ = funcName + "(" + argList + ")";
                    } else {
                        lastExpr_ = funcName + "(" + tempVar + ")";
                    }
                } else {
                    // Fix 090s: asCallCallee_ (CallStmt 无括号调用 / IndexOrCallExpr
                    // 带括号调用) — 交付 this 给调用点补全用户实参与 Optional padding
                    // (同 MAE Fix 015/088b 的 pendingChainObj_ 协议). 此前生成
                    // funcName(tempVar) 完整调用文本 → CallStmt bare-call 分支因
                    // callExpr 含 '(' 跳过参数补齐 → With 内无括号调用 .Start
                    // (cHttpServer.Start 声明带 4 个 Optional 参) 只传 this → C2198.
                    pendingChainObj_ = "(void*)" + tempVar;
                    lastExpr_ = funcName;
                }
                return;
            }
            // ucSlider (Proyecto1.vbp): `.pag` 上设计期工程内 UserControl 作 With 目标时,
            // `Width`/`Height`/`Top`/`Left`/`Visible` … 在 VB6 是 **Extender(控件)属性**,
            // 类实例里没有同名字段; 查 form_pseudo 读表并用 .pag 的宿主槽落地
            // (曾发 `_vb6_with->Width` ⇒ C2039 "Width 不是 LabelPlus 的成员")。
            if (!info.designerCtrlName.empty()) {
                std::string readFnPw = getControlPropReadFn(info.ctrlType, node.memberName);
                if (!readFnPw.empty()) {
                    lastExpr_ = readFnPw + "(vb6_hwnd_" + info.designerCtrlName
                              + ")  /* With pag ctrl .Property (Extender) */";
                    return;
                }
            }
            // 未找到方法/属性 → 假设是数据字段: tempVar->member
            // (此时tempVar类型为 vb6_cls_<className>*, ->访问正确编译)
            // 账 #305 §B171 (第六十二刀) → §B172 (第六十三刀): 尾注由唯一出口 classFieldReadExpr
            //   拼 (档位词 + 字段名规范化 Fix 092p 都在那一处), 这一站只递自己的标签 "With class"。
            // 第396格: With 体内 `.F` 的**读**与 `o.F` 同一个口径 —— As New 字段在这里也要惰性
            //   实例化 (VBMAN 宿主的 With 块读数曾经拿到 NULL)。左值方向由 classFieldReadExpr
            //   内部的 memberLvalue_ 让位: `Set .F = x` 的目标期仍发裸字段, 三元不是左值。
            lastExpr_ = classFieldReadExpr(tempVar, info.className, node.memberName,
                                           /*isVoidPtr=*/false, "With class",
                                           /*lazyAsNew=*/true);
            return;
        }

        // className未知 — 使用原symTab查找(可能捡错模块, 但无法避免)
        Symbol* memSym = symTab_.lookupModule(node.memberName);
        if (!memSym) {
            memSym = symTab_.lookup(node.memberName);
        }
        // Fix 218b: 内置函数名**不是** With 接收者的成员。
        // 实测 (江西省医保药品查询系统 frmmedicmanage.frm:607):
        //   With Adodc1.Recordset
        //       If Not .EOF And Not .BOF Then
        // `.BOF` 不是内置名 ⇒ 落到下方 COM marker ⇒ vb6_ComGetIntProp(rs, L"BOF")。
        // 而 `.EOF` 撞上内置函数 eof(filenumber) —— 符号表里它就一条带形参表的
        // Function 符号 ⇒ 这一支把 With 临时变量当实参，发成
        // vb6_frmmedicmanage_EOF(_vb6_with_0) ⇒ LNK2019 (模块里没有这个函数)。
        // VB6 的 `.X` 永远不是“本模块过程 X 带动当前对象”, 所以 builtin 符号一律跳过。
        if (memSym && !memSym->isBuiltin) {
            if (memSym->kind == SymbolKind::PropertyGet || memSym->kind == SymbolKind::PropertyLet
                || memSym->kind == SymbolKind::PropertySet || memSym->kind == SymbolKind::Sub
                || memSym->kind == SymbolKind::Function) {
                std::string memberCName = node.memberName;
                if (memSym->kind == SymbolKind::PropertyGet)
                    memberCName = "prop_get_" + node.memberName;
                else if (memSym->kind == SymbolKind::PropertyLet)
                    memberCName = "prop_let_" + node.memberName;
                else if (memSym->kind == SymbolKind::PropertySet)
                    memberCName = "prop_set_" + node.memberName;
                std::string funcName = cProcName(memberCName, memSym->access,
                    memSym->isExternal ? memSym->sourceModule : "");
                lastExpr_ = funcName + "(" + tempVar + ")";
                return;
            }
            // 变量/常量/枚举成员 → 尝试属性查找
        }
        // Fix 010n/023d: 未知成员 → COM后期绑定. 改为设置 COM marker
        // 让下游 (IndexOrCallExpr / AssignmentStmt / BinaryExpr / 外层
        // MemberAccessExpr) 在 resolveComValue 时根据上下文 unpackType 选择
        // 正确的 vb6_ComGet*Prop / vb6_ComCall 函数.
        // 此前直接 emit `vb6_ComGetStringProp(tempVar, L"Member")` 会让外层
        // MemberAccessExpr 的链式 COM 检测2 (visit(MemberAccessExpr) ~line 1479)
        // 无法识别为 COM 对象表达式 — 因为该检测只匹配 vb6_ComCallObject /
        // ComGetObjectProp / ComCall / ComGetProp, 不匹配 ComGetStringProp,
        // 导致 `.X.Y` 被错生成成 `vb6_ComGetStringProp(obj, L"X").Y` (C2224:
        // .Y of BSTR-结构体类型). 与 WithObjKind::COMObject case (line ~3362)
        // 行为一致 — 走 COM marker 通道让 resolveComValue("Object") 在链式
        // 外层自然展开为 vb6_ComGetObjectProp.
        comObjExpr_ = info.objSlotSubject
            ? "(void*)vb6_ObjectRequireSet((void*)(" + tempVar + "))" : tempVar;
        comMemberName_ = node.memberName;
        isComMarker_ = true;
        isEarlyBoundCom_ = false;
        earlyBoundSym_ = nullptr;
        lastExpr_ = tempVar + "  /* With class ." + node.memberName + " COM dispatch */";
        return;
    }
    case WithObjKind::BuiltinObject: {
        // Fix 010l: .Property on builtin object (Err/App/etc.)
        const std::string& bn = info.ctrlOrigName;  // builtin name (lowercase)
        if (bn == "err") {
            if (memLower == "number")      { lastExpr_ = "vb6_ErrNumber()";      return; }
            if (memLower == "description") { lastExpr_ = "vb6_ErrDescription()"; return; }
            if (memLower == "source")      { lastExpr_ = "vb6_ErrSource()";      return; }
            if (memLower == "lastdllerror") { lastExpr_ = "vb6_ErrLastDllError()";       return; }
            if (memLower == "helpfile")    { lastExpr_ = "vb6_ErrHelpFile()";    return; }
            if (memLower == "helpcontext") { lastExpr_ = "vb6_ErrHelpContext()"; return; }
            if (memLower == "clear")       { lastExpr_ = "vb6_ErrClear()";       return; }
            if (memLower == "raise")       { lastExpr_ = "vb6_ErrRaiseEx";       return; }
        }
        // Fallback: unknown builtin member
        lastExpr_ = "/* With " + bn + "." + node.memberName + " */ 0";
        return;
    }
    case WithObjKind::Unknown:
    default:
        // UDT/fallback: struct.field访问
        // Fix 081j: With块临时变量改为指针，用 -> 访问成员
        // Fix 085: UDT With 块中字段为对象 (Collection/COM/项目类) 时追加标记,
        // 供外层 MemberAccessExpr 消费转 COM/类方法路径.
        // 例: With uCtx: .LocalCertificates.Item(lIdx) → _vb6_with_15->LocalCertificates
        {
            std::string tvLower = Symbol::toLower(tempVar);
            std::string udtCType =
                knownUdtVars_.count(tvLower) ? knownUdtVars_[tvLower] : "";
            // Fix 110t: With 块 UDT 对象的**对象字段** (Collection/COM → void*) 作为
            // 调用 callee 时 (With m_Serie(i) 内 `.CustomColors(j + 1)`), 只追加
            // "/* udt objfield void* */" 注释标记不够 — 外层节点是 IndexOrCallExpr
            // 而非 MemberAccessExpr, 标记无人消费, 直接拼接实参 → 畸形调用
            // `_vb6_with_19->CustomColors((j + 1))` C2064 (ucTreeMaps.c 1864/1911/...).
            // 此处改设 COM marker, 由 IndexOrCallExpr 的后期绑定通道生成
            // vb6_ComCall(field, L"Item", args, argc).
            if (asCallCallee_ && !udtCType.empty()
                && udtFieldObjCType(udtCType, Symbol::toLower(node.memberName)) == "void*") {
                comObjExpr_ = tempVar + "->" + cIdent(node.memberName);
                comMemberName_ = node.memberName;
                isComMarker_ = true;
                isEarlyBoundCom_ = false;
                earlyBoundSym_ = nullptr;
                lastExpr_ = comObjExpr_;
                return;
            }
            lastExpr_ = appendUdtObjFieldMarker(tempVar, udtCType, node.memberName, "->");
        }
        return;
    }
}

} // namespace vb6c3
