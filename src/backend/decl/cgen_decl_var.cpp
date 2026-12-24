#include "backend/cgen.hpp"
#include <algorithm>
#include <cctype>
#include <iostream>
#include <functional>

namespace vb6c3 {

// --- cgen_decl_var.cpp: 变量声明生成（VariableDecl，含模块级 / 类成员 / 局部） ---

// Forward declaration from cgen_base.cpp
 FrmControlType controlTypeFromName(const std::string& name);


void CCodeGen::visit(VariableDecl& node) {
    std::string cName = cIdent(node.name);

    // P8.1: 模块级数组声明 (支持多维)
    if (!node.dimensions.empty()) {
        Vb6Type elemType = resolveArrayElemType(node.asType.get());
        std::string saElemType = mapSaElemType(elemType);
        // §11.232 (第二百五十刀): 模块级定长串数组 (`Private ga(1 To 2) As String * 4`)。
        // 元素宽 N 的表达式在**声明处**求一次 (与模块级定长串标量同一口径), 创建口用
        // *_FixedStr 逐格铺 N 个 NUL; 同时登记到 fixedStrArrayElemLen_ (过程入口随
        // moduleFixedStrArrayElemLen_ 恢复)。
        std::string fsFillLen;
        if (!trackOnly_ && node.asType && node.asType->kind == ASTNodeKind::FixedStringTypeRef) {
            emitExpr(*static_cast<FixedStringTypeRef&>(*node.asType).length);
            fsFillLen = lastExpr_;
        }
        // A UDT element must be allocated with its real element size.
        // resolveArrayElemType folds an unknown type name to Variant, so the old
        // `vb6_SafeArrayCreate1D(vb6_sa_variant, ...)` handed out 16-byte slots
        // while every accessor stepped by sizeof(UDT) -- a heap overflow. VBWolf
        // `Private Hdr(0 To NUM_BUFS-1) As WAVEHDR` gave waveOutPrepareHeader a
        // 64-byte block for 4 headers of 32 bytes each; the 0xC0000005 that came
        // out of the corrupted heap was the first symptom.
        std::string udtCType = resolveArrayUdtElemCType(node.asType.get());
        int dimCount = (int)node.dimensions.size();
        std::string cType = (dimCount > 1) ? "vb6_SafeArrayND*" : "vb6_SafeArray1D*";

        // 前向声明 -> .h
        if (!trackOnly_) {
        if (isPublicModuleDecl(node)) {
            h_.emitLine("extern " + cType + " " + cName + ";");
        }

        if (dimCount == 1) {
            // 一维数组
            auto& dim = node.dimensions[0];
            std::string lBound = "0";
            std::string uBound = "0";
            if (dim.lower) { emitExpr(*dim.lower); lBound = std::move(lastExpr_); }
            if (dim.upper) { emitExpr(*dim.upper); uBound = std::move(lastExpr_); }
            std::string initCode = udtCType.empty()
                ? (!fsFillLen.empty()
                    ? ("vb6_SafeArrayCreate1D_FixedStr(" + lBound + ", " + uBound + ", " + fsFillLen + ")")
                    : ("vb6_SafeArrayCreate1D(" + saElemType + ", " + lBound + ", " + uBound + ")"))
                : ("vb6_SafeArrayReDim1D_Udt((int32_t)sizeof(" + udtCType + "), " + lBound + ", " + uBound + ")");
            // Fix 054: C语言文件作用域变量必须用常量表达式初始化 (C2099)
            // 改为先声明为NULL, 再在模块初始化函数中赋值
            if (isPublicModuleDecl(node)) {
                c_.emitLine(cType + " " + cName + " = NULL;");
                moduleInitStmts_.push_back(cName + " = " + initCode + ";");
            } else {
                emitShadowMacroIfAny(node);  // 富贵竹 FIX-004: 影子名宏先于定义
                c_.emitLine("static " + cType + " " + cName + " = NULL;");
                moduleInitStmts_.push_back(cName + " = " + initCode + ";");
            }
        } else {
            // 多维数组: 使用ND运行时
            std::string boundsVar = "_bounds_" + cName;
            c_.emitLine("vb6_SafeArrayBound " + boundsVar + "[] = {");
            c_.indent();
            for (int d = 0; d < dimCount; d++) {
                auto& dim = node.dimensions[d];
                std::string lb = "0", ub = "0";
                if (dim.lower) { emitExpr(*dim.lower); lb = std::move(lastExpr_); }
                if (dim.upper) { emitExpr(*dim.upper); ub = std::move(lastExpr_); }
                std::string trailing = (d < dimCount - 1) ? "," : "";
                // vb6_SafeArrayBound = {lLbound, cElements}
                // cElements = uBound - lBound + 1 (VB6 "0 To 3" has 4 elements)
                c_.emitLine("{" + lb + ", (" + ub + " - " + lb + " + 1)}" + trailing);
            }
            c_.dedent();
            c_.emitLine("};");
            std::string initCode = udtCType.empty()
                ? (!fsFillLen.empty()
                    ? ("vb6_SafeArrayCreateND_FixedStr(" + std::to_string(dimCount) + ", " + boundsVar + ", " + fsFillLen + ")")
                    : ("vb6_SafeArrayCreateND(" + saElemType + ", " + std::to_string(dimCount) + ", " + boundsVar + ")"))
                : ("vb6_SafeArrayReDimND_Udt((int32_t)sizeof(" + udtCType + "), " + std::to_string(dimCount) + ", " + boundsVar + ")");
            // Fix 054: C语言文件作用域变量必须用常量表达式初始化 (C2099)
            if (isPublicModuleDecl(node)) {
                c_.emitLine(cType + " " + cName + " = NULL;");
                moduleInitStmts_.push_back(cName + " = " + initCode + ";");
            } else {
                emitShadowMacroIfAny(node);  // 富贵竹 FIX-004: 影子名宏先于定义
                c_.emitLine("static " + cType + " " + cName + " = NULL;");
                moduleInitStmts_.push_back(cName + " = " + initCode + ";");
            }
        }
        } // end if (!trackOnly_)

        // 注册到已知数组集合
        std::string lower = node.name;
        std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
        knownArrays_.insert(lower);
        arrayElemTypes_[lower] = elemType;
        arrayDimCounts_[lower] = dimCount;
        if (!fsFillLen.empty()) fixedStrArrayElemLen_[lower] = fsFillLen;  // §11.232
        if (!fsFillLen.empty()) moduleFixedStrArrayElemLen_[lower] = fsFillLen;  // §11.232: 跨过程恢复用
        // Fix 062: Byte 数组变量注册
        if (elemType == Vb6Type::Byte) knownByteArrayVars_.insert(lower);
        // Fix 055: 注册UDT数组元素C类型
        if (!udtCType.empty()) arrayUdtElemTypes_[lower] = udtCType;
        // Fix 192: 注册类数组元素类名 (`Dim s(1) As ShapeAct` — 静态数组同样踩 C2224,
        // 不是只有 ReDim 的形状坏)。没有它, s(0).Move 的接收者推断不出类。
        {
            std::string cls = resolveArrayClassElemType(node.asType.get());
            if (!cls.empty()) arrayClassElemTypes_[lower] = cls;
            if (const Symbol* comElem = resolveArrayComElemType(node.asType.get()))
                arrayComElemTypes_[lower] = comElem;
        }
        if (!trackOnly_) knownLocalVars_.insert(lower);
        return;
    }

    // P8.1: 动态数组声明: Dim arr() As Long -> 默认1D
    if (node.isDynamicArray) {
        Vb6Type elemType = resolveArrayElemType(node.asType.get());
        std::string cType = "vb6_SafeArray1D*";

        if (!trackOnly_) {
        if (isPublicModuleDecl(node)) {
            h_.emitLine("extern " + cType + " " + cName + ";");
            c_.emitLine(cType + " " + cName + " = NULL;");
        } else {
            emitShadowMacroIfAny(node);  // 富贵竹 FIX-004: 影子名宏先于定义
            c_.emitLine("static " + cType + " " + cName + " = NULL;");
        }
        // Fix 092w: Dim arr() As Byte = <初始化表达式> (twinbasic 兼容) — 文件作用域
        // 必须用常量初始化 (C2099), 故声明为 NULL, 初始化表达式放到模块初始化函数中,
        // 与 Fix 054 静态数组的 moduleInitStmts_ 模式一致.
        if (node.initializer && elemType == Vb6Type::Byte) {
            emitExpr(*node.initializer);
            moduleInitStmts_.push_back(cName + " = " + rewriteByteArrayValue(lastExpr_) + ";");
        }
        } // end if (!trackOnly_)

        // 注册到已知数组集合
        std::string lower = node.name;
        std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
        knownArrays_.insert(lower);
        arrayElemTypes_[lower] = elemType;
        arrayDimCounts_[lower] = 1;  // 动态数组默认1D
        // Fix 062: Byte 数组变量注册
        if (elemType == Vb6Type::Byte) knownByteArrayVars_.insert(lower);
        // Fix 055: 注册UDT数组元素C类型
        {
            std::string dynUdtCType = resolveArrayUdtElemCType(node.asType.get());
            if (!dynUdtCType.empty()) arrayUdtElemTypes_[lower] = dynUdtCType;
        }
        // Fix 192: 同上, 动态数组 `Dim a() As ShapeAct`
        {
            std::string cls = resolveArrayClassElemType(node.asType.get());
            if (!cls.empty()) arrayClassElemTypes_[lower] = cls;
            if (const Symbol* comElem = resolveArrayComElemType(node.asType.get()))
                arrayComElemTypes_[lower] = comElem;
        }
        if (!trackOnly_) knownLocalVars_.insert(lower);
        return;
    }

    std::string cType = mapTypeRef(node.asType.get());

    // 检查是否是类类型变量 → 注册到 knownClassVars_
    if (node.asType && node.asType->kind == ASTNodeKind::SimpleTypeRef) {
        auto& simple = static_cast<SimpleTypeRef&>(*node.asType);
        auto* clsSym = lookupTypeQualified(simple.name);
        if (clsSym && clsSym->kind == SymbolKind::Class) {
            std::string lower = node.name;
            std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
            // tB Interface 契约 (B04): 新式接口变量 -> knownIvrefVars_
            if (!ivrefCType(simple.name).empty()) {
                knownIvrefVars_[lower] = simple.name;
            } else if (clsSym->isInterface) {
                // P6.4: 接口类 → 注册到 knownIfaceVars_ (而非 knownClassVars_)
                knownIfaceVars_[lower] = clsSym->name;
            } else {
                // Fix 010r-10: map赋值, 存储类名以便方法分发时查找
                knownClassVars_[lower] = clsSym->name;
                moduleClassVars_[lower] = clsSym->name;
                // P14.3.1: Dim As New自动实例化 (模块级)
                if (node.isNew) {
                    knownNewVars_[lower] = cIdent(clsSym->name);  // Fix 090v reg
                    moduleNewVars_[lower] = cIdent(clsSym->name);  // Fix 090v
                }
            }
            // P6.5: WithEvents变量 → 注册到 knownWithEventsVars_
            if (node.isWithEvents) {
                knownWithEventsVars_[lower] = clsSym->name;
            }
        }
        // As New 内建宿主类 Collection: 无 Class 符号, 但需按 VB6 语义惰性实例化
        // (否则 colTooltips 恒为 NULL, On Error Resume Next + Err 的
        //  "集合项是否存在" 判断全部走错分支)。
        if (node.isNew) {
            std::string tn = simple.name;
            std::transform(tn.begin(), tn.end(), tn.begin(), ::tolower);
            if (tn == "collection") {
                std::string lower = node.name;
                std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
                knownNewVars_[lower] = "Collection";
                moduleNewVars_[lower] = "Collection";
            } else {
                // C30-10 第三十刀: 模块/类级的 `Dim x As New <外部 ProgID>`
                // （如 `Public g As New VBScript.RegExp`）—— 与局部那一支同口径：
                // 带点的未解析名字按 VB6 `New <ProgID>` 登记，守卫处发 vb6_NewObject。
                bool resolved30 = (clsSym && (clsSym->kind == SymbolKind::Class ||
                                              clsSym->kind == SymbolKind::ComClass ||
                                              clsSym->kind == SymbolKind::ComInterface));
                if (!resolved30 && simple.name.find('.') != std::string::npos) {
                    std::string lower = node.name;
                    std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
                    knownNewVars_[lower] = simple.name;
                    moduleNewVars_[lower] = simple.name;
                    knownNewProgIdVars_[lower] = simple.name;
                    moduleNewProgIdVars_[lower] = simple.name;
                }
            }
        }
    }

    // 检查是否是UDT类型变量 → 注册到 knownUdtVars_
    if (node.asType && node.asType->kind == ASTNodeKind::SimpleTypeRef) {
        auto& simpleUdt = static_cast<SimpleTypeRef&>(*node.asType);
        auto* udtSymDecl = lookupDotted(simpleUdt.name);
        if (udtSymDecl && udtSymDecl->kind == SymbolKind::UserDefinedType) {
            std::string udtLower = node.name;
            std::transform(udtLower.begin(), udtLower.end(), udtLower.begin(), ::tolower);
            knownUdtVars_[udtLower] = "vb6_type_" + cIdent(udtSymDecl->name);
            // Fix 233: 与 UDT 互斥的那几张表全程不清空 (全后端无一处 .clear()), 同名
            // 条目会从别的模块/过程泄漏过来。变量名复用极常见 —— 实测 ComCtlsDemo
            // ToolBar.ctl 里 `NewButton` 既是 `Friend Sub FButtonsAdd(ByVal NewButton
            // As TbrButton)` 的类形参, 又是 `Friend Property Let FButtonStyle` 里的
            // `Dim NewButton As ShadowButtonStruct`。残留的
            // knownClassVars_["newbutton"]="TbrButton" 让 `With NewButton` (cgen_with
            // 的类分支排在 UDT 分支之前) 被当类实例, `.TBB / .fsState / .fsStyle`
            // 全走类成员分发 ⇒ C2039×33 + C2440(vb6_type_ShadowButtonStruct →
            // vb6_cls_CheckBoxW*)。局部 Dim 是**本过程**的作用域事实, 故照
            // cgen_decl_func.cpp 的 UDT 形参守卫同一口径, 把互斥条目一并擦掉。
            knownClassVars_.erase(udtLower);
            knownTypedComVars_.erase(udtLower);
            knownIfaceVars_.erase(udtLower);
            knownIvrefVars_.erase(udtLower);
            knownObjectVars_.erase(udtLower);
            knownVariantVars_.erase(udtLower);
        }
    }

    // 检查是否是定长字符串变量 → 注册到 knownFixedStringLen_
    if (node.asType && node.asType->kind == ASTNodeKind::FixedStringTypeRef) {
        auto& fs = static_cast<FixedStringTypeRef&>(*node.asType);
        std::string fsLower = node.name;
        std::transform(fsLower.begin(), fsLower.end(), fsLower.begin(), ::tolower);
        // 评估长度表达式(必须是编译期常量)
        emitExpr(*fs.length);
        knownFixedStringLen_[fsLower] = lastExpr_;
    }

    // vbeclipse: 声明类型名是**工程类**但被本模块同名成员遮蔽时的补注册.
    //
    // 上面那段 Class 分支用 lookupModuleDotted(simple.name) 判工程类, 而每模块一张
    // SymbolTable —— 同名成员会遮蔽跨模块类名. vbeclipse 实测两种形态:
    //   ucSplitBar.ctl `Private WithEvents SplitBar As SplitBar`
    //     → 类型名被字段自身 (SymbolKind::Variable) 占位;
    //   ucCaption.ctl `Private WithEvents m_PopupMenu As PopupMenu`
    //     → 类型名被同名 Sub 占位 (SymbolKind::Sub).
    // Class 分支判不中 → mapTypeRef 回落 void* → 下面注册进 knownObjectVars_ →
    // `With SplitBar` 走 COM 后期绑定, .SplitterMouseDown 的 RECT 结构体实参被
    // vb6_ComPackInt 打包 (C2440), 运行期还会拿 C 结构体当 IDispatch 解 vtable.
    // 工程级类名表不受遮蔽, 是这类判定的唯一正确来源 (与 driver 侧
    // projectClassNames 同源, 见 setProjectClassNames 注释).
    if (node.asType && node.asType->kind == ASTNodeKind::SimpleTypeRef && cType == "void*") {
        auto& shadowed = static_cast<SimpleTypeRef&>(*node.asType);
        std::string projCls = projectClassNameOf(shadowed.name);
        // 第403格: 限定名 (`Scripting.Dictionary`) 即使塌成 void* 也不能被同名工程类
        // 抢回 —— 它指的是类型库对象, 登记的应是 typed COM 档, 不是 vb6_cls_ 工厂。
        if (shadowed.name.find('.') != std::string::npos) projCls.clear();
        if (!projCls.empty() &&
            knownClassVars_.find(Symbol::toLower(node.name)) == knownClassVars_.end() &&
            knownIfaceVars_.find(Symbol::toLower(node.name)) == knownIfaceVars_.end()) {
            std::string lower = node.name;
            std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
            knownClassVars_[lower] = projCls;
            moduleClassVars_[lower] = projCls;
            knownObjectVars_.erase(lower);
            // Fix 运行期第二十六层同批: 同名 `Dim Item As Variant` (TvwNodes.cls:53)
            // 把 "item" 登记进 knownVariantVars_, 同模块 :132 `Dim Item As TvwNode`
            // 遮蔽它时, 不擦掉 ⇒ ObjPtr(Item) 的 void* 形参分支误套
            // vb6_VariantToObjectVal(Item) (按值收 vb6_VARIANT) → C2440.
            knownVariantVars_.erase(lower);
            if (node.isWithEvents) knownWithEventsVars_[lower] = projCls;
            if (node.isNew) {
                knownNewVars_[lower] = cIdent(projCls);
                moduleNewVars_[lower] = cIdent(projCls);
            }
        }
    }

    // 检查是否是Object类型变量 → 注册到 knownObjectVars_ (COM后期绑定)
    if (cType == "void*") {  // Object类型映射为void*
        std::string lower = node.name;
        std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
        // 账 #305 第三百三十一刀: As <工程窗体类型> 的变量 (Public fMainForm As frmMain)
        // —— 窗体模块不注册 Class 符号, mapTypeRef 坍成 void* 后此前落进
        // knownObjectVars_, 成员访问发 vb6_ComCall(void* 全局, L"Show") —— 对窗体
        // HWND 派发运行期落空 (Show 没人接, GUISample 主窗体黑屏)。登记进
        // knownFormTypeVars_ 后成员访问/裸值改道 form_builtin 外部窗体支
        // (vb6_form_show_<F> / vb6_form_hwnd_<F>)。
        if (node.asType && node.asType->kind == ASTNodeKind::SimpleTypeRef) {
            std::string ftvName = static_cast<SimpleTypeRef&>(*node.asType).name;
            std::string ftvLower = Symbol::toLower(ftvName);
            if (knownFormModuleNames_.count(ftvLower)) {
                knownFormTypeVars_[lower] = ftvName;
                if (node.isWithEvents) knownWithEventsFormVars_[lower] = ftvName;
            }
        }
        // 项目类实例 (Dim b As Button / Dim WithEvents b As Button) 的 C 类型同样是 void*,
        // 但它并非 COM 后期绑定对象, 方法调用必须走直接分发 (vb6_Button_DoClick(...)).
        // 若误注册进 knownObjectVars_, cgen_expr 的"优先级1"会把它当 IDispatch 处理,
        // 生成 vb6_ComCall(b, L"DoClick", ...) → 对纯 C 结构体解引用 vtable → 运行期 0xC0000005.
        if (knownClassVars_.find(lower) == knownClassVars_.end() &&
            knownIfaceVars_.find(lower) == knownIfaceVars_.end()) {
            knownObjectVars_.insert(lower);
        }
        // Fix 运行期第二十六层同批: 局部 `Dim X As Control/Object` 遮蔽同名
        // `Property Get X() As Variant` 时, 属性那一档的返回类型 Variant 已把
        // "x" 登记进 knownVariantVars_ (cgen_decl_proc.cpp:343). 不擦掉 ⇒ 后续
        // CallByName(X, ...) / ObjPtr(X) 的 void* 形参分支按"实参是 Variant"
        // 套 vb6_VariantToObjectVal(X) (按值收 16B vb6_VARIANT) → C2440.
        // (ComCtlsDemo Builds/UpDown/UpDown.ctl:803 `Dim BuddyControl As Control`
        // 遮蔽 :719 `Property Get BuddyControl() As Variant`; 同理
        // TvwNodes.cls:132 `Dim Item As TvwNode` 遮蔽 :53 `Dim Item As Variant`.)
        knownVariantVars_.erase(lower);
    }

    // Fix 082: COM interface pointer types (vb6_ComIface_*) are pointer-sized on x64
    if (cType.find("vb6_ComIface_") != std::string::npos) {
        std::string lower = node.name;
        std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
        knownLongPtrVars_.insert(lower);
    }

    // P6.3: 检查是否是前期绑定COM变量 → 注册到 knownTypedComVars_
    if (node.asType && node.asType->kind == ASTNodeKind::SimpleTypeRef) {
        auto& simple = static_cast<SimpleTypeRef&>(*node.asType);
        auto* comSym = lookupTypeQualified(simple.name);
        if (comSym && (comSym->kind == SymbolKind::ComClass || comSym->kind == SymbolKind::ComInterface)) {
            std::string lower = node.name;
            std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
            // Fix <vbeclipse>-2: 本工程有同名类模块 ⇒ 该类型名指工程类, 走**原生**
            // (VB6: 工程内定义优先于引用库). 类型库自动加载把 Shell32 的 coclass
            // Folder / ScrRun 的 Dictionary 注进每个模块, 且 isExternal=false ——
            // 若登记进 knownTypedComVars_ 就会把原生 vb6_cls_<Name>* 当 IDispatch
            // 解 vtable (ucPerspective CreateFolder 的 `With Folder.Views` → 0xC0000005).
            // 第403格: 显式限定名 (`Scripting.Dictionary`) 已经由 lookupTypeQualified
            // 解析到外部 ComClass, 不能再被 projectClassNameOf 的短名折返抢回工程类,
            // 否则 As New 守卫发 vb6_cls_Dictionary_New() (非 IDispatch) -> 运行期
            // "notdispatchable" / 0xC0000005。裸名仍保持工程类优先。
            const std::string projClsVar = (simple.name.find('.') == std::string::npos)
                ? projectClassNameOf(simple.name) : std::string();
            if (!projClsVar.empty()) {
                knownClassVars_[lower] = projClsVar;
                moduleClassVars_[lower] = projClsVar;
                knownObjectVars_.erase(lower);
                if (node.isNew) {
                    knownNewVars_[lower] = cIdent(projClsVar);   // Dim As New 工程类
                    moduleNewVars_[lower] = cIdent(projClsVar);
                }
                if (node.isWithEvents) knownWithEventsVars_[lower] = projClsVar;
            } else {
            knownTypedComVars_[lower] = comSym;
            knownTypedComVarCType_[lower] = cType;  // Fix 090v-com: 供 As New 守卫转型
            knownObjectVars_.erase(lower);  // 优先前期绑定
            // Dim As New ComClass 自动实例化 (P14.3.1扩展)
            if (node.isNew && comSym->kind == SymbolKind::ComClass) {
                knownNewVars_[lower] = cIdent(comSym->name);  // Fix 090v reg2
                moduleNewVars_[lower] = cIdent(comSym->name);  // Fix 090v
                // 第403格: 限定名 (`As New Scripting.Dictionary`) —— comNewObjectExpr
                // 会按裸类名折回工程类; 这里改登真实 ProgID, 守卫先查 ProgID 档,
                // 直接 vb6_NewObject("Scripting.Dictionary")。
                if (simple.name.find('.') != std::string::npos) {
                    const std::string pid = comSym->comProgId.empty() ? simple.name : comSym->comProgId;
                    knownNewProgIdVars_[lower] = pid;
                    moduleNewProgIdVars_[lower] = pid;
                }
                // Fix 218c-decl-new (江西省医保药品查询系统 实测登录不了): 模块级
                // `Public conn As New ADODB.Connection` 的惰性实例化守卫只在
                // **使用点**发 (cgen_expr_ident_symbol.inc:217), 而声明模块里根本
                // 没人用 conn —— 用它在 frmlogin.frm, 那里的 cgen 是另一个
                // CCodeGen 实例, 不认识 Module1 的 knownNewVars_.
                // 结果: conn 恒 NULL ⇒ frmlogin 的 conn.Open / rs.Open 全在空对象上
                // 调 COM ⇒ 登录永远失败 (VB6 里正常)。
                // 修法: 在**声明模块的模块初始化函数**里建好 (vb6_mod_<X>_init 由
                // 入口点对所有模块逐个调用), 各模块的使用点就能直接拿到活对象。
                // 语义代价: VB6 是首次使用时创建, 这里是进程启动后即创建 —— 对
                // `As New` + 立即使用的写法等价。
                {
                    // void* → 具体接口指针在 C 里是隐式转换, 不需要转型。
                    // C30-9: 建对象表达式交 comNewObjectExpr 三档分流 —— 带 coclass CLSID 的
                    // 走 vb6_NewObjectClsid（本机 32 位视图里 ADODB 的 ProgID 没注册，
                    // 按 ProgID 查会 340「没有注册类」，conn 恒 NULL ⇒ 登录必失败）。
                    //
                    // 第383格 (VBMAN ActiveX DLL): **类模块**的字段不进模块初始化函数。
                    // 那一函数没有 `me`，而类字段的 C 名是 `me->Inst` 以外的**裸名**根本
                    // 不存在 ⇒ C2065「Inst: 未声明的标识符」（cToolsFso 223 / cToolsStream 378
                    // / cAesCBC 90 / cJson 618 / cDataBase 3205 实测五处，全是
                    // `Private Inst As New FileSystemObject` 这一形）。
                    // 类字段的惰性实例化另有主人：使用点 cgen_expr_ident_symbol.inc 的
                    // knownNewVars_ 守卫会发 `if (!me->Inst) me->Inst = …`，与 Dim As New
                    // 的 VB6 语义（首次使用才建）反而更贴近。
                    // 模块（.bas）那一档维持原样：Fix 218c 的理由只对跨模块 Public 变量成立。
                    if (!isClassModule_) {
                        moduleInitStmts_.push_back("if (!" + cName + ") " + cName
                            + " = " + comNewObjectExpr(comSym) + ";  /* As New 模块级实例化 */");
                    }
                }
            }
            // P13.23: ComClass WithEvents -> knownWithEventsVars_
            if (node.isWithEvents && comSym->kind == SymbolKind::ComClass && comSym->comHasSourceIface) {
                knownWithEventsVars_[lower] = comSym->name;
            }
            }
        }
    }

        // P16: WithEvents控件类型检测 → 注册到 knownWithEventsCtrlVars_
    // Dim WithEvents cmd As CommandButton → knownWithEventsCtrlVars_["cmd"] = CommandButton
    if (node.isWithEvents && node.asType && node.asType->kind == ASTNodeKind::SimpleTypeRef) {
        auto& simple16 = static_cast<SimpleTypeRef&>(*node.asType);
        FrmControlType ctrlType = controlTypeFromName(simple16.name);
        if (ctrlType != FrmControlType::Unknown) {
            std::string lower16 = node.name;
            std::transform(lower16.begin(), lower16.end(), lower16.begin(), ::tolower);
            knownWithEventsCtrlVars_[lower16] = ctrlType;
            // 账 #305 第377刀: 类模块 (UserControl/Class/Form-as-class) 里 Dim WithEvents x As <控件>
            // 是**实例字段** (结构成员 `void* x;`), 方法体内消费必须写 `me->x`; 而 prop get/set /
            // With / 成员读写这 9 个消费者都从本 map 取 weVarName。旧存裸名 cName ⇒ 类模块里发成
            // vb6_SetControlText(cmbX,...) → C2065 (CheckBoxCombo demo: Dim WithEvents cmbComboCheckBox
            // As ComboBox, Set=Controls.Add(...), cmbComboCheckBox.Text=... 共 55 处)。字段**声明**
            // 走独立的 cName (不经本 map), 故这里只改消费名、不会污染 `void* x;` 声明。Form/模块级
            // 全局 WithEvents 控件变量 (非类字段) 仍裸名正确 ⇒ 仅 isClassModule_ 时加 me->。
            knownWithEventsCtrlOrigNames_[lower16] = isClassModule_ ? ("me->" + cName) : cName;  // 消费名(类字段限定 me->)
            if (isClassModule_) {
                // 账 #305 第378刀 (A): 类模块 `Dim WithEvents x As <标准控件>` 若经 Controls.Add
                // 绑定，其 C 侧值是 IDispatch 对象 (非 HWND)。成员 get/set/方法/Set 必须走泛型
                // COM 分派 (vb6_ComSetProp/GetIntProp/GetObjectProp/CallObject)。这里不强制 HWND、
                // 不擦 knownObjectVars_ (保留 void* 分支已登记的后期绑定档)，仅登记对象门；各成员
                // handler 见 witheventsCtrlObjVars_ 命中即改发 COM。Form 级 `Set x = <设计控件>` 是
                // 真句柄 → 走下方 else 的句柄访问器，setobj/test_form 发码零变化、无回归。
                witheventsCtrlObjVars_.insert(lower16);
            } else {
                cType = "HWND";  // 控件WithEvents变量存储HWND
                knownObjectVars_.erase(lower16);  // 移除可能的void*标记
                knownVariantVars_.erase(lower16);  // 移除可能的Variant标记
            }
        } else {
            // Fix 178: 非标准控件的 WithEvents 变量若解析为工程类 (如 cHttpServer 的
            // Private WithEvents m_oServer As cTlsReMaster), 必须保持 knownClassVars_
            // 早绑定路径, 不能按 Fix 056a 强转 void* + knownObjectVars_ — 否则
            // With m_oServer 在 cgen_with 的检测序 (knownObjectVars_ 先于
            // knownClassVars_) 中被判 COMObject, 块内 .Protocol = 0 / .Bind 生成
            // vb6_ComSetProp/vb6_ComCall(裸结构体, ...) → vb6_getDispid 把
            // __comObj 首字段当 vtable 解引用 → 运行期 0xC0000005
            // (VBMAN_DEMO Form_Load → cHttpServer.Start, 2026-09-21 CI 实证)。
            // 工程类实例不是 COM 对象; 未解析类型 (VBControlExtender 等) 不受影响。
            // 守卫条件与上方 void* 分支 (knownClassVars_/knownIfaceVars_ 排除) 对齐。
            bool weProjectClass = false;
            if (node.asType->kind == ASTNodeKind::SimpleTypeRef) {
                auto* weClsSym = lookupModuleDotted(simple16.name);
                if (weClsSym && weClsSym->kind == SymbolKind::Class
                    && !weClsSym->isInterface) {
                    weProjectClass = true;
                }
            }
            if (!weProjectClass) {
                // Fix 056a: 非标准控件的WithEvents变量(如VBControlExtender)当作COM对象
                // cType可能是int32_t(mapTypeRef默认值), 必须改为void*
                std::string lower16 = node.name;
                std::transform(lower16.begin(), lower16.end(), lower16.begin(), ::tolower);
                if (cType != "void*") {
                    cType = "void*";
                    knownObjectVars_.insert(lower16);
                    knownVariantVars_.erase(lower16);
                    knownLongVars_.erase(lower16);
                }
            }
        }
    }
// 记录变量类型集合 (用于Debug.Print和COM解封类型推断)
    if (cType == "float") {
        std::string lower = node.name;
        std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
        knownSingleVars_.insert(lower); knownDoubleVars_.insert(lower);   // Fix 117c: VT_R4
    } else if (cType == "double") {
        std::string lower = node.name;
        std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
        knownDoubleVars_.insert(lower);
        // Fix 175: 模块级 `Private d As Date` 与 Double 同型, 需另登记才能被
        // inferExprType 认成 Date (口径同 cgen_localdecl.cpp 的 Dim 分支)。
        if (resolveArrayElemType(node.asType.get()) == Vb6Type::Date)
            knownDateVars_.insert(lower);
        // §11.158 第一百七十五刀: 模块级 `Private c As Currency` 同 double 型, 另登记。
        if (resolveArrayElemType(node.asType.get()) == Vb6Type::Currency)
            knownCurrencyVars_.insert(lower);
    } else if (cType == "BSTR") {
        std::string lower = node.name;
        std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
        knownBstrVars_.insert(lower);
    } else if (cType == "uint8_t") {
        // ai/009 §5.10: 模块级 Byte 走独立集合 (口径同 cgen_localdecl.cpp 的 Dim 分支)
        std::string lower = node.name;
        std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
        knownByteVars_.insert(lower);
    } else if (cType == "int32_t" || cType == "int16_t" || cType == "VBABOOL") {
        std::string lower = node.name;
        std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
        knownLongVars_.insert(lower);
        // ai/022 W1: 模块级 As Boolean 同型, 需另登记 (口径同上处 Dim 分支)
        if (resolveArrayElemType(node.asType.get()) == Vb6Type::Boolean)
            knownBoolVars_.insert(lower);
        // ai/009 5.10: 模块级 As Integer 同型, 收窄检查需分出 16 位范围
        if (resolveArrayElemType(node.asType.get()) == Vb6Type::Integer)
            knownIntVars_.insert(lower);
    } else if (cType == "vb6_VARIANT") {
        // P8.4: 记录Variant类型局部变量
        std::string lower = node.name;
        std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
        knownVariantVars_.insert(lower);
        // Fix 091m: 模块级 (过程外) Variant 变量额外登记, 供过程体内回灌.
        // 类模块/窗体的成员变量不属此列 (方法体内须写 me->name, 回灌裸名会 C2065).
        if (currentProc_ == nullptr) {
            if (isClassModule_) {
                // Fix 091p: 类模块/窗体字段单独登记 — 供 me->field 形态判定
                // (cWinsock.m_vUserData As Variant: Set m_vUserData = Value 需
                // 走 Variant 容器分支, 而非 ToObjectVal 提取).
                classVariantFields_.insert(lower);
            } else {
                moduleVariantVars_.insert(lower);
            }
        }
    }

    // Fix 010: 类模块tracking-only模式, 跳过变量声明生成(已在结构体中)
    if (trackOnly_) return;

    // Fix 010o: 注册局部变量到 knownLocalVars_ (非trackOnly模式 = 过程内局部Dim)
    {
        std::string lower = node.name;
        std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
        knownLocalVars_.insert(lower);
    }

    // 前向声明 → .h, 定义 → .c
    if (isPublicModuleDecl(node)) {
        h_.emitLine("extern " + cType + " " + cName + ";");
    }

    // 变量定义 → .c
    // 类类型变量的默认值是NULL
    bool isClassType = false;
    bool isComIfaceType = false;
    bool isVb6IfaceType = false;  // P6.4: VB6接口引用类型
    if (node.asType && node.asType->kind == ASTNodeKind::SimpleTypeRef) {
        auto& simple = static_cast<SimpleTypeRef&>(*node.asType);
        auto* clsSym = lookupModuleDotted(simple.name);
        isClassType = (clsSym && clsSym->kind == SymbolKind::Class && !clsSym->isInterface);
        isVb6IfaceType = (clsSym && clsSym->kind == SymbolKind::Class && clsSym->isInterface);
        isComIfaceType = (clsSym && (clsSym->kind == SymbolKind::ComClass || clsSym->kind == SymbolKind::ComInterface));
    }

    if (node.initializer) {
        emitExpr(*node.initializer);
        if (isPublicModuleDecl(node)) {
            c_.emitLine(cType + " " + cName + " = " + lastExpr_ + ";");
        } else {
            emitShadowMacroIfAny(node);  // 富贵竹 FIX-004: 影子名宏先于定义
            c_.emitLine("static " + cType + " " + cName + " = " + lastExpr_ + ";");
        }
    } else {
        // 判断是否是UDT/Enum类型 → 用 {0} 或 0 初始化
        bool isUdtType = false;
        bool isEnumType = false;  // Fix 010q
        if (node.asType && node.asType->kind == ASTNodeKind::SimpleTypeRef) {
            auto& simple = static_cast<SimpleTypeRef&>(*node.asType);
            auto* sym = lookupDotted(simple.name);
            // 第一百一十二刀 (§11.94): `Public Type UV … End Type` 只登记在**模块作用域**，
            // 名字查不到就退到 defaultValue(Unknown) = `0` —— 而 C 里它是 `vb6_type_UV`
            // （结构体），`vb6_type_UV uv = 0;` 直接 C2074。两处兜底：先补模块作用域这一问，
            // 再用 C 类型名兜底（`vb6_type_` 前缀 = 结构体，这个结论不依赖符号表）。
            if (!sym) sym = lookupModuleDotted(simple.name);
            isUdtType = (sym && sym->kind == SymbolKind::UserDefinedType);
            isEnumType = (sym && sym->kind == SymbolKind::EnumType);  // Fix 010q
        }
        std::string initVal;
        if (isClassType || isComIfaceType || cType == "HWND") {
            initVal = "NULL";
        } else if (isVb6IfaceType) {
            initVal = "{0}";  // P6.4: 接口引用 = {vtbl=NULL, obj=NULL}
        } else if (isUdtType || cType.rfind("vb6_type_", 0) == 0) {
            initVal = "{0}";
        } else if (isEnumType) {  // Fix 010q
            initVal = "0";
        } else {
            // 账 #116: 这一句原先无条件 `static_cast<SimpleTypeRef*>(node.asType.get())->name`,
            // 而定长串 `As String * N` 的 typeRef 是 **FixedStringTypeRef** —— 把它的
            // `ExprPtr length` 当成 `std::string` 读, 那个"长度"其实是一个堆指针, 于是拷贝
            // 字符串时张口就要几十 GB: operator new 失败 → std::bad_alloc → 无人接住 →
            // abort() (退出码 3, 零诊断, 调试版 CRT 还弹模态框)。
            // 只有 kinds 判过才转。**非 SimpleTypeRef 一律回 Unknown 而不是 Variant**:
            // 修好之前那条瞎读路径的"实际效果"就是 Unknown (`resolveTypeName` 查不到那个乱码名),
            // 而它印出来是 `0` —— 数组那类 `vb6_SafeArray1D*` 要的正是这个空指针; 改成 Variant
            // 会发 `vb6_VariantEmpty()`, 两个 GUI 存量工程立刻 C2440 (VARIANT ↔ SafeArray1D*)。
            Vb6Type asType = Vb6Type::Variant;   // 无 As 子句
            if (node.asType) {
                asType = Vb6Type::Unknown;
                if (node.asType->kind == ASTNodeKind::SimpleTypeRef) {
                    asType = typeSys_.resolveTypeName(
                        static_cast<SimpleTypeRef*>(node.asType.get())->name);
                } else if (node.asType->kind == ASTNodeKind::FixedStringTypeRef) {
                    asType = Vb6Type::String;
                }
            }
            initVal = defaultValue(asType);
        }
        // M22: 文件作用域BSTR初始化不能用函数调用(vb6_BSTR_Empty), 用NULL替代
        if (initVal == "vb6_BSTR_Empty()") initVal = "NULL";
        // Fix 084aa: 文件作用域Variant初始化不能用函数调用(vb6_VariantEmpty), 用{0}替代
        // ({0} 即 vt=0=VT_EMPTY, 与 vb6_VariantEmpty() 语义一致)
        if (initVal == "vb6_VariantEmpty()") initVal = "{0}";
        if (isPublicModuleDecl(node)) {
            c_.emitLine(cType + " " + cName + " = " + initVal + ";");
        } else {
            emitShadowMacroIfAny(node);  // 富贵竹 FIX-004: 影子名宏先于定义
            c_.emitLine("static " + cType + " " + cName + " = " + initVal + ";");
        }
    }
}

} // namespace vb6c3
