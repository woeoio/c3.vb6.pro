#include "backend/cgen.hpp"
#include "common/float_literal.hpp"  // 账 #188: 浮点字面量的单一出口
#include "common/event_param_abi.hpp"
#include "common/invisible_at_runtime.hpp"   // 账 #305 258: InvisibleAtRuntime 的唯一判据  // 账 #305 第二百五十六刀: 事件形参按不按地址的单一主人
#include "common/frm_code_scan.hpp"          // .frm 过程定义判据 (注释行不算)
#include <cstdio>
#include <cstdlib>
#include <vector>
#include "project/frx_reader.hpp"
#include "project/tpf0_reader.hpp"   // C30-10 P2: TeeChart 设计期外观（.frx 的 OleObjectBlob = Delphi TPF0 流）
#include <algorithm>
#include <cctype>
#include <iostream>
#include <functional>
#include <sstream>
#include <iomanip>

namespace vb6c3 {

// P24: Convert binary data to C hex array **definition** (file-scope, emitted into the
// owning module's .c via the deferred frxArrayDefs_ queue) + the header-side declaration
// helper bytesToHexArrayDecl() right below.
//
// C3 bloat fix (exe 13.4MB → ~3MB): 这两个 frx 数组 (窗体 Icon/Picture、控件 Picture、
// ImageList、SSTab 页图) 原先以 `static const` 直接发在 **.h** 里, 而 .h 被工程内**每个**
// .c include (menu3d: FrmMain/BitMapBas/Globali_Image/Grafica01/Remote_Globali 共 5 个) ——
// `static` 是内链接, 所以每个 TU 各自物化一份完整的 2.6MB 只读数据。它们又不是 COMDAT,
// /OPT:REF /OPT:ICF 一律删不动 → 链接期 5 份共存 → .rdata 12.6MB、exe 虚胖到 13.4MB
// (VB6 原生仅 2.5MB)。修法: .h 只留 extern 声明, 定义集中到 owning 模块的 .c 里发一次
// → 全程序仅一份 → 体积回落到数据本身大小。
static std::string bytesToHexArray(const uint8_t* data, size_t size, const std::string& varName) {
    std::ostringstream ss;
    // 显式 extern: 生成物是 .c (MSVC 按 C 编译, 文件作用域 const 本就外链接), 但写明 extern
    // 让 C / C++ 两种编译模式下都稳定拿到外链接 —— 与 .h 里的 extern 声明一一对应。
    ss << "extern const unsigned char " << varName << "[] = {\n";
    for (size_t i = 0; i < size; i++) {
        if (i % 16 == 0) ss << "    ";
        ss << "0x" << std::setfill('0') << std::setw(2) << std::hex << (int)data[i];
        if (i + 1 < size) ss << ",";
        if (i % 16 == 15 || i + 1 == size) ss << "\n";
        else ss << " ";
    }
    ss << "};\n";
    ss << "extern const int " << varName << "_size = " << std::dec << size << ";";
    return ss.str();
}

// Header-side declaration for a frx byte array whose definition lives in the owning
// module's .c (see bytesToHexArray above). 让每个 include 本头的 TU 都能看见符号, 而不复制存储。
static std::string bytesToHexArrayDecl(const std::string& varName) {
    std::ostringstream ss;
    ss << "extern const unsigned char " << varName << "[];\n";
    ss << "extern const int " << varName << "_size;";
    return ss.str();
}

// P24: Escape string for C string literal (handles backslash, quote, newlines, tabs, etc.)
static std::string escapeCString(const std::string& s) {
    std::string result;
    for (char c : s) {
        switch (c) {
            case '\\': result += "\\\\"; break;
            case '"': result += "\\\""; break;
            case '\n': result += "\\n"; break;
            case '\r': result += "\\r"; break;
            case '\t': result += "\\t"; break;
            default:
                if ((unsigned char)c < 0x20) {
                    char buf[8];
                    snprintf(buf, sizeof(buf), "\\x%02x", (unsigned char)c);
                    result += buf;
                } else {
                    result += c;
                }
        }
    }
    return result;
}

// --- cgen_form.cpp: 窗体框架（emitFormFramework）---
// 2026-09-17 拆分：原 2222 行（emitFormFramework 单函数 1945 行）先纯搬移走 4 个成员函数
//   （emitMenuItem / emitMenuClickDispatch / escapeWideCString / CCodeGen::escapeCString
//     → backend/module/cgen_form_menu.cpp，已登记 CMakeLists），
//   余下函数体按既有分节注释切为 8 个「函数体片段」，在 emitFormFramework() 函数体内 #include：
//   detail/cgen_form_prelude.inc            —— 初始化（frx 加载、菜单ID收集）与窗体属性提取（原 54~144 行）
//   detail/cgen_form_ctrl_registry.inc      —— 控件名映射 / 控件数组检测 与 .h 声明（原 145~261 行）
//   detail/cgen_form_wndproc_subclass.inc   —— .c 实现开头：Form_Unload trampoline 与需子类化控件的 WndProc（原 262~597 行）
//   detail/cgen_form_wndproc_create.inc     —— WndProc 前半：WM_CREATE / 延迟 Form_Load / WM_COMMAND / WithEvents 派发（原 598~921 行）
//   detail/cgen_form_wndproc_dispatch.inc   —— WndProc 后半：焦点 / 滚动 / 键盘 / 关闭 / 清理 / default（原 922~1272 行）
//   detail/cgen_form_create_controls.inc    —— CreateControls：控件树 CreateWindow（原 1273~1772 行）
//   detail/cgen_form_frame_menu.inc         —— Frame 子控件 / 控件子类化安装 / Win32 菜单构建（原 1773~1937 行）
//   detail/cgen_form_show.inc               —— Show 函数（原 1938~1996 行）
// 八个 .inc 是「函数体片段」，在函数体内被 #include（C++ 允许），故不用 .cpp/.hpp 后缀 ——
// 它们不是独立编译单元，单独编译会报错，也不登记 CMakeLists。片段内局部 lambda 与块作用域原样不动，
// 逐行未改 → 零行为改动；切点全落在原函数体的分节注释处（相对花括号深度 0）。

void CCodeGen::emitFormFramework(const FrmFormDesc& frmDesc, Module& module) {
    // C29-7: **必须在生成任何代码之前登记**哪些控件是 ListView —— 下面各片段会查
    // listViewVars_ 来决定 `ListView1.ListItems` 走"真集合对象"还是退化路径。
    // ⚠ 别把这个登记挪进 emitDesignerControlDecls: 那个函数是在
    // cgen_base_generate_decl_pass.inc 的**第 46 行**调用的, 而本函数在第 40 行 ——
    // 也就是"窗体代码全生成完了才登记", listViewVars_ 永远是空的。
    // (实测症状: 生成出来还是 `vb6_ComGetObjectProp(vb6_hwnd_ListView1, …)`,
    //  对 HWND 当 IDispatch 用 → 运行期读数全空。)
    {
        std::function<void(const FrmControl&)> regLV = [&](const FrmControl& c) {
            if (c.controlType == FrmControlType::ListView) listViewVars_.insert(c.controlName);
            // C29-OLE: OLE 容器同 ListView 一样是真窗口, 方法/属性都按 HWND 槽认。
            if (c.controlType == FrmControlType::OLE) oleConVars_.insert(c.controlName);
            // C29-Data: Data 控件同批登记。
            if (c.controlType == FrmControlType::Data) dataVars_.insert(c.controlName);
            // C29-DT-c: DTPicker 同批登记 —— `dt1.SimChange` 那三条判据方法靠 dtpickerVars_
            // 认出宿主是真窗口槽, 才能改道到 vb6_DTP_Sim*(HWND)。不认就退化成
            // "拿 HWND 当 IDispatch 问它要 SimChange 属性": 编得过、跑起来什么都不发。
            if (c.controlType == FrmControlType::DTPicker) dtpickerVars_.insert(c.controlName);
            // C29-MV-c: MonthView 同批登记（判据方法 SimDateClick 的宿主槽是真窗口）。
            if (c.controlType == FrmControlType::MonthView) monthviewVars_.insert(c.controlName);
            // C29-SL-c: Slider 同批登记（判据方法 SimNotify 的宿主槽是真窗口）。
            if (c.controlType == FrmControlType::Slider) sliderVars_.insert(c.controlName);
            // C30-2: TabStrip 同批登记（Tabs.Add / Tabs(i).Caption / SelectedItem.Index 认宿主用）。
            if (c.controlType == FrmControlType::TabStrip) tabStripVars_.insert(c.controlName);
            // C29-8b: TreeView 同批登记 —— `tv1.Nodes` 那条链靠 treeViewVars_ 认出宿主,
            // 才能改道到 vb6_TreeView_Nodes( 的真 IDispatch 集合 (不认就发
            // vb6_ComGetObjectProp(vb6_hwnd_tv1, L"Nodes") = 拿 HWND 当 IDispatch 用)。
            if (c.controlType == FrmControlType::TreeView) treeViewVars_.insert(c.controlName);
            // ImageCombo: ComboItems / SelectedItem 集合对象认宿主用 (真窗口, vb6_hwnd_ 槽)。
            if (c.controlType == FrmControlType::ImageCombo) imageComboVars_.insert(c.controlName);
            for (const auto& ch : c.children) regLV(ch);
        };
        regLV(frmDesc.formControl);
    }
    // 刀A (#111 设计器属性统一管线): per-control consumed 记账 + 兜底诊断。
    // c3FindProp 包一层 properties.find，命中即记入 c3UsedProps；per-control
    // 循环开头清零，循环末尾(cgen_form_ctrl_style_apply.inc)把「设计器声明了
    // 但整条创建链没消费」的属性逐条报 [C3_DESIGN_PROP_UNHANDLED]，杜绝静默丢弃。
    // 已知在本文件之外消费的属性放 c3BaselineUsed：TabIndex 走成员函数
    // emitDesignerTabIndexProp，BackStyle/ScaleMode 等由 cgen_util_ctrl.cpp
    // 成员函数与 cgen_form.cpp 主函数体读取（刀B 表驱动时统一收敛回一处）。
    std::set<std::string> c3UsedProps;
    int c3UnhandledCount = 0;
    static const std::set<std::string> c3BaselineUsed = {
        "Index", "TabIndex", "Name", "LinkTopic", "WhatsThisHelpID",
        // cgen_util_ctrl.cpp 成员函数消费：
        "Alignment", "BackStyle", "BorderStyle", "BuddyControl", "Enabled",
        "FontName", "FontSize", "Max", "Min", "MultiLine", "MultiSelect",
        "Orientation", "ScaleMode", "ScrollBars", "SelLength", "SelStart",
        "Sorted", "Style", "TabStop", "TickStyle", "Value", "Visible",
        // cgen_form.cpp 主函数体消费（窗体级/通用）：
        "AutoRedraw", "Caption", "Text",
        // b1004: Animation / FlatScrollBar 的 emit*DesignTimeInit 消费：
        "AutoPlay", "Center", "Appearance", "Arrows", "OLEDropMode",
        "LargeChange", "SmallChange",
    };
    auto c3FindProp = [&c3UsedProps](const std::map<std::string, FrmValue>& mp,
                                     const std::string& k) {
        auto it = mp.find(k);
        if (it != mp.end()) c3UsedProps.insert(k);
        return it;
    };


#include "backend/detail/module/cgen_form_prelude.inc"
#include "backend/detail/module/cgen_form_ctrl_registry.inc"
#include "backend/detail/module/cgen_form_wndproc_subclass.inc"
#include "backend/detail/module/cgen_form_wndproc_create.inc"
#include "backend/detail/module/cgen_form_wndproc_dispatch.inc"
#include "backend/detail/module/cgen_form_create_controls.inc"
#include "backend/detail/module/cgen_form_ctrl_style_apply.inc"
#include "backend/detail/module/cgen_form_frame_menu.inc"
#include "backend/detail/module/cgen_form_show.inc"
#include "backend/detail/module/cgen_form_public_dispatch.inc"
}

// ============================================================
// P6.6: 单独生成 DLL 入口文件 (dll_entry.c)
// 当DLL工程只有类模块(无标准模块)时使用
// ============================================================


// ============================================================
// Fix 110: 设计期子控件句柄变量声明 (窗体 / UserControl / PropertyPage 共用)
// ============================================================
// 规则 (与 .frm 旧行为兼容) 并补上旧行为漏掉的类别:
//   - ActiveX 控件 (ImageList/Toolbar/StatusBar/CommonDialog) → vb6_com_<name> (IDispatch*)
//   - 同名控件在设计器出现多次, 或带 Index= 的控件数组 → vb6_arr_<name> (vb6_CtrlArr)
//   - 其余 (如 Timer / WebBrowser / 工程内 UserControl 实例 / Unknown) → vb6_hwnd_<name>
//
// 旧实现有三个缺口, 均导致生成代码里出现未声明的 vb6_<ctrl>_<prop> (C2065):
//   1) 只遍历顶层 children, 不递归 → Frame 内的 Picture2/TxtARGB 等没有符号;
//   2) controlTypeToWin32Class()==nullptr 且不属于 Timer/WebBrowser/ActiveX →
//      直接 continue → 工程内 UserControl 实例 (ucPieChart1 等) 没有符号;
//   3) 早期版本 Timer 也被跳过.
void CCodeGen::emitControlHandleDecls(const FrmFormDesc& frmDesc) {
    std::unordered_set<std::string> emitted;
    std::function<void(const FrmControl&)> emitRec = [&](const FrmControl& ctrl) {
        std::string ctrlLower = ctrl.controlName;
        std::transform(ctrlLower.begin(), ctrlLower.end(), ctrlLower.begin(), ::tolower);
        if (!ctrlLower.empty() && emitted.insert(ctrlLower).second) {
            // 合并(P20-45 + C29-9): **无窗口控件只有 ImageList / Toolbar** —— 它们的槽是
            // 实例指针 vb6_com_X。其余控件一律 vb6_hwnd_X, 含 StatusBar (P20-40 起是
            // msctls_status32 原生复刻) 与 CommonDialog (C29-9 起是自注册不可见类
            // VB6_COMMONDIALOG 属性宿主); 把这两个归回 vb6_com_ 家族会 C2065
            // (声明成 vb6_com_X, 用出来却是 vb6_hwnd_X)。
            // C29-5a: Toolbar 摘出 —— 它有真窗口，槽一律回到 vb6_hwnd_X 那一族。
            if (ctrl.controlType == FrmControlType::ImageList) {
                c_.emitLine("static void* vb6_com_" + cIdent(ctrl.controlName) + " = NULL;  /* IDispatch* */");
            } else if (knownControlArrays_.count(ctrlLower)) {
                c_.emitLine("static vb6_CtrlArr vb6_arr_" + cIdent(ctrl.controlName) + ";");
            } else {
                c_.emitLine("static void* vb6_hwnd_" + cIdent(ctrl.controlName) + " = NULL;");
            }
        }
        for (const auto& child : ctrl.children) emitRec(child);
    };
    for (const auto& ctrl : frmDesc.formControl.children) emitRec(ctrl);
}

// ============================================================
// Fix 110: .ctl / .pag 设计期子控件符号支撑
// ============================================================
// VB6 的 UserControl/PropertyPage 可以在设计器里放子控件 (Begin VB.Timer Timer1,
// Begin VB.PictureBox Picture2, ...). 模块代码里 `Timer1.Interval = 100` /
// `Picture1.ScaleWidth` 在 VB6 语义上是"访问设计期控件的属性".
//
// 若这些子控件没有注册到 knownFormControls_, cgen 的两处回退会把它当作
// "模块级成员" 处理:
//   - 读 →  vb6_<Ctrl>_<Prop>
//   - 写 →  vb6_<Ctrl>_<Prop> = ...
// 这些标识符在生成代码与 RTL 中都不存在 → C2065.
//
// 这里登记控件并发射句柄变量声明. 不发射窗体窗口框架: UserControl /
// PropertyPage 对外是类, 其可见内容由代码绘制到 UserControl.hDC / hwnd,
// 子控件句柄保持 NULL (RTL 的属性 setter 对 NULL 句柄是安全空操作).
void CCodeGen::emitDesignerControlDecls(const FrmFormDesc& frmDesc, DocumentKind kind, Module& module) {
    // .ctl/.pag 的设计期子控件也可能带 Picture（资源在 .ctx/.pgx）：如 SnowCalcBox.ctl
    // 的 imgButton 数组，图片是运行时给 SnowCalcButton 换肤的唯一来源。.frm 走
    // emitFormFramework 的 frx 加载；这里（UserControl/PropertyPage 车道）此前从不加载，
    // 于是 readPicture 永远报 ".frx file not loaded"，所有图片退化成空。
    if (!frmDesc.frxFilePath.empty()) {
        FrxReader::load(frmDesc.frxFilePath);
    }
    // Fix 110f: 记录设计器种类 (.pag 为 PropertyPage, .ctl 为 UserControl),
    // 二者在宿主内建成员前缀上不同: vb6_PropertyPage_* / vb6_UserControl_*.
    // 种类读 Module::docKind (driver 按扩展名一处写入, 账 #217 第二刀) —— 以前这里从
    // controlTypeName 里找 "PropertyPage" 猜一遍, 与语义层的判据是两份.
    isPropertyPageDesigner_ = (kind == DocumentKind::PropertyPage);
    // 1) 登记控件名映射 (与 emitFormFramework 的 P7.5/P7.6 块保持一致)
    std::string ownerLower = frmDesc.formName;
    std::transform(ownerLower.begin(), ownerLower.end(), ownerLower.begin(), ::tolower);
    if (!ownerLower.empty()) {
        knownFormControlOriginalNames_[ownerLower] = frmDesc.formName;
    }
    std::unordered_set<std::string> ctrlArraySeen;
    std::function<void(const FrmControl&)> registerCtrlRec = [&](const FrmControl& ctrl) {
        std::string ctrlLower = ctrl.controlName;
        std::transform(ctrlLower.begin(), ctrlLower.end(), ctrlLower.begin(), ::tolower);
        if (!ctrlLower.empty()) {
            const bool duplicateName = !ctrlArraySeen.insert(ctrlLower).second;
            if (ctrl.index >= 0 || duplicateName) {
                knownControlArrays_[ctrlLower] = true;
            }
            knownFormControls_[ctrlLower] = ctrl.controlType;
            knownFormControlOriginalNames_[ctrlLower] = ctrl.controlName;
            knownFormControlTypeNames_[ctrlLower] = ctrl.controlTypeName;
            // 账 §56.68: `.ctl` 设计面上的**工程内 UC 子控件**也必须进
            // knownUserControlCtrlVars_ —— 与 emitFormFramework 的 P7.5/P7.6 块同一口径。
            // 缺这一格时 `Set X = <子控件>`（PhotoDemon pdStatusBar.ctl:372
            // `Set GetZoomDropDownReference = cmbZoom` 就是这一形）会发成
            // `UnboxVb6Instance(vb6_hwnd_cmbZoom)` —— 把 HWND 当实例交给 AddRef，
            // 运行期 0xC0000005（本仓夹具 b681 复现：pdStatusBar 那一刀 +0x4D 崩）。
            if (const FrmFile* ucSpec68 = findUserControlSpec(ctrl.controlTypeName)) {
                if (!ucSpec68->form.formName.empty()) {
                    knownUserControlCtrlVars_[ctrlLower] = ucSpec68->form.formName;
                    knownClassVars_[ctrlLower] = ucSpec68->form.formName;
                    moduleClassVars_[ctrlLower] = ucSpec68->form.formName;
                }
            }
        }
        for (const auto& child : ctrl.children) registerCtrlRec(child);
    };
    for (const auto& ctrl : frmDesc.formControl.children) registerCtrlRec(ctrl);

    // .ctl 设计面里嵌套工程 UserControl (如 MyMultiTextBox.Panel 内的 MyButton 数组)：
    // 设计期持久化属性 (Caption/Style/Icon/...) 走该 .ctl 的 UserControl_ReadProperties
    // 重放——与 .frm 路径 Fix 112/114 同一口径，否则 MyButton 停在默认字体/默认标题
    // ("mbnCopy" 被当成标题画出来) 且图标为空。
    auto emitNestedUcBagReplay = [&](const FrmControl& ctrl, const std::string& slot,
                                     const std::string& ind) {
        const FrmFile* ucSp = findUserControlSpec(ctrl.controlTypeName);
        if (!ucSp) return;
        std::string codeLow = Symbol::toLower(ucSp->codeSection);
        if (codeLow.find("sub usercontrol_readproperties") == std::string::npos) return;
        std::string cls = cIdent(ucSp->form.formName);
        static const char* kSkipBag[] = {"Left", "Top", "Width", "Height", "Index", "Name",
            "Visible", "Enabled", "TabIndex", "TabStop", "Tag", "_ExtentX", "_ExtentY",
            "HelpContextID", "WhatsThisHelpID", "Font"};
        c_.emitLine(ind + "extern void vb6_" + cls + "_UC_ReadProps(void* me, void** PropBag);");
        c_.emitLine(ind + "{ void* _bag = vb6_UC_PropBagCreate();");
        for (const auto& kv : ctrl.properties) {
            const std::string& pn = kv.first;
            bool skip = false;
            for (const char* sk : kSkipBag)
                if (_stricmp(pn.c_str(), sk) == 0) { skip = true; break; }
            if (skip) continue;
            std::string pnLow = Symbol::toLower(pn);
            std::string wKey = escapeWideCString(pn);
            if (kv.second.type == FrmValueType::String) {
                std::string raw = kv.second.rawText;
                if (raw.size() >= 2 && raw.front() == '"' && raw.back() == '"')
                    raw = raw.substr(1, raw.size() - 2);
                c_.emitLine(ind + "vb6_UC_BagPutStr(_bag, L\"" + wKey + "\", L\""
                            + escapeWideCString(raw) + "\");");
            } else if (kv.second.type == FrmValueType::Integer) {
                c_.emitLine(ind + "vb6_UC_BagPutInt(_bag, L\"" + wKey + "\", "
                            + std::to_string((int)kv.second.intValue) + ");");
            } else if (kv.second.type == FrmValueType::FrxReference) {
                bool isPicProp = (pnLow == "icon" || pnLow == "picture" || pnLow == "picturemouseon"
                                  || pnLow == "picturedown" || pnLow == "mouseicon");
                if (isPicProp) {
                    FrxBlobBytes spB = FrxReader::readStdPicturePayload(kv.second.frxOffset);
                    if (spB.found && !spB.bytes.empty()) {
                        c_.emitLine(ind + "vb6_UC_BagPutPicture(_bag, L\"" + wKey + "\",");
                        const auto& bs = spB.bytes;
                        size_t pos = 0;
                        while (pos < bs.size()) {
                            size_t chunk = std::min<size_t>(bs.size() - pos, 700);
                            std::string lit;
                            for (size_t i = 0; i < chunk; ++i) {
                                unsigned char b = bs[pos + i];
                                if (b == '"' || b == '\\') { lit += '\\'; lit += (char)b; }
                                else if (b >= 32 && b < 127) lit += (char)b;
                                else {
                                    char oct[8];
                                    snprintf(oct, sizeof(oct), "\\%03o", (unsigned)b);
                                    lit += oct;
                                }
                            }
                            if (pos == 0) c_.emitLine(ind + "    \"" + lit + "\"");
                            else c_.emitLine(ind + "    \"" + lit + "\"");
                            pos += chunk;
                        }
                        c_.emitLine(ind + "    , " + std::to_string(bs.size()) + ");");
                    }
                } else {
                    FrxTextData ds = FrxReader::readDocString(kv.second.frxOffset);
                    if (!ds.text.empty())
                        c_.emitLine(ind + "vb6_UC_BagPutStr(_bag, L\"" + wKey + "\", L\""
                                    + escapeWideCString(ds.text) + "\");");
                }
            }
        }
        c_.emitLine(ind + "vb6_" + cls + "_UC_ReadProps((vb6_cls_" + cls
                    + "*)vb6_UC_InstanceOf(" + slot + "), &_bag);");
        c_.emitLine(ind + "vb6_UC_PropBagFree(_bag); }");
    };

    // 账 §11.299(乙): `.ctl` 设计面的 ListView **也要进 listViewVars_**。
    // 这张表原来只在 emitFormFramework (.frm 那条路) 里登记, 于是 ucFilterList 里
    // `lv.ColumnHeaders…` / `lv.ListItems…` 全部落 C29-7 退化路 ——
    // `vb6_ComGetObjectProp(vb6_hwnd_lv, L"ColumnHeaders")` 把 HWND 当 IDispatch 问,
    // 编得过、跑起来列头与数据一条也不落 (实测 filterList: 表格空白)。
    // 认成真 HWND 槽后同一句改道 `vb6_ListView_ColumnHeaders((void*)vb6_hwnd_lv)`。
    {
        std::function<void(const FrmControl&)> regLV299 = [&](const FrmControl& c) {
            if (c.controlType == FrmControlType::ListView) listViewVars_.insert(c.controlName);
            for (const auto& ch : c.children) regLV299(ch);
        };
        regLV299(frmDesc.formControl);
    }

    // 2) 发射句柄/数组/COM 变量声明
    emitControlHandleDecls(frmDesc);
    // 2b) `.ctl`/`.pag` 设计面里工程 UserControl 控件数组的 `Load <数组>(i)` 加载器。
    // `.frm` 路由 cgen_form_create_controls.inc 发过同形的 vb6_form_uc_ctrl_load_<窗体>_<控件>；
    // 设计面此前没有发 ⇒ 绑定成未定义符号 `vb6_form_uc_ctrl_load__<控件>` (PhotoDemon pdCanvas.ctl
    // 的 cmdRecent 数组在 LayoutNoImages 里 Load ⇒ LNK2019)。这里按同一调用约定补定义。
    {
        std::unordered_set<std::string> emittedDesignUcLoaders;
        std::function<void(const FrmControl&)> emitDesignUcLoaderRec = [&](const FrmControl& ctrl) {
            const std::string ctlLower = Symbol::toLower(ctrl.controlName);
            if (findUserControlSpec(ctrl.controlTypeName)
                && knownControlArrays_.count(ctlLower)
                && emittedDesignUcLoaders.insert(ctlLower).second) {
                int l = 0, t = 0, w = 2000, h = 1500;
                auto pit = ctrl.properties.find("Left");
                if (pit != ctrl.properties.end()) l = (int)pit->second.intValue;
                pit = ctrl.properties.find("Top");
                if (pit != ctrl.properties.end()) t = (int)pit->second.intValue;
                pit = ctrl.properties.find("Width");
                if (pit != ctrl.properties.end()) w = (int)pit->second.intValue;
                pit = ctrl.properties.find("Height");
                if (pit != ctrl.properties.end()) h = (int)pit->second.intValue;
                const std::string ctlId = cIdent(moduleName_);
                const std::string cId = cIdent(ctrl.controlName);
                const std::string fn = "vb6_form_uc_ctrl_load_" + ctlId + "_" + cId;
                // b911: 设计面控件数组是逐实例表 (见下面 vb6_arr_<name> 宏)，加载器必须
                // 收 me 并直接问 vb6_UC_CtrlArrOf，不能落回文件级 static 全局表 ——
                // 否则 ucHostInit 建 Items_0 写逐实例表，Load Items(1) 写全局表，
                // 随后 Items(1).GetValue() 从逐实例表取到 NULL 抛 91。调用点带 (void*)me。
                c_.emitLine("extern vb6_CtrlArr* vb6_UC_CtrlArrOf(void* inst, const char* name);");
                c_.emitLine("void* " + fn + "(void* inst, int32_t idx, void* parent, void* hinst) {");
                c_.indent();
                c_.emitLine("(void)hinst;");
                c_.emitLine("if (idx < 0 || idx >= VB6_CTRLARR_MAX) return NULL;");
                c_.emitLine("vb6_CtrlArr* _arr = vb6_UC_CtrlArrOf(inst, \"" + escapeCString(ctrl.controlName) + "\");");
                c_.emitLine("void* _cur = vb6_CtrlArr_GetAt(_arr, idx);");
                c_.emitLine("if (_cur) return _cur;");
                c_.emitLine("char _nm[160];");
                c_.emitLine("wsprintfA(_nm, \"%s_%d\", \"" + escapeCString(ctrl.controlName) + "\", (int)idx);");
                c_.emitLine("void* _hw = vb6_UC_CreateDesignUserControlInIdx(\""
                            + escapeCString(ctrl.controlTypeName) + "\", _nm, "
                            + std::to_string(l) + ", " + std::to_string(t) + ", "
                            + std::to_string(w) + ", " + std::to_string(h)
                            + ", parent, idx);");
                c_.emitLine("if (!_hw) return NULL;");
                c_.emitLine("vb6_CtrlArr_SetAt(_arr, idx, _hw);");
                // 新 Load 出来的 UC 元素同样重放设计期属性 (模板的图标/标题/样式)
                emitNestedUcBagReplay(ctrl, "_hw", "");
                c_.emitLine("return _hw;");
                c_.dedent();
                c_.emitLine("}");
                c_.emitBlank();
            }
            for (const auto& child : ctrl.children) emitDesignUcLoaderRec(child);
        };
        for (const auto& child : frmDesc.formControl.children) emitDesignUcLoaderRec(child);
    }
    // czUI fix: 设计器子控件句柄改为按实例槽位 — 全局句柄被最后创建的实例覆盖,
    // 导致 11 个实例只有最后一个的 timer/textbox 生效 (开关动画死、文本框错乱)。
    // Fix VbEclipse: 必须传 `me` — UC 实例方法多由外部模块直接 C 调用发起,
    // 此时全局 vb6_ucCurrent 已 pop 成 NULL, 只按上下文的旧签名会退化成共享
    // orphan 槽 (恒 NULL), 面板 SetParent/Move 全部落空。
    c_.emitLine("extern void** vb6_UC_DesignSlotOf(void* inst, const char* name);");
    // b942: 逐实例槽宏必须覆盖**全部后代控件**，不止顶层 children。
    // APIBible 的 MyMultiTextBox.ctl 把 Combo1 / TxtShow / mbnClose 等全放在
    // Panel 容器里；旧发码只给顶层 tmrMouse/VScroll/Panel 发宏，Panel 里的
    // 普通控件仍用文件级 static 全局、子控件数组仍用文件级 vb6_CtrlArr，
    // 3 个 MyMultiTextBox 实例互相覆盖（Combo1 指向最后创建实例，ListIndex
    // 赋值打到别的实例上且数组也串台）。这里递归给每个非数组控件发
    // vb6_hwnd_* 宏、给每个控件数组发 vb6_arr_* 宏（同顶层口径）。
    {
        std::unordered_set<std::string> emittedSlotMacros;
        std::function<void(const FrmControl&)> defineSlotRec = [&](const FrmControl& child) {
            const std::string slotLower = Symbol::toLower(child.controlName);
            if (emittedSlotMacros.insert(slotLower).second) {
                std::string n1 = cIdent(child.controlName);
                c_.emitLine("#undef vb6_hwnd_" + n1);
                c_.emitLine("#define vb6_hwnd_" + n1
                          + " (*vb6_UC_DesignSlotOf(me, \"" + child.controlName + "\"))");
                if (knownControlArrays_.count(slotLower)) {
                    std::string nArr = cIdent(child.controlName);
                    c_.emitLine("extern vb6_CtrlArr* vb6_UC_CtrlArrOf(void* inst, const char* name);");
                    c_.emitLine("#undef vb6_arr_" + nArr);
                    c_.emitLine("#define vb6_arr_" + nArr
                              + " (*vb6_UC_CtrlArrOf(me, \"" + child.controlName + "\"))");
                }
            }
            for (const auto& grand : child.children) defineSlotRec(grand);
        };
        for (const auto& child : frmDesc.formControl.children) defineSlotRec(child);
    }
    // Fix <vbeclipse> rev20: ScaleWidth/ScaleHeight 同样必须**按实例**取, 否则
    // 多实例共享进程级全局 (vb6_uc_push/pop 维护) ⇒ 子控件 Move 拿到别的实例的
    // 尺寸。ucFolder.ctl 的 `ViewArea.Move 20,20,ScaleWidth-30,ScaleHeight-30`
    // 是这类布局的主力, 读错就整块面板停在设计期尺寸。
    //
    // 用 #undef/#define 而不是改赋值侧: `ScaleWidth = x` 这种写法在 VB6 里
    // 只出现在设计期属性块 (由 driver 消费, 不进 cgen 的赋值路径), 代码里的
    // ScaleWidth/ScaleHeight 一律是**读** —— 故重定义为按 me 取值的函数调用是安全的。
    // (唯一会写它的是 RTL 的 vb6_UserControl_Size / vb6_uc_push, 都在 RTL 侧,
    //  不经过本宏。)
    //
    // `me` 的可得性: 本函数只对 .ctl/.pag 的**实例方法**发射, cgen 为每个实例
    // 方法都加了 `me` 形参 (类实例指针) —— 与上面 vb6_hwnd_* 宏依赖 `me` 是
    // 同一个前提。实测 VbEclipse 全部生成 .c 里 ScaleWidth/Height 的 71 处引用
    // 100% 落在带 `me` 的函数体内 (无一处落在模块级初始化表达式)。
    if (!isPropertyPageDesigner_) {
        c_.emitLine("extern int32_t vb6_UC_ScaleWidthOf(void* inst);");
        c_.emitLine("extern int32_t vb6_UC_ScaleHeightOf(void* inst);");
        c_.emitLine("#undef vb6_UserControl_ScaleWidth");
        c_.emitLine("#define vb6_UserControl_ScaleWidth vb6_UC_ScaleWidthOf((void*)me)");
        c_.emitLine("#undef vb6_UserControl_ScaleHeight");
        c_.emitLine("#define vb6_UserControl_ScaleHeight vb6_UC_ScaleHeightOf((void*)me)");
        // 账 #177/#178: UserControl.TextWidth/.TextHeight 同一个坑、同一味药 —— 量出来是
        // 设备像素, 折算单位必须按**这一枚控件**声明的 ScaleMode 取。读进程级
        // vb6_UserControl_ScaleMode 不够: 容器直调控件公共成员时没人换入宿主上下文
        // (实测 ve_units: 控件自己 Initialize 里 600 缇, 容器调同一个函数拿到 40 像素)。
        // 只在 .ctl 里重定向, 所以取的是带 `me` 的实例方法体 —— 与上面两条同一前提。
        c_.emitLine("extern int32_t vb6_UC_TextWidthOf(void* inst, BSTR text);");
        c_.emitLine("extern int32_t vb6_UC_TextHeightOf(void* inst, BSTR text);");
        c_.emitLine("#undef vb6_UserControl_TextWidth");
        c_.emitLine("#define vb6_UserControl_TextWidth(t) vb6_UC_TextWidthOf((void*)me, (t))");
        c_.emitLine("#undef vb6_UserControl_TextHeight");
        c_.emitLine("#define vb6_UserControl_TextHeight(t) vb6_UC_TextHeightOf((void*)me, (t))");
    }
    c_.emitBlank();

    // 3) Fix 112: UserControl (.ctl) 宿主描述 — 让窗体可以把本控件实例挂到子窗口.
    //    PropertyPage 是设计期窗体, 不是可实例化控件, 跳过.
    if (!isPropertyPageDesigner_) {
        std::string ctl = cIdent(moduleName_);
        // 生命周期处理器是否存在 (Private Sub UserControl_Initialize/Paint/...)
        auto hasProc = [&](const char* n) -> bool {
            Symbol* sym = symTab_.lookupModule(n);
            return sym && (sym->kind == SymbolKind::Sub || sym->kind == SymbolKind::Function);
        };
        const bool hasInit = hasProc("UserControl_Initialize");
        const bool hasPaint = hasProc("UserControl_Paint");
        const bool hasShow = hasProc("UserControl_Show");
        const bool hasResize = hasProc("UserControl_Resize");
        const bool hasTerminate = hasProc("UserControl_Terminate");
        // Fix 112d: InitProperties 负责成员数组的 ReDim/默认值 (如 ucProgressCircular
        // 的 m_PF_Colors). 运行期没有 PropertyBag, 按 VB6 语义 InitProperties 是
        // "无持久化数据时的属性初始化", 归入 init 一起调用, 否则 Draw 读未分配数组 → AV.
        const bool hasInitProps = hasProc("UserControl_InitProperties");

        c_.emitLine("// === Fix 112: UserControl 宿主描述 (供窗体宿主子窗口驱动) ===");
        if (hasInit)   c_.emitLine("static void vb6_" + ctl + "_UserControl_Initialize(vb6_cls_" + ctl + "* me);");
        if (hasPaint)  c_.emitLine("static void vb6_" + ctl + "_UserControl_Paint(vb6_cls_" + ctl + "* me);");
        if (hasShow)   c_.emitLine("static void vb6_" + ctl + "_UserControl_Show(vb6_cls_" + ctl + "* me);");
        if (hasResize) c_.emitLine("static void vb6_" + ctl + "_UserControl_Resize(vb6_cls_" + ctl + "* me);");
        if (hasInitProps) c_.emitLine("static void vb6_" + ctl + "_UserControl_InitProperties(vb6_cls_" + ctl + "* me);");
        // czUI fix: 设计器 Timer 子控件 — 前向声明其 Timer 事件处理器并生成
        // thunk, 供 RTL 设计器定时器逐实例回调 (tmrTrack 驱动 toggle 动画等)。
        for (const auto& child : frmDesc.formControl.children) {
            if (child.controlType == FrmControlType::Timer) {
                std::string cn = cIdent(child.controlName);
                c_.emitLine("static void vb6_" + ctl + "_" + cn + "_Timer(vb6_cls_" + ctl + "* me);");
                c_.emitLine("static void vb6_" + ctl + "_ucTimerThunk_" + cn + "(void* ctx) {");
                c_.emitLine("    vb6_" + ctl + "_" + cn + "_Timer((vb6_cls_" + ctl + "*)ctx);");
                c_.emitLine("}");
            }
        }
        // Fix <vbeclipse> rev22: 设计期子控件的 `<Ctrl>_Resize` 事件转发。
        // VB6 里 `Private Sub ViewArea_Resize()` 是 PictureBox 的 Resize 事件,
        // 运行时在该控件尺寸变化时自动跑。RTL 的 desc 以前没有这个槽, 于是 .ctl
        // 写在子控件事件里的布局代码永远不跑 (ucFolder.ctl:529 ViewArea_Resize
        // 是把视图窗体摆进 ViewArea 的唯一驱动)。
        // 收集判据: 模块 scope 里有 Public/Private 的 `<子控件名>_Resize` Sub,
        // 且该子控件名确实是本 .ctl 设计面上的控件 (否则跨模块重名会误收)。
        std::vector<std::string> designResizeCtrls;
        for (const auto& child : frmDesc.formControl.children) {
            if (child.controlName.empty()) continue;
            std::string procName = child.controlName + "_Resize";
            if (hasProc(procName.c_str()))
                designResizeCtrls.push_back(cIdent(child.controlName));
        }
        if (!designResizeCtrls.empty()) {
            for (const std::string& cn : designResizeCtrls)
                c_.emitLine("static void vb6_" + ctl + "_" + cn + "_Resize(vb6_cls_" + ctl + "* me);");
            c_.emitLine("static void vb6_" + ctl + "_ucHostDesignResize(void* me, const char* ctrlName) {");
            c_.emitLine("    vb6_cls_" + ctl + "* m = (vb6_cls_" + ctl + "*)me;");
            c_.emitLine("    if (!m || !ctrlName) return;");
            // ⚠ 纯 ASCII 字符串字面量: 这段代码跑在 C locale 的 stderr 打印路径上,
            //   非 ASCII 会让 fprintf 截断, 把"最后一行"伪装成崩溃点 (见 MEMORY)。
            for (const std::string& cn : designResizeCtrls) {
                c_.emitLine("    if (strcmp(ctrlName, \"" + cn + "\") == 0) { "
                            + "vb6_" + ctl + "_" + cn + "_Resize(m); return; }");
            }
            c_.emitLine("}");
        }
        // 账 §11.291: UserControl 的**设计期菜单**（.ctl 里的 `Begin VB.Menu ...`）。
        // VB6 里 UC 的菜单不挂在任何菜单栏上，只能靠 `PopupMenu mnuTools` 弹出；
        // RTL 侧因此按“每个顶层菜单一枚 popup HMENU”建模：
        //   · 建树/持有 —— `vb6_<ctl>_MenuInit` 把每个顶层菜单建成 HMENU 写进它的
        //     设计期槽（`vb6_hwnd_mnuTools`），ucHostInit 里调一次（每实例一份）；
        //   · 属性写 —— 子项发 `vb6_SetMenu*((void*)vb6_hwnd_mnuTools, <id>, v)`；
        //     容器自身没有命令 id，登记成 0（RTL 那侧 DeleteMenu(h,0) ＝ 空操作）。
        // 子项 id 与 `emitMenuItem` 同一编号口径（从 1000 起，分隔符不占号）。
        bool ucMenuBuilt291 = false;
        {
            knownMenuItemRootExpr_.clear();
            knownMenuRootExpr_.clear();
            knownMenuContainerItems_.clear();
            auto capOf291 = [](const FrmControl& c) -> std::string {
                std::string cap = c.controlName;
                auto capIt = c.properties.find("Caption");
                if (capIt != c.properties.end() && capIt->second.type == FrmValueType::String) {
                    std::string raw = capIt->second.rawText;
                    if (raw.size() >= 2 && raw.front() == '"' && raw.back() == '"') {
                        cap = raw.substr(1, raw.size() - 2);
                    }
                }
                return cap;
            };
            std::function<void(const FrmControl&, int&, const std::string&, const std::string&)>
                collect291 = [&](const FrmControl& parent, int& mid,
                                 const std::string& rootExpr, const std::string& containerLower) {
                    for (const auto& child : parent.children) {
                        if (capOf291(child) == "-") {
                            // b975 (AnimatedChart): 分隔符不占命令 id (emitMenuItem 发 MF_SEPARATOR、
                            // 不加编号), 但**仍要登记根表达式 + id 0**。此前直接 continue ⇒
                            // `mnuSeperator.Visible = True` 在 makeCtrlHwndArg 里查无此项, 退回
                            // `vb6_hwnd_mnuSeperator` 两参 → vb6_SetMenuVisible(hwnd, val) C2198
                            // "参数太少" (三参签名是 HMENU, menuId, val)。与容器自身同口径 (id 0)。
                            const std::string sl = Symbol::toLower(child.controlName);
                            knownMenuItemRootExpr_[sl] = rootExpr;
                            knownMenuIds_[sl] = 0;
                            continue;
                        }
                        const std::string cl = Symbol::toLower(child.controlName);
                        knownMenuItemRootExpr_[cl] = rootExpr;
                        if (!child.children.empty()) {
                            collect291(child, mid, rootExpr, containerLower);
                        } else {
                            knownMenuIds_[cl] = mid;
                            knownMenuContainerItems_[containerLower].push_back({mid, child.controlName});
                            mid++;
                        }
                    }
                };
            std::vector<const FrmControl*> topMenus291;
            int mid291 = 1000;
            for (const auto& ctrlM : frmDesc.formControl.children) {
                if (ctrlM.controlType != FrmControlType::Menu) continue;
                const std::string cl = Symbol::toLower(ctrlM.controlName);
                const std::string slotExpr = "vb6_hwnd_" + cIdent(ctrlM.controlName);
                knownMenuItemRootExpr_[cl] = slotExpr;
                knownMenuIds_[cl] = 0;      // 容器：无命令 id（写属性＝空操作）
                if (knownMenuRootExpr_.empty()) knownMenuRootExpr_ = slotExpr;
                collect291(ctrlM, mid291, slotExpr, cl);
                topMenus291.push_back(&ctrlM);
            }
            bool anyTop291 = false;
            for (const FrmControl* tm : topMenus291) {
                if (!tm->children.empty()) { anyTop291 = true; break; }
            }
            if (anyTop291) {
                ucMenuBuilt291 = true;
                c_.emitLine("static void vb6_" + ctl + "_MenuInit(void* inst) {");
                c_.emitLine("    vb6_cls_" + ctl + "* me = (vb6_cls_" + ctl + "*)inst;");
                int emitId291 = 1000;
                for (const FrmControl* tm : topMenus291) {
                    if (tm->children.empty()) continue;
                    const std::string pv = "hPopup_" + cIdent(tm->controlName);
                    c_.emitLine("    {");
                    c_.emitLine("    HMENU " + pv + " = CreatePopupMenu();");
                    // ⚠ 不能把容器自身交给 emitMenuItem —— 它会再为容器建一枚 popup
                    // 并 AppendMenu 到自己身上（C2374：同名变量重定义）。容器只是个
                    // 空 popup，直接逐个追加它的子项。
                    for (const auto& ch291 : tm->children) {
                        emitMenuItem(pv, ch291, emitId291);
                    }
                    c_.emitLine("    vb6_hwnd_" + cIdent(tm->controlName)
                                + " = (void*)" + pv + ";");
                    c_.emitLine("    }");
                }
                c_.emitLine("}");
            }
        }
        // ============================================================
        // 账 b722 (第二十一刀): `.ctl` 容器里「设计期子控件(工程内 UC) → 父 UC 处理器」的事件接线
        // ============================================================
        // 缺口: 事件汇此前**只有窗体车道**发与挂 —— 唯一产地 cgen_form_prelude.inc 只遍历
        // .frm 的直接子控件, 挂接点也只有 cgen_form_create_controls.inc / cgen_form_frame_menu.inc。
        // `.ctl` 这一路 (本函数) 只发句柄槽与创建, 没有对应那一份 ⇒ 容器设计面上的工程 UC
        // 子控件 RaiseEvent 出来无人接 ⇒ 父 UC 的 <子控件>_<事件> 处理器是死的。
        //   实证 (本机夹具 tests/b722_uc_input, x86): 顶层臂 UC→窗体全通;
        //   孙辈臂 子UC→父UC 的 `B722-BAR-IN` 从不出现、BARHITS=0。子控件名与处理器大小写
        //   完全一致, 故不是 b675 那类拼写问题, 是接线本身缺失。
        //   PhotoDemon 因果链: pdCommandBarMini.ctl:26 的设计期子控件 cmdOK(pdButton) →
        //   :228 CmdOK_Click 不触发 → :243 RaiseEvent OKClick 不发 →
        //   Dialog_UITheme.cmdBar_OKClick 不执行 → Me.Hide 永不发生 → 对话框关不掉
        //   (b721 已把「隐藏即出口」修好, 但 Hide 这一句根本执行不到)。
        //   ⚠ PD 那一跳**没有 WithEvents 声明**, 靠容器自动接线 (与窗体上的设计期控件同一路)。
        //
        // 为什么不改走 WithEvents 那条路 (cgen_setlet_set_rhs.inc): 那里 §56.48 明写
        // 「源类在 UC 车道 ⇒ 不接线」—— 包装器按值、处理器按地址是既有不一致, 接上线等于把它
        // **接活** ⇒ 运行期拿错指针。本刀走窗体车道同源: 三处 ABI 都问 eventParamByAddress
        // (isUserControl=true), 与 emitEventSink 的 ucLane47 同一答案。
        //
        // 汇的归属: **逐子实例一份、堆上**, 由子实例的 events/eventsOwned 持有, 出厂由子实例
        // 自己的 _Destroy 放手 (cgen_com.cpp 的 §56.48 那一腿) —— 与 §56.48 甲同一形。
        // 不用文件作用域 static 汇: 窗体是单例才可以那么做, 同一枚 .ctl 可被实例化多次
        // (含控件数组), static 汇会让后一个实例把 handler 抢走 ⇒ 事件派发到别人身上 (串台)。
        // 也不给父 UC 结构体加字段: 那会改 sizeof/偏移, 惊动形状断言。
        // thunk 的 handler 收的就是**父实例** me (汇里 handler = 父实例), 处理器体里的 me->… 靠它。
        struct UcKidAttach722 {
            std::string instType;            // vb6_cls_<子 UC>
            std::string sinkType;            // vb6_events_<子 UC>
            std::vector<std::string> lines;  // on<事件> = thunk 的赋值 (以 __kid722 为子实例)
        };
        std::map<std::string, UcKidAttach722> kidAttach722;
        {
            const std::string ctlPrefix722 = "vb6_" + ctl + "_";
            // 处理器存在性判据与窗体车道同一位主人 (frmHasSubDefinition: 行首非注释 + 名后接 '(')
            std::string ownLowCode722;
            if (designerFiles_) {
                for (const auto& kvOwn : *designerFiles_) {
                    if (Symbol::toLower(kvOwn.first) == Symbol::toLower(moduleName_)) {
                        ownLowCode722 = Symbol::toLower(kvOwn.second.codeSection);
                        break;
                    }
                }
            }
            // 递归口径与**创建**那条路逐字对齐 (emitNestedUcKids / 下面顶层循环): 只沿
            // 「工程内 UC」这一支往下走。别的种类 (VB.Frame/PictureBox 等) 在 .ctl 设计面本就
            // 还没有递归创建 (b697 的既有边界), 这里若照样发 thunk 就会发出无人挂接的死函数。
            std::function<void(const FrmControl&)> wire722 = [&](const FrmControl& kid) {
                std::string leaf722;
                const size_t dot722 = kid.controlTypeName.rfind('.');
                if (dot722 != std::string::npos) leaf722 = kid.controlTypeName.substr(dot722 + 1);
                const bool isPuc722 = !leaf722.empty() && !projectClassNameOf(leaf722).empty();
                if (!isPuc722) return;
                const FrmFile* spec722 = findUserControlSpec(kid.controlTypeName);
                if (spec722) {
                    const auto evs722 = parseUcPublicEvents(spec722);
                    const bool isArr722 = kid.index >= 0;
                    const std::string sfx722 = isArr722 ? ("_" + std::to_string(kid.index)) : std::string();
                    UcKidAttach722 att722;
                    att722.instType = "vb6_cls_" + cIdent(leaf722);
                    att722.sinkType = "vb6_events_" + cIdent(leaf722);
                    bool any722 = false;
                    for (const auto& ev722 : evs722) {
                        const std::string hLow722 = Symbol::toLower(kid.controlName + "_" + ev722.name);
                        if (!frmHasSubDefinition(ownLowCode722, hLow722)) continue;
                        any722 = true;
                        ucEventHandlers_.insert(hLow722);
                        const bool hasIdx722 = prepareEventHandlerProc(module, hLow722, ev722.pbyaddr);
                        const std::string fnOrig722 = cIdent(kid.controlName) + "_" + cIdent(ev722.name);
                        // 链接期收口 C (PD §56.65): 调用目标是处理器**声明的拼写**
                        std::string fnTarget722 = handlerDeclaredName(module, hLow722);
                        fnTarget722 = fnTarget722.empty() ? fnOrig722 : cIdent(fnTarget722);
                        const std::string thunk722 = ctlPrefix722 + "evtThunk_" + fnOrig722 + sfx722;
                        emitUcEventThunk(thunk722, ev722, ctlPrefix722 + fnTarget722,
                                         "(vb6_cls_" + ctl + "*)handler",
                                         hasIdx722 && isArr722, kid.index);
                        const std::string cb722 = "vb6_evt_" + cIdent(leaf722) + "_"
                                                + cIdent(ev722.name) + "_cb";
                        att722.lines.push_back("__kid722->events->on" + cIdent(ev722.name)
                                               + " = (" + cb722 + ")" + thunk722 + ";");
                        ucSinkEvents_.insert(ctrlElemKey(kid.controlName, kid.index) + "." + ev722.lowName);
                    }
                    if (any722) kidAttach722[ctrlElemKey(kid.controlName, kid.index)] = att722;
                }
                for (const auto& grand722 : kid.children) wire722(grand722);
            };
            for (const auto& child722 : frmDesc.formControl.children) wire722(child722);
        }
        // 挂接出口只有一处: 子控件**创建之后**就地接 (与窗体车道在 CreateControls 里挂同一时机)。
        // 键与子实例类型都由上面那一处算/拼, 这里只查表 —— 不第二处拼名 (账 #222 的教训)。
        auto emitKidAttach722 = [&](const FrmControl& kid, const std::string& slotExpr) {
            auto it722 = kidAttach722.find(ctrlElemKey(kid.controlName, kid.index));
            if (it722 == kidAttach722.end() || getenv("C3_NO_EVENTS")) return;
            const auto& a722 = it722->second;
            c_.emitLine("    { /* b722: 容器内设计期子控件的事件汇 (逐子实例一份, 归子实例所有) */");
            c_.emitLine("      " + a722.instType + "* __kid722 = (" + a722.instType
                        + "*)vb6_UC_InstanceOf(" + slotExpr + ");");
            c_.emitLine("      if (__kid722) {");
            c_.emitLine("        if (!__kid722->events) __kid722->events = (" + a722.sinkType
                        + "*)vb6_Alloc(sizeof(" + a722.sinkType + "));");
            c_.emitLine("        if (__kid722->events) {");
            c_.emitLine("          __kid722->eventsOwned = __kid722->events;");
            c_.emitLine("          __kid722->events->handler = (void*)me;  /* 处理器体里的 me->… 靠它 */");
            for (const auto& l722 : a722.lines) c_.emitLine("          " + l722);
            c_.emitLine("        }");
            c_.emitLine("      }");
            c_.emitLine("    }");
        };
        // b829/b855: .ctl 设计面 TextBox / PictureBox 的事件接线。
        // - Change 是父窗口收到的 WM_COMMAND/EN_CHANGE，走 desc->designNotify 槽；
        // - 鼠标/键盘事件在子窗口自身 WndProc 里转发（子类化后按窗口反查所属 UC 实例）。
        //   之前这些处理器虽然生成了 C 函数，但从未被挂到设计期子控件上，SnowCalcBox 的
        //   数字校验和 SuperRagButton 的 picButtonMain 点击等事件全是死码。
        // PictureBox 只接鼠标/点击类事件；它没有 Key* / Change 语义，不参与 designNotify。
        std::unordered_map<std::string, std::string> designEditSubMap;
        bool ucHasDesignNotify = false;
        bool ucHasDesignScroll = false;
        {
            struct DesignEditEvtInfo {
                const FrmControl* ctrl = nullptr;
                std::string subProc;
                std::string clickFn, dblFn, keyDownFn, keyPressFn, keyUpFn;
                std::string mouseDownFn, mouseMoveFn, mouseUpFn;
                std::string paintFn;
                std::string changeFn;
            };
            struct DesignScrollEvtInfo {
                const FrmControl* ctrl = nullptr;
                std::string changeFn, scrollFn;
            };
            std::vector<DesignEditEvtInfo> editInfos;
            std::vector<DesignScrollEvtInfo> scrollInfos;
            for (const auto& child : frmDesc.formControl.children) {
                if (child.controlType == FrmControlType::VScrollBar
                    || child.controlType == FrmControlType::HScrollBar) {
                    DesignScrollEvtInfo si;
                    si.ctrl = &child;
                    si.changeFn = eventHandlerFn(child.controlName, "_Change");
                    si.scrollFn = eventHandlerFn(child.controlName, "_Scroll");
                    if (!si.changeFn.empty() || !si.scrollFn.empty()) {
                        ucHasDesignScroll = true;
                        scrollInfos.push_back(std::move(si));
                    }
                }
            }
            for (const auto& child : frmDesc.formControl.children) {
                const bool isPicB = child.controlType == FrmControlType::PictureBox;
                const bool isImg  = child.controlType == FrmControlType::Image;
                const bool isDg   = child.controlType == FrmControlType::DataGrid;
                if (child.controlType != FrmControlType::TextBox && !isPicB && !isImg && !isDg) continue;
                DesignEditEvtInfo ei;
                ei.ctrl = &child;
                // b934: 设计面 Image (.ctl 的 Thumb 等) 的鼠标/点击事件与 PictureBox 同口径接线.
                // b955: 设计面 DataGrid (GridCombo.ctl 的 DataGridCntl) 的 MouseMove/MouseDown
                // 等事件同样接线, 否则悬停行不会写入 SelBookmarks.
                ei.subProc = "vb6_" + ctl + (isPicB ? "_ucDesignPicProc_"
                                                   : (isImg ? "_ucDesignImgProc_"
                                                            : (isDg ? "_ucDesignGridProc_" : "_ucDesignEditProc_")))
                             + cIdent(child.controlName);
                ei.clickFn = eventHandlerFn(child.controlName, "_Click");
                ei.dblFn = eventHandlerFn(child.controlName, "_DblClick");
                if (!isPicB && !isImg) {
                    ei.keyDownFn = eventHandlerFn(child.controlName, "_KeyDown");
                    ei.keyPressFn = eventHandlerFn(child.controlName, "_KeyPress");
                    ei.keyUpFn = eventHandlerFn(child.controlName, "_KeyUp");
                }
                ei.mouseDownFn = eventHandlerFn(child.controlName, "_MouseDown");
                ei.mouseMoveFn = eventHandlerFn(child.controlName, "_MouseMove");
                ei.mouseUpFn = eventHandlerFn(child.controlName, "_MouseUp");
                if (isPicB) ei.paintFn = eventHandlerFn(child.controlName, "_Paint");
                if (!isPicB && !isImg && !isDg) ei.changeFn = eventHandlerFn(child.controlName, "_Change");
                // 设计期 PictureBox 的 AutoRedraw=True 也要装子类化: ARDC 记忆位图
                // 需要 WM_PAINT 里整幅 BitBlt 上屏 (与 .frm 的 vb6_ImageSubclassProc 同口径),
                // 否则没有鼠标事件的 AutoRedraw 设计子控件也画不出来。
                bool picAutoRedraw = false;
                if (isPicB) {
                    auto arIt = child.properties.find("AutoRedraw");
                    if (arIt != child.properties.end() && arIt->second.intValue != 0) picAutoRedraw = true;
                }
                const bool hasSub = !ei.clickFn.empty() || !ei.dblFn.empty()
                    || !ei.keyDownFn.empty() || !ei.keyPressFn.empty() || !ei.keyUpFn.empty()
                    || !ei.mouseDownFn.empty() || !ei.mouseMoveFn.empty() || !ei.mouseUpFn.empty()
                    || !ei.paintFn.empty() || picAutoRedraw;
                if (hasSub) designEditSubMap[child.controlName] = ei.subProc;
                if (hasSub || !ei.changeFn.empty()) editInfos.push_back(std::move(ei));
            }
            if (!editInfos.empty() || !scrollInfos.empty()) {
                c_.emitLine("extern int32_t vb6_UC_DesignCtrlOwner(const void* hwnd, void** outInst, const char** outName);");
                c_.emitLine("extern void vb6_InstallControlSubclass(void* hwnd, void* subclassProc);");
                std::set<std::string> emittedDesignSubProcs;
                for (const auto& ei : editInfos) {
                    const bool hasSub = designEditSubMap.count(ei.ctrl->controlName) != 0;
                    if (hasSub) {
                        if (!emittedDesignSubProcs.insert(ei.subProc).second) continue;  // 控件数组共用同形回调
                        const std::string clsPtr = "(vb6_cls_" + ctl + "*)";
                        const std::string arrIdxArg = ei.ctrl->index >= 0
                            ? ("&(int16_t){" + std::to_string(ei.ctrl->index) + "}, ") : std::string();
                        const bool designArrH = ei.ctrl->index >= 0;
                        const bool designIsGrid = ei.ctrl && ei.ctrl->controlType == FrmControlType::DataGrid;
                        c_.emitLine("static LRESULT CALLBACK " + ei.subProc + "(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {");
                        if (ei.ctrl->controlType == FrmControlType::PictureBox) {
                            // AutoRedraw 的 PictureBox: .hdc 是常驻记忆位图, WM_PAINT /
                            // WM_PRINTCLIENT 必须把整幅 ARDC 贴回屏幕 (与 .frm 的
                            // vb6_ImageSubclassProc 同一语义), 否则 Refresh 后的默认
                            // STATIC 擦底会把 ImageList.Draw / TextOut 的内容全部抹掉。
                            c_.emitLine("    if (msg == WM_PAINT) {");
                            c_.emitLine("        HDC vb6_ard = (HDC)GetPropW(hwnd, L\"VB6_AutoRedrawDC\");");
                            c_.emitLine("        if (vb6_ard) { PAINTSTRUCT vb6_ps; HDC vb6_hdc = BeginPaint(hwnd, &vb6_ps);");
                            c_.emitLine("            if (vb6_hdc) { RECT vb6_rc; GetClientRect(hwnd, &vb6_rc); BitBlt(vb6_hdc, 0, 0, vb6_rc.right, vb6_rc.bottom, vb6_ard, 0, 0, SRCCOPY); }");
                            c_.emitLine("            EndPaint(hwnd, &vb6_ps); return 0; }");
                            c_.emitLine("    }");
                            c_.emitLine("    if (msg == WM_PRINTCLIENT && wp) { HDC vb6_ard = (HDC)GetPropW(hwnd, L\"VB6_AutoRedrawDC\");");
                            c_.emitLine("        if (vb6_ard) { RECT vb6_rc; GetClientRect(hwnd, &vb6_rc); BitBlt((HDC)wp, 0, 0, vb6_rc.right, vb6_rc.bottom, vb6_ard, 0, 0, SRCCOPY); return 0; } }");
                        }
                        // b955: 设计面 PictureBox 的 _Paint 事件 (与 .frm 控件 _Paint 同口径):
                        // 先 BeginPaint 并把 DC 放进 VB6_PaintDC, 转调下层自绘 (底色/图片),
                        // 再抬用户 _Paint —— 这样 GridCombo.ctl 的 PictCtl_Paint 在首次
                        // WM_PAINT 就会画下拉箭头, 不再等激活/点击才出现。
                        if (!ei.paintFn.empty() && ei.ctrl->controlType == FrmControlType::PictureBox) {
                            c_.emitLine("    if (msg == WM_PAINT) {");
                            c_.emitLine("        PAINTSTRUCT vb6_ps; HDC vb6_hdc = BeginPaint(hwnd, &vb6_ps);");
                            c_.emitLine("        if (vb6_hdc) {");
                            c_.emitLine("            SetPropW(hwnd, L\"VB6_PaintDC\", (HANDLE)vb6_hdc);");
                            c_.emitLine("            { WNDPROC vb6_below = (WNDPROC)vb6_GetOriginalWndProc((void*)hwnd);");
                            c_.emitLine("              if (vb6_below) CallWindowProcW(vb6_below, hwnd, msg, wp, lp); }");
                            c_.emitLine("            void* vb6_inst = NULL;");
                            c_.emitLine("            if (vb6_UC_DesignCtrlOwner((void*)hwnd, &vb6_inst, NULL) && vb6_inst)");
                            c_.emitLine("                " + ei.paintFn + "(" + clsPtr + "vb6_inst"
                                        + (designArrH ? ", &(int16_t){" + std::to_string(ei.ctrl->index) + "}" : "") + ");");
                            c_.emitLine("            RemovePropW(hwnd, L\"VB6_PaintDC\");");
                            c_.emitLine("        }");
                            c_.emitLine("        EndPaint(hwnd, &vb6_ps);");
                            c_.emitLine("        return 0;");
                            c_.emitLine("    }");
                            c_.emitLine("    if (msg == WM_PRINTCLIENT && wp) {");
                            c_.emitLine("        SetPropW(hwnd, L\"VB6_PaintDC\", (HANDLE)wp);");
                            c_.emitLine("        { WNDPROC vb6_below = (WNDPROC)vb6_GetOriginalWndProc((void*)hwnd);");
                            c_.emitLine("          if (vb6_below) CallWindowProcW(vb6_below, hwnd, msg, wp, lp); }");
                            c_.emitLine("        void* vb6_inst = NULL;");
                            c_.emitLine("        if (vb6_UC_DesignCtrlOwner((void*)hwnd, &vb6_inst, NULL) && vb6_inst)");
                            c_.emitLine("            " + ei.paintFn + "(" + clsPtr + "vb6_inst"
                                        + (designArrH ? ", &(int16_t){" + std::to_string(ei.ctrl->index) + "}" : "") + ");");
                            c_.emitLine("        RemovePropW(hwnd, L\"VB6_PaintDC\");");
                            c_.emitLine("        return 0;");
                            c_.emitLine("    }");
                        }
                        c_.emitLine("    void* vb6_inst = NULL;");
                        c_.emitLine("    if (vb6_UC_DesignCtrlOwner((void*)hwnd, &vb6_inst, NULL) && vb6_inst) {");
                        if (!ei.mouseDownFn.empty() || !ei.mouseUpFn.empty() || !ei.mouseMoveFn.empty()) {
                            c_.emitLine("        if (msg == WM_LBUTTONDOWN || msg == WM_RBUTTONDOWN || msg == WM_MBUTTONDOWN) {");
                            c_.emitLine("            int16_t vb6_button = (msg == WM_LBUTTONDOWN) ? 1 : ((msg == WM_RBUTTONDOWN) ? 2 : 4);");
                            c_.emitLine("            int16_t vb6_shift = 0; if (wp & MK_SHIFT) vb6_shift |= 1; if (wp & MK_CONTROL) vb6_shift |= 2; if (GetKeyState(VK_MENU) & 0x8000) vb6_shift |= 4;");
                            c_.emitLine("            int32_t vb6_sm = vb6_ContainerScaleMode((void*)GetParent(hwnd));");
                            c_.emitLine("            float vb6_x = (float)vb6_ScalePxToUser((double)(int16_t)LOWORD(lp), vb6_sm, 0), vb6_y = (float)vb6_ScalePxToUser((double)(int16_t)HIWORD(lp), vb6_sm, 1);");
                            if (!ei.mouseDownFn.empty())
                                c_.emitLine("            " + ei.mouseDownFn + "(" + clsPtr + "vb6_inst, " + arrIdxArg + "&vb6_button, &vb6_shift, &vb6_x, &vb6_y);");
                            if (!designIsGrid && (!ei.mouseMoveFn.empty() || !ei.mouseUpFn.empty()))
                                c_.emitLine("            SetCapture(hwnd);  /* b934: 按住后拖出子窗仍持续收 Move/Up */");
                            c_.emitLine("        }");
                        }
                        if (!ei.mouseMoveFn.empty()) {
                            c_.emitLine("        if (msg == WM_MOUSEMOVE) {");
                            c_.emitLine("            int16_t vb6_button = 0; if (wp & MK_LBUTTON) vb6_button |= 1; if (wp & MK_RBUTTON) vb6_button |= 2; if (wp & MK_MBUTTON) vb6_button |= 4;");
                            c_.emitLine("            int16_t vb6_shift = 0; if (wp & MK_SHIFT) vb6_shift |= 1; if (wp & MK_CONTROL) vb6_shift |= 2; if (GetKeyState(VK_MENU) & 0x8000) vb6_shift |= 4;");
                            c_.emitLine("            int32_t vb6_sm = vb6_ContainerScaleMode((void*)GetParent(hwnd));");
                            c_.emitLine("            float vb6_x = (float)vb6_ScalePxToUser((double)(int16_t)LOWORD(lp), vb6_sm, 0), vb6_y = (float)vb6_ScalePxToUser((double)(int16_t)HIWORD(lp), vb6_sm, 1);");
                            c_.emitLine("            " + ei.mouseMoveFn + "(" + clsPtr + "vb6_inst, " + arrIdxArg + "&vb6_button, &vb6_shift, &vb6_x, &vb6_y);");
                            c_.emitLine("        }");
                        }
                        if (!ei.mouseUpFn.empty() || !ei.clickFn.empty() || !ei.mouseMoveFn.empty()) {
                            c_.emitLine("        if (msg == WM_LBUTTONUP || msg == WM_RBUTTONUP || msg == WM_MBUTTONUP) {");
                            c_.emitLine("            int16_t vb6_button = (msg == WM_LBUTTONUP) ? 1 : ((msg == WM_RBUTTONUP) ? 2 : 4);");
                            c_.emitLine("            int16_t vb6_shift = 0; if (wp & MK_SHIFT) vb6_shift |= 1; if (wp & MK_CONTROL) vb6_shift |= 2; if (GetKeyState(VK_MENU) & 0x8000) vb6_shift |= 4;");
                            c_.emitLine("            int32_t vb6_sm = vb6_ContainerScaleMode((void*)GetParent(hwnd));");
                            c_.emitLine("            float vb6_x = (float)vb6_ScalePxToUser((double)(int16_t)LOWORD(lp), vb6_sm, 0), vb6_y = (float)vb6_ScalePxToUser((double)(int16_t)HIWORD(lp), vb6_sm, 1);");
                            if (!ei.mouseUpFn.empty())
                                c_.emitLine("            " + ei.mouseUpFn + "(" + clsPtr + "vb6_inst, " + arrIdxArg + "&vb6_button, &vb6_shift, &vb6_x, &vb6_y);");
                            if (!ei.clickFn.empty())
                                c_.emitLine("            if (msg == WM_LBUTTONUP) " + ei.clickFn + "(" + clsPtr + "vb6_inst" + (designArrH ? ", " + arrIdxArg.substr(0, arrIdxArg.size() - 2) : "") + ");");
                            /* b956: DataGrid/ActiveX 自己管理鼠标捕获 (ComBoxGrid 下拉 SetCapture
                               + WM_CAPTURECHANGED -> HideDropDown)，设计面事件层不得自动 ReleaseCapture，
                               否则松手就会把刚打开的下拉列表关掉。 */
                            if (!designIsGrid)
                                c_.emitLine("            if (GetCapture() == hwnd) ReleaseCapture();  /* b934 */");
                            c_.emitLine("        }");
                        }
                        if (!ei.dblFn.empty()) {
                            c_.emitLine("        if (msg == WM_LBUTTONDBLCLK) " + ei.dblFn + "(" + clsPtr + "vb6_inst" + (designArrH ? ", " + arrIdxArg.substr(0, arrIdxArg.size() - 2) : "") + ");");
                        }
                        if (!ei.keyDownFn.empty() || !ei.keyUpFn.empty()) {
                            if (!ei.keyDownFn.empty())
                                c_.emitLine("        if (msg == WM_KEYDOWN) { int16_t kc = (int16_t)wp; int16_t sh = 0; if (GetKeyState(VK_SHIFT) & 0x8000) sh |= 1; if (GetKeyState(VK_CONTROL) & 0x8000) sh |= 2; if (GetKeyState(VK_MENU) & 0x8000) sh |= 4; " + ei.keyDownFn + "(" + clsPtr + "vb6_inst, " + arrIdxArg + "&kc, &sh); }");
                            if (!ei.keyUpFn.empty())
                                c_.emitLine("        if (msg == WM_KEYUP) { int16_t kc = (int16_t)wp; int16_t sh = 0; if (GetKeyState(VK_SHIFT) & 0x8000) sh |= 1; if (GetKeyState(VK_CONTROL) & 0x8000) sh |= 2; if (GetKeyState(VK_MENU) & 0x8000) sh |= 4; " + ei.keyUpFn + "(" + clsPtr + "vb6_inst, " + arrIdxArg + "&kc, &sh); }");
                        }
                        if (!ei.keyPressFn.empty()) {
                            c_.emitLine("        if (msg == WM_CHAR) {");
                            c_.emitLine("            int16_t vb6_keyascii = (int16_t)(unsigned char)wp;");
                            c_.emitLine("            " + ei.keyPressFn + "(" + clsPtr + "vb6_inst, " + arrIdxArg + "&vb6_keyascii);");
                            c_.emitLine("            if (vb6_keyascii == 0) return 0;");
                            c_.emitLine("            wp = (WPARAM)(unsigned char)vb6_keyascii;");
                            c_.emitLine("        }");
                        }
                        c_.emitLine("    }");
                        c_.emitLine("    WNDPROC vb6_orig = (WNDPROC)vb6_GetOriginalWndProc((void*)hwnd);");
                        c_.emitLine("    if (vb6_orig) return CallWindowProcW(vb6_orig, hwnd, msg, wp, lp);");
                        c_.emitLine("    return DefWindowProcW(hwnd, msg, wp, lp);");
                        c_.emitLine("}");
                    }
                }
                bool anyChange = false;
                for (const auto& ei : editInfos) if (!ei.changeFn.empty()) anyChange = true;
                ucHasDesignNotify = anyChange;
                if (anyChange) {
                    c_.emitLine("static void vb6_" + ctl + "_ucHostDesignNotify(void* me, void* hwndChild, int32_t notifyCode) {");
                    c_.emitLine("    (void)me;");
                    c_.emitLine("    if (notifyCode != 0x0300 || !hwndChild) return;  /* EN_CHANGE */");
                    c_.emitLine("    void* vb6_owner = NULL; const char* vb6_name = NULL;");
                    c_.emitLine("    if (!vb6_UC_DesignCtrlOwner(hwndChild, &vb6_owner, &vb6_name) || !vb6_owner || !vb6_name) return;");
                    for (const auto& ei : editInfos) {
                        if (ei.changeFn.empty()) continue;
                        c_.emitLine("    if (strcmp(vb6_name, \"" + ei.ctrl->controlName + "\") == 0) { "
                                    + ei.changeFn + "((vb6_cls_" + ctl + "*)vb6_owner"
                                    + (ei.ctrl->index >= 0 ? ", &(int16_t){" + std::to_string(ei.ctrl->index) + "}" : std::string())
                                    + "); return; }");
                    }
                    c_.emitLine("}");
                }
                if (!scrollInfos.empty()) {
                    c_.emitLine("static void vb6_" + ctl + "_ucHostDesignScroll(void* me, void* hwndChild, int32_t scrollCode) {");
                    c_.emitLine("    (void)me;");
                    c_.emitLine("    if (!hwndChild) return;");
                    c_.emitLine("    void* vb6_owner = NULL; const char* vb6_name = NULL;");
                    c_.emitLine("    if (!vb6_UC_DesignCtrlOwner(hwndChild, &vb6_owner, &vb6_name) || !vb6_owner || !vb6_name) return;");
                    for (const auto& si : scrollInfos) {
                        c_.emitLine("    if (strcmp(vb6_name, \"" + si.ctrl->controlName + "\") == 0) {");
                        if (!si.scrollFn.empty() && !si.changeFn.empty()) {
                            c_.emitLine("        if (scrollCode == 4 || scrollCode == 5) " + si.scrollFn
                                        + "((vb6_cls_" + ctl + "*)vb6_owner);");
                            c_.emitLine("        else " + si.changeFn + "((vb6_cls_" + ctl + "*)vb6_owner);");
                        } else if (!si.scrollFn.empty()) {
                            c_.emitLine("        if (scrollCode == 4 || scrollCode == 5) " + si.scrollFn
                                        + "((vb6_cls_" + ctl + "*)vb6_owner);");
                        } else if (!si.changeFn.empty()) {
                            c_.emitLine("        " + si.changeFn + "((vb6_cls_" + ctl + "*)vb6_owner);");
                        }
                        c_.emitLine("        return;");
                        c_.emitLine("    }");
                    }
                    c_.emitLine("}");
                }
            }
        }
        c_.emitLine("static void vb6_" + ctl + "_ucHostInit(void* me) {");
        // Fix <vbeclipse> 2026-10-12 (账 #257 第十二层): 入口消费"跳过 InitProperties"标志。
        // 必须放在**函数第一句**(设计子控件创建之前): 标志是给"本实例"的, 而本函数随后
        // 会为设计子控件再调 vb6_UC_CreateDesign*→HostCreate, 那些实例要按原行为跑
        // InitProperties (Fix 112d: ucProgressCircular 的 m_PF_Colors 等靠它 ReDim)。
        c_.emitLine("    int vb6_uc_skipIP = vb6_UC_SkipInitPropsConsume();");
        // czUI fix: 设计器子控件 (.ctl 设计面上的 TextBox 等) 属于每个实例 —
        // 逐实例创建真实子窗口 (此前 vb6_hwnd_txtEmbed 恒为 NULL, TextBox 内容
        // 与占位文本全部丢失)。必须在 Initialize/InitProperties **之前**创建:
        // VB6 语义是设计器控件先于一切生命周期代码存在; 否则后创建实例的
        // InitProperties→ConfigureForType(Case Else 隐藏 txtEmbed) 会通过全局
        // 句柄把上一个实例的 edit 隐藏掉 (czTextBox1 空白的根因)。
        // Timer 等暂不实例化 (相关 API 对 NULL 安全)。
        const bool noKids = getenv("C3_NO_DESIGNKIDS") != nullptr;
        // 第二项是这枚孩子**实际的句柄表达式**: 普通孩子是 `vb6_hwnd_<名>`, 数组孩子是
        // `vb6_CtrlArr_GetAt(&vb6_arr_<名>, idx)` —— 后者没有 vb6_hwnd_ 槽 (声明侧
        // emitControlHandleDecls 对数组只发 vb6_arr_)。
        std::vector<std::pair<const FrmControl*, std::string>> madeKids;
        // 账 (PD 冒烟 2026-12-08, run 47927301050): **孙辈**工程 UC 的实际创建。
        // 本循环只遍历顶层 children，而 `pdNavigator.pnlAnimation`(pdContainer) 里的
        // btnPlay/sldFrame、`pdCanvas.pnlNoImages` 里的 lblTitle/cmdStart/… 都是孙辈：
        // 句柄只有全局声明、从不赋值 ⇒ `sldFrame.UpdateAgainstCurrentTheme` 拿到 NULL 实例
        // → 读 NULL+0x9c (0xC0000005)。这里按「父容器槽」逐层递归建宿主子窗 —— 父窗必须
        // 是容器自己 (与 .frm 的 frame_menu 同口径)，不能再用 vb6_UserControl_hWnd。
        // 数组孙辈 (Index 0..n) 走 InIdx + vb6_CtrlArr_SetAt；标准控件孙辈不补 (PD 语料
        // 里孙辈 100% 是工程 UC，.pag 的 VB.* 孙辈保持旧行为 ⇒ 发码零漂移)。
        std::function<void(const FrmControl&, const std::string&)> emitNestedUcKids =
            [&](const FrmControl& kid, const std::string& parentSlot) {
                std::string kidLeaf;
                const size_t kidDot = kid.controlTypeName.rfind('.');
                if (kidDot != std::string::npos) kidLeaf = kid.controlTypeName.substr(kidDot + 1);
                const bool isPucKid = !kidLeaf.empty() && !projectClassNameOf(kidLeaf).empty();
                if (!isPucKid) return;
                auto kprop = [&](const char* k, int defv) -> int {
                    auto itc = kid.properties.find(k);
                    return itc != kid.properties.end() ? (int)itc->second.intValue : defv;
                };
                std::string tn = kid.controlTypeName;
                for (char& ch : tn) { if (ch == '"' || ch == '\\') ch = ' '; }
                std::string kidLower = kid.controlName;
                std::transform(kidLower.begin(), kidLower.end(), kidLower.begin(), ::tolower);
                const bool isArr = knownControlArrays_.count(kidLower) != 0;
                const int idx = kid.index >= 0 ? kid.index : 0;
                std::string slot;
                if (!noKids) {
                    // 参数序与 RTL 原型一致: (typeName, ctrlName, left, top, width, height, parent[, index])
                    const std::string geo = std::to_string(kprop("Left", 0)) + ", "
                        + std::to_string(kprop("Top", 0)) + ", "
                        + std::to_string(kprop("Width", 2000)) + ", "
                        + std::to_string(kprop("Height", 1500)) + ", "
                        + parentSlot;
                    if (isArr) {
                        c_.emitLine("    { void* vb6_uc_h = vb6_UC_CreateDesignUserControlInIdx(\""
                            + tn + "\", \"" + cIdent(kid.controlName) + "_" + std::to_string(idx) + "\", "
                            + geo + ", " + std::to_string(idx) + ");");
                        c_.emitLine("  vb6_CtrlArr_SetAt(&vb6_arr_" + cIdent(kid.controlName) + ", "
                            + std::to_string(idx) + ", vb6_uc_h); }");
                        slot = "vb6_CtrlArr_GetAt(&vb6_arr_" + cIdent(kid.controlName) + ", "
                             + std::to_string(idx) + ")";
                    } else {
                        slot = "vb6_hwnd_" + cIdent(kid.controlName);
                        c_.emitLine("    " + slot + " = vb6_UC_CreateDesignUserControlIn(\""
                            + tn + "\", \"" + kid.controlName + "\", "
                            + geo + ");");
                    }
                    emitDesignerStateProps(kid, slot);
                    emitKidAttach722(kid, slot);   // 账 b722: 孙辈工程 UC 的事件同样接给本模块的 me
                    emitNestedUcBagReplay(kid, slot, "    ");
                } else if (isArr) {
                    slot = "vb6_CtrlArr_GetAt(&vb6_arr_" + cIdent(kid.controlName) + ", "
                         + std::to_string(idx) + ")";
                } else {
                    slot = "vb6_hwnd_" + cIdent(kid.controlName);
                }
                for (const auto& grand : kid.children) emitNestedUcKids(grand, slot);
            };
        // 标准容器 (PictureBox 等) 内嵌的标准子控件 + 工程 UC 孙辈统一递归创建。
        // 例: MyMultiTextBox.ctl 的 Panel(PictureBox) 里 authored 的 Combo1、
        // TxtShow(0)/lblTitle(0)/InterfaceImage*(0)/mbnClose(0)/mbnCopy(0) 模板。
        std::function<void(const FrmControl&, const std::string&)> emitNestedStdKids =
            [&](const FrmControl& kid, const std::string& parentSlot) {
                auto kprop = [&](const char* k, int defv) -> int {
                    auto itc = kid.properties.find(k);
                    return itc != kid.properties.end() ? (int)itc->second.intValue : defv;
                };
                std::string kidLeaf;
                const size_t kidDot = kid.controlTypeName.rfind('.');
                if (kidDot != std::string::npos) kidLeaf = kid.controlTypeName.substr(kidDot + 1);
                const bool isPucKid = !kidLeaf.empty() && !projectClassNameOf(kidLeaf).empty();
                if (isPucKid) {
                    emitNestedUcKids(kid, parentSlot);
                    return;
                }
                std::string kidLower = kid.controlName;
                std::transform(kidLower.begin(), kidLower.end(), kidLower.begin(), ::tolower);
                const bool isArr = knownControlArrays_.count(kidLower) != 0;
                const int idx = kid.index >= 0 ? kid.index : 0;
                const std::string geo = std::to_string(kprop("Left", 0)) + ", "
                    + std::to_string(kprop("Top", 0)) + ", "
                    + std::to_string(kprop("Width", 2000)) + ", "
                    + std::to_string(kprop("Height", 1500)) + ", " + parentSlot;
                std::string slot;
                bool madeKid = false;
                auto emitInCreator = [&](const std::string& creatorCall) {
                    if (noKids) {
                        slot = isArr ? ("vb6_CtrlArr_GetAt(&vb6_arr_" + cIdent(kid.controlName)
                                      + ", " + std::to_string(idx) + ")")
                                     : ("vb6_hwnd_" + cIdent(kid.controlName));
                        return;
                    }
                    if (isArr) {
                        c_.emitLine("    { void* vb6_kid_h = " + creatorCall + ";");
                        c_.emitLine("  vb6_CtrlArr_SetAt(&vb6_arr_" + cIdent(kid.controlName) + ", "
                                    + std::to_string(idx) + ", vb6_kid_h); }");
                        slot = "vb6_CtrlArr_GetAt(&vb6_arr_" + cIdent(kid.controlName) + ", "
                             + std::to_string(idx) + ")";
                    } else {
                        slot = "vb6_hwnd_" + cIdent(kid.controlName);
                        c_.emitLine("    " + slot + " = " + creatorCall + ";");
                    }
                    madeKid = true;
                };
                if (kid.controlType == FrmControlType::TextBox) {
                    emitInCreator("vb6_UC_CreateDesignEditIn(" + geo + ", "
                                  + std::to_string(kprop("MultiLine", 0)) + ", "
                                  + std::to_string(kprop("Locked", 0)) + ")");
                } else if (kid.controlType == FrmControlType::PictureBox) {
                    emitInCreator("vb6_UC_CreateDesignPictureIn(" + geo + ")");
                } else if (kid.controlType == FrmControlType::Label) {
                    emitInCreator("vb6_UC_CreateDesignLabelIn(" + geo + ", "
                                  + std::to_string(kprop("Alignment", 0)) + ", "
                                  + std::to_string(kprop("AutoSize", 0)) + ")");
                } else if (kid.controlType == FrmControlType::Image) {
                    emitInCreator("vb6_UC_CreateDesignImageIn(" + geo + ")");
                } else if (kid.controlType == FrmControlType::ComboBox) {
                    emitInCreator("vb6_UC_CreateDesignComboIn(" + geo + ", "
                                  + std::to_string(kprop("Style", 0)) + ")");
                } else {
                    return;
                }
                if (madeKid) {
                    emitDesignerStateProps(kid, slot);
                    emitDesignerScaleModeProp(kid, slot);
                    auto bcIt = kid.properties.find("BackColor");
                    if (bcIt != kid.properties.end() && bcIt->second.type == FrmValueType::Integer)
                        c_.emitLine("vb6_SetControlBackColor((void*)" + slot + ", "
                                    + std::to_string((int)bcIt->second.intValue)
                                    + ");  /* design BackColor */");
                    auto bsIt = kid.properties.find("BackStyle");
                    if (bsIt != kid.properties.end() && bsIt->second.type == FrmValueType::Integer
                        && bsIt->second.intValue == 0)
                        c_.emitLine("vb6_SetLabelBackStyle((void*)" + slot + ", 0);  /* design BackStyle=Transparent */");
                    auto fcIt = kid.properties.find("ForeColor");
                    if (fcIt != kid.properties.end() && fcIt->second.type == FrmValueType::Integer)
                        c_.emitLine("vb6_SetControlForeColor((void*)" + slot + ", "
                                    + std::to_string((int)fcIt->second.intValue)
                                    + ");  /* design ForeColor */");
                    madeKids.push_back({ &kid, slot });
                }
                /* b934: 统一按 .ctl 声明顺序创建; 声明顺序 z-order (先声明者在上)
                 * 由 RTL 的 vb6_DeclZOrderBegin/Note 模式维护, 不再靠反序创建抵消. */
                for (const auto& sub : kid.children)
                    emitNestedStdKids(sub, slot);
            };
        for (const auto& child : frmDesc.formControl.children) {
            auto iprop = [&](const char* k, int defv) -> int {
                auto itc = child.properties.find(k);
                return itc != child.properties.end() ? (int)itc->second.intValue : defv;
            };
            bool madeKid = false;
            // 这枚孩子创建后**取句柄用的表达式**。默认是常规槽; 工程 UC 数组在下面分支里
            // 改写成 CtrlArr_GetAt (数组没有 vb6_hwnd_ 槽)。
            std::string kidHwndExpr = "vb6_hwnd_" + cIdent(child.controlName);
            // 账 §56.67: **工程内 UC 类型的限定名**必须先按工程类判，再按控件类型判。
            // 实证 (PhotoDemon)：`pdCanvas.ctl:188` 的设计子控件写的是
            //   `Begin PhotoDemon.pdStatusBar StatusBar`
            // 而 parseControlType 是按**裸名子串**分类的 ⇒ "statusbar" 命中原生
            // StatusBar 分支 ⇒ 既不走下面那道「Unknown + 带点」的工程 UC 分支，也没有任何
            // 原生分支认领 ⇒ 整条创建语句不发，只留下 `static void* vb6_hwnd_StatusBar = NULL;`。
            // 运行时 pdCanvas.GetZoomDropDownReference 里那句
            //   `vb6_ComGetObjectProp(vb6_hwnd_StatusBar, ...)`
            // 于是拿到 NULL ⇒ 晚绑定未命中 ⇒ Nothing ⇒ 下一步 pdDropDown_SetAutomaticRedraws
            // 读 0x54 崩 (冒烟 47754643086 的 [PDSITE-B] recv=00000000 就是这一格)。
            // 同一形状还会误伤 pdTreeviewOD / pdSlider 这类名字：都是「工程内 .ctl 的叶子名
            // 恰好含第三方类型子串」。判据用工程类名表 (projectClassNameOf)，与 mapTypeRef 同源。
            const std::string childTypeLeaf = [&]() -> std::string {
                const std::string& tn0 = child.controlTypeName;
                const size_t dot0 = tn0.rfind('.');
                return dot0 == std::string::npos ? std::string() : tn0.substr(dot0 + 1);
            }();
            const bool isProjectUcChild = !childTypeLeaf.empty()
                && !projectClassNameOf(childTypeLeaf).empty();
            if (!noKids && isProjectUcChild) {
                std::string tn = child.controlTypeName;
                for (char& ch : tn) { if (ch == '"' || ch == '\\') ch = ' '; }
                const std::string childLower = Symbol::toLower(child.controlName);
                // 账 (PD 冒烟 2026-12-08, run 47971578009): **.ctl 设计面的工程 UC 控件数组**。
                // 声明侧 (emitControlHandleDecls) 对数组只发 `static vb6_CtrlArr vb6_arr_<名>`,
                // 不发 vb6_hwnd_<名>; 而这里原先无条件走 CreateDesignUserControl 并写
                // `vb6_hwnd_<名>` (展开成按实例的设计槽) —— 同一形状的 N 枚元素互相覆盖,
                // vb6_arr_ 一次都没 SetAt ⇒ 引用 `ctl(0)` 发成 CtrlArr_GetAt → NULL →
                // UC_InstanceOf(NULL) → NULL → 方法体读 NULL+0x20 崩。
                // PhotoDemon pdStatusBar.ctl 的 lblCoordinates(0..1) 就是这一形 (run 47971578009
                // 的 0xC0000005 @ pdLabel_UpdateAgainstCurrentTheme+0x20, ecx=0)。
                if (knownControlArrays_.count(childLower)) {
                    const int idx = child.index >= 0 ? child.index : 0;
                    c_.emitLine("    { void* vb6_uc_h = vb6_UC_CreateDesignUserControlInIdx(\""
                        + tn + "\", \"" + cIdent(child.controlName) + "_" + std::to_string(idx) + "\", "
                        + std::to_string(iprop("Left", 0)) + ", " + std::to_string(iprop("Top", 0)) + ", "
                        + std::to_string(iprop("Width", 2000)) + ", " + std::to_string(iprop("Height", 1500))
                        + ", vb6_UserControl_hWnd, " + std::to_string(idx) + ");");
                    c_.emitLine("  vb6_CtrlArr_SetAt(&vb6_arr_" + cIdent(child.controlName) + ", "
                        + std::to_string(idx) + ", vb6_uc_h); }");
                    kidHwndExpr = "vb6_CtrlArr_GetAt(&vb6_arr_" + cIdent(child.controlName) + ", "
                        + std::to_string(idx) + ")";
                } else {
                    c_.emitLine("    vb6_hwnd_" + cIdent(child.controlName) + " = vb6_UC_CreateDesignUserControl("
                        + "\"" + tn + "\", \"" + child.controlName + "\", "
                        + std::to_string(iprop("Left", 0)) + ", " + std::to_string(iprop("Top", 0)) + ", "
                        + std::to_string(iprop("Width", 2000)) + ", " + std::to_string(iprop("Height", 1500)) + ");");
                }
                madeKid = true;
                emitKidAttach722(child, kidHwndExpr);   // 账 b722
                for (const auto& grand : child.children)
                    emitNestedUcKids(grand, kidHwndExpr);
            } else if (!noKids && child.controlType == FrmControlType::ImageList) {
                // 账 b854 (KafraDesk RagButtonResource.ImageResource): .ctl 设计面的
                // 无窗口 ImageList 之前落进「什么也不建」——槽恒 NULL，ImageResource
                // 返回 Nothing，所有 SuperRagButton 走 ListImages(...).Draw 全部 latebind miss。
                // 与 .frm 路 (cgen_form_create_controls.inc C29-3) 同口径：按 ImageWidth/
                // ImageHeight 建原生 ImageList，再把 .ctx 里的设计期 ListImage 字节灌进去。
                // `vb6_com_X` 是文件级槽（多实例共享同一份设计图资源，够用且避免重复创建）。
                std::string ilSlot = "vb6_com_" + cIdent(child.controlName);
                imageListVars_.insert(child.controlName);
                int ilW = iprop("ImageWidth", 0);
                int ilH = iprop("ImageHeight", 0);
                c_.emitLine("    if (!" + ilSlot + ") {");
                c_.emitLine("        vb6_ImageList_Create((void**)&" + ilSlot + ", "
                          + std::to_string(ilW) + ", " + std::to_string(ilH) + ");");
                for (const auto& block : child.propertyBlocks) {
                    if (block.blockName != "Images" && block.blockName != "ListImages") continue;
                    int imgIdx = 0;
                    for (const auto& listImg : block.nestedBlocks) {
                        auto picIt = listImg.properties.find("Picture");
                        if (picIt == listImg.properties.end()
                            || picIt->second.type != FrmValueType::FrxReference) continue;
                        FrxPictureData pic = FrxReader::readPicture(picIt->second.frxOffset, true);
                        if (pic.data.empty()) continue;
                        imgIdx++;
                        std::string varName = "vb6_frx_imglist_" + cIdent(frmDesc.formName) + "_"
                                            + cIdent(child.controlName) + "_" + std::to_string(imgIdx);
                        frxArrayDefs_.push_back(bytesToHexArray(pic.data.data(), pic.data.size(), varName));
                        h_.emitLine(bytesToHexArrayDecl(varName));
                        std::string keyLit = "NULL";
                        auto keyIt = listImg.properties.find("Key");
                        if (keyIt != listImg.properties.end()
                            && keyIt->second.type == FrmValueType::String) {
                            std::string raw = keyIt->second.rawText;
                            if (raw.size() >= 2 && raw.front() == '"' && raw.back() == '"') {
                                std::string key = raw.substr(1, raw.size() - 2);
                                for (char& ch : key) if (ch == '"') ch = '\'';
                                keyLit = "L\"" + key + "\"";
                            }
                        }
                        c_.emitLine("        vb6_ImageList_AddDesignTimeImage((void*)" + ilSlot
                                  + ", " + keyLit + ", " + varName + ", "
                                  + varName + "_size);");
                    }
                    break;
                }
                c_.emitLine("    }");
            } else if (!noKids && child.controlType == FrmControlType::TextBox) {
                const std::string edCreator = "vb6_UC_CreateDesignEditEx("
                    + std::to_string(iprop("Left", 0)) + ", " + std::to_string(iprop("Top", 0)) + ", "
                    + std::to_string(iprop("Width", 2000)) + ", " + std::to_string(iprop("Height", 400)) + ", "
                    + std::to_string(iprop("MultiLine", 0)) + ", "
                    + std::to_string(iprop("ScrollBars", 0)) + ", "
                    + std::to_string(iprop("BorderStyle", 1)) + ", "
                    + std::to_string(iprop("Alignment", 0)) + ", "
                    + std::to_string(iprop("Locked", 0)) + ", "
                    + std::to_string(iprop("Enabled", -1)) + ")";
                const bool edArr = knownControlArrays_.count(Symbol::toLower(child.controlName)) != 0;
                const int edIdx = child.index >= 0 ? child.index : 0;
                if (edArr) {
                    c_.emitLine("    { void* vb6_kid_h = " + edCreator + ";");
                    c_.emitLine("  vb6_CtrlArr_SetAt(&vb6_arr_" + cIdent(child.controlName) + ", "
                                + std::to_string(edIdx) + ", vb6_kid_h); }");
                    kidHwndExpr = "vb6_CtrlArr_GetAt(&vb6_arr_" + cIdent(child.controlName) + ", "
                                  + std::to_string(edIdx) + ")";
                } else {
                    c_.emitLine("    vb6_hwnd_" + cIdent(child.controlName) + " = " + edCreator + ";");
                    kidHwndExpr = "vb6_hwnd_" + cIdent(child.controlName);
                }
                auto subIt = designEditSubMap.find(child.controlName);
                if (subIt != designEditSubMap.end()) {
                    c_.emitLine("    if (" + kidHwndExpr
                                + ") vb6_InstallControlSubclass((void*)" + kidHwndExpr
                                + ", (void*)" + subIt->second + ");");
                }
                madeKid = true;
            } else if (!noKids && child.controlType == FrmControlType::Timer) {
                c_.emitLine("    vb6_hwnd_" + cIdent(child.controlName) + " = vb6_UC_CreateDesignTimer("
                    + "vb6_" + ctl + "_ucTimerThunk_" + cIdent(child.controlName) + ", me);");
                // Fix <vbeclipse>: 设计器 Timer 的 Enabled/Interval 是权威初值, 必须像
                // 上面的 TextBox 一样在 ucHostInit 落盘。vb6_GetTimerEnabled 对"从没设过"
                // 返回 True (VB6 Timer 的真实默认是 False), 于是 `Enabled = 0 'False` 的
                // tmrDrag 被当成开着的 → 每 tick 里 `Interval = 1` 自激 → Controls.Item
                // 洪泛 (~95k 次) 把消息循环饿死, 停靠面板全不刷新。
                c_.emitLine("    vb6_SetTimerInterval(vb6_hwnd_" + cIdent(child.controlName) + ", "
                    + std::to_string(iprop("Interval", 60000)) + ");");
                c_.emitLine("    vb6_SetTimerEnabled(vb6_hwnd_" + cIdent(child.controlName) + ", "
                    + std::to_string(iprop("Enabled", 0)) + ");");
                madeKid = true;
            } else if (!noKids && (child.controlType == FrmControlType::VScrollBar
                                   || child.controlType == FrmControlType::HScrollBar)) {
                // 设计面子控件 VB.VScrollBar/HScrollBar (MyMultiTextBox.VScroll):
                // 标准 SCROLLBAR 子窗, VScroll 必须带 SBS_VERT(0x1)。缺它 ⇒ 恒 NULL,
                // 运行时 VScroll.Width/Height/Value 全落空且右侧没有滚动条。
                const long sbStyle = 0x50000000L
                    | (child.controlType == FrmControlType::VScrollBar ? 0x1L : 0L);
                c_.emitLine("    vb6_hwnd_" + cIdent(child.controlName)
                    + " = vb6_CreateControl(\"SCROLLBAR\", \"" + child.controlName + "\", "
                    + std::to_string(sbStyle) + "L, 0, "
                    + std::to_string(iprop("Left", 0)) + ", " + std::to_string(iprop("Top", 0)) + ", "
                    + std::to_string(iprop("Width", 255)) + ", "
                    + std::to_string(iprop("Height", 1500)) + ", 0, (void*)vb6_UserControl_hWnd, "
                    + "(void*)GetModuleHandleW(NULL));");
                c_.emitLine("    if (vb6_hwnd_" + cIdent(child.controlName) + ") {");
                c_.emitLine("        vb6_GeomOwnerStamp((void*)vb6_hwnd_" + cIdent(child.controlName)
                    + ", (void*)vb6_UserControl_hWnd);");
                c_.emitLine("        vb6_InstallScrollBarSubclass((void*)vb6_hwnd_"
                    + cIdent(child.controlName) + ");");
                c_.emitLine("    }");
                madeKid = true;
            } else if (!noKids && child.controlType == FrmControlType::PictureBox) {
                // Fix <vbeclipse>: ucFolder.ViewArea 等 PictureBox 设计子控件 → STATIC 子窗,
                // 视图窗体靠 SetParent 挂进它。旧循环不建 → ViewArea 恒 NULL → 面板全空。
                // 设计面 PictureBox 控件数组 (vkListBox.pic(0..5) 图标模板) 必须进 vb6_arr_*。
                const std::string pbCreator = "vb6_UC_CreateDesignPicture("
                    + std::to_string(iprop("Left", 0)) + ", " + std::to_string(iprop("Top", 0)) + ", "
                    + std::to_string(iprop("Width", 2000)) + ", " + std::to_string(iprop("Height", 1500)) + ")";
                const bool pbArr = knownControlArrays_.count(Symbol::toLower(child.controlName)) != 0;
                const int pbIdx = child.index >= 0 ? child.index : 0;
                if (pbArr) {
                    c_.emitLine("    { void* vb6_kid_h = " + pbCreator + ";");
                    c_.emitLine("  vb6_CtrlArr_SetAt(&vb6_arr_" + cIdent(child.controlName) + ", "
                                + std::to_string(pbIdx) + ", vb6_kid_h); }");
                    kidHwndExpr = "vb6_CtrlArr_GetAt(&vb6_arr_" + cIdent(child.controlName) + ", "
                                  + std::to_string(pbIdx) + ")";
                } else {
                    c_.emitLine("    vb6_hwnd_" + cIdent(child.controlName) + " = " + pbCreator + ";");
                    kidHwndExpr = "vb6_hwnd_" + cIdent(child.controlName);
                }
                // .ctl 设计面 PictureBox 的 AutoSize / AutoRedraw (RagButton2.ctl 的
                // picButtonMain: AutoRedraw=-1 AutoSize=-1; 初始化里直接对 .hdc 画图并
                // Refresh, 没有 ARDC 就会被 STATIC 擦底抹成空白)。与 .frm 的
                // cgen_form_ctrl_style_apply.inc 同口径, 但必须赶在 UserControl_Initialize 前。
                {
                    auto asIt = child.properties.find("AutoSize");
                    if (asIt != child.properties.end() && asIt->second.intValue != 0) {
                        c_.emitLine("    vb6_SetPictureAutoSize((void*)" + kidHwndExpr + ", -1);  /* design AutoSize */");
                    }
                    auto arIt = child.properties.find("AutoRedraw");
                    if (arIt != child.properties.end() && arIt->second.intValue != 0) {
                        c_.emitLine("    vb6_SetAutoRedraw((void*)" + kidHwndExpr + ", -1);  /* design AutoRedraw */");
                    }
                }
                // b855: 设计期 PictureBox 的 Click/Mouse* 是 .ctl 里的真实事件源
                // (SuperRagButton.picButtonMain)。子类化后经 vb6_UC_DesignCtrlOwner 反查实例。
                auto subIt = designEditSubMap.find(child.controlName);
                if (subIt != designEditSubMap.end()) {
                    c_.emitLine("    if (" + kidHwndExpr
                                + ") vb6_InstallControlSubclass((void*)" + kidHwndExpr
                                + ", (void*)" + subIt->second + ");");
                }
                madeKid = true;
                emitDesignerScaleModeProp(child, kidHwndExpr);
                {
                    auto bcIt = child.properties.find("BackColor");
                    if (bcIt != child.properties.end() && bcIt->second.type == FrmValueType::Integer)
                        c_.emitLine("vb6_SetControlBackColor((void*)" + kidHwndExpr
                                    + ", " + std::to_string((int)bcIt->second.intValue)
                                    + ");  /* design BackColor */");
                }
                for (const auto& sub : child.children)
                    emitNestedStdKids(sub, kidHwndExpr);
            } else if (!noKids && child.controlType == FrmControlType::Label) {
                // Fix <vbeclipse> rev32: 设计子控件里的 **VB.Label** (ucTab.lblCaption)。
                // 此前这个种类不在发射循环里 ⇒ ucTab 的设计面一个子控件都没建
                // (对照: ucCaption/ucTabStrip/ucFolder 各有 CreateDesign*, ucTab = 0)
                // ⇒ `vb6_hwnd_lblCaption` 恒 NULL, 而 `ucTab.ToolTip` setter 是
                // `lblCaption.ToolTipText = NewToolTip` ⇒ 对 NULL 写属性 0xC0000005。
                // b979 (AnimatedChart): lblInfo 是 AutoSize=-1 / BackStyle=0 / Tahoma 9 的
                // 透明 Label。旧分支建完窗口后只发 Visible，Autosize/Font/透明全丢：
                // 选中柱时 Caption="1,706" 被裁成 1 个字的竖条。改走与嵌套子控件同一枚
                // CreateDesignLabelIn（带 alignment/autosize），并补字体/透明/前景/底色。
                const std::string lblSlot = "vb6_hwnd_" + cIdent(child.controlName);
                c_.emitLine("    " + lblSlot + " = vb6_UC_CreateDesignLabelIn("
                    + std::to_string(iprop("Left", 0)) + ", " + std::to_string(iprop("Top", 0)) + ", "
                    + std::to_string(iprop("Width", 2000)) + ", " + std::to_string(iprop("Height", 400))
                    + ", (void*)vb6_UserControl_hWnd, " + std::to_string(iprop("Alignment", 0))
                    + ", " + std::to_string(iprop("AutoSize", 0)) + ");");
                emitDesignerFontProps(child, lblSlot);
                for (const auto& blk : child.propertyBlocks) {
                    if (_stricmp(blk.blockName.c_str(), "Font") != 0) continue;
                    std::string nm = "MS Sans Serif";
                    double sz = 8.25;
                    long weight = 400, bBold = 0, bItalic = 0, bUnder = 0, bStrike = 0;
                    auto it = blk.properties.find("Name");
                    if (it != blk.properties.end()) {
                        nm = it->second.rawText;
                        if (nm.size() >= 2 && nm.front() == '"' && nm.back() == '"')
                            nm = nm.substr(1, nm.size() - 2);
                    }
                    it = blk.properties.find("Size");
                    if (it != blk.properties.end())
                        sz = (it->second.type == FrmValueType::Float) ? it->second.floatValue : (double)it->second.intValue;
                    it = blk.properties.find("Weight");
                    if (it != blk.properties.end()) weight = (long)it->second.intValue;
                    it = blk.properties.find("Bold");
                    if (it != blk.properties.end()) bBold = (long)it->second.intValue;
                    it = blk.properties.find("Italic");
                    if (it != blk.properties.end()) bItalic = (long)it->second.intValue;
                    it = blk.properties.find("Underline");
                    if (it != blk.properties.end()) bUnder = (long)it->second.intValue;
                    it = blk.properties.find("Strikethrough");
                    if (it != blk.properties.end()) bStrike = (long)it->second.intValue;
                    if (weight >= 700) bBold = -1;
                    c_.emitLine("    vb6_SetControlFontNameW((void*)" + lblSlot + ", L\"" + escapeWideCString(nm) + "\");");
                    c_.emitLine("    vb6_SetControlFontSize((void*)" + lblSlot + ", " + floatSingleLiteral(sz, 4) + ");");
                    c_.emitLine("    vb6_SetControlFontBold((void*)" + lblSlot + ", " + std::to_string(bBold ? 1 : 0) + ");");
                    c_.emitLine("    vb6_SetControlFontItalic((void*)" + lblSlot + ", " + std::to_string(bItalic ? 1 : 0) + ");");
                    c_.emitLine("    vb6_SetControlFontUnderline((void*)" + lblSlot + ", " + std::to_string(bUnder ? 1 : 0) + ");");
                    c_.emitLine("    vb6_SetControlFontStrikethrough((void*)" + lblSlot + ", " + std::to_string(bStrike ? 1 : 0) + ");");
                }
                {
                    auto bsIt = child.properties.find("BackStyle");
                    if (bsIt != child.properties.end() && bsIt->second.type == FrmValueType::Integer
                        && bsIt->second.intValue == 0)
                        c_.emitLine("    vb6_SetLabelBackStyle((void*)" + lblSlot + ", 0);  /* design BackStyle=Transparent */");
                    auto bcIt = child.properties.find("BackColor");
                    if (bcIt != child.properties.end() && bcIt->second.type == FrmValueType::Integer)
                        c_.emitLine("    vb6_SetControlBackColor((void*)" + lblSlot + ", "
                                    + std::to_string((int)bcIt->second.intValue) + ");  /* design BackColor */");
                    auto fcIt = child.properties.find("ForeColor");
                    if (fcIt != child.properties.end() && fcIt->second.type == FrmValueType::Integer)
                        c_.emitLine("    vb6_SetControlForeColor((void*)" + lblSlot + ", "
                                    + std::to_string((int)fcIt->second.intValue) + ");  /* design ForeColor */");
                }
                madeKid = true;
            } else if (!noKids && child.controlType == FrmControlType::Image) {
                // 同上: **VB.Image** (ucTab.imgIcon)。`ucTab.Icon` setter 写它。
                // 设计面 Image 控件数组（SnowCalcBox.imgButton 0..62）必须落进 vb6_arr_*：
                // 控件数组没有单值 vb6_hwnd_ 槽，代码里读的是 imgButton(i)→CtrlArr_GetAt。
                const std::string creator = "vb6_UC_CreateDesignImage("
                    + std::to_string(iprop("Left", 0)) + ", " + std::to_string(iprop("Top", 0)) + ", "
                    + std::to_string(iprop("Width", 2000)) + ", " + std::to_string(iprop("Height", 1500)) + ")";
                const bool isKidArr = knownControlArrays_.count(Symbol::toLower(child.controlName)) != 0;
                const int kidIdx = child.index >= 0 ? child.index : 0;
                if (isKidArr) {
                    c_.emitLine("    { void* vb6_kid_h = " + creator + ";");
                    c_.emitLine("  vb6_CtrlArr_SetAt(&vb6_arr_" + cIdent(child.controlName) + ", "
                                + std::to_string(kidIdx) + ", vb6_kid_h); }");
                    kidHwndExpr = "vb6_CtrlArr_GetAt(&vb6_arr_" + cIdent(child.controlName) + ", "
                                  + std::to_string(kidIdx) + ")";
                } else {
                    c_.emitLine("    vb6_hwnd_" + cIdent(child.controlName) + " = " + creator + ";");
                }
                // b934: 设计面 Image 的 Click/MouseDown/Move/Up 接线 (iScroll.ctl 的
                // Thumb 拖动滑块全靠这三枚 Mouse* 事件; 之前只生成了 C 函数没挂子类).
                {
                    auto subIt = designEditSubMap.find(child.controlName);
                    if (subIt != designEditSubMap.end()) {
                        c_.emitLine("    if (" + kidHwndExpr
                                    + ") vb6_InstallControlSubclass((void*)" + kidHwndExpr
                                    + ", (void*)" + subIt->second + ");");
                    }
                }
                madeKid = true;
            } else if (!noKids && child.controlType == FrmControlType::ListBox) {
                // 账 #305 第385刀: 设计器子控件 **VB.ListBox** (CheckBoxCombo.ctl 的 lstListCheckBox)。
                // 发射循环此前不覆盖 ListBox ⇒ 槽恒 NULL、UC 宿主空壳 (demo 里 CheckBoxCombo1/2 不显示)。
                // 形状与 .frm 那一路 (vb6_CreateControl 建 LISTBOX) 同口径, parent 换成当前 UC 宿主。
                // 账 #305 第390刀: 再带上两个设计期属性 —— Style (1=Checkbox, 勾选态就是
                // LISTBOX 的 per-item selection) 与"设计期是否隐藏"(决定要不要 owner-draw:
                // 只有隐藏的那一枚会被下拉弹窗拿去当列表, 由弹窗宿主画勾选框)。
                c_.emitLine("    vb6_hwnd_" + cIdent(child.controlName) + " = vb6_UC_CreateDesignListBox("
                    + std::to_string(iprop("Left", 0)) + ", " + std::to_string(iprop("Top", 0)) + ", "
                    + std::to_string(iprop("Width", 2000)) + ", " + std::to_string(iprop("Height", 1500)) + ", "
                    + std::to_string(iprop("Style", 0)) + ", "
                    + std::to_string(iprop("Visible", -1) == 0 ? 1 : 0) + ");");
                madeKid = true;
            } else if (!noKids && child.controlType == FrmControlType::ListView) {
                // 账 §11.299: 设计面 **MSComctlLib.ListView** (filterList 的 lv/lvFilter)。
                // 循环到此为止只建过 TextBox/Timer/PictureBox/Label/Image/工程内 UC，
                // ListView 落进“什么也不建” ⇒ `vb6_hwnd_lv` 恒 NULL ⇒ 表格空白。
                // 设计期属性与 `.frm` 那一路同口径 (View/GridLines/FullRowSelect/…) 一次 Init。
                auto lvInt = [&](const char* k, int defv) -> int {
                    auto itc = child.properties.find(k);
                    return itc != child.properties.end() ? (int)itc->second.intValue : defv;
                };
                auto lvBool = [&](const char* k) -> int { return lvInt(k, 0) != 0 ? -1 : 0; };
                int lvView = lvInt("View", 0);
                if (lvView < 0 || lvView > 3) lvView = 0;
                c_.emitLine("    vb6_hwnd_" + cIdent(child.controlName) + " = vb6_UC_CreateDesignListView("
                    + std::to_string(iprop("Left", 0)) + ", " + std::to_string(iprop("Top", 0)) + ", "
                    + std::to_string(iprop("Width", 2000)) + ", " + std::to_string(iprop("Height", 1500)) + ", "
                    + std::to_string(lvView) + ", "
                    + std::to_string(lvBool("GridLines")) + ", "
                    + std::to_string(lvBool("FullRowSelect")) + ", "
                    + std::to_string(lvBool("MultiSelect")) + ", "
                    + std::to_string(lvBool("CheckBoxes")) + ", "
                    + std::to_string(lvBool("HideColumnHeaders")) + ", "
                    + std::to_string(lvBool("AllowColumnReorder")) + ", "
                    + std::to_string(lvInt("LabelEdit", 0)) + ");");
                madeKid = true;
            } else if (!noKids && child.controlType == FrmControlType::DataGrid) {
                // b954: 设计面 DataGrid (GridCombo.ctl 的 DataGridCntl)。之前 UC 宿主
                // 创建循环整块漏掉 DataGrid → vb6_hwnd_DataGridCntl 恒 NULL，
                // 下拉表格既无窗口也无法挂晚绑定属性。
                c_.emitLine("    vb6_RegisterDataGridClass((void*)GetModuleHandleW(NULL));");
                // b959: 必须带 WS_VSCROLL(0x00200000) —— 只靠 SetScrollInfo 能画出条带，
                // 但缺样式位时 DefWindowProc 不做非客户区滚动条命中，鼠标拖不动滑块。
                c_.emitLine("    vb6_hwnd_" + cIdent(child.controlName)
                    + " = vb6_CreateControl(\"VB6_DATAGRID\", \"\", 0x50200000L, 0, "
                    + std::to_string(iprop("Left", 0)) + ", " + std::to_string(iprop("Top", 0)) + ", "
                    + std::to_string(iprop("Width", 2000)) + ", " + std::to_string(iprop("Height", 1500)) + ", "
                    + "0, (void*)vb6_UserControl_hWnd, (void*)GetModuleHandleW(NULL));");
                c_.emitLine("    if (vb6_hwnd_" + cIdent(child.controlName) + ") {");
                c_.emitLine("        vb6_DataGrid_SetDesignProps(vb6_hwnd_" + cIdent(child.controlName) + ", "
                    + std::to_string(iprop("RowHeight", 15)) + ", "
                    + std::to_string(iprop("ColumnCount", 2)) + ", "
                    + std::to_string(iprop("AllowAddNew", 0)) + ", "
                    + std::to_string(iprop("AllowUpdate", 0)) + ", "
                    + std::to_string(iprop("AllowDelete", 0)) + ", "
                    + std::to_string(iprop("AllowArrows", -1)) + ", "
                    + std::to_string(iprop("ColumnHeaders", -1)) + ", "
                    + std::to_string(iprop("ScrollBars", 0)) + ", "
                    + std::to_string(iprop("BorderStyle", 1)) + ", "
                    + std::to_string(iprop("HeadLines", 1)) + ", "
                    + std::to_string(iprop("TabAction", 0)) + ");");
                c_.emitLine("    }");
                auto dgSubIt = designEditSubMap.find(child.controlName);
                if (dgSubIt != designEditSubMap.end()) {
                    c_.emitLine("    if (" + kidHwndExpr
                                + ") vb6_InstallControlSubclass((void*)" + kidHwndExpr
                                + ", (void*)" + dgSubIt->second + ");");
                }
                madeKid = true;
            } else if (!noKids && child.controlType == FrmControlType::Unknown
                       && child.controlTypeName.find('.') != std::string::npos) {
                // Fix <vbeclipse>: 设计子控件里"工程内 UserControl" (parseControlType 认不出的
                // 限定名, 如 VbEclipse.ucTabStrip / VbEclipse.ucCaption) → 复用 HostCreate 逐实例
                // 建宿主子窗。非登记 UC (第三方 OCX) 时 helper 内 findDesc 落空返回 NULL, 与不建
                // 等价, 不影响别的夹具 (它们没有这类设计子控件)。
                std::string tn = child.controlTypeName;
                for (char& ch : tn) { if (ch == '"' || ch == '\\') ch = ' '; }
                c_.emitLine("    vb6_hwnd_" + cIdent(child.controlName) + " = vb6_UC_CreateDesignUserControl("
                    + "\"" + tn + "\", \"" + child.controlName + "\", "
                    + std::to_string(iprop("Left", 0)) + ", " + std::to_string(iprop("Top", 0)) + ", "
                    + std::to_string(iprop("Width", 2000)) + ", " + std::to_string(iprop("Height", 1500)) + ");");
                madeKid = true;
                emitKidAttach722(child, "vb6_hwnd_" + cIdent(child.controlName));   // 账 b722
                for (const auto& grand : child.children)
                    emitNestedUcKids(grand, "vb6_hwnd_" + cIdent(child.controlName));
            }
            // 账 #118 续: 设计面子控件的**设计期状态属性**此前整块丢弃 (只发了几何)。
            // 实测 ucTreeViewPlus.ctl: Text1 / ucScrollbar1 / ucScrollbar2 三条都写着
            // `Visible = 0`，一条都不发 ⇒ `.ctl` 代码里满篇 `If ucScrollbar1.Visible`
            // (838/854/856/863/888…) 初值变 True ⇒ m_ClientWidth 少减一条滚动条宽，
            // 树区宽度/换行/行数全偏；隐藏的辅助 TextBox 也会显示出来。
            // 出口只有一个: 与 .frm 两条创建路共用 emitDesignerStateProps
            // (create_controls.inc:365 / ctrl_style_apply.inc:395)，不新增第二处口径。
            if (madeKid) {
                emitDesignerStateProps(child, kidHwndExpr);
                madeKids.push_back({ &child, kidHwndExpr });
            }
        }
        if (ucMenuBuilt291) c_.emitLine("    vb6_" + ctl + "_MenuInit(me);");
        if (hasInit) c_.emitLine("    vb6_" + ctl + "_UserControl_Initialize((vb6_cls_" + ctl + "*)me);");
        // Fix <vbeclipse> 第十二层: 由窗体创建方(带 bag 的加载路径)决定是否跳过 —— 见 uc_host.c。
        if (hasInitProps) {
            c_.emitLine("    if (!vb6_uc_skipIP) vb6_" + ctl + "_UserControl_InitProperties((vb6_cls_" + ctl + "*)me);");
        } else {
            c_.emitLine("    (void)vb6_uc_skipIP;");
        }
        // 账 #118 续 (第二批): 设计面子控件的**晚绑定**设计期属性 —— 必须排在
        // Initialize/InitProperties **之后**。理由 (ucScrollbar.ctl 实测):
        //   · 第 2186 行 `Let m_eOrientation = ORIENTATION_DEF` 在 UserControl_Initialize 里,
        //     在它之前写 Orientation 会被这一句冲掉;
        //   · 第 2290 行 `ReadProperty("Orientation", …)` 在 InitProperties 里, 而设计子控件
        //     根本没有 PropertyBag (bag 只给 .frm 里的实例) ⇒ 取到的永远是默认值。
        //   ⇒ 设计值只能由这里补, 且必须是最后一步。ucScrollbar2 的 Orientation=1
        //   (横向, 4095×135) 缺了会按纵向建, m_eOrientation 停在 oVertical。
        for (const auto& mk : madeKids) {
            const FrmControl& child = *mk.first;
            const std::string& dh = mk.second;
            auto txIt = child.properties.find("Text");
            if (txIt != child.properties.end() && txIt->second.type == FrmValueType::String) {
                // .frm 的 rawText 带外层引号, 串内双引号写作 "" (与 style_apply:664 同口径)。
                std::string raw = txIt->second.rawText;
                std::string inner = raw;
                if (raw.size() >= 2 && raw.front() == '"' && raw.back() == '"') {
                    inner = raw.substr(1, raw.size() - 2);
                }
                std::string esc;
                for (char ch : inner) {
                    if (ch == '\\' || ch == '"') esc += '\\';
                    esc += ch;
                }
                if (!esc.empty()) {
                    c_.emitLine("    vb6_SetControlText((void*)" + dh + ", vb6_BSTR_FromStr(L\""
                        + esc + "\"));  /* design Text */");
                }
            }
            auto orIt = child.properties.find("Orientation");
            if (orIt != child.properties.end() && orIt->second.type == FrmValueType::Integer
                && child.controlType == FrmControlType::Unknown) {
                c_.emitLine("    vb6_ComSetProp(" + dh + ", L\"Orientation\", vb6_ComPackInt("
                    + std::to_string(orIt->second.intValue) + "));  /* design Orientation */");
            }
            // b936: .ctl/.pag 设计面子控件的 Image.Stretch（iScroll.ctl 的 Picture5
            // 轨道图 Stretch=-1 靠它铺满整条轨道；此前只 .frm 路径发过，.ctl 全丢）。
            if (child.controlType == FrmControlType::Image) {
                auto stIt = child.properties.find("Stretch");
                if (stIt != child.properties.end() && stIt->second.intValue != 0) {
                    c_.emitLine("    vb6_SetImageStretch((void*)" + dh + ", 1);  /* design Stretch */");
                }
            }
            // 设计面子控件 Picture（.ctl/.pag 的 .ctx/.pgx）：SnowCalcBox.ctl 的隐藏
            // imgButton 数组靠它们的图片给 SnowCalcButton 换肤；此前只建窗口不加载
            // Picture ⇒ 所有样式拿到空图，下拉按钮一片空白。
            if (child.controlType == FrmControlType::Image ||
                child.controlType == FrmControlType::PictureBox ||
                child.controlType == FrmControlType::CommandButton ||
                child.controlType == FrmControlType::OptionButton ||
                child.controlType == FrmControlType::CheckBox) {
                auto picIt = child.properties.find("Picture");
                if (picIt != child.properties.end() && picIt->second.type == FrmValueType::FrxReference) {
                    FrxPictureData pic = FrxReader::readPicture(picIt->second.frxOffset, false);
                    if (!pic.data.empty()) {
                        std::string varName = "vb6_frx_pic_" + cIdent(ctl) + "_" + cIdent(child.controlName);
                        if (child.index >= 0) varName += "_" + std::to_string(child.index);
                        frxArrayDefs_.push_back(bytesToHexArray(pic.data.data(), pic.data.size(), varName));
                        h_.emitLine(bytesToHexArrayDecl(varName));
                        bool isGraphicalBtn = (child.controlType == FrmControlType::CommandButton ||
                                               child.controlType == FrmControlType::OptionButton ||
                                               child.controlType == FrmControlType::CheckBox) &&
                                              child.properties.count("Style") &&
                                              child.properties.at("Style").intValue == 1;
                        c_.emitLine("{ void* vb6_pic = vb6_LoadPictureFromMemory(" + varName + ", " + varName + "_size);");
                        if (isGraphicalBtn) {
                            c_.emitLine("  if (vb6_pic) vb6_GraphicalBtn_SetImage((void*)" + dh + ", vb6_pic); }");
                        } else {
                            c_.emitLine("  if (vb6_pic) vb6_SetControlPicture((void*)" + dh + ", vb6_pic); }");
                        }
                    }
                }
            }
        }
        c_.emitLine("}");
        c_.emitLine("static void vb6_" + ctl + "_ucHostPaint(void* me) {");
        if (hasPaint) c_.emitLine("    vb6_" + ctl + "_UserControl_Paint((vb6_cls_" + ctl + "*)me);");
        c_.emitLine("}");
        c_.emitLine("static void vb6_" + ctl + "_ucHostShow(void* me) {");
        if (hasShow) c_.emitLine("    vb6_" + ctl + "_UserControl_Show((vb6_cls_" + ctl + "*)me);");
        c_.emitLine("}");
        c_.emitLine("static void vb6_" + ctl + "_ucHostResize(void* me) {");
        if (hasResize) c_.emitLine("    vb6_" + ctl + "_UserControl_Resize((vb6_cls_" + ctl + "*)me);");
        c_.emitLine("}");
        c_.emitLine("static void vb6_" + ctl + "_ucHostTerminate(void* me) {");
        // 账 (ucTreeView 重复点击刀, 2026-11-07): 宿主销毁**不能**直接 Destroy 实例。
        // 实例是引用计数的 (`vb6_cls_X_New` 记 1, 窗体代码 `Set cTE.cTVP = TVP` 再 +1),
        // 宿主只持有其中一枚; 直接 Destroy 会把还被外部对象握着的指针连内存一起放掉 ——
        // 下一次 `Set cTE = New ClsTreeExplorer` 释放旧对象 → Release 那枚已释放的
        // UC 实例 ⇒ 0xC0000005 / 0xC0000374 (重复开 Form2 必现)。
        // 正解 = 先发 UserControl_Terminate, 再交回宿主那一枚引用; 最后一个引用
        // 放手时 Release 自己走 Destroy。
        if (hasTerminate)
            c_.emitLine("    vb6_" + ctl + "_UserControl_Terminate((vb6_cls_" + ctl + "*)me);");
        c_.emitLine("    vb6_cls_" + ctl + "_Release(me);");
        c_.emitLine("}");

        int ucScaleMode = 1;
        auto smIt = frmDesc.formControl.properties.find("ScaleMode");
        if (smIt != frmDesc.formControl.properties.end()) ucScaleMode = (int)smIt->second.intValue;

        // 账 #492: `.ctl` 的 `BackStyle = 0 'Transparent'` —— 宿主窗口据此在离屏
        // DIB 里合成下层 (兄弟卡片) 再画 UC, 见 vb6_UserControlDesc.transparent。
        // 只在设计期**显式**写过 0 时置 1; VB6 缺省是 1 (Opaque), 没写就保持 0。
        int ucTransparent = 0;
        auto bksIt = frmDesc.formControl.properties.find("BackStyle");
        if (bksIt != frmDesc.formControl.properties.end() && (int)bksIt->second.intValue == 0)
            ucTransparent = 1;

        // `.ctl` 头部的设计期 `AutoRedraw = -1 'True` —— VB6 在控件创建时就把
        // UserControl.AutoRedraw 置 True (hDC = 常驻离屏位图), 与 VB 代码里写
        // `.AutoRedraw = True` 同效。此前这一行被整个丢弃, 控件 Update/Draw 里
        // 拿到的 UserControl.hDC 恒为 NULL (ucTreeView 树区空白的直接原因)。
        int ucAutoRedraw = 0;
        auto arIt = frmDesc.formControl.properties.find("AutoRedraw");
        if (arIt != frmDesc.formControl.properties.end() && (int)arIt->second.intValue != 0)
            ucAutoRedraw = 1;

        // `.ctl` 头部 `Windowless = -1 'True`：VB6 的 windowless UserControl 没有自己的 HWND，
        // UserControl.hWnd 返回 0；控件代码据此识别 windowed 容器（如 Access 强制转 windowed）。
        int ucWindowless = 0;
        auto wlIt = frmDesc.formControl.properties.find("Windowless");
        if (wlIt != frmDesc.formControl.properties.end() && (int)wlIt->second.intValue != 0)
            ucWindowless = 1;

        // czUI fix: 鼠标事件封装 — 宿主 wndproc 收到鼠标消息后经由 desc 钩子
        // 调用 UserControl_MouseDown/Up/Move/DblClick (此前无转发, 控件无法交互)。
        // 注意生成的处理器的 Integer/Single 形参按指针发射。
        const bool hasMouseDown = hasProc("UserControl_MouseDown");
        const bool hasMouseUp   = hasProc("UserControl_MouseUp");
        const bool hasMouseMove = hasProc("UserControl_MouseMove");
        const bool hasDblClick  = hasProc("UserControl_DblClick");
        std::string clsShort = "vb6_cls_" + ctl;
        auto emitMouseWrapper = [&](const char* proc, const char* wrap) {
            c_.emitLine("static void vb6_" + ctl + "_" + wrap + "(void* me, int32_t button, int32_t shift, float x, float y) {");
            c_.emitLine("    int16_t b = (int16_t)button, sh = (int16_t)shift;");
            c_.emitLine("    float fx = x, fy = y;");
            c_.emitLine("    vb6_" + ctl + "_" + proc + "((" + clsShort + "*)me, &b, &sh, &fx, &fy);");
            c_.emitLine("}");
        };
        if (hasMouseDown) emitMouseWrapper("UserControl_MouseDown", "ucHostMouseDown");
        else c_.emitLine("static void vb6_" + ctl + "_ucHostMouseDown(void* me, int32_t b, int32_t sh, float x, float y) { (void)me;(void)b;(void)sh;(void)x;(void)y; }");
        if (hasMouseUp) emitMouseWrapper("UserControl_MouseUp", "ucHostMouseUp");
        else c_.emitLine("static void vb6_" + ctl + "_ucHostMouseUp(void* me, int32_t b, int32_t sh, float x, float y) { (void)me;(void)b;(void)sh;(void)x;(void)y; }");
        if (hasMouseMove) emitMouseWrapper("UserControl_MouseMove", "ucHostMouseMove");
        else c_.emitLine("static void vb6_" + ctl + "_ucHostMouseMove(void* me, int32_t b, int32_t sh, float x, float y) { (void)me;(void)b;(void)sh;(void)x;(void)y; }");
        if (hasDblClick) {
            c_.emitLine("static void vb6_" + ctl + "_ucHostDblClick(void* me) {");
            c_.emitLine("    vb6_" + ctl + "_UserControl_DblClick((" + clsShort + "*)me);");
            c_.emitLine("}");
        } else {
            c_.emitLine("static void vb6_" + ctl + "_ucHostDblClick(void* me) { (void)me; }");
        }

        // 账 #226: UserControl_Click 的封装 (与 DblClick 同形, 零参)。
const bool hasUcClick = hasProc("UserControl_Click");
if (hasUcClick) {
    c_.emitLine("static void vb6_" + ctl + "_ucHostClick(void* me) {");
    c_.emitLine("    vb6_" + ctl + "_UserControl_Click((" + clsShort + "*)me);");
    c_.emitLine("}");
} else {
    c_.emitLine("static void vb6_" + ctl + "_ucHostClick(void* me) { (void)me; }");
}
// b983: UserControl.AsyncRead 的 Progress/Complete 事件回调包装。
// 只有 .ctl 真写了对应事件过程才发包装并在 desc 里挂非零槽；与 Click 同形，
// 生成的事件过程形参是 (me, void** AsyncProp)，RTL 回调时直接转交。
const bool hasAsyncReadProgress = hasProc("UserControl_AsyncReadProgress");
const bool hasAsyncReadComplete = hasProc("UserControl_AsyncReadComplete");
if (hasAsyncReadProgress) {
    c_.emitLine("static void vb6_" + ctl + "_ucHostAsyncReadProgress(void* me, void** AsyncProp) {");
    c_.emitLine("    vb6_" + ctl + "_UserControl_AsyncReadProgress((" + clsShort + "*)me, AsyncProp);");
    c_.emitLine("}");
}
if (hasAsyncReadComplete) {
    c_.emitLine("static void vb6_" + ctl + "_ucHostAsyncReadComplete(void* me, void** AsyncProp) {");
    c_.emitLine("    vb6_" + ctl + "_UserControl_AsyncReadComplete((" + clsShort + "*)me, AsyncProp);");
    c_.emitLine("}");
}
// 账 #305 第四百卅三刀: UC 自身 GotFocus/LostFocus 转发 thunk。只有 .ctl 真写了这两个事件
// 才发 (无则不 emit 函数、desc 也不加槽 ⇒ C 补 0 ⇒ 无焦点事件的 UC emit 逐字节不变)。
const bool hasGotFocus  = hasProc("UserControl_GotFocus");
const bool hasLostFocus = hasProc("UserControl_LostFocus");
if (hasGotFocus) {
    c_.emitLine("static void vb6_" + ctl + "_ucHostGotFocus(void* me) {");
    c_.emitLine("    vb6_" + ctl + "_UserControl_GotFocus((" + clsShort + "*)me);");
    c_.emitLine("}");
}
if (hasLostFocus) {
    c_.emitLine("static void vb6_" + ctl + "_ucHostLostFocus(void* me) {");
    c_.emitLine("    vb6_" + ctl + "_UserControl_LostFocus((" + clsShort + "*)me);");
    c_.emitLine("}");
}

        // Fix <vbeclipse> rev18: 自有属性按名桥 (表 + thunk) —— 必须在本 desc 之前发。
        // (.ctl 不走 emitFormFramework, 所以只能落在这个函数里; 见该 .inc 头部说明.)
#include "backend/detail/module/cgen_form_uc_props.inc"

        // Fix <vbeclipse> rev21: 自有 Public Sub 按名桥 (表 + thunk) —— 同样必须在本 desc 之前.
        // 缺了它 `l_ucFolder.ShowView ViewId` 这类晚绑定方法调用会落进宿主模型的
        // "未知方法一律空实现" ⇒ 视图窗体永远 Visible=False ⇒ 停在 0x0 空白。
#include "backend/detail/module/cgen_form_uc_methods.inc"

        // ---- 账 #305 第四百十刀: UC 消息处理桥 ----
        // 被应用机器码 WndProc 子类化后, WM_TIMER/WM_* 要回到控件层公有处理方法
        // (McListBox 的 `zSubclass_Proc`)。该方法 7 参且带 ByRef 出参, 既过按名桥的
        // "最多 4 形参" 线, 也过不了"ByRef 回写丢弃"那条 —— 所以这里另发一条原生 C 直调桥。
        std::string ucMsgHookExpr = "NULL";
        for (auto& kv : symTab_.moduleScope()->symbols()) {
            Symbol* hs = kv.second.get();
            if (!hs) continue;
            if (hs->kind != SymbolKind::Sub) continue;
            if (hs->access != AccessLevel::Public) continue;
            if (hs->isExternal) continue;
            if (hs->name != "zSubclass_Proc") continue;
            if (hs->P().params.size() != 7) continue;
            ucMsgHookExpr = "vb6_" + ctl + "_ucHostMsgHook";
            c_.emitLine("/* 账 #305 第四百十刀: 宿主窗口的 WM_TIMER/WM_* 回到控件层公有消息");
            c_.emitLine("   处理方法. 走原生 C 直调: ByRef 出参 bHandled/lReturn 必须能回写,");
            c_.emitLine("   按名桥 (>4 参不发 + 回写丢弃) 做不到这一点. */");
            c_.emitLine("static void vb6_" + ctl + "_ucHostMsgHook(void* me, int32_t before,");
            c_.emitLine("        int32_t* handled, int32_t* ret, void* hwnd, uint32_t msg,");
            c_.emitLine("        uintptr_t wp, intptr_t lp) {");
            c_.emitLine("    int16_t h = 0; int32_t r = 0;");
            // 账 #305 第四百三刀: zSubclass_Proc 的消息参数 (hWnd/uMsg/wParam/lParam) 有的
            // 控件按 ByRef 声明 (McListBox, C 形参是 int32_t*), 有的按 ByVal 声明 (b815, 是
            // int32_t)。旧写法一律传值 → ByRef 型里 `*uMsg` 解引用消息号 (WM_TIMER=275) →
            // av read 0x113 (McListBox 点 Done 转场崩); 但若改成一律传地址, ByVal 型又会把
            // 指针当数比较 (b815 的 `If uMsg = &H113` 永远不等, 计时器计数归零)。正解是照
            // 各自签名逐一决定: ByRef 传 &局部, ByVal 传局部值。
            c_.emitLine("    int32_t lhwnd = (int32_t)(intptr_t)hwnd, lmsg = (int32_t)msg,");
            c_.emitLine("                 lwp = (int32_t)wp, llp = (int32_t)lp;");
            auto byRefArg = [&](size_t idx, const char* name) -> std::string {
                return (idx < hs->P().params.size() && !hs->P().params[idx].isByVal)
                           ? (std::string("&") + name) : std::string(name);
            };
            std::string a3 = byRefArg(3, "lhwnd"), a4 = byRefArg(4, "lmsg");
            std::string a5 = byRefArg(5, "lwp"),   a6 = byRefArg(6, "llp");
            c_.emitLine("    vb6_" + ctl + "_zSubclass_Proc((vb6_cls_" + ctl + "*)me, (int16_t)before,");
            c_.emitLine("            &h, &r, " + a3 + ", " + a4 + ", " + a5 + ", " + a6 + ");");
            c_.emitLine("    if (handled) *handled = h;");
            c_.emitLine("    if (ret) *ret = r;");
            c_.emitLine("}");
            break;
        }
        c_.emitLine("static const vb6_UserControlDesc vb6_" + ctl + "_ucHostDesc = {");
        c_.emitLine("    \"" + moduleName_ + "\", " + std::to_string(ucScaleMode) + ",");
        c_.emitLine("    (void* (*)(void))vb6_cls_" + ctl + "_New,");
        c_.emitLine("    vb6_" + ctl + "_ucHostInit, vb6_" + ctl + "_ucHostPaint,");
        c_.emitLine("    vb6_" + ctl + "_ucHostResize, vb6_" + ctl + "_ucHostShow, vb6_" + ctl + "_ucHostTerminate,");
        c_.emitLine("    vb6_" + ctl + "_ucHostMouseDown, vb6_" + ctl + "_ucHostMouseUp,");
        // Fix <vbeclipse> rev18: 自有属性按名桥 —— 表与 thunk 由 emitFormFramework 的尾部
        // (cgen_form_uc_props.inc) 先发; 那里把条数记进 ucHostPropCount_, 这里只引用.
        c_.emitLine("    vb6_" + ctl + "_ucHostMouseMove, vb6_" + ctl + "_ucHostDblClick,"
                    + (ucHostPropCount_ <= 0
                           ? std::string(" NULL, 0,")
                           : (" vb6_" + ctl + "_ucProps, "
                              + std::to_string(ucHostPropCount_) + ","))
                    + "  /* Fix <vbeclipse> rev18: 自有属性按名桥 */");
        // Fix <vbeclipse> rev21: 自有 Public Sub 按名桥 (紧跟 props/propCount 之后两槽)。
        c_.emitLine("    " + (ucHostMethodCount_ <= 0
                           ? std::string("NULL, 0,")
                           : ("vb6_" + ctl + "_ucMethods, "
                              + std::to_string(ucHostMethodCount_) + ","))
                    + "  /* Fix <vbeclipse> rev21: 自有方法按名桥 */");
        // Fix <vbeclipse> rev22: 设计期子控件 Resize 事件转发 (rev21 之后最后一槽)。
        c_.emitLine("    " + (designResizeCtrls.empty()
                           ? std::string("NULL")
                           : ("vb6_" + ctl + "_ucHostDesignResize"))
                    + ",  /* Fix <vbeclipse> rev22: 子控件 Resize 事件 */");
        // 账 #226: UC 自身 Click 的末槽 —— 顺序必须与 vb6_UserControlDesc 逐字一致
        // (布局式初始化, 错位一个指针宽就是运行期 AV, 见结构体 rev22 那段教训)。
        c_.emitLine("    vb6_" + ctl + "_ucHostClick,  /* 账 #226: UserControl_Click */");
        c_.emitLine("    " + std::to_string(ucTransparent)
                    + ",  /* 账 #492: .ctl BackStyle=0 'Transparent' ⇒ 宿主合成下层 */");
        // .ctl 头部设计期 AutoRedraw 的末槽 (结构体字段顺序必须逐字一致, 同上)。
        c_.emitLine("    " + std::to_string(ucAutoRedraw)
                    + "  /* .ctl 设计期 AutoRedraw ⇒ 创建即有常驻 hDC */");
    c_.emitLine("    , " + ucMsgHookExpr + "  /* 账 #305 第四百十刀: 消息处理桥 */");
    // 尾部槽位必须按 vb6_UserControlDesc 声明顺序逐槽发满（末槽 windowless 之后不能再靠
    // C 初始化式缺省补 0，否则 windowless 会落进前面的函数指针槽）。
    c_.emitLine("    , " + (hasGotFocus  ? ("vb6_" + ctl + "_ucHostGotFocus")  : std::string("NULL"))
                + ", " + (hasLostFocus ? ("vb6_" + ctl + "_ucHostLostFocus") : std::string("NULL"))
                + "  /* 账 #305 第四百卅三刀: UC GotFocus/LostFocus 转发 */");
    c_.emitLine("    , " + (ucHasDesignNotify ? ("vb6_" + ctl + "_ucHostDesignNotify") : std::string("NULL"))
                + "  /* b829: 设计面子控件通知 (Edit Change) */");
    c_.emitLine("    , " + (ucHasDesignScroll ? ("vb6_" + ctl + "_ucHostDesignScroll") : std::string("NULL"))
                + "  /* 设计面 ScrollBar Change/Scroll 事件 */");
    c_.emitLine("    , " + (hasProc("WindowProc")
                ? ("(int32_t (*)(void*, int32_t, int32_t, int32_t, int32_t))vb6_" + ctl + "_WindowProc")
                : std::string("NULL"))
                + "  /* b907: UC 私有 WindowProc 槽 */");
    c_.emitLine("    , " + (hasProc("TimerProc")
                ? ("(int32_t (*)(void*, int32_t, int32_t, int32_t, int32_t))vb6_" + ctl + "_TimerProc")
                : std::string("NULL"))
                + "  /* Paul Caton 回调末私有方法 */");
    c_.emitLine("    , " + std::to_string(ucWindowless)
                + "  /* .ctl Windowless=-1 ⇒ UserControl.hWnd 源码返回 0 */");
    // b983: AsyncReadProgress / AsyncReadComplete 两个槽 (只许追加到末尾, 与结构体同序)。
    // 两个事件都没写的 UC 不追加这两个槽：C 聚合初始化对尾部缺省字段自动补 0，
    // 生成码与 b983 之前逐字节一致，存量夹具的 emit manifest 哈希不漂移。
    if (hasAsyncReadProgress || hasAsyncReadComplete) {
        c_.emitLine("    , " + (hasAsyncReadProgress
                    ? ("vb6_" + ctl + "_ucHostAsyncReadProgress")
                    : std::string("NULL"))
                    + ", " + (hasAsyncReadComplete
                    ? ("vb6_" + ctl + "_ucHostAsyncReadComplete")
                    : std::string("NULL"))
                    + "  /* b983: UserControl.AsyncRead Progress/Complete 事件槽 */");
    }
    c_.emitLine("};");
        c_.emitLine("void vb6_" + ctl + "_RegisterHost(void) { vb6_UC_Register(&vb6_" + ctl + "_ucHostDesc); }");
        // Fix <vbeclipse> rev14: 让每个 .ctl 在**本模块的 init 函数**里自注册宿主描述。
        // 此前只有"窗体设计面上直接摆了该 UC"的实例才会在窗体 create-controls 里
        // 调用 RegisterHost; 而运行期 `Controls.Add("VbEclipse.ucFolder", ...)` 动态
        // 创建的类型 (ucFolder/ucSplitBar/ucTab) 从未注册 → vb6_uc_findDesc 返回 NULL
        // → Add 返回 NULL。驱动在 WinMain 里逐个调用各模块 vb6_mod_<X>_init(),
        // 故把注册放进这里就保证了任何 Add 之前描述表已就绪。
        moduleInitStmts_.push_back("vb6_" + ctl + "_RegisterHost();");
        // czUI fix: 暴露 UserControl_ReadProperties — 窗体侧在设计期属性直赋后
        // 以 PropertyBag 重放一次读取, 复现 .ctl 内部"读取后同步"逻辑
        if (hasProc("UserControl_ReadProperties")) {
            c_.emitLine("static void vb6_" + ctl + "_UserControl_ReadProperties(vb6_cls_" + ctl + "* me, void** PropBag);");
            c_.emitLine("void vb6_" + ctl + "_UC_ReadProps(void* me, void** PropBag) {");
            c_.emitLine("    vb6_" + ctl + "_UserControl_ReadProperties((vb6_cls_" + ctl + "*)me, PropBag);");
            c_.emitLine("}");
        }
        c_.emitBlank();

        h_.emitLine("// Fix 112: UserControl 宿主描述注册 (窗体创建子控件前调用)");
        h_.emitLine("void vb6_" + ctl + "_RegisterHost(void);");
    }
}

// Fix 112: "Proyecto1.ucChartBar" — 判断该类是否为工程内 .ctl UserControl 模块.
// 命中返回该模块的设计器描述, 否则 nullptr.
const FrmFile* CCodeGen::findUserControlSpec(const std::string& controlTypeName) const {
    static int dbg = -1;
    if (dbg < 0) {
        const char* e = std::getenv("C3_DBG112");
        dbg = e ? 1 : 0;
        if (dbg && designerFiles_) {
            for (const auto& kv : *designerFiles_) {
                std::fprintf(stderr, "[DBG112] key='%s' form='%s'\n",
                             kv.first.c_str(), kv.second.form.formName.c_str());
            }
        }
    }
    if (dbg) std::fprintf(stderr, "[DBG112] spec query='%s' map=%s\n",
                          controlTypeName.c_str(), designerFiles_ ? "set" : "null");
    if (!designerFiles_ || designerFiles_->empty()) return nullptr;
    std::string cls = controlTypeName;
    size_t dot = cls.rfind('.');
    if (dot != std::string::npos) cls = cls.substr(dot + 1);
    if (cls.empty()) return nullptr;
    cls = Symbol::toLower(cls);   // Fix 112: VB6 大小写不敏感
    // 键是 module.moduleName (VB_Name, 保留原大小写), 故按 VB6 大小写不敏感比较
    const FrmFile* hit = nullptr;
    for (const auto& kv : *designerFiles_) {
        if (Symbol::toLower(kv.first) == cls) { hit = &kv.second; break; }
    }
    if (dbg) std::fprintf(stderr, "[DBG112]   -> %s\n", hit ? "HIT" : "miss");
    return hit;
}

} // namespace vb6c3

