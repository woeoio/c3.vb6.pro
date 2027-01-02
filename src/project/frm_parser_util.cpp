// vb6c3 - VB6窗体文件(.frm)解析器 — 字符串工具 + 控件类型映射
// 由 src/project/frm_parser.cpp 拆出（2026-09-17），纯搬移、零行为改动。

#include "project/frm_parser.hpp"
#include "common/encoding.hpp"
#include "common/source_manager.hpp"
#include <sstream>
#include <algorithm>
#include <cctype>

namespace vb6c3 {

std::string FrmParser::trim(const std::string& s) {
    size_t start = s.find_first_not_of(" \t\r\n");
    if (start == std::string::npos) return "";
    size_t end = s.find_last_not_of(" \t\r\n");
    return s.substr(start, end - start + 1);
}

std::string FrmParser::unquote(const std::string& s) {
    if (s.size() >= 2 && s.front() == '"' && s.back() == '"') {
        return s.substr(1, s.size() - 2);
    }
    return s;
}

FrmValue FrmParser::parseValue(const std::string& s) {
    std::string t = trim(s);
    if (t.empty()) return FrmValue::fromInt(0, "");

    // VB6 .frm 里 .frx 引用/字符串前可带 `$` 前缀（例如 Label1.Caption =
    // $"frmMain.frx":F3E5，多行文本）。以前不认这个前缀 ⇒ 整段落成 Identifier，
    // Label1 的整块多行标题静默丢失。去掉前缀后走同一套 frx/字符串判定。
    std::string tDollar = t;
    if (tDollar.size() >= 2 && tDollar[0] == '$' && tDollar[1] == '"') {
        tDollar.erase(tDollar.begin());
    }

    // .frx 二进制资源引用: "filename.frx":HEXOFFSET
    // 格式: "Form1.frx":0000  或  "Form1.frx":10CA
    if (tDollar.size() >= 8 && tDollar.front() == '"') {
        size_t colon = tDollar.find("\":");
        if (colon != std::string::npos && colon + 2 < tDollar.size()) {
            std::string fileName = tDollar.substr(1, colon - 1);  // 去掉前引号
            std::string offsetStr = tDollar.substr(colon + 2);
            // 验证偏移是十六进制
            bool validHex = !offsetStr.empty();
            for (char c : offsetStr) {
                if (!std::isxdigit(static_cast<unsigned char>(c))) { validHex = false; break; }
            }
            if (validHex) {
                size_t offset = std::stoull(offsetStr, nullptr, 16);
                return FrmValue::fromFrxRef(fileName, offset, t);
            }
        }
    }

    // 字符串字面量
    if (tDollar.size() >= 2 && tDollar.front() == '"') {
        return FrmValue::fromString(tDollar);
    }

    // VB6 十六进制/八进制整数字面量: &H00FF8021&, &HFF& (尾随 &/%%/@ 为类型符)
    if (t.size() > 3 && (t[0] == '&' || t[0] == '#') &&
        (t[1] == 'H' || t[1] == 'h' || t[1] == 'O' || t[1] == 'o')) {
        int base = (t[1] == 'H' || t[1] == 'h') ? 16 : 8;
        size_t b = 2, e = t.size();
        // 去掉尾随类型符 & / % / @ / ! / # 以及行内注释
        while (e > b && (t[e-1] == '&' || t[e-1] == '%' || t[e-1] == '@'
                         || t[e-1] == '!' || t[e-1] == '#')) e--;
        std::string hex = t.substr(b, e - b);
        bool validHex = !hex.empty();
        for (char c : hex) {
            if (base == 16 ? !std::isxdigit(static_cast<unsigned char>(c))
                           : (c < '0' || c > '7')) { validHex = false; break; }
        }
        if (validHex) {
            long long v = (long long)std::stoull(hex, nullptr, base);
            // 这里保留**无符号 32 位位型** (&H8000000D& -> 2147483661), 不在此处折符号:
            // VB6 Long 的负值语义统一由发射侧的 frmValueToVbLong (frm_parser.hpp) 折回,
            // 那是代码生成侧唯一的符号出口。超过 32 位的按低 32 位截 (VB6 Long 语义)。
            if (v > 0xFFFFFFFFLL) v &= 0xFFFFFFFFLL;
            return FrmValue::fromInt(v, t);
        }
        return FrmValue::fromInt(0, t);
    }

    // 负数
    bool negative = false;
    size_t numStart = 0;
    if (t[0] == '-' || t[0] == '+') {
        negative = (t[0] == '-');
        numStart = 1;
    }

    // 检查是否为数字
    bool hasDot = false;
    bool allDigit = true;
    for (size_t i = numStart; i < t.size(); i++) {
        char c = t[i];
        if (c == '.' && !hasDot) {
            hasDot = true;
        } else if (!std::isdigit(static_cast<unsigned char>(c))) {
            allDigit = false;
            break;
        }
    }

    if (allDigit && numStart < t.size()) {
        if (hasDot) {
            double v = std::stod(t);
            return FrmValue::fromFloat(v, t);
        } else {
            long long v = std::stoll(t);
            return FrmValue::fromInt(v, t);
        }
    }

    // 标识符 (vbModal, vbUpperCase, True, False 等)
    return FrmValue::fromIdent(t);
}

bool FrmParser::parsePropertyLine(const std::string& line,
    std::string& key, FrmValue& value) {
    // 格式: Key = Value 或 Key = Value ' Comment
    // VB6 .frm属性行格式: 键名(可能含空格) = 值
    // 例如: "Caption         =   "Form1""
    // 注意: 等号前后可能有大量空格(对齐)

    auto eqPos = line.find('=');
    if (eqPos == std::string::npos) return false;

    key = trim(line.substr(0, eqPos));
    if (key.empty()) return false;

    std::string valuePart = line.substr(eqPos + 1);

    // 账 #305 第四百十九刀 (blade-425): 跳过行内注释 `'` 前**必须**先识别字符串字面量,
    //   否则像 `Caption = "A perfect replacement for vb's 'ListBox' control"` 这种**双引号
    //   内**带单引号的 caption, 会被下面 find('\'') 当注释起点整段截走 → parseValue 拿到
    //   `"A perfect replacement for vb` (无闭合) → fromString 剥引号失败 → 空串。
    //   表现: McListBox Hybrid 的 frmListBox.Label15 副标题文本不渲染 (3x2 尺寸), 因为
    //   Caption 被吃成 "". 修法: 从 valuePart 头 trim 后判 `'` 前, 若首字符是 `"`,
    //   跳到与之配对的下一个 `"` 之后再找 `'`。VB6 字符串里成对 `""` 是转义 (答单个 `"`),
    //   所以匹配下一 `"` 时若紧邻也是 `"` 要跳 2 格继续找真正的闭合。
    size_t scanFrom = 0;
    {
        // 先跳过前导空白, 定位到值的第一个字符
        size_t i = 0;
        while (i < valuePart.size() && (valuePart[i] == ' ' || valuePart[i] == '\t')) i++;
        if (i < valuePart.size() && valuePart[i] == '"') {
            size_t j = i + 1;
            while (j < valuePart.size()) {
                if (valuePart[j] == '"') {
                    if (j + 1 < valuePart.size() && valuePart[j + 1] == '"') {
                        j += 2;   // 转义的双引号, 跳两格继续
                        continue;
                    }
                    j++;          // 真正的闭合引号, 消费掉
                    break;
                }
                j++;
            }
            scanFrom = j;
        }
    }
    auto commentPos = valuePart.find('\'', scanFrom);
    if (commentPos != std::string::npos) {
        valuePart = valuePart.substr(0, commentPos);
    }

    value = parseValue(valuePart);
    return true;
}

// ============================================================
// 控件类型映射
// ============================================================

FrmControlType FrmParser::parseControlType(const std::string& typeName) {
    // typeName格式: "VB.CommandButton", "MSComctlLib.Toolbar", 等
    std::string lower = typeName;
    for (auto& c : lower) c = static_cast<char>(std::tolower(static_cast<unsigned char>(c)));

    // VB6标准控件 (VB.xxx)
    if (lower.find("vb.mdiform") != std::string::npos) return FrmControlType::MDIForm;
    if (lower.find("vb.form") != std::string::npos) return FrmControlType::Form;
    if (lower.find("vb.commandbutton") != std::string::npos) return FrmControlType::CommandButton;
    if (lower.find("vb.textbox") != std::string::npos) return FrmControlType::TextBox;
    if (lower.find("vb.label") != std::string::npos && lower.find("vb.labellistbox") == std::string::npos) return FrmControlType::Label;
    if (lower.find("vb.checkbox") != std::string::npos) return FrmControlType::CheckBox;
    if (lower.find("vb.optionbutton") != std::string::npos) return FrmControlType::OptionButton;
    if (lower.find("vb.listbox") != std::string::npos) return FrmControlType::ListBox;
    if (lower.find("vb.combobox") != std::string::npos) return FrmControlType::ComboBox;
    if (lower.find("vb.frame") != std::string::npos) return FrmControlType::Frame;
    if (lower.find("vb.picturebox") != std::string::npos) return FrmControlType::PictureBox;
    if (lower.find("vb.timer") != std::string::npos) return FrmControlType::Timer;
    if (lower.find("vb.hscrollbar") != std::string::npos) return FrmControlType::HScrollBar;
    if (lower.find("vb.vscrollbar") != std::string::npos) return FrmControlType::VScrollBar;
    if (lower.find("vb.image") != std::string::npos) return FrmControlType::Image;
    if (lower.find("vb.shape") != std::string::npos) return FrmControlType::Shape;
    if (lower.find("vb.line") != std::string::npos) return FrmControlType::Line;
    if (lower.find("vb.data") != std::string::npos) return FrmControlType::Data;
    if (lower.find("vb.ole") != std::string::npos) return FrmControlType::OLE;
    if (lower.find("vb.drivelistbox") != std::string::npos) return FrmControlType::DriveListBox;
    if (lower.find("vb.dirlistbox") != std::string::npos) return FrmControlType::DirListBox;
    if (lower.find("vb.filelistbox") != std::string::npos) return FrmControlType::FileListBox;
    if (lower.find("vb.menu") != std::string::npos) return FrmControlType::Menu;

    // WebBrowser (WebView2宿主)
    if (lower.find("webbrowser") != std::string::npos) return FrmControlType::WebBrowser;
    if (lower.find("shdocvw") != std::string::npos) return FrmControlType::WebBrowser;

    // 常见第三方控件
    if (lower.find("progressbar") != std::string::npos) return FrmControlType::ProgressBar;
    if (lower.find("toolbar") != std::string::npos) return FrmControlType::Toolbar;
    if (lower.find("statusbar") != std::string::npos) return FrmControlType::StatusBar;
    if (lower.find("commondialog") != std::string::npos) return FrmControlType::CommonDialog;
    if (lower.find("imagelist") != std::string::npos) return FrmControlType::ImageList;
    // P20-42: SSTab (TabDlg.SSTab)。必须排在 imagelist 之后、Unknown 之前;
    // "sstab" 是 TabDlg.SSTab / SSTab 两种写法的公共子串。
    if (lower.find("sstab") != std::string::npos) return FrmControlType::SSTab;
    // C30-2: TabStrip (MSComctlLib.TabStrip / TabDlg.TabStrip)。"tabstrip" 与 "sstab"
    // 互不为子串（一个是 ta-bs，一个是 ss-tab），但**必须在 sstab 之后**判：反过来的话
    // "tabstrip" 也不会命中 "sstab"，两条其实互斥；这里保持"长的在后面"这个习惯。
    if (lower.find("tabstrip") != std::string::npos) return FrmControlType::TabStrip;
    // P20-45/46: ListView / TreeView。按字符串长短排: 先 listview 再 treeview,
    // 两者互不为子串, 但都排在 sstab 之后以免误吃。
    if (lower.find("listview") != std::string::npos) return FrmControlType::ListView;
    if (lower.find("treeview") != std::string::npos) return FrmControlType::TreeView;
    // C29-DT: DTPicker (MSComCtl2.DTPicker)。"dtpicker" 与上面任何一条互不为子串,
    // 且 VB6 那侧只有这一种写法 (ProgID 也是 MSComCtl2.DTPicker.1), 排在 Unknown 前即可。
    if (lower.find("dtpicker") != std::string::npos) return FrmControlType::DTPicker;
    // C29-MV: MonthView (MSComCtl2.MonthView)。与上面几条互不为子串（"monthview" 里既没有
    // "listview" 也没有 "treeview"），排在 Unknown 前即可。
    if (lower.find("monthview") != std::string::npos) return FrmControlType::MonthView;
    // C29-RT: RichTextBox (MSFT_TextBox.RichTextBox)。"richtextbox" 不含 "vb.textbox"
    // （库里名前缀是 msft_textbox，中间没有 "vb."），所以放在 textbox 之后也安全；
    // 排在 Unknown 前即可。VB6 里另有写法 RichTextBox.RichTextBox.6 之类，同样命中这条。
    if (lower.find("richtextbox") != std::string::npos) return FrmControlType::RichTextBox;
    // C29-WS: Winsock (MSWinsockLib.Winsock / Winsock. 各种写法都收)。"winsock" 与上面任何一条
    // 互不为子串，排在 Unknown 前即可。VB6 侧另有 ProgID 写法 MSWinsockLib.Winsock.1，同样命中。
    if (lower.find("winsock") != std::string::npos) return FrmControlType::Winsock;
    // C29-SL: Slider (MSComctlLib.Slider)。"slider" 与上面任何一条互不为子串
    // （没有 "sstab"/"listview"/"treeview"/"progressbar" 之类的重叠），排在 Unknown 前即可。
    // VB6 侧另有 ProgID 写法 MSComctlLib.Slider.1，同样命中这条。
    if (lower.find("slider") != std::string::npos) return FrmControlType::Slider;
    // C30-UD: UpDown (MSComctlLib.UpDown)。"updown" 与上面任何一条互不为子串
    // ("updown" 里既没有 "dtpicker" 也没有 "monthview")，VB6 侧另有 ProgID 写法
    // MSComctlLib.UpDown.1，同样命中这条。
    if (lower.find("updown") != std::string::npos) return FrmControlType::UpDown;
    // b1004: MSComCtl2.Animation (SysAnimate32) 与 MSComCtl2.FlatScrollBar (SCROLLBAR)。
    // "flatscrollbar" 与上面任何一条都互不为子串；Animation 也排在 UpDown 之后、Unknown 之前。
    if (lower.find("flatscrollbar") != std::string::npos) return FrmControlType::FlatScrollBar;
    if (lower.find("animation") != std::string::npos) return FrmControlType::Animation;
    // C30-3: MaskEdBox (MSMask.MaskEdBox / MaskEdBox)。"maskedbox" 与上面任何一条
    // 互不为子串（既没有 "updown" 也没有 "mask" 开头的其他控件），VB6 侧另有
    // ProgID 写法 MSMask.MaskEdBox.1，同样命中这条。
    if (lower.find("maskedbox") != std::string::npos) return FrmControlType::MaskEdBox;
    // C30-4: MSComm (MSCommLib.MSComm / MSCOMM32.OCX 的各种写法)。"mscomm" 与上面任何一条
    // 互不为子串；VB6 侧另有 ProgID 写法 MSCommLib.MSComm.1，同样命中这条。
    if (lower.find("mscomm") != std::string::npos) return FrmControlType::MSComm;
    // C30-5: Adodc (MSAdodcLib.Adodc / MSADODC.OCX)。"adodc" 与上面任何一条互不为子串；
    // VB6 侧另有 ProgID 写法 MSAdodcLib.Adodc.1，同样命中。
    if (lower.find("adodc") != std::string::npos) return FrmControlType::Adodc;
    // C30-5: DataGrid (MSDataGridLib.DataGrid / MSDATGRD.OCX)。必须排在 `vb.data` 之后才对
    // —— "msdatagridlib.datagrid" 里没有 "vb.data"，两条互斥；但**不能**用 "data" 当鱼网。
    if (lower.find("datagrid") != std::string::npos) return FrmControlType::DataGrid;
    // C30-6: MSHFlexGrid / MSFlexGrid (MSHFLXGD.OCX / MSFLXGRD.OCX 的各种写法)。
    // 四种写法都要接：ProgID (mshierarchicalflexgridlib.mshflexgrid / msflexgridlib.msflexgrid)
    // 与 .frm 的 Object= 行里的 OCX 名 (mshflxgd / msflxgrd)。这两个控件共用一套 RTL ——
    // MSHFlexGrid 是 MSFlexGrid 的超集，字符串矩阵那一面完全一样。
    // 必须在 datagrid 之后：两串不互为子串，顺序只是“同类先到先得”的阅读顺序。
    if (lower.find("mshflexgrid") != std::string::npos
        || lower.find("msflexgrid") != std::string::npos
        || lower.find("mshflxgd") != std::string::npos
        || lower.find("msflxgrd") != std::string::npos) return FrmControlType::MshFlexGrid;

    // C30-10: TeeChart（TeeChart.TChart / TChart / TeeChart5.ocx 三族写法）。
    // 命中这一格就不再走 ActiveX 宿主: OCX 只有 32 位, 宿主路线下 --arch x64 永远链不上。
    // "tchart" 与上面任何一条互不为子串。
    if (lower.find("teechart") != std::string::npos
        || lower.find("tchart") != std::string::npos) return FrmControlType::TeeChart;

    // 内置 ImageCombo（MSComctlLib.ImageCombo / MSCOMCTL.OCX）：与其它 MSComctl 控件同型，
    // 不加载 OCX，由 RTL 自注册 VB6_IMAGECOMBO 容器 + owner-draw COMBOBOX 复刻。
    // "imagecombo" 与上面任何一条互不为子串（imagelist 不含 combo）。排在 Unknown 之前即可。
    if (lower.find("imagecombo") != std::string::npos) return FrmControlType::ImageCombo;

    return FrmControlType::Unknown;
}

const char* FrmParser::controlTypeToWin32Class(FrmControlType type) {
    switch (type) {
        case FrmControlType::MDIForm:       return "#32770";     // MDI父窗体 (用RegisterClass+MDICLIENT)
        case FrmControlType::Form:         return "#32770";     // 对话框类 (实际用RegisterClass)
        case FrmControlType::CommandButton: return "BUTTON";
        case FrmControlType::TextBox:      return "EDIT";
        case FrmControlType::Label:        return "STATIC";
        case FrmControlType::CheckBox:     return "BUTTON";     // BS_AUTOCHECKBOX样式
        case FrmControlType::OptionButton: return "BUTTON";     // BS_AUTORADIOBUTTON样式
        case FrmControlType::ListBox:      return "LISTBOX";
        case FrmControlType::ComboBox:     return "COMBOBOX";
        case FrmControlType::Frame:        return "BUTTON";     // BS_GROUPBOX样式
        case FrmControlType::PictureBox:   return "STATIC";     // SS_BITMAP样式
        case FrmControlType::HScrollBar:   return "SCROLLBAR";  // SBS_HORZ样式
        case FrmControlType::VScrollBar:   return "SCROLLBAR";  // SBS_VERT样式
        // C29-T: Timer 以前是"无窗口"控件 ⇒ 生成代码里的 vb6_hwnd_<timer> 恒 NULL，
        // 于是 `Timer1.Enabled = True` 这类运行期写法落到 SetPropW(NULL,...) 被静默丢。
        // 现在给它一枚自注册的**不可见**窗口当身份（注册见 vb6forms.c 的
        // vb6_RegisterTimerClass），Enabled/Interval 才找得回自己那一格计时器。
        case FrmControlType::Timer:        return "VB6_TIMER";
        case FrmControlType::Image:        return "STATIC";     // SS_BITMAP
        // ProgressBar: comctl32 通用控件类 (msctls_progress32)。
        // 不加载 mscomctl.ocx —— 本机 InprocServer32 缺失, 且 32 位 inproc
        // OCX 无法进 x64 进程; 改用 Win32 等价类复刻。
        case FrmControlType::ProgressBar:  return "msctls_progress32";
        // P20-40: StatusBar 用 comctl32 的 msctls_status32 复刻 (不加载 mscomctl.ocx)。
        // 漏掉这个 case 会被当成"不可见控件"直接 continue, 窗口根本不创建。
        case FrmControlType::StatusBar:    return "msctls_status32";
        // P20-42: SSTab —— 与 StatusBar 不同, **SysTabControl32 是 comctl32 注册好的**
        // (实测 x64/x86 进程里 GetClassInfoW 直接成功, InitCommonControlsEx 之前就在),
        // 所以这里不需要 RTL 自注册兜底。
        case FrmControlType::SSTab:        return "SysTabControl32";
        // C30-2: TabStrip 用的也是 comctl32 注册好的 **SysTabControl32**（与 SSTab 同一个
        // 窗口类，区别全在"我们不接管子控件"这一条语义上）；类已在，不需自注册兜底。
        case FrmControlType::TabStrip:     return "SysTabControl32";
        // P20-45/46: ListView/TreeView —— 与 SSTab 同型, **comctl32 已注册**
        // (实测 GetClassInfoW 直接成功), 不需要 StatusBar 那套自注册兜底。
        case FrmControlType::ListView:     return "SysListView32";
        case FrmControlType::TreeView:     return "SysTreeView32";
        // C29-DT: DTPicker —— comctl32 注册的 SysDateTimePick32 (头 6653 行
        // DATETIMEPICK_CLASSW)。类已由 vb6forms.c:67 那次 InitCommonControlsEx 的
        // ICC_DATE_CLASSES 请求过 ⇒ 与 TreeView/SSTab 同型, 不需要 RTL 自注册兜底。
        case FrmControlType::DTPicker:     return "SysDateTimePick32";
        // C29-MV: MonthView —— comctl32 注册的 SysMonthCal32（头里 MONTHCAL_CLASSW），
        // 与 DTPicker 同一族，类同样由 vb6forms.c 那次 InitCommonControlsEx 的
        // ICC_DATE_CLASSES 请求过 ⇒ 不需要 RTL 自注册兜底。
        case FrmControlType::MonthView:    return "SysMonthCal32";
        // b1004: comctl32 的 SysAnimate32（ICC_ANIMATE_CLASS 已在 vb6forms.c 申请）；
        // FlatScrollBar 用标准 SCROLLBAR 类（与 HScrollBar/VScrollBar 同类，按样式位区分）。
        case FrmControlType::Animation:     return "SysAnimate32";
        case FrmControlType::FlatScrollBar: return "SCROLLBAR";
        // C29-RT: RichTextBox —— 类不在 comctl32 里，是 Msftedit.dll 注册的 RICHEDIT50W
        // （richedit.h:41 MSFTEDIT_CLASS）。⇒ vb6_ComCtl_Init 里多了一步 LoadLibrary，
        // 否则 CreateWindowEx 直接失败（实测：类不在时 GetClassInfoW 问不出）。
        case FrmControlType::RichTextBox:  return "RICHEDIT50W";
        // C29-5a: Toolbar 同样是 comctl32 注册好的类 (ICC_BAR_CLASSES 在 vb6_ComCtl_Init
        // 里早就请求过)。以前这格缺着 + 被"ImageList || Toolbar 走 CoCreateInstance"那一组
        // 扣住 => 控件根本没窗口，读一个 tb1.Visible 就是 C2065: vb6_hwnd_tb1 未声明。
        case FrmControlType::Toolbar:      return "ToolbarWindow32";
        // C29-SL-a: Slider —— comctl32 注册的 msctls_trackbar32 (头里 TRACKBAR_CLASSW)，
        // 与 ProgressBar/Toolbar 同一族：类由 vb6forms.c 那次 InitCommonControlsEx 的
        // ICC_BAR_CLASSES 请求过 ⇒ 不需要 RTL 自注册兜底（探针 .build/slprobe 实测
        // CreateWindowEx 直接拿到句柄、类名读回就是 msctls_trackbar32）。
        case FrmControlType::Slider:       return "msctls_trackbar32";
        // C30-UD-a: UpDown —— comctl32 注册的 msctls_updown32 (头里 UPDOWN_CLASSW)，
        // 与 Slider/ProgressBar 同一族：类由 vb6forms.c 那次 InitCommonControlsEx 的
        // ICC_BAR_CLASSES 请求过 ⇒ 不需要 RTL 自注册兜底。
        case FrmControlType::UpDown:       return "msctls_updown32";
        // C30-3: MaskEdBox —— 用 Win32 的 **EDIT**（类名就写 "EDIT"，与 TextBox 同一
        // 个窗口类）。掩码不靠窗口类，靠 RTL 的 vb6forms_maskededit.c 那层状态机。
        case FrmControlType::MaskEdBox:    return "EDIT";
        // C29-1b: 文件系统三控件在 VB6 里本来就是公共控件的薄封装 —— Drive 是
        // CBS_DROPDOWNLIST 的组合框、Dir / File 是列表框。以前这三格缺映射, 创建流程
        // 把它们当"不可见控件"跳过, 于是 RTL 里那套 P20-37 填充 helper 从来没被喂过
        // 一个真句柄 (与 Shape/Line 同一类洞, 见 029 §二-2)。
        case FrmControlType::DriveListBox:   return "COMBOBOX";
        case FrmControlType::DirListBox:     return "LISTBOX";
        case FrmControlType::FileListBox:    return "LISTBOX";
        // C29-1a: Shape/Line 是 VB6 的"轻量图形控件"，RTL 里自注册了这两个类
        // (vb6forms_shape.c: vb6_RegisterShapeLineClasses → VB6_SHAPE / VB6_LINE)，
        // 但这里一直缺映射 ⇒ 创建流程把控件当"不可见控件"跳过，句柄永远是 NULL。
        case FrmControlType::Shape:        return "VB6_SHAPE";
        case FrmControlType::Line:         return "VB6_LINE";
        // D6 / C29-9: CommonDialog **不再走 MSComDlg.OCX** —— 那控件只有 32 位，x64 里
        // CoCreateInstance 直接失败，今天整枚控件是静默空转（读数全空、Show* 不出现、
        // 退出码照旧 0，见 029 §九）。这里给它一枚自注册的**不可见**类当属性宿主：
        // 有句柄才谈得上 SetPropW 存属性、GetParent 拿模态父窗（注册见 vb6forms_ctrl.c）。
        case FrmControlType::CommonDialog: return "VB6_COMMONDIALOG";
        // OLE 容器 (C29-OLE): RTL 自注册类 (vb6forms_olecon.c vb6_RegisterOleConClass)。
        // 嵌入对象依赖目标机器的 OLE 服务器 ⇒ 判据只本地跑 (用户指示), 不进 CI。
        case FrmControlType::OLE:          return "VB6_OLECONTAINER";
        // C29-Data: ODBC 后端的 Data 控件 (自注册不可见类, CommonDialog 属性宿主同款)。
        case FrmControlType::Data:         return "VB6_DATA";
        // C29-WS: Winsock —— 无外观，但**这枚的窗口要真收 WSAAsyncSelect 的 FD_\***，
        // 不像 Timer / CommonDialog 只是属性袋（类注册在 vb6forms_winsock.c）。
        case FrmControlType::Winsock:       return "VB6_WINSOCK";
        // C30-4: MSComm —— 同样无外观，但**这枚的身份窗要真收读线程投的 WM_APP+0x16**，
        // 所以也要一枚自注册类（注册在 vb6forms_mscomm.c）。Timer 那种纯属性袋不适用。
        case FrmControlType::MSComm:        return "VB6_MSCOMM";
        // C30-5: Adodc / DataGrid —— 两枚都自注册（Adodc 是属性宿主 + 隐藏引擎窗；
        // DataGrid 要真画格线/表头/选中行，所以必须是一枚真窗口）。
        case FrmControlType::Adodc:         return "VB6_ADODC";
        case FrmControlType::DataGrid:      return "VB6_DATAGRID";
    // C30-6: MSHFlexGrid / MSFlexGrid —— 自注册窗口类（字符串矩阵 + 自绘 + 键盘编辑）。
    case FrmControlType::MshFlexGrid:   return "VB6_MSHFLEXGRID";
    // C30-10: TeeChart —— 自注册窗口类 (comctl32 里没有这个类, 必须先注册)。
    case FrmControlType::TeeChart:      return "VB6_TCHART";
    // ImageCombo —— 自注册容器窗 (内嵌 owner-draw COMBOBOX; 绘制/集合/事件由 RTL 管)。
    case FrmControlType::ImageCombo:    return "VB6_IMAGECOMBO";
        case FrmControlType::Menu:         return nullptr;       // 菜单, 非窗口
        case FrmControlType::WebBrowser:  return nullptr;       // WebView2, 运行时动态创建
        default:                           return nullptr;
    }
}

const char* FrmParser::controlTypeToVb6Name(FrmControlType type) {
    switch (type) {
        case FrmControlType::MDIForm:       return "MDIForm";
        case FrmControlType::Form:         return "Form";
        case FrmControlType::CommandButton: return "CommandButton";
        case FrmControlType::TextBox:      return "TextBox";
        case FrmControlType::Label:        return "Label";
        case FrmControlType::CheckBox:     return "CheckBox";
        case FrmControlType::OptionButton: return "OptionButton";
        case FrmControlType::ListBox:      return "ListBox";
        case FrmControlType::ComboBox:     return "ComboBox";
        case FrmControlType::Frame:        return "Frame";
        case FrmControlType::PictureBox:   return "PictureBox";
        case FrmControlType::Timer:        return "Timer";
        case FrmControlType::HScrollBar:   return "HScrollBar";
        case FrmControlType::VScrollBar:   return "VScrollBar";
        case FrmControlType::Image:        return "Image";
        case FrmControlType::ProgressBar:  return "ProgressBar";
        case FrmControlType::StatusBar:    return "StatusBar";
        case FrmControlType::SSTab:        return "SSTab";
        case FrmControlType::TabStrip:     return "TabStrip";
        case FrmControlType::ListView:     return "ListView";
        case FrmControlType::TreeView:     return "TreeView";
        case FrmControlType::DTPicker:     return "DTPicker";
        case FrmControlType::MonthView:    return "MonthView";
        case FrmControlType::UpDown:       return "UpDown";
        case FrmControlType::Animation:    return "Animation";
        case FrmControlType::FlatScrollBar:return "FlatScrollBar";
        case FrmControlType::MaskEdBox:    return "MaskEdBox";
        case FrmControlType::MSComm:       return "MSComm";
        case FrmControlType::Adodc:        return "Adodc";
        case FrmControlType::DataGrid:     return "DataGrid";
    case FrmControlType::TeeChart:      return "TeeChart";
        case FrmControlType::ImageCombo:    return "ImageCombo";
        case FrmControlType::MshFlexGrid:  return "MSHFlexGrid";
        case FrmControlType::RichTextBox:  return "RichTextBox";
        case FrmControlType::Toolbar:      return "Toolbar";
        case FrmControlType::Shape:        return "Shape";
        case FrmControlType::Line:         return "Line";
        case FrmControlType::DriveListBox: return "DriveListBox";
        case FrmControlType::DirListBox:     return "DirListBox";
        case FrmControlType::FileListBox:    return "FileListBox";
        case FrmControlType::Menu:         return "Menu";
        case FrmControlType::WebBrowser:  return "WebBrowser";
        default:                           return "Control";
    }
}

} // namespace vb6c3
