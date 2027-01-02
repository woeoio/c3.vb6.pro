// ============================================================
// 本文件是**生成物** —— 不要手改。
//
// 用途: TypeLibParser::registerBuiltinMscomctlTypelib() 的内建签名表。
//       没有注册/安装 MSCOMCTL.OCX 的机器上，VBP 的
//       Object={831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.x#0; Mscomctl.ocx
//       仍拿到与真库完全相同的 coclass / 接口 / 成员 / 枚举 / 事件源。
//
// 来源: `C3.exe --typelib MSCOMCTL.OCX --dump-com-sigs MSComctlLib` 的输出,
//       再由 scripts\gen_builtin_mscomctl_sigs.ps1 机械转换。
//       生成时间: 2027-01-02 19:34:18
//       源库: C:\Windows\System32\MSCOMCTL.OCX
//
// 64 位: OLE_HANDLE 别名在 TypeLibParser::mapTypeDesc 中投影为 LongPtr,
//         因此 hWnd / hImageList / Draw(hDC) 在 x86/x64 都是正确宽度。
//
// 验收: scripts\check_b1000_mscomctl_typelib.ps1 —— 同一份夹具在「默认」与
//       C3_TEST_NO_MSCOMCTL_TLB=1 两种编译下，发出的 C 必须逐字节相同。
// ============================================================

struct BuiltinParam { const char* name; Vb6Type type; ComParamDir dir; bool opt; const char* typeName; };
struct BuiltinMember { const char* real; ComMemberKind kind; Vb6Type ret; const char* retName; int32_t memid; int32_t vtbl; int nparams; const BuiltinParam* params; };
struct BuiltinIface { const char* name; const char* iid; const char* dfltName; const char* dfltReal; bool dual; bool dispatch; int nmembers; const BuiltinMember* members; };
struct BuiltinClass { const char* cls; const char* progId; const char* clsid; int ifaceIdx; int sourceIdx; };
struct BuiltinEnumMember { const char* name; int64_t value; };
struct BuiltinEnum { const char* name; int nmembers; const BuiltinEnumMember* members; };

static const BuiltinParam kMSP_0_0[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "ppvObj", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_0_3[] = {
    { "pctinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_0_4[] = {
    { "itinfo", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "pptinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_0_5[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "rgszNames", Vb6Type::Byte, ComParamDir::In, false, "" },
    { "cNames", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "rgdispid", Vb6Type::Long, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_0_6[] = {
    { "dispidMember", Vb6Type::Long, ComParamDir::In, false, "" },
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "wFlags", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "pdispparams", Vb6Type::Object, ComParamDir::In, false, "DISPPARAMS" },
    { "pvarResult", Vb6Type::Object, ComParamDir::Out, false, "" },
    { "pexcepinfo", Vb6Type::Object, ComParamDir::Out, false, "EXCEPINFO" },
    { "puArgErr", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_0_8[] = {
    { "sFormat", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_0_9[] = {
    { "sFormat", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_0_10[] = {
    { "vValue", Vb6Type::Variant, ComParamDir::In, true, "" },
    { "vFormat", Vb6Type::Variant, ComParamDir::In, true, "" },
};
static const BuiltinMember kMSM_0[] = {
    { "QueryInterface", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610612736, 7, 2, kMSP_0_0 },
    { "AddRef", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612737, 1, 0, nullptr },
    { "Release", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612738, 2, 0, nullptr },
    { "GetTypeInfoCount", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678272, 3, 1, kMSP_0_3 },
    { "GetTypeInfo", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678273, 4, 3, kMSP_0_4 },
    { "GetIDsOfNames", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610678274, 5, 5, kMSP_0_5 },
    { "Invoke", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678275, 6, 8, kMSP_0_6 },
    { "Clear", ComMemberKind::Method, Vb6Type::Empty, nullptr, 1, 7, 0, nullptr },
    { "GetData", ComMemberKind::Method, Vb6Type::Variant, nullptr, 2, 8, 1, kMSP_0_8 },
    { "GetFormat", ComMemberKind::Method, Vb6Type::Boolean, nullptr, 3, 9, 1, kMSP_0_9 },
    { "SetData", ComMemberKind::Method, Vb6Type::Empty, nullptr, 4, 10, 2, kMSP_0_10 },
    { "Files", ComMemberKind::PropertyGet, Vb6Type::Object, "IVBDataObjectFiles", 5, 11, 0, nullptr },
};

static const BuiltinParam kMSP_1_0[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "ppvObj", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_1_3[] = {
    { "pctinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_1_4[] = {
    { "itinfo", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "pptinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_1_5[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "rgszNames", Vb6Type::Byte, ComParamDir::In, false, "" },
    { "cNames", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "rgdispid", Vb6Type::Long, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_1_6[] = {
    { "dispidMember", Vb6Type::Long, ComParamDir::In, false, "" },
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "wFlags", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "pdispparams", Vb6Type::Object, ComParamDir::In, false, "DISPPARAMS" },
    { "pvarResult", Vb6Type::Object, ComParamDir::Out, false, "" },
    { "pexcepinfo", Vb6Type::Object, ComParamDir::Out, false, "EXCEPINFO" },
    { "puArgErr", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_1_7[] = {
    { "lIndex", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_1_9[] = {
    { "bstrFilename", Vb6Type::String, ComParamDir::In, false, "" },
    { "vIndex", Vb6Type::Variant, ComParamDir::In, true, "" },
};
static const BuiltinParam kMSP_1_11[] = {
    { "vIndex", Vb6Type::Variant, ComParamDir::In, false, "" },
};
static const BuiltinMember kMSM_1[] = {
    { "QueryInterface", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610612736, 7, 2, kMSP_1_0 },
    { "AddRef", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612737, 1, 0, nullptr },
    { "Release", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612738, 2, 0, nullptr },
    { "GetTypeInfoCount", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678272, 3, 1, kMSP_1_3 },
    { "GetTypeInfo", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678273, 4, 3, kMSP_1_4 },
    { "GetIDsOfNames", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610678274, 5, 5, kMSP_1_5 },
    { "Invoke", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678275, 6, 8, kMSP_1_6 },
    { "Item", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 0, 7, 1, kMSP_1_7 },
    { "Count", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, 1, 8, 0, nullptr },
    { "Add", ComMemberKind::Method, Vb6Type::Empty, nullptr, 2, 9, 2, kMSP_1_9 },
    { "Clear", ComMemberKind::Method, Vb6Type::Empty, nullptr, 3, 10, 0, nullptr },
    { "Remove", ComMemberKind::Method, Vb6Type::Empty, nullptr, 4, 11, 1, kMSP_1_11 },
    { "_NewEnum", ComMemberKind::Method, Vb6Type::Object, nullptr, -4, 12, 0, nullptr },
};

static const BuiltinParam kMSP_2_0[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "ppvObj", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_2_3[] = {
    { "pctinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_2_4[] = {
    { "itinfo", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "pptinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_2_5[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "rgszNames", Vb6Type::Byte, ComParamDir::In, false, "" },
    { "cNames", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "rgdispid", Vb6Type::Long, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_2_6[] = {
    { "dispidMember", Vb6Type::Long, ComParamDir::In, false, "" },
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "wFlags", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "pdispparams", Vb6Type::Object, ComParamDir::In, false, "DISPPARAMS" },
    { "pvarResult", Vb6Type::Object, ComParamDir::Out, false, "" },
    { "pexcepinfo", Vb6Type::Object, ComParamDir::Out, false, "EXCEPINFO" },
    { "puArgErr", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_2_8[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "ITabs" },
};
static const BuiltinParam kMSP_2_10[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_2_12[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "Font" },
};
static const BuiltinParam kMSP_2_14[] = {
    { "p0", Vb6Type::LongPtr, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_2_16[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "Picture" },
};
static const BuiltinParam kMSP_2_17[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "Picture" },
};
static const BuiltinParam kMSP_2_19[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_2_21[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "TabStyleConstants" },
};
static const BuiltinParam kMSP_2_23[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_2_25[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "TabWidthStyleConstants" },
};
static const BuiltinParam kMSP_2_27[] = {
    { "p0", Vb6Type::Single, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_2_29[] = {
    { "p0", Vb6Type::Single, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_2_31[] = {
    { "p0", Vb6Type::Single, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_2_33[] = {
    { "p0", Vb6Type::Single, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_2_35[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "MousePointerConstants" },
};
static const BuiltinParam kMSP_2_37[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_2_38[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_2_40[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_2_42[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_2_44[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "ITab" },
};
static const BuiltinParam kMSP_2_45[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_2_47[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "OLEDropConstants" },
};
static const BuiltinParam kMSP_2_52[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_2_54[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_2_56[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "PlacementConstants" },
};
static const BuiltinParam kMSP_2_58[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_2_60[] = {
    { "p0", Vb6Type::Single, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_2_62[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "TabSelStyleConstants" },
};
static const BuiltinMember kMSM_2[] = {
    { "QueryInterface", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610612736, 7, 2, kMSP_2_0 },
    { "AddRef", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612737, 1, 0, nullptr },
    { "Release", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612738, 2, 0, nullptr },
    { "GetTypeInfoCount", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678272, 3, 1, kMSP_2_3 },
    { "GetTypeInfo", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678273, 4, 3, kMSP_2_4 },
    { "GetIDsOfNames", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610678274, 5, 5, kMSP_2_5 },
    { "Invoke", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678275, 6, 8, kMSP_2_6 },
    { "Tabs", ComMemberKind::PropertyGet, Vb6Type::Object, "ITabs", 4, 7, 0, nullptr },
    { "Tabs", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 4, 8, 1, kMSP_2_8 },
    { "Enabled", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, -514, 9, 0, nullptr },
    { "Enabled", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -514, 10, 1, kMSP_2_10 },
    { "Font", ComMemberKind::PropertyGet, Vb6Type::Object, "Font", -512, 11, 0, nullptr },
    { "Font", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, -512, 12, 1, kMSP_2_12 },
    { "hWnd", ComMemberKind::PropertyGet, Vb6Type::LongPtr, nullptr, -515, 13, 0, nullptr },
    { "hWnd", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -515, 14, 1, kMSP_2_14 },
    { "MouseIcon", ComMemberKind::PropertyGet, Vb6Type::Object, "Picture", 5, 15, 0, nullptr },
    { "MouseIcon", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 5, 16, 1, kMSP_2_16 },
    { "MouseIcon", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 5, 17, 1, kMSP_2_17 },
    { "MultiRow", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 1, 18, 0, nullptr },
    { "MultiRow", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1, 19, 1, kMSP_2_19 },
    { "Style", ComMemberKind::PropertyGet, Vb6Type::Long, "TabStyleConstants", 6, 20, 0, nullptr },
    { "Style", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 6, 21, 1, kMSP_2_21 },
    { "TabFixedWidth", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 7, 22, 0, nullptr },
    { "TabFixedWidth", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 7, 23, 1, kMSP_2_23 },
    { "TabWidthStyle", ComMemberKind::PropertyGet, Vb6Type::Long, "TabWidthStyleConstants", 8, 24, 0, nullptr },
    { "TabWidthStyle", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 8, 25, 1, kMSP_2_25 },
    { "ClientTop", ComMemberKind::PropertyGet, Vb6Type::Single, nullptr, 9, 26, 0, nullptr },
    { "ClientTop", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 9, 27, 1, kMSP_2_27 },
    { "ClientLeft", ComMemberKind::PropertyGet, Vb6Type::Single, nullptr, 10, 28, 0, nullptr },
    { "ClientLeft", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 10, 29, 1, kMSP_2_29 },
    { "ClientHeight", ComMemberKind::PropertyGet, Vb6Type::Single, nullptr, 11, 30, 0, nullptr },
    { "ClientHeight", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 11, 31, 1, kMSP_2_31 },
    { "ClientWidth", ComMemberKind::PropertyGet, Vb6Type::Single, nullptr, 12, 32, 0, nullptr },
    { "ClientWidth", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 12, 33, 1, kMSP_2_33 },
    { "MousePointer", ComMemberKind::PropertyGet, Vb6Type::Long, "MousePointerConstants", 2, 34, 0, nullptr },
    { "MousePointer", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 2, 35, 1, kMSP_2_35 },
    { "ImageList", ComMemberKind::PropertyGet, Vb6Type::Object, nullptr, 13, 36, 0, nullptr },
    { "ImageList", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 13, 37, 1, kMSP_2_37 },
    { "ImageList", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 13, 38, 1, kMSP_2_38 },
    { "TabFixedHeight", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 14, 39, 0, nullptr },
    { "TabFixedHeight", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 14, 40, 1, kMSP_2_40 },
    { "ShowTips", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 3, 41, 0, nullptr },
    { "ShowTips", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 3, 42, 1, kMSP_2_42 },
    { "SelectedItem", ComMemberKind::PropertyGet, Vb6Type::Object, "ITab", 15, 43, 0, nullptr },
    { "SelectedItem", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 15, 44, 1, kMSP_2_44 },
    { "SelectedItem", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 15, 45, 1, kMSP_2_45 },
    { "OLEDropMode", ComMemberKind::PropertyGet, Vb6Type::Long, "OLEDropConstants", 1551, 46, 0, nullptr },
    { "OLEDropMode", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1551, 47, 1, kMSP_2_47 },
    { "Refresh", ComMemberKind::Method, Vb6Type::Empty, nullptr, -550, 48, 0, nullptr },
    { "OLEDrag", ComMemberKind::Method, Vb6Type::Empty, nullptr, 1552, 49, 0, nullptr },
    { "AboutBox", ComMemberKind::Method, Vb6Type::Empty, nullptr, -552, 50, 0, nullptr },
    { "HotTracking", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 16, 51, 0, nullptr },
    { "HotTracking", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 16, 52, 1, kMSP_2_52 },
    { "MultiSelect", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 17, 53, 0, nullptr },
    { "MultiSelect", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 17, 54, 1, kMSP_2_54 },
    { "Placement", ComMemberKind::PropertyGet, Vb6Type::Long, "PlacementConstants", 18, 55, 0, nullptr },
    { "Placement", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 18, 56, 1, kMSP_2_56 },
    { "Separators", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 19, 57, 0, nullptr },
    { "Separators", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 19, 58, 1, kMSP_2_58 },
    { "TabMinWidth", ComMemberKind::PropertyGet, Vb6Type::Single, nullptr, 20, 59, 0, nullptr },
    { "TabMinWidth", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 20, 60, 1, kMSP_2_60 },
    { "TabStyle", ComMemberKind::PropertyGet, Vb6Type::Long, "TabSelStyleConstants", 21, 61, 0, nullptr },
    { "TabStyle", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 21, 62, 1, kMSP_2_62 },
    { "DeselectAll", ComMemberKind::Method, Vb6Type::Empty, nullptr, 22, 63, 0, nullptr },
};

static const BuiltinParam kMSP_3_1[] = {
    { "KeyCode", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_3_2[] = {
    { "KeyAscii", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_3_3[] = {
    { "KeyCode", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_3_4[] = {
    { "Button", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "x", Vb6Type::Long, ComParamDir::In, false, "" },
    { "y", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_3_5[] = {
    { "Button", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "x", Vb6Type::Long, ComParamDir::In, false, "" },
    { "y", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_3_6[] = {
    { "Button", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "x", Vb6Type::Long, ComParamDir::In, false, "" },
    { "y", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_3_7[] = {
    { "Cancel", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_3_8[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "AllowedEffects", Vb6Type::Long, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_3_9[] = {
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
    { "DefaultCursors", Vb6Type::Boolean, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_3_10[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "DataFormat", Vb6Type::Integer, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_3_11[] = {
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_3_12[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
    { "Button", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "x", Vb6Type::Single, ComParamDir::InOut, false, "" },
    { "y", Vb6Type::Single, ComParamDir::InOut, false, "" },
    { "State", Vb6Type::Integer, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_3_13[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
    { "Button", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "x", Vb6Type::Single, ComParamDir::InOut, false, "" },
    { "y", Vb6Type::Single, ComParamDir::InOut, false, "" },
};
static const BuiltinMember kMSM_3[] = {
    { "Click", ComMemberKind::Method, Vb6Type::Empty, nullptr, -600, 7, 0, nullptr },
    { "KeyDown", ComMemberKind::Method, Vb6Type::Empty, nullptr, -602, 8, 2, kMSP_3_1 },
    { "KeyPress", ComMemberKind::Method, Vb6Type::Empty, nullptr, -603, 9, 1, kMSP_3_2 },
    { "KeyUp", ComMemberKind::Method, Vb6Type::Empty, nullptr, -604, 10, 2, kMSP_3_3 },
    { "MouseDown", ComMemberKind::Method, Vb6Type::Empty, nullptr, -605, 11, 4, kMSP_3_4 },
    { "MouseMove", ComMemberKind::Method, Vb6Type::Empty, nullptr, -606, 12, 4, kMSP_3_5 },
    { "MouseUp", ComMemberKind::Method, Vb6Type::Empty, nullptr, -607, 13, 4, kMSP_3_6 },
    { "BeforeClick", ComMemberKind::Method, Vb6Type::Empty, nullptr, 1, 14, 1, kMSP_3_7 },
    { "OLEStartDrag", ComMemberKind::Method, Vb6Type::Long, nullptr, 1550, 15, 2, kMSP_3_8 },
    { "OLEGiveFeedback", ComMemberKind::Method, Vb6Type::Boolean, nullptr, 1551, 16, 2, kMSP_3_9 },
    { "OLESetData", ComMemberKind::Method, Vb6Type::Integer, nullptr, 1552, 17, 2, kMSP_3_10 },
    { "OLECompleteDrag", ComMemberKind::Method, Vb6Type::Long, nullptr, 1553, 18, 1, kMSP_3_11 },
    { "OLEDragOver", ComMemberKind::Method, Vb6Type::Integer, nullptr, 1554, 19, 7, kMSP_3_12 },
    { "OLEDragDrop", ComMemberKind::Method, Vb6Type::Single, nullptr, 1555, 20, 6, kMSP_3_13 },
};

static const BuiltinParam kMSP_4_0[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "ppvObj", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_4_3[] = {
    { "pctinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_4_4[] = {
    { "itinfo", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "pptinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_4_5[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "rgszNames", Vb6Type::Byte, ComParamDir::In, false, "" },
    { "cNames", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "rgdispid", Vb6Type::Long, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_4_6[] = {
    { "dispidMember", Vb6Type::Long, ComParamDir::In, false, "" },
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "wFlags", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "pdispparams", Vb6Type::Object, ComParamDir::In, false, "DISPPARAMS" },
    { "pvarResult", Vb6Type::Object, ComParamDir::Out, false, "" },
    { "pexcepinfo", Vb6Type::Object, ComParamDir::Out, false, "EXCEPINFO" },
    { "puArgErr", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_4_8[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_4_9[] = {
    { "pvIndex", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_4_10[] = {
    { "pvIndex", Vb6Type::Object, ComParamDir::In, false, "" },
    { "p1", Vb6Type::Object, ComParamDir::In, false, "ITab" },
};
static const BuiltinParam kMSP_4_11[] = {
    { "pvIndex", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_4_12[] = {
    { "pvIndex", Vb6Type::Object, ComParamDir::In, false, "" },
    { "p1", Vb6Type::Object, ComParamDir::In, false, "ITab" },
};
static const BuiltinParam kMSP_4_13[] = {
    { "pvIndex", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_4_15[] = {
    { "pvIndex", Vb6Type::Object, ComParamDir::In, true, "" },
    { "pvKey", Vb6Type::Object, ComParamDir::In, true, "" },
    { "pvCaption", Vb6Type::Object, ComParamDir::In, true, "" },
    { "pvImage", Vb6Type::Object, ComParamDir::In, true, "" },
};
static const BuiltinMember kMSM_4[] = {
    { "QueryInterface", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610612736, 7, 2, kMSP_4_0 },
    { "AddRef", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612737, 1, 0, nullptr },
    { "Release", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612738, 2, 0, nullptr },
    { "GetTypeInfoCount", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678272, 3, 1, kMSP_4_3 },
    { "GetTypeInfo", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678273, 4, 3, kMSP_4_4 },
    { "GetIDsOfNames", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610678274, 5, 5, kMSP_4_5 },
    { "Invoke", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678275, 6, 8, kMSP_4_6 },
    { "Count", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 1, 7, 0, nullptr },
    { "Count", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1, 8, 1, kMSP_4_8 },
    { "ControlDefault", ComMemberKind::PropertyGet, Vb6Type::Object, "ITab", 0, 9, 1, kMSP_4_9 },
    { "ControlDefault", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 0, 10, 2, kMSP_4_10 },
    { "Item", ComMemberKind::PropertyGet, Vb6Type::Object, "ITab", 2, 11, 1, kMSP_4_11 },
    { "Item", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 2, 12, 2, kMSP_4_12 },
    { "Remove", ComMemberKind::Method, Vb6Type::Empty, nullptr, 3, 13, 1, kMSP_4_13 },
    { "Clear", ComMemberKind::Method, Vb6Type::Empty, nullptr, 4, 14, 0, nullptr },
    { "Add", ComMemberKind::Method, Vb6Type::Object, "ITab", 5, 15, 4, kMSP_4_15 },
    { "_NewEnum", ComMemberKind::Method, Vb6Type::Object, nullptr, -4, 16, 0, nullptr },
};

static const BuiltinParam kMSP_5_0[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "ppvObj", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_5_3[] = {
    { "pctinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_5_4[] = {
    { "itinfo", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "pptinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_5_5[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "rgszNames", Vb6Type::Byte, ComParamDir::In, false, "" },
    { "cNames", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "rgdispid", Vb6Type::Long, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_5_6[] = {
    { "dispidMember", Vb6Type::Long, ComParamDir::In, false, "" },
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "wFlags", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "pdispparams", Vb6Type::Object, ComParamDir::In, false, "DISPPARAMS" },
    { "pvarResult", Vb6Type::Object, ComParamDir::Out, false, "" },
    { "pexcepinfo", Vb6Type::Object, ComParamDir::Out, false, "EXCEPINFO" },
    { "puArgErr", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_5_8[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_5_10[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_5_12[] = {
    { "p0", Vb6Type::Variant, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_5_14[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_5_16[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_5_18[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_5_20[] = {
    { "p0", Vb6Type::Single, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_5_22[] = {
    { "p0", Vb6Type::Single, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_5_24[] = {
    { "p0", Vb6Type::Single, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_5_26[] = {
    { "p0", Vb6Type::Single, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_5_28[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_5_30[] = {
    { "p0", Vb6Type::Variant, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_5_32[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_5_33[] = {
    { "p0", Vb6Type::Variant, ComParamDir::In, false, "" },
};
static const BuiltinMember kMSM_5[] = {
    { "QueryInterface", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610612736, 7, 2, kMSP_5_0 },
    { "AddRef", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612737, 1, 0, nullptr },
    { "Release", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612738, 2, 0, nullptr },
    { "GetTypeInfoCount", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678272, 3, 1, kMSP_5_3 },
    { "GetTypeInfo", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678273, 4, 3, kMSP_5_4 },
    { "GetIDsOfNames", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610678274, 5, 5, kMSP_5_5 },
    { "Invoke", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678275, 6, 8, kMSP_5_6 },
    { "_ObjectDefault", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 0, 7, 0, nullptr },
    { "_ObjectDefault", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 0, 8, 1, kMSP_5_8 },
    { "Caption", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 2, 9, 0, nullptr },
    { "Caption", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 2, 10, 1, kMSP_5_10 },
    { "Tag", ComMemberKind::PropertyGet, Vb6Type::Variant, nullptr, 1, 11, 0, nullptr },
    { "Tag", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1, 12, 1, kMSP_5_12 },
    { "Index", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 3, 13, 0, nullptr },
    { "Index", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 3, 14, 1, kMSP_5_14 },
    { "Key", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 4, 15, 0, nullptr },
    { "Key", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 4, 16, 1, kMSP_5_16 },
    { "ToolTipText", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 5, 17, 0, nullptr },
    { "ToolTipText", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 5, 18, 1, kMSP_5_18 },
    { "Width", ComMemberKind::PropertyGet, Vb6Type::Single, nullptr, 6, 19, 0, nullptr },
    { "Width", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 6, 20, 1, kMSP_5_20 },
    { "Height", ComMemberKind::PropertyGet, Vb6Type::Single, nullptr, 7, 21, 0, nullptr },
    { "Height", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 7, 22, 1, kMSP_5_22 },
    { "Top", ComMemberKind::PropertyGet, Vb6Type::Single, nullptr, 8, 23, 0, nullptr },
    { "Top", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 8, 24, 1, kMSP_5_24 },
    { "Left", ComMemberKind::PropertyGet, Vb6Type::Single, nullptr, 9, 25, 0, nullptr },
    { "Left", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 9, 26, 1, kMSP_5_26 },
    { "Selected", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 10, 27, 0, nullptr },
    { "Selected", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 10, 28, 1, kMSP_5_28 },
    { "Image", ComMemberKind::PropertyGet, Vb6Type::Variant, nullptr, 11, 29, 0, nullptr },
    { "Image", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 11, 30, 1, kMSP_5_30 },
    { "HighLighted", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 12, 31, 0, nullptr },
    { "HighLighted", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 12, 32, 1, kMSP_5_32 },
    { "Tag", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 1, 33, 1, kMSP_5_33 },
};

static const BuiltinParam kMSP_6_0[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "ppvObj", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_6_3[] = {
    { "pctinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_6_4[] = {
    { "itinfo", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "pptinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_6_5[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "rgszNames", Vb6Type::Byte, ComParamDir::In, false, "" },
    { "cNames", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "rgdispid", Vb6Type::Long, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_6_6[] = {
    { "dispidMember", Vb6Type::Long, ComParamDir::In, false, "" },
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "wFlags", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "pdispparams", Vb6Type::Object, ComParamDir::In, false, "DISPPARAMS" },
    { "pvarResult", Vb6Type::Object, ComParamDir::Out, false, "" },
    { "pexcepinfo", Vb6Type::Object, ComParamDir::Out, false, "EXCEPINFO" },
    { "puArgErr", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_6_8[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "AppearanceConstants" },
};
static const BuiltinParam kMSP_6_10[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_12[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "IButtons" },
};
static const BuiltinParam kMSP_6_15[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_17[] = {
    { "p0", Vb6Type::LongPtr, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_19[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "Picture" },
};
static const BuiltinParam kMSP_6_20[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "Picture" },
};
static const BuiltinParam kMSP_6_22[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "MousePointerConstants" },
};
static const BuiltinParam kMSP_6_24[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_25[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_27[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_29[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "BorderStyleConstants" },
};
static const BuiltinParam kMSP_6_31[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_33[] = {
    { "p0", Vb6Type::Single, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_35[] = {
    { "p0", Vb6Type::Single, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_37[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_39[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_41[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "OLEDropConstants" },
};
static const BuiltinParam kMSP_6_44[] = {
    { "Key", Vb6Type::String, ComParamDir::In, false, "" },
    { "Subkey", Vb6Type::String, ComParamDir::In, false, "" },
    { "Value", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_45[] = {
    { "Key", Vb6Type::String, ComParamDir::In, false, "" },
    { "Subkey", Vb6Type::String, ComParamDir::In, false, "" },
    { "Value", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_49[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_50[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_52[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_53[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_55[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "ToolbarStyleConstants" },
};
static const BuiltinParam kMSP_6_57[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "ToolbarTextAlignConstants" },
};
static const BuiltinMember kMSM_6[] = {
    { "QueryInterface", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610612736, 7, 2, kMSP_6_0 },
    { "AddRef", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612737, 1, 0, nullptr },
    { "Release", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612738, 2, 0, nullptr },
    { "GetTypeInfoCount", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678272, 3, 1, kMSP_6_3 },
    { "GetTypeInfo", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678273, 4, 3, kMSP_6_4 },
    { "GetIDsOfNames", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610678274, 5, 5, kMSP_6_5 },
    { "Invoke", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678275, 6, 8, kMSP_6_6 },
    { "Appearance", ComMemberKind::PropertyGet, Vb6Type::Long, "AppearanceConstants", -520, 7, 0, nullptr },
    { "Appearance", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -520, 8, 1, kMSP_6_8 },
    { "AllowCustomize", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 2, 9, 0, nullptr },
    { "AllowCustomize", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 2, 10, 1, kMSP_6_10 },
    { "Buttons", ComMemberKind::PropertyGet, Vb6Type::Object, "IButtons", 3, 11, 0, nullptr },
    { "Buttons", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 3, 12, 1, kMSP_6_12 },
    { "Controls", ComMemberKind::PropertyGet, Vb6Type::Object, "IControls", 15, 13, 0, nullptr },
    { "Enabled", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, -514, 14, 0, nullptr },
    { "Enabled", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -514, 15, 1, kMSP_6_15 },
    { "hWnd", ComMemberKind::PropertyGet, Vb6Type::LongPtr, nullptr, -515, 16, 0, nullptr },
    { "hWnd", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -515, 17, 1, kMSP_6_17 },
    { "MouseIcon", ComMemberKind::PropertyGet, Vb6Type::Object, "Picture", 4, 18, 0, nullptr },
    { "MouseIcon", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 4, 19, 1, kMSP_6_19 },
    { "MouseIcon", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 4, 20, 1, kMSP_6_20 },
    { "MousePointer", ComMemberKind::PropertyGet, Vb6Type::Long, "MousePointerConstants", 1, 21, 0, nullptr },
    { "MousePointer", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1, 22, 1, kMSP_6_22 },
    { "ImageList", ComMemberKind::PropertyGet, Vb6Type::Object, nullptr, 5, 23, 0, nullptr },
    { "ImageList", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 5, 24, 1, kMSP_6_24 },
    { "ImageList", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 5, 25, 1, kMSP_6_25 },
    { "ShowTips", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 6, 26, 0, nullptr },
    { "ShowTips", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 6, 27, 1, kMSP_6_27 },
    { "BorderStyle", ComMemberKind::PropertyGet, Vb6Type::Long, "BorderStyleConstants", -504, 28, 0, nullptr },
    { "BorderStyle", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -504, 29, 1, kMSP_6_29 },
    { "Wrappable", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 7, 30, 0, nullptr },
    { "Wrappable", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 7, 31, 1, kMSP_6_31 },
    { "ButtonHeight", ComMemberKind::PropertyGet, Vb6Type::Single, nullptr, 8, 32, 0, nullptr },
    { "ButtonHeight", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 8, 33, 1, kMSP_6_33 },
    { "ButtonWidth", ComMemberKind::PropertyGet, Vb6Type::Single, nullptr, 9, 34, 0, nullptr },
    { "ButtonWidth", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 9, 35, 1, kMSP_6_35 },
    { "HelpContextID", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, 13, 36, 0, nullptr },
    { "HelpContextID", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 13, 37, 1, kMSP_6_37 },
    { "HelpFile", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 14, 38, 0, nullptr },
    { "HelpFile", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 14, 39, 1, kMSP_6_39 },
    { "OLEDropMode", ComMemberKind::PropertyGet, Vb6Type::Long, "OLEDropConstants", 1551, 40, 0, nullptr },
    { "OLEDropMode", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1551, 41, 1, kMSP_6_41 },
    { "Refresh", ComMemberKind::Method, Vb6Type::Empty, nullptr, -550, 42, 0, nullptr },
    { "Customize", ComMemberKind::Method, Vb6Type::Empty, nullptr, 10, 43, 0, nullptr },
    { "SaveToolbar", ComMemberKind::Method, Vb6Type::Empty, nullptr, 11, 44, 3, kMSP_6_44 },
    { "RestoreToolbar", ComMemberKind::Method, Vb6Type::Empty, nullptr, 12, 45, 3, kMSP_6_45 },
    { "OLEDrag", ComMemberKind::Method, Vb6Type::Empty, nullptr, 1552, 46, 0, nullptr },
    { "AboutBox", ComMemberKind::Method, Vb6Type::Empty, nullptr, -552, 47, 0, nullptr },
    { "DisabledImageList", ComMemberKind::PropertyGet, Vb6Type::Object, nullptr, 17, 48, 0, nullptr },
    { "DisabledImageList", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 17, 49, 1, kMSP_6_49 },
    { "DisabledImageList", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 17, 50, 1, kMSP_6_50 },
    { "HotImageList", ComMemberKind::PropertyGet, Vb6Type::Object, nullptr, 18, 51, 0, nullptr },
    { "HotImageList", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 18, 52, 1, kMSP_6_52 },
    { "HotImageList", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 18, 53, 1, kMSP_6_53 },
    { "Style", ComMemberKind::PropertyGet, Vb6Type::Long, "ToolbarStyleConstants", 16, 54, 0, nullptr },
    { "Style", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 16, 55, 1, kMSP_6_55 },
    { "TextAlignment", ComMemberKind::PropertyGet, Vb6Type::Long, "ToolbarTextAlignConstants", 19, 56, 0, nullptr },
    { "TextAlignment", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 19, 57, 1, kMSP_6_57 },
};

static const BuiltinParam kMSP_7_0[] = {
    { "Button", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_7_3[] = {
    { "Button", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "x", Vb6Type::Long, ComParamDir::In, false, "" },
    { "y", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_7_4[] = {
    { "Button", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "x", Vb6Type::Long, ComParamDir::In, false, "" },
    { "y", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_7_5[] = {
    { "Button", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "x", Vb6Type::Long, ComParamDir::In, false, "" },
    { "y", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_7_7[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "AllowedEffects", Vb6Type::Long, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_7_8[] = {
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
    { "DefaultCursors", Vb6Type::Boolean, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_7_9[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "DataFormat", Vb6Type::Integer, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_7_10[] = {
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_7_11[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
    { "Button", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "x", Vb6Type::Single, ComParamDir::InOut, false, "" },
    { "y", Vb6Type::Single, ComParamDir::InOut, false, "" },
    { "State", Vb6Type::Integer, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_7_12[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
    { "Button", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "x", Vb6Type::Single, ComParamDir::InOut, false, "" },
    { "y", Vb6Type::Single, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_7_13[] = {
    { "ButtonMenu", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_7_14[] = {
    { "Button", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinMember kMSM_7[] = {
    { "ButtonClick", ComMemberKind::Method, Vb6Type::Empty, nullptr, 1, 7, 1, kMSP_7_0 },
    { "Change", ComMemberKind::Method, Vb6Type::Empty, nullptr, 2, 8, 0, nullptr },
    { "Click", ComMemberKind::Method, Vb6Type::Empty, nullptr, -600, 9, 0, nullptr },
    { "MouseDown", ComMemberKind::Method, Vb6Type::Empty, nullptr, -605, 10, 4, kMSP_7_3 },
    { "MouseMove", ComMemberKind::Method, Vb6Type::Empty, nullptr, -606, 11, 4, kMSP_7_4 },
    { "MouseUp", ComMemberKind::Method, Vb6Type::Empty, nullptr, -607, 12, 4, kMSP_7_5 },
    { "DblClick", ComMemberKind::Method, Vb6Type::Empty, nullptr, -601, 13, 0, nullptr },
    { "OLEStartDrag", ComMemberKind::Method, Vb6Type::Long, nullptr, 1550, 14, 2, kMSP_7_7 },
    { "OLEGiveFeedback", ComMemberKind::Method, Vb6Type::Boolean, nullptr, 1551, 15, 2, kMSP_7_8 },
    { "OLESetData", ComMemberKind::Method, Vb6Type::Integer, nullptr, 1552, 16, 2, kMSP_7_9 },
    { "OLECompleteDrag", ComMemberKind::Method, Vb6Type::Long, nullptr, 1553, 17, 1, kMSP_7_10 },
    { "OLEDragOver", ComMemberKind::Method, Vb6Type::Integer, nullptr, 1554, 18, 7, kMSP_7_11 },
    { "OLEDragDrop", ComMemberKind::Method, Vb6Type::Single, nullptr, 1555, 19, 6, kMSP_7_12 },
    { "ButtonMenuClick", ComMemberKind::Method, Vb6Type::Empty, nullptr, 3, 20, 1, kMSP_7_13 },
    { "ButtonDropDown", ComMemberKind::Method, Vb6Type::Empty, nullptr, 4, 21, 1, kMSP_7_14 },
};

static const BuiltinParam kMSP_8_0[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "ppvObj", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_8_3[] = {
    { "pctinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_8_4[] = {
    { "itinfo", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "pptinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_8_5[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "rgszNames", Vb6Type::Byte, ComParamDir::In, false, "" },
    { "cNames", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "rgdispid", Vb6Type::Long, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_8_6[] = {
    { "dispidMember", Vb6Type::Long, ComParamDir::In, false, "" },
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "wFlags", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "pdispparams", Vb6Type::Object, ComParamDir::In, false, "DISPPARAMS" },
    { "pvarResult", Vb6Type::Object, ComParamDir::Out, false, "" },
    { "pexcepinfo", Vb6Type::Object, ComParamDir::Out, false, "EXCEPINFO" },
    { "puArgErr", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_8_8[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_8_9[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_8_10[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, false, "" },
    { "p1", Vb6Type::Object, ComParamDir::In, false, "IButton" },
};
static const BuiltinParam kMSP_8_11[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_8_12[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, false, "" },
    { "p1", Vb6Type::Object, ComParamDir::In, false, "IButton" },
};
static const BuiltinParam kMSP_8_13[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_8_15[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, true, "" },
    { "Key", Vb6Type::Object, ComParamDir::In, true, "" },
    { "Caption", Vb6Type::Object, ComParamDir::In, true, "" },
    { "Style", Vb6Type::Object, ComParamDir::In, true, "" },
    { "Image", Vb6Type::Object, ComParamDir::In, true, "" },
};
static const BuiltinMember kMSM_8[] = {
    { "QueryInterface", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610612736, 7, 2, kMSP_8_0 },
    { "AddRef", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612737, 1, 0, nullptr },
    { "Release", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612738, 2, 0, nullptr },
    { "GetTypeInfoCount", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678272, 3, 1, kMSP_8_3 },
    { "GetTypeInfo", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678273, 4, 3, kMSP_8_4 },
    { "GetIDsOfNames", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610678274, 5, 5, kMSP_8_5 },
    { "Invoke", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678275, 6, 8, kMSP_8_6 },
    { "Count", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 1, 7, 0, nullptr },
    { "Count", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1, 8, 1, kMSP_8_8 },
    { "ControlDefault", ComMemberKind::PropertyGet, Vb6Type::Object, "IButton", 0, 9, 1, kMSP_8_9 },
    { "ControlDefault", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 0, 10, 2, kMSP_8_10 },
    { "Item", ComMemberKind::PropertyGet, Vb6Type::Object, "IButton", 2, 11, 1, kMSP_8_11 },
    { "Item", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 2, 12, 2, kMSP_8_12 },
    { "Remove", ComMemberKind::Method, Vb6Type::Empty, nullptr, 3, 13, 1, kMSP_8_13 },
    { "Clear", ComMemberKind::Method, Vb6Type::Empty, nullptr, 4, 14, 0, nullptr },
    { "Add", ComMemberKind::Method, Vb6Type::Object, "IButton", 5, 15, 5, kMSP_8_15 },
    { "_NewEnum", ComMemberKind::Method, Vb6Type::Object, nullptr, -4, 16, 0, nullptr },
};

static const BuiltinParam kMSP_9_0[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "ppvObj", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_9_3[] = {
    { "pctinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_9_4[] = {
    { "itinfo", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "pptinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_9_5[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "rgszNames", Vb6Type::Byte, ComParamDir::In, false, "" },
    { "cNames", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "rgdispid", Vb6Type::Long, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_9_6[] = {
    { "dispidMember", Vb6Type::Long, ComParamDir::In, false, "" },
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "wFlags", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "pdispparams", Vb6Type::Object, ComParamDir::In, false, "DISPPARAMS" },
    { "pvarResult", Vb6Type::Object, ComParamDir::Out, false, "" },
    { "pexcepinfo", Vb6Type::Object, ComParamDir::Out, false, "EXCEPINFO" },
    { "puArgErr", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_9_8[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_9_10[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_9_12[] = {
    { "p0", Vb6Type::Variant, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_9_14[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_9_16[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_9_18[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_9_20[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_9_22[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_9_24[] = {
    { "p0", Vb6Type::Single, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_9_26[] = {
    { "p0", Vb6Type::Single, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_9_28[] = {
    { "p0", Vb6Type::Single, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_9_30[] = {
    { "p0", Vb6Type::Single, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_9_32[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "ValueConstants" },
};
static const BuiltinParam kMSP_9_34[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "ButtonStyleConstants" },
};
static const BuiltinParam kMSP_9_36[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_9_38[] = {
    { "p0", Vb6Type::Variant, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_9_40[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_9_42[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "IButtonMenus" },
};
static const BuiltinParam kMSP_9_43[] = {
    { "p0", Vb6Type::Variant, ComParamDir::In, false, "" },
};
static const BuiltinMember kMSM_9[] = {
    { "QueryInterface", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610612736, 7, 2, kMSP_9_0 },
    { "AddRef", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612737, 1, 0, nullptr },
    { "Release", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612738, 2, 0, nullptr },
    { "GetTypeInfoCount", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678272, 3, 1, kMSP_9_3 },
    { "GetTypeInfo", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678273, 4, 3, kMSP_9_4 },
    { "GetIDsOfNames", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610678274, 5, 5, kMSP_9_5 },
    { "Invoke", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678275, 6, 8, kMSP_9_6 },
    { "_ObjectDefault", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 0, 7, 0, nullptr },
    { "_ObjectDefault", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 0, 8, 1, kMSP_9_8 },
    { "Caption", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 2, 9, 0, nullptr },
    { "Caption", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 2, 10, 1, kMSP_9_10 },
    { "Tag", ComMemberKind::PropertyGet, Vb6Type::Variant, nullptr, 1, 11, 0, nullptr },
    { "Tag", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1, 12, 1, kMSP_9_12 },
    { "Enabled", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 3, 13, 0, nullptr },
    { "Enabled", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 3, 14, 1, kMSP_9_14 },
    { "Index", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 4, 15, 0, nullptr },
    { "Index", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 4, 16, 1, kMSP_9_16 },
    { "Key", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 5, 17, 0, nullptr },
    { "Key", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 5, 18, 1, kMSP_9_18 },
    { "ToolTipText", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 6, 19, 0, nullptr },
    { "ToolTipText", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 6, 20, 1, kMSP_9_20 },
    { "Visible", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 7, 21, 0, nullptr },
    { "Visible", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 7, 22, 1, kMSP_9_22 },
    { "Width", ComMemberKind::PropertyGet, Vb6Type::Single, nullptr, 8, 23, 0, nullptr },
    { "Width", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 8, 24, 1, kMSP_9_24 },
    { "Height", ComMemberKind::PropertyGet, Vb6Type::Single, nullptr, 9, 25, 0, nullptr },
    { "Height", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 9, 26, 1, kMSP_9_26 },
    { "Top", ComMemberKind::PropertyGet, Vb6Type::Single, nullptr, 10, 27, 0, nullptr },
    { "Top", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 10, 28, 1, kMSP_9_28 },
    { "Left", ComMemberKind::PropertyGet, Vb6Type::Single, nullptr, 11, 29, 0, nullptr },
    { "Left", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 11, 30, 1, kMSP_9_30 },
    { "Value", ComMemberKind::PropertyGet, Vb6Type::Long, "ValueConstants", 12, 31, 0, nullptr },
    { "Value", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 12, 32, 1, kMSP_9_32 },
    { "Style", ComMemberKind::PropertyGet, Vb6Type::Long, "ButtonStyleConstants", 13, 33, 0, nullptr },
    { "Style", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 13, 34, 1, kMSP_9_34 },
    { "Description", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 14, 35, 0, nullptr },
    { "Description", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 14, 36, 1, kMSP_9_36 },
    { "Image", ComMemberKind::PropertyGet, Vb6Type::Variant, nullptr, 15, 37, 0, nullptr },
    { "Image", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 15, 38, 1, kMSP_9_38 },
    { "MixedState", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 16, 39, 0, nullptr },
    { "MixedState", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 16, 40, 1, kMSP_9_40 },
    { "ButtonMenus", ComMemberKind::PropertyGet, Vb6Type::Object, "IButtonMenus", 17, 41, 0, nullptr },
    { "ButtonMenus", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 17, 42, 1, kMSP_9_42 },
    { "Tag", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 1, 43, 1, kMSP_9_43 },
};

static const BuiltinParam kMSP_10_0[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "ppvObj", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_10_3[] = {
    { "pctinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_10_4[] = {
    { "itinfo", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "pptinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_10_5[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "rgszNames", Vb6Type::Byte, ComParamDir::In, false, "" },
    { "cNames", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "rgdispid", Vb6Type::Long, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_10_6[] = {
    { "dispidMember", Vb6Type::Long, ComParamDir::In, false, "" },
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "wFlags", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "pdispparams", Vb6Type::Object, ComParamDir::In, false, "DISPPARAMS" },
    { "pvarResult", Vb6Type::Object, ComParamDir::Out, false, "" },
    { "pexcepinfo", Vb6Type::Object, ComParamDir::Out, false, "EXCEPINFO" },
    { "puArgErr", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_10_8[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_10_9[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_10_10[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, false, "" },
    { "p1", Vb6Type::Object, ComParamDir::In, false, "IButtonMenu" },
};
static const BuiltinParam kMSP_10_11[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_10_12[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, false, "" },
    { "p1", Vb6Type::Object, ComParamDir::In, false, "IButtonMenu" },
};
static const BuiltinParam kMSP_10_13[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_10_15[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, true, "" },
    { "Key", Vb6Type::Object, ComParamDir::In, true, "" },
    { "Text", Vb6Type::Object, ComParamDir::In, true, "" },
};
static const BuiltinMember kMSM_10[] = {
    { "QueryInterface", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610612736, 7, 2, kMSP_10_0 },
    { "AddRef", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612737, 1, 0, nullptr },
    { "Release", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612738, 2, 0, nullptr },
    { "GetTypeInfoCount", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678272, 3, 1, kMSP_10_3 },
    { "GetTypeInfo", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678273, 4, 3, kMSP_10_4 },
    { "GetIDsOfNames", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610678274, 5, 5, kMSP_10_5 },
    { "Invoke", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678275, 6, 8, kMSP_10_6 },
    { "Count", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 1, 7, 0, nullptr },
    { "Count", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1, 8, 1, kMSP_10_8 },
    { "ControlDefault", ComMemberKind::PropertyGet, Vb6Type::Object, "IButtonMenu", 0, 9, 1, kMSP_10_9 },
    { "ControlDefault", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 0, 10, 2, kMSP_10_10 },
    { "Item", ComMemberKind::PropertyGet, Vb6Type::Object, "IButtonMenu", 2, 11, 1, kMSP_10_11 },
    { "Item", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 2, 12, 2, kMSP_10_12 },
    { "Remove", ComMemberKind::Method, Vb6Type::Empty, nullptr, 3, 13, 1, kMSP_10_13 },
    { "Clear", ComMemberKind::Method, Vb6Type::Empty, nullptr, 4, 14, 0, nullptr },
    { "Add", ComMemberKind::Method, Vb6Type::Object, "IButtonMenu", 5, 15, 3, kMSP_10_15 },
    { "_NewEnum", ComMemberKind::Method, Vb6Type::Object, nullptr, -4, 16, 0, nullptr },
};

static const BuiltinParam kMSP_11_0[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "ppvObj", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_11_3[] = {
    { "pctinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_11_4[] = {
    { "itinfo", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "pptinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_11_5[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "rgszNames", Vb6Type::Byte, ComParamDir::In, false, "" },
    { "cNames", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "rgdispid", Vb6Type::Long, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_11_6[] = {
    { "dispidMember", Vb6Type::Long, ComParamDir::In, false, "" },
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "wFlags", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "pdispparams", Vb6Type::Object, ComParamDir::In, false, "DISPPARAMS" },
    { "pvarResult", Vb6Type::Object, ComParamDir::Out, false, "" },
    { "pexcepinfo", Vb6Type::Object, ComParamDir::Out, false, "EXCEPINFO" },
    { "puArgErr", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_11_8[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_11_10[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_11_12[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_11_14[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_11_16[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "IButton" },
};
static const BuiltinParam kMSP_11_18[] = {
    { "p0", Vb6Type::Variant, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_11_20[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_11_22[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinMember kMSM_11[] = {
    { "QueryInterface", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610612736, 7, 2, kMSP_11_0 },
    { "AddRef", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612737, 1, 0, nullptr },
    { "Release", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612738, 2, 0, nullptr },
    { "GetTypeInfoCount", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678272, 3, 1, kMSP_11_3 },
    { "GetTypeInfo", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678273, 4, 3, kMSP_11_4 },
    { "GetIDsOfNames", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610678274, 5, 5, kMSP_11_5 },
    { "Invoke", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678275, 6, 8, kMSP_11_6 },
    { "_ObjectDefault", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 0, 7, 0, nullptr },
    { "_ObjectDefault", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 0, 8, 1, kMSP_11_8 },
    { "Enabled", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 1, 9, 0, nullptr },
    { "Enabled", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1, 10, 1, kMSP_11_10 },
    { "Index", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 2, 11, 0, nullptr },
    { "Index", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 2, 12, 1, kMSP_11_12 },
    { "Key", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 3, 13, 0, nullptr },
    { "Key", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 3, 14, 1, kMSP_11_14 },
    { "Parent", ComMemberKind::PropertyGet, Vb6Type::Object, "IButton", 4, 15, 0, nullptr },
    { "Parent", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 4, 16, 1, kMSP_11_16 },
    { "Tag", ComMemberKind::PropertyGet, Vb6Type::Variant, nullptr, 5, 17, 0, nullptr },
    { "Tag", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 5, 18, 1, kMSP_11_18 },
    { "Text", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 6, 19, 0, nullptr },
    { "Text", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 6, 20, 1, kMSP_11_20 },
    { "Visible", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 7, 21, 0, nullptr },
    { "Visible", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 7, 22, 1, kMSP_11_22 },
};

static const BuiltinParam kMSP_12_0[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "ppvObj", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_12_3[] = {
    { "pctinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_12_4[] = {
    { "itinfo", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "pptinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_12_5[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "rgszNames", Vb6Type::Byte, ComParamDir::In, false, "" },
    { "cNames", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "rgdispid", Vb6Type::Long, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_12_6[] = {
    { "dispidMember", Vb6Type::Long, ComParamDir::In, false, "" },
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "wFlags", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "pdispparams", Vb6Type::Object, ComParamDir::In, false, "DISPPARAMS" },
    { "pvarResult", Vb6Type::Object, ComParamDir::Out, false, "" },
    { "pexcepinfo", Vb6Type::Object, ComParamDir::Out, false, "EXCEPINFO" },
    { "puArgErr", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_12_8[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_12_10[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "SbarStyleConstants" },
};
static const BuiltinParam kMSP_12_12[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "IPanels" },
};
static const BuiltinParam kMSP_12_14[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "MousePointerConstants" },
};
static const BuiltinParam kMSP_12_16[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "Picture" },
};
static const BuiltinParam kMSP_12_17[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "Picture" },
};
static const BuiltinParam kMSP_12_19[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_12_21[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_12_23[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "OLEDropConstants" },
};
static const BuiltinParam kMSP_12_25[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_12_27[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "Font" },
};
static const BuiltinParam kMSP_12_29[] = {
    { "p0", Vb6Type::LongPtr, ComParamDir::In, false, "" },
};
static const BuiltinMember kMSM_12[] = {
    { "QueryInterface", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610612736, 7, 2, kMSP_12_0 },
    { "AddRef", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612737, 1, 0, nullptr },
    { "Release", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612738, 2, 0, nullptr },
    { "GetTypeInfoCount", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678272, 3, 1, kMSP_12_3 },
    { "GetTypeInfo", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678273, 4, 3, kMSP_12_4 },
    { "GetIDsOfNames", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610678274, 5, 5, kMSP_12_5 },
    { "Invoke", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678275, 6, 8, kMSP_12_6 },
    { "SimpleText", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 1, 7, 0, nullptr },
    { "SimpleText", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1, 8, 1, kMSP_12_8 },
    { "Style", ComMemberKind::PropertyGet, Vb6Type::Long, "SbarStyleConstants", 2, 9, 0, nullptr },
    { "Style", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 2, 10, 1, kMSP_12_10 },
    { "Panels", ComMemberKind::PropertyGet, Vb6Type::Object, "IPanels", 3, 11, 0, nullptr },
    { "Panels", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 3, 12, 1, kMSP_12_12 },
    { "MousePointer", ComMemberKind::PropertyGet, Vb6Type::Long, "MousePointerConstants", 4, 13, 0, nullptr },
    { "MousePointer", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 4, 14, 1, kMSP_12_14 },
    { "MouseIcon", ComMemberKind::PropertyGet, Vb6Type::Object, "Picture", 5, 15, 0, nullptr },
    { "MouseIcon", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 5, 16, 1, kMSP_12_16 },
    { "MouseIcon", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 5, 17, 1, kMSP_12_17 },
    { "ShowTips", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 7, 18, 0, nullptr },
    { "ShowTips", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 7, 19, 1, kMSP_12_19 },
    { "PanelProperties", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 6, 20, 0, nullptr },
    { "PanelProperties", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 6, 21, 1, kMSP_12_21 },
    { "OLEDropMode", ComMemberKind::PropertyGet, Vb6Type::Long, "OLEDropConstants", 1551, 22, 0, nullptr },
    { "OLEDropMode", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1551, 23, 1, kMSP_12_23 },
    { "Enabled", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, -514, 24, 0, nullptr },
    { "Enabled", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -514, 25, 1, kMSP_12_25 },
    { "Font", ComMemberKind::PropertyGet, Vb6Type::Object, "Font", -512, 26, 0, nullptr },
    { "Font", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, -512, 27, 1, kMSP_12_27 },
    { "hWnd", ComMemberKind::PropertyGet, Vb6Type::LongPtr, nullptr, -515, 28, 0, nullptr },
    { "hWnd", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -515, 29, 1, kMSP_12_29 },
    { "Refresh", ComMemberKind::Method, Vb6Type::Empty, nullptr, -550, 30, 0, nullptr },
    { "OLEDrag", ComMemberKind::Method, Vb6Type::Empty, nullptr, 1552, 31, 0, nullptr },
    { "AboutBox", ComMemberKind::Method, Vb6Type::Empty, nullptr, -552, 32, 0, nullptr },
};

static const BuiltinParam kMSP_13_0[] = {
    { "Panel", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_13_1[] = {
    { "Panel", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_13_2[] = {
    { "Button", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "x", Vb6Type::Long, ComParamDir::In, false, "" },
    { "y", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_13_3[] = {
    { "Button", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "x", Vb6Type::Long, ComParamDir::In, false, "" },
    { "y", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_13_4[] = {
    { "Button", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "x", Vb6Type::Long, ComParamDir::In, false, "" },
    { "y", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_13_7[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "AllowedEffects", Vb6Type::Long, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_13_8[] = {
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
    { "DefaultCursors", Vb6Type::Boolean, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_13_9[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "DataFormat", Vb6Type::Integer, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_13_10[] = {
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_13_11[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
    { "Button", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "x", Vb6Type::Single, ComParamDir::InOut, false, "" },
    { "y", Vb6Type::Single, ComParamDir::InOut, false, "" },
    { "State", Vb6Type::Integer, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_13_12[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
    { "Button", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "x", Vb6Type::Single, ComParamDir::InOut, false, "" },
    { "y", Vb6Type::Single, ComParamDir::InOut, false, "" },
};
static const BuiltinMember kMSM_13[] = {
    { "PanelClick", ComMemberKind::Method, Vb6Type::Empty, nullptr, 1, 7, 1, kMSP_13_0 },
    { "PanelDblClick", ComMemberKind::Method, Vb6Type::Empty, nullptr, 2, 8, 1, kMSP_13_1 },
    { "MouseDown", ComMemberKind::Method, Vb6Type::Empty, nullptr, -605, 9, 4, kMSP_13_2 },
    { "MouseMove", ComMemberKind::Method, Vb6Type::Empty, nullptr, -606, 10, 4, kMSP_13_3 },
    { "MouseUp", ComMemberKind::Method, Vb6Type::Empty, nullptr, -607, 11, 4, kMSP_13_4 },
    { "Click", ComMemberKind::Method, Vb6Type::Empty, nullptr, -600, 12, 0, nullptr },
    { "DblClick", ComMemberKind::Method, Vb6Type::Empty, nullptr, -601, 13, 0, nullptr },
    { "OLEStartDrag", ComMemberKind::Method, Vb6Type::Long, nullptr, 1550, 14, 2, kMSP_13_7 },
    { "OLEGiveFeedback", ComMemberKind::Method, Vb6Type::Boolean, nullptr, 1551, 15, 2, kMSP_13_8 },
    { "OLESetData", ComMemberKind::Method, Vb6Type::Integer, nullptr, 1552, 16, 2, kMSP_13_9 },
    { "OLECompleteDrag", ComMemberKind::Method, Vb6Type::Long, nullptr, 1553, 17, 1, kMSP_13_10 },
    { "OLEDragOver", ComMemberKind::Method, Vb6Type::Integer, nullptr, 1554, 18, 7, kMSP_13_11 },
    { "OLEDragDrop", ComMemberKind::Method, Vb6Type::Single, nullptr, 1555, 19, 6, kMSP_13_12 },
};

static const BuiltinParam kMSP_14_0[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "ppvObj", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_14_3[] = {
    { "pctinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_14_4[] = {
    { "itinfo", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "pptinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_14_5[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "rgszNames", Vb6Type::Byte, ComParamDir::In, false, "" },
    { "cNames", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "rgdispid", Vb6Type::Long, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_14_6[] = {
    { "dispidMember", Vb6Type::Long, ComParamDir::In, false, "" },
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "wFlags", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "pdispparams", Vb6Type::Object, ComParamDir::In, false, "DISPPARAMS" },
    { "pvarResult", Vb6Type::Object, ComParamDir::Out, false, "" },
    { "pexcepinfo", Vb6Type::Object, ComParamDir::Out, false, "EXCEPINFO" },
    { "puArgErr", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_14_8[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_14_9[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_14_10[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, false, "" },
    { "p1", Vb6Type::Object, ComParamDir::In, false, "IPanel" },
};
static const BuiltinParam kMSP_14_11[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, true, "" },
    { "Key", Vb6Type::Object, ComParamDir::In, true, "" },
    { "Text", Vb6Type::Object, ComParamDir::In, true, "" },
    { "Style", Vb6Type::Object, ComParamDir::In, true, "" },
    { "Picture", Vb6Type::Object, ComParamDir::In, true, "" },
};
static const BuiltinParam kMSP_14_13[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_14_14[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, false, "" },
    { "p1", Vb6Type::Object, ComParamDir::In, false, "IPanel" },
};
static const BuiltinParam kMSP_14_15[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinMember kMSM_14[] = {
    { "QueryInterface", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610612736, 7, 2, kMSP_14_0 },
    { "AddRef", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612737, 1, 0, nullptr },
    { "Release", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612738, 2, 0, nullptr },
    { "GetTypeInfoCount", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678272, 3, 1, kMSP_14_3 },
    { "GetTypeInfo", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678273, 4, 3, kMSP_14_4 },
    { "GetIDsOfNames", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610678274, 5, 5, kMSP_14_5 },
    { "Invoke", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678275, 6, 8, kMSP_14_6 },
    { "Count", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 1, 7, 0, nullptr },
    { "Count", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1, 8, 1, kMSP_14_8 },
    { "ControlDefault", ComMemberKind::PropertyGet, Vb6Type::Object, "IPanel", 0, 9, 1, kMSP_14_9 },
    { "ControlDefault", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 0, 10, 2, kMSP_14_10 },
    { "Add", ComMemberKind::Method, Vb6Type::Object, "IPanel", 2, 11, 5, kMSP_14_11 },
    { "Clear", ComMemberKind::Method, Vb6Type::Empty, nullptr, 3, 12, 0, nullptr },
    { "Item", ComMemberKind::PropertyGet, Vb6Type::Object, "IPanel", 4, 13, 1, kMSP_14_13 },
    { "Item", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 4, 14, 2, kMSP_14_14 },
    { "Remove", ComMemberKind::Method, Vb6Type::Empty, nullptr, 5, 15, 1, kMSP_14_15 },
    { "_NewEnum", ComMemberKind::Method, Vb6Type::Object, nullptr, -4, 16, 0, nullptr },
};

static const BuiltinParam kMSP_15_0[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "ppvObj", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_15_3[] = {
    { "pctinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_15_4[] = {
    { "itinfo", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "pptinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_15_5[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "rgszNames", Vb6Type::Byte, ComParamDir::In, false, "" },
    { "cNames", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "rgdispid", Vb6Type::Long, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_15_6[] = {
    { "dispidMember", Vb6Type::Long, ComParamDir::In, false, "" },
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "wFlags", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "pdispparams", Vb6Type::Object, ComParamDir::In, false, "DISPPARAMS" },
    { "pvarResult", Vb6Type::Object, ComParamDir::Out, false, "" },
    { "pexcepinfo", Vb6Type::Object, ComParamDir::Out, false, "EXCEPINFO" },
    { "puArgErr", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_15_8[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_15_10[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "PanelAlignmentConstants" },
};
static const BuiltinParam kMSP_15_12[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "PanelAutoSizeConstants" },
};
static const BuiltinParam kMSP_15_14[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "PanelBevelConstants" },
};
static const BuiltinParam kMSP_15_16[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_15_18[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_15_20[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_15_22[] = {
    { "p0", Vb6Type::Single, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_15_24[] = {
    { "p0", Vb6Type::Single, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_15_26[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "Picture" },
};
static const BuiltinParam kMSP_15_28[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "PanelStyleConstants" },
};
static const BuiltinParam kMSP_15_30[] = {
    { "p0", Vb6Type::Variant, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_15_32[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_15_34[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_15_36[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_15_38[] = {
    { "p0", Vb6Type::Single, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_15_39[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "Picture" },
};
static const BuiltinParam kMSP_15_40[] = {
    { "p0", Vb6Type::Variant, ComParamDir::In, false, "" },
};
static const BuiltinMember kMSM_15[] = {
    { "QueryInterface", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610612736, 7, 2, kMSP_15_0 },
    { "AddRef", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612737, 1, 0, nullptr },
    { "Release", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612738, 2, 0, nullptr },
    { "GetTypeInfoCount", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678272, 3, 1, kMSP_15_3 },
    { "GetTypeInfo", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678273, 4, 3, kMSP_15_4 },
    { "GetIDsOfNames", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610678274, 5, 5, kMSP_15_5 },
    { "Invoke", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678275, 6, 8, kMSP_15_6 },
    { "_ObjectDefault", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 0, 7, 0, nullptr },
    { "_ObjectDefault", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 0, 8, 1, kMSP_15_8 },
    { "Alignment", ComMemberKind::PropertyGet, Vb6Type::Long, "PanelAlignmentConstants", 1, 9, 0, nullptr },
    { "Alignment", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1, 10, 1, kMSP_15_10 },
    { "AutoSize", ComMemberKind::PropertyGet, Vb6Type::Long, "PanelAutoSizeConstants", 2, 11, 0, nullptr },
    { "AutoSize", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 2, 12, 1, kMSP_15_12 },
    { "Bevel", ComMemberKind::PropertyGet, Vb6Type::Long, "PanelBevelConstants", 3, 13, 0, nullptr },
    { "Bevel", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 3, 14, 1, kMSP_15_14 },
    { "Enabled", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 4, 15, 0, nullptr },
    { "Enabled", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 4, 16, 1, kMSP_15_16 },
    { "Index", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 5, 17, 0, nullptr },
    { "Index", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 5, 18, 1, kMSP_15_18 },
    { "Key", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 6, 19, 0, nullptr },
    { "Key", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 6, 20, 1, kMSP_15_20 },
    { "Left", ComMemberKind::PropertyGet, Vb6Type::Single, nullptr, 7, 21, 0, nullptr },
    { "Left", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 7, 22, 1, kMSP_15_22 },
    { "MinWidth", ComMemberKind::PropertyGet, Vb6Type::Single, nullptr, 8, 23, 0, nullptr },
    { "MinWidth", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 8, 24, 1, kMSP_15_24 },
    { "Picture", ComMemberKind::PropertyGet, Vb6Type::Object, "Picture", 9, 25, 0, nullptr },
    { "Picture", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 9, 26, 1, kMSP_15_26 },
    { "Style", ComMemberKind::PropertyGet, Vb6Type::Long, "PanelStyleConstants", 10, 27, 0, nullptr },
    { "Style", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 10, 28, 1, kMSP_15_28 },
    { "Tag", ComMemberKind::PropertyGet, Vb6Type::Variant, nullptr, 14, 29, 0, nullptr },
    { "Tag", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 14, 30, 1, kMSP_15_30 },
    { "Text", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 11, 31, 0, nullptr },
    { "Text", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 11, 32, 1, kMSP_15_32 },
    { "ToolTipText", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 15, 33, 0, nullptr },
    { "ToolTipText", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 15, 34, 1, kMSP_15_34 },
    { "Visible", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 12, 35, 0, nullptr },
    { "Visible", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 12, 36, 1, kMSP_15_36 },
    { "Width", ComMemberKind::PropertyGet, Vb6Type::Single, nullptr, 13, 37, 0, nullptr },
    { "Width", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 13, 38, 1, kMSP_15_38 },
    { "Picture", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 9, 39, 1, kMSP_15_39 },
    { "Tag", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 14, 40, 1, kMSP_15_40 },
};

static const BuiltinParam kMSP_16_0[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "ppvObj", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_16_3[] = {
    { "pctinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_16_4[] = {
    { "itinfo", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "pptinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_16_5[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "rgszNames", Vb6Type::Byte, ComParamDir::In, false, "" },
    { "cNames", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "rgdispid", Vb6Type::Long, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_16_6[] = {
    { "dispidMember", Vb6Type::Long, ComParamDir::In, false, "" },
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "wFlags", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "pdispparams", Vb6Type::Object, ComParamDir::In, false, "DISPPARAMS" },
    { "pvarResult", Vb6Type::Object, ComParamDir::Out, false, "" },
    { "pexcepinfo", Vb6Type::Object, ComParamDir::Out, false, "EXCEPINFO" },
    { "puArgErr", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_16_8[] = {
    { "p0", Vb6Type::Single, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_16_10[] = {
    { "p0", Vb6Type::Single, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_16_12[] = {
    { "p0", Vb6Type::Single, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_16_14[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "MousePointerConstants" },
};
static const BuiltinParam kMSP_16_16[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "Picture" },
};
static const BuiltinParam kMSP_16_17[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "Picture" },
};
static const BuiltinParam kMSP_16_19[] = {
    { "p0", Vb6Type::Single, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_16_21[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "OLEDropConstants" },
};
static const BuiltinParam kMSP_16_23[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "AppearanceConstants" },
};
static const BuiltinParam kMSP_16_25[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "BorderStyleConstants" },
};
static const BuiltinParam kMSP_16_27[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_16_32[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "OrientationConstants" },
};
static const BuiltinParam kMSP_16_34[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "ScrollingConstants" },
};
static const BuiltinMember kMSM_16[] = {
    { "QueryInterface", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610612736, 7, 2, kMSP_16_0 },
    { "AddRef", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612737, 1, 0, nullptr },
    { "Release", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612738, 2, 0, nullptr },
    { "GetTypeInfoCount", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678272, 3, 1, kMSP_16_3 },
    { "GetTypeInfo", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678273, 4, 3, kMSP_16_4 },
    { "GetIDsOfNames", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610678274, 5, 5, kMSP_16_5 },
    { "Invoke", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678275, 6, 8, kMSP_16_6 },
    { "ControlDefault", ComMemberKind::PropertyGet, Vb6Type::Single, nullptr, 0, 7, 0, nullptr },
    { "ControlDefault", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 0, 8, 1, kMSP_16_8 },
    { "Max", ComMemberKind::PropertyGet, Vb6Type::Single, nullptr, 1, 9, 0, nullptr },
    { "Max", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1, 10, 1, kMSP_16_10 },
    { "Min", ComMemberKind::PropertyGet, Vb6Type::Single, nullptr, 2, 11, 0, nullptr },
    { "Min", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 2, 12, 1, kMSP_16_12 },
    { "MousePointer", ComMemberKind::PropertyGet, Vb6Type::Long, "MousePointerConstants", 3, 13, 0, nullptr },
    { "MousePointer", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 3, 14, 1, kMSP_16_14 },
    { "MouseIcon", ComMemberKind::PropertyGet, Vb6Type::Object, "Picture", 4, 15, 0, nullptr },
    { "MouseIcon", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 4, 16, 1, kMSP_16_16 },
    { "MouseIcon", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 4, 17, 1, kMSP_16_17 },
    { "Value", ComMemberKind::PropertyGet, Vb6Type::Single, nullptr, 5, 18, 0, nullptr },
    { "Value", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 5, 19, 1, kMSP_16_19 },
    { "OLEDropMode", ComMemberKind::PropertyGet, Vb6Type::Long, "OLEDropConstants", 1551, 20, 0, nullptr },
    { "OLEDropMode", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1551, 21, 1, kMSP_16_21 },
    { "Appearance", ComMemberKind::PropertyGet, Vb6Type::Long, "AppearanceConstants", -520, 22, 0, nullptr },
    { "Appearance", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -520, 23, 1, kMSP_16_23 },
    { "BorderStyle", ComMemberKind::PropertyGet, Vb6Type::Long, "BorderStyleConstants", -504, 24, 0, nullptr },
    { "BorderStyle", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -504, 25, 1, kMSP_16_25 },
    { "Enabled", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, -514, 26, 0, nullptr },
    { "Enabled", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -514, 27, 1, kMSP_16_27 },
    { "hWnd", ComMemberKind::PropertyGet, Vb6Type::LongPtr, nullptr, -515, 28, 0, nullptr },
    { "OLEDrag", ComMemberKind::Method, Vb6Type::Empty, nullptr, 1552, 29, 0, nullptr },
    { "AboutBox", ComMemberKind::Method, Vb6Type::Empty, nullptr, -552, 30, 0, nullptr },
    { "Orientation", ComMemberKind::PropertyGet, Vb6Type::Long, "OrientationConstants", 6, 31, 0, nullptr },
    { "Orientation", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 6, 32, 1, kMSP_16_32 },
    { "Scrolling", ComMemberKind::PropertyGet, Vb6Type::Long, "ScrollingConstants", 7, 33, 0, nullptr },
    { "Scrolling", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 7, 34, 1, kMSP_16_34 },
    { "Refresh", ComMemberKind::Method, Vb6Type::Empty, nullptr, -550, 35, 0, nullptr },
};

static const BuiltinParam kMSP_17_0[] = {
    { "Button", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "x", Vb6Type::Long, ComParamDir::In, false, "" },
    { "y", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_17_1[] = {
    { "Button", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "x", Vb6Type::Long, ComParamDir::In, false, "" },
    { "y", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_17_2[] = {
    { "Button", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "x", Vb6Type::Long, ComParamDir::In, false, "" },
    { "y", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_17_4[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "AllowedEffects", Vb6Type::Long, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_17_5[] = {
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
    { "DefaultCursors", Vb6Type::Boolean, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_17_6[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "DataFormat", Vb6Type::Integer, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_17_7[] = {
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_17_8[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
    { "Button", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "x", Vb6Type::Single, ComParamDir::InOut, false, "" },
    { "y", Vb6Type::Single, ComParamDir::InOut, false, "" },
    { "State", Vb6Type::Integer, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_17_9[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
    { "Button", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "x", Vb6Type::Single, ComParamDir::InOut, false, "" },
    { "y", Vb6Type::Single, ComParamDir::InOut, false, "" },
};
static const BuiltinMember kMSM_17[] = {
    { "MouseDown", ComMemberKind::Method, Vb6Type::Empty, nullptr, -605, 7, 4, kMSP_17_0 },
    { "MouseMove", ComMemberKind::Method, Vb6Type::Empty, nullptr, -606, 8, 4, kMSP_17_1 },
    { "MouseUp", ComMemberKind::Method, Vb6Type::Empty, nullptr, -607, 9, 4, kMSP_17_2 },
    { "Click", ComMemberKind::Method, Vb6Type::Empty, nullptr, -600, 10, 0, nullptr },
    { "OLEStartDrag", ComMemberKind::Method, Vb6Type::Long, nullptr, 1550, 11, 2, kMSP_17_4 },
    { "OLEGiveFeedback", ComMemberKind::Method, Vb6Type::Boolean, nullptr, 1551, 12, 2, kMSP_17_5 },
    { "OLESetData", ComMemberKind::Method, Vb6Type::Integer, nullptr, 1552, 13, 2, kMSP_17_6 },
    { "OLECompleteDrag", ComMemberKind::Method, Vb6Type::Long, nullptr, 1553, 14, 1, kMSP_17_7 },
    { "OLEDragOver", ComMemberKind::Method, Vb6Type::Integer, nullptr, 1554, 15, 7, kMSP_17_8 },
    { "OLEDragDrop", ComMemberKind::Method, Vb6Type::Single, nullptr, 1555, 16, 6, kMSP_17_9 },
};

static const BuiltinParam kMSP_18_0[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "ppvObj", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_18_3[] = {
    { "pctinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_18_4[] = {
    { "itinfo", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "pptinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_18_5[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "rgszNames", Vb6Type::Byte, ComParamDir::In, false, "" },
    { "cNames", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "rgdispid", Vb6Type::Long, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_18_6[] = {
    { "dispidMember", Vb6Type::Long, ComParamDir::In, false, "" },
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "wFlags", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "pdispparams", Vb6Type::Object, ComParamDir::In, false, "DISPPARAMS" },
    { "pvarResult", Vb6Type::Object, ComParamDir::Out, false, "" },
    { "pexcepinfo", Vb6Type::Object, ComParamDir::Out, false, "EXCEPINFO" },
    { "puArgErr", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_18_8[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "INode" },
};
static const BuiltinParam kMSP_18_9[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_18_11[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_18_13[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_18_14[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_18_16[] = {
    { "p0", Vb6Type::Single, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_18_18[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "LabelEditConstants" },
};
static const BuiltinParam kMSP_18_20[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "TreeLineStyleConstants" },
};
static const BuiltinParam kMSP_18_22[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "MousePointerConstants" },
};
static const BuiltinParam kMSP_18_24[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "Picture" },
};
static const BuiltinParam kMSP_18_25[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "Picture" },
};
static const BuiltinParam kMSP_18_27[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "INodes" },
};
static const BuiltinParam kMSP_18_29[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_18_31[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "INode" },
};
static const BuiltinParam kMSP_18_32[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_18_34[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_18_36[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "TreeStyleConstants" },
};
static const BuiltinParam kMSP_18_38[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "OLEDragConstants" },
};
static const BuiltinParam kMSP_18_40[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "OLEDropConstants" },
};
static const BuiltinParam kMSP_18_42[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "AppearanceConstants" },
};
static const BuiltinParam kMSP_18_44[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "BorderStyleConstants" },
};
static const BuiltinParam kMSP_18_46[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_18_48[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "Font" },
};
static const BuiltinParam kMSP_18_49[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "Font" },
};
static const BuiltinParam kMSP_18_51[] = {
    { "p0", Vb6Type::LongPtr, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_18_52[] = {
    { "x", Vb6Type::Single, ComParamDir::In, false, "" },
    { "y", Vb6Type::Single, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_18_59[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_18_61[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_18_63[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_18_65[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_18_67[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinMember kMSM_18[] = {
    { "QueryInterface", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610612736, 7, 2, kMSP_18_0 },
    { "AddRef", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612737, 1, 0, nullptr },
    { "Release", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612738, 2, 0, nullptr },
    { "GetTypeInfoCount", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678272, 3, 1, kMSP_18_3 },
    { "GetTypeInfo", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678273, 4, 3, kMSP_18_4 },
    { "GetIDsOfNames", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610678274, 5, 5, kMSP_18_5 },
    { "Invoke", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678275, 6, 8, kMSP_18_6 },
    { "DropHighlight", ComMemberKind::PropertyGet, Vb6Type::Object, "INode", 1, 7, 0, nullptr },
    { "DropHighlight", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 1, 8, 1, kMSP_18_8 },
    { "DropHighlight", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1, 9, 1, kMSP_18_9 },
    { "HideSelection", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 2, 10, 0, nullptr },
    { "HideSelection", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 2, 11, 1, kMSP_18_11 },
    { "ImageList", ComMemberKind::PropertyGet, Vb6Type::Object, nullptr, 3, 12, 0, nullptr },
    { "ImageList", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 3, 13, 1, kMSP_18_13 },
    { "ImageList", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 3, 14, 1, kMSP_18_14 },
    { "Indentation", ComMemberKind::PropertyGet, Vb6Type::Single, nullptr, 4, 15, 0, nullptr },
    { "Indentation", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 4, 16, 1, kMSP_18_16 },
    { "LabelEdit", ComMemberKind::PropertyGet, Vb6Type::Long, "LabelEditConstants", 5, 17, 0, nullptr },
    { "LabelEdit", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 5, 18, 1, kMSP_18_18 },
    { "LineStyle", ComMemberKind::PropertyGet, Vb6Type::Long, "TreeLineStyleConstants", 6, 19, 0, nullptr },
    { "LineStyle", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 6, 20, 1, kMSP_18_20 },
    { "MousePointer", ComMemberKind::PropertyGet, Vb6Type::Long, "MousePointerConstants", 7, 21, 0, nullptr },
    { "MousePointer", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 7, 22, 1, kMSP_18_22 },
    { "MouseIcon", ComMemberKind::PropertyGet, Vb6Type::Object, "Picture", 8, 23, 0, nullptr },
    { "MouseIcon", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 8, 24, 1, kMSP_18_24 },
    { "MouseIcon", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 8, 25, 1, kMSP_18_25 },
    { "Nodes", ComMemberKind::PropertyGet, Vb6Type::Object, "INodes", 9, 26, 0, nullptr },
    { "Nodes", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 9, 27, 1, kMSP_18_27 },
    { "PathSeparator", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 10, 28, 0, nullptr },
    { "PathSeparator", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 10, 29, 1, kMSP_18_29 },
    { "SelectedItem", ComMemberKind::PropertyGet, Vb6Type::Object, "INode", 11, 30, 0, nullptr },
    { "SelectedItem", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 11, 31, 1, kMSP_18_31 },
    { "SelectedItem", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 11, 32, 1, kMSP_18_32 },
    { "Sorted", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 12, 33, 0, nullptr },
    { "Sorted", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 12, 34, 1, kMSP_18_34 },
    { "Style", ComMemberKind::PropertyGet, Vb6Type::Long, "TreeStyleConstants", 13, 35, 0, nullptr },
    { "Style", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 13, 36, 1, kMSP_18_36 },
    { "OLEDragMode", ComMemberKind::PropertyGet, Vb6Type::Long, "OLEDragConstants", 1550, 37, 0, nullptr },
    { "OLEDragMode", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1550, 38, 1, kMSP_18_38 },
    { "OLEDropMode", ComMemberKind::PropertyGet, Vb6Type::Long, "OLEDropConstants", 1551, 39, 0, nullptr },
    { "OLEDropMode", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1551, 40, 1, kMSP_18_40 },
    { "Appearance", ComMemberKind::PropertyGet, Vb6Type::Long, "AppearanceConstants", -520, 41, 0, nullptr },
    { "Appearance", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -520, 42, 1, kMSP_18_42 },
    { "BorderStyle", ComMemberKind::PropertyGet, Vb6Type::Long, "BorderStyleConstants", -504, 43, 0, nullptr },
    { "BorderStyle", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -504, 44, 1, kMSP_18_44 },
    { "Enabled", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, -514, 45, 0, nullptr },
    { "Enabled", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -514, 46, 1, kMSP_18_46 },
    { "Font", ComMemberKind::PropertyGet, Vb6Type::Object, "Font", -512, 47, 0, nullptr },
    { "Font", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -512, 48, 1, kMSP_18_48 },
    { "Font", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, -512, 49, 1, kMSP_18_49 },
    { "hWnd", ComMemberKind::PropertyGet, Vb6Type::LongPtr, nullptr, -515, 50, 0, nullptr },
    { "hWnd", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -515, 51, 1, kMSP_18_51 },
    { "HitTest", ComMemberKind::Method, Vb6Type::Object, "INode", 14, 52, 2, kMSP_18_52 },
    { "GetVisibleCount", ComMemberKind::Method, Vb6Type::Long, nullptr, 15, 53, 0, nullptr },
    { "StartLabelEdit", ComMemberKind::Method, Vb6Type::Empty, nullptr, 16, 54, 0, nullptr },
    { "Refresh", ComMemberKind::Method, Vb6Type::Empty, nullptr, -550, 55, 0, nullptr },
    { "AboutBox", ComMemberKind::Method, Vb6Type::Empty, nullptr, -552, 56, 0, nullptr },
    { "OLEDrag", ComMemberKind::Method, Vb6Type::Empty, nullptr, 1552, 57, 0, nullptr },
    { "Checkboxes", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 17, 58, 0, nullptr },
    { "Checkboxes", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 17, 59, 1, kMSP_18_59 },
    { "FullRowSelect", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 18, 60, 0, nullptr },
    { "FullRowSelect", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 18, 61, 1, kMSP_18_61 },
    { "HotTracking", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 19, 62, 0, nullptr },
    { "HotTracking", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 19, 63, 1, kMSP_18_63 },
    { "Scroll", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 20, 64, 0, nullptr },
    { "Scroll", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 20, 65, 1, kMSP_18_65 },
    { "SingleSel", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 21, 66, 0, nullptr },
    { "SingleSel", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 21, 67, 1, kMSP_18_67 },
};

static const BuiltinParam kMSP_19_0[] = {
    { "Cancel", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_19_1[] = {
    { "Cancel", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "NewString", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_19_2[] = {
    { "Node", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_19_3[] = {
    { "Node", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_19_4[] = {
    { "Node", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_19_5[] = {
    { "KeyCode", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_19_6[] = {
    { "KeyCode", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_19_7[] = {
    { "KeyAscii", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_19_8[] = {
    { "Button", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "x", Vb6Type::Long, ComParamDir::In, false, "" },
    { "y", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_19_9[] = {
    { "Button", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "x", Vb6Type::Long, ComParamDir::In, false, "" },
    { "y", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_19_10[] = {
    { "Button", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "x", Vb6Type::Long, ComParamDir::In, false, "" },
    { "y", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_19_13[] = {
    { "Node", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_19_14[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "AllowedEffects", Vb6Type::Long, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_19_15[] = {
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
    { "DefaultCursors", Vb6Type::Boolean, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_19_16[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "DataFormat", Vb6Type::Integer, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_19_17[] = {
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_19_18[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
    { "Button", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "x", Vb6Type::Single, ComParamDir::InOut, false, "" },
    { "y", Vb6Type::Single, ComParamDir::InOut, false, "" },
    { "State", Vb6Type::Integer, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_19_19[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
    { "Button", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "x", Vb6Type::Single, ComParamDir::InOut, false, "" },
    { "y", Vb6Type::Single, ComParamDir::InOut, false, "" },
};
static const BuiltinMember kMSM_19[] = {
    { "BeforeLabelEdit", ComMemberKind::Method, Vb6Type::Empty, nullptr, 1, 7, 1, kMSP_19_0 },
    { "AfterLabelEdit", ComMemberKind::Method, Vb6Type::Empty, nullptr, 2, 8, 2, kMSP_19_1 },
    { "Collapse", ComMemberKind::Method, Vb6Type::Empty, nullptr, 3, 9, 1, kMSP_19_2 },
    { "Expand", ComMemberKind::Method, Vb6Type::Empty, nullptr, 4, 10, 1, kMSP_19_3 },
    { "NodeClick", ComMemberKind::Method, Vb6Type::Empty, nullptr, 5, 11, 1, kMSP_19_4 },
    { "KeyDown", ComMemberKind::Method, Vb6Type::Empty, nullptr, -602, 12, 2, kMSP_19_5 },
    { "KeyUp", ComMemberKind::Method, Vb6Type::Empty, nullptr, -604, 13, 2, kMSP_19_6 },
    { "KeyPress", ComMemberKind::Method, Vb6Type::Empty, nullptr, -603, 14, 1, kMSP_19_7 },
    { "MouseDown", ComMemberKind::Method, Vb6Type::Empty, nullptr, -605, 15, 4, kMSP_19_8 },
    { "MouseMove", ComMemberKind::Method, Vb6Type::Empty, nullptr, -606, 16, 4, kMSP_19_9 },
    { "MouseUp", ComMemberKind::Method, Vb6Type::Empty, nullptr, -607, 17, 4, kMSP_19_10 },
    { "Click", ComMemberKind::Method, Vb6Type::Empty, nullptr, -600, 18, 0, nullptr },
    { "DblClick", ComMemberKind::Method, Vb6Type::Empty, nullptr, -601, 19, 0, nullptr },
    { "NodeCheck", ComMemberKind::Method, Vb6Type::Empty, nullptr, 6, 20, 1, kMSP_19_13 },
    { "OLEStartDrag", ComMemberKind::Method, Vb6Type::Long, nullptr, 1550, 21, 2, kMSP_19_14 },
    { "OLEGiveFeedback", ComMemberKind::Method, Vb6Type::Boolean, nullptr, 1551, 22, 2, kMSP_19_15 },
    { "OLESetData", ComMemberKind::Method, Vb6Type::Integer, nullptr, 1552, 23, 2, kMSP_19_16 },
    { "OLECompleteDrag", ComMemberKind::Method, Vb6Type::Long, nullptr, 1553, 24, 1, kMSP_19_17 },
    { "OLEDragOver", ComMemberKind::Method, Vb6Type::Integer, nullptr, 1554, 25, 7, kMSP_19_18 },
    { "OLEDragDrop", ComMemberKind::Method, Vb6Type::Single, nullptr, 1555, 26, 6, kMSP_19_19 },
};

static const BuiltinParam kMSP_20_0[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "ppvObj", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_20_3[] = {
    { "pctinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_20_4[] = {
    { "itinfo", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "pptinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_20_5[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "rgszNames", Vb6Type::Byte, ComParamDir::In, false, "" },
    { "cNames", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "rgdispid", Vb6Type::Long, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_20_6[] = {
    { "dispidMember", Vb6Type::Long, ComParamDir::In, false, "" },
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "wFlags", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "pdispparams", Vb6Type::Object, ComParamDir::In, false, "DISPPARAMS" },
    { "pvarResult", Vb6Type::Object, ComParamDir::Out, false, "" },
    { "pexcepinfo", Vb6Type::Object, ComParamDir::Out, false, "EXCEPINFO" },
    { "puArgErr", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_20_8[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_20_9[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_20_10[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, false, "" },
    { "p1", Vb6Type::Object, ComParamDir::In, false, "INode" },
};
static const BuiltinParam kMSP_20_11[] = {
    { "Relative", Vb6Type::Object, ComParamDir::In, true, "" },
    { "Relationship", Vb6Type::Object, ComParamDir::In, true, "" },
    { "Key", Vb6Type::Object, ComParamDir::In, true, "" },
    { "Text", Vb6Type::Object, ComParamDir::In, true, "" },
    { "Image", Vb6Type::Object, ComParamDir::In, true, "" },
    { "SelectedImage", Vb6Type::Object, ComParamDir::In, true, "" },
};
static const BuiltinParam kMSP_20_13[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_20_14[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, false, "" },
    { "p1", Vb6Type::Object, ComParamDir::In, false, "INode" },
};
static const BuiltinParam kMSP_20_15[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinMember kMSM_20[] = {
    { "QueryInterface", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610612736, 7, 2, kMSP_20_0 },
    { "AddRef", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612737, 1, 0, nullptr },
    { "Release", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612738, 2, 0, nullptr },
    { "GetTypeInfoCount", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678272, 3, 1, kMSP_20_3 },
    { "GetTypeInfo", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678273, 4, 3, kMSP_20_4 },
    { "GetIDsOfNames", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610678274, 5, 5, kMSP_20_5 },
    { "Invoke", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678275, 6, 8, kMSP_20_6 },
    { "Count", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 1, 7, 0, nullptr },
    { "Count", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1, 8, 1, kMSP_20_8 },
    { "ControlDefault", ComMemberKind::PropertyGet, Vb6Type::Object, "INode", 0, 9, 1, kMSP_20_9 },
    { "ControlDefault", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 0, 10, 2, kMSP_20_10 },
    { "Add", ComMemberKind::Method, Vb6Type::Object, "INode", 2, 11, 6, kMSP_20_11 },
    { "Clear", ComMemberKind::Method, Vb6Type::Empty, nullptr, 3, 12, 0, nullptr },
    { "Item", ComMemberKind::PropertyGet, Vb6Type::Object, "INode", 4, 13, 1, kMSP_20_13 },
    { "Item", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 4, 14, 2, kMSP_20_14 },
    { "Remove", ComMemberKind::Method, Vb6Type::Empty, nullptr, 5, 15, 1, kMSP_20_15 },
    { "_NewEnum", ComMemberKind::Method, Vb6Type::Object, nullptr, -4, 16, 0, nullptr },
};

static const BuiltinParam kMSP_21_0[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "ppvObj", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_21_3[] = {
    { "pctinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_21_4[] = {
    { "itinfo", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "pptinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_21_5[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "rgszNames", Vb6Type::Byte, ComParamDir::In, false, "" },
    { "cNames", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "rgdispid", Vb6Type::Long, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_21_6[] = {
    { "dispidMember", Vb6Type::Long, ComParamDir::In, false, "" },
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "wFlags", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "pdispparams", Vb6Type::Object, ComParamDir::In, false, "DISPPARAMS" },
    { "pvarResult", Vb6Type::Object, ComParamDir::Out, false, "" },
    { "pexcepinfo", Vb6Type::Object, ComParamDir::Out, false, "EXCEPINFO" },
    { "puArgErr", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_21_8[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_21_10[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "INode" },
};
static const BuiltinParam kMSP_21_12[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_21_14[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_21_16[] = {
    { "p0", Vb6Type::Variant, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_21_18[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "INode" },
};
static const BuiltinParam kMSP_21_20[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_21_22[] = {
    { "p0", Vb6Type::Variant, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_21_24[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_21_26[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_21_28[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "INode" },
};
static const BuiltinParam kMSP_21_30[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "INode" },
};
static const BuiltinParam kMSP_21_32[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "INode" },
};
static const BuiltinParam kMSP_21_34[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "INode" },
};
static const BuiltinParam kMSP_21_36[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "INode" },
};
static const BuiltinParam kMSP_21_38[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_21_40[] = {
    { "p0", Vb6Type::Variant, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_21_42[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_21_44[] = {
    { "p0", Vb6Type::Variant, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_21_46[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_21_48[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_21_52[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_21_54[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_21_56[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_21_58[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_21_59[] = {
    { "p0", Vb6Type::Variant, ComParamDir::In, false, "" },
};
static const BuiltinMember kMSM_21[] = {
    { "QueryInterface", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610612736, 7, 2, kMSP_21_0 },
    { "AddRef", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612737, 1, 0, nullptr },
    { "Release", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612738, 2, 0, nullptr },
    { "GetTypeInfoCount", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678272, 3, 1, kMSP_21_3 },
    { "GetTypeInfo", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678273, 4, 3, kMSP_21_4 },
    { "GetIDsOfNames", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610678274, 5, 5, kMSP_21_5 },
    { "Invoke", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678275, 6, 8, kMSP_21_6 },
    { "_ObjectDefault", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 0, 7, 0, nullptr },
    { "_ObjectDefault", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 0, 8, 1, kMSP_21_8 },
    { "Child", ComMemberKind::PropertyGet, Vb6Type::Object, "INode", 1, 9, 0, nullptr },
    { "Child", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 1, 10, 1, kMSP_21_10 },
    { "Children", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 2, 11, 0, nullptr },
    { "Children", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 2, 12, 1, kMSP_21_12 },
    { "Expanded", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 3, 13, 0, nullptr },
    { "Expanded", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 3, 14, 1, kMSP_21_14 },
    { "ExpandedImage", ComMemberKind::PropertyGet, Vb6Type::Variant, nullptr, 4, 15, 0, nullptr },
    { "ExpandedImage", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 4, 16, 1, kMSP_21_16 },
    { "FirstSibling", ComMemberKind::PropertyGet, Vb6Type::Object, "INode", 5, 17, 0, nullptr },
    { "FirstSibling", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 5, 18, 1, kMSP_21_18 },
    { "FullPath", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 6, 19, 0, nullptr },
    { "FullPath", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 6, 20, 1, kMSP_21_20 },
    { "Image", ComMemberKind::PropertyGet, Vb6Type::Variant, nullptr, 7, 21, 0, nullptr },
    { "Image", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 7, 22, 1, kMSP_21_22 },
    { "Index", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 8, 23, 0, nullptr },
    { "Index", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 8, 24, 1, kMSP_21_24 },
    { "Key", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 9, 25, 0, nullptr },
    { "Key", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 9, 26, 1, kMSP_21_26 },
    { "LastSibling", ComMemberKind::PropertyGet, Vb6Type::Object, "INode", 10, 27, 0, nullptr },
    { "LastSibling", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 10, 28, 1, kMSP_21_28 },
    { "Next", ComMemberKind::PropertyGet, Vb6Type::Object, "INode", 11, 29, 0, nullptr },
    { "Next", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 11, 30, 1, kMSP_21_30 },
    { "Parent", ComMemberKind::PropertyGet, Vb6Type::Object, "INode", 12, 31, 0, nullptr },
    { "Parent", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 12, 32, 1, kMSP_21_32 },
    { "Previous", ComMemberKind::PropertyGet, Vb6Type::Object, "INode", 13, 33, 0, nullptr },
    { "Previous", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 13, 34, 1, kMSP_21_34 },
    { "Root", ComMemberKind::PropertyGet, Vb6Type::Object, "INode", 14, 35, 0, nullptr },
    { "Root", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 14, 36, 1, kMSP_21_36 },
    { "Selected", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 15, 37, 0, nullptr },
    { "Selected", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 15, 38, 1, kMSP_21_38 },
    { "SelectedImage", ComMemberKind::PropertyGet, Vb6Type::Variant, nullptr, 16, 39, 0, nullptr },
    { "SelectedImage", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 16, 40, 1, kMSP_21_40 },
    { "Sorted", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 17, 41, 0, nullptr },
    { "Sorted", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 17, 42, 1, kMSP_21_42 },
    { "Tag", ComMemberKind::PropertyGet, Vb6Type::Variant, nullptr, 18, 43, 0, nullptr },
    { "Tag", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 18, 44, 1, kMSP_21_44 },
    { "Text", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 19, 45, 0, nullptr },
    { "Text", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 19, 46, 1, kMSP_21_46 },
    { "Visible", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 20, 47, 0, nullptr },
    { "Visible", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 20, 48, 1, kMSP_21_48 },
    { "CreateDragImage", ComMemberKind::Method, Vb6Type::Object, "Picture", 21, 49, 0, nullptr },
    { "EnsureVisible", ComMemberKind::Method, Vb6Type::Boolean, nullptr, 22, 50, 0, nullptr },
    { "BackColor", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, 23, 51, 0, nullptr },
    { "BackColor", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 23, 52, 1, kMSP_21_52 },
    { "Bold", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 24, 53, 0, nullptr },
    { "Bold", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 24, 54, 1, kMSP_21_54 },
    { "Checked", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 25, 55, 0, nullptr },
    { "Checked", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 25, 56, 1, kMSP_21_56 },
    { "ForeColor", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, 26, 57, 0, nullptr },
    { "ForeColor", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 26, 58, 1, kMSP_21_58 },
    { "Tag", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 18, 59, 1, kMSP_21_59 },
};

static const BuiltinParam kMSP_22_0[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "ppvObj", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_22_3[] = {
    { "pctinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_22_4[] = {
    { "itinfo", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "pptinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_22_5[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "rgszNames", Vb6Type::Byte, ComParamDir::In, false, "" },
    { "cNames", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "rgdispid", Vb6Type::Long, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_22_6[] = {
    { "dispidMember", Vb6Type::Long, ComParamDir::In, false, "" },
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "wFlags", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "pdispparams", Vb6Type::Object, ComParamDir::In, false, "DISPPARAMS" },
    { "pvarResult", Vb6Type::Object, ComParamDir::Out, false, "" },
    { "pexcepinfo", Vb6Type::Object, ComParamDir::Out, false, "EXCEPINFO" },
    { "puArgErr", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_22_8[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "ListArrangeConstants" },
};
static const BuiltinParam kMSP_22_10[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "IColumnHeaders" },
};
static const BuiltinParam kMSP_22_12[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "IListItem" },
};
static const BuiltinParam kMSP_22_13[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_22_15[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_22_17[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_22_19[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_22_20[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_22_22[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "IListItems" },
};
static const BuiltinParam kMSP_22_24[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "ListLabelEditConstants" },
};
static const BuiltinParam kMSP_22_26[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_22_28[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "Picture" },
};
static const BuiltinParam kMSP_22_29[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "Picture" },
};
static const BuiltinParam kMSP_22_31[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "MousePointerConstants" },
};
static const BuiltinParam kMSP_22_33[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_22_35[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "IListItem" },
};
static const BuiltinParam kMSP_22_36[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_22_38[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_22_39[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_22_41[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_22_43[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_22_45[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "ListSortOrderConstants" },
};
static const BuiltinParam kMSP_22_47[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "ListViewConstants" },
};
static const BuiltinParam kMSP_22_49[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "OLEDragConstants" },
};
static const BuiltinParam kMSP_22_51[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "OLEDropConstants" },
};
static const BuiltinParam kMSP_22_53[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "AppearanceConstants" },
};
static const BuiltinParam kMSP_22_55[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_22_57[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "BorderStyleConstants" },
};
static const BuiltinParam kMSP_22_59[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_22_61[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "Font" },
};
static const BuiltinParam kMSP_22_63[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_22_65[] = {
    { "p0", Vb6Type::LongPtr, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_22_66[] = {
    { "sz", Vb6Type::String, ComParamDir::In, false, "" },
    { "Where", Vb6Type::Object, ComParamDir::In, true, "" },
    { "Index", Vb6Type::Object, ComParamDir::In, true, "" },
    { "fPartial", Vb6Type::Object, ComParamDir::In, true, "" },
};
static const BuiltinParam kMSP_22_68[] = {
    { "x", Vb6Type::Single, ComParamDir::In, false, "" },
    { "y", Vb6Type::Single, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_22_74[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_22_76[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_22_78[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_22_80[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_22_82[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_22_84[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_22_86[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_22_88[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "Picture" },
};
static const BuiltinParam kMSP_22_89[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "Picture" },
};
static const BuiltinParam kMSP_22_91[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "ListPictureAlignmentConstants" },
};
static const BuiltinParam kMSP_22_93[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_22_94[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_22_96[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "ListTextBackgroundConstants" },
};
static const BuiltinMember kMSM_22[] = {
    { "QueryInterface", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610612736, 7, 2, kMSP_22_0 },
    { "AddRef", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612737, 1, 0, nullptr },
    { "Release", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612738, 2, 0, nullptr },
    { "GetTypeInfoCount", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678272, 3, 1, kMSP_22_3 },
    { "GetTypeInfo", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678273, 4, 3, kMSP_22_4 },
    { "GetIDsOfNames", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610678274, 5, 5, kMSP_22_5 },
    { "Invoke", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678275, 6, 8, kMSP_22_6 },
    { "Arrange", ComMemberKind::PropertyGet, Vb6Type::Long, "ListArrangeConstants", 1, 7, 0, nullptr },
    { "Arrange", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1, 8, 1, kMSP_22_8 },
    { "ColumnHeaders", ComMemberKind::PropertyGet, Vb6Type::Object, "IColumnHeaders", 2, 9, 0, nullptr },
    { "ColumnHeaders", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 2, 10, 1, kMSP_22_10 },
    { "DropHighlight", ComMemberKind::PropertyGet, Vb6Type::Object, "IListItem", 3, 11, 0, nullptr },
    { "DropHighlight", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 3, 12, 1, kMSP_22_12 },
    { "DropHighlight", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 3, 13, 1, kMSP_22_13 },
    { "HideColumnHeaders", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 4, 14, 0, nullptr },
    { "HideColumnHeaders", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 4, 15, 1, kMSP_22_15 },
    { "HideSelection", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 5, 16, 0, nullptr },
    { "HideSelection", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 5, 17, 1, kMSP_22_17 },
    { "Icons", ComMemberKind::PropertyGet, Vb6Type::Object, nullptr, 6, 18, 0, nullptr },
    { "Icons", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 6, 19, 1, kMSP_22_19 },
    { "Icons", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 6, 20, 1, kMSP_22_20 },
    { "ListItems", ComMemberKind::PropertyGet, Vb6Type::Object, "IListItems", 7, 21, 0, nullptr },
    { "ListItems", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 7, 22, 1, kMSP_22_22 },
    { "LabelEdit", ComMemberKind::PropertyGet, Vb6Type::Long, "ListLabelEditConstants", 8, 23, 0, nullptr },
    { "LabelEdit", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 8, 24, 1, kMSP_22_24 },
    { "LabelWrap", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 9, 25, 0, nullptr },
    { "LabelWrap", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 9, 26, 1, kMSP_22_26 },
    { "MouseIcon", ComMemberKind::PropertyGet, Vb6Type::Object, "Picture", 10, 27, 0, nullptr },
    { "MouseIcon", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 10, 28, 1, kMSP_22_28 },
    { "MouseIcon", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 10, 29, 1, kMSP_22_29 },
    { "MousePointer", ComMemberKind::PropertyGet, Vb6Type::Long, "MousePointerConstants", 11, 30, 0, nullptr },
    { "MousePointer", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 11, 31, 1, kMSP_22_31 },
    { "MultiSelect", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 12, 32, 0, nullptr },
    { "MultiSelect", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 12, 33, 1, kMSP_22_33 },
    { "SelectedItem", ComMemberKind::PropertyGet, Vb6Type::Object, "IListItem", 13, 34, 0, nullptr },
    { "SelectedItem", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 13, 35, 1, kMSP_22_35 },
    { "SelectedItem", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 13, 36, 1, kMSP_22_36 },
    { "SmallIcons", ComMemberKind::PropertyGet, Vb6Type::Object, nullptr, 14, 37, 0, nullptr },
    { "SmallIcons", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 14, 38, 1, kMSP_22_38 },
    { "SmallIcons", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 14, 39, 1, kMSP_22_39 },
    { "Sorted", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 15, 40, 0, nullptr },
    { "Sorted", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 15, 41, 1, kMSP_22_41 },
    { "SortKey", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 16, 42, 0, nullptr },
    { "SortKey", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 16, 43, 1, kMSP_22_43 },
    { "SortOrder", ComMemberKind::PropertyGet, Vb6Type::Long, "ListSortOrderConstants", 17, 44, 0, nullptr },
    { "SortOrder", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 17, 45, 1, kMSP_22_45 },
    { "View", ComMemberKind::PropertyGet, Vb6Type::Long, "ListViewConstants", 18, 46, 0, nullptr },
    { "View", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 18, 47, 1, kMSP_22_47 },
    { "OLEDragMode", ComMemberKind::PropertyGet, Vb6Type::Long, "OLEDragConstants", 1550, 48, 0, nullptr },
    { "OLEDragMode", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1550, 49, 1, kMSP_22_49 },
    { "OLEDropMode", ComMemberKind::PropertyGet, Vb6Type::Long, "OLEDropConstants", 1551, 50, 0, nullptr },
    { "OLEDropMode", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1551, 51, 1, kMSP_22_51 },
    { "Appearance", ComMemberKind::PropertyGet, Vb6Type::Long, "AppearanceConstants", -520, 52, 0, nullptr },
    { "Appearance", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -520, 53, 1, kMSP_22_53 },
    { "BackColor", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, -501, 54, 0, nullptr },
    { "BackColor", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -501, 55, 1, kMSP_22_55 },
    { "BorderStyle", ComMemberKind::PropertyGet, Vb6Type::Long, "BorderStyleConstants", -504, 56, 0, nullptr },
    { "BorderStyle", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -504, 57, 1, kMSP_22_57 },
    { "Enabled", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, -514, 58, 0, nullptr },
    { "Enabled", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -514, 59, 1, kMSP_22_59 },
    { "Font", ComMemberKind::PropertyGet, Vb6Type::Object, "Font", -512, 60, 0, nullptr },
    { "Font", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, -512, 61, 1, kMSP_22_61 },
    { "ForeColor", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, -513, 62, 0, nullptr },
    { "ForeColor", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -513, 63, 1, kMSP_22_63 },
    { "hWnd", ComMemberKind::PropertyGet, Vb6Type::LongPtr, nullptr, -515, 64, 0, nullptr },
    { "hWnd", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -515, 65, 1, kMSP_22_65 },
    { "FindItem", ComMemberKind::Method, Vb6Type::Object, "IListItem", 19, 66, 4, kMSP_22_66 },
    { "GetFirstVisible", ComMemberKind::Method, Vb6Type::Object, "IListItem", 20, 67, 0, nullptr },
    { "HitTest", ComMemberKind::Method, Vb6Type::Object, "IListItem", 21, 68, 2, kMSP_22_68 },
    { "StartLabelEdit", ComMemberKind::Method, Vb6Type::Empty, nullptr, 22, 69, 0, nullptr },
    { "OLEDrag", ComMemberKind::Method, Vb6Type::Empty, nullptr, 1552, 70, 0, nullptr },
    { "Refresh", ComMemberKind::Method, Vb6Type::Empty, nullptr, -550, 71, 0, nullptr },
    { "AboutBox", ComMemberKind::Method, Vb6Type::Empty, nullptr, -552, 72, 0, nullptr },
    { "AllowColumnReorder", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 23, 73, 0, nullptr },
    { "AllowColumnReorder", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 23, 74, 1, kMSP_22_74 },
    { "Checkboxes", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 24, 75, 0, nullptr },
    { "Checkboxes", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 24, 76, 1, kMSP_22_76 },
    { "FlatScrollBar", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 25, 77, 0, nullptr },
    { "FlatScrollBar", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 25, 78, 1, kMSP_22_78 },
    { "FullRowSelect", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 26, 79, 0, nullptr },
    { "FullRowSelect", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 26, 80, 1, kMSP_22_80 },
    { "GridLines", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 27, 81, 0, nullptr },
    { "GridLines", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 27, 82, 1, kMSP_22_82 },
    { "HotTracking", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 28, 83, 0, nullptr },
    { "HotTracking", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 28, 84, 1, kMSP_22_84 },
    { "HoverSelection", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 29, 85, 0, nullptr },
    { "HoverSelection", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 29, 86, 1, kMSP_22_86 },
    { "Picture", ComMemberKind::PropertyGet, Vb6Type::Object, "Picture", 31, 87, 0, nullptr },
    { "Picture", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 31, 88, 1, kMSP_22_88 },
    { "Picture", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 31, 89, 1, kMSP_22_89 },
    { "PictureAlignment", ComMemberKind::PropertyGet, Vb6Type::Long, "ListPictureAlignmentConstants", 30, 90, 0, nullptr },
    { "PictureAlignment", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 30, 91, 1, kMSP_22_91 },
    { "ColumnHeaderIcons", ComMemberKind::PropertyGet, Vb6Type::Object, nullptr, 32, 92, 0, nullptr },
    { "ColumnHeaderIcons", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 32, 93, 1, kMSP_22_93 },
    { "ColumnHeaderIcons", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 32, 94, 1, kMSP_22_94 },
    { "TextBackground", ComMemberKind::PropertyGet, Vb6Type::Long, "ListTextBackgroundConstants", 33, 95, 0, nullptr },
    { "TextBackground", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 33, 96, 1, kMSP_22_96 },
};

static const BuiltinParam kMSP_23_0[] = {
    { "Cancel", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_23_1[] = {
    { "Cancel", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "NewString", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_23_2[] = {
    { "ColumnHeader", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_23_3[] = {
    { "Item", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_23_4[] = {
    { "KeyCode", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_23_5[] = {
    { "KeyCode", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_23_6[] = {
    { "KeyAscii", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_23_7[] = {
    { "Button", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "x", Vb6Type::Long, ComParamDir::In, false, "" },
    { "y", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_23_8[] = {
    { "Button", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "x", Vb6Type::Long, ComParamDir::In, false, "" },
    { "y", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_23_9[] = {
    { "Button", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "x", Vb6Type::Long, ComParamDir::In, false, "" },
    { "y", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_23_12[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "AllowedEffects", Vb6Type::Long, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_23_13[] = {
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
    { "DefaultCursors", Vb6Type::Boolean, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_23_14[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "DataFormat", Vb6Type::Integer, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_23_15[] = {
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_23_16[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
    { "Button", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "x", Vb6Type::Single, ComParamDir::InOut, false, "" },
    { "y", Vb6Type::Single, ComParamDir::InOut, false, "" },
    { "State", Vb6Type::Integer, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_23_17[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
    { "Button", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "x", Vb6Type::Single, ComParamDir::InOut, false, "" },
    { "y", Vb6Type::Single, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_23_18[] = {
    { "Item", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinMember kMSM_23[] = {
    { "BeforeLabelEdit", ComMemberKind::Method, Vb6Type::Empty, nullptr, 1, 7, 1, kMSP_23_0 },
    { "AfterLabelEdit", ComMemberKind::Method, Vb6Type::Empty, nullptr, 2, 8, 2, kMSP_23_1 },
    { "ColumnClick", ComMemberKind::Method, Vb6Type::Empty, nullptr, 3, 9, 1, kMSP_23_2 },
    { "ItemClick", ComMemberKind::Method, Vb6Type::Empty, nullptr, 4, 10, 1, kMSP_23_3 },
    { "KeyDown", ComMemberKind::Method, Vb6Type::Empty, nullptr, -602, 11, 2, kMSP_23_4 },
    { "KeyUp", ComMemberKind::Method, Vb6Type::Empty, nullptr, -604, 12, 2, kMSP_23_5 },
    { "KeyPress", ComMemberKind::Method, Vb6Type::Empty, nullptr, -603, 13, 1, kMSP_23_6 },
    { "MouseDown", ComMemberKind::Method, Vb6Type::Empty, nullptr, -605, 14, 4, kMSP_23_7 },
    { "MouseMove", ComMemberKind::Method, Vb6Type::Empty, nullptr, -606, 15, 4, kMSP_23_8 },
    { "MouseUp", ComMemberKind::Method, Vb6Type::Empty, nullptr, -607, 16, 4, kMSP_23_9 },
    { "Click", ComMemberKind::Method, Vb6Type::Empty, nullptr, -600, 17, 0, nullptr },
    { "DblClick", ComMemberKind::Method, Vb6Type::Empty, nullptr, -601, 18, 0, nullptr },
    { "OLEStartDrag", ComMemberKind::Method, Vb6Type::Long, nullptr, 1550, 19, 2, kMSP_23_12 },
    { "OLEGiveFeedback", ComMemberKind::Method, Vb6Type::Boolean, nullptr, 1551, 20, 2, kMSP_23_13 },
    { "OLESetData", ComMemberKind::Method, Vb6Type::Integer, nullptr, 1552, 21, 2, kMSP_23_14 },
    { "OLECompleteDrag", ComMemberKind::Method, Vb6Type::Long, nullptr, 1553, 22, 1, kMSP_23_15 },
    { "OLEDragOver", ComMemberKind::Method, Vb6Type::Integer, nullptr, 1554, 23, 7, kMSP_23_16 },
    { "OLEDragDrop", ComMemberKind::Method, Vb6Type::Single, nullptr, 1555, 24, 6, kMSP_23_17 },
    { "ItemCheck", ComMemberKind::Method, Vb6Type::Empty, nullptr, 5, 25, 1, kMSP_23_18 },
};

static const BuiltinParam kMSP_24_0[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "ppvObj", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_24_3[] = {
    { "pctinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_24_4[] = {
    { "itinfo", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "pptinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_24_5[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "rgszNames", Vb6Type::Byte, ComParamDir::In, false, "" },
    { "cNames", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "rgdispid", Vb6Type::Long, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_24_6[] = {
    { "dispidMember", Vb6Type::Long, ComParamDir::In, false, "" },
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "wFlags", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "pdispparams", Vb6Type::Object, ComParamDir::In, false, "DISPPARAMS" },
    { "pvarResult", Vb6Type::Object, ComParamDir::Out, false, "" },
    { "pexcepinfo", Vb6Type::Object, ComParamDir::Out, false, "EXCEPINFO" },
    { "puArgErr", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_24_8[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_24_9[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_24_10[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, true, "" },
    { "Key", Vb6Type::Object, ComParamDir::In, true, "" },
    { "Text", Vb6Type::Object, ComParamDir::In, true, "" },
    { "Icon", Vb6Type::Object, ComParamDir::In, true, "" },
    { "SmallIcon", Vb6Type::Object, ComParamDir::In, true, "" },
};
static const BuiltinParam kMSP_24_12[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_24_13[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinMember kMSM_24[] = {
    { "QueryInterface", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610612736, 7, 2, kMSP_24_0 },
    { "AddRef", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612737, 1, 0, nullptr },
    { "Release", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612738, 2, 0, nullptr },
    { "GetTypeInfoCount", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678272, 3, 1, kMSP_24_3 },
    { "GetTypeInfo", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678273, 4, 3, kMSP_24_4 },
    { "GetIDsOfNames", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610678274, 5, 5, kMSP_24_5 },
    { "Invoke", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678275, 6, 8, kMSP_24_6 },
    { "Count", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, 1, 7, 0, nullptr },
    { "Count", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1, 8, 1, kMSP_24_8 },
    { "ControlDefault", ComMemberKind::PropertyGet, Vb6Type::Object, "IListItem", 0, 9, 1, kMSP_24_9 },
    { "Add", ComMemberKind::Method, Vb6Type::Object, "IListItem", 2, 10, 5, kMSP_24_10 },
    { "Clear", ComMemberKind::Method, Vb6Type::Empty, nullptr, 3, 11, 0, nullptr },
    { "Item", ComMemberKind::PropertyGet, Vb6Type::Object, "IListItem", 4, 12, 1, kMSP_24_12 },
    { "Remove", ComMemberKind::Method, Vb6Type::Empty, nullptr, 5, 13, 1, kMSP_24_13 },
    { "_NewEnum", ComMemberKind::Method, Vb6Type::Object, nullptr, -4, 14, 0, nullptr },
};

static const BuiltinParam kMSP_25_0[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "ppvObj", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_25_3[] = {
    { "pctinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_25_4[] = {
    { "itinfo", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "pptinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_25_5[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "rgszNames", Vb6Type::Byte, ComParamDir::In, false, "" },
    { "cNames", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "rgdispid", Vb6Type::Long, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_25_6[] = {
    { "dispidMember", Vb6Type::Long, ComParamDir::In, false, "" },
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "wFlags", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "pdispparams", Vb6Type::Object, ComParamDir::In, false, "DISPPARAMS" },
    { "pvarResult", Vb6Type::Object, ComParamDir::Out, false, "" },
    { "pexcepinfo", Vb6Type::Object, ComParamDir::Out, false, "EXCEPINFO" },
    { "puArgErr", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_25_8[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_25_10[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_25_12[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_25_14[] = {
    { "p0", Vb6Type::Single, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_25_16[] = {
    { "p0", Vb6Type::Variant, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_25_18[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_25_20[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_25_22[] = {
    { "p0", Vb6Type::Single, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_25_24[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_25_26[] = {
    { "p0", Vb6Type::Variant, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_25_28[] = {
    { "p0", Vb6Type::Variant, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_25_30[] = {
    { "p0", Vb6Type::Single, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_25_32[] = {
    { "p0", Vb6Type::Single, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_25_33[] = {
    { "Index", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_25_34[] = {
    { "Index", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "p1", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_25_37[] = {
    { "p0", Vb6Type::Variant, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_25_39[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "IListSubItems" },
};
static const BuiltinParam kMSP_25_41[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_25_43[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_25_45[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_25_47[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinMember kMSM_25[] = {
    { "QueryInterface", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610612736, 7, 2, kMSP_25_0 },
    { "AddRef", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612737, 1, 0, nullptr },
    { "Release", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612738, 2, 0, nullptr },
    { "GetTypeInfoCount", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678272, 3, 1, kMSP_25_3 },
    { "GetTypeInfo", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678273, 4, 3, kMSP_25_4 },
    { "GetIDsOfNames", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610678274, 5, 5, kMSP_25_5 },
    { "Invoke", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678275, 6, 8, kMSP_25_6 },
    { "Default", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 0, 7, 0, nullptr },
    { "Default", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 0, 8, 1, kMSP_25_8 },
    { "Text", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 10, 9, 0, nullptr },
    { "Text", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 10, 10, 1, kMSP_25_10 },
    { "Ghosted", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 1, 11, 0, nullptr },
    { "Ghosted", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1, 12, 1, kMSP_25_12 },
    { "Height", ComMemberKind::PropertyGet, Vb6Type::Single, nullptr, 2, 13, 0, nullptr },
    { "Height", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 2, 14, 1, kMSP_25_14 },
    { "Icon", ComMemberKind::PropertyGet, Vb6Type::Variant, nullptr, 3, 15, 0, nullptr },
    { "Icon", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 3, 16, 1, kMSP_25_16 },
    { "Index", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, 4, 17, 0, nullptr },
    { "Index", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 4, 18, 1, kMSP_25_18 },
    { "Key", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 5, 19, 0, nullptr },
    { "Key", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 5, 20, 1, kMSP_25_20 },
    { "Left", ComMemberKind::PropertyGet, Vb6Type::Single, nullptr, 6, 21, 0, nullptr },
    { "Left", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 6, 22, 1, kMSP_25_22 },
    { "Selected", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 7, 23, 0, nullptr },
    { "Selected", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 7, 24, 1, kMSP_25_24 },
    { "SmallIcon", ComMemberKind::PropertyGet, Vb6Type::Variant, nullptr, 8, 25, 0, nullptr },
    { "SmallIcon", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 8, 26, 1, kMSP_25_26 },
    { "Tag", ComMemberKind::PropertyGet, Vb6Type::Variant, nullptr, 9, 27, 0, nullptr },
    { "Tag", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 9, 28, 1, kMSP_25_28 },
    { "Top", ComMemberKind::PropertyGet, Vb6Type::Single, nullptr, 11, 29, 0, nullptr },
    { "Top", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 11, 30, 1, kMSP_25_30 },
    { "Width", ComMemberKind::PropertyGet, Vb6Type::Single, nullptr, 12, 31, 0, nullptr },
    { "Width", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 12, 32, 1, kMSP_25_32 },
    { "SubItems", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 13, 33, 1, kMSP_25_33 },
    { "SubItems", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 13, 34, 2, kMSP_25_34 },
    { "CreateDragImage", ComMemberKind::Method, Vb6Type::Object, "Picture", 14, 35, 0, nullptr },
    { "EnsureVisible", ComMemberKind::Method, Vb6Type::Boolean, nullptr, 15, 36, 0, nullptr },
    { "Tag", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 9, 37, 1, kMSP_25_37 },
    { "ListSubItems", ComMemberKind::PropertyGet, Vb6Type::Object, "IListSubItems", 16, 38, 0, nullptr },
    { "ListSubItems", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 16, 39, 1, kMSP_25_39 },
    { "Checked", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 17, 40, 0, nullptr },
    { "Checked", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 17, 41, 1, kMSP_25_41 },
    { "ForeColor", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, -513, 42, 0, nullptr },
    { "ForeColor", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -513, 43, 1, kMSP_25_43 },
    { "ToolTipText", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 18, 44, 0, nullptr },
    { "ToolTipText", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 18, 45, 1, kMSP_25_45 },
    { "Bold", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 19, 46, 0, nullptr },
    { "Bold", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 19, 47, 1, kMSP_25_47 },
};

static const BuiltinParam kMSP_26_0[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "ppvObj", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_26_3[] = {
    { "pctinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_26_4[] = {
    { "itinfo", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "pptinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_26_5[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "rgszNames", Vb6Type::Byte, ComParamDir::In, false, "" },
    { "cNames", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "rgdispid", Vb6Type::Long, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_26_6[] = {
    { "dispidMember", Vb6Type::Long, ComParamDir::In, false, "" },
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "wFlags", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "pdispparams", Vb6Type::Object, ComParamDir::In, false, "DISPPARAMS" },
    { "pvarResult", Vb6Type::Object, ComParamDir::Out, false, "" },
    { "pexcepinfo", Vb6Type::Object, ComParamDir::Out, false, "EXCEPINFO" },
    { "puArgErr", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_26_8[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_26_9[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_26_10[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, true, "" },
    { "Key", Vb6Type::Object, ComParamDir::In, true, "" },
    { "Text", Vb6Type::Object, ComParamDir::In, true, "" },
    { "Width", Vb6Type::Object, ComParamDir::In, true, "" },
    { "Alignment", Vb6Type::Object, ComParamDir::In, true, "" },
};
static const BuiltinParam kMSP_26_12[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_26_13[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_26_15[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, true, "" },
    { "Key", Vb6Type::Object, ComParamDir::In, true, "" },
    { "Text", Vb6Type::Object, ComParamDir::In, true, "" },
    { "Width", Vb6Type::Object, ComParamDir::In, true, "" },
    { "Alignment", Vb6Type::Object, ComParamDir::In, true, "" },
    { "Icon", Vb6Type::Object, ComParamDir::In, true, "" },
};
static const BuiltinMember kMSM_26[] = {
    { "QueryInterface", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610612736, 7, 2, kMSP_26_0 },
    { "AddRef", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612737, 1, 0, nullptr },
    { "Release", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612738, 2, 0, nullptr },
    { "GetTypeInfoCount", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678272, 3, 1, kMSP_26_3 },
    { "GetTypeInfo", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678273, 4, 3, kMSP_26_4 },
    { "GetIDsOfNames", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610678274, 5, 5, kMSP_26_5 },
    { "Invoke", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678275, 6, 8, kMSP_26_6 },
    { "Count", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, 1, 7, 0, nullptr },
    { "Count", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1, 8, 1, kMSP_26_8 },
    { "ControlDefault", ComMemberKind::PropertyGet, Vb6Type::Object, "IColumnHeader", 0, 9, 1, kMSP_26_9 },
    { "Add_PreVB98", ComMemberKind::Method, Vb6Type::Object, "IColumnHeader", 2, 10, 5, kMSP_26_10 },
    { "Clear", ComMemberKind::Method, Vb6Type::Empty, nullptr, 3, 11, 0, nullptr },
    { "Item", ComMemberKind::PropertyGet, Vb6Type::Object, "IColumnHeader", 4, 12, 1, kMSP_26_12 },
    { "Remove", ComMemberKind::Method, Vb6Type::Empty, nullptr, 5, 13, 1, kMSP_26_13 },
    { "_NewEnum", ComMemberKind::Method, Vb6Type::Object, nullptr, -4, 14, 0, nullptr },
    { "Add", ComMemberKind::Method, Vb6Type::Object, "IColumnHeader", 6, 15, 6, kMSP_26_15 },
};

static const BuiltinParam kMSP_27_0[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "ppvObj", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_27_3[] = {
    { "pctinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_27_4[] = {
    { "itinfo", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "pptinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_27_5[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "rgszNames", Vb6Type::Byte, ComParamDir::In, false, "" },
    { "cNames", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "rgdispid", Vb6Type::Long, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_27_6[] = {
    { "dispidMember", Vb6Type::Long, ComParamDir::In, false, "" },
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "wFlags", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "pdispparams", Vb6Type::Object, ComParamDir::In, false, "DISPPARAMS" },
    { "pvarResult", Vb6Type::Object, ComParamDir::Out, false, "" },
    { "pexcepinfo", Vb6Type::Object, ComParamDir::Out, false, "EXCEPINFO" },
    { "puArgErr", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_27_8[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_27_10[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_27_12[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "ListColumnAlignmentConstants" },
};
static const BuiltinParam kMSP_27_14[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_27_16[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_27_18[] = {
    { "p0", Vb6Type::Single, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_27_20[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_27_22[] = {
    { "p0", Vb6Type::Variant, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_27_24[] = {
    { "p0", Vb6Type::Single, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_27_25[] = {
    { "p0", Vb6Type::Variant, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_27_27[] = {
    { "p0", Vb6Type::Variant, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_27_29[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinMember kMSM_27[] = {
    { "QueryInterface", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610612736, 7, 2, kMSP_27_0 },
    { "AddRef", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612737, 1, 0, nullptr },
    { "Release", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612738, 2, 0, nullptr },
    { "GetTypeInfoCount", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678272, 3, 1, kMSP_27_3 },
    { "GetTypeInfo", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678273, 4, 3, kMSP_27_4 },
    { "GetIDsOfNames", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610678274, 5, 5, kMSP_27_5 },
    { "Invoke", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678275, 6, 8, kMSP_27_6 },
    { "Default", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 0, 7, 0, nullptr },
    { "Default", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 0, 8, 1, kMSP_27_8 },
    { "Text", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 7, 9, 0, nullptr },
    { "Text", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 7, 10, 1, kMSP_27_10 },
    { "Alignment", ComMemberKind::PropertyGet, Vb6Type::Long, "ListColumnAlignmentConstants", 1, 11, 0, nullptr },
    { "Alignment", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1, 12, 1, kMSP_27_12 },
    { "Index", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, 2, 13, 0, nullptr },
    { "Index", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 2, 14, 1, kMSP_27_14 },
    { "Key", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 3, 15, 0, nullptr },
    { "Key", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 3, 16, 1, kMSP_27_16 },
    { "Left", ComMemberKind::PropertyGet, Vb6Type::Single, nullptr, 4, 17, 0, nullptr },
    { "Left", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 4, 18, 1, kMSP_27_18 },
    { "SubItemIndex", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 5, 19, 0, nullptr },
    { "SubItemIndex", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 5, 20, 1, kMSP_27_20 },
    { "Tag", ComMemberKind::PropertyGet, Vb6Type::Variant, nullptr, 6, 21, 0, nullptr },
    { "Tag", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 6, 22, 1, kMSP_27_22 },
    { "Width", ComMemberKind::PropertyGet, Vb6Type::Single, nullptr, 8, 23, 0, nullptr },
    { "Width", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 8, 24, 1, kMSP_27_24 },
    { "Tag", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 6, 25, 1, kMSP_27_25 },
    { "Icon", ComMemberKind::PropertyGet, Vb6Type::Variant, nullptr, 9, 26, 0, nullptr },
    { "Icon", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 9, 27, 1, kMSP_27_27 },
    { "Position", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 10, 28, 0, nullptr },
    { "Position", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 10, 29, 1, kMSP_27_29 },
};

static const BuiltinParam kMSP_28_0[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "ppvObj", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_28_3[] = {
    { "pctinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_28_4[] = {
    { "itinfo", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "pptinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_28_5[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "rgszNames", Vb6Type::Byte, ComParamDir::In, false, "" },
    { "cNames", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "rgdispid", Vb6Type::Long, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_28_6[] = {
    { "dispidMember", Vb6Type::Long, ComParamDir::In, false, "" },
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "wFlags", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "pdispparams", Vb6Type::Object, ComParamDir::In, false, "DISPPARAMS" },
    { "pvarResult", Vb6Type::Object, ComParamDir::Out, false, "" },
    { "pexcepinfo", Vb6Type::Object, ComParamDir::Out, false, "EXCEPINFO" },
    { "puArgErr", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_28_8[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_28_9[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_28_10[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, true, "" },
    { "Key", Vb6Type::Object, ComParamDir::In, true, "" },
    { "Text", Vb6Type::Object, ComParamDir::In, true, "" },
    { "ReportIcon", Vb6Type::Object, ComParamDir::In, true, "" },
    { "ToolTipText", Vb6Type::Object, ComParamDir::In, true, "" },
};
static const BuiltinParam kMSP_28_12[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_28_13[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinMember kMSM_28[] = {
    { "QueryInterface", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610612736, 7, 2, kMSP_28_0 },
    { "AddRef", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612737, 1, 0, nullptr },
    { "Release", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612738, 2, 0, nullptr },
    { "GetTypeInfoCount", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678272, 3, 1, kMSP_28_3 },
    { "GetTypeInfo", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678273, 4, 3, kMSP_28_4 },
    { "GetIDsOfNames", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610678274, 5, 5, kMSP_28_5 },
    { "Invoke", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678275, 6, 8, kMSP_28_6 },
    { "Count", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, 1, 7, 0, nullptr },
    { "Count", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1, 8, 1, kMSP_28_8 },
    { "ControlDefault", ComMemberKind::PropertyGet, Vb6Type::Object, "IListSubItem", 0, 9, 1, kMSP_28_9 },
    { "Add", ComMemberKind::Method, Vb6Type::Object, "IListSubItem", 2, 10, 5, kMSP_28_10 },
    { "Clear", ComMemberKind::Method, Vb6Type::Empty, nullptr, 3, 11, 0, nullptr },
    { "Item", ComMemberKind::PropertyGet, Vb6Type::Object, "IListSubItem", 4, 12, 1, kMSP_28_12 },
    { "Remove", ComMemberKind::Method, Vb6Type::Empty, nullptr, 5, 13, 1, kMSP_28_13 },
    { "_NewEnum", ComMemberKind::Method, Vb6Type::Object, nullptr, -4, 14, 0, nullptr },
};

static const BuiltinParam kMSP_29_0[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "ppvObj", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_29_3[] = {
    { "pctinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_29_4[] = {
    { "itinfo", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "pptinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_29_5[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "rgszNames", Vb6Type::Byte, ComParamDir::In, false, "" },
    { "cNames", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "rgdispid", Vb6Type::Long, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_29_6[] = {
    { "dispidMember", Vb6Type::Long, ComParamDir::In, false, "" },
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "wFlags", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "pdispparams", Vb6Type::Object, ComParamDir::In, false, "DISPPARAMS" },
    { "pvarResult", Vb6Type::Object, ComParamDir::Out, false, "" },
    { "pexcepinfo", Vb6Type::Object, ComParamDir::Out, false, "EXCEPINFO" },
    { "puArgErr", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_29_8[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_29_10[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_29_12[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_29_14[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_29_16[] = {
    { "p0", Vb6Type::Variant, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_29_18[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_29_20[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_29_22[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_29_24[] = {
    { "p0", Vb6Type::Variant, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_29_25[] = {
    { "p0", Vb6Type::Variant, ComParamDir::In, false, "" },
};
static const BuiltinMember kMSM_29[] = {
    { "QueryInterface", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610612736, 7, 2, kMSP_29_0 },
    { "AddRef", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612737, 1, 0, nullptr },
    { "Release", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612738, 2, 0, nullptr },
    { "GetTypeInfoCount", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678272, 3, 1, kMSP_29_3 },
    { "GetTypeInfo", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678273, 4, 3, kMSP_29_4 },
    { "GetIDsOfNames", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610678274, 5, 5, kMSP_29_5 },
    { "Invoke", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678275, 6, 8, kMSP_29_6 },
    { "Default", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 0, 7, 0, nullptr },
    { "Default", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 0, 8, 1, kMSP_29_8 },
    { "Text", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 1, 9, 0, nullptr },
    { "Text", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1, 10, 1, kMSP_29_10 },
    { "ForeColor", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, -513, 11, 0, nullptr },
    { "ForeColor", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -513, 12, 1, kMSP_29_12 },
    { "Bold", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 2, 13, 0, nullptr },
    { "Bold", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 2, 14, 1, kMSP_29_14 },
    { "ReportIcon", ComMemberKind::PropertyGet, Vb6Type::Variant, nullptr, 4, 15, 0, nullptr },
    { "ReportIcon", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 4, 16, 1, kMSP_29_16 },
    { "ToolTipText", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 5, 17, 0, nullptr },
    { "ToolTipText", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 5, 18, 1, kMSP_29_18 },
    { "Index", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, 6, 19, 0, nullptr },
    { "Index", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 6, 20, 1, kMSP_29_20 },
    { "Key", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 7, 21, 0, nullptr },
    { "Key", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 7, 22, 1, kMSP_29_22 },
    { "Tag", ComMemberKind::PropertyGet, Vb6Type::Variant, nullptr, 8, 23, 0, nullptr },
    { "Tag", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 8, 24, 1, kMSP_29_24 },
    { "Tag", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 8, 25, 1, kMSP_29_25 },
};

static const BuiltinParam kMSP_30_0[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "ppvObj", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_30_3[] = {
    { "pctinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_30_4[] = {
    { "itinfo", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "pptinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_30_5[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "rgszNames", Vb6Type::Byte, ComParamDir::In, false, "" },
    { "cNames", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "rgdispid", Vb6Type::Long, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_30_6[] = {
    { "dispidMember", Vb6Type::Long, ComParamDir::In, false, "" },
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "wFlags", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "pdispparams", Vb6Type::Object, ComParamDir::In, false, "DISPPARAMS" },
    { "pvarResult", Vb6Type::Object, ComParamDir::Out, false, "" },
    { "pexcepinfo", Vb6Type::Object, ComParamDir::Out, false, "EXCEPINFO" },
    { "puArgErr", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_30_8[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_30_10[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_30_12[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_30_14[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_30_16[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "IImages" },
};
static const BuiltinParam kMSP_30_18[] = {
    { "p0", Vb6Type::LongPtr, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_30_20[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_30_21[] = {
    { "Key1", Vb6Type::Object, ComParamDir::In, false, "" },
    { "Key2", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinMember kMSM_30[] = {
    { "QueryInterface", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610612736, 7, 2, kMSP_30_0 },
    { "AddRef", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612737, 1, 0, nullptr },
    { "Release", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612738, 2, 0, nullptr },
    { "GetTypeInfoCount", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678272, 3, 1, kMSP_30_3 },
    { "GetTypeInfo", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678273, 4, 3, kMSP_30_4 },
    { "GetIDsOfNames", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610678274, 5, 5, kMSP_30_5 },
    { "Invoke", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678275, 6, 8, kMSP_30_6 },
    { "ImageHeight", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 1, 7, 0, nullptr },
    { "ImageHeight", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1, 8, 1, kMSP_30_8 },
    { "ImageWidth", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 2, 9, 0, nullptr },
    { "ImageWidth", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 2, 10, 1, kMSP_30_10 },
    { "MaskColor", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, 3, 11, 0, nullptr },
    { "MaskColor", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 3, 12, 1, kMSP_30_12 },
    { "UseMaskColor", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 7, 13, 0, nullptr },
    { "UseMaskColor", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 7, 14, 1, kMSP_30_14 },
    { "ListImages", ComMemberKind::PropertyGet, Vb6Type::Object, "IImages", 4, 15, 0, nullptr },
    { "ListImages", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 4, 16, 1, kMSP_30_16 },
    { "hImageList", ComMemberKind::PropertyGet, Vb6Type::LongPtr, nullptr, 5, 17, 0, nullptr },
    { "hImageList", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 5, 18, 1, kMSP_30_18 },
    { "BackColor", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, -501, 19, 0, nullptr },
    { "BackColor", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -501, 20, 1, kMSP_30_20 },
    { "Overlay", ComMemberKind::Method, Vb6Type::Object, "Picture", 6, 21, 2, kMSP_30_21 },
    { "AboutBox", ComMemberKind::Method, Vb6Type::Empty, nullptr, -552, 22, 0, nullptr },
};

static const BuiltinMember kMSM_31[] = {
    { "", ComMemberKind::Method, Vb6Type::Variant, nullptr, 0, 0, 0, nullptr },
};

static const BuiltinParam kMSP_32_0[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "ppvObj", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_32_3[] = {
    { "pctinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_32_4[] = {
    { "itinfo", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "pptinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_32_5[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "rgszNames", Vb6Type::Byte, ComParamDir::In, false, "" },
    { "cNames", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "rgdispid", Vb6Type::Long, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_32_6[] = {
    { "dispidMember", Vb6Type::Long, ComParamDir::In, false, "" },
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "wFlags", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "pdispparams", Vb6Type::Object, ComParamDir::In, false, "DISPPARAMS" },
    { "pvarResult", Vb6Type::Object, ComParamDir::Out, false, "" },
    { "pexcepinfo", Vb6Type::Object, ComParamDir::Out, false, "EXCEPINFO" },
    { "puArgErr", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_32_8[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_32_9[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_32_10[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, false, "" },
    { "p1", Vb6Type::Object, ComParamDir::In, false, "IImage" },
};
static const BuiltinParam kMSP_32_11[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, true, "" },
    { "Key", Vb6Type::Object, ComParamDir::In, true, "" },
    { "Picture", Vb6Type::Object, ComParamDir::In, true, "" },
};
static const BuiltinParam kMSP_32_13[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_32_14[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, false, "" },
    { "p1", Vb6Type::Object, ComParamDir::In, false, "IImage" },
};
static const BuiltinParam kMSP_32_15[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinMember kMSM_32[] = {
    { "QueryInterface", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610612736, 7, 2, kMSP_32_0 },
    { "AddRef", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612737, 1, 0, nullptr },
    { "Release", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612738, 2, 0, nullptr },
    { "GetTypeInfoCount", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678272, 3, 1, kMSP_32_3 },
    { "GetTypeInfo", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678273, 4, 3, kMSP_32_4 },
    { "GetIDsOfNames", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610678274, 5, 5, kMSP_32_5 },
    { "Invoke", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678275, 6, 8, kMSP_32_6 },
    { "Count", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 1, 7, 0, nullptr },
    { "Count", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1, 8, 1, kMSP_32_8 },
    { "ControlDefault", ComMemberKind::PropertyGet, Vb6Type::Object, "IImage", 0, 9, 1, kMSP_32_9 },
    { "ControlDefault", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 0, 10, 2, kMSP_32_10 },
    { "Add", ComMemberKind::Method, Vb6Type::Object, "IImage", 2, 11, 3, kMSP_32_11 },
    { "Clear", ComMemberKind::Method, Vb6Type::Empty, nullptr, 3, 12, 0, nullptr },
    { "Item", ComMemberKind::PropertyGet, Vb6Type::Object, "IImage", 4, 13, 1, kMSP_32_13 },
    { "Item", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 4, 14, 2, kMSP_32_14 },
    { "Remove", ComMemberKind::Method, Vb6Type::Empty, nullptr, 5, 15, 1, kMSP_32_15 },
    { "_NewEnum", ComMemberKind::Method, Vb6Type::Object, nullptr, -4, 16, 0, nullptr },
};

static const BuiltinParam kMSP_33_0[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "ppvObj", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_33_3[] = {
    { "pctinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_33_4[] = {
    { "itinfo", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "pptinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_33_5[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "rgszNames", Vb6Type::Byte, ComParamDir::In, false, "" },
    { "cNames", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "rgdispid", Vb6Type::Long, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_33_6[] = {
    { "dispidMember", Vb6Type::Long, ComParamDir::In, false, "" },
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "wFlags", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "pdispparams", Vb6Type::Object, ComParamDir::In, false, "DISPPARAMS" },
    { "pvarResult", Vb6Type::Object, ComParamDir::Out, false, "" },
    { "pexcepinfo", Vb6Type::Object, ComParamDir::Out, false, "EXCEPINFO" },
    { "puArgErr", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_33_8[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_33_10[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_33_12[] = {
    { "p0", Vb6Type::Variant, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_33_14[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "Picture" },
};
static const BuiltinParam kMSP_33_15[] = {
    { "hDC", Vb6Type::LongPtr, ComParamDir::In, false, "" },
    { "x", Vb6Type::Object, ComParamDir::In, true, "" },
    { "y", Vb6Type::Object, ComParamDir::In, true, "" },
    { "Style", Vb6Type::Object, ComParamDir::In, true, "" },
};
static const BuiltinParam kMSP_33_17[] = {
    { "p0", Vb6Type::Variant, ComParamDir::In, false, "" },
};
static const BuiltinMember kMSM_33[] = {
    { "QueryInterface", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610612736, 7, 2, kMSP_33_0 },
    { "AddRef", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612737, 1, 0, nullptr },
    { "Release", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612738, 2, 0, nullptr },
    { "GetTypeInfoCount", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678272, 3, 1, kMSP_33_3 },
    { "GetTypeInfo", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678273, 4, 3, kMSP_33_4 },
    { "GetIDsOfNames", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610678274, 5, 5, kMSP_33_5 },
    { "Invoke", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678275, 6, 8, kMSP_33_6 },
    { "Index", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 1, 7, 0, nullptr },
    { "Index", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1, 8, 1, kMSP_33_8 },
    { "Key", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 2, 9, 0, nullptr },
    { "Key", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 2, 10, 1, kMSP_33_10 },
    { "Tag", ComMemberKind::PropertyGet, Vb6Type::Variant, nullptr, 6, 11, 0, nullptr },
    { "Tag", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 6, 12, 1, kMSP_33_12 },
    { "Picture", ComMemberKind::PropertyGet, Vb6Type::Object, "Picture", 3, 13, 0, nullptr },
    { "Picture", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 3, 14, 1, kMSP_33_14 },
    { "Draw", ComMemberKind::Method, Vb6Type::Empty, nullptr, 4, 15, 4, kMSP_33_15 },
    { "ExtractIcon", ComMemberKind::Method, Vb6Type::Object, "Picture", 5, 16, 0, nullptr },
    { "Tag", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 6, 17, 1, kMSP_33_17 },
};

static const BuiltinParam kMSP_34_0[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "ppvObj", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_34_3[] = {
    { "pctinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_34_4[] = {
    { "itinfo", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "pptinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_34_5[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "rgszNames", Vb6Type::Byte, ComParamDir::In, false, "" },
    { "cNames", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "rgdispid", Vb6Type::Long, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_34_6[] = {
    { "dispidMember", Vb6Type::Long, ComParamDir::In, false, "" },
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "wFlags", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "pdispparams", Vb6Type::Object, ComParamDir::In, false, "DISPPARAMS" },
    { "pvarResult", Vb6Type::Object, ComParamDir::Out, false, "" },
    { "pexcepinfo", Vb6Type::Object, ComParamDir::Out, false, "EXCEPINFO" },
    { "puArgErr", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_34_8[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_34_10[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_34_12[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_34_14[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_34_16[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_34_18[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "OrientationConstants" },
};
static const BuiltinParam kMSP_34_20[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_34_22[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_34_24[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_34_26[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "TickStyleConstants" },
};
static const BuiltinParam kMSP_34_28[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_34_30[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_34_32[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "Picture" },
};
static const BuiltinParam kMSP_34_33[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "Picture" },
};
static const BuiltinParam kMSP_34_35[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "MousePointerConstants" },
};
static const BuiltinParam kMSP_34_37[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_34_39[] = {
    { "p0", Vb6Type::LongPtr, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_34_41[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "BorderStyleConstants" },
};
static const BuiltinParam kMSP_34_43[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "OLEDropConstants" },
};
static const BuiltinParam kMSP_34_51[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_34_53[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "TextPositionConstants" },
};
static const BuiltinMember kMSM_34[] = {
    { "QueryInterface", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610612736, 7, 2, kMSP_34_0 },
    { "AddRef", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612737, 1, 0, nullptr },
    { "Release", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612738, 2, 0, nullptr },
    { "GetTypeInfoCount", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678272, 3, 1, kMSP_34_3 },
    { "GetTypeInfo", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678273, 4, 3, kMSP_34_4 },
    { "GetIDsOfNames", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610678274, 5, 5, kMSP_34_5 },
    { "Invoke", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678275, 6, 8, kMSP_34_6 },
    { "_Value", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, 0, 7, 0, nullptr },
    { "_Value", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 0, 8, 1, kMSP_34_8 },
    { "LargeChange", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, 1, 9, 0, nullptr },
    { "LargeChange", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1, 10, 1, kMSP_34_10 },
    { "SmallChange", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, 2, 11, 0, nullptr },
    { "SmallChange", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 2, 12, 1, kMSP_34_12 },
    { "Max", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, 3, 13, 0, nullptr },
    { "Max", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 3, 14, 1, kMSP_34_14 },
    { "Min", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, 4, 15, 0, nullptr },
    { "Min", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 4, 16, 1, kMSP_34_16 },
    { "Orientation", ComMemberKind::PropertyGet, Vb6Type::Long, "OrientationConstants", 5, 17, 0, nullptr },
    { "Orientation", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 5, 18, 1, kMSP_34_18 },
    { "SelectRange", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 6, 19, 0, nullptr },
    { "SelectRange", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 6, 20, 1, kMSP_34_20 },
    { "SelStart", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, 7, 21, 0, nullptr },
    { "SelStart", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 7, 22, 1, kMSP_34_22 },
    { "SelLength", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, 8, 23, 0, nullptr },
    { "SelLength", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 8, 24, 1, kMSP_34_24 },
    { "TickStyle", ComMemberKind::PropertyGet, Vb6Type::Long, "TickStyleConstants", 9, 25, 0, nullptr },
    { "TickStyle", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 9, 26, 1, kMSP_34_26 },
    { "TickFrequency", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, 10, 27, 0, nullptr },
    { "TickFrequency", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 10, 28, 1, kMSP_34_28 },
    { "Value", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, 11, 29, 0, nullptr },
    { "Value", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 11, 30, 1, kMSP_34_30 },
    { "MouseIcon", ComMemberKind::PropertyGet, Vb6Type::Object, "Picture", 12, 31, 0, nullptr },
    { "MouseIcon", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 12, 32, 1, kMSP_34_32 },
    { "MouseIcon", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 12, 33, 1, kMSP_34_33 },
    { "MousePointer", ComMemberKind::PropertyGet, Vb6Type::Long, "MousePointerConstants", 13, 34, 0, nullptr },
    { "MousePointer", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 13, 35, 1, kMSP_34_35 },
    { "Enabled", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, -514, 36, 0, nullptr },
    { "Enabled", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -514, 37, 1, kMSP_34_37 },
    { "hWnd", ComMemberKind::PropertyGet, Vb6Type::LongPtr, nullptr, -515, 38, 0, nullptr },
    { "hWnd", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -515, 39, 1, kMSP_34_39 },
    { "BorderStyle", ComMemberKind::PropertyGet, Vb6Type::Long, "BorderStyleConstants", -504, 40, 0, nullptr },
    { "BorderStyle", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -504, 41, 1, kMSP_34_41 },
    { "OLEDropMode", ComMemberKind::PropertyGet, Vb6Type::Long, "OLEDropConstants", 1551, 42, 0, nullptr },
    { "OLEDropMode", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1551, 43, 1, kMSP_34_43 },
    { "Refresh", ComMemberKind::Method, Vb6Type::Empty, nullptr, -550, 44, 0, nullptr },
    { "ClearSel", ComMemberKind::Method, Vb6Type::Empty, nullptr, 14, 45, 0, nullptr },
    { "DoClick", ComMemberKind::Method, Vb6Type::Empty, nullptr, -551, 46, 0, nullptr },
    { "GetNumTicks", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, 15, 47, 0, nullptr },
    { "OLEDrag", ComMemberKind::Method, Vb6Type::Empty, nullptr, 1552, 48, 0, nullptr },
    { "AboutBox", ComMemberKind::Method, Vb6Type::Empty, nullptr, -552, 49, 0, nullptr },
    { "Text", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 16, 50, 0, nullptr },
    { "Text", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 16, 51, 1, kMSP_34_51 },
    { "TextPosition", ComMemberKind::PropertyGet, Vb6Type::Long, "TextPositionConstants", 17, 52, 0, nullptr },
    { "TextPosition", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 17, 53, 1, kMSP_34_53 },
};

static const BuiltinParam kMSP_35_1[] = {
    { "KeyCode", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_35_2[] = {
    { "KeyAscii", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_35_3[] = {
    { "KeyCode", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_35_4[] = {
    { "Button", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "x", Vb6Type::Long, ComParamDir::In, false, "" },
    { "y", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_35_5[] = {
    { "Button", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "x", Vb6Type::Long, ComParamDir::In, false, "" },
    { "y", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_35_6[] = {
    { "Button", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "x", Vb6Type::Long, ComParamDir::In, false, "" },
    { "y", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_35_9[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "AllowedEffects", Vb6Type::Long, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_35_10[] = {
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
    { "DefaultCursors", Vb6Type::Boolean, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_35_11[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "DataFormat", Vb6Type::Integer, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_35_12[] = {
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_35_13[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
    { "Button", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "x", Vb6Type::Single, ComParamDir::InOut, false, "" },
    { "y", Vb6Type::Single, ComParamDir::InOut, false, "" },
    { "State", Vb6Type::Integer, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_35_14[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
    { "Button", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "x", Vb6Type::Single, ComParamDir::InOut, false, "" },
    { "y", Vb6Type::Single, ComParamDir::InOut, false, "" },
};
static const BuiltinMember kMSM_35[] = {
    { "Click", ComMemberKind::Method, Vb6Type::Empty, nullptr, -600, 7, 0, nullptr },
    { "KeyDown", ComMemberKind::Method, Vb6Type::Empty, nullptr, -602, 8, 2, kMSP_35_1 },
    { "KeyPress", ComMemberKind::Method, Vb6Type::Empty, nullptr, -603, 9, 1, kMSP_35_2 },
    { "KeyUp", ComMemberKind::Method, Vb6Type::Empty, nullptr, -604, 10, 2, kMSP_35_3 },
    { "MouseDown", ComMemberKind::Method, Vb6Type::Empty, nullptr, -605, 11, 4, kMSP_35_4 },
    { "MouseMove", ComMemberKind::Method, Vb6Type::Empty, nullptr, -606, 12, 4, kMSP_35_5 },
    { "MouseUp", ComMemberKind::Method, Vb6Type::Empty, nullptr, -607, 13, 4, kMSP_35_6 },
    { "Scroll", ComMemberKind::Method, Vb6Type::Empty, nullptr, 1, 14, 0, nullptr },
    { "Change", ComMemberKind::Method, Vb6Type::Empty, nullptr, 2, 15, 0, nullptr },
    { "OLEStartDrag", ComMemberKind::Method, Vb6Type::Long, nullptr, 1550, 16, 2, kMSP_35_9 },
    { "OLEGiveFeedback", ComMemberKind::Method, Vb6Type::Boolean, nullptr, 1551, 17, 2, kMSP_35_10 },
    { "OLESetData", ComMemberKind::Method, Vb6Type::Integer, nullptr, 1552, 18, 2, kMSP_35_11 },
    { "OLECompleteDrag", ComMemberKind::Method, Vb6Type::Long, nullptr, 1553, 19, 1, kMSP_35_12 },
    { "OLEDragOver", ComMemberKind::Method, Vb6Type::Integer, nullptr, 1554, 20, 7, kMSP_35_13 },
    { "OLEDragDrop", ComMemberKind::Method, Vb6Type::Single, nullptr, 1555, 21, 6, kMSP_35_14 },
};

static const BuiltinParam kMSP_36_0[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "ppvObj", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_36_3[] = {
    { "pctinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_36_4[] = {
    { "itinfo", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "pptinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_36_5[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "rgszNames", Vb6Type::Byte, ComParamDir::In, false, "" },
    { "cNames", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "rgdispid", Vb6Type::Long, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_36_6[] = {
    { "dispidMember", Vb6Type::Long, ComParamDir::In, false, "" },
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "wFlags", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "pdispparams", Vb6Type::Object, ComParamDir::In, false, "DISPPARAMS" },
    { "pvarResult", Vb6Type::Object, ComParamDir::Out, false, "" },
    { "pexcepinfo", Vb6Type::Object, ComParamDir::Out, false, "EXCEPINFO" },
    { "puArgErr", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_36_8[] = {
    { "Index", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinMember kMSM_36[] = {
    { "QueryInterface", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610612736, 7, 2, kMSP_36_0 },
    { "AddRef", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612737, 1, 0, nullptr },
    { "Release", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612738, 2, 0, nullptr },
    { "GetTypeInfoCount", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678272, 3, 1, kMSP_36_3 },
    { "GetTypeInfo", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678273, 4, 3, kMSP_36_4 },
    { "GetIDsOfNames", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610678274, 5, 5, kMSP_36_5 },
    { "Invoke", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678275, 6, 8, kMSP_36_6 },
    { "Count", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, 1, 7, 0, nullptr },
    { "Item", ComMemberKind::PropertyGet, Vb6Type::Object, nullptr, 0, 8, 1, kMSP_36_8 },
    { "_NewEnum", ComMemberKind::Method, Vb6Type::Object, nullptr, -4, 9, 0, nullptr },
};

static const BuiltinParam kMSP_37_0[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "ppvObj", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_37_3[] = {
    { "pctinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_37_4[] = {
    { "itinfo", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "pptinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_37_5[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "rgszNames", Vb6Type::Byte, ComParamDir::In, false, "" },
    { "cNames", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "rgdispid", Vb6Type::Long, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_37_6[] = {
    { "dispidMember", Vb6Type::Long, ComParamDir::In, false, "" },
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "wFlags", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "pdispparams", Vb6Type::Object, ComParamDir::In, false, "DISPPARAMS" },
    { "pvarResult", Vb6Type::Object, ComParamDir::Out, false, "" },
    { "pexcepinfo", Vb6Type::Object, ComParamDir::Out, false, "EXCEPINFO" },
    { "puArgErr", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_37_8[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_37_10[] = {
    { "p0", Vb6Type::Variant, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_37_12[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_37_14[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_37_16[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_37_18[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_37_20[] = {
    { "p0", Vb6Type::Variant, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_37_22[] = {
    { "p0", Vb6Type::Variant, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_37_23[] = {
    { "p0", Vb6Type::Variant, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_37_25[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinMember kMSM_37[] = {
    { "QueryInterface", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610612736, 7, 2, kMSP_37_0 },
    { "AddRef", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612737, 1, 0, nullptr },
    { "Release", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612738, 2, 0, nullptr },
    { "GetTypeInfoCount", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678272, 3, 1, kMSP_37_3 },
    { "GetTypeInfo", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678273, 4, 3, kMSP_37_4 },
    { "GetIDsOfNames", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610678274, 5, 5, kMSP_37_5 },
    { "Invoke", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678275, 6, 8, kMSP_37_6 },
    { "_ObjectDefault", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 0, 7, 0, nullptr },
    { "_ObjectDefault", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 0, 8, 1, kMSP_37_8 },
    { "Image", ComMemberKind::PropertyGet, Vb6Type::Variant, nullptr, 2, 9, 0, nullptr },
    { "Image", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 2, 10, 1, kMSP_37_10 },
    { "Indentation", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 5, 11, 0, nullptr },
    { "Indentation", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 5, 12, 1, kMSP_37_12 },
    { "Index", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, 6, 13, 0, nullptr },
    { "Index", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 6, 14, 1, kMSP_37_14 },
    { "Key", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 8, 15, 0, nullptr },
    { "Key", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 8, 16, 1, kMSP_37_16 },
    { "Selected", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 13, 17, 0, nullptr },
    { "Selected", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 13, 18, 1, kMSP_37_18 },
    { "SelImage", ComMemberKind::PropertyGet, Vb6Type::Variant, nullptr, 15, 19, 0, nullptr },
    { "SelImage", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 15, 20, 1, kMSP_37_20 },
    { "Tag", ComMemberKind::PropertyGet, Vb6Type::Variant, nullptr, 21, 21, 0, nullptr },
    { "Tag", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 21, 22, 1, kMSP_37_22 },
    { "Tag", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 21, 23, 1, kMSP_37_23 },
    { "Text", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 23, 24, 0, nullptr },
    { "Text", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 23, 25, 1, kMSP_37_25 },
};

static const BuiltinParam kMSP_38_0[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "ppvObj", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_38_3[] = {
    { "pctinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_38_4[] = {
    { "itinfo", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "pptinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_38_5[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "rgszNames", Vb6Type::Byte, ComParamDir::In, false, "" },
    { "cNames", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "rgdispid", Vb6Type::Long, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_38_6[] = {
    { "dispidMember", Vb6Type::Long, ComParamDir::In, false, "" },
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "wFlags", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "pdispparams", Vb6Type::Object, ComParamDir::In, false, "DISPPARAMS" },
    { "pvarResult", Vb6Type::Object, ComParamDir::Out, false, "" },
    { "pexcepinfo", Vb6Type::Object, ComParamDir::Out, false, "EXCEPINFO" },
    { "puArgErr", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_38_7[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_38_8[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, false, "" },
    { "p1", Vb6Type::Object, ComParamDir::In, false, "IComboItem" },
};
static const BuiltinParam kMSP_38_10[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_38_11[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_38_12[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, false, "" },
    { "p1", Vb6Type::Object, ComParamDir::In, false, "IComboItem" },
};
static const BuiltinParam kMSP_38_13[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, true, "" },
    { "Key", Vb6Type::Object, ComParamDir::In, true, "" },
    { "Text", Vb6Type::Object, ComParamDir::In, true, "" },
    { "Image", Vb6Type::Object, ComParamDir::In, true, "" },
    { "SelImage", Vb6Type::Object, ComParamDir::In, true, "" },
    { "Indentation", Vb6Type::Object, ComParamDir::In, true, "" },
};
static const BuiltinParam kMSP_38_15[] = {
    { "Index", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinMember kMSM_38[] = {
    { "QueryInterface", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610612736, 7, 2, kMSP_38_0 },
    { "AddRef", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612737, 1, 0, nullptr },
    { "Release", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612738, 2, 0, nullptr },
    { "GetTypeInfoCount", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678272, 3, 1, kMSP_38_3 },
    { "GetTypeInfo", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678273, 4, 3, kMSP_38_4 },
    { "GetIDsOfNames", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610678274, 5, 5, kMSP_38_5 },
    { "Invoke", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678275, 6, 8, kMSP_38_6 },
    { "_CollectionDefault", ComMemberKind::PropertyGet, Vb6Type::Object, "IComboItem", 0, 7, 1, kMSP_38_7 },
    { "_CollectionDefault", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 0, 8, 2, kMSP_38_8 },
    { "Count", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, 27, 9, 0, nullptr },
    { "Count", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 27, 10, 1, kMSP_38_10 },
    { "Item", ComMemberKind::PropertyGet, Vb6Type::Object, "IComboItem", 28, 11, 1, kMSP_38_11 },
    { "Item", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 28, 12, 2, kMSP_38_12 },
    { "Add", ComMemberKind::Method, Vb6Type::Object, "IComboItem", 25, 13, 6, kMSP_38_13 },
    { "Clear", ComMemberKind::Method, Vb6Type::Empty, nullptr, 26, 14, 0, nullptr },
    { "Remove", ComMemberKind::Method, Vb6Type::Empty, nullptr, 29, 15, 1, kMSP_38_15 },
    { "_NewEnum", ComMemberKind::Method, Vb6Type::Object, nullptr, -4, 16, 0, nullptr },
};

static const BuiltinParam kMSP_39_0[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "ppvObj", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_39_3[] = {
    { "pctinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_39_4[] = {
    { "itinfo", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "pptinfo", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_39_5[] = {
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "rgszNames", Vb6Type::Byte, ComParamDir::In, false, "" },
    { "cNames", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "rgdispid", Vb6Type::Long, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_39_6[] = {
    { "dispidMember", Vb6Type::Long, ComParamDir::In, false, "" },
    { "riid", Vb6Type::Object, ComParamDir::In, false, "GUID" },
    { "lcid", Vb6Type::Long, ComParamDir::In, false, "" },
    { "wFlags", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "pdispparams", Vb6Type::Object, ComParamDir::In, false, "DISPPARAMS" },
    { "pvarResult", Vb6Type::Object, ComParamDir::Out, false, "" },
    { "pexcepinfo", Vb6Type::Object, ComParamDir::Out, false, "EXCEPINFO" },
    { "puArgErr", Vb6Type::Object, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_39_8[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_39_10[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_39_12[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_39_14[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "Font" },
};
static const BuiltinParam kMSP_39_15[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "Font" },
};
static const BuiltinParam kMSP_39_17[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_39_19[] = {
    { "p0", Vb6Type::LongPtr, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_39_21[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_39_22[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_39_24[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_39_26[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "IComboItems" },
};
static const BuiltinParam kMSP_39_28[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_39_30[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "Picture" },
};
static const BuiltinParam kMSP_39_31[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "Picture" },
};
static const BuiltinParam kMSP_39_33[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "MousePointerConstants" },
};
static const BuiltinParam kMSP_39_35[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "OLEDragConstants" },
};
static const BuiltinParam kMSP_39_37[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "OLEDropConstants" },
};
static const BuiltinParam kMSP_39_39[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "IComboItem" },
};
static const BuiltinParam kMSP_39_40[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_39_42[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_39_44[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_39_46[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_39_48[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "ImageComboStyleConstants" },
};
static const BuiltinParam kMSP_39_50[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinMember kMSM_39[] = {
    { "QueryInterface", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610612736, 7, 2, kMSP_39_0 },
    { "AddRef", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612737, 1, 0, nullptr },
    { "Release", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612738, 2, 0, nullptr },
    { "GetTypeInfoCount", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678272, 3, 1, kMSP_39_3 },
    { "GetTypeInfo", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678273, 4, 3, kMSP_39_4 },
    { "GetIDsOfNames", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610678274, 5, 5, kMSP_39_5 },
    { "Invoke", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678275, 6, 8, kMSP_39_6 },
    { "Text", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, -517, 7, 0, nullptr },
    { "Text", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -517, 8, 1, kMSP_39_8 },
    { "BackColor", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, -501, 9, 0, nullptr },
    { "BackColor", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -501, 10, 1, kMSP_39_10 },
    { "Enabled", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, -514, 11, 0, nullptr },
    { "Enabled", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -514, 12, 1, kMSP_39_12 },
    { "Font", ComMemberKind::PropertyGet, Vb6Type::Object, "Font", -512, 13, 0, nullptr },
    { "Font", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -512, 14, 1, kMSP_39_14 },
    { "Font", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, -512, 15, 1, kMSP_39_15 },
    { "ForeColor", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, -513, 16, 0, nullptr },
    { "ForeColor", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -513, 17, 1, kMSP_39_17 },
    { "hWnd", ComMemberKind::PropertyGet, Vb6Type::LongPtr, nullptr, -515, 18, 0, nullptr },
    { "hWnd", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -515, 19, 1, kMSP_39_19 },
    { "ImageList", ComMemberKind::PropertyGet, Vb6Type::Object, nullptr, 3, 20, 0, nullptr },
    { "ImageList", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 3, 21, 1, kMSP_39_21 },
    { "ImageList", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 3, 22, 1, kMSP_39_22 },
    { "Indentation", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 4, 23, 0, nullptr },
    { "Indentation", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 4, 24, 1, kMSP_39_24 },
    { "ComboItems", ComMemberKind::PropertyGet, Vb6Type::Object, "IComboItems", 7, 25, 0, nullptr },
    { "ComboItems", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 7, 26, 1, kMSP_39_26 },
    { "Locked", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 9, 27, 0, nullptr },
    { "Locked", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 9, 28, 1, kMSP_39_28 },
    { "MouseIcon", ComMemberKind::PropertyGet, Vb6Type::Object, "Picture", 10, 29, 0, nullptr },
    { "MouseIcon", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 10, 30, 1, kMSP_39_30 },
    { "MouseIcon", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 10, 31, 1, kMSP_39_31 },
    { "MousePointer", ComMemberKind::PropertyGet, Vb6Type::Long, "MousePointerConstants", 11, 32, 0, nullptr },
    { "MousePointer", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 11, 33, 1, kMSP_39_33 },
    { "OLEDragMode", ComMemberKind::PropertyGet, Vb6Type::Long, "OLEDragConstants", 1550, 34, 0, nullptr },
    { "OLEDragMode", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1550, 35, 1, kMSP_39_35 },
    { "OLEDropMode", ComMemberKind::PropertyGet, Vb6Type::Long, "OLEDropConstants", 1551, 36, 0, nullptr },
    { "OLEDropMode", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1551, 37, 1, kMSP_39_37 },
    { "SelectedItem", ComMemberKind::PropertyGet, Vb6Type::Object, "IComboItem", 14, 38, 0, nullptr },
    { "SelectedItem", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 14, 39, 1, kMSP_39_39 },
    { "SelectedItem", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 14, 40, 1, kMSP_39_40 },
    { "SelLength", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, 16, 41, 0, nullptr },
    { "SelLength", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 16, 42, 1, kMSP_39_42 },
    { "SelStart", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, 17, 43, 0, nullptr },
    { "SelStart", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 17, 44, 1, kMSP_39_44 },
    { "SelText", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 18, 45, 0, nullptr },
    { "SelText", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 18, 46, 1, kMSP_39_46 },
    { "Style", ComMemberKind::PropertyGet, Vb6Type::Long, "ImageComboStyleConstants", 20, 47, 0, nullptr },
    { "Style", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 20, 48, 1, kMSP_39_48 },
    { "UsePathSep", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 24, 49, 0, nullptr },
    { "UsePathSep", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 24, 50, 1, kMSP_39_50 },
    { "AboutBox", ComMemberKind::Method, Vb6Type::Empty, nullptr, -552, 51, 0, nullptr },
    { "GetFirstVisible", ComMemberKind::Method, Vb6Type::Object, "IComboItem", 30, 52, 0, nullptr },
    { "Refresh", ComMemberKind::Method, Vb6Type::Empty, nullptr, -550, 53, 0, nullptr },
    { "OLEDrag", ComMemberKind::Method, Vb6Type::Empty, nullptr, 1552, 54, 0, nullptr },
};

static const BuiltinParam kMSP_40_3[] = {
    { "KeyCode", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_40_4[] = {
    { "KeyCode", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_40_5[] = {
    { "KeyAscii", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_40_6[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "AllowedEffects", Vb6Type::Long, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_40_7[] = {
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
    { "DefaultCursors", Vb6Type::Boolean, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_40_8[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "DataFormat", Vb6Type::Integer, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_40_9[] = {
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_40_10[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
    { "Button", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "x", Vb6Type::Single, ComParamDir::InOut, false, "" },
    { "y", Vb6Type::Single, ComParamDir::InOut, false, "" },
    { "State", Vb6Type::Integer, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_40_11[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
    { "Button", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "x", Vb6Type::Single, ComParamDir::InOut, false, "" },
    { "y", Vb6Type::Single, ComParamDir::InOut, false, "" },
};
static const BuiltinMember kMSM_40[] = {
    { "Change", ComMemberKind::Method, Vb6Type::Empty, nullptr, 1, 7, 0, nullptr },
    { "Dropdown", ComMemberKind::Method, Vb6Type::Empty, nullptr, 2, 8, 0, nullptr },
    { "Click", ComMemberKind::Method, Vb6Type::Empty, nullptr, -600, 9, 0, nullptr },
    { "KeyDown", ComMemberKind::Method, Vb6Type::Empty, nullptr, -602, 10, 2, kMSP_40_3 },
    { "KeyUp", ComMemberKind::Method, Vb6Type::Empty, nullptr, -604, 11, 2, kMSP_40_4 },
    { "KeyPress", ComMemberKind::Method, Vb6Type::Empty, nullptr, -603, 12, 1, kMSP_40_5 },
    { "OLEStartDrag", ComMemberKind::Method, Vb6Type::Long, nullptr, 1550, 13, 2, kMSP_40_6 },
    { "OLEGiveFeedback", ComMemberKind::Method, Vb6Type::Boolean, nullptr, 1551, 14, 2, kMSP_40_7 },
    { "OLESetData", ComMemberKind::Method, Vb6Type::Integer, nullptr, 1552, 15, 2, kMSP_40_8 },
    { "OLECompleteDrag", ComMemberKind::Method, Vb6Type::Long, nullptr, 1553, 16, 1, kMSP_40_9 },
    { "OLEDragOver", ComMemberKind::Method, Vb6Type::Integer, nullptr, 1554, 17, 7, kMSP_40_10 },
    { "OLEDragDrop", ComMemberKind::Method, Vb6Type::Single, nullptr, 1555, 18, 6, kMSP_40_11 },
};

static const BuiltinIface kMscomctlIfaces[] = {
    { "IVBDataObject", "{2334D2B1-713E-11CF-8AE5-00AA00C00905}", "", "", true, true, 12, kMSM_0 },
    { "IVBDataObjectFiles", "{2334D2B3-713E-11CF-8AE5-00AA00C00905}", "item", "Item", true, true, 13, kMSM_1 },
    { "ITabStrip", "{1EFB6594-857C-11D1-B16A-00C0F0283628}", "", "", true, true, 64, kMSM_2 },
    { "ITabStripEvents", "{1EFB6595-857C-11D1-B16A-00C0F0283628}", "", "", false, true, 14, kMSM_3 },
    { "ITabs", "{1EFB6597-857C-11D1-B16A-00C0F0283628}", "controldefault", "ControlDefault", true, true, 17, kMSM_4 },
    { "ITab", "{1EFB6599-857C-11D1-B16A-00C0F0283628}", "_objectdefault", "_ObjectDefault", true, true, 34, kMSM_5 },
    { "IToolbar", "{66833FE4-8583-11D1-B16A-00C0F0283628}", "", "", true, true, 58, kMSM_6 },
    { "IToolbarEvents", "{66833FE5-8583-11D1-B16A-00C0F0283628}", "", "", false, true, 15, kMSM_7 },
    { "IButtons", "{66833FE7-8583-11D1-B16A-00C0F0283628}", "controldefault", "ControlDefault", true, true, 17, kMSM_8 },
    { "IButton", "{66833FE9-8583-11D1-B16A-00C0F0283628}", "_objectdefault", "_ObjectDefault", true, true, 44, kMSM_9 },
    { "IButtonMenus", "{66833FEB-8583-11D1-B16A-00C0F0283628}", "controldefault", "ControlDefault", true, true, 17, kMSM_10 },
    { "IButtonMenu", "{66833FED-8583-11D1-B16A-00C0F0283628}", "_objectdefault", "_ObjectDefault", true, true, 23, kMSM_11 },
    { "IStatusBar", "{8E3867A1-8586-11D1-B16A-00C0F0283628}", "", "", true, true, 33, kMSM_12 },
    { "IStatusBarEvents", "{8E3867A2-8586-11D1-B16A-00C0F0283628}", "", "", false, true, 13, kMSM_13 },
    { "IPanels", "{8E3867A4-8586-11D1-B16A-00C0F0283628}", "controldefault", "ControlDefault", true, true, 17, kMSM_14 },
    { "IPanel", "{8E3867AA-8586-11D1-B16A-00C0F0283628}", "_objectdefault", "_ObjectDefault", true, true, 41, kMSM_15 },
    { "IProgressBar", "{35053A20-8589-11D1-B16A-00C0F0283628}", "controldefault", "ControlDefault", true, true, 36, kMSM_16 },
    { "IProgressBarEvents", "{35053A21-8589-11D1-B16A-00C0F0283628}", "", "", false, true, 10, kMSM_17 },
    { "ITreeView", "{C74190B4-8589-11D1-B16A-00C0F0283628}", "", "", true, true, 68, kMSM_18 },
    { "ITreeViewEvents", "{C74190B5-8589-11D1-B16A-00C0F0283628}", "", "", false, true, 20, kMSM_19 },
    { "INodes", "{C74190B7-8589-11D1-B16A-00C0F0283628}", "controldefault", "ControlDefault", true, true, 17, kMSM_20 },
    { "INode", "{C74190B8-8589-11D1-B16A-00C0F0283628}", "_objectdefault", "_ObjectDefault", true, true, 60, kMSM_21 },
    { "IListView", "{BDD1F049-858B-11D1-B16A-00C0F0283628}", "", "", true, true, 97, kMSM_22 },
    { "ListViewEvents", "{BDD1F04A-858B-11D1-B16A-00C0F0283628}", "", "", false, true, 19, kMSM_23 },
    { "IListItems", "{BDD1F04C-858B-11D1-B16A-00C0F0283628}", "controldefault", "ControlDefault", true, true, 15, kMSM_24 },
    { "IListItem", "{BDD1F04E-858B-11D1-B16A-00C0F0283628}", "default", "Default", true, true, 48, kMSM_25 },
    { "IColumnHeaders", "{BDD1F050-858B-11D1-B16A-00C0F0283628}", "controldefault", "ControlDefault", true, true, 16, kMSM_26 },
    { "IColumnHeader", "{BDD1F051-858B-11D1-B16A-00C0F0283628}", "default", "Default", true, true, 30, kMSM_27 },
    { "IListSubItems", "{BDD1F053-858B-11D1-B16A-00C0F0283628}", "controldefault", "ControlDefault", true, true, 15, kMSM_28 },
    { "IListSubItem", "{BDD1F055-858B-11D1-B16A-00C0F0283628}", "default", "Default", true, true, 26, kMSM_29 },
    { "IImageList", "{2C247F21-8591-11D1-B16A-00C0F0283628}", "", "", true, true, 23, kMSM_30 },
    { "ImageListEvents", "{2C247F22-8591-11D1-B16A-00C0F0283628}", "", "", false, true, 0, kMSM_31 },
    { "IImages", "{2C247F24-8591-11D1-B16A-00C0F0283628}", "controldefault", "ControlDefault", true, true, 17, kMSM_32 },
    { "IImage", "{2C247F26-8591-11D1-B16A-00C0F0283628}", "", "", true, true, 18, kMSM_33 },
    { "ISlider", "{F08DF952-8592-11D1-B16A-00C0F0283628}", "_value", "_Value", true, true, 54, kMSM_34 },
    { "ISliderEvents", "{F08DF953-8592-11D1-B16A-00C0F0283628}", "", "", false, true, 15, kMSM_35 },
    { "IControls", "{C8A3DC00-8593-11D1-B16A-00C0F0283628}", "item", "Item", true, true, 10, kMSM_36 },
    { "IComboItem", "{DD9DA660-8594-11D1-B16A-00C0F0283628}", "_objectdefault", "_ObjectDefault", true, true, 26, kMSM_37 },
    { "IComboItems", "{DD9DA662-8594-11D1-B16A-00C0F0283628}", "_collectiondefault", "_CollectionDefault", true, true, 17, kMSM_38 },
    { "IImageCombo", "{DD9DA664-8594-11D1-B16A-00C0F0283628}", "", "", true, true, 55, kMSM_39 },
    { "DImageComboEvents", "{DD9DA665-8594-11D1-B16A-00C0F0283628}", "", "", false, true, 12, kMSM_40 },
};

static const BuiltinClass kMscomctlClasses[] = {
    { "DataObject", "MSComctlLib.DataObject", "{2334D2B2-713E-11CF-8AE5-00AA00C00905}", 0, -1 },
    { "DataObjectFiles", "MSComctlLib.DataObjectFiles", "{2334D2B4-713E-11CF-8AE5-00AA00C00905}", 1, -1 },
    { "TabStrip", "MSComctlLib.TabStrip.2", "{1EFB6596-857C-11D1-B16A-00C0F0283628}", 2, 3 },
    { "TabStrip2", "MSComctlLib.TabStrip.2", "{24B224E0-9545-4A2F-ABD5-86AA8A849385}", 2, 3 },
    { "TabStrip3", "MSComctlLib.TabStrip.2", "{9A948063-66C3-4F63-AB46-582EDAA35047}", 2, 3 },
    { "Tabs", "MSComctlLib.Tabs", "{1EFB6598-857C-11D1-B16A-00C0F0283628}", 4, -1 },
    { "Tab", "MSComctlLib.Tab", "{1EFB659A-857C-11D1-B16A-00C0F0283628}", 5, -1 },
    { "Toolbar", "MSComctlLib.Toolbar.2", "{66833FE6-8583-11D1-B16A-00C0F0283628}", 6, 7 },
    { "Toolbar2", "MSComctlLib.Toolbar.2", "{7DC6F291-BF55-4E50-B619-EF672D9DCC58}", 6, 7 },
    { "Toolbar3", "MSComctlLib.Toolbar.2", "{8B2ADD10-33B7-4506-9569-0A1E1DBBEBAE}", 6, 7 },
    { "Buttons", "MSComctlLib.Buttons", "{66833FE8-8583-11D1-B16A-00C0F0283628}", 8, -1 },
    { "Button", "MSComctlLib.Button", "{66833FEA-8583-11D1-B16A-00C0F0283628}", 9, -1 },
    { "ButtonMenus", "MSComctlLib.ButtonMenus", "{66833FEC-8583-11D1-B16A-00C0F0283628}", 10, -1 },
    { "ButtonMenu", "MSComctlLib.ButtonMenu", "{66833FEE-8583-11D1-B16A-00C0F0283628}", 11, -1 },
    { "StatusBar", "MSComctlLib.SBarCtrl.2", "{8E3867A3-8586-11D1-B16A-00C0F0283628}", 12, 13 },
    { "StatusBar2", "MSComctlLib.SBarCtrl.2", "{627C8B79-918A-4C5C-9E19-20F66BF30B86}", 12, 13 },
    { "StatusBar3", "MSComctlLib.SBarCtrl.2", "{585AA280-ED8B-46B2-93AE-132ECFA1DAFC}", 12, 13 },
    { "Panels", "MSComctlLib.Panels", "{8E3867A5-8586-11D1-B16A-00C0F0283628}", 14, -1 },
    { "Panel", "MSComctlLib.Panel", "{8E3867AB-8586-11D1-B16A-00C0F0283628}", 15, -1 },
    { "ProgressBar", "MSComctlLib.ProgCtrl.2", "{35053A22-8589-11D1-B16A-00C0F0283628}", 16, 17 },
    { "ProgressBar2", "MSComctlLib.ProgCtrl.2", "{A0E7BF67-8D30-4620-8825-7111714C7CAB}", 16, 17 },
    { "TreeView", "MSComctlLib.TreeCtrl.2", "{C74190B6-8589-11D1-B16A-00C0F0283628}", 18, 19 },
    { "TreeView2", "MSComctlLib.TreeCtrl.2", "{9181DC5F-E07D-418A-ACA6-8EEA1ECB8E9E}", 18, 19 },
    { "TreeView3", "MSComctlLib.TreeCtrl.2", "{95F0B3BE-E8AC-4995-9DCA-419849E06410}", 18, 19 },
    { "TreeView4", "MSComctlLib.TreeCtrl.2", "{DD2DBE12-F9F8-4E32-B087-DAD1DCEF0783}", 18, 19 },
    { "Nodes", "MSComctlLib.Nodes", "{0713E8C0-850A-101B-AFC0-4210102A8DA7}", 20, -1 },
    { "Node", "MSComctlLib.Node", "{C74190B9-8589-11D1-B16A-00C0F0283628}", 21, -1 },
    { "ListView", "MSComctlLib.ListViewCtrl.2", "{BDD1F04B-858B-11D1-B16A-00C0F0283628}", 22, 23 },
    { "ListView2", "MSComctlLib.ListViewCtrl.2", "{996BF5E0-8044-4650-ADEB-0B013914E99C}", 22, 23 },
    { "ListView3", "MSComctlLib.ListViewCtrl.2", "{979127D3-7D01-4FDE-AF65-A698091468AF}", 22, 23 },
    { "ListView4", "MSComctlLib.ListViewCtrl.2", "{CCDB0DF2-FD1A-4856-80BC-32929D8359B7}", 22, 23 },
    { "ListItems", "MSComctlLib.ListItems", "{BDD1F04D-858B-11D1-B16A-00C0F0283628}", 24, -1 },
    { "ListItem", "MSComctlLib.ListItem", "{BDD1F04F-858B-11D1-B16A-00C0F0283628}", 25, -1 },
    { "ColumnHeaders", "MSComctlLib.ColumnHeaders", "{0713E8C6-850A-101B-AFC0-4210102A8DA7}", 26, -1 },
    { "ColumnHeader", "MSComctlLib.ColumnHeader", "{BDD1F052-858B-11D1-B16A-00C0F0283628}", 27, -1 },
    { "ListSubItems", "MSComctlLib.ListSubItems", "{BDD1F054-858B-11D1-B16A-00C0F0283628}", 28, -1 },
    { "ListSubItem", "MSComctlLib.ListSubItem", "{BDD1F056-858B-11D1-B16A-00C0F0283628}", 29, -1 },
    { "ImageList", "MSComctlLib.ImageListCtrl.2", "{2C247F23-8591-11D1-B16A-00C0F0283628}", 30, 31 },
    { "ImageList2", "MSComctlLib.ImageListCtrl.2", "{F91CAF91-225B-43A7-BB9E-472F991FC402}", 30, 31 },
    { "ImageList3", "MSComctlLib.ImageListCtrl.2", "{556C2772-F1AD-4DE1-8456-BD6E8F66113B}", 30, 31 },
    { "ListImages", "MSComctlLib.ListImages", "{2C247F25-8591-11D1-B16A-00C0F0283628}", 32, -1 },
    { "ListImage", "MSComctlLib.ListImage", "{2C247F27-8591-11D1-B16A-00C0F0283628}", 33, -1 },
    { "Slider", "MSComctlLib.Slider.2", "{F08DF954-8592-11D1-B16A-00C0F0283628}", 34, 35 },
    { "Slider2", "MSComctlLib.Slider.2", "{0B314611-2C19-4AB4-8513-A6EEA569D3C4}", 34, 35 },
    { "Controls", "MSComctlLib.Controls", "{C8A3DC01-8593-11D1-B16A-00C0F0283628}", 36, -1 },
    { "ComboItem", "MSComctlLib.ComboItem", "{DD9DA661-8594-11D1-B16A-00C0F0283628}", 37, -1 },
    { "ComboItems", "MSComctlLib.ComboItems", "{DD9DA663-8594-11D1-B16A-00C0F0283628}", 38, -1 },
    { "ImageCombo", "MSComctlLib.ImageComboCtl.2", "{DD9DA666-8594-11D1-B16A-00C0F0283628}", 39, 40 },
    { "ImageCombo2", "MSComctlLib.ImageComboCtl.2", "{87DACC48-F1C5-4AF3-84BA-A2A72C2AB959}", 39, 40 },
};

static const BuiltinEnumMember kMSE_0[] = {
    { "ccNone", 0LL },
    { "ccFixedSingle", 1LL },
};

static const BuiltinEnumMember kMSE_1[] = {
    { "ccDefault", 0LL },
    { "ccArrow", 1LL },
    { "ccCross", 2LL },
    { "ccIBeam", 3LL },
    { "ccIcon", 4LL },
    { "ccSize", 5LL },
    { "ccSizeNESW", 6LL },
    { "ccSizeNS", 7LL },
    { "ccSizeNWSE", 8LL },
    { "ccSizeEW", 9LL },
    { "ccUpArrow", 10LL },
    { "ccHourglass", 11LL },
    { "ccNoDrop", 12LL },
    { "ccArrowHourglass", 13LL },
    { "ccArrowQuestion", 14LL },
    { "ccSizeAll", 15LL },
    { "ccCustom", 99LL },
};

static const BuiltinEnumMember kMSE_2[] = {
    { "ccFlat", 0LL },
    { "cc3D", 1LL },
};

static const BuiltinEnumMember kMSE_3[] = {
    { "vbFlat", 0LL },
    { "vb3D", 1LL },
};

static const BuiltinEnumMember kMSE_4[] = {
    { "ccScrollingStandard", 0LL },
    { "ccScrollingSmooth", 1LL },
};

static const BuiltinEnumMember kMSE_5[] = {
    { "ccOrientationHorizontal", 0LL },
    { "ccOrientationVertical", 1LL },
};

static const BuiltinEnumMember kMSE_6[] = {
    { "ccOLEDragManual", 0LL },
    { "ccOLEDragAutomatic", 1LL },
};

static const BuiltinEnumMember kMSE_7[] = {
    { "ccOLEDropNone", 0LL },
    { "ccOLEDropManual", 1LL },
};

static const BuiltinEnumMember kMSE_8[] = {
    { "ccEnter", 0LL },
    { "ccLeave", 1LL },
    { "ccOver", 2LL },
};

static const BuiltinEnumMember kMSE_9[] = {
    { "ccCFText", 1LL },
    { "ccCFBitmap", 2LL },
    { "ccCFMetafile", 3LL },
    { "ccCFDIB", 8LL },
    { "ccCFPalette", 9LL },
    { "ccCFEMetafile", 14LL },
    { "ccCFFiles", 15LL },
    { "ccCFRTF", -16639LL },
};

static const BuiltinEnumMember kMSE_10[] = {
    { "ccOLEDropEffectNone", 0LL },
    { "ccOLEDropEffectCopy", 1LL },
    { "ccOLEDropEffectMove", 2LL },
    { "ccOLEDropEffectScroll", -2147483648LL },
};

static const BuiltinEnumMember kMSE_11[] = {
    { "ccInvalidProcedureCall", 5LL },
    { "ccOutOfMemory", 7LL },
    { "ccTypeMismatch", 13LL },
    { "ccObjectVariableNotSet", 91LL },
    { "ccInvalidPropertyValue", 380LL },
    { "ccSetNotSupportedAtRuntime", 382LL },
    { "ccSetNotSupported", 383LL },
    { "ccSetNotPermitted", 387LL },
    { "ccGetNotSupported", 394LL },
    { "ccInvalidPicture", 481LL },
    { "ccInvalidObjectUse", 425LL },
    { "ccWrongClipboardFormat", 461LL },
    { "ccDataObjectLocked", 672LL },
    { "ccExpectedAnArgument", 673LL },
    { "ccRecursiveOleDrag", 674LL },
    { "ccFormatNotByteArray", 675LL },
    { "ccDataNotSetForFormat", 676LL },
    { "ccIndexOutOfBounds", 35600LL },
    { "ccElemNotFound", 35601LL },
    { "ccNonUniqueKey", 35602LL },
    { "ccInvalidKey", 35603LL },
    { "ccElemNotPartOfCollection", 35605LL },
    { "ccCollectionChangedDuringEnum", 35606LL },
    { "ccWouldIntroduceCycle", 35614LL },
    { "ccMissingRequiredArg", 35607LL },
    { "ccBadObjectReference", 35610LL },
    { "ccCircularReference", 35700LL },
    { "ccCol1MustBeLeftAligned", 35604LL },
    { "ccReadOnlyIfHasImages", 35611LL },
    { "ccImageListMustBeInitialized", 35613LL },
    { "ccNotSameSize", 35615LL },
    { "ccImageListLocked", 35617LL },
    { "ccMaxPanelsExceeded", 35616LL },
    { "ccMaxButtonsExceeded", 35619LL },
    { "ccInvalidSafeModeProcCall", 680LL },
};

static const BuiltinEnumMember kMSE_12[] = {
    { "tabJustified", 0LL },
    { "tabNonJustified", 1LL },
    { "tabFixed", 2LL },
};

static const BuiltinEnumMember kMSE_13[] = {
    { "tabTabs", 0LL },
    { "tabButtons", 1LL },
    { "tabFlatButtons", 2LL },
};

static const BuiltinEnumMember kMSE_14[] = {
    { "tabPlacementTop", 0LL },
    { "tabPlacementBottom", 1LL },
    { "tabPlacementLeft", 2LL },
    { "tabPlacementRight", 3LL },
};

static const BuiltinEnumMember kMSE_15[] = {
    { "tabTabStandard", 0LL },
    { "tabTabOpposite", 1LL },
};

static const BuiltinEnumMember kMSE_16[] = {
    { "tbrDefault", 0LL },
    { "tbrCheck", 1LL },
    { "tbrButtonGroup", 2LL },
    { "tbrSeparator", 3LL },
    { "tbrPlaceholder", 4LL },
    { "tbrDropdown", 5LL },
};

static const BuiltinEnumMember kMSE_17[] = {
    { "tbrUnpressed", 0LL },
    { "tbrPressed", 1LL },
};

static const BuiltinEnumMember kMSE_18[] = {
    { "tbrStandard", 0LL },
    { "tbrFlat", 1LL },
};

static const BuiltinEnumMember kMSE_19[] = {
    { "tbrTextAlignBottom", 0LL },
    { "tbrTextAlignRight", 1LL },
};

static const BuiltinEnumMember kMSE_20[] = {
    { "sbrNormal", 0LL },
    { "sbrSimple", 1LL },
};

static const BuiltinEnumMember kMSE_21[] = {
    { "sbrLeft", 0LL },
    { "sbrCenter", 1LL },
    { "sbrRight", 2LL },
};

static const BuiltinEnumMember kMSE_22[] = {
    { "sbrNoAutoSize", 0LL },
    { "sbrSpring", 1LL },
    { "sbrContents", 2LL },
};

static const BuiltinEnumMember kMSE_23[] = {
    { "sbrNoBevel", 0LL },
    { "sbrInset", 1LL },
    { "sbrRaised", 2LL },
};

static const BuiltinEnumMember kMSE_24[] = {
    { "sbrText", 0LL },
    { "sbrCaps", 1LL },
    { "sbrNum", 2LL },
    { "sbrIns", 3LL },
    { "sbrScrl", 4LL },
    { "sbrTime", 5LL },
    { "sbrDate", 6LL },
    { "sbrKana", 7LL },
};

static const BuiltinEnumMember kMSE_25[] = {
    { "tvwAutomatic", 0LL },
    { "tvwManual", 1LL },
};

static const BuiltinEnumMember kMSE_26[] = {
    { "tvwTreeLines", 0LL },
    { "tvwRootLines", 1LL },
};

static const BuiltinEnumMember kMSE_27[] = {
    { "tvwTextOnly", 0LL },
    { "tvwPictureText", 1LL },
    { "tvwPlusMinusText", 2LL },
    { "tvwPlusPictureText", 3LL },
    { "tvwTreelinesText", 4LL },
    { "tvwTreelinesPictureText", 5LL },
    { "tvwTreelinesPlusMinusText", 6LL },
    { "tvwTreelinesPlusMinusPictureText", 7LL },
};

static const BuiltinEnumMember kMSE_28[] = {
    { "tvwFirst", 0LL },
    { "tvwLast", 1LL },
    { "tvwNext", 2LL },
    { "tvwPrevious", 3LL },
    { "tvwChild", 4LL },
};

static const BuiltinEnumMember kMSE_29[] = {
    { "lvwTransparent", 0LL },
    { "lvwOpaque", 1LL },
};

static const BuiltinEnumMember kMSE_30[] = {
    { "lvwNone", 0LL },
    { "lvwAutoLeft", 1LL },
    { "lvwAutoTop", 2LL },
};

static const BuiltinEnumMember kMSE_31[] = {
    { "lvwTopLeft", 0LL },
    { "lvwTopRight", 1LL },
    { "lvwBottomLeft", 2LL },
    { "lvwBottomRight", 3LL },
    { "lvwCenter", 4LL },
    { "lvwTile", 5LL },
};

static const BuiltinEnumMember kMSE_32[] = {
    { "lvwAutomatic", 0LL },
    { "lvwManual", 1LL },
};

static const BuiltinEnumMember kMSE_33[] = {
    { "lvwAscending", 0LL },
    { "lvwDescending", 1LL },
};

static const BuiltinEnumMember kMSE_34[] = {
    { "lvwIcon", 0LL },
    { "lvwSmallIcon", 1LL },
    { "lvwList", 2LL },
    { "lvwReport", 3LL },
};

static const BuiltinEnumMember kMSE_35[] = {
    { "lvwColumnLeft", 0LL },
    { "lvwColumnRight", 1LL },
    { "lvwColumnCenter", 2LL },
};

static const BuiltinEnumMember kMSE_36[] = {
    { "lvwText", 0LL },
    { "lvwSubItem", 1LL },
    { "lvwTag", 2LL },
};

static const BuiltinEnumMember kMSE_37[] = {
    { "lvwWhole", 0LL },
    { "lvwPartial", 1LL },
};

static const BuiltinEnumMember kMSE_38[] = {
    { "imlNormal", 0LL },
    { "imlTransparent", 1LL },
    { "imlSelected", 2LL },
    { "imlFocus", 3LL },
};

static const BuiltinEnumMember kMSE_39[] = {
    { "sldBottomRight", 0LL },
    { "sldTopLeft", 1LL },
    { "sldBoth", 2LL },
    { "sldNoTicks", 3LL },
};

static const BuiltinEnumMember kMSE_40[] = {
    { "sldAboveLeft", 0LL },
    { "sldBelowRight", 1LL },
};

static const BuiltinEnumMember kMSE_41[] = {
    { "ImgCboDropdownCombo", 0LL },
    { "ImgCboSimpleCombo", 1LL },
    { "ImgCboDropdownList", 2LL },
};

static const BuiltinEnum kMscomctlEnums[] = {
    { "BorderStyleConstants", 2, kMSE_0 },
    { "MousePointerConstants", 17, kMSE_1 },
    { "AppearanceConstants", 2, kMSE_2 },
    { "VB4AppearanceConstants", 2, kMSE_3 },
    { "ScrollingConstants", 2, kMSE_4 },
    { "OrientationConstants", 2, kMSE_5 },
    { "OLEDragConstants", 2, kMSE_6 },
    { "OLEDropConstants", 2, kMSE_7 },
    { "DragOverConstants", 3, kMSE_8 },
    { "ClipBoardConstants", 8, kMSE_9 },
    { "OLEDropEffectConstants", 4, kMSE_10 },
    { "ErrorConstants", 35, kMSE_11 },
    { "TabWidthStyleConstants", 3, kMSE_12 },
    { "TabStyleConstants", 3, kMSE_13 },
    { "PlacementConstants", 4, kMSE_14 },
    { "TabSelStyleConstants", 2, kMSE_15 },
    { "ButtonStyleConstants", 6, kMSE_16 },
    { "ValueConstants", 2, kMSE_17 },
    { "ToolbarStyleConstants", 2, kMSE_18 },
    { "ToolbarTextAlignConstants", 2, kMSE_19 },
    { "SbarStyleConstants", 2, kMSE_20 },
    { "PanelAlignmentConstants", 3, kMSE_21 },
    { "PanelAutoSizeConstants", 3, kMSE_22 },
    { "PanelBevelConstants", 3, kMSE_23 },
    { "PanelStyleConstants", 8, kMSE_24 },
    { "LabelEditConstants", 2, kMSE_25 },
    { "TreeLineStyleConstants", 2, kMSE_26 },
    { "TreeStyleConstants", 8, kMSE_27 },
    { "TreeRelationshipConstants", 5, kMSE_28 },
    { "ListTextBackgroundConstants", 2, kMSE_29 },
    { "ListArrangeConstants", 3, kMSE_30 },
    { "ListPictureAlignmentConstants", 6, kMSE_31 },
    { "ListLabelEditConstants", 2, kMSE_32 },
    { "ListSortOrderConstants", 2, kMSE_33 },
    { "ListViewConstants", 4, kMSE_34 },
    { "ListColumnAlignmentConstants", 3, kMSE_35 },
    { "ListFindItemWhereConstants", 3, kMSE_36 },
    { "ListFindItemHowConstants", 2, kMSE_37 },
    { "ImageDrawConstants", 4, kMSE_38 },
    { "TickStyleConstants", 4, kMSE_39 },
    { "TextPositionConstants", 2, kMSE_40 },
    { "ImageComboStyleConstants", 3, kMSE_41 },
};

