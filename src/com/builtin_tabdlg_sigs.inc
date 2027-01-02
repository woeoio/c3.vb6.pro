// ============================================================
// 本文件是**生成物** —— 不要手改。
//
// 用途: TypeLibParser::registerBuiltinTabdlgTypelib() 的内建签名表。
//       没有注册/安装 TABCTL32.OCX 的机器上，VBP 的
//       Object={BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0; TABCTL32.OCX
//       仍拿到与真库完全相同的 coclass / 接口 / 成员 / 枚举 / 事件源。
//
// 来源: `C3.exe --typelib TABCTL32.OCX --dump-com-sigs TabDlg` 的输出,
//       再由 scripts\gen_builtin_tabdlg_sigs.ps1 机械转换。
//       生成时间: 2027-01-02 21:26:31
//       源库: C:\Program Files (x86)\VB6Mini\lib\microsoft\TABCTL32.OCX
//
// 64 位: ISSTabCtl.hWnd 为 OLE_HANDLE, 经 TypeLibParser::mapTypeDesc 投影为 LongPtr,
//         因此 hWnd 读写在 x86/x64 都是正确宽度。
//
// 验收: scripts\check_b1002_tabdlg_typelib.ps1 —— 同一份夹具在「默认」与
//       C3_TEST_NO_TABCTL_TLB=1 两种编译下，发出的 C 必须逐字节相同。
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
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_2_10[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "Font" },
};
static const BuiltinParam kMSP_2_12[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_2_14[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_2_16[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_2_18[] = {
    { "p0", Vb6Type::LongPtr, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_2_20[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_2_22[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_2_24[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_2_26[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_2_28[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_2_30[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "TabOrientationConstants" },
};
static const BuiltinParam kMSP_2_32[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "Picture" },
};
static const BuiltinParam kMSP_2_33[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "Picture" },
};
static const BuiltinParam kMSP_2_35[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_2_37[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_2_39[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "StyleConstants" },
};
static const BuiltinParam kMSP_2_41[] = {
    { "p0", Vb6Type::Single, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_2_43[] = {
    { "p0", Vb6Type::Single, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_2_45[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "MousePointerConstants" },
};
static const BuiltinParam kMSP_2_47[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "Picture" },
};
static const BuiltinParam kMSP_2_48[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "Picture" },
};
static const BuiltinParam kMSP_2_50[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "OLEDropConstants" },
};
static const BuiltinParam kMSP_2_52[] = {
    { "Index", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_2_53[] = {
    { "Index", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "p1", Vb6Type::Object, ComParamDir::In, false, "Picture" },
};
static const BuiltinParam kMSP_2_54[] = {
    { "Index", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "p1", Vb6Type::Object, ComParamDir::In, false, "Picture" },
};
static const BuiltinParam kMSP_2_55[] = {
    { "Index", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_2_56[] = {
    { "Index", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "p1", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_2_57[] = {
    { "sIndex", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_2_58[] = {
    { "sIndex", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "p1", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_2_59[] = {
    { "sIndex", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_2_60[] = {
    { "sIndex", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "p1", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinMember kMSM_2[] = {
    { "QueryInterface", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610612736, 7, 2, kMSP_2_0 },
    { "AddRef", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612737, 1, 0, nullptr },
    { "Release", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612738, 2, 0, nullptr },
    { "GetTypeInfoCount", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678272, 3, 1, kMSP_2_3 },
    { "GetTypeInfo", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678273, 4, 3, kMSP_2_4 },
    { "GetIDsOfNames", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610678274, 5, 5, kMSP_2_5 },
    { "Invoke", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678275, 6, 8, kMSP_2_6 },
    { "BackColor", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, -501, 7, 0, nullptr },
    { "BackColor", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -501, 8, 1, kMSP_2_8 },
    { "Font", ComMemberKind::PropertyGet, Vb6Type::Object, "Font", -512, 9, 0, nullptr },
    { "Font", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, -512, 10, 1, kMSP_2_10 },
    { "ForeColor", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, -513, 11, 0, nullptr },
    { "ForeColor", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -513, 12, 1, kMSP_2_12 },
    { "Caption", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, -518, 13, 0, nullptr },
    { "Caption", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -518, 14, 1, kMSP_2_14 },
    { "Enabled", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, -514, 15, 0, nullptr },
    { "Enabled", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -514, 16, 1, kMSP_2_16 },
    { "hWnd", ComMemberKind::PropertyGet, Vb6Type::LongPtr, nullptr, -515, 17, 0, nullptr },
    { "hWnd", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -515, 18, 1, kMSP_2_18 },
    { "_Tab", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 0, 19, 0, nullptr },
    { "_Tab", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 0, 20, 1, kMSP_2_20 },
    { "TabsPerRow", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 1, 21, 0, nullptr },
    { "TabsPerRow", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1, 22, 1, kMSP_2_22 },
    { "Tabs", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 2, 23, 0, nullptr },
    { "Tabs", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 2, 24, 1, kMSP_2_24 },
    { "Rows", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 3, 25, 0, nullptr },
    { "Rows", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 3, 26, 1, kMSP_2_26 },
    { "Tab", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 4, 27, 0, nullptr },
    { "Tab", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 4, 28, 1, kMSP_2_28 },
    { "TabOrientation", ComMemberKind::PropertyGet, Vb6Type::Long, "TabOrientationConstants", 5, 29, 0, nullptr },
    { "TabOrientation", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 5, 30, 1, kMSP_2_30 },
    { "Picture", ComMemberKind::PropertyGet, Vb6Type::Object, "Picture", 6, 31, 0, nullptr },
    { "Picture", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 6, 32, 1, kMSP_2_32 },
    { "Picture", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 6, 33, 1, kMSP_2_33 },
    { "ShowFocusRect", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 7, 34, 0, nullptr },
    { "ShowFocusRect", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 7, 35, 1, kMSP_2_35 },
    { "WordWrap", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 8, 36, 0, nullptr },
    { "WordWrap", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 8, 37, 1, kMSP_2_37 },
    { "Style", ComMemberKind::PropertyGet, Vb6Type::Long, "StyleConstants", 9, 38, 0, nullptr },
    { "Style", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 9, 39, 1, kMSP_2_39 },
    { "TabHeight", ComMemberKind::PropertyGet, Vb6Type::Single, nullptr, 10, 40, 0, nullptr },
    { "TabHeight", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 10, 41, 1, kMSP_2_41 },
    { "TabMaxWidth", ComMemberKind::PropertyGet, Vb6Type::Single, nullptr, 11, 42, 0, nullptr },
    { "TabMaxWidth", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 11, 43, 1, kMSP_2_43 },
    { "MousePointer", ComMemberKind::PropertyGet, Vb6Type::Long, "MousePointerConstants", 12, 44, 0, nullptr },
    { "MousePointer", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 12, 45, 1, kMSP_2_45 },
    { "MouseIcon", ComMemberKind::PropertyGet, Vb6Type::Object, "Picture", 13, 46, 0, nullptr },
    { "MouseIcon", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 13, 47, 1, kMSP_2_47 },
    { "MouseIcon", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 13, 48, 1, kMSP_2_48 },
    { "OLEDropMode", ComMemberKind::PropertyGet, Vb6Type::Long, "OLEDropConstants", 1551, 49, 0, nullptr },
    { "OLEDropMode", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1551, 50, 1, kMSP_2_50 },
    { "OLEDrag", ComMemberKind::Method, Vb6Type::Empty, nullptr, 1552, 51, 0, nullptr },
    { "TabPicture", ComMemberKind::PropertyGet, Vb6Type::Object, "Picture", 14, 52, 1, kMSP_2_52 },
    { "TabPicture", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 14, 53, 2, kMSP_2_53 },
    { "TabPicture", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 14, 54, 2, kMSP_2_54 },
    { "TabVisible", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 15, 55, 1, kMSP_2_55 },
    { "TabVisible", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 15, 56, 2, kMSP_2_56 },
    { "TabEnabled", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 16, 57, 1, kMSP_2_57 },
    { "TabEnabled", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 16, 58, 2, kMSP_2_58 },
    { "TabCaption", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 17, 59, 1, kMSP_2_59 },
    { "TabCaption", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 17, 60, 2, kMSP_2_60 },
    { "AboutBox", ComMemberKind::Method, Vb6Type::Empty, nullptr, -552, 61, 0, nullptr },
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
    { "X", Vb6Type::Long, ComParamDir::In, false, "" },
    { "Y", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_3_5[] = {
    { "Button", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "X", Vb6Type::Long, ComParamDir::In, false, "" },
    { "Y", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_3_6[] = {
    { "Button", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "X", Vb6Type::Long, ComParamDir::In, false, "" },
    { "Y", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_3_7[] = {
    { "PreviousTab", Vb6Type::Integer, ComParamDir::In, false, "" },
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
    { "X", Vb6Type::Single, ComParamDir::InOut, false, "" },
    { "Y", Vb6Type::Single, ComParamDir::InOut, false, "" },
    { "State", Vb6Type::Integer, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_3_13[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
    { "Button", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "X", Vb6Type::Single, ComParamDir::InOut, false, "" },
    { "Y", Vb6Type::Single, ComParamDir::InOut, false, "" },
};
static const BuiltinMember kMSM_3[] = {
    { "DblClick", ComMemberKind::Method, Vb6Type::Empty, nullptr, -601, 7, 0, nullptr },
    { "KeyDown", ComMemberKind::Method, Vb6Type::Empty, nullptr, -602, 8, 2, kMSP_3_1 },
    { "KeyPress", ComMemberKind::Method, Vb6Type::Empty, nullptr, -603, 9, 1, kMSP_3_2 },
    { "KeyUp", ComMemberKind::Method, Vb6Type::Empty, nullptr, -604, 10, 2, kMSP_3_3 },
    { "MouseDown", ComMemberKind::Method, Vb6Type::Empty, nullptr, -605, 11, 4, kMSP_3_4 },
    { "MouseMove", ComMemberKind::Method, Vb6Type::Empty, nullptr, -606, 12, 4, kMSP_3_5 },
    { "MouseUp", ComMemberKind::Method, Vb6Type::Empty, nullptr, -607, 13, 4, kMSP_3_6 },
    { "Click", ComMemberKind::Method, Vb6Type::Empty, nullptr, -600, 14, 1, kMSP_3_7 },
    { "OLEStartDrag", ComMemberKind::Method, Vb6Type::Long, nullptr, 1550, 15, 2, kMSP_3_8 },
    { "OLEGiveFeedback", ComMemberKind::Method, Vb6Type::Boolean, nullptr, 1551, 16, 2, kMSP_3_9 },
    { "OLESetData", ComMemberKind::Method, Vb6Type::Integer, nullptr, 1552, 17, 2, kMSP_3_10 },
    { "OLECompleteDrag", ComMemberKind::Method, Vb6Type::Long, nullptr, 1553, 18, 1, kMSP_3_11 },
    { "OLEDragOver", ComMemberKind::Method, Vb6Type::Integer, nullptr, 1554, 19, 7, kMSP_3_12 },
    { "OLEDragDrop", ComMemberKind::Method, Vb6Type::Single, nullptr, 1555, 20, 6, kMSP_3_13 },
};

static const BuiltinIface kTabdlgIfaces[] = {
    { "IVBDataObject", "{2334D2B1-713E-11CF-8AE5-00AA00C00905}", "", "", true, true, 12, kMSM_0 },
    { "IVBDataObjectFiles", "{2334D2B3-713E-11CF-8AE5-00AA00C00905}", "item", "Item", true, true, 13, kMSM_1 },
    { "ISSTabCtl", "{2A4FCCB0-DFF1-11CF-8E74-00A0C90F26F8}", "_tab", "_Tab", true, true, 62, kMSM_2 },
    { "DSSTabCtlEvents", "{BDC217C7-ED16-11CD-956C-0000C04E4C0A}", "", "", false, true, 14, kMSM_3 },
};

static const BuiltinClass kTabdlgClasses[] = {
    { "DataObject", "TabDlg.DataObject", "{2334D2B2-713E-11CF-8AE5-00AA00C00905}", 0, -1 },
    { "DataObjectFiles", "TabDlg.DataObjectFiles", "{2334D2B4-713E-11CF-8AE5-00AA00C00905}", 1, -1 },
    { "SSTab", "TabDlg.SSTab.1", "{BDC217C5-ED16-11CD-956C-0000C04E4C0A}", 2, 3 },
    { "SSTab2", "TabDlg.SSTab.1", "{942085FD-8AEE-465F-ADD7-5E7AA28F8C14}", 2, 3 },
};

static const BuiltinEnumMember kMSE_0[] = {
    { "ssOLEDropNone", 0LL },
    { "ssOLEDropManual", 1LL },
};

static const BuiltinEnumMember kMSE_1[] = {
    { "ssEnter", 0LL },
    { "ssLeave", 1LL },
    { "ssOver", 2LL },
};

static const BuiltinEnumMember kMSE_2[] = {
    { "ssCFText", 1LL },
    { "ssCFBitmap", 2LL },
    { "ssCFMetafile", 3LL },
    { "ssCFDIB", 8LL },
    { "ssCFPalette", 9LL },
    { "ssCFEMetafile", 14LL },
    { "ssCFFiles", 15LL },
    { "ssCFRTF", -16639LL },
};

static const BuiltinEnumMember kMSE_3[] = {
    { "ssOLEDropEffectNone", 0LL },
    { "ssOLEDropEffectCopy", 1LL },
    { "ssOLEDropEffectMove", 2LL },
    { "ssOLEDropEffectScroll", -2147483648LL },
};

static const BuiltinEnumMember kMSE_4[] = {
    { "ssOutOfMemory", 7LL },
    { "ssInvalidPropertyValue", 380LL },
    { "ssSetNotSupported", 383LL },
    { "ssGetNotSupported", 394LL },
    { "ssBadIndex", 381LL },
    { "ssInvalidPicture", 481LL },
    { "ssDataObjectLocked", 672LL },
    { "ssExpectedAnArgument", 673LL },
    { "ssInvalidProcedureCall", 5LL },
    { "ssInvalidObjectUse", 425LL },
    { "ssWrongClipboardFormat", 461LL },
    { "ssRecursiveOleDrag", 674LL },
    { "ssFormatNotByteArray", 675LL },
    { "ssDataNotSetForFormat", 676LL },
};

static const BuiltinEnumMember kMSE_5[] = {
    { "ssDefault", 0LL },
    { "ssArrow", 1LL },
    { "ssCross", 2LL },
    { "ssIBeam", 3LL },
    { "ssIcon", 4LL },
    { "ssSize", 5LL },
    { "ssSizeNESW", 6LL },
    { "ssSizeNS", 7LL },
    { "ssSizeNWSE", 8LL },
    { "ssSizeEW", 9LL },
    { "ssUpArrow", 10LL },
    { "ssHourglass", 11LL },
    { "ssNoDrop", 12LL },
    { "ssArrowHourglass", 13LL },
    { "ssArrowQuestion", 14LL },
    { "ssSizeAll", 15LL },
    { "ssCustom", 99LL },
};

static const BuiltinEnumMember kMSE_6[] = {
    { "ssTabOrientationTop", 0LL },
    { "ssTabOrientationBottom", 1LL },
    { "ssTabOrientationLeft", 2LL },
    { "ssTabOrientationRight", 3LL },
};

static const BuiltinEnumMember kMSE_7[] = {
    { "ssStyleTabbedDialog", 0LL },
    { "ssStylePropertyPage", 1LL },
};

static const BuiltinEnum kTabdlgEnums[] = {
    { "OLEDropConstants", 2, kMSE_0 },
    { "DragOverConstants", 3, kMSE_1 },
    { "ClipBoardConstants", 8, kMSE_2 },
    { "OLEDropEffectConstants", 4, kMSE_3 },
    { "ErrorConstants", 14, kMSE_4 },
    { "MousePointerConstants", 17, kMSE_5 },
    { "TabOrientationConstants", 4, kMSE_6 },
    { "StyleConstants", 2, kMSE_7 },
};

