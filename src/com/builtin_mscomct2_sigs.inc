// ============================================================
// 本文件是**生成物** —— 不要手改。
//
// 用途: TypeLibParser::registerBuiltinMscomct2Typelib() 的内建签名表。
//       没有注册/安装 MSCOMCT2.OCX 的机器上，VBP 的
//       Object={86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0; MSCOMCT2.OCX
//       仍拿到与真库完全相同的 coclass / 接口 / 成员 / 枚举 / 事件源。
//
// 来源: `C3.exe --typelib MSCOMCT2.OCX --dump-com-sigs MSComCtl2` 的输出,
//       再由 scripts\gen_builtin_mscomct2_sigs.ps1 机械转换。
//       生成时间: 2027-01-02 22:06:50
//       源库: C:\Program Files (x86)\VB6Mini\lib\microsoft\MSCOMCT2.OCX
//
// 64 位: IAnimation/IUpDown/IMonthView/IDTPicker/IFlatSB 的 hWnd 为 OLE_HANDLE,
//         经 TypeLibParser::mapTypeDesc 投影为 LongPtr(共 8 槽), x86/x64 宽度正确。
//
// 验收: scripts\check_b1003_mscomct2_typelib.ps1 —— 同一份夹具在「默认」与
//       C3_TEST_NO_MSCOMCT2_TLB=1 两种编译下，发出的 C 必须逐字节相同。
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
static const BuiltinParam kMSP_2_7[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_2_9[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "BackStyleConstants" },
};
static const BuiltinParam kMSP_2_11[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_2_13[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_2_16[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_2_19[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "OLEDropConstants" },
};
static const BuiltinParam kMSP_2_21[] = {
    { "bstrFilename", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_2_22[] = {
    { "varRepeatCount", Vb6Type::Variant, ComParamDir::In, true, "" },
    { "varStartFrame", Vb6Type::Variant, ComParamDir::In, true, "" },
    { "varEndFrame", Vb6Type::Variant, ComParamDir::In, true, "" },
};
static const BuiltinMember kMSM_2[] = {
    { "QueryInterface", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610612736, 7, 2, kMSP_2_0 },
    { "AddRef", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612737, 1, 0, nullptr },
    { "Release", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612738, 2, 0, nullptr },
    { "GetTypeInfoCount", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678272, 3, 1, kMSP_2_3 },
    { "GetTypeInfo", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678273, 4, 3, kMSP_2_4 },
    { "GetIDsOfNames", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610678274, 5, 5, kMSP_2_5 },
    { "Invoke", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678275, 6, 8, kMSP_2_6 },
    { "AutoPlay", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1, 7, 1, kMSP_2_7 },
    { "AutoPlay", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 1, 8, 0, nullptr },
    { "BackStyle", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 2, 9, 1, kMSP_2_9 },
    { "BackStyle", ComMemberKind::PropertyGet, Vb6Type::Long, "BackStyleConstants", 2, 10, 0, nullptr },
    { "Center", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 3, 11, 1, kMSP_2_11 },
    { "Center", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 3, 12, 0, nullptr },
    { "Enabled", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -514, 13, 1, kMSP_2_13 },
    { "Enabled", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, -514, 14, 0, nullptr },
    { "hWnd", ComMemberKind::PropertyGet, Vb6Type::LongPtr, nullptr, -515, 15, 0, nullptr },
    { "BackColor", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -501, 16, 1, kMSP_2_16 },
    { "BackColor", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, -501, 17, 0, nullptr },
    { "OLEDropMode", ComMemberKind::PropertyGet, Vb6Type::Long, "OLEDropConstants", 1551, 18, 0, nullptr },
    { "OLEDropMode", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1551, 19, 1, kMSP_2_19 },
    { "Close", ComMemberKind::Method, Vb6Type::Empty, nullptr, 4, 20, 0, nullptr },
    { "Open", ComMemberKind::Method, Vb6Type::Empty, nullptr, 5, 21, 1, kMSP_2_21 },
    { "Play", ComMemberKind::Method, Vb6Type::Empty, nullptr, 6, 22, 3, kMSP_2_22 },
    { "Stop", ComMemberKind::Method, Vb6Type::Empty, nullptr, 7, 23, 0, nullptr },
    { "AboutBox", ComMemberKind::Method, Vb6Type::Empty, nullptr, -552, 24, 0, nullptr },
    { "OLEDrag", ComMemberKind::Method, Vb6Type::Empty, nullptr, 1552, 25, 0, nullptr },
};

static const BuiltinParam kMSP_3_2[] = {
    { "Button", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "x", Vb6Type::Long, ComParamDir::In, false, "" },
    { "y", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_3_3[] = {
    { "Button", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "x", Vb6Type::Long, ComParamDir::In, false, "" },
    { "y", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_3_4[] = {
    { "Button", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "x", Vb6Type::Long, ComParamDir::In, false, "" },
    { "y", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_3_5[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "AllowedEffects", Vb6Type::Long, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_3_6[] = {
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
    { "DefaultCursors", Vb6Type::Boolean, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_3_7[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "DataFormat", Vb6Type::Integer, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_3_8[] = {
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_3_9[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
    { "Button", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "x", Vb6Type::Single, ComParamDir::InOut, false, "" },
    { "y", Vb6Type::Single, ComParamDir::InOut, false, "" },
    { "State", Vb6Type::Integer, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_3_10[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
    { "Button", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "x", Vb6Type::Single, ComParamDir::InOut, false, "" },
    { "y", Vb6Type::Single, ComParamDir::InOut, false, "" },
};
static const BuiltinMember kMSM_3[] = {
    { "Click", ComMemberKind::Method, Vb6Type::Empty, nullptr, -600, 7, 0, nullptr },
    { "DblClick", ComMemberKind::Method, Vb6Type::Empty, nullptr, -601, 8, 0, nullptr },
    { "MouseDown", ComMemberKind::Method, Vb6Type::Empty, nullptr, -605, 9, 4, kMSP_3_2 },
    { "MouseMove", ComMemberKind::Method, Vb6Type::Empty, nullptr, -606, 10, 4, kMSP_3_3 },
    { "MouseUp", ComMemberKind::Method, Vb6Type::Empty, nullptr, -607, 11, 4, kMSP_3_4 },
    { "OLEStartDrag", ComMemberKind::Method, Vb6Type::Long, nullptr, 1550, 12, 2, kMSP_3_5 },
    { "OLEGiveFeedback", ComMemberKind::Method, Vb6Type::Boolean, nullptr, 1551, 13, 2, kMSP_3_6 },
    { "OLESetData", ComMemberKind::Method, Vb6Type::Integer, nullptr, 1552, 14, 2, kMSP_3_7 },
    { "OLECompleteDrag", ComMemberKind::Method, Vb6Type::Long, nullptr, 1553, 15, 1, kMSP_3_8 },
    { "OLEDragOver", ComMemberKind::Method, Vb6Type::Integer, nullptr, 1554, 16, 7, kMSP_3_9 },
    { "OLEDragDrop", ComMemberKind::Method, Vb6Type::Single, nullptr, 1555, 17, 6, kMSP_3_10 },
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
static const BuiltinParam kMSP_4_7[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_4_9[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_4_11[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "AlignmentConstants" },
};
static const BuiltinParam kMSP_4_13[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_4_15[] = {
    { "p0", Vb6Type::Variant, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_4_16[] = {
    { "p0", Vb6Type::Variant, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_4_18[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_4_20[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_4_22[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_4_24[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "OrientationConstants" },
};
static const BuiltinParam kMSP_4_26[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_4_28[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_4_30[] = {
    { "p0", Vb6Type::Variant, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_4_32[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_4_36[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "OLEDropConstants" },
};
static const BuiltinMember kMSM_4[] = {
    { "QueryInterface", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610612736, 7, 2, kMSP_4_0 },
    { "AddRef", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612737, 1, 0, nullptr },
    { "Release", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612738, 2, 0, nullptr },
    { "GetTypeInfoCount", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678272, 3, 1, kMSP_4_3 },
    { "GetTypeInfo", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678273, 4, 3, kMSP_4_4 },
    { "GetIDsOfNames", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610678274, 5, 5, kMSP_4_5 },
    { "Invoke", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678275, 6, 8, kMSP_4_6 },
    { "Value", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 0, 7, 1, kMSP_4_7 },
    { "Value", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, 0, 8, 0, nullptr },
    { "Acceleration", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1, 9, 1, kMSP_4_9 },
    { "Acceleration", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 1, 10, 0, nullptr },
    { "Alignment", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 2, 11, 1, kMSP_4_11 },
    { "Alignment", ComMemberKind::PropertyGet, Vb6Type::Long, "AlignmentConstants", 2, 12, 0, nullptr },
    { "AutoBuddy", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 3, 13, 1, kMSP_4_13 },
    { "AutoBuddy", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 3, 14, 0, nullptr },
    { "BuddyControl", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 4, 15, 1, kMSP_4_15 },
    { "BuddyControl", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 4, 16, 1, kMSP_4_16 },
    { "BuddyControl", ComMemberKind::PropertyGet, Vb6Type::Variant, nullptr, 4, 17, 0, nullptr },
    { "Increment", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 5, 18, 1, kMSP_4_18 },
    { "Increment", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, 5, 19, 0, nullptr },
    { "Max", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 6, 20, 1, kMSP_4_20 },
    { "Max", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, 6, 21, 0, nullptr },
    { "Min", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 7, 22, 1, kMSP_4_22 },
    { "Min", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, 7, 23, 0, nullptr },
    { "Orientation", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 8, 24, 1, kMSP_4_24 },
    { "Orientation", ComMemberKind::PropertyGet, Vb6Type::Long, "OrientationConstants", 8, 25, 0, nullptr },
    { "SyncBuddy", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 9, 26, 1, kMSP_4_26 },
    { "SyncBuddy", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 9, 27, 0, nullptr },
    { "Wrap", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 10, 28, 1, kMSP_4_28 },
    { "Wrap", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 10, 29, 0, nullptr },
    { "BuddyProperty", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 11, 30, 1, kMSP_4_30 },
    { "BuddyProperty", ComMemberKind::PropertyGet, Vb6Type::Variant, nullptr, 11, 31, 0, nullptr },
    { "Enabled", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -514, 32, 1, kMSP_4_32 },
    { "Enabled", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, -514, 33, 0, nullptr },
    { "hWnd", ComMemberKind::PropertyGet, Vb6Type::LongPtr, nullptr, -515, 34, 0, nullptr },
    { "OLEDropMode", ComMemberKind::PropertyGet, Vb6Type::Long, "OLEDropConstants", 1551, 35, 0, nullptr },
    { "OLEDropMode", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1551, 36, 1, kMSP_4_36 },
    { "AboutBox", ComMemberKind::Method, Vb6Type::Empty, nullptr, -552, 37, 0, nullptr },
    { "OLEDrag", ComMemberKind::Method, Vb6Type::Empty, nullptr, 1552, 38, 0, nullptr },
};

static const BuiltinParam kMSP_5_3[] = {
    { "Button", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "x", Vb6Type::Long, ComParamDir::In, false, "" },
    { "y", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_5_4[] = {
    { "Button", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "x", Vb6Type::Long, ComParamDir::In, false, "" },
    { "y", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_5_5[] = {
    { "Button", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "x", Vb6Type::Long, ComParamDir::In, false, "" },
    { "y", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_5_6[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "AllowedEffects", Vb6Type::Long, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_5_7[] = {
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
    { "DefaultCursors", Vb6Type::Boolean, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_5_8[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "DataFormat", Vb6Type::Integer, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_5_9[] = {
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_5_10[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
    { "Button", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "x", Vb6Type::Single, ComParamDir::InOut, false, "" },
    { "y", Vb6Type::Single, ComParamDir::InOut, false, "" },
    { "State", Vb6Type::Integer, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_5_11[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
    { "Button", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "x", Vb6Type::Single, ComParamDir::InOut, false, "" },
    { "y", Vb6Type::Single, ComParamDir::InOut, false, "" },
};
static const BuiltinMember kMSM_5[] = {
    { "Change", ComMemberKind::Method, Vb6Type::Empty, nullptr, 1, 7, 0, nullptr },
    { "DownClick", ComMemberKind::Method, Vb6Type::Empty, nullptr, 2, 8, 0, nullptr },
    { "UpClick", ComMemberKind::Method, Vb6Type::Empty, nullptr, 3, 9, 0, nullptr },
    { "MouseDown", ComMemberKind::Method, Vb6Type::Empty, nullptr, -605, 10, 4, kMSP_5_3 },
    { "MouseMove", ComMemberKind::Method, Vb6Type::Empty, nullptr, -606, 11, 4, kMSP_5_4 },
    { "MouseUp", ComMemberKind::Method, Vb6Type::Empty, nullptr, -607, 12, 4, kMSP_5_5 },
    { "OLEStartDrag", ComMemberKind::Method, Vb6Type::Long, nullptr, 1550, 13, 2, kMSP_5_6 },
    { "OLEGiveFeedback", ComMemberKind::Method, Vb6Type::Boolean, nullptr, 1551, 14, 2, kMSP_5_7 },
    { "OLESetData", ComMemberKind::Method, Vb6Type::Integer, nullptr, 1552, 15, 2, kMSP_5_8 },
    { "OLECompleteDrag", ComMemberKind::Method, Vb6Type::Long, nullptr, 1553, 16, 1, kMSP_5_9 },
    { "OLEDragOver", ComMemberKind::Method, Vb6Type::Integer, nullptr, 1554, 17, 7, kMSP_5_10 },
    { "OLEDragDrop", ComMemberKind::Method, Vb6Type::Single, nullptr, 1555, 18, 6, kMSP_5_11 },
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
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_12[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "BorderStyleConstants" },
};
static const BuiltinParam kMSP_6_14[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_15[] = {
    { "dateIndex", Vb6Type::Date, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_16[] = {
    { "dateIndex", Vb6Type::Date, ComParamDir::In, false, "" },
    { "p1", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_18[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "DayConstants" },
};
static const BuiltinParam kMSP_6_20[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_22[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "Font" },
};
static const BuiltinParam kMSP_6_23[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "Font" },
};
static const BuiltinParam kMSP_6_25[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_27[] = {
    { "p0", Vb6Type::LongPtr, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_29[] = {
    { "p0", Vb6Type::Date, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_31[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_33[] = {
    { "p0", Vb6Type::Date, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_35[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "MonthConstants" },
};
static const BuiltinParam kMSP_6_37[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_39[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_41[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_43[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "Picture" },
};
static const BuiltinParam kMSP_6_44[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "Picture" },
};
static const BuiltinParam kMSP_6_46[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "MousePointerConstants" },
};
static const BuiltinParam kMSP_6_48[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_50[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "OLEDropConstants" },
};
static const BuiltinParam kMSP_6_52[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_54[] = {
    { "p0", Vb6Type::Date, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_56[] = {
    { "p0", Vb6Type::Date, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_58[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_60[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_62[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "DayConstants" },
};
static const BuiltinParam kMSP_6_64[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_66[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_68[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_70[] = {
    { "p0", Vb6Type::Date, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_72[] = {
    { "p0", Vb6Type::Date, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_73[] = {
    { "sIndex", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_74[] = {
    { "sIndex", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "p1", Vb6Type::Date, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_76[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_78[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_6_80[] = {
    { "Rows", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Columns", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Width", Vb6Type::Single, ComParamDir::Out, false, "" },
    { "Height", Vb6Type::Single, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_6_81[] = {
    { "x", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "y", Vb6Type::Variant, ComParamDir::In, false, "" },
    { "Date", Vb6Type::Date, ComParamDir::Out, false, "" },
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
    { "BackColor", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, -501, 9, 0, nullptr },
    { "BackColor", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -501, 10, 1, kMSP_6_10 },
    { "BorderStyle", ComMemberKind::PropertyGet, Vb6Type::Long, "BorderStyleConstants", -504, 11, 0, nullptr },
    { "BorderStyle", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -504, 12, 1, kMSP_6_12 },
    { "Day", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 1, 13, 0, nullptr },
    { "Day", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1, 14, 1, kMSP_6_14 },
    { "DayBold", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 2, 15, 1, kMSP_6_15 },
    { "DayBold", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 2, 16, 2, kMSP_6_16 },
    { "DayOfWeek", ComMemberKind::PropertyGet, Vb6Type::Long, "DayConstants", 3, 17, 0, nullptr },
    { "DayOfWeek", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 3, 18, 1, kMSP_6_18 },
    { "Enabled", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, -514, 19, 0, nullptr },
    { "Enabled", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -514, 20, 1, kMSP_6_20 },
    { "Font", ComMemberKind::PropertyGet, Vb6Type::Object, "Font", -512, 21, 0, nullptr },
    { "Font", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -512, 22, 1, kMSP_6_22 },
    { "Font", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, -512, 23, 1, kMSP_6_23 },
    { "ForeColor", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, -513, 24, 0, nullptr },
    { "ForeColor", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -513, 25, 1, kMSP_6_25 },
    { "hWnd", ComMemberKind::PropertyGet, Vb6Type::LongPtr, nullptr, -515, 26, 0, nullptr },
    { "hWnd", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -515, 27, 1, kMSP_6_27 },
    { "MaxDate", ComMemberKind::PropertyGet, Vb6Type::Date, nullptr, 4, 28, 0, nullptr },
    { "MaxDate", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 4, 29, 1, kMSP_6_29 },
    { "MaxSelCount", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 5, 30, 0, nullptr },
    { "MaxSelCount", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 5, 31, 1, kMSP_6_31 },
    { "MinDate", ComMemberKind::PropertyGet, Vb6Type::Date, nullptr, 6, 32, 0, nullptr },
    { "MinDate", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 6, 33, 1, kMSP_6_33 },
    { "Month", ComMemberKind::PropertyGet, Vb6Type::Long, "MonthConstants", 7, 34, 0, nullptr },
    { "Month", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 7, 35, 1, kMSP_6_35 },
    { "MonthBackColor", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, 8, 36, 0, nullptr },
    { "MonthBackColor", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 8, 37, 1, kMSP_6_37 },
    { "MonthColumns", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 9, 38, 0, nullptr },
    { "MonthColumns", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 9, 39, 1, kMSP_6_39 },
    { "MonthRows", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 10, 40, 0, nullptr },
    { "MonthRows", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 10, 41, 1, kMSP_6_41 },
    { "MouseIcon", ComMemberKind::PropertyGet, Vb6Type::Object, "Picture", 11, 42, 0, nullptr },
    { "MouseIcon", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 11, 43, 1, kMSP_6_43 },
    { "MouseIcon", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 11, 44, 1, kMSP_6_44 },
    { "MousePointer", ComMemberKind::PropertyGet, Vb6Type::Long, "MousePointerConstants", 12, 45, 0, nullptr },
    { "MousePointer", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 12, 46, 1, kMSP_6_46 },
    { "MultiSelect", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 13, 47, 0, nullptr },
    { "MultiSelect", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 13, 48, 1, kMSP_6_48 },
    { "OLEDropMode", ComMemberKind::PropertyGet, Vb6Type::Long, "OLEDropConstants", 1551, 49, 0, nullptr },
    { "OLEDropMode", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1551, 50, 1, kMSP_6_50 },
    { "ScrollRate", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 14, 51, 0, nullptr },
    { "ScrollRate", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 14, 52, 1, kMSP_6_52 },
    { "SelEnd", ComMemberKind::PropertyGet, Vb6Type::Date, nullptr, 15, 53, 0, nullptr },
    { "SelEnd", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 15, 54, 1, kMSP_6_54 },
    { "SelStart", ComMemberKind::PropertyGet, Vb6Type::Date, nullptr, 16, 55, 0, nullptr },
    { "SelStart", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 16, 56, 1, kMSP_6_56 },
    { "ShowToday", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 17, 57, 0, nullptr },
    { "ShowToday", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 17, 58, 1, kMSP_6_58 },
    { "ShowWeekNumbers", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 18, 59, 0, nullptr },
    { "ShowWeekNumbers", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 18, 60, 1, kMSP_6_60 },
    { "StartOfWeek", ComMemberKind::PropertyGet, Vb6Type::Long, "DayConstants", 19, 61, 0, nullptr },
    { "StartOfWeek", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 19, 62, 1, kMSP_6_62 },
    { "TitleBackColor", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, 20, 63, 0, nullptr },
    { "TitleBackColor", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 20, 64, 1, kMSP_6_64 },
    { "TitleForeColor", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, 21, 65, 0, nullptr },
    { "TitleForeColor", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 21, 66, 1, kMSP_6_66 },
    { "TrailingForeColor", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, 22, 67, 0, nullptr },
    { "TrailingForeColor", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 22, 68, 1, kMSP_6_68 },
    { "Value", ComMemberKind::PropertyGet, Vb6Type::Date, nullptr, 23, 69, 0, nullptr },
    { "Value", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 23, 70, 1, kMSP_6_70 },
    { "_Value", ComMemberKind::PropertyGet, Vb6Type::Date, nullptr, 0, 71, 0, nullptr },
    { "_Value", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 0, 72, 1, kMSP_6_72 },
    { "VisibleDays", ComMemberKind::PropertyGet, Vb6Type::Date, nullptr, 24, 73, 1, kMSP_6_73 },
    { "VisibleDays", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 24, 74, 2, kMSP_6_74 },
    { "Week", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 25, 75, 0, nullptr },
    { "Week", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 25, 76, 1, kMSP_6_76 },
    { "Year", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 26, 77, 0, nullptr },
    { "Year", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 26, 78, 1, kMSP_6_78 },
    { "AboutBox", ComMemberKind::Method, Vb6Type::Empty, nullptr, -552, 79, 0, nullptr },
    { "ComputeControlSize", ComMemberKind::Method, Vb6Type::Single, nullptr, 28, 80, 4, kMSP_6_80 },
    { "HitTest", ComMemberKind::Method, Vb6Type::Long, "MonthViewHitTestAreas", 27, 81, 3, kMSP_6_81 },
    { "OLEDrag", ComMemberKind::Method, Vb6Type::Empty, nullptr, 1552, 82, 0, nullptr },
    { "Refresh", ComMemberKind::Method, Vb6Type::Empty, nullptr, -550, 83, 0, nullptr },
};

static const BuiltinParam kMSP_7_0[] = {
    { "DateClicked", Vb6Type::Date, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_7_1[] = {
    { "DateDblClicked", Vb6Type::Date, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_7_2[] = {
    { "StartDate", Vb6Type::Date, ComParamDir::In, false, "" },
    { "Count", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "State", Vb6Type::Unknown, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_7_3[] = {
    { "StartDate", Vb6Type::Date, ComParamDir::In, false, "" },
    { "EndDate", Vb6Type::Date, ComParamDir::In, false, "" },
    { "Cancel", Vb6Type::Boolean, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_7_6[] = {
    { "KeyCode", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_7_7[] = {
    { "KeyCode", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_7_8[] = {
    { "KeyAscii", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_7_9[] = {
    { "Button", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "x", Vb6Type::Long, ComParamDir::In, false, "" },
    { "y", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_7_10[] = {
    { "Button", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "x", Vb6Type::Long, ComParamDir::In, false, "" },
    { "y", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_7_11[] = {
    { "Button", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "x", Vb6Type::Long, ComParamDir::In, false, "" },
    { "y", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_7_12[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "AllowedEffects", Vb6Type::Long, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_7_13[] = {
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
    { "DefaultCursors", Vb6Type::Boolean, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_7_14[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "DataFormat", Vb6Type::Integer, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_7_15[] = {
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_7_16[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
    { "Button", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "x", Vb6Type::Single, ComParamDir::InOut, false, "" },
    { "y", Vb6Type::Single, ComParamDir::InOut, false, "" },
    { "State", Vb6Type::Integer, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_7_17[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
    { "Button", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "x", Vb6Type::Single, ComParamDir::InOut, false, "" },
    { "y", Vb6Type::Single, ComParamDir::InOut, false, "" },
};
static const BuiltinMember kMSM_7[] = {
    { "DateClick", ComMemberKind::Method, Vb6Type::Empty, nullptr, 1, 7, 1, kMSP_7_0 },
    { "DateDblClick", ComMemberKind::Method, Vb6Type::Empty, nullptr, 2, 8, 1, kMSP_7_1 },
    { "GetDayBold", ComMemberKind::Method, Vb6Type::Unknown, nullptr, 3, 9, 3, kMSP_7_2 },
    { "SelChange", ComMemberKind::Method, Vb6Type::Boolean, nullptr, 4, 10, 3, kMSP_7_3 },
    { "Click", ComMemberKind::Method, Vb6Type::Empty, nullptr, -600, 11, 0, nullptr },
    { "DblClick", ComMemberKind::Method, Vb6Type::Empty, nullptr, -601, 12, 0, nullptr },
    { "KeyDown", ComMemberKind::Method, Vb6Type::Empty, nullptr, -602, 13, 2, kMSP_7_6 },
    { "KeyUp", ComMemberKind::Method, Vb6Type::Empty, nullptr, -604, 14, 2, kMSP_7_7 },
    { "KeyPress", ComMemberKind::Method, Vb6Type::Empty, nullptr, -603, 15, 1, kMSP_7_8 },
    { "MouseDown", ComMemberKind::Method, Vb6Type::Empty, nullptr, -605, 16, 4, kMSP_7_9 },
    { "MouseMove", ComMemberKind::Method, Vb6Type::Empty, nullptr, -606, 17, 4, kMSP_7_10 },
    { "MouseUp", ComMemberKind::Method, Vb6Type::Empty, nullptr, -607, 18, 4, kMSP_7_11 },
    { "OLEStartDrag", ComMemberKind::Method, Vb6Type::Long, nullptr, 1550, 19, 2, kMSP_7_12 },
    { "OLEGiveFeedback", ComMemberKind::Method, Vb6Type::Boolean, nullptr, 1551, 20, 2, kMSP_7_13 },
    { "OLESetData", ComMemberKind::Method, Vb6Type::Integer, nullptr, 1552, 21, 2, kMSP_7_14 },
    { "OLECompleteDrag", ComMemberKind::Method, Vb6Type::Long, nullptr, 1553, 22, 1, kMSP_7_15 },
    { "OLEDragOver", ComMemberKind::Method, Vb6Type::Integer, nullptr, 1554, 23, 7, kMSP_7_16 },
    { "OLEDragDrop", ComMemberKind::Method, Vb6Type::Single, nullptr, 1555, 24, 6, kMSP_7_17 },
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
    { "p0", Vb6Type::Long, ComParamDir::In, false, "FormatConstants" },
};
static const BuiltinParam kMSP_8_10[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_8_12[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_8_14[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_8_16[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_8_18[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_8_20[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_8_22[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_8_24[] = {
    { "p0", Vb6Type::Variant, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_8_26[] = {
    { "p0", Vb6Type::Variant, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_8_28[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_8_30[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "Font" },
};
static const BuiltinParam kMSP_8_31[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "Font" },
};
static const BuiltinParam kMSP_8_33[] = {
    { "p0", Vb6Type::Variant, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_8_35[] = {
    { "p0", Vb6Type::LongPtr, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_8_37[] = {
    { "p0", Vb6Type::Date, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_8_39[] = {
    { "p0", Vb6Type::Date, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_8_41[] = {
    { "p0", Vb6Type::Variant, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_8_43[] = {
    { "p0", Vb6Type::Variant, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_8_45[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "Picture" },
};
static const BuiltinParam kMSP_8_46[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "Picture" },
};
static const BuiltinParam kMSP_8_48[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "MousePointerConstants" },
};
static const BuiltinParam kMSP_8_50[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "OLEDropConstants" },
};
static const BuiltinParam kMSP_8_52[] = {
    { "p0", Vb6Type::Variant, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_8_54[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_8_56[] = {
    { "p0", Vb6Type::Variant, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_8_58[] = {
    { "p0", Vb6Type::Variant, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_8_60[] = {
    { "p0", Vb6Type::Variant, ComParamDir::In, false, "" },
};
static const BuiltinMember kMSM_8[] = {
    { "QueryInterface", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610612736, 7, 2, kMSP_8_0 },
    { "AddRef", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612737, 1, 0, nullptr },
    { "Release", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612738, 2, 0, nullptr },
    { "GetTypeInfoCount", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678272, 3, 1, kMSP_8_3 },
    { "GetTypeInfo", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678273, 4, 3, kMSP_8_4 },
    { "GetIDsOfNames", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610678274, 5, 5, kMSP_8_5 },
    { "Invoke", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678275, 6, 8, kMSP_8_6 },
    { "Format", ComMemberKind::PropertyGet, Vb6Type::Long, "FormatConstants", 10, 7, 0, nullptr },
    { "Format", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 10, 8, 1, kMSP_8_8 },
    { "CalendarBackColor", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, 1, 9, 0, nullptr },
    { "CalendarBackColor", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1, 10, 1, kMSP_8_10 },
    { "CalendarForeColor", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, 2, 11, 0, nullptr },
    { "CalendarForeColor", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 2, 12, 1, kMSP_8_12 },
    { "CalendarTitleBackColor", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, 3, 13, 0, nullptr },
    { "CalendarTitleBackColor", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 3, 14, 1, kMSP_8_14 },
    { "CalendarTitleForeColor", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, 4, 15, 0, nullptr },
    { "CalendarTitleForeColor", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 4, 16, 1, kMSP_8_16 },
    { "CalendarTrailingForeColor", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, 5, 17, 0, nullptr },
    { "CalendarTrailingForeColor", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 5, 18, 1, kMSP_8_18 },
    { "CheckBox", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 6, 19, 0, nullptr },
    { "CheckBox", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 6, 20, 1, kMSP_8_20 },
    { "CustomFormat", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 7, 21, 0, nullptr },
    { "CustomFormat", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 7, 22, 1, kMSP_8_22 },
    { "Day", ComMemberKind::PropertyGet, Vb6Type::Variant, nullptr, 8, 23, 0, nullptr },
    { "Day", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 8, 24, 1, kMSP_8_24 },
    { "DayOfWeek", ComMemberKind::PropertyGet, Vb6Type::Variant, nullptr, 9, 25, 0, nullptr },
    { "DayOfWeek", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 9, 26, 1, kMSP_8_26 },
    { "Enabled", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, -514, 27, 0, nullptr },
    { "Enabled", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -514, 28, 1, kMSP_8_28 },
    { "Font", ComMemberKind::PropertyGet, Vb6Type::Object, "Font", -512, 29, 0, nullptr },
    { "Font", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -512, 30, 1, kMSP_8_30 },
    { "Font", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, -512, 31, 1, kMSP_8_31 },
    { "Hour", ComMemberKind::PropertyGet, Vb6Type::Variant, nullptr, 11, 32, 0, nullptr },
    { "Hour", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 11, 33, 1, kMSP_8_33 },
    { "hWnd", ComMemberKind::PropertyGet, Vb6Type::LongPtr, nullptr, -515, 34, 0, nullptr },
    { "hWnd", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -515, 35, 1, kMSP_8_35 },
    { "MaxDate", ComMemberKind::PropertyGet, Vb6Type::Date, nullptr, 12, 36, 0, nullptr },
    { "MaxDate", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 12, 37, 1, kMSP_8_37 },
    { "MinDate", ComMemberKind::PropertyGet, Vb6Type::Date, nullptr, 13, 38, 0, nullptr },
    { "MinDate", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 13, 39, 1, kMSP_8_39 },
    { "Minute", ComMemberKind::PropertyGet, Vb6Type::Variant, nullptr, 14, 40, 0, nullptr },
    { "Minute", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 14, 41, 1, kMSP_8_41 },
    { "Month", ComMemberKind::PropertyGet, Vb6Type::Variant, nullptr, 15, 42, 0, nullptr },
    { "Month", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 15, 43, 1, kMSP_8_43 },
    { "MouseIcon", ComMemberKind::PropertyGet, Vb6Type::Object, "Picture", 16, 44, 0, nullptr },
    { "MouseIcon", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 16, 45, 1, kMSP_8_45 },
    { "MouseIcon", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 16, 46, 1, kMSP_8_46 },
    { "MousePointer", ComMemberKind::PropertyGet, Vb6Type::Long, "MousePointerConstants", 17, 47, 0, nullptr },
    { "MousePointer", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 17, 48, 1, kMSP_8_48 },
    { "OLEDropMode", ComMemberKind::PropertyGet, Vb6Type::Long, "OLEDropConstants", 1551, 49, 0, nullptr },
    { "OLEDropMode", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1551, 50, 1, kMSP_8_50 },
    { "Second", ComMemberKind::PropertyGet, Vb6Type::Variant, nullptr, 18, 51, 0, nullptr },
    { "Second", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 18, 52, 1, kMSP_8_52 },
    { "UpDown", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 19, 53, 0, nullptr },
    { "UpDown", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 19, 54, 1, kMSP_8_54 },
    { "Value", ComMemberKind::PropertyGet, Vb6Type::Variant, nullptr, 20, 55, 0, nullptr },
    { "Value", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 20, 56, 1, kMSP_8_56 },
    { "_Value", ComMemberKind::PropertyGet, Vb6Type::Variant, nullptr, 0, 57, 0, nullptr },
    { "_Value", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 0, 58, 1, kMSP_8_58 },
    { "Year", ComMemberKind::PropertyGet, Vb6Type::Variant, nullptr, 21, 59, 0, nullptr },
    { "Year", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 21, 60, 1, kMSP_8_60 },
    { "AboutBox", ComMemberKind::Method, Vb6Type::Empty, nullptr, -552, 61, 0, nullptr },
    { "OLEDrag", ComMemberKind::Method, Vb6Type::Empty, nullptr, 1552, 62, 0, nullptr },
    { "Refresh", ComMemberKind::Method, Vb6Type::Empty, nullptr, -550, 63, 0, nullptr },
};

static const BuiltinParam kMSP_9_0[] = {
    { "KeyCode", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "CallbackField", Vb6Type::String, ComParamDir::In, false, "" },
    { "CallbackDate", Vb6Type::Date, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_9_4[] = {
    { "CallbackField", Vb6Type::String, ComParamDir::In, false, "" },
    { "FormattedString", Vb6Type::String, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_9_5[] = {
    { "CallbackField", Vb6Type::String, ComParamDir::In, false, "" },
    { "Size", Vb6Type::Integer, ComParamDir::Out, false, "" },
};
static const BuiltinParam kMSP_9_8[] = {
    { "KeyCode", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_9_9[] = {
    { "KeyCode", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_9_10[] = {
    { "KeyAscii", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_9_11[] = {
    { "Button", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "x", Vb6Type::Long, ComParamDir::In, false, "" },
    { "y", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_9_12[] = {
    { "Button", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "x", Vb6Type::Long, ComParamDir::In, false, "" },
    { "y", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_9_13[] = {
    { "Button", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::In, false, "" },
    { "x", Vb6Type::Long, ComParamDir::In, false, "" },
    { "y", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_9_14[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "AllowedEffects", Vb6Type::Long, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_9_15[] = {
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
    { "DefaultCursors", Vb6Type::Boolean, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_9_16[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "DataFormat", Vb6Type::Integer, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_9_17[] = {
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_9_18[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
    { "Button", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "x", Vb6Type::Single, ComParamDir::InOut, false, "" },
    { "y", Vb6Type::Single, ComParamDir::InOut, false, "" },
    { "State", Vb6Type::Integer, ComParamDir::InOut, false, "" },
};
static const BuiltinParam kMSP_9_19[] = {
    { "Data", Vb6Type::Object, ComParamDir::InOut, false, "" },
    { "Effect", Vb6Type::Long, ComParamDir::InOut, false, "" },
    { "Button", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "Shift", Vb6Type::Integer, ComParamDir::InOut, false, "" },
    { "x", Vb6Type::Single, ComParamDir::InOut, false, "" },
    { "y", Vb6Type::Single, ComParamDir::InOut, false, "" },
};
static const BuiltinMember kMSM_9[] = {
    { "CallbackKeyDown", ComMemberKind::Method, Vb6Type::Date, nullptr, 1, 7, 4, kMSP_9_0 },
    { "Change", ComMemberKind::Method, Vb6Type::Empty, nullptr, 2, 8, 0, nullptr },
    { "CloseUp", ComMemberKind::Method, Vb6Type::Empty, nullptr, 3, 9, 0, nullptr },
    { "DropDown", ComMemberKind::Method, Vb6Type::Empty, nullptr, 4, 10, 0, nullptr },
    { "Format", ComMemberKind::Method, Vb6Type::String, nullptr, 5, 11, 2, kMSP_9_4 },
    { "FormatSize", ComMemberKind::Method, Vb6Type::Integer, nullptr, 6, 12, 2, kMSP_9_5 },
    { "Click", ComMemberKind::Method, Vb6Type::Empty, nullptr, -600, 13, 0, nullptr },
    { "DblClick", ComMemberKind::Method, Vb6Type::Empty, nullptr, -601, 14, 0, nullptr },
    { "KeyDown", ComMemberKind::Method, Vb6Type::Empty, nullptr, -602, 15, 2, kMSP_9_8 },
    { "KeyUp", ComMemberKind::Method, Vb6Type::Empty, nullptr, -604, 16, 2, kMSP_9_9 },
    { "KeyPress", ComMemberKind::Method, Vb6Type::Empty, nullptr, -603, 17, 1, kMSP_9_10 },
    { "MouseDown", ComMemberKind::Method, Vb6Type::Empty, nullptr, -605, 18, 4, kMSP_9_11 },
    { "MouseMove", ComMemberKind::Method, Vb6Type::Empty, nullptr, -606, 19, 4, kMSP_9_12 },
    { "MouseUp", ComMemberKind::Method, Vb6Type::Empty, nullptr, -607, 20, 4, kMSP_9_13 },
    { "OLEStartDrag", ComMemberKind::Method, Vb6Type::Long, nullptr, 1550, 21, 2, kMSP_9_14 },
    { "OLEGiveFeedback", ComMemberKind::Method, Vb6Type::Boolean, nullptr, 1551, 22, 2, kMSP_9_15 },
    { "OLESetData", ComMemberKind::Method, Vb6Type::Integer, nullptr, 1552, 23, 2, kMSP_9_16 },
    { "OLECompleteDrag", ComMemberKind::Method, Vb6Type::Long, nullptr, 1553, 24, 1, kMSP_9_17 },
    { "OLEDragOver", ComMemberKind::Method, Vb6Type::Integer, nullptr, 1554, 25, 7, kMSP_9_18 },
    { "OLEDragDrop", ComMemberKind::Method, Vb6Type::Single, nullptr, 1555, 26, 6, kMSP_9_19 },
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
    { "p0", Vb6Type::Long, ComParamDir::In, false, "FlatScrollBarAppearanceConstants" },
};
static const BuiltinParam kMSP_10_10[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "ArrowsConstants" },
};
static const BuiltinParam kMSP_10_12[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_10_14[] = {
    { "p0", Vb6Type::LongPtr, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_10_16[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_10_18[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_10_20[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_10_22[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "Picture" },
};
static const BuiltinParam kMSP_10_23[] = {
    { "p0", Vb6Type::Object, ComParamDir::In, false, "Picture" },
};
static const BuiltinParam kMSP_10_25[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "MousePointerConstants" },
};
static const BuiltinParam kMSP_10_27[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "OrientationConstants" },
};
static const BuiltinParam kMSP_10_29[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_10_31[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_10_33[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinMember kMSM_10[] = {
    { "QueryInterface", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610612736, 7, 2, kMSP_10_0 },
    { "AddRef", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612737, 1, 0, nullptr },
    { "Release", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612738, 2, 0, nullptr },
    { "GetTypeInfoCount", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678272, 3, 1, kMSP_10_3 },
    { "GetTypeInfo", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678273, 4, 3, kMSP_10_4 },
    { "GetIDsOfNames", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610678274, 5, 5, kMSP_10_5 },
    { "Invoke", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678275, 6, 8, kMSP_10_6 },
    { "Appearance", ComMemberKind::PropertyGet, Vb6Type::Long, "FlatScrollBarAppearanceConstants", 1, 7, 0, nullptr },
    { "Appearance", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1, 8, 1, kMSP_10_8 },
    { "Arrows", ComMemberKind::PropertyGet, Vb6Type::Long, "ArrowsConstants", 2, 9, 0, nullptr },
    { "Arrows", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 2, 10, 1, kMSP_10_10 },
    { "Enabled", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, -514, 11, 0, nullptr },
    { "Enabled", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -514, 12, 1, kMSP_10_12 },
    { "hWnd", ComMemberKind::PropertyGet, Vb6Type::LongPtr, nullptr, -515, 13, 0, nullptr },
    { "hWnd", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, -515, 14, 1, kMSP_10_14 },
    { "LargeChange", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 3, 15, 0, nullptr },
    { "LargeChange", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 3, 16, 1, kMSP_10_16 },
    { "Min", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 4, 17, 0, nullptr },
    { "Min", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 4, 18, 1, kMSP_10_18 },
    { "Max", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 5, 19, 0, nullptr },
    { "Max", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 5, 20, 1, kMSP_10_20 },
    { "MouseIcon", ComMemberKind::PropertyGet, Vb6Type::Object, "Picture", 6, 21, 0, nullptr },
    { "MouseIcon", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 6, 22, 1, kMSP_10_22 },
    { "MouseIcon", ComMemberKind::PropertyPutRef, Vb6Type::Empty, nullptr, 6, 23, 1, kMSP_10_23 },
    { "MousePointer", ComMemberKind::PropertyGet, Vb6Type::Long, "MousePointerConstants", 7, 24, 0, nullptr },
    { "MousePointer", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 7, 25, 1, kMSP_10_25 },
    { "Orientation", ComMemberKind::PropertyGet, Vb6Type::Long, "OrientationConstants", 8, 26, 0, nullptr },
    { "Orientation", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 8, 27, 1, kMSP_10_27 },
    { "SmallChange", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 9, 28, 0, nullptr },
    { "SmallChange", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 9, 29, 1, kMSP_10_29 },
    { "Value", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 10, 30, 0, nullptr },
    { "Value", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 10, 31, 1, kMSP_10_31 },
    { "_Value", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 0, 32, 0, nullptr },
    { "_Value", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 0, 33, 1, kMSP_10_33 },
    { "AboutBox", ComMemberKind::Method, Vb6Type::Empty, nullptr, -552, 34, 0, nullptr },
    { "Refresh", ComMemberKind::Method, Vb6Type::Empty, nullptr, -550, 35, 0, nullptr },
};

static const BuiltinMember kMSM_11[] = {
    { "Change", ComMemberKind::Method, Vb6Type::Empty, nullptr, 1, 7, 0, nullptr },
    { "Scroll", ComMemberKind::Method, Vb6Type::Empty, nullptr, 2, 8, 0, nullptr },
};

static const BuiltinIface kMscomct2Ifaces[] = {
    { "IVBDataObject", "{2334D2B1-713E-11CF-8AE5-00AA00C00905}", "", "", true, true, 12, kMSM_0 },
    { "IVBDataObjectFiles", "{2334D2B3-713E-11CF-8AE5-00AA00C00905}", "item", "Item", true, true, 13, kMSM_1 },
    { "IAnimation", "{B09DE713-87C1-11D1-8BE3-0000F8754DA1}", "", "", true, true, 26, kMSM_2 },
    { "DAnimationEvents", "{B09DE714-87C1-11D1-8BE3-0000F8754DA1}", "", "", false, true, 11, kMSM_3 },
    { "IUpDown", "{603C7E7E-87C2-11D1-8BE3-0000F8754DA1}", "value", "Value", true, true, 39, kMSM_4 },
    { "DUpDownEvents", "{603C7E7F-87C2-11D1-8BE3-0000F8754DA1}", "", "", false, true, 12, kMSM_5 },
    { "IMonthView", "{232E4565-87C3-11D1-8BE3-0000F8754DA1}", "_value", "_Value", true, true, 84, kMSM_6 },
    { "DMonthViewEvents", "{232E4569-87C3-11D1-8BE3-0000F8754DA1}", "", "", false, true, 18, kMSM_7 },
    { "IDTPicker", "{20DD1B9B-87C4-11D1-8BE3-0000F8754DA1}", "_value", "_Value", true, true, 64, kMSM_8 },
    { "DDTPickerEvents", "{20DD1B9D-87C4-11D1-8BE3-0000F8754DA1}", "", "", false, true, 20, kMSM_9 },
    { "IFlatSB", "{FE387538-44A3-11D1-B5B7-0000C09000C4}", "_value", "_Value", true, true, 36, kMSM_10 },
    { "DFlatSBEvents", "{FE387539-44A3-11D1-B5B7-0000C09000C4}", "", "", false, true, 2, kMSM_11 },
};

static const BuiltinClass kMscomct2Classes[] = {
    { "DataObject", "MSComCtl2.DataObject", "{2334D2B2-713E-11CF-8AE5-00AA00C00905}", 0, -1 },
    { "DataObjectFiles", "MSComCtl2.DataObjectFiles", "{2334D2B4-713E-11CF-8AE5-00AA00C00905}", 1, -1 },
    { "Animation", "MSComCtl2.Animation.2", "{B09DE715-87C1-11D1-8BE3-0000F8754DA1}", 2, 3 },
    { "Animation2", "MSComCtl2.Animation.2", "{1906F94F-8256-480A-8CDF-60821592CB4B}", 2, 3 },
    { "Animation3", "MSComCtl2.Animation.2", "{3D8152C1-0CFD-4968-9684-794046886E31}", 2, 3 },
    { "UpDown", "MSComCtl2.UpDown.2", "{603C7E80-87C2-11D1-8BE3-0000F8754DA1}", 4, 5 },
    { "UpDown2", "MSComCtl2.UpDown.2", "{CEDFFAFD-3C2F-4552-9FD3-3DC4299057FD}", 4, 5 },
    { "MonthView", "MSComCtl2.MonthView.2", "{232E456A-87C3-11D1-8BE3-0000F8754DA1}", 6, 7 },
    { "MonthView2", "MSComCtl2.MonthView.2", "{F1651457-356D-4CA2-989D-701606A4C828}", 6, 7 },
    { "DTPicker", "MSComCtl2.DTPicker.2", "{20DD1B9E-87C4-11D1-8BE3-0000F8754DA1}", 8, 9 },
    { "DTPicker2", "MSComCtl2.DTPicker.2", "{4D588145-A84B-4100-85D7-FD2EA1D19831}", 8, 9 },
    { "FlatScrollBar", "MSComCtl2.FlatScrollBar.2", "{FE38753A-44A3-11D1-B5B7-0000C09000C4}", 10, 11 },
    { "FlatScrollBar2", "MSComCtl2.FlatScrollBar.2", "{CFA7636D-CAA1-4F18-868F-8720624C8B86}", 10, 11 },
};

static const BuiltinEnumMember kMSE_0[] = {
    { "cc2OLEDropNone", 0LL },
    { "cc2OLEDropManual", 1LL },
};

static const BuiltinEnumMember kMSE_1[] = {
    { "cc2Enter", 0LL },
    { "cc2Leave", 1LL },
    { "cc2Over", 2LL },
};

static const BuiltinEnumMember kMSE_2[] = {
    { "cc2CFText", 1LL },
    { "cc2CFBitmap", 2LL },
    { "cc2CFMetafile", 3LL },
    { "cc2CFDIB", 8LL },
    { "cc2CFPalette", 9LL },
    { "cc2CFEMetafile", 14LL },
    { "cc2CFFiles", 15LL },
    { "cc2CFRTF", -16639LL },
};

static const BuiltinEnumMember kMSE_3[] = {
    { "cc2OLEDropEffectNone", 0LL },
    { "cc2OLEDropEffectCopy", 1LL },
    { "cc2OLEDropEffectMove", 2LL },
    { "cc2OLEDropEffectScroll", -2147483648LL },
};

static const BuiltinEnumMember kMSE_4[] = {
    { "cc2BadFileNameOrNumber", 52LL },
    { "cc2FileNotFound", 53LL },
    { "cc2InvalidPropertyValue", 380LL },
    { "cc2SetNotSupportedAtRuntime", 382LL },
    { "cc2SetNotSupported", 383LL },
    { "cc2GetNotSupported", 394LL },
    { "cc2DataObjectLocked", 672LL },
    { "cc2ExpectedAnArgument", 673LL },
    { "cc2InvalidProcedureCall", 5LL },
    { "cc2InvalidObjectUse", 425LL },
    { "cc2WrongClipboardFormat", 461LL },
    { "cc2RecursiveOleDrag", 674LL },
    { "cc2FormatNotByteArray", 675LL },
    { "cc2DataNotSetForFormat", 676LL },
    { "cc2InconsistentObject", 35750LL },
    { "cc2ErrorDuringSet", 35751LL },
    { "cc2ErrorOpeningVideo", 35752LL },
    { "cc2ErrorPlayingVideo", 35753LL },
    { "cc2VideoNotOpen", 35755LL },
    { "cc2ErrorStoppingVideo", 35757LL },
    { "cc2ErrorClosingVideo", 35758LL },
    { "cc2CantStopAutoPlay", 35759LL },
    { "cc2NoValidBuddyCtl", 35754LL },
    { "cc2AutoBuddyNotSet", 35756LL },
    { "cc2BuddyNotASibling", 35760LL },
    { "cc2NoUpDownAsBuddy", 35761LL },
    { "cc2InvalidRange", 35770LL },
    { "cc2InvalidMaxDate", 35771LL },
    { "cc2InvalidMinDate", 35772LL },
    { "cc2DateOutOfRange", 35773LL },
    { "cc2InvalidMaxDateMin", 35774LL },
    { "cc2InvalidMinDateMax", 35775LL },
    { "cc2InvalidRowColValue", 35776LL },
    { "cc2InvalidRowColTotal", 35777LL },
    { "cc2MonthViewError", 35778LL },
    { "cc2SetDayMultiSelectOn", 35779LL },
    { "cc2SetDayOfWeekMultiSelectOn", 35780LL },
    { "cc2SetMonthMultiSelectOn", 35781LL },
    { "cc2SetWeekMultiSelectOn", 35782LL },
    { "cc2SetYearMultiSelectOn", 35783LL },
    { "cc2SetMaxSelCountMultiSelectOff", 35784LL },
    { "cc2SetSelEndMultiSelectOff", 35785LL },
    { "cc2SetSelStartMultiSelectOff", 35786LL },
    { "cc2NullValueNotAllowed", 35787LL },
    { "cc2DTPickerError", 35788LL },
    { "cc2ScrollValueOutOfRange", 35789LL },
};

static const BuiltinEnumMember kMSE_5[] = {
    { "cc2Flat", 0LL },
    { "cc23D", 1LL },
};

static const BuiltinEnumMember kMSE_6[] = {
    { "cc2None", 0LL },
    { "cc2FixedSingle", 1LL },
};

static const BuiltinEnumMember kMSE_7[] = {
    { "cc2Default", 0LL },
    { "cc2Arrow", 1LL },
    { "cc2Cross", 2LL },
    { "cc2IBeam", 3LL },
    { "cc2Icon", 4LL },
    { "cc2Size", 5LL },
    { "cc2SizeNESW", 6LL },
    { "cc2SizeNS", 7LL },
    { "cc2SizeNWSE", 8LL },
    { "cc2SizeEW", 9LL },
    { "cc2UpArrow", 10LL },
    { "cc2Hourglass", 11LL },
    { "cc2NoDrop", 12LL },
    { "cc2ArrowHourglass", 13LL },
    { "cc2ArrowQuestion", 14LL },
    { "cc2SizeAll", 15LL },
    { "cc2Custom", 99LL },
};

static const BuiltinEnumMember kMSE_8[] = {
    { "cc2OrientationVertical", 0LL },
    { "cc2OrientationHorizontal", 1LL },
};

static const BuiltinEnumMember kMSE_9[] = {
    { "cc2BackstyleTransparent", 0LL },
    { "cc2BackstyleOpaque", 1LL },
};

static const BuiltinEnumMember kMSE_10[] = {
    { "cc2AlignmentLeft", 0LL },
    { "cc2AlignmentRight", 1LL },
};

static const BuiltinEnumMember kMSE_11[] = {
    { "mvwSunday", 1LL },
    { "mvwMonday", 2LL },
    { "mvwTuesday", 3LL },
    { "mvwWednesday", 4LL },
    { "mvwThursday", 5LL },
    { "mvwFriday", 6LL },
    { "mvwSaturday", 7LL },
};

static const BuiltinEnumMember kMSE_12[] = {
    { "mvwJanuary", 1LL },
    { "mvwFebruary", 2LL },
    { "mvwMarch", 3LL },
    { "mvwApril", 4LL },
    { "mvwMay", 5LL },
    { "mvwJune", 6LL },
    { "mvwJuly", 7LL },
    { "mvwAugust", 8LL },
    { "mvwSeptember", 9LL },
    { "mvwOctober", 10LL },
    { "mvwNovember", 11LL },
    { "mvwDecember", 12LL },
};

static const BuiltinEnumMember kMSE_13[] = {
    { "mvwCalendarBack", 0LL },
    { "mvwCalendarDate", 1LL },
    { "mvwCalendarDateNext", 2LL },
    { "mvwCalendarDatePrev", 3LL },
    { "mvwCalendarDay", 4LL },
    { "mvwCalendarWeekNum", 5LL },
    { "mvwNoWhere", 6LL },
    { "mvwTitleBack", 7LL },
    { "mvwTitleBtnNext", 8LL },
    { "mvwTitleBtnPrev", 9LL },
    { "mvwTitleMonth", 10LL },
    { "mvwTitleYear", 11LL },
    { "mvwTodayLink", 12LL },
};

static const BuiltinEnumMember kMSE_14[] = {
    { "dtpLongDate", 0LL },
    { "dtpShortDate", 1LL },
    { "dtpTime", 2LL },
    { "dtpCustom", 3LL },
};

static const BuiltinEnumMember kMSE_15[] = {
    { "fsb3D", 0LL },
    { "fsbFlat", 1LL },
    { "fsbTrack3D", 2LL },
};

static const BuiltinEnumMember kMSE_16[] = {
    { "cc2Both", 0LL },
    { "cc2LeftUp", 1LL },
    { "cc2RightDown", 2LL },
};

static const BuiltinEnum kMscomct2Enums[] = {
    { "OLEDropConstants", 2, kMSE_0 },
    { "DragOverConstants", 3, kMSE_1 },
    { "ClipBoardConstants", 8, kMSE_2 },
    { "OLEDropEffectConstants", 4, kMSE_3 },
    { "ErrorConstants", 46, kMSE_4 },
    { "AppearanceConstants", 2, kMSE_5 },
    { "BorderStyleConstants", 2, kMSE_6 },
    { "MousePointerConstants", 17, kMSE_7 },
    { "OrientationConstants", 2, kMSE_8 },
    { "BackStyleConstants", 2, kMSE_9 },
    { "AlignmentConstants", 2, kMSE_10 },
    { "DayConstants", 7, kMSE_11 },
    { "MonthConstants", 12, kMSE_12 },
    { "MonthViewHitTestAreas", 13, kMSE_13 },
    { "FormatConstants", 4, kMSE_14 },
    { "FlatScrollBarAppearanceConstants", 3, kMSE_15 },
    { "ArrowsConstants", 3, kMSE_16 },
};

