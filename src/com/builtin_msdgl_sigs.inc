// ============================================================
// 本文件是**生成物** —— 不要手改。
//
// 用途: TypeLibParser::registerBuiltinMsdglTypelib() 的内建签名表。
//       没有注册/安装 COMDLG32.OCX 的机器上，VBP 的
//       Object={F9043C85-F6F2-101A-A3C9-08002B2F49FB}#1.2#0; COMDLG32.OCX
//       仍拿到与真库完全相同的 coclass / 接口 / 成员 / 枚举 / 事件源。
//
// 来源: `C3.exe --typelib COMDLG32.OCX --dump-com-sigs MSComDlg` 的输出,
//       再由 scripts\gen_builtin_msdgl_sigs.ps1 机械转换。
//       生成时间: 2027-01-02 20:39:30
//       源库: C:\Program Files (x86)\VB6Mini\lib\microsoft\COMDLG32.OCX
//
// 64 位: 本库无 OLE_HANDLE 句柄成员；接口/成员/枚举签名与真库 dump 逐行一致。
//
// 验收: scripts\check_b1001_msdgl_typelib.ps1 —— 同一份夹具在「默认」与
//       C3_TEST_NO_COMDLG_TLB=1 两种编译下，发出的 C 必须逐字节相同。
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
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_0_10[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_0_12[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_0_14[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_0_16[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_0_18[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_0_20[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_0_22[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_0_24[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_0_26[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_0_28[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_0_30[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_0_32[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_0_34[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_0_36[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_0_38[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_0_40[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_0_42[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_0_44[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_0_46[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_0_48[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_0_50[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_0_52[] = {
    { "p0", Vb6Type::Boolean, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_0_54[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_0_56[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_0_58[] = {
    { "p0", Vb6Type::Single, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_0_60[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_0_62[] = {
    { "p0", Vb6Type::Integer, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_0_64[] = {
    { "p0", Vb6Type::Variant, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_0_66[] = {
    { "p0", Vb6Type::String, ComParamDir::In, false, "" },
};
static const BuiltinParam kMSP_0_75[] = {
    { "p0", Vb6Type::Long, ComParamDir::In, false, "PrinterOrientationConstants" },
};
static const BuiltinMember kMSM_0[] = {
    { "QueryInterface", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610612736, 7, 2, kMSP_0_0 },
    { "AddRef", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612737, 1, 0, nullptr },
    { "Release", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610612738, 2, 0, nullptr },
    { "GetTypeInfoCount", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678272, 3, 1, kMSP_0_3 },
    { "GetTypeInfo", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678273, 4, 3, kMSP_0_4 },
    { "GetIDsOfNames", ComMemberKind::Method, Vb6Type::Long, nullptr, 1610678274, 5, 5, kMSP_0_5 },
    { "Invoke", ComMemberKind::Method, Vb6Type::Object, nullptr, 1610678275, 6, 8, kMSP_0_6 },
    { "_Action", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 0, 7, 0, nullptr },
    { "_Action", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 0, 8, 1, kMSP_0_8 },
    { "FileName", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 1, 9, 0, nullptr },
    { "FileName", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 1, 10, 1, kMSP_0_10 },
    { "DialogTitle", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 2, 11, 0, nullptr },
    { "DialogTitle", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 2, 12, 1, kMSP_0_12 },
    { "Filter", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 3, 13, 0, nullptr },
    { "Filter", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 3, 14, 1, kMSP_0_14 },
    { "DefaultExt", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 4, 15, 0, nullptr },
    { "DefaultExt", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 4, 16, 1, kMSP_0_16 },
    { "InitDir", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 5, 17, 0, nullptr },
    { "InitDir", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 5, 18, 1, kMSP_0_18 },
    { "Color", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, 6, 19, 0, nullptr },
    { "Color", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 6, 20, 1, kMSP_0_20 },
    { "Flags", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, 7, 21, 0, nullptr },
    { "Flags", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 7, 22, 1, kMSP_0_22 },
    { "FontName", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 8, 23, 0, nullptr },
    { "FontName", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 8, 24, 1, kMSP_0_24 },
    { "FontBold", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 9, 25, 0, nullptr },
    { "FontBold", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 9, 26, 1, kMSP_0_26 },
    { "FontItalic", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 10, 27, 0, nullptr },
    { "FontItalic", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 10, 28, 1, kMSP_0_28 },
    { "FontStrikeThru", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 11, 29, 0, nullptr },
    { "FontStrikeThru", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 11, 30, 1, kMSP_0_30 },
    { "FontUnderLine", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 12, 31, 0, nullptr },
    { "FontUnderLine", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 12, 32, 1, kMSP_0_32 },
    { "FromPage", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 13, 33, 0, nullptr },
    { "FromPage", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 13, 34, 1, kMSP_0_34 },
    { "ToPage", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 14, 35, 0, nullptr },
    { "ToPage", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 14, 36, 1, kMSP_0_36 },
    { "Min", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 15, 37, 0, nullptr },
    { "Min", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 15, 38, 1, kMSP_0_38 },
    { "Max", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 16, 39, 0, nullptr },
    { "Max", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 16, 40, 1, kMSP_0_40 },
    { "Copies", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 17, 41, 0, nullptr },
    { "Copies", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 17, 42, 1, kMSP_0_42 },
    { "CancelError", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 18, 43, 0, nullptr },
    { "CancelError", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 18, 44, 1, kMSP_0_44 },
    { "HelpFile", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 19, 45, 0, nullptr },
    { "HelpFile", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 19, 46, 1, kMSP_0_46 },
    { "HelpCommand", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 20, 47, 0, nullptr },
    { "HelpCommand", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 20, 48, 1, kMSP_0_48 },
    { "HelpKey", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 21, 49, 0, nullptr },
    { "HelpKey", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 21, 50, 1, kMSP_0_50 },
    { "PrinterDefault", ComMemberKind::PropertyGet, Vb6Type::Boolean, nullptr, 22, 51, 0, nullptr },
    { "PrinterDefault", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 22, 52, 1, kMSP_0_52 },
    { "FilterIndex", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 23, 53, 0, nullptr },
    { "FilterIndex", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 23, 54, 1, kMSP_0_54 },
    { "HelpContext", ComMemberKind::PropertyGet, Vb6Type::Long, nullptr, 24, 55, 0, nullptr },
    { "HelpContext", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 24, 56, 1, kMSP_0_56 },
    { "FontSize", ComMemberKind::PropertyGet, Vb6Type::Single, nullptr, 25, 57, 0, nullptr },
    { "FontSize", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 25, 58, 1, kMSP_0_58 },
    { "Action", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 26, 59, 0, nullptr },
    { "Action", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 26, 60, 1, kMSP_0_60 },
    { "MaxFileSize", ComMemberKind::PropertyGet, Vb6Type::Integer, nullptr, 27, 61, 0, nullptr },
    { "MaxFileSize", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 27, 62, 1, kMSP_0_62 },
    { "hDC", ComMemberKind::PropertyGet, Vb6Type::Variant, nullptr, 28, 63, 0, nullptr },
    { "hDC", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 28, 64, 1, kMSP_0_64 },
    { "FileTitle", ComMemberKind::PropertyGet, Vb6Type::String, nullptr, 29, 65, 0, nullptr },
    { "FileTitle", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 29, 66, 1, kMSP_0_66 },
    { "ShowOpen", ComMemberKind::Method, Vb6Type::Empty, nullptr, 30, 67, 0, nullptr },
    { "ShowSave", ComMemberKind::Method, Vb6Type::Empty, nullptr, 31, 68, 0, nullptr },
    { "ShowColor", ComMemberKind::Method, Vb6Type::Empty, nullptr, 32, 69, 0, nullptr },
    { "ShowFont", ComMemberKind::Method, Vb6Type::Empty, nullptr, 33, 70, 0, nullptr },
    { "ShowPrinter", ComMemberKind::Method, Vb6Type::Empty, nullptr, 34, 71, 0, nullptr },
    { "ShowHelp", ComMemberKind::Method, Vb6Type::Empty, nullptr, 35, 72, 0, nullptr },
    { "AboutBox", ComMemberKind::Method, Vb6Type::Empty, nullptr, -552, 73, 0, nullptr },
    { "Orientation", ComMemberKind::PropertyGet, Vb6Type::Long, "PrinterOrientationConstants", 36, 74, 0, nullptr },
    { "Orientation", ComMemberKind::PropertyPut, Vb6Type::Empty, nullptr, 36, 75, 1, kMSP_0_75 },
};

static const BuiltinMember kMSM_1[] = {
    { "", ComMemberKind::Method, Vb6Type::Variant, nullptr, 0, 0, 0, nullptr },
};

static const BuiltinIface kMsdglIfaces[] = {
    { "ICommonDialog", "{083039C2-13F4-11D1-8B7E-0000F8754DA1}", "_action", "_Action", true, true, 76, kMSM_0 },
    { "ICommonDialogEvents", "{F9043C87-F6F2-101A-A3C9-08002B2F49FB}", "", "", false, true, 0, kMSM_1 },
};

static const BuiltinClass kMsdglClasses[] = {
    { "CommonDialog", "MSComDlg.CommonDialog.1", "{F9043C85-F6F2-101A-A3C9-08002B2F49FB}", 0, 1 },
    { "CommonDialog2", "MSComDlg.CommonDialog.1", "{8F0F480A-4366-4737-8265-2AD6FDAC8C31}", 0, 1 },
};

static const BuiltinEnumMember kMSE_0[] = {
    { "cdlPDAllPages", 0LL },
    { "cdlPDCollate", 16LL },
    { "cdlPDDisablePrintToFile", 524288LL },
    { "cdlPDHidePrintToFile", 1048576LL },
    { "cdlPDNoPageNums", 8LL },
    { "cdlPDNoSelection", 4LL },
    { "cdlPDNoWarning", 128LL },
    { "cdlPDPageNums", 2LL },
    { "cdlPDPrintSetup", 64LL },
    { "cdlPDPrintToFile", 32LL },
    { "cdlPDReturnDC", 256LL },
    { "cdlPDReturnDefault", 1024LL },
    { "cdlPDReturnIC", 512LL },
    { "cdlPDSelection", 1LL },
    { "cdlPDHelpButton", 2048LL },
    { "cdlPDUseDevModeCopies", 262144LL },
};

static const BuiltinEnumMember kMSE_1[] = {
    { "cdlCCRGBInit", 1LL },
    { "cdlCCFullOpen", 2LL },
    { "cdlCCPreventFullOpen", 4LL },
    { "cdlCCHelpButton", 8LL },
};

static const BuiltinEnumMember kMSE_2[] = {
    { "cdlOFNReadOnly", 1LL },
    { "cdlOFNOverwritePrompt", 2LL },
    { "cdlOFNHideReadOnly", 4LL },
    { "cdlOFNNoChangeDir", 8LL },
    { "cdlOFNHelpButton", 16LL },
    { "cdlOFNNoValidate", 256LL },
    { "cdlOFNAllowMultiselect", 512LL },
    { "cdlOFNExtensionDifferent", 1024LL },
    { "cdlOFNPathMustExist", 2048LL },
    { "cdlOFNFileMustExist", 4096LL },
    { "cdlOFNCreatePrompt", 8192LL },
    { "cdlOFNShareAware", 16384LL },
    { "cdlOFNNoReadOnlyReturn", 32768LL },
    { "cdlOFNNoLongNames", 262144LL },
    { "cdlOFNExplorer", 524288LL },
    { "cdlOFNNoDereferenceLinks", 1048576LL },
    { "cdlOFNLongNames", 2097152LL },
};

static const BuiltinEnumMember kMSE_3[] = {
    { "cdlCFScreenFonts", 1LL },
    { "cdlCFPrinterFonts", 2LL },
    { "cdlCFBoth", 3LL },
    { "cdlCFHelpButton", 4LL },
    { "cdlCFEffects", 256LL },
    { "cdlCFApply", 512LL },
    { "cdlCFANSIOnly", 1024LL },
    { "cdlCFNoVectorFonts", 2048LL },
    { "cdlCFNoSimulations", 4096LL },
    { "cdlCFLimitSize", 8192LL },
    { "cdlCFFixedPitchOnly", 16384LL },
    { "cdlCFWYSIWYG", 32768LL },
    { "cdlCFForceFontExist", 65536LL },
    { "cdlCFScalableOnly", 131072LL },
    { "cdlCFTTOnly", 262144LL },
    { "cdlCFNoFaceSel", 524288LL },
    { "cdlCFNoStyleSel", 1048576LL },
    { "cdlCFNoSizeSel", 2097152LL },
};

static const BuiltinEnumMember kMSE_4[] = {
    { "cdlInvalidPropertyValue", 380LL },
    { "cdlGetNotSupported", 394LL },
    { "cdlSetNotSupported", 383LL },
    { "cdlAlloc", 32752LL },
    { "cdlCancel", 32755LL },
    { "cdlDialogFailure", -32768LL },
    { "cdlFindResFailure", 32761LL },
    { "cdlHelp", 32751LL },
    { "cdlInitialization", 32765LL },
    { "cdlLoadResFailure", 32760LL },
    { "cdlLoadStrFailure", 32762LL },
    { "cdlLockResFailure", 32759LL },
    { "cdlMemAllocFailure", 32758LL },
    { "cdlMemLockFailure", 32757LL },
    { "cdlNoFonts", 24574LL },
    { "cdlBufferTooSmall", 20476LL },
    { "cdlInvalidFileName", 20477LL },
    { "cdlSubclassFailure", 20478LL },
    { "cdlCreateICFailure", 28661LL },
    { "cdlDndmMismatch", 28662LL },
    { "cdlGetDevModeFail", 28666LL },
    { "cdlInitFailure", 28665LL },
    { "cdlLoadDrvFailure", 28667LL },
    { "cdlNoDefaultPrn", 28663LL },
    { "cdlNoDevices", 28664LL },
    { "cdlParseFailure", 28669LL },
    { "cdlPrinterCodes", 28671LL },
    { "cdlPrinterNotFound", 28660LL },
    { "cdlRetDefFailure", 28668LL },
    { "cdlSetupFailure", 28670LL },
    { "cdlNoTemplate", 32764LL },
    { "cdlNoInstance", 32763LL },
    { "cdlInvalidSafeModeProcCall", 680LL },
};

static const BuiltinEnumMember kMSE_5[] = {
    { "cdlHelpContext", 1LL },
    { "cdlHelpQuit", 2LL },
    { "cdlHelpIndex", 3LL },
    { "cdlHelpContents", 3LL },
    { "cdlHelpHelpOnHelp", 4LL },
    { "cdlHelpSetIndex", 5LL },
    { "cdlHelpSetContents", 5LL },
    { "cdlHelpContextPopup", 8LL },
    { "cdlHelpForceFile", 9LL },
    { "cdlHelpKey", 257LL },
    { "cdlHelpCommandHelp", 258LL },
    { "cdlHelpPartialKey", 261LL },
};

static const BuiltinEnumMember kMSE_6[] = {
    { "cdlPortrait", 1LL },
    { "cdlLandscape", 2LL },
};

static const BuiltinEnum kMsdglEnums[] = {
    { "PrinterConstants", 16, kMSE_0 },
    { "ColorConstants", 4, kMSE_1 },
    { "FileOpenConstants", 17, kMSE_2 },
    { "FontsConstants", 18, kMSE_3 },
    { "ErrorConstants", 33, kMSE_4 },
    { "HelpConstants", 12, kMSE_5 },
    { "PrinterOrientationConstants", 2, kMSE_6 },
};

