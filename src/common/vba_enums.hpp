#pragma once
// vba_enums.hpp - VBA type library enumerations (msvbvm60.dll TYPELIB resource #1)
//
// Source: C:\Windows\SysWOW64\msvbvm60.dll, PE resource TYPELIB / id 1 / lang 1033
// (the type library the VB6 Object Browser shows as library "VBA").
// Extracted 2027-01-01 via oleaut32 LoadTypeLibEx + ITypeLib enumeration.
//
// This table is the single authority for VBA enum metadata:
//   - semantic layer registers one builtin EnumType symbol per entry (qualified
//     Enum.Member folding uses enumMemberValues; VBA.<Enum>.<Member> resolves here)
//   - codegen folds VBA.<Enum>.<Member> through vbaEnumMemberValue()
//   - scripts/check_vba_lib.ps1 pins the count and representative values
// Bare unqualified constants are registered in
// src/semantics/builtin/builtin_consts*.inc. Note one cross-library name:
// bare vbCancel stays 2 (VBA.VbMsgBoxResult.vbCancel=2); the VBRUN DragConstants
// value 0 is reachable only as DragConstants.vbCancel / VBRUN.DragConstants.vbCancel.

#include <cstddef>
#include <cstdint>
#include <string>

namespace vb6c3 {

struct VbaEnumMember {
    const char* name;
    int32_t value;
};

struct VbaEnumDef {
    const char* name;
    const VbaEnumMember* members;
    std::size_t memberCount;
};

inline constexpr VbaEnumMember kVbaMembers_VbVarType[] = {
    {"vbEmpty", 0},
    {"vbNull", 1},
    {"vbInteger", 2},
    {"vbLong", 3},
    {"vbSingle", 4},
    {"vbDouble", 5},
    {"vbCurrency", 6},
    {"vbDate", 7},
    {"vbString", 8},
    {"vbObject", 9},
    {"vbError", 10},
    {"vbBoolean", 11},
    {"vbVariant", 12},
    {"vbDataObject", 13},
    {"vbDecimal", 14},
    {"vbByte", 17},
    {"vbUserDefinedType", 36},
    {"vbArray", 8192},
};

inline constexpr VbaEnumMember kVbaMembers_VbMsgBoxStyle[] = {
    {"vbOKOnly", 0},
    {"vbOKCancel", 1},
    {"vbAbortRetryIgnore", 2},
    {"vbYesNoCancel", 3},
    {"vbYesNo", 4},
    {"vbRetryCancel", 5},
    {"vbCritical", 16},
    {"vbQuestion", 32},
    {"vbExclamation", 48},
    {"vbInformation", 64},
    {"vbDefaultButton1", 0},
    {"vbDefaultButton2", 256},
    {"vbDefaultButton3", 512},
    {"vbDefaultButton4", 768},
    {"vbApplicationModal", 0},
    {"vbSystemModal", 4096},
    {"vbMsgBoxHelpButton", 16384},
    {"vbMsgBoxRight", 524288},
    {"vbMsgBoxRtlReading", 1048576},
    {"vbMsgBoxSetForeground", 65536},
};

inline constexpr VbaEnumMember kVbaMembers_VbMsgBoxResult[] = {
    {"vbOK", 1},
    {"vbCancel", 2},
    {"vbAbort", 3},
    {"vbRetry", 4},
    {"vbIgnore", 5},
    {"vbYes", 6},
    {"vbNo", 7},
};

inline constexpr VbaEnumMember kVbaMembers_VbFileAttribute[] = {
    {"vbNormal", 0},
    {"vbReadOnly", 1},
    {"vbHidden", 2},
    {"vbSystem", 4},
    {"vbVolume", 8},
    {"vbDirectory", 16},
    {"vbArchive", 32},
    {"vbAlias", 64},
};

inline constexpr VbaEnumMember kVbaMembers_VbStrConv[] = {
    {"vbUpperCase", 1},
    {"vbLowerCase", 2},
    {"vbProperCase", 3},
    {"vbWide", 4},
    {"vbNarrow", 8},
    {"vbKatakana", 16},
    {"vbHiragana", 32},
    {"vbUnicode", 64},
    {"vbFromUnicode", 128},
};

inline constexpr VbaEnumMember kVbaMembers_VbDayOfWeek[] = {
    {"vbUseSystemDayOfWeek", 0},
    {"vbSunday", 1},
    {"vbMonday", 2},
    {"vbTuesday", 3},
    {"vbWednesday", 4},
    {"vbThursday", 5},
    {"vbFriday", 6},
    {"vbSaturday", 7},
};

inline constexpr VbaEnumMember kVbaMembers_VbFirstWeekOfYear[] = {
    {"vbUseSystem", 0},
    {"vbFirstJan1", 1},
    {"vbFirstFourDays", 2},
    {"vbFirstFullWeek", 3},
};

inline constexpr VbaEnumMember kVbaMembers_VbIMEStatus[] = {
    {"vbIMENoOp", 0},
    {"vbIMEModeNoControl", 0},
    {"vbIMEOn", 1},
    {"vbIMEModeOn", 1},
    {"vbIMEOff", 2},
    {"vbIMEModeOff", 2},
    {"vbIMEDisable", 3},
    {"vbIMEModeDisable", 3},
    {"vbIMEHiragana", 4},
    {"vbIMEModeHiragana", 4},
    {"vbIMEKatakanaDbl", 5},
    {"vbIMEModeKatakana", 5},
    {"vbIMEKatakanaSng", 6},
    {"vbIMEModeKatakanaHalf", 6},
    {"vbIMEAlphaDbl", 7},
    {"vbIMEModeAlphaFull", 7},
    {"vbIMEAlphaSng", 8},
    {"vbIMEModeAlpha", 8},
    {"vbIMEModeHangulFull", 9},
    {"vbIMEModeHangul", 10},
};

inline constexpr VbaEnumMember kVbaMembers_VbAppWinStyle[] = {
    {"vbHide", 0},
    {"vbNormalFocus", 1},
    {"vbMinimizedFocus", 2},
    {"vbMaximizedFocus", 3},
    {"vbNormalNoFocus", 4},
    {"vbMinimizedNoFocus", 6},
};

inline constexpr VbaEnumMember kVbaMembers_VbCompareMethod[] = {
    {"vbBinaryCompare", 0},
    {"vbTextCompare", 1},
    {"vbDatabaseCompare", 2},
};

inline constexpr VbaEnumMember kVbaMembers_VbCalendar[] = {
    {"vbCalGreg", 0},
    {"vbCalHijri", 1},
};

inline constexpr VbaEnumMember kVbaMembers_VbDateTimeFormat[] = {
    {"vbGeneralDate", 0},
    {"vbLongDate", 1},
    {"vbShortDate", 2},
    {"vbLongTime", 3},
    {"vbShortTime", 4},
};

inline constexpr VbaEnumMember kVbaMembers_VbTriState[] = {
    {"vbUseDefault", -2},
    {"vbTrue", -1},
    {"vbFalse", 0},
};

inline constexpr VbaEnumMember kVbaMembers_VbCallType[] = {
    {"VbMethod", 1},
    {"VbGet", 2},
    {"VbLet", 4},
    {"VbSet", 8},
};

inline constexpr VbaEnumDef kVbaEnums[] = {
    {"VbVarType", kVbaMembers_VbVarType, sizeof(kVbaMembers_VbVarType) / sizeof(kVbaMembers_VbVarType[0])},
    {"VbMsgBoxStyle", kVbaMembers_VbMsgBoxStyle, sizeof(kVbaMembers_VbMsgBoxStyle) / sizeof(kVbaMembers_VbMsgBoxStyle[0])},
    {"VbMsgBoxResult", kVbaMembers_VbMsgBoxResult, sizeof(kVbaMembers_VbMsgBoxResult) / sizeof(kVbaMembers_VbMsgBoxResult[0])},
    {"VbFileAttribute", kVbaMembers_VbFileAttribute, sizeof(kVbaMembers_VbFileAttribute) / sizeof(kVbaMembers_VbFileAttribute[0])},
    {"VbStrConv", kVbaMembers_VbStrConv, sizeof(kVbaMembers_VbStrConv) / sizeof(kVbaMembers_VbStrConv[0])},
    {"VbDayOfWeek", kVbaMembers_VbDayOfWeek, sizeof(kVbaMembers_VbDayOfWeek) / sizeof(kVbaMembers_VbDayOfWeek[0])},
    {"VbFirstWeekOfYear", kVbaMembers_VbFirstWeekOfYear, sizeof(kVbaMembers_VbFirstWeekOfYear) / sizeof(kVbaMembers_VbFirstWeekOfYear[0])},
    {"VbIMEStatus", kVbaMembers_VbIMEStatus, sizeof(kVbaMembers_VbIMEStatus) / sizeof(kVbaMembers_VbIMEStatus[0])},
    {"VbAppWinStyle", kVbaMembers_VbAppWinStyle, sizeof(kVbaMembers_VbAppWinStyle) / sizeof(kVbaMembers_VbAppWinStyle[0])},
    {"VbCompareMethod", kVbaMembers_VbCompareMethod, sizeof(kVbaMembers_VbCompareMethod) / sizeof(kVbaMembers_VbCompareMethod[0])},
    {"VbCalendar", kVbaMembers_VbCalendar, sizeof(kVbaMembers_VbCalendar) / sizeof(kVbaMembers_VbCalendar[0])},
    {"VbDateTimeFormat", kVbaMembers_VbDateTimeFormat, sizeof(kVbaMembers_VbDateTimeFormat) / sizeof(kVbaMembers_VbDateTimeFormat[0])},
    {"VbTriState", kVbaMembers_VbTriState, sizeof(kVbaMembers_VbTriState) / sizeof(kVbaMembers_VbTriState[0])},
    {"VbCallType", kVbaMembers_VbCallType, sizeof(kVbaMembers_VbCallType) / sizeof(kVbaMembers_VbCallType[0])},
};

inline constexpr std::size_t kVbaEnumCount = sizeof(kVbaEnums) / sizeof(kVbaEnums[0]);

inline bool vbaNameEqLower(const char* name, const std::string& lower) {
    std::size_t i = 0;
    for (; name[i] != 0; ++i) {
        if (i >= lower.size()) return false;
        char c = name[i];
        if (c >= 'A' && c <= 'Z') c = static_cast<char>(c - 'A' + 'a');
        if (c != lower[i]) return false;
    }
    return i == lower.size();
}

inline std::string vbaLower(const std::string& s) {
    std::string o(s);
    for (char& c : o) {
        if (c >= 'A' && c <= 'Z') c = static_cast<char>(c - 'A' + 'a');
    }
    return o;
}

inline const VbaEnumDef* vbaEnumFind(const std::string& enumName) {
    const std::string low = vbaLower(enumName);
    for (const VbaEnumDef& e : kVbaEnums) {
        if (vbaNameEqLower(e.name, low)) return &e;
    }
    return nullptr;
}

inline bool vbaEnumMemberValue(const std::string& enumName,
                               const std::string& memberName,
                               long long& out) {
    const VbaEnumDef* e = vbaEnumFind(enumName);
    if (!e) return false;
    const std::string low = vbaLower(memberName);
    for (std::size_t i = 0; i < e->memberCount; ++i) {
        if (vbaNameEqLower(e->members[i].name, low)) {
            out = e->members[i].value;
            return true;
        }
    }
    return false;
}

// Find a member by bare name across all VBA enums (VBA.<Member> / VBA.Constants.<Member>).
inline bool vbaEnumAnyMemberValue(const std::string& memberName, long long& out) {
    const std::string low = vbaLower(memberName);
    for (const VbaEnumDef& e : kVbaEnums) {
        for (std::size_t i = 0; i < e.memberCount; ++i) {
            if (vbaNameEqLower(e.members[i].name, low)) {
                out = e.members[i].value;
                return true;
            }
        }
    }
    return false;
}

} // namespace vb6c3
