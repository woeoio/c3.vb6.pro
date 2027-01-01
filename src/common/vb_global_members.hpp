#pragma once
// b990: VB6 runtime library "VB" (vb6.olb, "Visual Basic objects and procedures").
// Single authority for the VBGlobal member list used by the `VB.<member>` codegen
// lowering (cgen_expr_member.cpp / cgen_expr_call.cpp). Mirrors the 16 members of the
// VBGlobal interface in C:\Program Files (x86)\VB6Mini\bin\vb6.olb; `Global` itself
// (coclass singleton vb6_VB_Global) is handled separately in the lowering.
// Pointer/handle members keep pointer width (no VB6 32-bit Long truncation).
#include <string>
#include <unordered_set>

namespace vb6c3 {

inline bool vbGlobalQualifierLower(const std::string& lower) {
    return lower == "vb" || lower == "vb6";
}

inline bool vbGlobalMemberLower(const std::string& lower) {
    static const std::unordered_set<std::string> kVbGlobalMembers = {
        "load", "unload", "app", "screen", "clipboard", "printer", "printers",
        "forms", "loadresstring", "loadresstringold", "loadrespicture",
        "loadresdata", "loadpicture", "loadpictureold", "savepicture", "licenses"
    };
    return kVbGlobalMembers.count(lower) != 0;
}

} // namespace vb6c3
