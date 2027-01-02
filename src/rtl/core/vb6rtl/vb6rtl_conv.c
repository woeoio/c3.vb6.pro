// vb6rtl_conv.c - VB6 运行时库: 转换家族：MsgBox/数值函数/类型转换/类型检查/随机数/Debug 对象
// 2026-09-17 从 src/rtl/core/vb6rtl/vb6rtl.c 按家族拆出（纯搬移，逐行未改）:
//   原第 894~902 行
//   原第 903~918 行
//   原第 919~953 行
//   原第 1272~1327 行
//   原第 1328~1439 行
//   原第 2680~2707 行
//   原第 3149~3182 行

#include "vb6rtl.h"
#include "vb6forms.h"   /* Fix 112: 宿主对象模型 (窗体/控件/集合/字体) */
#include <stdio.h>
#include <stdlib.h>
#include <string.h>
#include <math.h>
#include <stdarg.h>
#include <wchar.h>
#include <wctype.h>
#include <time.h>
#ifdef _WIN32
#include <direct.h>
#include <io.h>
#include <oleauto.h>
#include <olectl.h>
#include <windows.h>
#endif

// P24-08: MessageBoxW (user32) + GetConsoleWindow (kernel32)
#pragma comment(lib, "user32.lib")
#pragma comment(lib, "kernel32.lib")

// ============================================================
// COM互操作前向声明 (实现在vb6com.c中，避免vb6_VARIANT类型冲突)
// ============================================================
extern void* vb6_CreateObject(const wchar_t* progId);
extern void* vb6_NewBuiltinObject(const wchar_t* className);
extern void* vb6_UC_PropBagCreate(void);   /* VB6 内建 PropertyBag (vb6forms_uc/uc_propbag.c) */
extern void* vb6_GetObject(const wchar_t* pathName, const wchar_t* progId);
extern int32_t vb6_IsNothing(void* obj);
// b961: native ADO creation (vb6forms_ado.c) — must be declared here; without a
// prototype C assumes `int` return and x64 truncates the object pointer.
extern int32_t vb6_Ado_IsProgramId(const wchar_t* progId);
extern void* vb6_Ado_NewFromProgId(const wchar_t* progId);
extern int32_t vb6_Msxml_IsProgramId(const wchar_t* progId);
extern void* vb6_Msxml_NewFromProgId(const wchar_t* progId);
extern void vb6_ReleaseObject(void** objPtr);
extern void* vb6_ComCall(void* disp, const wchar_t* methodName, void* args, int32_t argc);
extern void* vb6_ComCallObject(void* disp, const wchar_t* methodName, void* args, int32_t argc);
extern void* vb6_ComGetObjectProp(void* disp, const wchar_t* propName);
extern void* vb6_ComPackBSTR(const wchar_t* bstr);
extern void* vb6_ComCallByDispid(void* disp, int32_t dispid, void* args, int32_t argc);
extern void* vb6_ComGetProp(void* disp, const wchar_t* propName);
extern void vb6_ComSetProp(void* disp, const wchar_t* propName, void* value);
extern void vb6_ComSetRef(void* disp, const wchar_t* propName, void* objRef);
extern void vb6_ComInit(void);
extern BSTR vb6_ComObject_ClassNameBStr(void* v);   /* 账 #305 §B189: vb6comserver 那一族, 认不出交 NULL */
extern BSTR vb6_ComCreatedTypeNameBStr(void* v);    /* 账 #611: CreateObject 产物的 coclass 名, 认不出交 NULL (RTL 内部调用, 生成码不直接用) */
extern void vb6_ComExit(void);

// ============================================================
// MsgBox
// ============================================================

// 账 #490 §B178: 五参全签名 (见 vb6rtl_builtin.h 的注释)。helpfile/context 收进来但
//   运行期不用 —— MessageBoxW 既没有 VB6 那个 Help 按钮也不接 F1; 真要接那天要换
//   MessageBoxIndirect + 自绘对话框, 与本格无关。形参在下面显式 (void) 掉, 免得
//   MSVC 的未用形参警告把这一格又变成噪声。
int32_t vb6_MsgBox(BSTR prompt, int32_t buttons, BSTR title, BSTR helpfile, int32_t context) {
    /* Win32 MessageBox */
    (void)helpfile;
    (void)context;
    /* 账 #305 第320刀 (账 #592): 省略 title (含 vb6_MsgBox1 的两参形) 时 VB6 用 App.Title,
       不是空串。真值住 vb6rtl_system.c 那一格 (入口点按 .vbp 的 Title 播种; App.Title 写亦落那里)。 */
    const wchar_t* dfltTitle = vb6_AppTitleBorrow();
    return (int32_t)MessageBoxW(NULL, prompt ? prompt : L"",
                                title ? title : (dfltTitle ? dfltTitle : L""), (UINT)buttons);
}

// ============================================================
// 数值函数
// ============================================================

// §11.283 (第三百零一刀): 宿主伪对象识别（定义在 vb6forms_controls.c 的宿主模型里）。
// Variant 装对象时的 438/450 分界就靠它：宿主伪对象（Collection 一族）没有默认成员。
extern int32_t vb6_Host_IsHostObject(void* obj);

double vb6_Abs(double x) { return fabs(x); }

// C30-10 第五十刀: Abs 的 Single 出口。VB6 的 Abs 返回**实参那一档** ——
// 真 VB6 探针 SG11 `Abs(1.5!)` = VarType 4 / Single（C3 旧站只有 double 出口，
// 发成 `vb6_VariantFromValue(vb6_Abs(1.5f))`，_Generic 看到 double ⇒ 装 VT_R8，实测 5）。
// AB 段同一族读数: Abs(Byte) = Byte(17)、Abs(Boolean) = Integer、Abs(Empty) = Integer 0、
// Abs(Date) = Date(7)、Abs(CInt(-32768)) = Long —— 那几档是另一刀，本刀只开 Single 一格。
float vb6_AbsSng(float x) { return fabsf(x); }

// C30-10 第五十二刀: Abs(Variant) 的运行时子类型阶梅（C23）。
// 真 VB6 GProbe AB 段的读数（每档 Abs 后的 VarType / TypeName）:
//   CByte(5)→17 Byte、CInt(-5)→2 Integer、CLng(-70000)→3 Long、CSng(-1.5)→4 Single、
//   CDbl(-1.7)→5 Double、CCur(-2.5)→6 Currency、CBool(True)→2 Integer 1、
//   CByte(200)→17、CInt(-32768)→**3 Long 32768**（Integer 装不下）、
//   Empty→2 Integer 0、Null→1 Null、Date→7（序列号的绝对值）、
//   "5"→5 Double 5、"x"→错误 13（类型不符）。
// C3 旧站只有 double 出口 ⇒ 上面每一档都堆成 VT_R8（实测 AB01~AB15 全是 5）。
// 注意：`case vb6_vtEmpty:` **只许**出现在 TypeName 那份标量名单里
// （scripts/check_sa_access.ps1 的 A17 按出现次数钉），所以 Empty 用前置 if 收掉。
vb6_VARIANT vb6_AbsV(vb6_VARIANT v) {
    int64_t i;
    if (v.vt == vb6_vtEmpty) return vb6_VariantInt(0);
    switch (v.vt) {
    case vb6_vtByte:    return vb6_VariantByte(v.bVal);
    case vb6_vtInteger:
        if (v.iVal == -32768) return vb6_VariantLong(32768);   /* Integer 装不下 ⇒ Long */
        return vb6_VariantInt((int16_t)(v.iVal < 0 ? -v.iVal : v.iVal));
    case vb6_vtLong:
        i = v.lVal; if (i < 0) i = -i;
        if (i > 2147483647LL) { vb6_RaiseError(6, vb6_BSTR_FromStr(L"Overflow")); return vb6_VariantEmpty(); }
        return vb6_VariantLong((int32_t)i);
    case vb6_vtSingle:  return vb6_VariantSingle(fabsf(v.fltVal));
    case vb6_vtDouble:  return vb6_VariantDouble(fabs(v.dblVal));
    case vb6_vtCurrency: {
        const double d = vb6_CurrencyUnscale(v.cyVal);
        return vb6_VariantCur(fabs(d));
    }
    case vb6_vtBoolean: return vb6_VariantInt(v.boolVal ? 1 : 0);
    case vb6_vtNull:    return v;
    case vb6_vtDate:    return vb6_VariantDate(fabs(v.dblVal));
    // §11.283 (第三百零一刀): 真机 P339 E01/E02 —— `Abs(v)` 里的 v 装**宿主伪对象**
    // (Collection) 时是 **438**（没有默认成员），装 Nothing 时是 **13**；真 IDispatch
    // (工程类) 那一档沿用 450（P334 的物体系口径）。旧形走 default 的
    // vb6_VariantToDouble ⇒ 450/91，且 `v + 1` 会把宿主伪对象交给 oleaut32 直接崩
    // （VarAdd 按真 IDispatch 解引用 vtable，0xC0000005）。
    case vb6_vtDispatch:
        if (!v.pdispVal) {
            vb6_RaiseError(13, vb6_BSTR_FromStr(L"Type mismatch"));
            return vb6_VariantEmpty();
        }
        vb6_RaiseError(vb6_Host_IsHostObject((void*)v.pdispVal) ? 438 : 450,
                       vb6_BSTR_FromStr(L"Object doesn't support this property or method"));
        return vb6_VariantEmpty();
    case vb6_vtBSTR:
        if (v.bstrVal && vb6_IsNumericText(v.bstrVal))
            return vb6_VariantDouble(fabs(vb6_VariantToDouble(v)));
        vb6_RaiseError(13, vb6_BSTR_FromStr(L"Type mismatch"));
        return vb6_VariantEmpty();
    /* —— 下面这些档 VB6 的 Variant 造不出来，或者本仓没有 oracle（AB 段只有
       13 档读数）：不凭空写「保子类型」的臂，按**权威换算**取绝对值 ——
       `vb6_VariantToDouble` 自己会对非数值档报错。这条口径与第四十五刀的
       `vb6_VarNegV` 逐字同形（账 §11.19 那张豁免表也有它）。 */
    default:
        return vb6_VariantDouble(fabs(vb6_VariantToDouble(v)));
    }
}
// C30-11 第六十四刀: Int/Fix/Hex/Oct 的「Null 进、Null 出」变体位。
// 真值读数 .temp/null/oracle_num.vbs：四格都是 Null（不是 0，Hex/Oct 也不是上一刀后的 94）。
// 身子放在这里而不是头文件的 inline，原因有二：
//   1. check_conv_strict_parse 的 R2 把 head 里 vb6_VariantToDouble(v) /
//      vb6_VariantConvNum 的出现数钉成常数，写进头会多出站点；
//   2. check_builtin_slot_returns 与 owned-temp 表都从 RTL 头派生，原型在头里就够了。
// §11.207 (第二百二十四刀): Abs/Int/Fix/Round 在 **Variant 载体**上也要保子类型。
// 真机 .temp/k224p/P298 / P300（四函数 × 十档，全部同一答案）：
//   CByte→17  CInt→2  CLng→3  CSng→4  CDbl→5  CCur→6  CDate→7
//   CBool(True)→2|Integer（Int(CBool(True)) = -1）  "2.9"→5  Empty→2|Integer 0  Null→1
// 以前 IntV/FixV 只开了 Currency 一格、其余全部堆成 VT_R8（实测 iL/iB/iS 全是 5）。
// 本函数不重算值：调用方先按载体算出 double，这里只负责「装回哪一档」——
// 三枚（Int/Fix/Round）同问这一处，免得下次只改一处。
vb6_VARIANT vb6_VariantNumSameKind(vb6_VARIANT v, double d) {
    switch (v.vt) {
    case vb6_vtByte:     return vb6_VariantByte((uint8_t)d);
    case vb6_vtInteger:  return vb6_VariantInt((int16_t)d);
    case vb6_vtLong:     return vb6_VariantLong((int32_t)d);
    case vb6_vtSingle:   return vb6_VariantSingle((float)d);
    case vb6_vtDouble:   return vb6_VariantDouble(d);
    case vb6_vtCurrency: return vb6_VariantCur(d);
    case vb6_vtDate:     return vb6_VariantDate(d);
    case vb6_vtBoolean:  return vb6_VariantInt((int16_t)d);   /* VB6: Boolean 载体答 Integer */
    /* 数值文本按 Double（真机 V3: "2.9" → 5|Double）；非数值文本由 ConvNum 自己抛 13。
       其余档同一条权威换算。 */
    case vb6_vtBSTR:
    default:             return vb6_VariantDouble(d);
    }
}
vb6_VARIANT vb6_IntV(vb6_VARIANT v) {
    if (v.vt == vb6_vtNull) return vb6_VariantNull();
    if (v.vt == vb6_vtEmpty) return vb6_VariantInt(0);   /* 真机 vE: 2|Integer 0 */
    return vb6_VariantNumSameKind(v, vb6_Int(vb6_VariantConvNum(v)));
}
vb6_VARIANT vb6_FixV(vb6_VARIANT v) {
    if (v.vt == vb6_vtNull) return vb6_VariantNull();
    if (v.vt == vb6_vtEmpty) return vb6_VariantInt(0);
    return vb6_VariantNumSameKind(v, vb6_Fix(vb6_VariantConvNum(v)));
}
// §11.207: Round 的变体位 —— 值仍走 §11.206 的 vb6_Round（半到偶 + 位域），
// 这里只负责保载体档（真机 vI..vN 七格）。
vb6_VARIANT vb6_RoundV(vb6_VARIANT v, int32_t decimals) {
    if (v.vt == vb6_vtNull) return vb6_VariantNull();
    if (v.vt == vb6_vtEmpty) return vb6_VariantInt(0);
    return vb6_VariantNumSameKind(v, vb6_Round(vb6_VariantConvNum(v), decimals));
}
// §11.210: 变体位也跟着 VT 选宽度（真机 P308 的 V1..V7）。宽度表只在 vb6_HexMaskOf
// 一处，静态档那一侧由发码选不同的名字（vb6_HexInt / vb6_HexByte，背后还是同一张表）。
vb6_VARIANT vb6_HexV(vb6_VARIANT v) {
    if (v.vt == vb6_vtNull) return vb6_VariantNull();
    return vb6_VariantString(vb6_HexSlot(v));
}
vb6_VARIANT vb6_OctV(vb6_VARIANT v) {
    if (v.vt == vb6_vtNull) return vb6_VariantNull();
    return vb6_VariantString(vb6_OctSlot(v));
}
int32_t vb6_Sgn(double x) { return (x > 0) ? 1 : (x < 0) ? -1 : 0; }
double vb6_Sqr(double x) { return sqrt(x); }
// §11.206 (第二百二十三刀): VB6 `Round` 的口径 = **半到偶**（银行家四入）+ 位域 [0,22]。
// 真机 .temp/k223p/P290..P294（53 格）：
//   Round(0.5)=0  Round(2.5)=2  Round(4.5)=4  Round(-0.5)=0  Round(-2.5)=-2  Round(-4.5)=-4
//   Round(0.125,2)=0.12  Round(0.375,2)=0.38  Round(1.2345,3)=1.234
//   Round(2.675,2)=2.68  ← 2.675*100 在 double 里落回 267.5（差 1.8e-14 < 半步 2.8e-14）
//   Round(1.005,2)=1     ← 1.005*100 = 100.49999999999999，不足半步
//   Round(0.05,1)=0      ← 0.05*10 恰好落回 0.5
//   Round(2.5,-1) / Round(1.5,23) / Round(1.5,25) ⇒ 错误 5；Round(1.5,22) 正常
// 所以口径就是「先乘再半到偶」，**不能**换成十进制串取整 —— 那样 1.005 会变 1.01、
// 2.675 又碰巧对，两个真读数会互相打架；而双精度乘法的舍入恰好把两者都解释通了。
//
// 「半到偶」这一家**只许有一个主人**：浮点→窄整型的 vb6_FltToLng 早就是同一条规则
// （账 #248 / Fix 431），本刀把它的身子提到这里，Round 也问它 —— 两份手写就是两个答案。
// 不用 `rint`：它随 FP 环境可改，MSVC 各架构实现也不一。这里手算 floor + 小数部分，
// 平局那一格看 floor 的奇偶。
double vb6_RoundHalfEven(double x) {
    double f = floor(x);
    double d = x - f;                 /* 0 <= d < 1 */
    if (d > 0.5) return f + 1.0;
    if (d < 0.5) return f;
    return (((int64_t)f & 1) == 0) ? f : f + 1.0;   /* 平局：留偶数那一边 */
}
double vb6_Round(double x, int32_t decimals) {
    // 位域：VB6 的 numdecimalplaces 只收 0..22，其余（含负数）一律 5。
    if (decimals < 0 || decimals > 22) { vb6_ErrRaiseNumber(5); return x; }
    double factor = pow(10.0, (double)decimals);
    double scaled = x * factor;
    if (scaled != scaled) return x;              /* NaN 不该出现，防一手 */
    return vb6_RoundHalfEven(scaled) / factor;
}

// Fix 117: VB6 默认「数值 → 字符串」(CStr(x) / Format(x, "") 无格式串) 语义。
// VB6 打印的是**最短且能往返解析**的十进制表示, 且 Single 最多 7 位有效数字:
//   CStr(21.1!)  = "21.1"      (而非 "21.1000003814697")
//   CStr(32.7!)  = "32.7"
//   CStr(0.1#)   = "0.1"
// 此前一律用 "%.15g" 打印 double, 于是 Single 的二进制误差被完整暴露 ——
// Charts 2020 的 ucPieChart 标签 ("{P}%" ← Percent As Single) 因此显示成
// 21.100000381 / 32.700000763。
// 账 #305 §11.297 (第四百六十刀): 两档合成一条算法, 定点/指数的分界换成「需要多少位小数」。
// 真机读数 (VB6Mini 6.00.9782, 探针 .temp/numprobe 的 A 段 78 格 / D 段 41 格):
//   设 P = 有效位数 (Double 15 / Single 7), 把值舍到 P 位有效数字并去尾零, 记
//   nsig = 剩下的有效数字位数, decpt = exp10 + 1 (小数点前的位数; 0.x 为 0 或负):
//     定点 <=> decpt <= P 且 nsig - decpt <= P (即小数点后需要 <= P 位); 否则指数 (大写 E + 至少两位)。
//   两个边界各对一格:
//     Double: 0.000123456789012 定点 / 0.0001234567890123 → 1.234567890123E-04
//             0.000012345678901 定点 / 0.0000123456789012 → 1.23456789012E-05
//             0.0123456789012345 → 1.23456789012345E-02   0.123456789012345 定点
//             1E-15 定点 / 1.5E-15 指数 / 1E-16 指数
//             999999999999999 定点 / 999999999999999.9、1E+15 指数
//     Single: 0.0001234! 定点 / 0.00012345! → 1.2345E-04
//             0.0000001! 定点 / 0.00000001! → 1E-08
//             0.1234567! 定点 / 0.01234567! → 1.234567E-02
//             1234567! 定点 / 12345678! → 1.234568E+07
//   改前两档各按「指数区间」判 (Double [-15, 14] / Single 只有 >= 1e7 才指数、低位一律定点),
//   对「数值小 + 有效数字多」这一类判错: CStr(0.000123456789012345) 打定点 (真机 1.23456789012345E-04)、
//   CStr(1E-20!) 打 21 位小数 (真机 1E-20)。Print # 那一路 (vb6rtl_file.c) 自带一份「最短往返」
//   搜索, 另有自己的毛病 (见下方 vb6_NumToTextA), 改前两路对同一个值各说各话; 现在 Print # /
//   Write # 也走下面这同一个主人 —— CStr / Str / Format / Debug.Print / Print # / Write # 一处口径。
// 次正规数 A20 读数 4.94065645841247E-324 (恒 15 位): 「最短往返」会打 "5E-324", 那是 Print #
// 改前的读数, 现在同为 15 位。
// 去掉尾数串 (已剥掉 e±XX, 带符号与小数点) 的尾零, 返回剩余有效数字的位数。
// "1.23000000000000" → "1.23", 2; "1.000000" → "1", 1; 对定点串同理 (只动小数点之后)。
static int vb6_num_trim_zeros(char* m) {
    char* dot = strchr(m, '.');
    if (dot) {
        char* z = m + strlen(m) - 1;
        while (z > dot && *z == '0') *z-- = 0;
        if (z == dot) *z = 0;
    }
    int n = 0;
    for (const char* p = m; *p; ++p) {
        if (*p >= '0' && *p <= '9') ++n;
    }
    return n;
}

// 默认数值文本的**窄字符主人**: BSTR 出口 vb6_NumToBSTRDefault (下面) 与 Print # / Write # 的
// vb6_FileNumText (vb6rtl_file.c) 同问这一处 —— 改前那一路自带一份「最短往返」搜索, 两份实现
// 对同一个值各说各话 (真机 .temp/numprobe 的 B / E 段: Print # 的 Single 0.0001! 打 "0.00010"、
// 0.0123456789012345 打定点, 真机是 0.0001 / 1.23456789012345E-02)。
// 往 nbuf 写文本 (cap 含结尾 0), 返回字符数; NaN → 空串。
int32_t vb6_NumToTextA(char* nbuf, int32_t cap, double v, int isSingle) {
    if (cap < 2) return 0;
    if (v != v) { nbuf[0] = 0; return 0; }      // NaN → 空串 (VB6 不会出现 NaN)
    // C30-10 第五十六刀: 旧值域启发式（「恰可被 float 精确表示且非整数 ⇒ 按 Single 打 7 位」）
    // **已删**。真 VB6 第二轮读数把它钉死了: D02 `CStr(1234567.5#)` = "1234567.5"（8 位有效
    // 数字），而旧启发式会命中它打成 "1234568"。噪声与真值在**值域上不可分**（两者都是
    // float 精确值），所以这条兜底只能靠发码侧「这枚 Double 是 Single 提升来的」标记，
    // 不靠值反推 —— 那一位属于过程入口/发码的问题（账 §11.25），不在本刀。
    nbuf[0] = '0'; nbuf[1] = 0;
    if (v != 0.0) {
        // C30-10 第四十七刀 / 第五十六刀钉的两档有效位数: 恒 P 位 (Double 15 / Single 7) 再剥尾零,
        // 不是「最短往返」—— 1/7 在 VB6 是 0.1428571, 不是 0.14285715。
        // 阈值必须用**舍入之后**的指数判: 999999999999999.9 本身 <1E+15, 先舍到 15 位有效数字
        // 变成 1.00000000000000E+15 才转指数 (真机读数 "1E+15")。
        const int prec = isSingle ? 7 : 15;
        char ebuf[64];
        snprintf(ebuf, sizeof(ebuf), "%.*e", prec - 1, v);
        char* ep = strchr(ebuf, 'e');
        int exp10 = ep ? atoi(ep + 1) : 0;
        if (ep) *ep = 0;                            /* ebuf = 尾数（带符号与小数点） */
        const int nsig = vb6_num_trim_zeros(ebuf);
        const int decpt = exp10 + 1;                /* 小数点前的位数（0.x 为 0 或负） */
        if (decpt <= prec && nsig - decpt <= prec) {
            int dec = prec - 1 - exp10;
            if (dec < 0) dec = 0;
            if (dec > 60) dec = 60;
            snprintf(nbuf, (size_t)cap, "%.*f", dec, v);
            vb6_num_trim_zeros(nbuf);
        } else {
            snprintf(nbuf, (size_t)cap, "%sE%+03d", ebuf, exp10);
        }
    }
    return (int32_t)strlen(nbuf);
}

BSTR vb6_NumToBSTRDefault(double v, int isSingle) {
    char nbuf[128];
    wchar_t wbuf[128];
    if (vb6_NumToTextA(nbuf, sizeof(nbuf), v, isSingle) == 0) return vb6_BSTR_FromStr(L"");
    MultiByteToWideChar(CP_ACP, 0, nbuf, -1, wbuf, 128);
    return vb6_BSTR_FromStr(wbuf);
}

// 账 #305 §11.296 (第四百五十九刀): Currency → 默认数值文本的**唯一主人**。
// 真机读数 (VB6Mini 6.00.9782, 探针 .temp/cur_real 的 A/B/E/G 段): Currency 出字恒为
// 定点、最多 4 位小数、去尾零, 而且**不受 15 位有效数字的约束**:
//   922337203685477.5807@ → "922337203685477.5807"    100000000000000@ → "100000000000000"
//   123456789012345.6789@ → "123456789012345.6789"    0.0001@ → "0.0001"   2.00@ → "2"
// Print / CStr / Format(x, "") / 拼串同一口径 (E01/E03/E07); 负零不出现 (CCur("-0.00001") = "0")。
// 改前三条路都把它当 Double 走 15 位: Debug.Print 的 %g 打 "9.22337e+14", CStr 打
// "9.22337203685478E+14", 123456789012.3456 打 "123456789012.346" (丢第 16 位), 1E+14 打 "1E+14"。
// 入参是**定标整数** (值 × 10000): Variant 里的 cyVal 直接交, double 承载的值先过
// vb6_CurrencyScale (§11.159 那一位主人) —— 这里不另写取整。
int32_t vb6_CurScaledTextA(char* buf, int32_t cap, int64_t scaled) {
    if (scaled == 0) {
        if (cap > 0) { buf[0] = '0'; buf[1] = '\0'; }
        return 1;
    }
    const int neg = scaled < 0;
    /* INT64_MIN 取负会溢出: 先 +1 再取反、再补回 1 (与 INT64_MIN = -9223372036854775808 对得上)。 */
    const uint64_t m = neg ? (uint64_t)(-(scaled + 1)) + 1u : (uint64_t)scaled;
    const uint64_t q = m / 10000u;
    const uint64_t r = m % 10000u;
    int n;
    if (r == 0) {
        n = snprintf(buf, (size_t)cap, neg ? "-%llu" : "%llu", (unsigned long long)q);
    } else {
        /* 尾零剥到第一个非零位: 5000 → "5"、4500 → "45"、450 → "045" (fd = 保留的小数位数)。 */
        uint64_t shown = r;
        int fd = 4;
        while (shown % 10u == 0) { shown /= 10u; fd--; }
        n = snprintf(buf, (size_t)cap, neg ? "-%llu.%0*llu" : "%llu.%0*llu",
                     (unsigned long long)q, fd, (unsigned long long)shown);
    }
    return (n > 0) ? n : 0;
}

BSTR vb6_CStrCurScaled(int64_t scaled) {
    char nbuf[48];
    vb6_CurScaledTextA(nbuf, sizeof(nbuf), scaled);
    wchar_t wbuf[48];
    MultiByteToWideChar(CP_ACP, 0, nbuf, -1, wbuf, 48);
    return vb6_BSTR_FromStr(wbuf);
}

// _Generic 分派的两枚入口 (与 vb6_CStrDbl 那一对同款, 见 vb6rtl_builtin.h): Currency 档的
// 属性读在拼接语境下同样可能交回 BSTR / VARIANT, 出口不许比 Double 那一支更窄。
BSTR vb6_CStrCurFromBSTR(BSTR s) {
    return vb6_CStrCur(vb6_Val(s));
}
BSTR vb6_CStrCurFromVariant(vb6_VARIANT v) {
    // 槽里本来就是 VT_CY 时按定标整数出字 (不先落 double 丢第 16 位); 其余档走数值强制。
    if (v.vt == vb6_vtCurrency) return vb6_CStrCurScaled(v.cyVal);
    return vb6_CStrCur(vb6_VariantToDouble(v));
}
#ifdef vb6_CStrCur
#undef vb6_CStrCur   // vb6rtl_builtin.h 的 _Generic 宏在定义处必须关闭
#endif
BSTR vb6_CStrCur(double v) {
    return vb6_CStrCurScaled(vb6_CurrencyScale(v));
}
// Fix 135 / Fix RND-SEQ: VB6 Rnd/Randomize 的**真实**实现。
// 依据 = MSVBVM60.dll 反汇编 (rtcRandomize @ RVA 0x486B1 / rtcRandomNext @ 0x4871A,
// 折叠工人 0x660EDF4A) + 真 VB6 6.00.9782 探针逐值核对 (28 段序列全等)。
//   状态: 24-bit LCG, state = (state * 1140671485 + 12820163) & 0xFFFFFF
//   输出: state / 2^24        (Single, 24 位尾数可精确表示)
//   初值: 0x50000
//   Randomize n (有参):
//       u = (double)n 的**高 32 位**; fold = ((u & 0xFFFF) << 8) ^ ((u >> 8) & 0xFFFF00)
//       state = fold | (old_state & 0xFF0000FF)     ← 低字节沿用旧状态, 不是取整截断
//   Randomize (无参): 同一 fold, 但输入是 Timer 的 **Single 位型** (VB6 先 fstp dword)
//   Rnd(n<0): u = (float)n 的位型; state = (((uint32_t)u >> 24) + u) & 0xFFFFFF; 再走一步
//   Rnd(0):   返回当前 state, 不推进
//   Rnd(n>0)/Rnd: 走一步
// 三条容易踩的: (1) 连投同一整数种子**不复现**序列 (低字节继承);
//   (2) `Randomize 0` 是确定性的 fold=0, 不是 Timer; (3) 非整数种子的归一化是折半 XOR,
//   不是 float→int 截断。
static int32_t g_rndState135 = 0x50000;

static int32_t vb6_rndFoldState(uint32_t u) {
    uint32_t fold = (((u & 0xFFFFu) << 8) ^ ((u >> 8) & 0xFFFF00u)) & 0xFFFFFFu;
    return (int32_t)((fold | ((uint32_t)g_rndState135 & 0xFF0000FFu)) & 0xFFFFFFu);
}

static int32_t vb6_rndStep(int32_t s) {
    return (int32_t)(((int64_t)s * 1140671485LL + 12820163LL) & 0xFFFFFF);
}

float vb6_Rnd(double seed) {
    if (seed == 0.0) {
        return (float)g_rndState135 / 16777216.0f;    /* 0: 重复上一个 (不推进) */
    }
    if (seed < 0.0) {
        /* 负参: 用 Single 位型重播种 —— MSVBVM60: ((u >> 24) + u) & 0xFFFFFF */
        float f = (float)seed;
        uint32_t u;
        memcpy(&u, &f, sizeof(u));
        g_rndState135 = (int32_t)(((u >> 24) + u) & 0xFFFFFFu);
    }
    g_rndState135 = vb6_rndStep(g_rndState135);
    return (float)g_rndState135 / 16777216.0f;
}

/* Randomize <expr>: u 取 double 的高 32 位 (rtcRandomize 先 __vbaR8Var 再 fstp qword) */
void vb6_Randomize(double seed) {
    uint64_t bits;
    memcpy(&bits, &seed, sizeof(bits));
    g_rndState135 = vb6_rndFoldState((uint32_t)(bits >> 32));
}

/* 裸 Randomize: VB6 用 Timer 的 **Single** 位型 (660486E4 调 Timer 后 fstp dword) */
void vb6_RandomizeTimer(void) {
    float f = (float)vb6_Timer();
    uint32_t u;
    memcpy(&u, &f, sizeof(u));
    g_rndState135 = vb6_rndFoldState(u);
}

// ============================================================
// 转换函数
// ============================================================

// ============================================================
// 溢出检查 (Error 6)
// ============================================================
// VB6 对窄整型 (Byte/Integer/Long) 的**收窄赋值**是查表的: 值落在目标范围外就抛
// run-time error 6 "Overflow", 由 `On Error Resume Next` / `On Error GoTo` 正常捕获。
// 此前这一族是纯 C 截断 (`uint8_t a = 0; a = (-1);` ⇒ a=255), 即 ai/009 §5.10
// 记的那条 P3 缺口 —— 用户写 `a = -1` 得到 255 而不是报错, 属静默错编。
// 范围值取自 VB6 手册: Byte 0~255 / Integer -32768~32767 / Long -2147483648~2147483647。
//
// 口径说明 (与 VB6 的两处差别, 都是**已知取舍**, 不是漏):
//   (1) 取整沿用 VB6 的**银行家舍入** (半值取偶), 见下方 vb6_FltToLng。
//       rev37 那段曾把"半值远离零"写成保留取舍, Fix 431 已按真 VB6 读数改回:
//       参考图 Corporate Hierarchy 里 `34 * 1.25 = 42.5` 落 42、
//       `10 * 1.25 = 12.5` 落 12 (树线列 x=80/122/164, 半值远离零会是 82/125/168)。
//   (2) `On Error Resume Next` 下 vb6_RaiseError 提前返回, 此时本函数返回**被截断**的
//       值并真的存进目标; VB6 那边是**放弃这次赋值、目标保持原值**。表达式的形状
//       (而不是语句块) 决定了这个差别: 同一个 vb6_ChkXxx 要同时服务赋值 / 函数返回 /
//       For 界 / 数组下标, 没法在那些位置发多语句块。相对"完全不检查", 这已经
//       收窄到只差 Resume Next 下的存值。
// Fix <vbeclipse> rev37: **撤净 P48 探针** (定位 Charts2020 x86 的 error 6)。
//   探针结论: 越界值恒为 `v=-2147483648 lo=0 hi=255`。lo/hi 唯一来自 vb6_CByte
//   内部那道闸门 (x86 生成码 vb6_ChkByte 零命中), 而 `(Abs(Opacity)/100)*255`
//   交出 -2147483648 只有一种成因: **Opacity 形参里装的是 OLE_COLOR 值**
//   (&H80000000 = 系统色标志位, RGBtoARGB 自己第一行就 `If (RGBColor And
//   &H80000000)` 判它) ⇒ 真正的缺陷是**调用点实参错位**, 不是 CByte 的检查。
//   本函数是全局溢出安全网, 一律按原样保留, 不因这一次定位而放宽。
static int32_t vb6_OvfChk(int64_t v, int64_t lo, int64_t hi) {
    if (v < lo || v > hi) {
        vb6_RaiseError(6, vb6_BSTR_FromStr(L"Overflow"));
    }
    return (int32_t)v;
}
uint8_t vb6_ChkByte(int32_t v) { return (uint8_t)vb6_OvfChk(v, 0, 255); }
int16_t vb6_ChkInt(int32_t v)  { return (int16_t)vb6_OvfChk(v, -32768, 32767); }
int32_t vb6_ChkLong(int64_t v) {
    return (int32_t)vb6_OvfChk(v, -2147483647LL - 1, 2147483647LL);
}

/* 账 #248: 浮点→整数目标的取整**只有这一处**答案。
   为什么单开一条：发码把浮点表达式直接递进 vb6_ChkLong(int64_t) —— C 在调用边界上按
   截断转换，于是 `l = 6.73` 交 6、`l = 7 / 2` 交 3；而**同一句**写成 `l = CLng(7 / 2)`
   走 round() 交 4。同一件事两个答案，正是本仓反复量出来的"同一个决定抄了两遍"那一族
   (#234 拿 DC / #235 画笔色 / #239 笔位 / #247 几何宿主路) 的最新一例。
   半值按 VB6 的**银行家舍入**（取偶）。rev37 曾把"半值远离零"写成保留取舍，Fix 431
   用真 VB6 的参考图读数把它推翻了（见文件头的口径说明 (1)）：`34 * 1.25 = 42.5`
   在 VB6 落 42、`10 * 1.25 = 12.5` 落 12，round() 会给出 43/13，Corporate Hierarchy
   的树线列因此整列偏移 2px、首行文字上移 1px，文字行带被并成少一行。
   负号这边同一条规则：`CLng(-2.5) = -2`、`CLng(-3.5) = -4`（floor 后看奇偶）。 */
int64_t vb6_FltToLng(double x) {
    // §11.206 (第二百二十三刀): 身子提到 vb6_RoundHalfEven —— 与 Round 同一份答案。
    return (int64_t)vb6_RoundHalfEven(x);
}

#ifdef vb6_CInt
#undef vb6_CInt      // vb6rtl_builtin.h 的 _Generic 宏在定义处必须关闭
#endif
// CInt/CLng/CByte 在 VB6 里同样查表 (`CByte(300)` = Error 6), 不是截断。
int16_t vb6_CInt(double x) { return (int16_t)vb6_OvfChk(vb6_FltToLng(x), -32768, 32767); }
#ifdef vb6_CLng
#undef vb6_CLng
#endif
int32_t vb6_CLng(double x) {
    return (int32_t)vb6_OvfChk(vb6_FltToLng(x), -2147483647LL - 1, 2147483647LL);
}
#ifdef vb6_CDbl
#undef vb6_CDbl
#endif
double vb6_CDbl(double x) {
    return x;
}
// Fix 158r: CLng 的 BSTR 实参 (UDT 单元格 .Text 等) 需先解析为 double
// 账 #416: 解析那一句改问 vb6_NumVal (唯一那位主人) —— 以前这四枚直接吃 vb6_Val(宽松)，
// 于是 `CLng(s)` 里 s 是 String 变量时报 13、而 .Text 这类**同样形状**的文本静默给 0。
int32_t vb6_CLngBSTR(BSTR s) { return vb6_CLng(vb6_NumVal(s)); }
// Fix 158q: CDbl/CInt/CCur 的 BSTR 重载 (UDT 字段 .Text 等)
double  vb6_CDblBSTR(BSTR s) { return vb6_NumVal(s); }
int16_t vb6_CIntBSTR(BSTR s) { return vb6_CInt(vb6_NumVal(s)); }

// §11.273 (第二百九十一刀): `Error <文本>` / `Error <Variant>` 两形 —— 真机 P318 T01..T15 与
// P318B W01..W16 的逐格读数：
//   · 文本按 VB6 的严格数值解析（vb6_NumVal 那位主人）：“5”/“ 5 ”/“+7”→“5,5,7”；“1e3”→“1000；
//     “1,000”→“1000；“&H10”→“16（写成号 6，描述 Overflow 回表）；
//     “5abc” / “$5” / “5%” / 空串 / 全空格 ⇒ 直接 13（**不**再进号门）；
//   · Variant：Null ⇒ 94、Empty/False ⇒ 0 ⇒ 5、True ⇒ -1 ⇒ 5（照 vb6_VariantConvNum 那条）；
//   · 两形解析出数之后与 `Error 5.6` 走**同一条**号门（CLng 银行家取整；0/负/>65535 改报 5）。
// 既往这两形的发码是 `vb6_ErrorStmt((double)(BSTR))` / `(double)(vb6_VARIANT)` —— 直接 C2440。
void vb6_ErrorStmtStr(BSTR s) { vb6_ErrorStmt(vb6_NumVal(s)); }
// §11.274 (第二百九十二刀): `Error <对象>` 两形 —— 真机 P319/P319B/P321 读数：
//   · 活的 Collection ⇒ 450（X06/X07/R8 三格同数）；
//   · Nothing（`Dim o As Object` 未赋值 / `Set o = Nothing` / `Set v = Nothing`）⇒ 91。
//   对象**不是**“数值 0”：以前 `Error <Variant 装对象>` 落到 vb6_VariantConvNum ⇒ 0 ⇒ 5，
//   而 `Error <Object 变量>` 直接发 `(double)(void*)` 压根编不过（C2440，K319 实测）。
//   号门与描述仍归 vb6_ErrRaise 那位主人（描述传 NULL 走默认表）。
void vb6_ErrorStmtVar(vb6_VARIANT v) {
    if (v.vt == vb6_vtDispatch) {
        if (v.pdispVal == NULL) { vb6_ErrRaise(91, NULL, NULL); return; }
        vb6_ErrRaise(450, NULL, NULL);
        return;
    }
    vb6_ErrorStmt(vb6_VariantConvNum(v));
}
void vb6_ErrorStmtObj(void* pObj) {
    if (pObj == NULL) { vb6_ErrRaise(91, NULL, NULL); return; }
    vb6_ErrRaise(450, NULL, NULL);
}
// §11.159 (第一百七十六刀): 折数只问 vb6_CCur 一位主人 —— 改前这里自己又写了一遍
// `round(d*10000)/10000`, 于是 CCur("3.00005") 与 `c = 3.00005` 两条路在 A5 那格里
// 各给一个答案 (前者 3.0001 / 后者 3.0000)。
// 写成两句而不是嵌套一句: KEEPS 表（check_owned_temp_keeps.ps1）从**外层调用**取
// 形参去向, 嵌套写法会让它停在 vb6_CCur 的 double 形参上（handoff-to-plain），
// 看不见里层那一次直读。拆开后证据仍是 handoff-reads:vb6_NumVal —— 与改前逐字相同，
// 语义不变。另: check_conv_strict_parse 的 R3 会数本文件里 NumVal 的调用点
// （十枚入口），注释里也别写出带括号的调用形。
double  vb6_CCurBSTR(BSTR s) { double d = vb6_NumVal(s); return vb6_CCur(d); }

// ai/032: 无符号/窄整型转换函数 (CSByte/CUInt/CULng/CULngLng)。
// 口径与上面 CInt/CLng/CByte 一致:
//   · 取值先走 vb6_FltToLng (半值远离零的 round, 与既有三档同一个答案);
//   · 越界按 VB6 语义报 Error 6 (vb6_OvfChk), 不是静默截断 —— `CByte(300)` 那条先例。
// CULngLng 的上界 (2^64-1) 装得下 double 的整数域, 故只挡负数。
#ifdef vb6_CSByte
#undef vb6_CSByte      // vb6rtl_builtin.h 的 _Generic 宏在定义处必须关闭
#endif
int8_t vb6_CSByte(double x) { return (int8_t)vb6_OvfChk(vb6_FltToLng(x), -128, 127); }
#ifdef vb6_CUInt
#undef vb6_CUInt
#endif
uint16_t vb6_CUInt(double x) { return (uint16_t)vb6_OvfChk(vb6_FltToLng(x), 0, 65535); }
#ifdef vb6_CULng
#undef vb6_CULng
#endif
uint32_t vb6_CULng(double x) {
    int64_t t = vb6_FltToLng(x);
    (void)vb6_OvfChk(t, 0, 4294967295LL);
    return (uint32_t)t;
}
#ifdef vb6_CULngLng
#undef vb6_CULngLng
#endif
uint64_t vb6_CULngLng(double x) {
    if (x < 0) (void)vb6_OvfChk(-1, 0, 0);   // 负数 → 走既有溢出通道报 Error 6
    return (uint64_t)vb6_FltToLng(x);
}
// CLngLng: 阶梯里有符号的 64 位那一档。x64 的界 (int64 全域) 装得下 double 的整数域,
// 故不能像 CULngLng 那样只挡一侧 —— 与 CLngPtr 的 x64 分支同款: 界先于转换挡住
// (round/(int64_t) 对越界 double 是 UB, 没有窄缝可倚赖)。
#ifdef vb6_CLngLng
#undef vb6_CLngLng
#endif
int64_t vb6_CLngLng(double x) {
    if (x >= 9223372036854775808.0 || x < -9223372036854775808.0)
        (void)vb6_OvfChk(-1, 0, 0);   // 越界 → 走既有溢出通道报 Error 6
    return vb6_FltToLng(x);
}
// ai/032: 字符串实参入口 (口径同 Fix 158r 的 vb6_CLngBSTR)。
// 账 #416: 这一族也改问 vb6_NumVal —— 十进制、"&H"/"&O" 前缀、区域分隔符全由那一位主人答，
// 这里不再留第二条解析路 (以前注释说「前缀式到不了这里」，那是 vb6_Val 自己抄了一份 &H 解析
// 造成的假象，两处两份答案)。
int8_t   vb6_CSByteBSTR(BSTR s)   { return vb6_CSByte(vb6_NumVal(s)); }
uint16_t vb6_CUIntBSTR(BSTR s)    { return vb6_CUInt(vb6_NumVal(s)); }
uint32_t vb6_CULngBSTR(BSTR s)    { return vb6_CULng(vb6_NumVal(s)); }
uint64_t vb6_CULngLngBSTR(BSTR s) { return vb6_CULngLng(vb6_NumVal(s)); }
int64_t  vb6_CLngLngBSTR(BSTR s)  { return vb6_CLngLng(vb6_NumVal(s)); }

// twinBASIC 形 CLngPtr (doc.twinbasic.vb6.pro .../Conversion/CLngPtr.html): 转 LongPtr。
// 值域按目标架构: x86 = Long (文档 "Long on 32-bit"), x64 = 整个 int64 ("LongLong")。
// 同族口径: vb6_FltToLng (round) + vb6_OvfChk (越界 Error 6)。
// x64 的界先于转换挡住: round/(int64_t) 对越界 double 是 UB; CLng 那侧倚赖"UB 值
// 必落 int32 界外"过 OvfChk, 这里界就是 int64 全域, 没有可倚赖的窄缝。 */
#ifdef vb6_CLngPtr
#undef vb6_CLngPtr   // vb6rtl_builtin.h 的 _Generic 宏在定义处必须关闭
#endif
intptr_t vb6_CLngPtr(double x) {
#ifdef _WIN64
    if (x >= 9223372036854775808.0 || x < -9223372036854775808.0)
        (void)vb6_OvfChk(-1, 0, 0);   // 越界 → 走既有溢出通道报 Error 6
    return (intptr_t)vb6_FltToLng(x);
#else
    return (intptr_t)vb6_OvfChk(vb6_FltToLng(x), -2147483647LL - 1, 2147483647LL);
#endif
}
intptr_t vb6_CLngPtrBSTR(BSTR s) { return vb6_CLngPtr(vb6_NumVal(s)); }

BSTR vb6_CStr(vb6_VARIANT x) {
    // §11.276 (第二百九十四刀): 对象进字符串站 —— 真机 P325 C01/C12：
    // Nothing ⇒ "" + **91**、活对象 ⇒ "" + **450**。改前 "" + 0；Len 那条间接路
    // （vb6_LenV → vb6_VariantToString）还会把对象指针当 BSTR 读长度（C15 垃圾值）。
    if (x.vt == vb6_vtDispatch) {
        vb6_VariantRequireScalar(x);
        return vb6_BSTR_FromStr(L"");
    }
    // §11.224 (第二百四十二刀): 变体槽里的 vbNullString 要**原样交回 NULL** ——
    // 真机 .temp/k232p/P348 的 N9: `v = vbNullString: StrPtr(CStr(v))` = 0，
    // 而 N10 `v = ""` 是非 0。改前一律过 Format，NULL 被洗成空串，赋值再传到变量上就失真了。
    if (x.vt == vb6_vtBSTR && !x.bstrVal) return NULL;
    return vb6_Format(x, NULL, 1, 1);
}

// C30-11 第六十二刀: Null 转换站（VB6 口径：Null → String 一律 94）。
// 读数 .temp/null/oracle_null.vbs: CStr 94 / Asc 94 / Replace 94 / Join 分隔符 94 /
// Split 源 94（VB6 的通用规则是"String 形参收 Null ⇒ 94"，VBScript 对 Len/Trim 那几格
// 宽松成 0，按宿主差异记账，不当真值）。
// 为什么单独开一枚而不改 vb6_CStr：`&` 与 Debug.Print 仍走宽松口径
// （前者 VB6 是 Null 传播、后者打印文本 "Null"，两格都另算）。
extern void* vb6_ComGetDefaultValue(void* disp);
extern vb6_VARIANT vb6_VariantFromComResult(void* v);
// 值上下文里拿到 COM 调用返回的对象（如 Recordset.Fields(0)）: VB6 自动取默认成员
// (Fields(n).Value)，这里只在结果确实是 dispatch 对象时做一次默认成员取值。
vb6_VARIANT vb6_ComDefaultVariant(vb6_VARIANT v) {
    if (v.vt == vb6_vtDispatch && v.pdispVal) {
        void* dv = vb6_ComGetDefaultValue((void*)v.pdispVal);
        if (dv) return vb6_VariantFromComResult(dv);
    }
    return v;
}

// b961: IsNull(obj) helper — evaluate the object's default member (Field.Value for
// ADODB.Field) and test whether it is Null.  Returns VB6 Boolean (-1/0).
int32_t vb6_IsNullDispatchValue(void* disp) {
    if (!disp) return 0;
    void* dv = vb6_ComGetDefaultValue(disp);
    if (!dv) return 0;
    vb6_VARIANT got = vb6_VariantFromComResult(dv);
    int32_t r = (got.vt == vb6_vtNull) ? -1 : 0;
    vb6_VariantClear(&got);
    return r;
}

BSTR vb6_CStrStrict(vb6_VARIANT x) {
    if (x.vt == vb6_vtNull) {
        vb6_ErrRaise(94, vb6_BSTR_FromStr(L"VBA.Conversion"),
                     vb6_BSTR_FromStr(L"Invalid use of Null"));
        // 第八十一刀: 给读侧（vb6_Asc）一个可判的痕迹 —— 这只空串是「转换失败」
        // 交回来的，不是程序里真的空了。目标不是整型标量、发不出语句级中止守卫的
        // 那一形（`nc = Asc(nv2)`，nc 是 Variant）靠这个标记把 94 与 5 分开。
        vb6_ConvFailMark();
        return vb6_BSTR_Empty();  /* 不可达 */
    }
    return vb6_CStr(x);
}

// §11.225 (第二百四十三刀): `&` 的操作数折算 —— VB6 的 `&` 是**唯一**允许 Null 走过去的
// 串运算：Null 当空串用（不是 "Null" 文本，也不是 94）。真机 .temp/k233p/P350/P352/P353：
//   v = Null:  "x" & v  ⇒ "x" (err=0)          v = Null:  "[" & v & "]" ⇒ "[]"
//   v = Empty: "x" & v  ⇒ "x"                  v = Null:  Len(v & "") ⇒ 0
// 交回 NULL（而不是空 BSTR）是本仓的口径：`vb6_BSTR_Concat` 把 NULL 当长度 0，
// 而 §11.224 之后 NULL 与 "" 在 `StrPtr` 面上是两件事，串接站自己会造新串。
BSTR vb6_AmpStr(vb6_VARIANT v) {
    if (v.vt == (vb6_vartype)vb6_vtNull) return NULL;
    if (v.vt == (vb6_vartype)vb6_vtEmpty) return vb6_BSTR_FromStr(L"");
    // §11.276: `&` 对对象的口径与其它站**不同** —— 真机 P325 C05/C06/C14：
    // Nothing ⇒ "" + **13**（Type mismatch），活对象 ⇒ "" + **450**。
    // §11.283 (第三百零一刀): P339 E05/E17 把这一档拆成两半 —— v 装宿主伪对象
    // (Collection) ⇒ **438**（P325 的 450 是**工程类**那一档，两者在真机上不同）。
    if (v.vt == vb6_vtDispatch) {
        if (v.pdispVal == NULL) vb6_ErrRaise(13, NULL, NULL);
        else if (vb6_Host_IsHostObject((void*)v.pdispVal)) vb6_ErrRaise(438, NULL, NULL);
        else vb6_ErrRaise(450, NULL, NULL);
        return vb6_BSTR_FromStr(L"");
    }
    return vb6_CStr(v);
}

// §11.225: **两侧**都能是 Null 时，结果可以是 Null。真机读数（.temp/k233p）：
//   v = Null: w = Null:  x = v & w  ⇒ 94 "Invalid use of Null"（String 目标）
//   v = Null: w = Null:  y = v & w  ⇒ IsNull(y) = True（Variant 目标，err=0）
// 即：Null 传播只在**两边都 Null** 时发生，一侧 Null 一律当空串。运算符本身不报错，
// 94 由下游（String 目标）自己报 —— 所以这里交回 Variant，不在这里 raise。
vb6_VARIANT vb6_AmpVar(vb6_VARIANT a, vb6_VARIANT b) {
    if (a.vt == (vb6_vartype)vb6_vtNull && b.vt == (vb6_vartype)vb6_vtNull)
        return vb6_VariantNull();
    return vb6_VariantString(vb6_BSTR_ConcatFree(vb6_AmpStr(a), vb6_AmpStr(b)));
}

// C30-11 第七十五刀 (§B223): 「String 右值 → Double 目标」赋值站。
// 真 VB6 是隐式 String→Double: 数字串折成数 ("1.5" ⇒ 1.5), 其余含空串 ⇒ **13**
// (Type mismatch), 且**目标不变** (与 94 那一族同一口径)。以前这一形把 BSTR 裸交给
// double ⇒ 编译期 C2440 (探针 F2 `d = Null & ""` / F3 `d = CStr(Null)`, 真引擎两格
// 都是 13) —— 也就是说没有存量「编译通过」的依赖可破坏, 所以这里直接按 VB6 口径补上。
// 不改成 `vb6_NumVal` (Val 口径, 永不报错、2.5abc 也折 2.5): VB6 的赋值转换是**严格**的。
void vb6_Dbl_AssignFromBSTR(double* target, BSTR src) {
    const wchar_t* p = src ? src : L"";
    while (*p == L' ' || *p == L'\t' || *p == L'\r' || *p == L'\n') p++;
    wchar_t* end = NULL;
    double v = wcstod(p, &end);
    int ok = (end != p);
    if (ok) {
        while (*end == L' ' || *end == L'\t' || *end == L'\r' || *end == L'\n') end++;
        ok = (*end == L'\0');
    }
    if (!ok) {
        vb6_ErrRaise(13, vb6_BSTR_FromStr(L"VBA.Information"),
                     vb6_BSTR_FromStr(L"Type mismatch"));
        return;   /* 目标一字不动 */
    }
    *target = v;
}

// C30-11 第七十六刀 (§B224): Null 落到 Boolean / Double 目标上 —— 真机读数
// (NullExtProbe A2 `d = (Null = "")` ⇒ d 不变 / err=94; A4 `b = (Null = "")` ⇒ b 不变 /
// err=94) 是「报 94 且**目标不变**」。以前发 `b = vb6_VariantToLong(...)`，raise 之后
// 照常把 0 / False 写进目标 —— 错误号对了、值被清了。与第七十三刀那枚 BSTR 出口同一个口径。
void vb6_Bool_AssignFromVariant(int16_t* target, vb6_VARIANT src) {
    if (src.vt == (vb6_vartype)vb6_vtNull) {
        vb6_ErrRaise(94, vb6_BSTR_FromStr(L"VBA.Conversion"),
                     vb6_BSTR_FromStr(L"Invalid use of Null"));
        return;   /* 目标一字不动 */
    }
    *target = (int16_t)vb6_VariantToLong(src);
}

void vb6_Dbl_AssignFromVariant(double* target, vb6_VARIANT src) {
    if (src.vt == (vb6_vartype)vb6_vtNull) {
        vb6_ErrRaise(94, vb6_BSTR_FromStr(L"VBA.Conversion"),
                     vb6_BSTR_FromStr(L"Invalid use of Null"));
        return;   /* 目标一字不动 */
    }
    // C30-11 第九十七刀 (§11.75): 文本档 —— 真机 E9 `d = v (abc)` ⇒ 13 + 目标不动；
    // 改前这里落到宽松的 vb6_VariantToDouble（"abc" ⇒ 0.0、不报错），目标被写成 0。
    // 与上面 vb6_Dbl_AssignFromBSTR 是同一口径（严格折数、非数字 ⇒ 13），直接复用它。
    if (src.vt == (vb6_vartype)vb6_vtBSTR) {
        vb6_Dbl_AssignFromBSTR(target, src.bstrVal);
        return;
    }
    *target = vb6_VariantToDouble(src);
}

// §11.255 (第二百七十三刀): Currency 目标的 Null 口径。真机 P282 C3x `cc = Null` ⇒
// cc 仍 2.5 / err=94; P280 C1 `cc = (Trim(Null) = "")` 同。
// 改前这一档发 `cc = vb6_CCur(vb6_VariantToDouble(...))`，而 VariantToDouble 是**宽松**的
// (Val 那一族靠它) ⇒ Null 折成 0、不报错，目标被清成 0。与上面两枚同一个口径: 94 且目标不动。
void vb6_Cur_AssignFromVariant(double* target, vb6_VARIANT src) {
    if (src.vt == (vb6_vartype)vb6_vtNull) {
        vb6_ErrRaise(94, vb6_BSTR_FromStr(L"VBA.Conversion"),
                     vb6_BSTR_FromStr(L"Invalid use of Null"));
        return;   /* 目标一字不动 */
    }
    if (src.vt == (vb6_vartype)vb6_vtBSTR) {
        double d = 0.0;
        vb6_Dbl_AssignFromBSTR(&d, src.bstrVal);   /* 非数字串 ⇒ 13, d 不动 */
        *target = vb6_CCur(d);
        return;
    }
    *target = vb6_CCur(vb6_VariantToDouble(src));
}

// §11.255 (第二百七十三刀): 赋值站「值位」那一形 —— `cc = <Null 可传播的右值>`。
// 与上面那枚同一个口径，只是形状不同: 那枚写指针，这枚返回值 (存不存在由 raise 决定)。
double vb6_CurFromVariantV(vb6_VARIANT v) {
    if (v.vt == (vb6_vartype)vb6_vtNull) {
        vb6_ErrRaise(94, vb6_BSTR_FromStr(L"VBA.Conversion"),
                     vb6_BSTR_FromStr(L"Invalid use of Null"));
        return 0.0;
    }
    if (v.vt == (vb6_vartype)vb6_vtBSTR) {
        double d = 0.0;
        vb6_Dbl_AssignFromBSTR(&d, v.bstrVal);
        return vb6_CCur(d);
    }
    return vb6_CCur(vb6_VariantToDouble(v));
}

// C30-11 第九十七刀 (§11.75): 「Double 目标 + Int/Fix/Abs(<整只 Variant 槽>)」的严格入参。
// 真机 (.temp/k93/vb6probe) E1 Int(v=Null)/E2 Abs(v=Null)/E3 Fix(v=Null) 落 Double ⇒
// 都是 [-1] err=94（目标不动）；E9 `d = v (abc)` ⇒ [-1] err=13。改前本仓 E1–E3 是
// 0/err0：发码 `vb6_Int(vb6_VariantToDouble(v))`，而 VariantToDouble **必须**保持宽松
// (Val 那一族靠它，见 check_conv_strict_parse.ps1 的 val-still-lenient) ⇒ 在这里加一枚
// 严格入口，发码站套在 vb6_Int/Fix/Abs 的实参位上：`vb6_Int(vb6_DblStrict(v))`。
// 它只负责 raise；「目标不动」由赋值站的守卫/临时量兜（序号变了就不写）。
double vb6_DblStrict(vb6_VARIANT v) {
    if (v.vt == (vb6_vartype)vb6_vtNull) {
        vb6_ErrRaise(94, vb6_BSTR_FromStr(L"VBA.Conversion"),
                     vb6_BSTR_FromStr(L"Invalid use of Null"));
        return 0.0;
    }
    if (v.vt == (vb6_vartype)vb6_vtBSTR) {
        double out = 0.0;
        vb6_Dbl_AssignFromBSTR(&out, v.bstrVal);   // 非数字 ⇒ 13，out 不动
        return out;
    }
    return vb6_VariantToDouble(v);
}

// M22: typed CStr overloads (C has no overloading, use suffix)
#ifdef vb6_CStrLong
#undef vb6_CStrLong   // vb6rtl_builtin.h 的 _Generic 宏在这里必须关闭, 否则函数定义被宏改写
#endif
BSTR vb6_CStrLong(int32_t x) {
    vb6_VARIANT v; memset(&v, 0, sizeof(v)); v.vt = (vb6_vartype)VT_I4; v.lVal = x;
    return vb6_Format(v, NULL, 1, 1);
}
// Fix 158q: 生成代码可能产出 vb6_CStrLong(<vb6_VARIANT 表达式>) —— With 后端 COM 属性
// (vb6_VariantFromComResult(vb6_ComGetProp(...))) 原生返回 VARIANT 却被当 Long 转 BSTR
// (VBFlexGridDemo PPVBFlexGridGeneral.c). msbuild_vs C2440 (无法从 vb6_VARIANT 转换到
// int32_t). vb6rtl_builtin.h 的 _Generic 直通到这里先解包.
BSTR vb6_CStrLongFromVariant(vb6_VARIANT v) {
    return vb6_CStrLong(vb6_VariantToLong(v));
}
#ifdef vb6_CStrDbl
#undef vb6_CStrDbl   // vb6rtl_builtin.h 的 _Generic 宏在这里必须关闭, 否则函数定义被宏改写
#endif
BSTR vb6_CStrDbl(double x) {
    vb6_VARIANT v; memset(&v, 0, sizeof(v)); v.vt = (vb6_vartype)VT_R8; v.dblVal = x;
    return vb6_Format(v, NULL, 1, 1);
}
// vbeclipse: 后期绑定 COM 读到的数值属性, codegen 会发成
//   vb6_CStrDbl(vb6_ComGetStringProp(_vb6_with_N, L"Ratio"))
// (BSTR 实参), 而本函数原签名只收 double → msbuild_vs C2440 ×4
// (ucPerspective.c 3333/3384/3453/3504; Folder.cls `Property Get Ratio() As Double`).
// 与 Fix 158q 的 vb6_CStrLongFromVariant 同款思路: 补一个 BSTR 入口, 由
// vb6rtl_builtin.h 的 _Generic 按实参 C 类型分派. BSTR → double 走 vb6_Val
// (与 vb6_CDblBSTR 同一条口径).
BSTR vb6_CStrDblFromBSTR(BSTR s) {
    return vb6_CStrDbl(vb6_Val(s));
}
BSTR vb6_CStrDblFromVariant(vb6_VARIANT v) {
    return vb6_CStrDbl(vb6_VariantToDouble(v));
}
// Fix 084m: LongLong (恒 64 位有符号) → String。
//   为什么另开一个函数而不复用 vb6_CStrLong: vb6_Format 不认识 VT_I8 (它只覆盖
//   vtInteger/vtLong/vtDouble/... 这一族), 走 vb6_CStrLong 会先被截成 int32_t
//   —— 实测 BigAdd(2e9,2e9)=4000000000 打成 -294967296。故这里直接按 64 位格式化,
//   不经过 VARIANT。VB6 的 CStr 对整数就是十进制无前导零的短形式, 与 %lld 一致。
BSTR vb6_CStrLongLong(int64_t x) {
    wchar_t buf[32];
    _snwprintf_s(buf, 32, _TRUNCATE, L"%lld", (long long)x);
    return vb6_BSTR_FromStr(buf);
}
// ai/032: ULong / ULongLong → String, **无符号十进制**。
//   为什么不经 vb6_Format: 那族只覆盖 vtInteger/vtLong/vtDouble 这一组有符号口径,
//   2^31 以上会被打成负数 (%d) —— 与 Fix 084m 另开 vb6_CStrLongLong 同一处理由。
//   VB6/VB.NET 的 CStr 对整数就是十进制短形式, 与 %u/%llu 一致。
#ifdef vb6_CStrULong
#undef vb6_CStrULong   // _Generic 宏必须关闭, 否则函数定义被宏改写
#endif
BSTR vb6_CStrULong(uint32_t x) {
    wchar_t buf[16];
    _snwprintf_s(buf, 16, _TRUNCATE, L"%u", (unsigned)x);
    return vb6_BSTR_FromStr(buf);
}
#ifdef vb6_CStrULongLong
#undef vb6_CStrULongLong
#endif
BSTR vb6_CStrULongLong(uint64_t x) {
    wchar_t buf[32];
    _snwprintf_s(buf, 32, _TRUNCATE, L"%llu", (unsigned long long)x);
    return vb6_BSTR_FromStr(buf);
}
// ai/032: Variant 解包入口 (同 Fix 158q 的 vb6_CStrLongFromVariant)。用 LongPtr
// 那一档取数 —— vb6_VariantToLong 只接 VT_I4 家族, 对 VT_UI8/VT_I8 会答 0。
BSTR vb6_CStrULongFromVariant(vb6_VARIANT v) {
    return vb6_CStrULong((uint32_t)vb6_VariantToLongPtr(v));
}
BSTR vb6_CStrULongLongFromVariant(vb6_VARIANT v) {
    return vb6_CStrULongLong((uint64_t)vb6_VariantToLongPtr(v));
}
// Fix 117c: Single → String 必须保留 VT_R4 (7 位有效数字 + 最短往返), 否则
// CSng(21.1) 会像 Double 一样打印成 "21.1000003814697"。
BSTR vb6_CStrSingle(float x) {
    vb6_VARIANT v; memset(&v, 0, sizeof(v)); v.vt = (vb6_vartype)VT_R4; v.fltVal = x;
    return vb6_Format(v, NULL, 1, 1);
}
BSTR vb6_CStrBool(int16_t x) {
    vb6_VARIANT v; memset(&v, 0, sizeof(v)); v.vt = (vb6_vartype)VT_BOOL; v.boolVal = x;
    return vb6_Format(v, NULL, 1, 1);
}
BSTR vb6_CStrByte(uint8_t x) {
    vb6_VARIANT v; memset(&v, 0, sizeof(v)); v.vt = (vb6_vartype)VT_UI1; v.bVal = x;
    return vb6_Format(v, NULL, 1, 1);
}
#ifdef vb6_CStrDate
#undef vb6_CStrDate   // vb6rtl_builtin.h 的 _Generic 宏在这里必须关闭, 否则函数定义被宏改写
#endif
BSTR vb6_CStrDate(double x) {
    // Fix 175 当年在这里分叉: CStr(Date) 在**时间分量为 0** 时只给短日期，而共享的
    // vb6_Format(VT_DATE, NULL) 无条件拼「短 + 空格 + 长」。第一百零一刀 (§B203) 把那条规则
    // 搬进了它该住的地方 —— vb6_fmtLocaleGeneralDate（`!fmt` 那一臂现在问它）⇒ 这里的分叉与
    // 那一份手抄的 GetDateFormatW 一起撤掉，只剩一条路。它原来那条 1e-9 的容差也跟着作废 ——
    // 引擎本人的闸是「四入到整秒之后当日时分秒全为零」(两发尺: 500 毫秒不给、600 毫秒才给, 午夜前一毫秒
    // 连日期一起进位还不给)，只住在那条出口里。
    vb6_VARIANT v; memset(&v, 0, sizeof(v)); v.vt = (vb6_vartype)VT_DATE; v.dblVal = x;
    return vb6_Format(v, NULL, 1, 1);
}
// ComCtlsDemo: 后期绑定 COM 读到的 **Date** 属性, codegen 会发成
//   vb6_CStrDate(vb6_ComGetStringProp(_vb6_with_N, L"MinDate"))
// (BSTR 实参), 而 vb6_CStrDate 原签名只收 double → msbuild_vs C2440
// (PPDTPickerGeneral.c 208/209、PPMonthViewGeneral.c 207/208; 来源是
//  .pag 里 `TextMinDate.Text = .MinDate` 这条「Date 写进 Text」的读方向).
// 与 vb6_CStrDblFromBSTR 同款思路: 补一个 BSTR 入口, 由 vb6rtl_builtin.h 的
// _Generic 按实参 C 类型分派. 差别在于解析口径: 数值档用 vb6_NumVal, 而这里交给日期那一档
// 的主人 vb6_DateParse (账 #417 §B191: 文本→日期的解析站点全仓只留那一条), 否则 "2026/1/1"
// 会答 0. 落不到日期的 (空串/非日期文本) 由它报 13 —— 以前这里兜底问 vb6_Val, 那句「与
// vb6_CDate 保持一致」在 #417 之后已经不成立 (CDate 那一档改问 vb6_DateVal), 不再留第二套.
BSTR vb6_CStrDateFromBSTR(BSTR s) {
    return vb6_CStrDate(vb6_DateParse(s));
}
// ============================================================
// 类型检查
// ============================================================

int32_t vb6_IsNumeric(vb6_VARIANT v) {
    switch (v.vt) {
        case vb6_vtInteger: case vb6_vtLong: case vb6_vtSingle:
        case vb6_vtDouble: case vb6_vtCurrency: case vb6_vtByte:
        case vb6_vtBoolean:
        /* 账 #305 (§B138 尾巴): §B138 之后 x64 的 VarPtr/StrPtr/ObjPtr 交出去的就是这一档,
         * 它与 Long 同族 —— 少这一行就是同一份 VB 源码在两台机器上两个答案。 */
        case VT_I8:
        /* ai/032 §6.6: 无符号两档也是数值子类型 (同一条口径: 问的是「是不是数」)。 */
        case (vb6_vartype)VT_I1:    /* ai/032 §6.9: 小整型两档同族, 问的还是「是不是数」 */
        case (vb6_vartype)VT_UI2:
        case (vb6_vartype)VT_UI4:
        case (vb6_vartype)VT_UI8:
        /* 账 #305 (§B141): Decimal 也是数值子类型 —— VB6 的 IsNumeric(CDec(...)) 恒真。
         * 与上面那档同一条口径（这一族问的是「这枚 Variant 里是不是数」）。 */
        /* 账 #305 §11.172 (第一百八十九刀): Empty 也是「数」—— 真机 P215 E1 `IsNumeric(Empty)`
         * 与 V1（`v = Empty` 后 `IsNumeric(v)`）都是 **True**；本仓以前落到 default 答 False。
         * 依据是 Empty 的缺省值就是 0（数值语境里与 0 同用），与 Null 不同：
         * E3 `IsNumeric(Null)` 真机 False。左边几行各自都写着同一条口径
         * （“问的是里面是不是数”），少这一行就是同一个问题两种答案。 */
        case vb6_vtEmpty:
            return -1;
        case vb6_vtDecimal:
            return -1;  // VB6 True
        /* 账 #418 (§B192): 文本档以前根本不在这一族里 —— IsNumeric 只看 vt 标签，
         * 于是 IsNumeric("123") 答 False，而 VB6 答 True (实测尺 .build/k253_isfam.vbs:
         * "123"/"&HFF" 真、"123abc"/"abc"/"" 假)。问的就是 #416 那一位主人的**成功与否**，
         * 所以这里不许报错 —— 判据不是转换。 */
        case vb6_vtBSTR:
            return vb6_IsNumericText(v.bstrVal);
        default:
            return 0;
    }
}

/* vb6_IsNull/vb6_IsEmpty/vb6_IsObject/vb6_IsArray/vb6_IsDate/vb6_IsError/vb6_VarType
   已迁到 vb6rtl_builtin.h 的 static inline（b886: 热循环省按值 VARIANT 拷贝与跨 TU 调用）。 */
// P21-09: CVErr — create VT_ERROR Variant
vb6_VARIANT vb6_CVErr(int32_t errorNumber) {
    vb6_VARIANT v;
    memset(&v, 0, sizeof(v));
    v.vt = vb6_vtError;
    v.lVal = errorNumber;
    return v;
}


// P8.4: VarType - 已在 vb6rtl_builtin.h 内联

// P8.4: TypeName - 返回Variant类型的VB6类型名
// 账 #305 §B155 格②（第四十六刀）: 这张标量名单以前内联在 vb6_TypeName 里；数组那一支
// ("<元素名>()") 也要问同一串名字，所以抽成一枚 static 出口。别再开第二份名单。
static const wchar_t* vb6_TypeNameScalar(int32_t vt) {
    switch (vt) {
        case vb6_vtEmpty:    return L"Empty";
        case vb6_vtNull:     return L"Null";
        case vb6_vtInteger:  return L"Integer";
        case vb6_vtLong:     return L"Long";
        case vb6_vtSingle:   return L"Single";
        case vb6_vtDouble:   return L"Double";
        case vb6_vtCurrency: return L"Currency";
        case vb6_vtDate:     return L"Date";
        case vb6_vtBSTR:     return L"String";
        case vb6_vtDispatch: return L"Object";
        case vb6_vtError:    return L"Error";
        case vb6_vtBoolean:  return L"Boolean";
        case vb6_vtByte:     return L"Byte";
        case VT_I8:          return L"Long";      /* 账 #305: 与 vb6_IsNumeric 同一条口径 */
        /* ai/032 §6.6: 无符号两档——按 C3/twinBASIC 的类型名答, 不吞掉无符号性
         * (这两档只会由显式无符号类型的表达式装箱而来, 答 "Long" 才是误导)。 */
        /* ai/032 §6.9: 小整型两档同理 —— 值没丢, 丢的是类型身份; 答 "Long" 才是误导。 */
        case (vb6_vartype)VT_I1:  return L"SByte";
        case (vb6_vartype)VT_UI2: return L"UInteger";
        case (vb6_vartype)VT_UI4: return L"ULong";
        case (vb6_vartype)VT_UI8: return L"ULongLong";
        case vb6_vtDecimal:  return L"Decimal";  /* 账 #305 §B141: 此前落 default 答 "Variant" */
        default:             return L"Variant";
    }
}

BSTR vb6_TypeName(vb6_VARIANT v) {
    /* 账 #305 §B189 第二格 (第八十七刀): 「一枚不指向任何对象的对象变量」VB6 答 **Nothing**,
     * 而这一支改前根本没人答 —— 值是 NULL 时下面那一整段宿主 / 类名那一问都进不去 (它们的
     * 条件写着 `&& v.pdispVal`), 于是落进 vb6_TypeNameScalar 按 VT_DISPATCH 交 "Object"
     * (三形两台同读数: typed 变量从没 Set /
     * `As Object` 从没 Set / Set 过又置回 Nothing, 尺 .build/k93_t 的 B/C/D 三臂都交 42060)。
     * 真语料有 8 处拿这句当守卫 (`While TypeName(Node) <> "Nothing"` 一族 + 两处空对象守卫,
     * 清单 .build/k93_nothing_sites.txt) ⇒ 恒不等就是走错那一支, 不是外观。
     * 只吃这一格: VT_EMPTY 照旧答 "Empty" (同一台实测那一臂 42051 已经对, 别顺手动它)。 */
    if (v.vt == vb6_vtDispatch && !v.pdispVal) return vb6_BSTR_FromStr(L"Nothing");
    /* 第387格: `TypeName(App)` —— VB6 答 "App"（VB6Mini 实测 TN=App）。App 自此有真对象
     * （vb6rtl_system.c 的单例），但它是运行期自带模型，没有类名登记表可问，所以在这里认。 */
    if (v.vt == vb6_vtDispatch && v.pdispVal == vb6_App_Object())
        return vb6_BSTR_FromStr(L"App");
    if (v.vt == vb6_vtDispatch && v.pdispVal == vb6_Clipboard_Object())
        return vb6_BSTR_FromStr(L"Clipboard");
    /* b992: VB.Global 的四枚晚绑定对象单例, TypeName 答对象类名 (与 App/Clipboard 同款) */
    if (v.vt == vb6_vtDispatch && v.pdispVal == vb6_Screen_Dispatch())
        return vb6_BSTR_FromStr(L"Screen");
    if (v.vt == vb6_vtDispatch
        && (v.pdispVal == vb6_Printer_Dispatch() || vb6_Printer_IsDispatch(v.pdispVal)))
        return vb6_BSTR_FromStr(L"Printer");
    if (v.vt == vb6_vtDispatch && v.pdispVal == vb6_Forms_Dispatch())
        return vb6_BSTR_FromStr(L"Forms");
    if (v.vt == vb6_vtDispatch && v.pdispVal == vb6_Printers_Dispatch())
        return vb6_BSTR_FromStr(L"Printers");
    /* Fix 112: 宿主对象 (窗体/控件 HWND, Controls 集合, Font) 返回 VB6 类型名 */
    if (v.vt == vb6_vtDispatch && v.pdispVal) {
        const wchar_t* hostName = vb6_Host_TypeNameOf(v.pdispVal);
        if (hostName) return vb6_BSTR_FromStr(hostName);
        /* 账 #305 §B189 第一档: 自家那枚 vb6_ComObject 包装器 —— VB6 的 TypeName 对工程内
         * 类实例答**类模块名**, 而 vb6_TypeNameScalar 按 VT_DISPATCH 只会答 "Object"
         * (实测基线: `Set v = <工程实例>` 之后 TypeName(v) = "Object", 两台同读数)。
         * 顺序是硬口径: 宿主那一问 (窗体 / 控件 HWND) 必须仍排在前面 —— tests/setobj 里两枚
         * 现成门禁针钉的就是 `TypeName(o) = "TextBox"` 与 `TypeName(v) = "CheckBox"`, 插队就
         * 把控件那一档改错。刻意留白的另两档 (同一台实测都还答 "Object"): 裸工程实例
         * (那该问编译期的声明档, 不该把那张 512 格反查表拉来当运行期读者 —— 那条口径待拍)、
         * 外部 IDispatch (VB6 答 "Dictionary", 要另开 ITypeInfo 那条腿)。 */
        { BSTR vb6_clsName = vb6_ComObject_ClassNameBStr(v.pdispVal);
          if (vb6_clsName) return vb6_clsName; }
        /* 账 #611: 外部 CreateObject 产物按 ProgID 的 <Class> 段答 coclass 名
         * ("Scripting.Dictionary" → "Dictionary"), 与 VB6 TypeName 同源。
         * 只认 vb6_CreateObject 登记过的指针, 其它外部 IDispatch 仍答 "Object"
         * —— 不碰通用 ITypeInfo 那条腿, 存量语料零变化。 */
        { BSTR created611 = vb6_ComCreatedTypeNameBStr(v.pdispVal);
          if (created611) return created611; }
    }
    /* 账 #305 §B155 格②（第四十六刀）: 数组那一支以前压根没有 —— 8204 落 default 答 "Variant"。
       VB6 答 "<元素名>()"（String 数组 "String()"、Variant 数组 "Variant()"）。元素名问上面那张表。 */
    if (v.vt & vb6_vtArray) {
        const wchar_t* elem = vb6_TypeNameScalar((int32_t)(v.vt & ~(int32_t)vb6_vtArray));
        size_t n = wcslen(elem);
        wchar_t buf[40];   /* 名单里最长的是 "Currency"，加 "()" 与结尾符还剩得下 */
        wmemcpy(buf, elem, n);
        buf[n] = L'('; buf[n + 1] = L')'; buf[n + 2] = L'\0';
        return vb6_BSTR_FromStr(buf);
    }
    return vb6_BSTR_FromStr(vb6_TypeNameScalar((int32_t)v.vt));
}

// ============================================================
// Debug对象
// ============================================================

// 账 #305 第四百十八刀 前置: C3_DEBUG_FILE 环境变量把 Debug.Print 落一份到文件。
//   VB6 里 Debug.Print 走 OutputDebugString, IDE 里可见; 独立 exe 只能靠 DbgView。
//   C3 编译的 GUI exe 默认没分配控制台, 原 wprintf / vb6_ConWriteOutW 到 stdout 就丢了。
//   开一个环境变量, 设了就把每条 Debug.Print 逐行追加到指定路径, 便于本机诊断脚本抓取。
//   未设置 = 原行为, 零开销。落点接在**唯一被 cgen 发射**的那族函数 (vb6_DebugWrite*)
//   上; vb6_Debug_Print / vb6_DebugPrintStr 那两枚**旧接口** (未被 cgen 走) 原样保留,
//   以免动到 owned_temp_keeps K5 快照 (账 #305 第四百十八刀 归因)。
static FILE* vb6_debug_file_handle(void) {
    static FILE* fp = NULL;
    static int inited = 0;
    if (!inited) {
        inited = 1;
        char env[4096] = {0};
        DWORD n = GetEnvironmentVariableA("C3_DEBUG_FILE", env, sizeof(env) - 1);
        if (n > 0 && n < sizeof(env) - 1) {
            fp = fopen(env, "a");
        }
    }
    return fp;
}

void vb6_Debug_Print(BSTR s) {
    if (s) {
        wprintf(L"%ls\n", s);
    } else {
        wprintf(L"\n");
    }
    fflush(stdout);
}

void vb6_Debug_PrintInt(int32_t n) {
    wprintf(L"%d\n", n);
    fflush(stdout);
}

void vb6_Debug_PrintDouble(double d) {
    wprintf(L"%g\n", d);
    fflush(stdout);
}

// ============================================================
// 对象操作 (占位)
// ============================================================

// ============================================================
// 对象操作 (P6: COM互操作)
// ============================================================

/* VB6 **运行时自带实现**的那几个类 (与注册表无关的三档) 的唯一答案。
 *
 * 为什么要有这一枚 (C30-9 收口, 实测 2026-11-16): `Dim f As New StdFont` 这枚建对象现在有
 * **两条**出口 ——
 *   ① vb6_NewObject(名字)               : 本函数命中 StdFont ⇒ 宿主字体模型 vb6_UC_NewFont()
 *   ② vb6_NewObjectClsid(CLSID, 名字)   : C30-9 为 ADODB 补的那条 (typelib CLSID 直连 CoCreateInstance)
 * ② 一开始只看 CLSID, 于是把 StdFont 交给 oleaut32 里那枚**真** StdFont。真 StdFont 只答
 * IDispatch 那一面 (Bold/Size/Underline 有 dispid), 而 `Font.hFont` 与 `Font.Clone` 是
 * **IFont 的 vtable 成员** (IFont 不是 IDispatch) ⇒ GetIDsOfNames 0x80020006 ⇒
 * 我方晚绑定答 "not found"。夹具 tests/combyref271 (K271 三行 + K276 七行) 实测:
 *   改前 (走 ①)             : 十一行判据全 True, stderr 0 条 [C3_LATEBIND_MISS]
 *   只走 ② (本函数没接)     : 十一行判据全 False, 且两条 miss 都是 disp=00000000
 *                             (site=ComSetProp name="Size" / site=ComGetProp name="hFont") ——
 *                             Clone 没写回槽 ⇒ g 是 Nothing ⇒ 后续两发接收者全空
 * 所以「这是不是运行时自带的类」这一问必须**先于** CLSID 答, 且两条出口共用同一个答案
 * (同一个名字在两处各写一遍 = 下一次加内建类时只改一处的那种旧坑, 与 comPackFnForVbType
 * 那条「问它的地方必须唯一」同族)。
 * 返回 NULL = 不是运行时自带的类, 调用方各自走注册表 / CLSID。 */
void* vb6_NewVb6RuntimeClass(const wchar_t* className) {
    if (!className || !*className) return NULL;
    // Fix 112c: Collection 是 VB6 内建类, 不能走 CLSIDFromProgID (必失败 → 429 弹窗)
    if (_wcsicmp(className, L"Collection") == 0) {
        return vb6_Collection_New();
    }
    // Fix 112: StdFont → RTL 内建字体对象 (With m_TitleFont: .Size/.Bold 直接写结构体)。
    // 带 stdole. 前缀的那一写法同一档: VB 里 `As New stdole.StdFont` 指的仍是同一个类,
    // 而「类名带不带库前缀」是 typelib 注入时定的, 不该让字体模型的有无跟着它漂。
    if (_wcsicmp(className, L"StdFont") == 0 || _wcsicmp(className, L"stdole.StdFont") == 0) {
        return vb6_UC_NewFont();
    }
    // Fix <vbeclipse> 2026-10-12: **PropertyBag 同样是 VB6 内建类** (ProgID "PropertyBag",
    // 由 VB 运行时内部实现, 从不注册) —> CLSIDFromProgID 必失败 → 429。
    // 工程标准手法 —— `With New PropertyBag` + `.Contents = PropBag.ReadProperty("InitX", 0)`
    // + `.ReadProperty("InitXCount", 0)` —— 出现在 ComCtlsDemo StatusBar / CoolBar /
    // ToolBar / TabStrip / ImageList 的 `UserControl_ReadProperties` 里; 该处 429
    // **未被 On Error 兜住** (只有 `.Contents =` 那一行在 Resume Next 里) ⇒
    // 直接"未处理错误"结束进程 (实测 EXIT=0x1AD)。
    // 复用 uc_propbag.c 那枚轻量 IDispatch bag (与外层 PropBag 同族, 同一张 vtbl)。
    if (_wcsicmp(className, L"PropertyBag") == 0 || _wcsicmp(className, L"VBA.PropertyBag") == 0) {
        return vb6_UC_PropBagCreate();
    }
    // b961: native Microsoft ActiveX Data Objects (ADODB.*, incl. .6.0 suffixes).
#ifndef C3_RTL_NO_ADO
    if (vb6_Ado_IsProgramId(className)) {
        return vb6_Ado_NewFromProgId(className);
    }
#endif
    // b963: native MSXML classes (DOMDocument / XMLHTTP / XSLTemplate / ...; versions ignored).
#ifndef C3_RTL_NO_MSXML
    if (vb6_Msxml_IsProgramId(className)) {
        return vb6_Msxml_NewFromProgId(className);
    }
#endif
    // Fix 103: VB6 内建对象 (Collection 等) 实现于运行时内部, 不注册 ProgID —— 直接查
    // 注册表必然失败并抛 429 (实测 New Collection: ProgID: Collection, 0x800401F3)。
    // 这一档接 VBA.Collection 与将来新加的内建名 (vb6com_collection.c 那张名单的主人)。
    return vb6_NewBuiltinObject(className);
}

void* vb6_NewObject(const wchar_t* className) {
    // 运行时自带的类先答 (Collection / StdFont / PropertyBag), 未命中才查 COM 注册表。
    // 对于未知类名，尝试通过COM创建 (Dim x As New ClassName，className不在已知类中)
    // VB6中如果className不是项目内的类模块，则尝试COM创建
    void* builtin = vb6_NewVb6RuntimeClass(className);
    if (builtin) return builtin;
    return vb6_CreateObject(className);
}

/* 2026-11-15 (GIF overlay 背景图): TypeOf 原先是「恒 False」的空桩 —— 用它当分叉的
 * 任何代码都被静默拨到 else 支。本工程 modTileBlt.bas:137 正是那一形:
 *   If TypeOf sourcePicObjectOrHandle Is StdPicture Then  ' 走图片对象 (Width/Height/Render)
 *   Else                                                  ' 当句柄 (GetGDIObject/GetIconInfo)
 * 恒 False ⇒ 对象指针被当成 GDI 句柄 ⇒ 取不到宽高 ⇒ Exit Sub ⇒ overlay 背景一块砖都没铺
 * (参考版铺满, 我方 Picture1 区域全白; 探针 Caption 实测 TO=False PH=67441129 W=4233)。
 *
 * 判据只认**能正向证实**的那一档: StdPicture 走 vb6_PictureIsRegistered —— 每一枚
 * IPicture 的创建路径 (LoadPicture / LoadPictureFromMemory / 控件 Picture getter /
 * UC 属性包) 都会登记进那张表, 所以「在表里」就是「确实是 Picture 对象」的充分条件;
 * 表外一律答 False (与旧口径同, 不引入对任意 void* 的 QI —— C3 自己的类实例没有
 * IUnknown vtable, 盲调 QueryInterface 会直接崩)。
 * 返回 -1: VB6 的 Boolean 真值是 -1 (与本仓 vb6_CBool 同口径), 代码里 `If … Then`
 * 只判非零, 但 `B = (TypeOf … Is …)` 之后再 CBool/CStr 打印就得是 True。 */
extern int vb6_PictureIsRegistered(const void* picture);

int32_t vb6_TypeOf(void* obj, const wchar_t* typeName) {
    if (!obj || !typeName) return 0;  // Nothing不匹配任何类型
    /* `TypeOf x Is Form` —— PhotoDemon VB_Hacks.bas:238 的形状:
         If (TypeOf Ctl.Parent Is Form) Or (TypeOf Ctl.Parent Is pdContainer) Then
     改前这一问落到下面恒假桩 ⇒ 真窗体也进 else ⇒ `Ctl.Parent.IsChildInControlArray(Ctl)`
     对窗体调用 ⇒ 438 (smoke 47814710509: FormMain_Load #438, 之后 AV)。
     Form 有安全的正向判据: 宿主登记表的 isForm 位 (窗口类 VB6_Form_* 的登记点)。
     包装器先解包 (与宿主模型同一出口), 其余类型名仍维持原口径。 */
    if (_wcsicmp(typeName, L"VB.Global") == 0 || _wcsicmp(typeName, L"Global") == 0) {
        extern void* vb6_VB_Global;
        return obj == vb6_VB_Global ? -1 : 0;
    }
    if (_wcsicmp(typeName, L"Form") == 0) {
        extern void* vb6_UC_UnwrapHost(void* obj);
        extern int32_t vb6_HostObj_IsForm(void* hwnd);
        return vb6_HostObj_IsForm(vb6_UC_UnwrapHost(obj)) ? -1 : 0;
    }
    if (_wcsicmp(typeName, L"StdPicture") == 0 ||
        _wcsicmp(typeName, L"Picture") == 0 ||
        _wcsicmp(typeName, L"IPicture") == 0 ||
        _wcsicmp(typeName, L"IPictureDisp") == 0) {
        return vb6_PictureIsRegistered(obj) ? -1 : 0;
    }
    /* 其余类型名 (VB 控件类 / C3 类模块 / StdFont …) 仍答 False: 没有安全的正向判据,
     * 宁可维持旧行为也不猜 —— 猜错就是把「不是」说成「是」, 比漏判更难查。 */
    return 0;
}

/* 账 #305 §11.103: 项目类实例跨 void* 槽之后的 `TypeOf x Is <项目类>`。
 * 改前这一格落到上面那个恒假桩: 实测 `Set o = <TofC 实例>` (Object 槽) /
 * `v = <实例>` (Variant 槽) / ByVal Object 形参 三形都答 False (VB6 答 True),
 * 而同一枚对象的 TypeName 已经答对了类名 —— 判据不是缺, 是没人问。
 * 两位主人 (都已在, 不新开表):
 *   ① 包装器: vb6_ComObject_ClassNameA 自带三闸 (IsBoxed), 非包装器交 NULL;
 *   ② 裸实例指针落进 void* 槽: vb6_FindProjectClassDesc 的 512 格反查表。
 * 只答**正面命中**: 表外 / 外部 IDispatch / 控件 HWND 一律 0, 与改前同向
 * (假阴性不会把原本对的翻成错的)。派生类按基类名问仍答 False —— 与 Fix 193 那条
 * 静态档同一个残留边界, 要真链条就得给每个类加运行时类型字段, 不在这一刀。 */
int32_t vb6_TypeOfProject(void* obj, const wchar_t* typeName) {
    /* 身份只问一位主人: 包装器自报类名 / 裸实例反查表 (两档同在 comserver_obj 里)。
     * 本文件不引 comserver 头 (那是服务端模块的地盘), 照本文件既有写法 extern 这一句。 */
    extern const char* vb6_ComObject_ClassNameOfAny(void* v);
    const char* nm;
    size_t i;
    if (!obj || !typeName) return 0;   /* Nothing 不匹配任何类型 */
    nm = vb6_ComObject_ClassNameOfAny(obj);
    if (!nm) return 0;                 /* 表外 / 外部 IDispatch / 控件 HWND ⇒ 与改前同向 */
    for (i = 0; nm[i] && typeName[i]; ++i) {
        wchar_t a = (wchar_t)(unsigned char)nm[i];
        wchar_t b = typeName[i];
        if (a >= L'a' && a <= L'z') a = (wchar_t)(a - 32);
        if (b >= L'a' && b <= L'z') b = (wchar_t)(b - 32);
        if (a != b) return 0;
    }
    return (nm[i] == 0 && typeName[i] == L'\0') ? -1 : 0;   /* VB6 True = -1 */
}

vb6_VARIANT vb6_DictAccess(void* obj, const wchar_t* key) {
    if (!obj || !key) {
        vb6_RaiseError(91, vb6_BSTR_FromStr(L"Object variable or With block variable not set"));
        return vb6_VariantEmpty();
    }
    /* rst!F ≡ rst.Fields("F").Value；Dictionary/Collection 没有 Fields 属性，
       退回到 obj.Item(key) 的默认成员读。 */
    {
        void* fields = vb6_ComGetObjectProp(obj, L"Fields");
        if (fields) {
            void* args[1];
            void* field;
            void* vp;
            args[0] = vb6_ComPackBSTR(key);
            field = vb6_ComCallObject(fields, L"Item", args, 1);
            if (field) {
                vp = vb6_ComGetProp(field, L"Value");
                if (vp) return vb6_VariantFromComResult(vp);
            }
        }
    }
    {
        void* args[1];
        void* vp;
        args[0] = vb6_ComPackBSTR(key);
        vp = vb6_ComCall(obj, L"Item", args, 1);
        return vb6_VariantFromComResult(vp);
    }
}

// ============================================================
// C30-7: `rst!Field = value` —— Recordset 字段写
//
// VB6 里 `obj!Name` 是「默认成员按名取值」的糖；对 ADODB.Recordset 就是
//     rst!F  ≡  rst.Fields("F")  ≡  rst.Fields("F").Value
// 之前 cgen 把 **赋值目标** 也发成 vb6_DictAccess(obj, L"F") = value ——
// 函数调用不是左值，C2106 直接编不过。真实例程实测：
//   D:\vb_yqt4qPac\数据库\财务接口程序源码\...\diskinterface.vbp
//   78 个 C 错误里 51 个是这条（diskinport.c:471-477,481-483,493-495,503-505,
//   515,542-552 …，全部形如 `vb6_DictAccess(rst2, L"ND") = …`）。
//
// value 进来时已经是 cgen 的 packed 形态（vb6_ComPackInt / PackBSTR / …），
// 与 vb6_ComSetProp 的第三个参数同一口径，直接往下传。
//
// 注：**读侧** vb6_DictAccess 仍是空实现（返回 NULL）—— 真实例程读字段
// 几乎都写 rst.Fields("F").Value（那条已经是正确的 COM 链），所以读侧
// `x = rst!F` 的语义留作挂账，不在这一刀里改（改它要连带动 cgen 的类型推断）。
// ============================================================
void vb6_DictAssign(void* obj, const wchar_t* key, void* value) {
    void* fields;
    void* field;
    void* args[1];
    if (!obj || !key) return;
    fields = vb6_ComGetObjectProp(obj, L"Fields");
    if (!fields) return;
    args[0] = vb6_ComPackBSTR(key);
    field = vb6_ComCallObject(fields, L"Item", args, 1);
    if (!field) return;
    vb6_ComSetProp(field, L"Value", value);
}

// ============================================================
// Debug.Print 变参版 (cgen生成用)
// ============================================================

// 控制台输出: 句柄是**控制台**就走 WriteConsoleW —— 控制台对宽字符的渲染与 chcp 无关,
// 中文 cmd(936)、chcp 65001 的终端、Windows Terminal(ConPTY) 一样正确; 重定向(文件/管道)
// 时写 UTF-8 字节, 保持"文件里是 UTF-8"这条既有口径。
// 旧写法是 wprintf: 重定向时 CRT 按 C locale 转窄 ⇒ 中文全变 '?'; 控制台上虽然能显示,
// 但一旦用户改过代码页/在 ConPTY 里就跟着变。
static void vb6_ConWriteHandle(HANDLE h, const wchar_t* s, int len) {
    DWORD mode = 0;
    if (!s || len <= 0) return;
    if (GetConsoleMode(h, &mode)) {
        const wchar_t* p = s;
        int left = len;
        while (left > 0) {
            DWORD chunk = (DWORD)(left > 4096 ? 4096 : left);
            DWORD done = 0;
            if (!WriteConsoleW(h, p, chunk, &done, NULL) || done == 0) break;
            p += done;
            left -= (int)done;
        }
        return;
    }
    {
        /* 非控制台 (重定向到文件 / 被 PowerShell 之类接到管道): 写**控制台代码页**的字节 ——
         * 这正是 cmd 重定向与 PowerShell([Console]::OutputEncoding 默认跟控制台代码页,
         * 实测 PS 5.1 与 pwsh 7 都是 gb2312) 期待的编码; 装不下 (如 437 代码页要写中文)
         * 就退回 UTF-8, 不丢字。 */
        UINT cp = GetConsoleOutputCP();
        int need;
        char* buf;
        FILE* f = (h == GetStdHandle(STD_ERROR_HANDLE)) ? stderr : stdout;
        BOOL usedDefault = FALSE;
        if (!cp) cp = GetACP();
        need = WideCharToMultiByte(cp, 0, s, len, NULL, 0, NULL, &usedDefault);
        if (need <= 0 || usedDefault) {
            cp = CP_UTF8;
            need = WideCharToMultiByte(CP_UTF8, 0, s, len, NULL, 0, NULL, NULL);
        }
        if (need <= 0) return;
        buf = (char*)malloc((size_t)need);
        if (!buf) return;
        if (WideCharToMultiByte(cp, 0, s, len, buf, need, NULL, NULL) == need) {
            fwrite(buf, 1, (size_t)need, f);
            fflush(f);
        }
        free(buf);
    }
}

void vb6_ConWriteOutW(const wchar_t* s, int len) {
    vb6_ConWriteHandle(GetStdHandle(STD_OUTPUT_HANDLE), s, len);
}

void vb6_ConWriteErrW(const wchar_t* s, int len) {
    vb6_ConWriteHandle(GetStdHandle(STD_ERROR_HANDLE), s, len);
}

void vb6_DebugPrintStr(BSTR s) {
    // 账 #305 第四百十八刀 归因: 旧版这里曾想接 C3_DEBUG_FILE 出口, 但那会把
    //   `handoff-reads:vb6_BSTR_Len` 改成 `handoff-to-plain:vb6_debug_emit`,
    //   K5 快照漂移 2 行被 CI 挡下。cgen 实际发射 Debug.Print **不走这一路**
    //   (走 vb6_DebugWriteBSTR + vb6_DebugWriteNewline), 故此出口原样保留,
    //   C3_DEBUG_FILE 落点只挂在 DebugWrite* 那一族 (见下方 vb6_debug_write_piece)。
    if (s) {
        vb6_ConWriteOutW((const wchar_t*)s, (int)vb6_BSTR_Len(s));
    }
    vb6_ConWriteOutW(L"\n", 1);
    fflush(stdout);
}

// Debug.Print 分项输出 —— cgen 把 `Debug.Print x, y, "text"` 拆成若干
// vb6_DebugWriteBSTR / vb6_DebugWriteLong / vb6_DebugWriteDouble, 最后一条 vb6_DebugWriteNewline。
// 账 #305 第四百十八刀: 每一枚都要过 C3_DEBUG_FILE 那一路。
static void vb6_debug_write_piece(const wchar_t* wtext, int len) {
    vb6_ConWriteOutW(wtext, len);
    fflush(stdout);
    FILE* fp = vb6_debug_file_handle();
    if (fp && wtext && len > 0) {
        int mb = WideCharToMultiByte(CP_UTF8, 0, wtext, len, NULL, 0, NULL, NULL);
        if (mb > 0) {
            char* buf = (char*)malloc((size_t)mb + 1);
            if (buf) {
                WideCharToMultiByte(CP_UTF8, 0, wtext, len, buf, mb, NULL, NULL);
                buf[mb] = 0;
                fputs(buf, fp);
                free(buf);
            }
        }
    }
}

void vb6_DebugWriteBSTR(BSTR s) {
    if (s) vb6_debug_write_piece((const wchar_t*)s, (int)vb6_BSTR_Len(s));
}

void vb6_DebugWriteLong(int32_t n) {
    wchar_t buf[32];
    int len = swprintf(buf, 32, L"%d", (int)n);
    if (len > 0) vb6_debug_write_piece(buf, len);
}

// 账 #305 §11.297 (第四百六十刀): Debug.Print 的 Double / Single 片段问 CStr 的同一条主人。
// 改前这里是 swprintf "%g" —— 6 位有效数字 + 小写 e, 与 CStr / Print # 两路各说各话:
//   2 / 3       → "0.666667"    (真机 "0.666666666666667")
//   1E+15       → "1e+15"       (真机 "1E+15")
//   100000.5    → "100000"      (真机 "100000.5")
//   1000000#    → "1e+06"       (真机 "1000000")
//   CSng(2) / 3 → "0.666667"    (真机 "0.6666667", Single 档恒 7 位)
// 真机读数 (VB6Mini 6.00.9782, 探针 .temp/cur_real 的 D / H / J 段): Debug.Print 的数值文本
// 与 CStr(x) 逐格同文, 所以两枚片段都走 vb6_NumToTextA (CStr / Print # 的同一个主人),
// 不再另起一套格式; 栈上出字, 不铸 BSTR。
static void vb6_debug_write_number(double v, int isSingle) {
    char nbuf[128];
    wchar_t wbuf[128];
    int32_t len = vb6_NumToTextA(nbuf, sizeof(nbuf), v, isSingle);
    if (len > 0) {
        MultiByteToWideChar(CP_ACP, 0, nbuf, -1, wbuf, 128);
        vb6_debug_write_piece(wbuf, len);
    }
}

void vb6_DebugWriteDouble(double d) {
    vb6_debug_write_number(d, 0);
}

// Single 档 (恒 7 位有效数字; 需要的小数位 > 7 或整数位 > 7 才转指数)。实参按 double 传:
// float → double 是精确拓宽, 而 Single 参与的算术在发码侧本来就留在 double 里算 (真机
// J07–J09 / J33: sg * 2、sg / 3、sg * sg 的读数与 double 算下来按 7 位出字一致);
// **不在这里再 (float) 截一次** —— 那等于先做二进制 24 位舍入、再做十进制 7 位舍入,
// 两者相对精度同量级 (2^-24 附近), 偶发会把第 7 位翻掉。
void vb6_DebugWriteSingle(double v) {
    vb6_debug_write_number(v, 1);
}

void vb6_DebugWriteNewline(void) {
    vb6_debug_write_piece(L"\n", 1);
    fflush(stdout);
    FILE* fp = vb6_debug_file_handle();
    if (fp) fflush(fp);
}

void vb6_DebugOutputFmt(const char* fmt, ...) {
    va_list args;
    va_start(args, fmt);
    for (const char* p = fmt; *p; p++) {
        switch (*p) {
            case 's': {
                BSTR s = va_arg(args, BSTR);
                if (s) wprintf(L"%ls", s);
                break;
            }
            case 'd': {
                int32_t n = va_arg(args, int32_t);
                wprintf(L"%d", n);
                break;
            }
            case 'f': {
                double d = va_arg(args, double);
                wprintf(L"%g", d);
                break;
            }
            default:
                break;
        }
    }
    wprintf(L"\n");
    fflush(stdout);
    va_end(args);
}

// ============================================================

double vb6_Sin(double x) { return sin(x); }
double vb6_Cos(double x) { return cos(x); }
double vb6_Tan(double x) { return tan(x); }
double vb6_Atn(double x) { return atan(x); }
double vb6_Log(double x) { return log(x); }
double vb6_Exp(double x) { return exp(x); }
double vb6_Fix(double x) { return (x >= 0) ? floor(x) : ceil(x); }
double vb6_Int(double x) { return floor(x); }

float vb6_Rnd_Full(int32_t seed) {
    /* Fix 135: 与 vb6_Rnd 同一 LCG。 */
    return vb6_Rnd((double)seed);
}

// 类型转换 (补充)
// ============================================================

int16_t vb6_CBool(double v) {
    return (v != 0.0) ? -1 : 0;  // VB6 True = -1
}

uint8_t vb6_CByte(double v) {
    // 范围按既有的**截断**值算 (取整本身是另一条账, 见文件头口径 (1));
    // 截断前若已越界, 截断后又会绕回合法值 (-1 -> 255), 所以只能查截断前。
    int32_t t = (int32_t)v;
    (void)vb6_OvfChk(t, 0, 255);
    return (uint8_t)t;
}

float vb6_CSng(double v) {
    return (float)v;
}

double vb6_CDate(vb6_VARIANT v) {
    // <vbeclipse>: 这一档的判据以前只列 Double/Single/Long/Integer —— 于是
    // CDate(一个 VT_DATE 的 Variant) 返回 0 (哨兵 VB-date-cdate 实测)。装箱表现在会产
    // VT_DATE (VB6 的 Date 在 Variant 里就是 VT_DATE=7), 消费端必须认它。
    // 数值面统一走 vb6_VariantToDouble (它已含 vtDate/vtCurrency/vtByte 各档),
    // 这里只排除"非数值"的几档, 免得又写一份平行表。
    if (v.vt == vb6_vtEmpty || v.vt == vb6_vtNull
        || v.vt == vb6_vtDispatch || v.vt == vb6_vtError) {
        // C30-11 第六十三刀: CDate(Null) = **94**（读数 oracle_num.vbs）。Empty 仍是 0。
        if (v.vt == vb6_vtNull) {
            vb6_ErrRaise(94, vb6_BSTR_FromStr(L"VBA.Conversion"),
                         vb6_BSTR_FromStr(L"Invalid use of Null"));
        }
        return 0.0;
    }
    if (v.vt == vb6_vtBSTR) return vb6_DateVal(v.bstrVal);   /* 账 #417: 文本按日期解析，落不到再按严格数值 */
    return vb6_VariantToDouble(v);
}

// b988: VBA.Conversion.CVDate(expression) — Variant(Date) form of CDate.
vb6_VARIANT vb6_CVDate(vb6_VARIANT v) {
    return vb6_VariantDate(vb6_CDate(v));
}

// §11.210 (第二百二十七刀): Hex/Oct 的**答案宽度跟着载体档走**。
// 真机 .temp/k225p/P308 全表：
//   Byte  255  → Hex "FF"   Oct "377"
//   Integer -1 → Hex "FFFF"  Oct "177777"
//   Boolean True(= Integer -1) → "FFFF" / "177777"
//   Long   -1  → "FFFFFFFF" / "37777777777"
// 正值不补零（Hex(CByte(16))="10" 与 Hex(CLng(16))="10" 同形），所以宽度只体现在
// **负值的二补码被截到几位** —— 即一个掩码，而不是补零位数。
// 三枚名字各自硬编码一个宽度（没有第二张表）：
//   vb6_Hex / vb6_Oct        = Long 宽（也是浮点/日期/字符串载体收窄后那一档）
//   vb6_HexInt / vb6_OctInt  = Integer/Boolean 宽（16 位）
//   vb6_HexByte / vb6_OctByte= Byte 宽（8 位）
static uint32_t vb6_HexMaskOf(int32_t vartype) {
    switch (vartype) {
        case vb6_vtByte:     return 0x000000FFu;   /* VT_UI1: 2 位 */
        case vb6_vtInteger:  return 0x0000FFFFu;   /* VT_I2: 4 位 */
        case vb6_vtBoolean:  return 0x0000FFFFu;   /* VT_BOOL: 4 位（真机 Hex(True)="FFFF"） */
        default:             return 0xFFFFFFFFu;   /* Long / 浮点 / 日期 / 字符串载体 */
    }
}
BSTR vb6_HexW(int32_t n, int32_t vartype) {
    wchar_t buf[16];
    swprintf(buf, 16, L"%X", (unsigned)((uint32_t)n & vb6_HexMaskOf(vartype)));
    return vb6_BSTR_FromStr(buf);
}
BSTR vb6_OctW(int32_t n, int32_t vartype) {
    wchar_t buf[16];
    swprintf(buf, 16, L"%o", (unsigned)((uint32_t)n & vb6_HexMaskOf(vartype)));
    return vb6_BSTR_FromStr(buf);
}

BSTR vb6_Hex(int32_t n) { return vb6_HexW(n, vb6_vtLong); }
BSTR vb6_HexInt(int32_t n) { return vb6_HexW(n, vb6_vtInteger); }
BSTR vb6_HexByte(int32_t n) { return vb6_HexW(n, vb6_vtByte); }

// §11.220 (第二百三十七刀): 阶梯的第四阶 —— 64 位载体。VB6 本身没有 LongLong
// （Hex/Oct 在 VB6 里永远收窄到 Long：真机 .temp/k228p/p332.txt 的 C2 `Hex(CCur(-1))`
// = "FFFFFFFF"，而 C5 `Hex(CCur(922337203685477.5807))` 直接 Error 6 —— 8 位封顶），
// 所以这一阶的读数只能由 twinBASIC 台出（用户 2026-11-28 指定的判据源）：
//   L1 `Hex(CLngLng(-1))` = "FFFFFFFFFFFFFFFF" (16) / Oct = "1777777777777777777777" (22)
//   L3 16 → "10" / L4 2^31 → "80000000" / L5 2^32 → "100000000"（正值不补零）
//   L6 -2^32 → "FFFFFFFF00000000"（负值掩到 64 位）
//   L11/L12 变体槽装着 VT_I8 时同值；L9/L10 Long/Integer 两阶不变
// 与前三阶同一条递推：位数 = 载体的存储宽度。两份各自 24 字符缓冲：
// 十六进制满档 16 位，八进制满档 22 位（-1）。
BSTR vb6_HexLng64(int64_t n) {
    wchar_t buf[24];
    swprintf(buf, 24, L"%llX", (unsigned long long)n);
    return vb6_BSTR_FromStr(buf);
}
BSTR vb6_OctLng64(int64_t n) {
    wchar_t buf[24];
    swprintf(buf, 24, L"%llo", (unsigned long long)n);
    return vb6_BSTR_FromStr(buf);
}

// §11.221 (第二百三十八刀): 指针宽那一阶 —— 宽度就是 intptr_t 的宽度，所以这里不新开格式、
// 也不另写一张宽度表：直接把前两阶按指针宽接起来（十六进制 16/8 位、八进制 22/11 位）。
// twinBASIC 两边读数 (.temp/k229p/tbptr, 0.15.1047):
//   win64 P1 `Hex(LongPtr(-1))` = "FFFFFFFFFFFFFFFF" / win32 同句 = "FFFFFFFF"；
//   正值两架构同形（P2 16 → "10"、P3 305419896 → "12345678"），所以夹具得按架构分两套针。
// 用 sizeof 而不是 #ifdef：两条分支都能编过，分支判断在编译期就常量化，
// 而且“宽度 = 载体宽度”这条判据留在 RTL 一处，发码侧不必要知道目标架构。
BSTR vb6_HexLngPtr(intptr_t n) {
    if (sizeof(intptr_t) == 8) return vb6_HexLng64((int64_t)n);
    return vb6_HexW((int32_t)n, vb6_vtLong);
}
BSTR vb6_OctLngPtr(intptr_t n) {
    if (sizeof(intptr_t) == 8) return vb6_OctLng64((int64_t)n);
    return vb6_OctW((int32_t)n, vb6_vtLong);
}

// §11.212 (第二百二十九刀): 整枚数组进 Hex/Oct 的实参位 —— 真机报 13 (Type mismatch),
// 且目标不动。读数 .temp/k225p/P320/P321 (VB6Mini 真机):
//   A1 `s = "keep": s = Hex(a)`  ⇒ [keep]/13（a() As Long, 已 ReDim）
//   A2 `Oct(a)` / A3 `Hex(a())` / A4 `Hex(b)`（String 元素）/ A5 `Hex(c)`（未 ReDim）全 13
//   A6 `Hex(a(1))` 仍是 FFFFFFFB（元素不是整枚数组，不许误伤）
// 判据（是不是整枚数组）由发码站问 isWholeArrayRef；这里只管 raise 并交出一个可用的 0 ——
// 表达式位不能调 void 的 vb6_ErrRaise，而错误号口径只能有一位主人，所以不把 raise 拼进 cgen。
double vb6_ArrayArgMismatch(void) {
    vb6_ErrRaise(13, vb6_BSTR_FromStr(L"VBA.Information"),
                 vb6_BSTR_FromStr(L"Type mismatch"));
    return 0.0;
}

/* 整只变体槽：宽度按 vt，只读一次槽（不重求值） */
BSTR vb6_HexSlot(vb6_VARIANT v) {
    /* 真机 .temp/k225p/P310 Z1: 字符串上下文里 `"[" & Hex(Null) & "]"` 落成 `[]` ——
       Null 在串拼接那一站就是空串。变体上下文不经过这里（装箱站会把这一形换成
       vb6_HexV，那一枚把 Null 保成 Null，真机 Z2: IsNull(Hex(Null)) = True）。 */
    const int32_t vt = (int32_t)v.vt;
    if (vt == vb6_vtNull) return vb6_BSTR_FromStr(L"");
    /* §11.212: 槽里装着数组也是 13（真机 P321 A8 `v = a: s = Hex(v)` = [keep]/13）。
       vt 是位掩码（vtArray|vtLong），所以按位问；这一条必须在宽度表之前 ——
       vb6_HexMaskOf 对数组位只会给 0xFFFFFFFF，把载体指针打成 7F242650。 */
    if (vt & vb6_vtArray) {
        vb6_ErrRaise(13, vb6_BSTR_FromStr(L"VBA.Information"),
                     vb6_BSTR_FromStr(L"Type mismatch"));
        return vb6_BSTR_FromStr(L"");
    }
    /* §11.216 (第二百三十三刀): 文字档不许宽松折数。真机 .temp/k225p/P328:
       H1 `v = "x": w = Hex(v)` ⇒ [keep]/13、H3 `v = ""` ⇒ [keep]/13（空串也不是 0）；
       而 H2 `v = "12"` ⇒ [C]、O2 `v = "9"` ⇒ [11] 仍然是"文本能折数就折"。
       改前这里走 vb6_VariantToLong（文本档宽松 ⇒ 0）⇒ [0]/0：号不报、值也错。
       口径与字面量那一站（`Hex("x")` = [keep]/13，既有的 vb6_DblStrict + CLng）
       对齐 —— 严格折数只有一位主人，这里不另写解析。 */
    if (vt == vb6_vtBSTR) {
        return vb6_HexW(vb6_CLng(vb6_DblStrict(v)), vt);
    }
    /* §11.220 (第二百三十七刀): 64 位载体档 —— 槽里是 VT_I8 / VT_UI8 时宽度是 16 位（八进制 22）。
       twinBASIC 读数 L11 `v = CLngLng(-1)` → "FFFFFFFFFFFFFFFF" / L12 2^32 → "100000000"。
       这两条必须落在宽子那一行**之前**：vb6_VariantToLong 对 VT_I8 是 C 截断（§Task #44），
       交到 vb6_HexW 就只剩低 32 位（本刀探针 L11 改前 = "FFFFFFFF"、L12 = "0"）。
       UI8 那档同一枚出口：按位交回，正值高位看得见。 */
    if (vt == VT_I8) return vb6_HexLng64(v.llVal);
    if (vt == (int32_t)VT_UI8) return vb6_HexLng64((int64_t)v.ullVal);
    return vb6_HexW(vb6_VariantToLong(v), vt);
}
BSTR vb6_Oct(int32_t n) { return vb6_OctW(n, vb6_vtLong); }
BSTR vb6_OctInt(int32_t n) { return vb6_OctW(n, vb6_vtInteger); }
BSTR vb6_OctByte(int32_t n) { return vb6_OctW(n, vb6_vtByte); }
BSTR vb6_OctSlot(vb6_VARIANT v) {
    const int32_t vt = (int32_t)v.vt;
    if (vt == vb6_vtNull) return vb6_BSTR_FromStr(L"");
    if (vt & vb6_vtArray) {   /* §11.212: 与 HexSlot 同一口径（真机 P321 A9 = [keep]/13） */
        vb6_ErrRaise(13, vb6_BSTR_FromStr(L"VBA.Information"),
                     vb6_BSTR_FromStr(L"Type mismatch"));
        return vb6_BSTR_FromStr(L"");
    }
    /* §11.216: 与 HexSlot 同一枚判据（真机 P328 O1 `v = "x"` ⇒ [keep]/13、
       O2 `v = "9"` ⇒ [11]）—— 两个出口只差最后那一步的底数，折数那一段不许分家。 */
    if (vt == vb6_vtBSTR) {
        return vb6_OctW(vb6_CLng(vb6_DblStrict(v)), vt);
    }
    /* §11.220: 与 HexSlot 同一枚判据（64 位载体档）。两个出口只差最后那一步的底数。 */
    if (vt == VT_I8) return vb6_OctLng64(v.llVal);
    if (vt == (int32_t)VT_UI8) return vb6_OctLng64((int64_t)v.ullVal);
    return vb6_OctW(vb6_VariantToLong(v), vt);
}

