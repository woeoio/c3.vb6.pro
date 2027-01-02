#pragma once
// vb6rtl_builtin.h - 内置函数与系统函数声明（字符串/数学/日期/财务/文件等）
// 由 vb6rtl.h 伞头 include；生成代码不要直接 include 本文件
#include "vb6rtl_base.h"

#ifdef __cplusplus
extern "C" {
#endif

// ============================================================
// 内置函数 (最小子集)
// ============================================================

// §11.252 (第二百七十刀): Mid 的「省略 length」哨兵。
// 不能用 -1 —— 真机 `Mid("abc", 2, -1)` 报 **5** 且目标不动（P270 N10 / P271 X9），
// 而省略 length 是「取到结尾」。两者必须同码可辨，所以哨兵取 INT32_MIN。
// cgen 的 kOD_Mid / kOD_MidB 省略档直接发这一枚。
#define VB6_MID_LEN_OMITTED (-2147483647 - 1)

// 字符串函数
int32_t vb6_Len(BSTR s);
// §11.277 (第二百九十五刀): 静态 Object 变量进取值站 —— Nothing（NULL）⇒ 91、活对象 ⇒ 450，
// 值交回空档（0 / -1 真假 / 0 长度）。真机 P326 十五格。
void    vb6_ObjectRequireScalar(void* p);
int32_t vb6_ObjectScalarLong(void* p);
double  vb6_ObjectScalarDouble(void* p);
// §11.279 (第二百九十七刀): 串那一档 —— Abs/Int/Fix 答 0、Hex/Oct 答 **空串**
// （真机 P330 A03–A06 的 s=[]），LenB 与 Len 同答 0。
BSTR    vb6_ObjectScalarStr(void* p);
// §11.284 (第三百零二刀): Variant 目标上的对象值槽 —— 报 91/450 后交回 Empty。
vb6_VARIANT vb6_ObjectScalarVariant(void* p);
// §11.285 (第三百零三刀): **裸对象变量**进 Variant（`v = lObj`，不带 Set）。
// Nothing ⇒ 91、活对象无默认成员 ⇒ 450，两者都**不碰目标**；有默认成员 ⇒ 目标换成默认值。
void    vb6_ObjectBareVariant(vb6_VARIANT* t, void* p);
// §11.285（续）: 工程类「默认成员」登记 —— 入口点按 driver 扫出的表逐条调一次。
void    vb6_RegisterClassDefaultMember(const char* cls, const wchar_t* member);
int32_t vb6_ObjectScalarBool(void* p);
int32_t vb6_ObjectScalarLen(void* p);
// §11.282 (第三百刀): 成员读的**接收者闸** —— 真机 P334 E02/E09：`nObj.Count` 对
// Nothing 报 **91** 且目标一个字不写；活对象照常读（E01/E10 无错）。只判空，不碰活对象
// （活对象的 450 是「值站」那一族的事，成员读不是值站）。
void*   vb6_ObjectRequireSet(void* p);
int32_t vb6_LenB_BSTR(BSTR s);  // Fix 048: LenB for BSTR — byte length of string
// Fix 048: LenB — _Generic macro: BSTR → byte length, UDT → sizeof
// VB6 LenB() works for both strings (byte length) and UDTs (structure size)
#define vb6_LenB(x) _Generic((x), \
    BSTR: vb6_LenB_BSTR(x), \
    const BSTR: vb6_LenB_BSTR(x), \
    default: ((int32_t)sizeof(x)) \
)
BSTR vb6_Left(BSTR s, int32_t n);
BSTR vb6_Right(BSTR s, int32_t n);
BSTR vb6_Mid(BSTR s, int32_t start, int32_t len);
int32_t vb6_InStr(int32_t start, BSTR haystack, BSTR needle);
vb6_VARIANT vb6_InStrV(int32_t start, vb6_VARIANT haystack, vb6_VARIANT needle, int32_t compare);
// <vbeclipse>: vbTextCompare 共用核 (定义在 vb6rtl_string.c, InStr/InStrRev/Replace/
// Split/Filter/StrComp 共用)。compare: 0 = vbBinaryCompare, 非 0 = vbTextCompare。
// 位置都是 0 基; 找不到返回 -1 (InStr 系列在外面换算 1 基与 0)。
int32_t vb6_TextFind(BSTR haystack, BSTR needle, int32_t from0, int32_t compare);
int32_t vb6_TextFindRev(BSTR haystack, BSTR needle, int32_t from0, int32_t compare);
int32_t vb6_TextMatchAt(BSTR haystack, int32_t at0, BSTR needle, int32_t compare);
// <vbeclipse>: 带 compare 的 InStr (codegen 在实参是 4 个、或 3 个而首参是字符串时用它)
int32_t vb6_InStrC(int32_t start, BSTR haystack, BSTR needle, int32_t compare);
int32_t vb6_InStrVarC(int32_t start, BSTR haystack, vb6_VARIANT needle, int32_t compare);
// Fix 093a: InStrB — 字节版 InStr. 实参可为 Byte() 一维数组 (vb6_SafeArray1D*)
// 或 BSTR; 返回 1 基字节位置 (0=未找到). 此前 RTL 无此符号 → LNK2019.
int32_t vb6_InStrB(int32_t start, void* haystack, void* needle);
// Fix <vbeclipse>: B 族字节串函数 (实现 vb6rtl_string.c / vb6rtl_file.c)。
// 载体口径与 AscB/ChrB 一致: 一个 wchar 存一个字节 (0-255), "按字节"="按 wchar 计数"。
// InputB 在 vb6rtl_file.c (与 InputString 同处, 读原始字节不经文本解码)。
// 两个 Input* 形参序都是 (count, filenumber), 与 cgen 发射的 VB6 源码序一致。
BSTR vb6_LeftB(BSTR s, int32_t n);
BSTR vb6_RightB(BSTR s, int32_t n);
BSTR vb6_MidB(BSTR s, int32_t start, int32_t len);
BSTR vb6_InputB(int32_t count, int32_t filenumber);
BSTR vb6_UCase(BSTR s);
BSTR vb6_LCase(BSTR s);
BSTR vb6_Trim(BSTR s);
BSTR vb6_LTrim(BSTR s);
// Fix 160w: vb6_LTrim 实参是 vb6_VARIANT 时 (如 Common.c:530 `LTrim(SplitToArray(..)[i])`
// — 下标读出的元素是 Variant → 生成代码裸发 vb6_LTrim(vb6_VARIANT) → C2440
// "无法从 vb6_VARIANT 转换到 BSTR"). 同款 _Generic 分派 (Fix 158s 先例):
// Variant → vb6_LTrimVar (先 vb6_VariantToString 解包), 其余原样. 宏在自身展开
// 期间被禁用, 故 default: 指向真函数; vb6rtl_string.c 的 vb6_LTrim 定义处 #undef.
BSTR vb6_RTrim(BSTR s);
BSTR vb6_Chr(int32_t code);
// §11.267/§11.268: ANSI 单字节 → Unicode（CP_ACP），Chr 与 ChrB 共用这一份映射。
wchar_t vb6_AcpByteToWchar(unsigned char b);
int32_t vb6_Asc(BSTR s);
double vb6_Val(BSTR s);
// 账 #416: 严格转换族 (CByte/CInt/CLng/CSng/CDbl/CCur/... 的字符串实参) 的那一句解析 ——
// 政策交给 oleaut32, 解析不出就报 13; Val 的宽松口径与它刻意不同, 别合。
double vb6_NumVal(BSTR s);
// 账 #418 (§B192): 「认不认作一个数」与「认不出报几号」是两问，拆成两层 ⇒ 全仓那条
// oleaut32 数值解析站点仍只有一处（住在 vb6_NumTryParse 里），而 IsNumeric 问的是前者。
int32_t vb6_NumTryParse(BSTR s, double* out);
int32_t vb6_IsNumericText(BSTR s);   // = vb6_NumTryParse 的成功本身，**不许报错**
int16_t vb6_BoolVal(BSTR s);      // 账 #416: Boolean 那一档问的是 VarBoolFromStr ("True" 算话)
BSTR vb6_Str(int32_t n);
// §11.264: `Str(<字符串>)` 的串槽 —— 数值交 vb6_NumVal 严格解析（非数值串报 13），
// 格式化交 Double 口径。实参**借用**（不接管所有权），与其它按值 BSTR 形参同口径。
BSTR vb6_StrStr(BSTR s);
// C30-10 第四十九刀: Str$(Single) 的浮点出口 (7 位口径 + 非负前导空格 + 去前导 0)。
BSTR vb6_StrSng(float x);
// C30-10 第五十六刀: Str$(Double) / Str$(Boolean)。真 VB6 第二轮读数：
//   Str$(1234567.5) = " 1234567.5"（旧路径按 int32 截断成 "1234567"）
//   Str$(0.000001)  = " .000001"   Str$(1E-16) = " 1E-16"
//   Str$(True)      = " True"      （CStr(True) = "True"，差的就是那个前导空格）
BSTR vb6_StrDbl(double x);
// 账 #305 §11.296: Str$(Currency) —— Currency 口径 (vb6_CStrCur) + Str 的前导空格 / 去前导 0。
BSTR vb6_StrCur(double x);
// 账 #305 §11.297: Str$(LongLong / ULongLong) —— 64 位整数全位 + Str 的前导空格 (改前被
// vb6_Str(int32_t) 截成 32 位)。
BSTR vb6_StrLongLong(int64_t x);
BSTR vb6_StrULongLong(uint64_t x);
BSTR vb6_StrBool(int16_t x);
BSTR vb6_Format(vb6_VARIANT expr, BSTR fmt, int32_t firstDayOfWeek, int32_t firstWeekOfYear);
// 账 #428 (§B202): 这枚出口被内置表点名，cgen 把它**直接发进用户 TU**。头里没声明时 C 只当它「返回 int 的隐式声明」—— 两台都照编照链，所以这一格从形状上看不见: x86 把截断后的低 32 位当指针用恰好还通，x64 交出去的就是废指针 ⇒ vb6_BSTR_AssignMove 一解引用就 AV(0xC0000005)。判据里那枚 VarType 针把它在两台上都钉住: 缺声明时答 3 (VT_I4)，有了才答 8 (VT_BSTR)。
BSTR vb6_FormatDateTime(double dateSerial, int32_t namedFormat);

#ifndef __cplusplus
#define vb6_LTrim(x) _Generic((x), \
    vb6_VARIANT: vb6_LTrimVar, \
    default: vb6_LTrim)((x))
#endif
BSTR vb6_LTrimVar(vb6_VARIANT s);

// C30-11 第七十一刀: Len/Trim/LTrim/RTrim/UCase/LCase 的「Null 进、Null 出」变体位。
// 真 VB6 IDE 读数 (tests/vb6probe/NullFamilyProbe.bas A1/B1/B4/B5/B6/B7): 六格都是
// **Null**、Err 0; Empty 那几格维持原档 (Len 0 / Trim "")。
// 只在实参是**整只 Variant 槽**时改道到这几枚 (cgen_expr_call_arg_variant.inc),
// 其余实参照旧交给 BSTR 形参 —— 两条路的读数不同, 不能合成一条。
// ⚠ 头里只留原型, 身子在 vb6rtl_string.c (与 vb6_Trim 同文件): 理由同 IntV/FixV。
vb6_VARIANT vb6_LenV(vb6_VARIANT v);
// C30-11 第九十一刀: LenB 的变体位 —— 与 vb6_LenV 同一口径（Null 进 Null 出，
// Empty 那档按 0），因为 VB6 手册把 Len/LenB 的 Variant 实参都按 String 看。
// 缺这一枚时 `n = LenB(v)`（v=Null）发的是 vb6_LenB(vb6_VariantToString(v)) ⇒
// 静默 0、Err 0；真机与 Len 同一条 = 94 且目标不动。
vb6_VARIANT vb6_LenBV(vb6_VARIANT v);
vb6_VARIANT vb6_TrimV(vb6_VARIANT v);
vb6_VARIANT vb6_LTrimV(vb6_VARIANT v);
vb6_VARIANT vb6_RTrimV(vb6_VARIANT v);
vb6_VARIANT vb6_UCaseV(vb6_VARIANT v);
vb6_VARIANT vb6_LCaseV(vb6_VARIANT v);
// §11.259 (第二百七十七刀): 取子串一族（Left/Right/Mid）的变体位 —— 与 Trim 家族同一条
// 口径：串那一枚是 Null 就交 Null、Err 0（真机 .temp/k259p P291/P292：E2/E3/E4/F5/F16）。
// 其余位（起点 / 长度）仍是已经折过的整数：`Mid(Null, Null)` 的 94 在实参站抛，
// 不归这里（真机 P292 F17 = 94）。
// ⚠ 身子在 vb6rtl_string.c（与 vb6_Trim 同文件），理由同 vb6_LenV。
vb6_VARIANT vb6_LeftV(vb6_VARIANT s, int32_t n);
vb6_VARIANT vb6_RightV(vb6_VARIANT s, int32_t n);
vb6_VARIANT vb6_MidV(vb6_VARIANT s, int32_t start, int32_t len);
vb6_VARIANT vb6_StrV(vb6_VARIANT n);
vb6_VARIANT vb6_StrCompV(vb6_VARIANT s1, BSTR s2, int32_t compare);
// §11.262 (第二百八十刀): `Like` 运算符的 Null 传播 —— 任一侧是 Null 就交 Null（真机 P296
//   A1/A2/A3 三形 `Null/0`）。非 Null 路径仍交给既有的 vb6_Like / vb6_LikeC，不另抄匹配规则。
// ⚠ 身子在 vb6rtl_string.c（与 vb6_Like 同文件），理由同 vb6_LenV。
vb6_VARIANT vb6_LikeNullV(vb6_VARIANT s, vb6_VARIANT pat, int32_t compare);

// 消息框
// 账 #490 §B178: 原型收满 VB6 的五参形 (prompt, buttons, title, helpfile, context),
//   与 vb6_InputBox 同款 —— 那一位早就是七参全签名。改前是三参, 而发码对
//   `MsgBox(msg, Style, Title, Help, Ctxt)` (语料 10 处) 递五枚 ⇒ 本机 cl 不报的静默多递。
//   helpfile/context 今天照收、运行期不用 (MessageBoxW 没有 Help 按钮, F1 也不接)。
int32_t vb6_MsgBox(BSTR prompt, int32_t buttons, BSTR title, BSTR helpfile, int32_t context);
// P7.7: single-arg convenience (MsgBox "text" -> vb6_MsgBox1(text))
static inline int32_t vb6_MsgBox1(BSTR prompt) {
    return vb6_MsgBox(prompt, 0, NULL, NULL, 0);
}

// 数值函数
double vb6_Abs(double x);
// C30-10 第五十刀: Abs 的 Single 出口（VB6 的 Abs 返回实参那一档）。
float vb6_AbsSng(float x);
// C30-10 第五十二刀: Abs(Variant) 的运行时子类型阶梅（保留子类型，不一律降 Double）。
vb6_VARIANT vb6_AbsV(vb6_VARIANT v);
int32_t vb6_Sgn(double x);
double vb6_Sqr(double x);
double vb6_Round(double x, int32_t decimals);
// §11.207: Round 的变体位（保载体子类型；Empty→Integer、Null→Null）。
// 声明放在头里但不给定义 —— 与 vb6_IntV/vb6_FixV 同一种放法。
vb6_VARIANT vb6_RoundV(vb6_VARIANT v, int32_t decimals);
// §11.206: 「半到偶」的唯一主人 —— Round 与浮点→窄整型 (vb6_FltToLng) 同问这一处。
double vb6_RoundHalfEven(double x);
// Fix 117: VB6 默认数值→字符串 (恒 P 位有效数字再剥尾零, P = Double 15 / Single 7;
// 定点 <=> 去尾零后需要的小数位 <= P 且整数位 <= P, 否则大写 E 指数; 账 #305 §11.297)
BSTR vb6_NumToBSTRDefault(double v, int isSingle);
// §11.297: 同一条口径的窄字符主人 (BSTR 出口与 Print # / Write # 都调它), 返回字符数。
int32_t vb6_NumToTextA(char* nbuf, int32_t cap, double v, int isSingle);
// Fix RND-SEQ: 与 VB6 逐值一致 (24-bit LCG + Randomize 折半 XOR)。seed 收 double:
//   有参 Randomize 取 double 高 32 位; Rnd(<0) 取 (float)seed 的位型; Rnd(0) 不推进。
float vb6_Rnd(double seed);

// 转换函数
int16_t vb6_CInt(double x);
// CVar：VB6 的 CVar 就是把表达式装进 Variant —— 与唯一权威 vb6_VariantFromValue 同口径
// （数值 / BSTR / Variant / 对象四档都已在那一枚 _Generic 里分派）。
// 修前这张表里有 "cvar" -> vb6_CVar，RTL 却没这枚符号 ⇒ vbzip 的 LNK2019。
#define vb6_CVar(x) vb6_VariantFromValue(x)
int32_t vb6_CLng(double x);
double vb6_CDbl(double x);
BSTR vb6_CStr(vb6_VARIANT x);
// C30-11 第六十二刀: Null 转换站。VB6 口径: Variant(Null) 隐式转 String 一律 **94**
// (Invalid use of Null) —— 读数 .temp/null/oracle_null.vbs: CStr 94 / Asc 94 / Replace 94 /
// Join 分隔符 94 / Split 源 94。散落在 "Variant 实参 → String 形参" 那一站与 CStr 内建。
// 与 vb6_CStr 分开的理由: & 运算与 Debug.Print 仍然按"宽松"走(各自另有口径,
// 后者 VB6 打的是文本 "Null"), 不能一刀切。
BSTR vb6_CStrStrict(vb6_VARIANT x);
// 值上下文里的 COM 调用结果: 若为 dispatch 对象则取默认成员 (VB6 隐式默认属性)。
vb6_VARIANT vb6_ComDefaultVariant(vb6_VARIANT v);
// §11.225 (第二百四十三刀): `&` 的两个出口。
//   vb6_AmpStr: 一侧能是 Null 时，把这一侧折成 BSTR —— Null ⇒ NULL（当空串用）、
//               Empty ⇒ 空串、其余照 vb6_CStr。
//   vb6_AmpVar: **两侧**都能是 Null 时的运算符本体 —— 两边都 Null ⇒ Null，否则串。
BSTR vb6_AmpStr(vb6_VARIANT v);
vb6_VARIANT vb6_AmpVar(vb6_VARIANT a, vb6_VARIANT b);
// C30-11 第七十三刀 (§B221): 「把一枚 Variant 右值收进 String 槽」—— Null 按 VB6 口径
// 报 94 且**目标不变** (E6/E7/E8 读数: err=94、s 仍是赋前的值)。单开一枚而不是直接用
// vb6_CStrStrict: 后者 raise 后交回空串, 赋值方会把空串写进目标 —— 与 VB6 不同。
void vb6_BSTR_AssignFromVariant(BSTR* target, vb6_VARIANT src);
// C30-11 第九十刀: 定长串目标 (UDT `String * N` 字段 / 模块级 `String * N`) 收 Variant 右值。
// 与 vb6_BSTR_AssignFromVariant 同一口径: Null ⇒ 94 且目标一字不动；其余档折成串后
// 再走定长写侧 (右补空格 / 右截断)。
void vb6_FixedStrAssignFromVariant(char* buf, int32_t cap, vb6_VARIANT src);
void vb6_LSetFromVariant(BSTR* target, int32_t cap, vb6_VARIANT src);
// C30-11 第七十五刀 (§B223): 「String 右值 → Double 目标」。
// 真 VB6 是隐式 String→Double: 数字串折成数, 其余含空串 ⇒ **13** 且目标不变。
// 以前把 BSTR 裸交给 double ⇒ 编译期 C2440 (探针 F2 `d = Null & ""` /
// F3 `d = CStr(Null)`), 所以没有存量编译通过的依赖。
void vb6_Dbl_AssignFromBSTR(double* target, BSTR src);
// C30-11 第七十六刀 (§B224): Null → Boolean / Double 目标 —— 报 94 且**目标不变**
// (真机 A2/A4)。与 vb6_BSTR_AssignFromVariant 同一口径。
void vb6_Bool_AssignFromVariant(int16_t* target, vb6_VARIANT src);
void vb6_Dbl_AssignFromVariant(double* target, vb6_VARIANT src);
// §11.255 (第二百七十三刀): Currency 目标同口径 —— Null ⇒ 94 且目标一字不动。
void vb6_Cur_AssignFromVariant(double* target, vb6_VARIANT src);
// §11.255: 同一口径的值位形（赋值站右值位置，94 时由 raise 中断）。
double vb6_CurFromVariantV(vb6_VARIANT v);
// C30-11 第九十七刀 (§11.75): Double 目标的严格变体→double 入口（Null ⇒ 94、非数字文本 ⇒ 13）。
// 只用于「vb6_Int/Fix/Abs(<整只 Variant 槽>) 落 Double 目标」这一形；vb6_VariantToDouble 本身保持宽松。
double vb6_DblStrict(vb6_VARIANT v);
// M22: typed CStr overloads
BSTR vb6_CStrLong(int32_t x);
BSTR vb6_CStrLongFromVariant(vb6_VARIANT x);   // Fix 158q: _Generic 兜底的 Variant 解包入口
// Fix 084m: LongLong → String (64 位, 不截断; vb6_Format 不认 VT_I8, 故独立实现)
BSTR vb6_CStrLongLong(int64_t x);
// ai/032: 无符号整型 (ULong/ULongLong) → String, 按**无符号十进制**输出。
// 为什么另开两条而不复用 vb6_CStrLong/LongLong: 那两条是有符号口径 (%d/%lld),
// CStr(&HFFFFFFFF As ULong) 会打成 "-1"。与 Fix 084m 另开 LongLong 同一处理由。
BSTR vb6_CStrULong(uint32_t x);
BSTR vb6_CStrULongLong(uint64_t x);
BSTR vb6_CStrDbl(double x);
BSTR vb6_CStrDblFromBSTR(BSTR s);      // vbeclipse: BSTR 实参 (后期绑定 COM 数值属性读) → vb6_Val 解析
BSTR vb6_CStrDblFromVariant(vb6_VARIANT v);  // Fix 158q 同款: _Generic 的 Variant 解包入口
// 账 #305 §11.296: Currency → 默认数值文本的唯一主人 (定点 4 位、去尾零、不受 15 位约束)。
// double 承载的值先过 vb6_CurrencyScale; Variant 里的 cyVal 直接交 *Scaled 那一枚。
int32_t vb6_CurScaledTextA(char* buf, int32_t cap, int64_t scaled);
BSTR vb6_CStrCurScaled(int64_t scaled);
BSTR vb6_CStrCur(double x);
BSTR vb6_CStrCurFromBSTR(BSTR s);            // _Generic 的 BSTR 档 (同 vb6_CStrDblFromBSTR)
BSTR vb6_CStrCurFromVariant(vb6_VARIANT v);  // _Generic 的 Variant 档
// Fix 117c: Single 专用 (VT_R4, 7 位有效数字 + 最短往返)
BSTR vb6_CStrSingle(float x);
BSTR vb6_CStrBool(int16_t x);
BSTR vb6_CStrByte(uint8_t x);
BSTR vb6_CStrDate(double x);
// P8.4: Variant版转换函数
// Fix 090d: 前置声明 (定义在下方"类型转换"区, 供 inline V 变体引用)
int16_t vb6_CBool(double v);
uint8_t vb6_CByte(double v);
float vb6_CSng(double v);
// 账 #416: 严格转换族读 Variant 里那串文本时问的那一句。以前这一档直接借
// vb6_VariantToDouble —— 它对 vtBSTR 走 vb6_Val(宽松)，于是同一个 `CInt(x)` 对
// 「x 是 String 变量」报 13、对「x 是装着同一串文本的 Variant」静默给 0，两半答两种。
// 数值/布尔之外的档仍归 vb6_VariantToDouble 那一枚权威，这里只把文本那一档改问严格解析。
// C30-11 第六十三刀: 这枚 inline 要抛 94 ⇒ 必须先有 ErrRaise 的原型，否则 C11 里先生成
// 隐式声明 int()，随后 vb6rtl_array.h 的 void(...) 就成了 C2371 冲突定义。
void vb6_ErrRaise(int32_t errNum, BSTR source, BSTR description);
static inline double vb6_VariantConvNum(vb6_VARIANT v) {
    // C30-11 第六十三刀: Variant(Null) 进 CInt/CLng/CDbl/CSng/CCur/CByte/CBool/CSByte/
    // CUInt/CULng/CUIntLng/CLngLng/CLngPtr 这一族 = **94**（VB6 口径；读数
    // .temp/null/oracle_num.vbs 全部 94）。Null 不是“数值 0”，以前落到 default 静默给 0。
    if (v.vt == vb6_vtNull) {
        vb6_ErrRaise(94, vb6_BSTR_FromStr(L"VBA.Conversion"),
                     vb6_BSTR_FromStr(L"Invalid use of Null"));
    }
    return (v.vt == vb6_vtBSTR) ? vb6_NumVal(v.bstrVal) : vb6_VariantToDouble(v);
}
static inline int16_t vb6_CIntV(vb6_VARIANT v) { return vb6_CInt(vb6_VariantConvNum(v)); }
static inline int32_t vb6_CLngV(vb6_VARIANT v) { return vb6_CLng(vb6_VariantConvNum(v)); }
static inline double vb6_CDblV(vb6_VARIANT v) { return vb6_VariantConvNum(v); }
static inline uint8_t vb6_CByteV(vb6_VARIANT v) { return vb6_CByte(vb6_VariantConvNum(v)); }
static inline float vb6_CSngV(vb6_VARIANT v) { return (float)vb6_VariantConvNum(v); }
static inline int16_t vb6_CBoolV(vb6_VARIANT v) {
    // C30-11 第六十三刀: CBool(Null) = 94（读数 oracle_num.vbs）。这一档自己那两条
    // 早退路不走 vb6_VariantConvNum，Null 会落最后一行静默给 0。
    if (v.vt == vb6_vtNull) {
        vb6_ErrRaise(94, vb6_BSTR_FromStr(L"VBA.Conversion"),
                     vb6_BSTR_FromStr(L"Invalid use of Null"));
    }
    if (v.vt == vb6_vtBoolean) return v.boolVal;
    if (v.vt == vb6_vtBSTR) return vb6_BoolVal(v.bstrVal);
    return vb6_CBool(vb6_VariantToDouble(v));
}

// ai/032: VB.NET 的无符号/窄整型转换函数 (阶梯 8/16/32/64):
//   CSByte → SByte(8 有符号) · CUInt → UInteger(16 无符号)
//   CULng  → ULong(32 无符号) · CULngLng → ULongLong(64 无符号)
// 与 CInt/CLng/CByte 同口径: 收 double, 由调用点的 _Generic/NumVal 分诊 BSTR/Variant,
// 并沿用 vb6_OvfChk 的 VB6 语义 (越界是 Error 6, 不是静默截断)。
int8_t   vb6_CSByte(double x);
uint16_t vb6_CUInt(double x);
uint32_t vb6_CULng(double x);
uint64_t vb6_CULngLng(double x);
static inline int8_t   vb6_CSByteV(vb6_VARIANT v) { return vb6_CSByte(vb6_VariantConvNum(v)); }
static inline uint16_t vb6_CUIntV(vb6_VARIANT v)  { return vb6_CUInt(vb6_VariantConvNum(v)); }
static inline uint32_t vb6_CULngV(vb6_VARIANT v)  { return vb6_CULng(vb6_VariantConvNum(v)); }
static inline uint64_t vb6_CULngLngV(vb6_VARIANT v) { return vb6_CULngLng(vb6_VariantConvNum(v)); }
// CLngLng — 阶梯里有符号的 64 位那一档 (CInt/CLng 的 32 位往上数第三级)。
// 与 CLng 同口径: 收 double, 半值远离零 (vb6_FltToLng), 越界按 VB6 语义报 Error 6。
// 用途 (ComCtlsDemo ProgressBar.ctl 的 `#If Win64` 分支): 给
// ITaskBarList3::SetProgressValue(HWND, ULONGLONG, ULONGLONG) 送 64 位值 ——
// VB6 没有 LongLong 类型, 只能用转换函数把值凑成 64 位整数送进 vtable 调用。
int64_t vb6_CLngLng(double x);
static inline int64_t vb6_CLngLngV(vb6_VARIANT v) { return vb6_CLngLng(vb6_VariantConvNum(v)); }
// twinBASIC 形 CLngPtr (doc.twinbasic.vb6.pro .../Conversion/CLngPtr.html): 转 LongPtr
// (x86 = Long / x64 = LongLong), 越界 Error 6 —— 与上面四档同族 (FltToLng + OvfChk)。
intptr_t vb6_CLngPtr(double x);
static inline intptr_t vb6_CLngPtrV(vb6_VARIANT v) { return vb6_CLngPtr(vb6_VariantConvNum(v)); }
// CLngPtr 的 void* 实参档 (StrPtr / 裸 COM 结果的指针值): 精确转指针宽度整数,
// 不给这一档会被 default 的 double 形参拒收 (C2440)。
static inline intptr_t vb6_CLngPtrFromPtr(void* p) { return (intptr_t)(uintptr_t)p; }

// 类型检查: 这些谓词只是读 Variant 的 vt 字段，热循环里高频调用；放头文件 static inline
// 让 /O2 省掉按值传 24 字节 VARIANT 的拷贝与跨 TU 调用开销（见 b886 基准/夹具）。
int32_t vb6_IsNumeric(vb6_VARIANT v);
// b961: IsNull(Field) on a late-bound ADODB.Field / object expression must inspect
// the object's default member Value (VB6 default-property propagation), not just vt.
int32_t vb6_IsNullDispatchValue(void* disp);
static inline int32_t vb6_IsNull(vb6_VARIANT v) {
    if (v.vt == vb6_vtNull) return -1;
    if (v.vt == vb6_vtDispatch && v.pdispVal) return vb6_IsNullDispatchValue((void*)v.pdispVal);
    return 0;
}
static inline int32_t vb6_IsEmpty(vb6_VARIANT v) {
    return v.vt == vb6_vtEmpty ? -1 : 0;
}
// IsObject asks whether VarType is vbObject(9): `Set v = Nothing` is still True.
static inline int32_t vb6_IsObject(vb6_VARIANT v) {
    return v.vt == vb6_vtDispatch ? -1 : 0;
}
static inline int32_t vb6_IsArray(vb6_VARIANT v) {
    return (v.vt & 0x2000) ? -1 : 0;
}
// 账 #418 (§B192): 同一句问「像不像」而不是「折出几号」—— IsDate 的文本档问这一枚，
// 它**不报错**（判据不是一次转换），收下集合就是那条唯一解析站点的成功集。
int32_t vb6_DateCanParse(BSTR s);
static inline int32_t vb6_IsDate(vb6_VARIANT v) {
    if (v.vt == vb6_vtDate) return -1;
    // String operand asks whether vb6_DateCanParse accepts it (IsDate("2026/1/1") True).
    if (v.vt == vb6_vtBSTR) return vb6_DateCanParse(v.bstrVal);
    return 0;
}
static inline int32_t vb6_IsError(vb6_VARIANT v) {
    return v.vt == vb6_vtError ? -1 : 0;
}
// P21-09: CVErr — create VT_ERROR Variant
vb6_VARIANT vb6_CVErr(int32_t errorNumber);

BSTR vb6_TypeName(vb6_VARIANT v);
static inline int32_t vb6_VarType(vb6_VARIANT v) {
    return (int32_t)v.vt;
}

// 内置对象
void vb6_Debug_Print(BSTR s);
void vb6_Debug_PrintInt(int32_t n);
void vb6_Debug_PrintDouble(double d);

// Debug.Print 变参版 (cgen保留接口, 暂未使用)
// 内部使用stdarg, fmt字符: s=BSTR, d=int32_t, f=double
void vb6_DebugOutputFmt(const char* fmt, ...);

// 简化版: 单BSTR输出+换行
void vb6_DebugPrintStr(BSTR s);

// Debug.Print 分项输出: 逐参数输出不换行, 最后统一换行
void vb6_DebugWriteBSTR(BSTR s);       // 输出BSTR片段(不换行)
void vb6_DebugWriteLong(int32_t n);    // 输出整数片段(不换行)
void vb6_DebugWriteDouble(double d);   // 输出浮点片段(不换行; CStr 的 15 位口径)
void vb6_DebugWriteSingle(double v);   // 输出 Single 档片段(不换行; 7 位口径, 实参按 double 传)
void vb6_DebugWriteNewline(void);      // 输出换行

// 控制台输出: 宽字符走控制台原生路径 (WriteConsoleW, 与 chcp 无关); 重定向时写 UTF-8 字节。
// 中文 cmd 默认代码页 936, 而 RTL 内部是 UTF-16 —— 直接把宽字符交给 CRT 的窄路径会在
// 非 CJK 代码页/重定向下把中文丢成 '?'。所有"给人看的"控制台输出都该走这两个函数。
void vb6_ConWriteOutW(const wchar_t* s, int len);
void vb6_ConWriteErrW(const wchar_t* s, int len);

// Fix 161: 控制台输入原语 (stdin 侧) —— 与上面的输出侧对称:
//   真控制台(键盘) → ReadConsoleW  (本就是 UTF-16)
//   管道/重定向     → ReadFile 字节 → MultiByteToWideChar(GetConsoleCP() ?: ACP)
// 原 vb6_InputBox 用裸 fgetws(stdin) 会把管道字节当 UTF-16 解析 ⇒ ASCII/中文
// 全部读错(不是显示乱码)。VB6 侧无对应关键字, 供宿主/夹具 Declare 或 RTL 内部调用。
int32_t vb6_ConInputIsConsole(void);  // 1=控制台键盘, 0=管道/重定向
BSTR vb6_ConReadLine(void);           // 读一行(不含行尾); 无输入时返回空 BSTR
BSTR vb6_ConReadKey(void);            // 读一个字符(取行首字符)

// Fix 161: Console 对象 (对齐 twinBASIC) —— VB6 侧 `Console.ReadLine()` 等
void vb6_Console_Write(BSTR s);
void vb6_Console_WriteLine(BSTR s);
BSTR vb6_Console_ReadLine(void);
BSTR vb6_Console_ReadKey(void);

// 整除 / 取模 / 浮点除: 热循环里每一步都会调用，定义放头文件 static inline，
// 配合默认 /O2 让常量除数（如 i \ 7）在调用方直接强度削减；除零仍走冷路径
// vb6_ErrRaiseNumber(11)（On Error Resume Next 下记录 Err.Number=11 并返回 0）。
void vb6_ErrRaiseNumber(int32_t errNum);
static inline int32_t vb6_IntDiv(int32_t a, int32_t b) {
    if (b == 0) { vb6_ErrRaiseNumber(11); return 0; }
    return a / b;
}

// Task #44: VB6 '/' 与 Mod 的字面量 0 除数 → 运行期错误 11
// (常量折叠 C2124 规避 + On Error Resume Next 语义, 见 vb6rtl.c 实现)
static inline double vb6_Num_Div(double a, double b) {
    if (b == 0.0) { vb6_ErrRaiseNumber(11); return 0.0; }
    return a / b;
}
static inline int32_t vb6_Num_Mod(int32_t a, int32_t b) {
    if (b == 0) { vb6_ErrRaiseNumber(11); return 0; }
    return a % b;
}

// ai/032: 无符号整除/取余 (ULong=32 位 · ULongLong=64 位)。vb6_IntDiv / vb6_Num_Mod
// 的形参是 int32_t, 无符号操作数会被先按有符号解释 (实测 `&H80000000 As ULong \ 2`
// 得 3221225472 而非 1073741824), 所以这两档必须另走无符号版。除零同样是错误 11。
static inline uint32_t vb6_IntDivULong(uint32_t a, uint32_t b) {
    if (b == 0) { vb6_ErrRaiseNumber(11); return 0; }
    return a / b;
}
static inline uint32_t vb6_Num_ModULong(uint32_t a, uint32_t b) {
    if (b == 0) { vb6_ErrRaiseNumber(11); return 0; }
    return a % b;
}
static inline uint64_t vb6_IntDivULongLong(uint64_t a, uint64_t b) {
    if (b == 0) { vb6_ErrRaiseNumber(11); return 0; }
    return a / b;
}
static inline uint64_t vb6_Num_ModULongLong(uint64_t a, uint64_t b) {
    if (b == 0) { vb6_ErrRaiseNumber(11); return 0; }
    return a % b;
}

// ai/032 rev2: 有符号 64 位整除/取余。`\` / `Mod` 的档位由 CCodeGen::intDivResultType
// 一处给出: 32 位异符号 (如 ULong \ Long) 按 VB.NET 的提升规则要升到 64 位**有符号**
// 再除, 而 vb6_IntDiv 只有 int32_t 形参 —— 少了这两条就只能退回 32 位截断。
// 除零同样是运行期错误 11。
static inline int64_t vb6_IntDivLongLong(int64_t a, int64_t b) {
    if (b == 0) { vb6_ErrRaiseNumber(11); return 0; }
    return a / b;
}
static inline int64_t vb6_Num_ModLongLong(int64_t a, int64_t b) {
    if (b == 0) { vb6_ErrRaiseNumber(11); return 0; }
    return a % b;
}

// C3 扩展 (ai/032): `<<` / `>>` 移位。cgen 一律包成这三个 inline 之一, 而不是直接
// 发 C 的 `a << b`, 因为 C 的移位在三处与 VB.NET 语义不同 —— 其中两处是 UB:
//
//   1) 移位计数必须屏蔽。VB.NET 把计数屏蔽到操作数位宽内, C 对 计数 >= 位宽 是
//      **未定义行为** (变量计数时优化器可变出任意结果)。这里统一按 63 取模 ——
//      取 63 而不是"按左操作数位宽"是有意的: cgen 把结果抬到至少 32 位 (见
//      cgen_expr_binary.cpp 的 castBack), 于是 `1 << 20` 拿到 1048576 而不是被
//      C3 的 16 位 Integer 截成 0, 与 VB.NET 的实测答案一致。
//   2) 有符号左移溢出 (`&H80000000 << 1`) 在 C 里是 UB。这里按 uint64 位模式左移,
//      位模式确定, 再由 cgen 的截断回目标类型 —— 结果与 VB.NET 的 wrap 一致。
//   3) `>>` 的有符号性。VB.NET 对有符号整型是**算术**右移 (补符号位), 对无符号整型
//      (Byte/UInteger/ULong/ULongLong) 是**逻辑**右移 (补 0)。C 的 >> 对有符号数是
//      实现定义, 所以分成 vb6_Shr (有符号) / vb6_ShrU (无符号) 两支, 由 cgen 按
//      左操作数的有符号性选。
static inline int64_t vb6_Shl(int64_t v, int64_t n) {
    return (int64_t)((uint64_t)v << (uint64_t)(n & 63));
}
static inline int64_t vb6_Shr(int64_t v, int64_t n) {
    return v >> (n & 63);   /* 有符号: 算术右移 (MSVC/Clang 均按符号扩展) */
}
static inline int64_t vb6_ShrU(uint64_t v, int64_t n) {
    return (int64_t)(v >> (uint64_t)(n & 63));   /* 无符号: 逻辑右移 */
}

// 幂运算
double vb6_Pow(double base, double exp);

// 对象操作
void* vb6_NewObject(const wchar_t* className);
int32_t vb6_TypeOf(void* obj, const wchar_t* typeName);
/* 账 #305 §11.103 (第一百二十一... 刀): 项目类实例跨 void* 槽之后的 TypeOf —— 正面判据。
 * 只认两位现成主人: 包装器自报类名 (vb6_ComObject_ClassNameA, 与 TypeName 同源) 与
 * 工程类反查表 (vb6_FindProjectClassDesc, 裸实例落进 void* 槽那一格)。
 * 表外一律 0 (假) —— 不碰 QI 那条腿, 也不把"猜不出"说成"是"。 */
int32_t vb6_TypeOfProject(void* obj, const wchar_t* typeName);
vb6_VARIANT vb6_DictAccess(void* obj, const wchar_t* key);
// C30-7: `rst!Field = v`（Recordset 字段写）。vb6_DictAccess 是读侧糖，函数调用
// 不是左值，赋值必须另走这里（否则 C2106）。实现见 vb6rtl_conv.c。
void vb6_DictAssign(void* obj, const wchar_t* key, void* value);

// 字符串函数 (补充)
BSTR vb6_Replace(BSTR expr, BSTR find, BSTR rep, int32_t start, int32_t count, int32_t compare);
BSTR vb6_Space(int32_t n);
BSTR vb6_String(int32_t n, int32_t charCode);
// §11.266: charCode 位收到变体时的收口（首字符串 ⇒ 码、空串 ⇒ 5、Null ⇒ 94、Empty ⇒ 0、
// 数值 ⇒ CInt 半到偶；真机 P305 读数）。
int32_t vb6_VariantCharCode(vb6_VARIANT v);
int32_t vb6_StrComp(BSTR s1, BSTR s2, int32_t compare);
BSTR vb6_StrReverse(BSTR s);
int32_t vb6_InStrRev(BSTR haystack, BSTR needle, int32_t start, int32_t compare);
BSTR vb6_LCase_str(BSTR s);  // LCase$别名
BSTR vb6_UCase_str(BSTR s);
int16_t vb6_Like(BSTR source, BSTR pattern);  // Like运算符
// <vbeclipse>: 带比较模式的 Like (mode: 0=vbBinaryCompare, 非0=文本)。
// `Option Compare Text` 模块里 codegen 发改写调用点到这里。
int16_t vb6_LikeC(BSTR source, BSTR pattern, int32_t mode);
// §11.236 (第二百五十四刀): 非字符串操作数的 Like —— 真机 P375 (N1..N8) 两侧都按 CStr 折成串
// 再比 (`1 Like "1"` True、`True Like "True"` True、`"1" Like 1` True)。这两个临时 BSTR
// 是发码侧现造的, 必须由本函数按 ownSrc/ownPat 收回 (否则每次调用漏一枚)。
int16_t vb6_LikeX(BSTR source, BSTR pattern, int32_t mode, int32_t ownSrc, int32_t ownPat);
// <vbeclipse>: 文本比较的唯一口径 (CompareStringW 区域语言序, 见 vb6rtl_string.c);
// vb6_StrComp 的 vbTextCompare 形与 Option Compare Text 模块的运算符共用它。
int vb6_TextCmp(const wchar_t* a, const wchar_t* b);
// §11.250 (第二百六十八刀): 文本折叠的唯一口径 —— 单字符简单大写/小写映射。
//   比较(TextCmpSpan)、搜索(TextFind/TextFindRev/TextMatchAt)、Like、UCase/LCase、
//   StrConv 的大小写档全走这两枚；不要再就地写 towlower/towupper（C 区域只认 ASCII）。
wchar_t vb6_FoldUpper(wchar_t c);
wchar_t vb6_FoldLower(wchar_t c);

// ============================================================
// P14.2.2: 系统函数
// ============================================================
BSTR vb6_Dir(BSTR pathname, int32_t attributes);
BSTR vb6_CurDir(BSTR drive);
int32_t vb6_Shell(BSTR pathname, int32_t windowstyle);
BSTR vb6_Environ(BSTR envstring);
BSTR vb6_Command(void);










// 数学函数 (补充)
double vb6_Sin(double x);
double vb6_Cos(double x);
double vb6_Tan(double x);
double vb6_Atn(double x);
double vb6_Log(double x);
double vb6_Exp(double x);
double vb6_Fix(double x);
double vb6_Int(double x);
void vb6_Randomize(double seed);
void vb6_RandomizeTimer(void);   // Fix RND-SEQ: 裸 Randomize (Timer 的 Single 位型)
float vb6_Rnd_Full(int32_t seed);

// 日期时间函数
double vb6_Now(void);
double vb6_Date(void);
double vb6_Time(void);
void vb6_DateSet(BSTR dateStr);
void vb6_TimeSet(BSTR timeStr);
int32_t vb6_Year(double date);
int32_t vb6_Month(double date);
int32_t vb6_Day(double date);
int32_t vb6_Hour(double time);
int32_t vb6_Minute(double time);
int32_t vb6_Second(double time);

// P14.2.4: DateAdd/DateDiff/DatePart/DateSerial
double vb6_DateSerial(int32_t year, int32_t month, int32_t day);
// P14.2.4: DateAdd/DateDiff/DatePart
double vb6_DateAdd(BSTR interval, double number, double date);
int64_t vb6_DateDiff(BSTR interval, double date1, double date2, int32_t firstDayOfWeek, int32_t firstWeekOfYear);
int32_t vb6_DatePart(BSTR interval, double date, int32_t firstDayOfWeek, int32_t firstWeekOfYear);

// P21-B: Weekday/DateValue/TimeSerial/TimeValue
int32_t vb6_Weekday(double date, int32_t firstDayOfWeek);
// 账 #427 (§B201): 「这一年里第几周」这一问的唯一出口 (定义在 vb6rtl_date.c)。
// 读者两位: vb6_DatePart 的「ww」臂与 vb6_Format 的「ww」档 —— 所以它不再是 date.c 的内部静态函数。
int32_t vb6_WeekOfYear(int32_t serial, int32_t fdow, int32_t fwoy);
// 账 #429 (§B203) 第一百零一刀: locale 的那几问在 RTL 里只许一处答案 (定义在 vb6rtl_format.c)。
// 读者跨文件 —— vb6rtl_system.c 的 vb6_FormatDateTime、vb6rtl_conv.c 的 vb6_CStrDate、Format 家族自己，
// 所以它们不是 file-static。「general date 什么时候该带长时间」这一条也只住在最后那条出口里。
void vb6_fmtLocaleShortDate(const SYSTEMTIME* st, wchar_t* out, size_t cap);
void vb6_fmtLocaleLongDate(const SYSTEMTIME* st, wchar_t* out, size_t cap);
void vb6_fmtLocaleLongTime(const SYSTEMTIME* st, wchar_t* out, size_t cap);
// §11.198 (第二百一十五刀): 第一参传**序列号** —— 「日期部分为零」那一档只给时间，
// SYSTEMTIME 自己答不出这件事（序列 0..1 落在 1899-12-30，与真日期同形）。
void vb6_fmtLocaleGeneralDate(const SYSTEMTIME* st, double serial, wchar_t* out, size_t cap);
// §11.201: 「日期部分为零」(含四入进位) —— general date 与 Print # 两站问同一句。
int vb6_fmtDatePartIsZero(double serial);
double vb6_DateValue(BSTR dateStr);
double vb6_TimeSerial(int32_t hour, int32_t minute, int32_t second);
double vb6_TimeValue(BSTR timeStr);
// 账 #417 (§B191): 文本→日期序列的解析只有 vb6rtl_date.c 里那一条 VarDateFromStr 站点,
// 「认不出算几号」由下面两位主人各按自己的档答 (全是 13, 但**认不认纯数字串**两档不同):
//   vb6_DateParse = DateValue / TimeValue / CStr(日期形文本) 那一档, 只认日期时间写法;
//   vb6_DateVal   = CDate 那一档 = 日期写法 ∪ 严格数值 (vb6_NumVal), 且保留时间小数。
// 实测口径见 .build/k234_cdate.vbs / k235_datescan.vbs / k236_datefail.vbs。
double vb6_DateParse(BSTR s);
double vb6_DateVal(BSTR s);
// §11.191 (第二百零八刀): 静默版的“文本→日期序列” (Variant 比较那一档用 —— 真机 Z4 答假且
// 不报错, 所以不能复用会报 13 的 vb6_DateVal)。返回 0 = 解不开。
int32_t vb6_TryDateValQuiet(BSTR s, double* out);

// P14.3.4: App全局对象属性
BSTR vb6_App_Path(void);     // App.Path - EXE所在目录
BSTR vb6_App_EXEName(void);  // App.EXEName - EXE文件名(不含扩展名)
intptr_t vb6_App_hInstance(void); // App.hInstance - 模块实例句柄 (Fix 179: 必须是指针宽度)
BSTR vb6_App_HelpFile(void); // App.HelpFile - 帮助文件名(无App COM对象, 返回空串)
// 账 #305 第320刀 (账 #592): App.Title 的运行期真值只有一格 (vb6rtl_system.c) ——
// 生成的入口点在 vb6_Init 之后把 .vbp 的 Title 播种进来; `App.Title = v` (VB6 允许运行期改)
// 也只走这一枚 setter。setter **借入** (内部复制一份, 调用方不必交出所有权)。
void vb6_SetAppTitle(const wchar_t* title);
BSTR vb6_App_Title(void);                  // App.Title 读取 (返回副本; 未播种时退 EXEName)
const wchar_t* vb6_AppTitleBorrow(void);   // 内部: MsgBox 默认题头 (借用, 勿释放; 未播种 = NULL)
// 账 #305 第二百六十四刀: App.PrevInstance 的定义在 vb6rtl_system.c, 此前**任何头里都没有声明**
// ⇒ 生成代码那发走 C4013 隐式声明。这一枚恰好返回 int32_t, 隐式「extern 返回 int」同型,
// 所以两架构都出不了错 —— 但它是 §B202 那条规则该抓而没抓到的活样本, 补上以自证规则问对了问题。
int32_t vb6_App_PrevInstance(void); // App.PrevInstance - 本程序的另一个实例是否在跑

// 账 第387格 (VBMAN ActiveX DLL): 裸 `App` 作为**值**（`Set HostApp = App`）以前发
// `(void*)0` —— 变量拿到的是一枚 Nothing，随后 `HostApp.Major` 当场 91。
// VB6 里 App 是真对象（TypeName 答 "App"，`App Is Nothing` 是 False），属性读取
// 既能静态折叠（App.Path → vb6_App_Path()），也能晚绑定（经这个对象）。
// 本族 = 那枚对象的运行期真值 + 单例 IDispatch。
// 版本号与信息串只住这一格：入口点按 .vbp 播种（缺省 1.0.0 / 空串，与 VB6 默认同）。
void vb6_SetAppVersion(int32_t major, int32_t minor, int32_t revision);
void vb6_SetAppInfo(const wchar_t* company, const wchar_t* product,
                    const wchar_t* fileDescription, const wchar_t* legalCopyright,
                    const wchar_t* legalTrademarks, const wchar_t* comments);
void vb6_SetAppHelpFile(const wchar_t* helpFile);
int32_t vb6_App_Major(void);
int32_t vb6_App_Minor(void);
int32_t vb6_App_Revision(void);
int32_t vb6_App_StartMode(void);                 // 0 = vbSModeStandalone (只读)
int32_t vb6_App_TaskVisible(void);               // Boolean 默认 True, 可读写
void    vb6_AppSetTaskVisible(int32_t v);
int32_t vb6_App_OleServerBusyTimeout(void);      // Long 默认 10000, 可读写 (>=0)
void    vb6_AppSetOleServerBusyTimeout(int32_t v);
BSTR    vb6_App_OleServerBusyMsgTitle(void);     // 默认跟随 App.Title, 可读写 (空串=跟随)
void    vb6_AppSetOleServerBusyMsgTitle(BSTR v);
BSTR    vb6_App_OleServerBusyMsgText(void);      // 默认 "", 可读写
void    vb6_AppSetOleServerBusyMsgText(BSTR v);
int32_t vb6_App_OleServerBusyRaiseError(void);   // Boolean 默认 False, 可读写
void    vb6_AppSetOleServerBusyRaiseError(int32_t v);
int32_t vb6_App_OleRequestPendingTimeout(void);  // Long 默认 5000, 可读写 (>=0)
void    vb6_AppSetOleRequestPendingTimeout(int32_t v);
BSTR    vb6_App_OleRequestPendingMsgTitle(void); // 默认跟随 App.Title, 可读写
void    vb6_AppSetOleRequestPendingMsgTitle(BSTR v);
BSTR    vb6_App_OleRequestPendingMsgText(void);  // 默认 "", 可读写
void    vb6_AppSetOleRequestPendingMsgText(BSTR v);
int32_t vb6_App_NonModalAllowed(void);           // 只读 True
int32_t vb6_App_UnattendedApp(void);             // 只读 False
int32_t vb6_App_RetainedProject(void);           // 只读 False
void    vb6_AppSetHelpFile(BSTR v);
int32_t vb6_App_LogMode(void);                   // 默认 1 (vbLogOff), StartLogging 后变化
BSTR vb6_App_LogPath(void);                      // vbLogToFile 时的日志路径, 否则空串
void vb6_App_StartLogging(BSTR path, int32_t mode);
void vb6_App_LogEvent(BSTR buffer, int32_t eventType);
BSTR vb6_App_CompanyName(void);
BSTR vb6_App_ProductName(void);
BSTR vb6_App_FileDescription(void);
BSTR vb6_App_LegalCopyright(void);
BSTR vb6_App_LegalTrademarks(void);
BSTR vb6_App_Comments(void);
void* vb6_App_Object(void);        // 裸 App 的值：进程级单例 IDispatch（引用计数只记不释放）

// P18-C: Clipboard 对象 (docs/vb6_ctlprops.md: Clear/GetData/GetFormat/GetText/SetData/SetText)
void   vb6_Clipboard_Clear(void);
void   vb6_Clipboard_SetText(BSTR text, int32_t format);  // format: 1=vbCFText(Unicode), &HBF01=vbCFRTF
BSTR   vb6_Clipboard_GetText(int32_t format);
void   vb6_Clipboard_SetData(void* pPicture, int32_t format);  // format: 0/2=vbCFBitmap, 8=vbCFDIB, 14=vbCFEMetafile
vb6_VARIANT vb6_Clipboard_GetData(int32_t format);
int32_t vb6_Clipboard_GetFormat(int32_t format);  // 1=vbCFText, 2=vbCFBitmap, etc.
void*  vb6_Clipboard_Object(void);        // 裸 Clipboard 的值：进程级单例 IDispatch

// P18-C: Screen 对象
int32_t vb6_Screen_Width(void);      // Screen.Width (twips)
int32_t vb6_Screen_Height(void);     // Screen.Height (twips)
int32_t vb6_Screen_MouseX(void);     // Mouse position X (twips)
int32_t vb6_Screen_MouseY(void);     // Mouse position Y (twips)
void*  vb6_Screen_ActiveControl(void);  // Active control HWND
void*  vb6_Screen_ActiveForm(void);     // Active form HWND
int32_t vb6_Screen_TwipsPerPixelX(void);
int32_t vb6_Screen_TwipsPerPixelY(void);
// Fix 161f: Screen.MousePointer 全局读/写 (非控件级)
int32_t vb6_Screen_MousePointer(void);
void    vb6_Screen_SetMousePointer(int32_t pointer);

// P18-C: Printer 对象
void   vb6_Printer_Print(BSTR text);
void   vb6_Printer_EndDoc(void);
void   vb6_Printer_NewPage(void);
int32_t vb6_Printer_Width(void);
int32_t vb6_Printer_Height(void);
int32_t vb6_Printer_CurrentX(void);
int32_t vb6_Printer_CurrentY(void);
void   vb6_Printer_SetCurrentX(int32_t x);
void   vb6_Printer_SetCurrentY(int32_t y);
// Task #39: Printer / Printers 内置全局对象 (cDlg.cls ShowFont / IsPrinter)
// b994: vb6_Printer_Object 交 Printer IDispatch 单例 (Set x = Printer; 不再交 DC 哨兵);
// vb6_Printer_hDC: HDC 句柄 (Printer.hDC, ChooseFont.hDC 等 API 用);
// vb6_Printers_Collection: 交 Printers IDispatch 单例 (Count/Item/_NewEnum, EnumPrintersW).
// vb6_Screen_Object: 交 Screen IDispatch 单例 (Set x = Screen).
void*  vb6_Printer_Object(void);

// Fix <vbeclipse>: vb6_Screen_Object — Screen 全局对象; b994 起交 Screen IDispatch 单例.
// .Width/.MouseX 等已登记成员在 MemberAccess 分支直接发 vb6_Screen_Xxx();
// 未登记成员赋值走对象路径; Set x = Screen 得到真对象.
void*  vb6_Screen_Object(void);
extern void* vb6_Screen_MouseIcon;         // Fix <vbeclipse>: Screen.MouseIcon 读写槽
void*  vb6_Printer_hDC(void);
void*  vb6_Printers_Collection(void);
// b997: bare `Forms` in object context (`Set x = Forms`) -> Forms IDispatch singleton.
void*  vb6_Forms_Collection(void);
// b997: HFONT for the active Printer slot's Font (shared with vb6forms_draw.c).
void*  vb6_Printer_FontHandle(void* dc);

// C2224 Printer/Printers 数据属性族 (PhotoDemon Printing.bas / File_PrintXP.frm):
//   VB6 里 `Printers(i)` 返回 Printer 对象, `.DeviceName`/`.Port`/`.Copies`/
//   `.PrintQuality` 是**数据属性**而不是方法。RTL 没有真 IDispatch 可绑, 于是:
//   · 集合元素按**结构体值**返回 ⇒ `Printers(i).DeviceName` 就是普通成员读 (`.` 合法);
//   · 默认打印机那四个属性走独立存取器。
//   b994: 集合按 EnumPrintersW 枚举 (无打印机时 Count=0); 越界索引字段给空串/当前全局设置。
typedef struct vb6_PrinterInfo {
    BSTR    DeviceName;
    BSTR    Port;
    int32_t Copies;
    int32_t PrintQuality;
} vb6_PrinterInfo;

int32_t         vb6_Printers_Count(void);
vb6_PrinterInfo vb6_Printers_Item(int32_t index);
BSTR    vb6_Printer_DeviceName(void);
BSTR    vb6_Printer_Port(void);
int32_t vb6_Printer_Copies(void);
void    vb6_Printer_SetCopies(int32_t copies);
int32_t vb6_Printer_PrintQuality(void);
void    vb6_Printer_SetPrintQuality(int32_t quality);
// File_PrintXP.frm:422/423 的 `Me.ScaleX(Printer.Width, Printer.ScaleMode, vbInches)` ——
// 源量纲 (Width/Height 是 twips, 与 VB6 默认 ScaleMode = 1 一致)。全语料无写入点。
int32_t vb6_Printer_ScaleMode(void);

// b995: _Printer optional members (static Printer.<member> mapping + late-bound
// Printer IDispatch dispatch). TextWidth/TextHeight measure with the printer font
// and return twips (Printer.ScaleMode default = 1); ScaleX/ScaleY share the single
// vb6_ScaleUnitX/Y unit-conversion authority; KillDoc aborts a started print job;
// PaintPictureAt is the argv-style sink shared with the late-bound Invoke arm.
void   vb6_Printer_KillDoc(void);
double vb6_Printer_TextWidth(BSTR text);
double vb6_Printer_TextHeight(BSTR text);
double vb6_Printer_ScaleX(double x, int32_t fromScale, int32_t toScale);
double vb6_Printer_ScaleY(double y, int32_t fromScale, int32_t toScale);
void   vb6_Printer_PaintPictureAt(int argc, void** argv);

// b996: _Printer remaining properties + Scale custom coordinate system. Read-only:
// Page / FontCount / Fonts(index) / TwipsPerPixelX / TwipsPerPixelY / DriverName.
// Read-write: FontName/FontSize/FontBold/FontItalic/FontStrikethru/FontUnderline/
// FontTransparent/Font (StdFont object), ScaleLeft/ScaleTop/ScaleWidth/ScaleHeight/
// ScaleMode, DrawStyle/FillStyle/FillColor/DrawMode, Orientation/PaperSize/Zoom/
// PaperBin/ColorMode/Duplex/TrackDefault/RightToLeft. Scale method mirrors Form.Scale
// (hasXY=0 resets to twips; hasXY=1 sets ScaleLeft/Top/Width/Height + ScaleMode=0).
// All of them are also reachable through the late-bound Printer IDispatch dispatch.
int32_t vb6_Printer_Page(void);
int32_t vb6_Printer_FontCount(void);
BSTR    vb6_Printer_Fonts(int32_t index);
float   vb6_Printer_TwipsPerPixelX(void);
float   vb6_Printer_TwipsPerPixelY(void);
BSTR    vb6_Printer_DriverName(void);
BSTR    vb6_Printer_FontName(void);
void    vb6_Printer_SetFontName(BSTR name);
float   vb6_Printer_FontSize(void);
void    vb6_Printer_SetFontSize(double size);
int32_t vb6_Printer_FontBold(void);
void    vb6_Printer_SetFontBold(int32_t on);
int32_t vb6_Printer_FontItalic(void);
void    vb6_Printer_SetFontItalic(int32_t on);
int32_t vb6_Printer_FontStrikethru(void);
void    vb6_Printer_SetFontStrikethru(int32_t on);
int32_t vb6_Printer_FontUnderline(void);
void    vb6_Printer_SetFontUnderline(int32_t on);
int32_t vb6_Printer_FontTransparent(void);
void    vb6_Printer_SetFontTransparent(int32_t on);
void*   vb6_Printer_FontObj(void);
void    vb6_Printer_SetFontObj(void* font);
void    vb6_Printer_SetScaleMode(int32_t mode);
float   vb6_Printer_ScaleLeft(void);
void    vb6_Printer_SetScaleLeft(double v);
float   vb6_Printer_ScaleTop(void);
void    vb6_Printer_SetScaleTop(double v);
float   vb6_Printer_ScaleWidth(void);
void    vb6_Printer_SetScaleWidth(double v);
float   vb6_Printer_ScaleHeight(void);
void    vb6_Printer_SetScaleHeight(double v);
void    vb6_Printer_ApplyScale(int32_t hasXY, double x1, double y1, double x2, double y2);
int32_t vb6_Printer_DrawGetStyle(void);
void    vb6_Printer_DrawSetStyle(int32_t v);
int32_t vb6_Printer_DrawGetFillStyle(void);
void    vb6_Printer_DrawSetFillStyle(int32_t v);
int32_t vb6_Printer_DrawGetFillColor(void);
void    vb6_Printer_DrawSetFillColor(int32_t v);
int32_t vb6_Printer_DrawGetMode(void);
void    vb6_Printer_DrawSetMode(int32_t v);
int32_t vb6_Printer_Orientation(void);
void    vb6_Printer_SetOrientation(int32_t v);
int32_t vb6_Printer_PaperSize(void);
void    vb6_Printer_SetPaperSize(int32_t v);
int32_t vb6_Printer_Zoom(void);
void    vb6_Printer_SetZoom(int32_t v);
int32_t vb6_Printer_PaperBin(void);
void    vb6_Printer_SetPaperBin(int32_t v);
int32_t vb6_Printer_ColorMode(void);
void    vb6_Printer_SetColorMode(int32_t v);
int32_t vb6_Printer_Duplex(void);
void    vb6_Printer_SetDuplex(int32_t v);
int32_t vb6_Printer_TrackDefault(void);
void    vb6_Printer_SetTrackDefault(int32_t v);
int32_t vb6_Printer_RightToLeft(void);
void    vb6_Printer_SetRightToLeft(int32_t v);

// P18-C: Forms 集合
int32_t vb6_Forms_Count(void);
void*  vb6_Forms_Item(int32_t index);  // 0-based
void   vb6_Forms_Register(void* hwnd, const char* name);   // 窗体创建时注册（账 #257: 带上 VB 模块名，宿主模型的 .Name 从此有数可问）
void   vb6_Forms_Unregister(void* hwnd); // 窗体销毁时注销
void   vb6_Forms_LoopDepth(int delta);   // Fix 188: 消息循环进出 (最后一个窗体卸载才投 WM_QUIT)
void*  vb6_Forms_GetActive(void);        // Fix 146: 当前活动窗体 (Screen.ActiveForm)

// P14.2.4: IIf / InputBox
BSTR vb6_IIfBSTR(int32_t cond, BSTR truepart, BSTR falsepart);
int32_t vb6_IIfLong(int32_t cond, int32_t truepart, int32_t falsepart);
double vb6_IIfDouble(int32_t cond, double truepart, double falsepart);
vb6_VARIANT vb6_IIfVariant(int32_t cond, vb6_VARIANT truepart, vb6_VARIANT falsepart);
BSTR vb6_InputBox(BSTR prompt, BSTR title, BSTR defaultstr, int32_t xpos, int32_t ypos, BSTR helpfile, int32_t context);

// 类型转换 (补充)
int16_t vb6_CBool(double v);
uint8_t vb6_CByte(double v);
// 溢出检查收窄 (VB6 Error 6): 值越界时 vb6_RaiseError(6, "Overflow"),
// 可被 On Error 捕获; 范围内原样窄化。ai/009 §5.10 P3。
uint8_t vb6_ChkByte(int32_t v);
int16_t vb6_ChkInt(int32_t v);
int32_t vb6_ChkLong(int64_t v);
// 账 #248: 浮点交给整数目标时**先取整**这一件事只有一个出口 (CLng/CInt 与隐式赋值同源)。
// C 的参数转换是截断，发码把 `vb6_ChkLong(<double>)` 直接递进去就丢了 VB6 的取整。
int64_t vb6_FltToLng(double x);
float vb6_CSng(double v);
double vb6_CDate(vb6_VARIANT v);
// b988: VBA type library (msvbvm60 TYPELIB resource #1) members.
vb6_VARIANT vb6_CVDate(vb6_VARIANT v);
int32_t vb6_IMEStatus(void);
int32_t vb6_MacID(BSTR constant);
BSTR vb6_MacScript(BSTR script);
// VBA.Calendar global property (vbCalGreg=0 default, vbCalHijri=1).
extern int32_t vb6_VBA_Calendar;
BSTR vb6_Hex(int32_t n);
BSTR vb6_Oct(int32_t n);
// §11.210 (第二百二十七刀): 答案宽度跟载体档走 —— Byte 8 位、Integer/Boolean 16 位、
// 其余 32 位（真机 .temp/k225p/P308：Hex(CByte(255))="FF"、Hex(CInt(-1))="FFFF"、
// Hex(CLng(-1))="FFFFFFFF"；正值不补零，所以宽度只体现在负值的二补码上）。
// 发码侧按**静态档**选名字；变体位按 VT 选（宽度表只在 vb6rtl_conv.c 一处）。
BSTR vb6_HexInt(int32_t n);
BSTR vb6_HexByte(int32_t n);
BSTR vb6_OctInt(int32_t n);
BSTR vb6_OctByte(int32_t n);
// §11.220 (第二百三十七刀): 阶梯的**第四阶** —— 64 位载体 (LongLong / ULongLong)。
// VB6 没有 LongLong，所以这一阶没有真机读数，判据用 twinBASIC（用户 2026-11-28 指定）：
//   Hex(CLngLng(-1)) = "FFFFFFFFFFFFFFFF" (16 位) / Oct = 22 位；
//   正值仍不补零 (2^32 → "100000000")，负值掩到 64 位 (2^32 的相反数 → "FFFFFFFF00000000")。
// 与前三阶同一条递推：位数 = 载体的存储宽度（Byte 2 / Integer 4 / Long 8 / LongLong 16）。
BSTR vb6_HexLng64(int64_t n);
BSTR vb6_OctLng64(int64_t n);
// §11.221 (第二百三十八刀): 阶梯的**第五阶** —— 指针宽载体 (LongPtr)。
// 判断源也是 twinBASIC（VB6 没有 LongPtr），且两边各自出读数 (.temp/k229p/tbptr, 0.15.1047):
//   win64 (LenB=8): Hex(LongPtr(-1)) = "FFFFFFFFFFFFFFFF" (16) / Oct 22 位
//   win32 (LenB=4): Hex(LongPtr(-1)) = "FFFFFFFF" (8) / Oct 11 位
// 仍同一条递推：位数 = 载体的存储宽度，而 LongPtr 的宽度就是 intptr_t 的宽度 ——
// 所以这一阶不新开格式，只按指针宽把前两阶接起来（宽度主人仍只有一处）。
BSTR vb6_HexLngPtr(intptr_t n);
BSTR vb6_OctLngPtr(intptr_t n);
// 整只变体槽那一形（发码里 `Hex(v)` 在**字符串上下文**落成
// `vb6_Hex(vb6_VariantToLong(v))`，宽度信息在槽的 vt 上）：这两枚只读一次槽。
BSTR vb6_HexW(int32_t n, int32_t vartype);
BSTR vb6_OctW(int32_t n, int32_t vartype);
BSTR vb6_HexSlot(vb6_VARIANT v);
BSTR vb6_OctSlot(vb6_VARIANT v);
// §11.212 (第二百二十九刀): 整枚数组进数值实参位的表达式位出口 （raise 13，交回 0）。
double vb6_ArrayArgMismatch(void);

// C30-11 第六十四刀: Int/Fix/Hex/Oct 的「Null 进、Null 出」变体位。
// 读数 .temp/null/oracle_num.vbs：这四格真值都是 **Null**（不是 0，也不是 94）。
// ⚠ 位置只能放在 vb6_Int/vb6_Fix/vb6_Hex/vb6_Oct 四个原型**之后**；
// ⚠ 只用 inline 不行：check_conv_strict_parse 的 R2 是本数（header 里取 Double 的两条路
//   各自的出现数都钉死），把取数写进头会多出站点。
//   所以头里只留**原型**，身子在 vb6rtl_conv.c（与 vb6_AbsV 同文件）。
vb6_VARIANT vb6_IntV(vb6_VARIANT v);
vb6_VARIANT vb6_FixV(vb6_VARIANT v);
// §11.207 (第二百二十四刀): Int/Fix/Round 三枚共享的「按载体装回哪一档」。
// 声明在这里而不是留在 .c 里当 static：发码侧那张 variantPrefixes 表是从 RTL 定义派生的，
// 表里有的名字必须在伞头里看得见（check_emitted_declared 的 R1），否则「表说它是 VARIANT
// 出口、头里却查不到」—— 二者取一的话，只能是它真的成为一枚出口。
vb6_VARIANT vb6_VariantNumSameKind(vb6_VARIANT v, double d);
vb6_VARIANT vb6_HexV(vb6_VARIANT v);
vb6_VARIANT vb6_OctV(vb6_VARIANT v);

// P18-A: 兼容性填平 — 新增RTL函数
double vb6_CCur(double v);             // Fix 126: CCur 值语义 (4 位小数)
vb6_VARIANT vb6_CDec(vb6_VARIANT v);     // P20-07: CDec返回真实DECIMAL (vt=14)
long vb6_RGB(int32_t r, int32_t g, int32_t b);  // RGB: OLE color
long vb6_QBColor(int32_t n);        // QBColor: 16-color lookup
double vb6_FileDateTime(BSTR pathname); // FileDateTime: 文件修改时间→VB6 date serial
int32_t vb6_FileLen(BSTR pathname);    // FileLen: 文件大小(字节)
// <vbeclipse>: GetAttr/SetAttr 只有定义没有声明 (vb6rtl_misc.c:99/107) ⇒ 生成的 C 走
// 隐式 int 声明, 每个用到它们的工程都吃一条 cl C4013; 补上原型消除该族警告。
int32_t vb6_GetAttr(BSTR pathname);    // GetAttr: 文件属性 (GetFileAttributesW)
void    vb6_SetAttr(BSTR pathname, int32_t attributes); // SetAttr: 设置文件属性
void   vb6_SendKeys(BSTR keys, int32_t wait);    // SendKeys: 发送按键
void   vb6_AppActivate(BSTR title, int32_t wait); // AppActivate: 激活窗口(标题或数字PID)
void   vb6_AppActivateByPid(int32_t pid, int32_t wait); // AppActivate: 按进程ID激活窗口
int32_t vb6_MidSet(BSTR* target, int32_t start, int32_t len, int32_t hasLen, BSTR replacement); // Mid$ statement赋值（§11.230: 真机 P359 口径）
void   vb6_MidSetV(vb6_VARIANT* target, int32_t start, int32_t len, int32_t hasLen, BSTR replacement); // §11.230: Variant 目标（Null⇒94）

// P18-D: 兼容性填平 — 字符串/指针/格式化函数
int32_t vb6_AscW(BSTR s);           // AscW: Unicode code point
BSTR   vb6_ChrW(int32_t code);      // ChrW: Unicode character
int32_t vb6_AscB(BSTR s);           // AscB: first byte value
BSTR   vb6_ChrB(int32_t code);      // ChrB: single-byte string
double  vb6_Timer(void);            // Timer: seconds since midnight (fractional)
BSTR   vb6_StrConv(BSTR text, int32_t conversion, int32_t localeID); // StrConv
struct vb6_SafeArray1D; // forward declaration
// StrConv 字节数组语义 (twinbasic 兼容):
//   vb6_StringToByteArray    : String -> Byte()，复制 BSTR 原始 UTF-16LE 内存字节
//   vb6_StrConvToByteArray   : StrConv(s, 128/64) -> Byte()
//                               128 (vbFromUnicode): Unicode -> 系统 ANSI/GBK 字节
//                               64  (vbUnicode)    : 原始 BSTR 内存按 ANSI 解码后重建 UTF-16LE 字节
//   vb6_StrConvFromByteArray : 反向, Byte() -> BSTR (供 s = StrConv(ba, vbUnicode))
struct vb6_SafeArray1D* vb6_StringToByteArray(BSTR text);
struct vb6_SafeArray1D* vb6_StrConvToByteArray(BSTR text, int32_t conversion, int32_t localeID);
BSTR   vb6_StrConvFromByteArray(struct vb6_SafeArray1D* arr, int32_t conversion, int32_t localeID);
// b981: UDT 内联定长 Byte 数组 (C 字段是裸 uint8_t[N], 不是 SafeArray1D*)
// 的 StrConv(ba, vbUnicode/vbFromUnicode). 调用点传数组首址 + sizeof 字节数.
BSTR   vb6_StrConvFromFixedBytes(const uint8_t* data, int32_t byteCount, int32_t conversion, int32_t localeID);
// Fix 140: Byte() -> BSTR (UTF-16LE 字节直读) 与 Byte() 数据指针.
//   vb6_ByteArrayToString(arr): 把 arr->data 当作 UTF-16LE 宽字符串还原为 BSTR.
//     与 vb6_StringToByteArray 互逆 (原始内存字节, 非 ANSI 转码).
//   vb6_SafeArrayDataPtr(arr) : StrPtr(Byte()) 语义 — 返回 arr->data (非结构体指针).
BSTR   vb6_ByteArrayToString(struct vb6_SafeArray1D* arr);
void*  vb6_SafeArrayDataPtr(struct vb6_SafeArray1D* arr);
struct vb6_SafeArray1D* vb6_Filter(struct vb6_SafeArray1D* source, BSTR match, int32_t include, int32_t compare);
// StrPtr: BSTR 的数据地址。只有 NULL(vbNullString) 答 0; 零长但真实的 BSTR (`s = ""`) 答非 0
// —— VB6 里 `StrPtr(vbNullString)=0, StrPtr("")!=0` 是唯一区分"空串/null 串"的手段
// (BalloonTooltips: `SetWindowTheme hTT, StrPtr(sEmpty), StrPtr(sEmpty)` 靠它关视觉样式).
void*    vb6_StrPtr(BSTR s);
// 账 #305 §B180 (第六十九刀): StrPtr 收**整枚槽**那一档 —— vt 已是串时**借**槽里那枚 BSTR，
// 不再像 `vb6_StrPtr(vb6_VariantToString(v))` 那样每调用现造一枚没人回收的临时串。
// 发码侧由 arg_variant (撤回解包) 与 builtin_fixup (改 callee 名) 两站同归一处新问句决定，
// 只有「实参本身是槽」时才走这一枚 (理由与读数见 §B180 —— 无条件按位号答槽会打坏 1679 处)。
void*    vb6_StrPtrVar(vb6_VARIANT v);
uintptr_t vb6_ObjPtr(void* obj);       // ObjPtr: address of object
// 账 #305 第四百卅八刀 (独立专项 S2 / 设计 ai/C3_DISPATCHABLE_OBJPTR_ARCH.md §3.A, 路线 B):
//   「接口类型的 ObjPtr 被手写字节码当 VB6 组合 vtable 直调」这一窄人群的通道。**不改** vb6_ObjPtr /
//   UC 全零桩 / COM 裸接口表 —— 这三样照常。仅发码把 `ObjPtr(As <Itf>)` 站点改发下面这枚新入口。
//   - vb6_ObjPtrDispatchable: 入参是一枚 ivref 薄指针 vb6_ivref_<I>*。若它的 ->vt 已在启动期
//     经 vb6_RegisterVtbl6 登记过一张 VB6 组合布局表, 交回一枚**每 ivref 稳定**的 shadow 句柄:
//     其首字 = 该组合表 (使 shellcode `[obj]`→组合表、`[组合表+0x1C]`→槽 7 的 stdcall trampoline)。
//     未登记 (非 Implements 接口 / 任何旧用途) → **原样返回 ivref** (与 vb6_ObjPtr 同值, 零行为变化)。
//   - vb6_ShadowToIface: 子类身份往返 (PtrToObj / Fix 215) 的还原口 —— shadow → 原 ivref;
//     非 shadow → 原值 (恒等), 故未走本专项的既有代码一字不变。
//   - vb6_RegisterVtbl6: 由发码在每个 (类/窗体 × 接口) 的模块 init 里登记 裸 ivtbl → 组合表 映射。
uintptr_t vb6_ObjPtrDispatchable(void* ivref);
void*     vb6_ShadowToIface(void* p);
void      vb6_RegisterVtbl6(const void* ivtbl, void* vtbl6);
BSTR   vb6_LSet(BSTR str, int32_t length);  // LSet: left-justify
BSTR   vb6_RSet(BSTR str, int32_t length);  // RSet: right-justify
// 账 #118: 定长串赋值 (`Dim s As String * N: s = 值`) 的收口函数 —— LSet 同款
// (不足右侧补空格/超长截右), 顺带释放入参。给发码侧"值本身是自有临时串"那一侧用:
// 定长串赋值必须先 fit 成一只**新** BSTR 再 move 进目标, 裸 LSet 会把 RHS 临时串漏掉。
BSTR   vb6_LSetFree(BSTR str, int32_t length);
BSTR   vb6_WeekdayName(int32_t weekday, int32_t abbreviate, int32_t firstDayOfWeek);
BSTR   vb6_MonthName(int32_t month, int32_t abbreviate);
BSTR   vb6_FormatCurrency(double value, int32_t numDigits, int32_t incLeading, int32_t useParens, int32_t groupDigits);
BSTR   vb6_FormatNumber(double value, int32_t numDigits, int32_t incLeading, int32_t useParens, int32_t groupDigits);
BSTR   vb6_FormatPercent(double value, int32_t numDigits, int32_t incLeading, int32_t useParens, int32_t groupDigits);
// 账 #305 §11.170/§11.171: 三家 Format*Number/Percent/Currency 与 `Format` 的数值格式串**共用**这一枚
// 十进制定型出口 (15 位有效数字的十进制文本 → 半值远离零进位)。不得再散回 `%.*f` / `round()`。
void   vb6_fmtFixedText(double v, int digits, wchar_t* out, int cap);

// P18-E: 兼容性填平 — 金融函数+文件锁定+Partition
double vb6_SLN(double cost, double salvage, double life);
double vb6_SYD(double cost, double salvage, double life, double period);
double vb6_DDB(double cost, double salvage, double life, double period, double factor);
double vb6_FV(double rate, double nper, double pmt, double pv, int32_t type);
double vb6_PV(double rate, double nper, double pmt, double fv, int32_t type);
double vb6_Pmt(double rate, double nper, double pv, double fv, int32_t type);
double vb6_IPmt(double rate, double per, double nper, double pv, double fv, int32_t type);
double vb6_PPmt(double rate, double per, double nper, double pv, double fv, int32_t type);
double vb6_RATE(double nper, double pmt, double pv, double fv, int32_t type, double guess);
double vb6_NPV(double rate, struct vb6_SafeArray1D* values);
void   vb6_Lock(int32_t filenum, int64_t start, int64_t end);
void   vb6_Unlock(int32_t filenum, int64_t start, int64_t end);
void   vb6_Reset(void);
BSTR   vb6_Partition(int64_t number, int64_t start, int64_t stop, int64_t interval);

// ============================================================
// Fix 158q: CStrLong/CLng/CDbl/CInt/CCur 的 Variant·BSTR 实参分派
// ============================================================
// 生成代码里会出现 vb6_CStrLong(<vb6_VARIANT>) (With 后端 COM 属性
// vb6_VariantFromComResult(vb6_ComGetProp(...)) 被当 Long 转 BSTR → C2440
// "无法从 vb6_VARIANT 转换到 int32_t"), 以及 vb6_CLng/vb6_CDbl/vb6_CInt/
// vb6_CCur 收 vb6_VARIANT 或 BSTR 实参 (UDT 单元格 .Text → C2440 BSTR→double).
// 用 _Generic (MSVC 2019 16.8+, /std:c11) 在**调用点**分派:
//   vb6_VARIANT → 既有 vb6_*V 解包版; BSTR → 新增 vb6_*BSTR 解析版; 其余原样.
// 位置必须在上面所有 vb6_CInt/CLng/CDbl/CCur 声明**之后**: 宏一旦定义, 其后
// 出现同名声明/定义都会被改写 (头内 79~81 行的 CIntV/CLngV 内联体因此已在
// 宏之前解析, 走的是真函数, 不会自我展开). 各 .c 的定义处用 #undef 自行关闭
// (vb6rtl_conv.c / vb6rtl_misc.c), 同 vb6_LenB (Fix 048) 的既有先例.
int32_t vb6_CLngBSTR(BSTR s);
double vb6_CDblBSTR(BSTR s);
int16_t vb6_CIntBSTR(BSTR s);
double vb6_CCurBSTR(BSTR s);
// ComCtlsDemo: 后期绑定 COM 的 **Date** 属性 (DTPicker / MonthView 的 .MinDate/.MaxDate)
// 在「写进 Text (BSTR)」语境下被 codegen 读成 vb6_ComGetStringProp (BSTR) 再套
// vb6_CStrDate, 而本函数原签名只收 double → C2440 "无法从 wchar_t* 转换为 double"
// (PPDTPickerGeneral.c 208/209、PPMonthViewGeneral.c 207/208)。
// 与上面 vb6_CStrDbl 的 BSTR 档同款: 补一个 BSTR 入口, 由 _Generic 按实参 C 类型分派。
// BSTR 是日期串, 故这里走 VarDateFromStr 解析 (同 vb6_DateValue 那条口径),
// 而不是 vb6_CStrDblFromBSTR 的 vb6_Val —— 后者是数值解析, 对日期串答 0。
BSTR vb6_CStrDateFromBSTR(BSTR s);
// ai/032: 新增四档转换函数的 BSTR 入口 —— 同 Fix 158r 的 CLngBSTR.
// 账 #416: 这一族的解析口径归 vb6_NumVal 那一位主人 (十进制 / "&H"&O" 前缀 / 区域分隔符
// 都由它答, 解析不出报 13); cgen 那侧的表达式实参走同一枚函数, 两条路不再各写一份。
uint64_t vb6_CULngLngBSTR(BSTR s);
uint32_t vb6_CULngBSTR(BSTR s);
uint16_t vb6_CUIntBSTR(BSTR s);
int8_t   vb6_CSByteBSTR(BSTR s);
intptr_t vb6_CLngPtrBSTR(BSTR s);   // twinBASIC 形 CLngPtr 的字符串入口 (同族口径)
// CLngLng (阶梯里有符号 64 位那一档) 的字符串入口 —— 与上面四档同口径, 走 vb6_Val。
int64_t  vb6_CLngLngBSTR(BSTR s);
// ai/032: CStrULong/CStrULongLong 的 Variant 解包入口 (与 Fix 158q 同款)
BSTR vb6_CStrULongFromVariant(vb6_VARIANT x);
BSTR vb6_CStrULongLongFromVariant(vb6_VARIANT x);
static inline double vb6_CCurV(vb6_VARIANT v) { return vb6_CCur(vb6_VariantConvNum(v)); }
// Fix 160w: CLng(指针) 分派目标 — 截断为 int32_t (VB6 Long = 地址低半).
// (更名 vb6_CLngFromPtr: 原 vb6_CLngPtr 这个名字让给下方 CLngPtr 转换函数 ——
//  与 VB 内置同名; 旧名只在本头两处出现, 一处定义一处 _Generic。)
static inline int32_t vb6_CLngFromPtr(void* p) { return (int32_t)(intptr_t)p; }
#ifndef __cplusplus
#define vb6_CStrLong(x) _Generic((x), \
    vb6_VARIANT: vb6_CStrLongFromVariant, \
    default: vb6_CStrLong)((x))
// vbeclipse: CStrDbl 补 BSTR/Variant 分派 (默认分支不变, 老调用点行为一致).
// 背景: 后期绑定 COM 数值属性在拼接语境下被 codegen 读成 vb6_ComGetStringProp
// (BSTR), 而 vb6_CStrDbl 原签名只收 double → C2440 (ucPerspective.c 3333/3384/
// 3453/3504).
#define vb6_CStrDbl(x) _Generic((x), \
    BSTR: vb6_CStrDblFromBSTR, \
    vb6_VARIANT: vb6_CStrDblFromVariant, \
    default: vb6_CStrDbl)((x))
// 账 #305 §11.296: CStrCur 与 CStrDbl 同款分派 —— Currency 档的属性读在拼接语境下同样会
// 交回 BSTR / VARIANT; 换出口时不许比 Double 那一支更窄, 否则原本编得过的形状会 C2440。
#define vb6_CStrCur(x) _Generic((x), \
    BSTR: vb6_CStrCurFromBSTR, \
    vb6_VARIANT: vb6_CStrCurFromVariant, \
    default: vb6_CStrCur)((x))
// ComCtlsDemo: CStrDate 补 BSTR 分派 (默认分支不变, 既有 double 调用点行为一字不改).
// 背景同 vb6_CStrDbl: 后期绑定 COM 的 Date 属性在 BSTR 语境下被读成
// vb6_ComGetStringProp (BSTR) 再套 vb6_CStrDate → C2440. 这一档此前是
// CStr 家族里唯一没有 BSTR 入口的 (Long/Byte 因只有 warning 而漏过).
#define vb6_CStrDate(x) _Generic((x), \
    BSTR: vb6_CStrDateFromBSTR, \
    default: vb6_CStrDate)((x))
#define vb6_CLng(x) _Generic((x), \
    vb6_VARIANT: vb6_CLngV, \
    BSTR: vb6_CLngBSTR, \
    void*: vb6_CLngFromPtr, \
    default: vb6_CLng)((x))
#define vb6_CDbl(x) _Generic((x), \
    vb6_VARIANT: vb6_CDblV, \
    BSTR: vb6_CDblBSTR, \
    default: vb6_CDbl)((x))
#define vb6_CInt(x) _Generic((x), \
    vb6_VARIANT: vb6_CIntV, \
    BSTR: vb6_CIntBSTR, \
    default: vb6_CInt)((x))
#define vb6_CCur(x) _Generic((x), \
    vb6_VARIANT: vb6_CCurV, \
    BSTR: vb6_CCurBSTR, \
    default: vb6_CCur)((x))
// ai/032: CStrULong/CStrULongLong 与四档新转换函数的 Variant·BSTR 分派。
// 与上面 vb6_CLng 一族同款: 宏只改**调用点**, 各 .c 的定义处自带 #undef。
#define vb6_CStrULong(x) _Generic((x), \
    vb6_VARIANT: vb6_CStrULongFromVariant, \
    default: vb6_CStrULong)((x))
#define vb6_CStrULongLong(x) _Generic((x), \
    vb6_VARIANT: vb6_CStrULongLongFromVariant, \
    default: vb6_CStrULongLong)((x))
#define vb6_CSByte(x) _Generic((x), \
    vb6_VARIANT: vb6_CSByteV, \
    BSTR: vb6_CSByteBSTR, \
    default: vb6_CSByte)((x))
#define vb6_CUInt(x) _Generic((x), \
    vb6_VARIANT: vb6_CUIntV, \
    BSTR: vb6_CUIntBSTR, \
    default: vb6_CUInt)((x))
#define vb6_CULng(x) _Generic((x), \
    vb6_VARIANT: vb6_CULngV, \
    BSTR: vb6_CULngBSTR, \
    default: vb6_CULng)((x))
#define vb6_CULngLng(x) _Generic((x), \
    vb6_VARIANT: vb6_CULngLngV, \
    BSTR: vb6_CULngLngBSTR, \
    default: vb6_CULngLng)((x))
#define vb6_CLngLng(x) _Generic((x), \
    vb6_VARIANT: vb6_CLngLngV, \
    BSTR: vb6_CLngLngBSTR, \
    default: vb6_CLngLng)((x))
// twinBASIC 形 CLngPtr: 三档分派 + void* 档 (指针值精确转, 见 vb6_CLngPtrFromPtr)。
// 返回 intptr_t, 宽度随目标架构 (x86 4 / x64 8)。
#define vb6_CLngPtr(x) _Generic((x), \
    vb6_VARIANT: vb6_CLngPtrV, \
    BSTR: vb6_CLngPtrBSTR, \
    void*: vb6_CLngPtrFromPtr, \
    default: vb6_CLngPtr)((x))
#endif

// Fix 158s: vb6_InStr 的 needle 实参是 vb6_VARIANT 时 (For 循环里对每个 Buffer 判
// 定包含关系, Value 形参是 Variant) → 生成代码裸发 vb6_InStr(1, Buffer, Value),
// VBFlexGrid.c 一系 C2440 "无法从 vb6_VARIANT 转换到 BSTR"。同款 _Generic 分派:
// Variant → vb6_InStrVar (先 vb6_VariantToString 解包), 其余原样。两侧返回类型同为
// int32_t, 分派自洽。宏在自身展开期间被禁用 (与 vb6_CLng 同技巧), 故 default: 指向
// 真函数, 无递归; vb6rtl_string.c 的定义处自带 #undef。
int32_t vb6_InStrVar(int32_t start, BSTR haystack, vb6_VARIANT needle);
#ifndef __cplusplus
#define vb6_InStr(start, haystack, needle) _Generic((needle), \
    vb6_VARIANT: vb6_InStrVar, \
    default: vb6_InStr)((start), (haystack), (needle))
#endif

// <vbeclipse>: 4 参形的同款分派 (Fix 158s 的机制, 只是多一个 compare 实参) ——
// InStr 的"字符串优先三参形"与四参形都发到这里, needle 是 Variant 时先解包。
#ifndef __cplusplus
#define vb6_InStrC(start, haystack, needle, compare) _Generic((needle), \
    vb6_VARIANT: vb6_InStrVarC, \
    default: vb6_InStrC)((start), (haystack), (needle), (compare))
#endif

// b998: Zoom raster layer (get_Type split; bitmap/icon master DIB + resampled
// cache; 150ms interactive refinement; metafile/printer DC stay on Render).
void vb6_ZoomInvalidate(void* hwnd);
void vb6_ZoomRefine(void* hwnd);
int  vb6_ZoomRenderPicture(void* hwnd, void* dc, void* pic, int dstX, int dstY,
                           int dstW, int dstH, int srcX, int srcY, int srcW, int srcH,
                           int useScroll);
void   vb6_ZoomSetScroll(void* hwnd, int32_t x, int32_t y);
int32_t vb6_ZoomQuality(void* hwnd);
int32_t vb6_ZoomMasterWidth(void* hwnd);
int32_t vb6_ZoomMasterHeight(void* hwnd);
int32_t vb6_ZoomMasterBpp(void* hwnd);
int32_t vb6_ZoomCacheWidth(void* hwnd);
int32_t vb6_ZoomCacheHeight(void* hwnd);
#ifdef __cplusplus
}
#endif
