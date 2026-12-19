#pragma once
// vb6rtl_base.h - VB6 运行时公共基础头：标准库 / 平台 include
// 由 vb6rtl.h 伞头按固定顺序 include，不要单独使用

#include <stdint.h>
#include <stddef.h>
#include <wchar.h>
#include <stdlib.h>
#include <string.h>
#include <setjmp.h>
#include <stdio.h>
#include <math.h>
#include <limits.h>

#ifdef _WIN32
#include <windows.h>
#include <oleauto.h>
#endif

// ============================================================
// 账 #305 §11.159 (第一百七十六刀): double → Currency 的 4 位定点缩放**只有这一位主人**。
//
// VB6 的 Currency 是定点 4 位 (VT_CY = 值×10000), C3 用 double 承载**值**。把一个
// double 换回 4 位小数时，四种写法曾经各写一遍，且都是「先乘 10000 再取整」——
// 乘积本身先被舎进 double，于是**两次舍入**：探针 `.temp/k176/p1` 在真 VB6 里量到
// `3.00005` 存成 3.0000，而 `round(3.00005 * 10000.0)` 得 30001 (乘积恰好变成 30000.5)。
// 同一个偏差在 2.00005 / -3.00005 / 2.00025 / 4.00005 上各出现一次，
// 而 `0.00005` (真值本来就在半分之上) 两边都是 1 —— 这是「舍了乘积」而不是「取整方向变了一半」的铁证。
//
// 改法: 把整数部分与小数部分**拆开**缩放。
//   ip = trunc(v),  fp = v - ip                 (fp 精确: 同量级相减)
//   ip * 10000                                  (整数×10000, 见 §11.296 订正 ①: 走 int64)
//   半到偶(fp * 10000.0)                        (只看 |x|<10000 的小量, 一次舍入; 订正 ②)
// 二者相加仍精确，于是 .5 的判定对着**原值**而不是乘积。
//
// 账 #305 §11.296 (第四百五十九刀) 订正上面注里的两处 (真机 VB6Mini 6.00.9782, 探针
// .temp/cur_real 的 I 段; 旧注写「ip * 10000.0 在值域内 < 2^53 精确」「真半分永不发生」):
//   ① 要精确的是**乘积** < 2^53, 即 ip < 2^53/10000 ≈ 9.007e11。超过后 double 把乘积舍到
//      256 / 1024 的倍数: 123456789012345.671875 的定标整数偏 **+49** (打 .6768, 真机变量
//      读数 .6719), 922337203685477 偏 **-336** (打 …476.9664, 真机 922337203685477)。
//      整数部改走 int64 乘法: |ip| ≤ 922337203685477 ⇒ 乘积 < 2^63, 不溢出。
//   ② 真「半分」会发生: (2m+1) 是 625 的倍数时 (2m+1)/20000 是有限二进制小数 ——
//      1.03125 = 1 + 1/32 ⇒ 小数部 × 10000 恰是 312.5。真机读数是**半到偶**:
//      1.03125 → 1.0312、1.09375 → 1.0938、-1.03125 → -1.0312、-123456789012345.6 → -123456789012345.5938。
//      旧写法 round() 远离零 (1.03125 → 1.0313)。半到偶的主人是 vb6_RoundHalfEven (§11.206),
//      这里只问它, 不另写一份。
//   ③ 但乘积先被 double 舍成 k+0.5 的**假平局**必须按真积判方向: 0.00025 的 double 略大于真值,
//      `fp * 10000.0` 在 double 里恰好是 2.5, 真机给 0.0003 (远离零); 0.00005 → 0.0001;
//      -0.00025 → -0.0003; 而 0.00015 (double 略小于真值) → 0.0001 (向零)。乘积落在 k+0.5 时
//      用 fma 取「真积 − r」的精确差: 非零 ⇒ 偏大远离零 / 偏小向零; 为零 ⇒ 真平局, 交给 ②。
double vb6_RoundHalfEven(double x);   /* 主人在 vb6rtl_conv.c; 伞头里 base.h 先于 builtin.h */

static inline int64_t vb6_CurrencyScale(double v) {
    if (!isfinite(v)) return 0;
    const double ip = trunc(v);
    const double fp = v - ip;
    double r = fp * 10000.0;                    /* |r| < 10000 */
    const double mag = fabs(r);
    if (mag - floor(mag) == 0.5) {
        /* r 恰是 k + 0.5 (见订正 ③) */
        const double err = fma(fp, 10000.0, -r);
        if (err != 0.0) {
            const int above = (err > 0.0) == (fp > 0.0);
            r = above ? (r + (fp > 0.0 ? 0.5 : -0.5))     /* → k+1, 远离零 */
                      : (r - (fp > 0.0 ? 0.5 : -0.5));    /* → k,   向零 */
        }
    }
    const int64_t fr = (int64_t)vb6_RoundHalfEven(r);   /* |fr| <= 10000 */
    // 账 #305 §11.165 (第一百八十二刀): 越过 INT64 边界时**不许**落到 (int64_t) ——
    // C 里那是未定义行为，MSVC 实测回绕成 -9223372036854775808，于是
    // `c = CCur("922337203685477.5808")` 静默得到负的上限、Err 还是 0。
    // 饱和到边界（不再有 UB）；Err 6 由 vb6_CCur 那一站报（见 vb6rtl_misc.c）。
    if (!(ip >= -9.3e18 && ip <= 9.3e18)) return (ip > 0.0) ? INT64_MAX : INT64_MIN;
    const int64_t ipI = (int64_t)ip;
    if (ipI > 922337203685477LL) return INT64_MAX;
    if (ipI < -922337203685477LL) return INT64_MIN;
    const int64_t base = ipI * 10000;          /* |base| <= 9223372036854770000 < 2^63 */
    if (fr > 0 && base > INT64_MAX - fr) return INT64_MAX;
    if (fr < 0 && base < INT64_MIN - fr) return INT64_MIN;
    return base + fr;
}

// 账 #305 §11.296: 定标整数 → double 承载的回换**只有这一位主人**。
// `(double)scaled / 10000.0` 在 scaled ≥ 2^53 (值 ≥ 9.007e11) 时那一步强转先把定标整数舍成
// 偶数, 第 4 位小数就没了: 1000000000000.0001 → 1000000000000 (真机 I02/I41 读数是 .0001)。
// 拆成「整数部 + 小数部/10000」再加: 1e12 + 0.0001 落到最近的 double (…000122),
// 再经 vb6_CurrencyScale 回去仍是 1 个单位。
static inline double vb6_CurrencyUnscale(int64_t scaled) {
    const int64_t q = scaled / 10000;
    const int64_t r = scaled % 10000;
    return (double)q + (double)r / 10000.0;
}

// §11.165 (第一百八十二刀): Currency 值域 **±922337203685477.5807** 的唯一一道闸门。
// 只做判定（纯谓词），三个出口共用：vb6_CCur 报 Err 6，Variant 装箱 / COM 打包靠
// vb6_CurrencyScale 的饱和（它们那两处不报错，历史上也不报）。
// 注意: double 里 922337203685477.5807 与 .5808 是**同一个数** (922337203685477.6，
// 2^63/10000)，所以真机 P188 的 O1 (正好上限，Err 0) 与 O2 (超一位，Err 6) 在 C3
// 的 double 承载下无法区分 —— 本闸门取 .5 作界，两格都报 Err 6；这是承载模型的
// 固有差，已列在册 §11.165。要逐一还原，Currency 得改成 int64 承载（另一刀）。
static inline int vb6_CurrencyOverflows(double v) {
    return isfinite(v) && fabs(v) > 922337203685477.5;
}
