Attribute VB_Name = "B460Main"
Option Explicit

' B460: 数值出字的口径 (账 #305 第四百六十刀): Debug.Print 的 Double / Single 档, 以及定点与
' 指数的分界。真机: VB6Mini 6.00.9782, 探针 .temp/cur_real 的 D / H / J 段与 .temp/numprobe
' 的 A / B / C / D / E / F 段; 读数全文见 ai/C3_DISPATCHABLE_OBJPTR_ARCH.md §13.10。
' 除 L 组外, 下面每一行的期望值都是真机读数。
'
' 一. Debug.Print 站 (D / CD / S 组)。改前 (dev 53b5d114) vb6_DebugWriteDouble 是 swprintf "%g"
'   —— 6 位有效数字 + 小写 e, 与 CStr / Print # 两路各说各话:
'     D02 2 / 3        打 0.666667   (真机 0.666666666666667)
'     D04 1E+15        打 1e+15      (真机 1E+15)
'     H29 100000.5     打 100000     (真机 100000.5)
'     H01 CSng(2) / 3  打 0.666667   (真机 0.6666667, Single 档恒 7 位)
'     D24 1! / 3!      打 0.333333   (真机 0.3333333)
'   改后: Double 片段走 CStr 的同一条主人 (恒 15 位有效数字再剥尾零, 大写 E); Single 档在
'   Debug.Print 站单独一格走 vb6_DebugWriteSingle (恒 7 位)。实参按 double 传, 出字处不做
'   二进制舍入 (先 (float) 截一次再收 7 位是两次舍入, 偶发翻第 7 位)。
'   H08/H09/H16/H17/H20/H22: Currency 参与但 VB6 结果类型是 Double 的几形, 必须落 Double 档
'   (定点 15 位), 不能被 Currency 档 (4 位小数) 接走。
'
' 二. 定点 / 指数的分界 (R / K / N / P 组)。真机规则: 设 P = 有效位数 (Double 15 / Single 7),
'   把值舍到 P 位有效数字并去尾零, 记 nsig = 剩下的有效数字位数, decpt = exp10 + 1:
'     定点 <=> decpt <= P 且 nsig - decpt <= P (小数点后需要 <= P 位); 否则指数。
'   改前两份实现都按「指数区间」判 (CStr 一路: Double [-15, 14] / Single 只有 >= 1E+07 才指数;
'   Print # 一路: 自带最短往返搜索, 指数分支用 %g, 定点支不剥尾零), 对「数值小 + 有效数字多」
'   判错 (左边是 Debug.Print 的改前读数, 右边是 CStr 的):
'     R02 0.0001234567890123        打 0.000123457 / 打定点   (真机 1.234567890123E-04)
'     R08 0.0123456789012345        打 0.0123457   / 打定点   (真机 1.23456789012345E-02)
'     R10 1.5E-15                   打 1.5e-15     / 16 位小数 (真机 1.5E-15)
'     R30 CStr(1E-20!)              打 21 位小数             (真机 1E-20)
'     P13 Print # 0.0001!           打 0.00010               (真机 0.0001; 那一路的定点支不剥尾零)
'   改后 CStr / Str / Format / Debug.Print / Print # / Write # 都走 vb6_NumToTextA 一个主人,
'   同一个值四条路读数相同 (K / N / P 组与 R 组是同一批值)。
'
' 三. Str 的 64 位整数档 (L 组)。VB6 没有 LongLong, 这一组没有真机读数, 钉的是本仓自己的 64 位
'   整数语义 (全位 + 非负数前一个空格, 与变体位 vb6_StrV 的 VT_I8 一格同文)。改前 LongLong /
'   ULongLong 档落到 vb6_Str(int32_t) 被截成 32 位: L04 打 "-1530494977"。

Sub Main()
    Dim d As Double
    Dim sg As Single
    Dim c As Currency
    Dim q As LongLong
    Dim u As ULongLong
    Dim ln As String
    Dim f As Integer
    c = 123.4567@
    d = 123.4567
    ' ---- D. Double 字面量 / 表达式 / 变量: 恒 15 位有效数字再剥尾零 ----
    Debug.Print "D01="; 123.4567              ' 123.4567
    Debug.Print "D02="; 2 / 3              ' 0.666666666666667
    Debug.Print "D03="; 1 / 3              ' 0.333333333333333
    Debug.Print "D04="; 1E+15              ' 1E+15
    Debug.Print "D05="; 1E+14              ' 100000000000000
    Debug.Print "D06="; 1E-5              ' 0.00001
    Debug.Print "D07="; 1E-6              ' 0.000001
    Debug.Print "D08="; 0.5              ' 0.5
    Debug.Print "D09="; 100#              ' 100
    Debug.Print "D10="; 1E+20              ' 1E+20
    Debug.Print "D11="; -2 / 3              ' -0.666666666666667
    Debug.Print "D12="; Sqr(2)              ' 1.4142135623731
    Debug.Print "D13="; 3.14159265358979              ' 3.14159265358979
    Debug.Print "D14="; 123456789012345.678              ' 123456789012346
    Debug.Print "D15="; 1E-4              ' 0.0001
    Debug.Print "D16="; 1E-7              ' 0.0000001
    Debug.Print "D17="; 1234567.5              ' 1234567.5
    Debug.Print "D18="; 1234567890123456#              ' 1.23456789012346E+15
    Debug.Print "D19="; 0.1 + 0.2              ' 0.3
    Debug.Print "D20="; 1E-15              ' 0.000000000000001
    Debug.Print "D21="; 1E-16              ' 1E-16
    Debug.Print "D22="; 999999999999999#              ' 999999999999999
    Debug.Print "D23="; 0.000123456789012345              ' 1.23456789012345E-04
    Debug.Print "D26="; d              ' 123.4567
    Debug.Print "D27="; 2 / 3 + 1E-6              ' 0.666667666666667
    Debug.Print "J35="; d / 3              ' 41.1522333333333
    Debug.Print "J36="; d * 1.5              ' 185.18505
    Debug.Print "J37="; d + 0.00003              ' 123.45673
    Debug.Print "J38="; Sqr(3)              ' 1.73205080756888
    Debug.Print "J39="; Atn(1) * 4              ' 3.14159265358979
    Debug.Print "J40="; Exp(1)              ' 2.71828182845905
    Debug.Print "J41="; Log(10)              ' 2.30258509299405
    Debug.Print "J42="; Sin(1)              ' 0.841470984807897
    Debug.Print "J43="; 100000000000000#              ' 100000000000000
    Debug.Print "J44="; 999999999999999.9#              ' 1E+15
    Debug.Print "J45="; 0.1              ' 0.1
    Debug.Print "J46="; 1.1 * 3              ' 3.3
    Debug.Print "J47="; 2.675 * 100              ' 267.5
    Debug.Print "J48="; 1E+100              ' 1E+100
    Debug.Print "J49="; 1E-100              ' 1E-100
    Debug.Print "J50="; -1E-15              ' -0.000000000000001
    Debug.Print "H04="; CDbl(2) / 3              ' 0.666666666666667
    Debug.Print "H24="; 1000000#              ' 1000000
    Debug.Print "H25="; 10000000#              ' 10000000
    Debug.Print "H26="; 1234567.89              ' 1234567.89
    Debug.Print "H27="; 0.123456789              ' 0.123456789
    Debug.Print "H28="; 123456789012#              ' 123456789012
    Debug.Print "H29="; 100000.5              ' 100000.5
    Debug.Print "H30="; -0.0001234567              ' -0.0001234567

    ' ---- Currency 参与但结果是 Double 的几形 ----
    Debug.Print "H08="; c / 3              ' 41.1522333333333
    Debug.Print "H09="; c * 0.5              ' 61.72835
    Debug.Print "H16="; Int(-c)              ' -124
    Debug.Print "H17="; Fix(-c)              ' -123
    Debug.Print "H20="; c ^ 0.5              ' 11.1111070555548
    Debug.Print "H22="; 1@ / 3              ' 0.333333333333333

    ' ---- S. Single 档: 恒 7 位有效数字 ----
    Debug.Print "H01="; CSng(2) / 3              ' 0.6666667
    Debug.Print "H02="; CSng(0.1) + CSng(0.2)              ' 0.3
    Debug.Print "H03="; CSng(21.1)              ' 21.1
    Debug.Print "D24="; 1! / 3!              ' 0.3333333
    Debug.Print "D25="; 1.5!              ' 1.5
    sg = 1! / 3!
    Debug.Print "J02="; sg              ' 0.3333333
    sg = 0.1
    Debug.Print "J04="; sg              ' 0.1
    sg = 21.1
    Debug.Print "J06="; sg              ' 21.1
    Debug.Print "J07="; sg * 2              ' 42.2
    Debug.Print "J08="; sg + 1              ' 22.1
    Debug.Print "J09="; sg / 3              ' 7.033333
    Debug.Print "J10="; -sg              ' -21.1
    sg = 100000
    Debug.Print "J12="; sg              ' 100000
    sg = 10000000
    Debug.Print "J14="; sg              ' 1E+07
    sg = 0.000001
    Debug.Print "J16="; sg              ' 0.000001
    sg = 1234567.5
    Debug.Print "J18="; sg              ' 1234568
    Debug.Print "J19="; CSng(1234567.5)              ' 1234568
    Debug.Print "J20="; CSng(10000000)              ' 1E+07
    Debug.Print "J21="; CSng(0.000001)              ' 0.000001
    Debug.Print "J22="; CSng(1E+20)              ' 1E+20
    Debug.Print "J23="; CSng(-2) / 3              ' -0.6666667
    Debug.Print "J24="; CDbl(sg)              ' 1234567.5
    d = sg
    Debug.Print "J26="; d              ' 1234567.5
    Debug.Print "J27="; CSng(2) / 3!              ' 0.6666667
    Debug.Print "J28="; 1.5! + 2.25!              ' 3.75
    Debug.Print "J29="; Abs(-1.5!)              ' 1.5
    Debug.Print "J30="; Sqr(2!)              ' 1.4142135623731
    Debug.Print "J31="; Int(2.5!)              ' 2
    Debug.Print "J32="; CSng(0.1) * 3              ' 0.3
    Debug.Print "J33="; sg * sg              ' 1.524157E+12

    ' ---- R. 定点 / 指数的分界 (Debug.Print): 小数位 <= P 且整数位 <= P 才定点 ----
    '      Double: R01/R02、R03/R04、R05/R06、R07/R08 各差一位有效数字; Single: R21/R22 ...
    Debug.Print "R01="; 0.000123456789012              ' 0.000123456789012
    Debug.Print "R02="; 0.0001234567890123              ' 1.234567890123E-04
    Debug.Print "R03="; 0.000012345678901              ' 0.000012345678901
    Debug.Print "R04="; 0.0000123456789012              ' 1.23456789012E-05
    Debug.Print "R05="; 0.00000123456789              ' 0.00000123456789
    Debug.Print "R06="; 0.0000012345678901              ' 1.2345678901E-06
    Debug.Print "R07="; 0.123456789012345              ' 0.123456789012345
    Debug.Print "R08="; 0.0123456789012345              ' 1.23456789012345E-02
    Debug.Print "R09="; 0.00123456789012345              ' 1.23456789012345E-03
    Debug.Print "R10="; 1.5E-15              ' 1.5E-15
    Debug.Print "R11="; 0.999999999999999              ' 0.999999999999999
    Debug.Print "R12="; 1234567890.12345              ' 1234567890.12345
    Debug.Print "R13="; -0.000123456789012345              ' -1.23456789012345E-04
    Debug.Print "R21="; 0.0001234!              ' 0.0001234
    Debug.Print "R22="; 0.00012345!              ' 1.2345E-04
    Debug.Print "R23="; 0.0000123!              ' 0.0000123
    Debug.Print "R24="; 0.00001234!              ' 1.234E-05
    Debug.Print "R25="; 0.0000001!              ' 0.0000001
    Debug.Print "R26="; 0.00000001!              ' 1E-08
    Debug.Print "R27="; 0.1234567!              ' 0.1234567
    Debug.Print "R28="; 0.01234567!              ' 1.234567E-02
    Debug.Print "R29="; 1234567!              ' 1234567
    Debug.Print "R30="; 1E-20!              ' 1E-20

    ' ---- K. CStr: 与 Debug.Print 同一批值 ----
    Debug.Print "K01=["; CStr(0.000123456789012); "]"              ' [0.000123456789012]
    Debug.Print "K02=["; CStr(0.0001234567890123); "]"              ' [1.234567890123E-04]
    Debug.Print "K03=["; CStr(0.000123456789012345); "]"              ' [1.23456789012345E-04]
    Debug.Print "K04=["; CStr(1E-15); "]"              ' [0.000000000000001]
    Debug.Print "K05=["; CStr(1.5E-15); "]"              ' [1.5E-15]
    Debug.Print "K06=["; CStr(0.0123456789012345); "]"              ' [1.23456789012345E-02]
    Debug.Print "K07=["; CStr(0.0001234!); "]"              ' [0.0001234]
    Debug.Print "K08=["; CStr(0.00012345!); "]"              ' [1.2345E-04]
    Debug.Print "K09=["; CStr(1E-20!); "]"              ' [1E-20]
    Debug.Print "K10=["; CStr(999999999999999.9#); "]"              ' [1E+15]
    Debug.Print "K11=["; CStr(999999999999999#); "]"              ' [999999999999999]
    Debug.Print "K12=["; CStr(2 / 3); "]"              ' [0.666666666666667]

    ' ---- N. Str: 同一主人 + 非负前导空格 + |x| < 1 去前导零 ----
    Debug.Print "N01=["; Str(0.000123456789012); "]"              ' [ .000123456789012]
    Debug.Print "N02=["; Str(0.000123456789012345); "]"              ' [ 1.23456789012345E-04]
    Debug.Print "N03=["; Str(1E-15); "]"              ' [ .000000000000001]
    Debug.Print "N04=["; Str(1.5E-15); "]"              ' [ 1.5E-15]
    Debug.Print "N05=["; Str(0.0001234!); "]"              ' [ .0001234]
    Debug.Print "N06=["; Str(0.00012345!); "]"              ' [ 1.2345E-04]
    Debug.Print "N07=["; Str(2 / 3); "]"              ' [ .666666666666667]
    Debug.Print "N08=["; Str(100#); "]"              ' [ 100]
    Debug.Print "N09=["; Str(-0.00001); "]"              ' [-.00001]

    ' ---- P. Print #: 同一主人, 保留前导零, 非负前导空格 + 恒尾随空格 (写盘再回读) ----
    f = FreeFile
    Open App.Path & "\b460_out.txt" For Output As #f
    Print #f, "P01=["; 0.000123456789012; "]"              ' [ 0.000123456789012 ]
    Print #f, "P02=["; 0.0001234567890123; "]"              ' [ 1.234567890123E-04 ]
    Print #f, "P03=["; 0.000123456789012345; "]"              ' [ 1.23456789012345E-04 ]
    Print #f, "P04=["; 1E-15; "]"              ' [ 0.000000000000001 ]
    Print #f, "P05=["; 1.5E-15; "]"              ' [ 1.5E-15 ]
    Print #f, "P06=["; 0.0123456789012345; "]"              ' [ 1.23456789012345E-02 ]
    Print #f, "P07=["; 0.0001234!; "]"              ' [ 0.0001234 ]
    Print #f, "P08=["; 0.00012345!; "]"              ' [ 1.2345E-04 ]
    Print #f, "P09=["; 0.00000001!; "]"              ' [ 1E-08 ]
    Print #f, "P10=["; 100000.5; "]"              ' [ 100000.5 ]
    Print #f, "P11=["; 1000000#; "]"              ' [ 1000000 ]
    Print #f, "P12=["; -0.000123456789012345; "]"              ' [-1.23456789012345E-04 ]
    Print #f, "P13=["; 0.0001!; "]"              ' [ 0.0001 ]
    Print #f, "P14=["; 0.00001!; "]"              ' [ 0.00001 ]
    Close #f
    Open App.Path & "\b460_out.txt" For Input As #f
    Do While Not EOF(f)
        Line Input #f, ln
        Debug.Print ln
    Loop
    Close #f

    ' ---- L. Str 的 64 位整数档 (C3 语义; 改前被 vb6_Str(int32_t) 截成 32 位) ----
    q = 123456789012345
    u = 123456789012345
    Debug.Print "L01=["; Str(q); "]"              ' [ 123456789012345]
    Debug.Print "L02=["; Str(-q); "]"              ' [-123456789012345]
    Debug.Print "L03=["; Str(u); "]"              ' [ 123456789012345]
    Debug.Print "L04=["; Str(999999999999999); "]"              ' [ 999999999999999]
    Debug.Print "L05=["; Str(4294967295); "]"              ' [ 4294967295]
    Debug.Print "L06=["; Str(2147483647); "]"              ' [ 2147483647]
    Debug.Print "L07=["; Str(-2147483648); "]"              ' [-2147483648]
    Debug.Print "L08=["; Str(32767); "]"              ' [ 32767]
    Debug.Print "B460-DONE"
End Sub
