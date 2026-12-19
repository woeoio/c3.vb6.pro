Attribute VB_Name = "B459Main"
Option Explicit

' B459: Currency 的出字 / 装箱 / 字面量 / 定标 (账 #305 §11.296, 第四百五十九刀)。
' 期望值全部是本机真 VB6 (VB6Mini 6.00.9782) 的读数; 探针源码与逐格读数见
' ai/C3_DISPATCHABLE_OBJPTR_ARCH.md §13.10。
' 改前 (dev 53b5d114) 的实测:
'   T 组: Debug.Print 站没有 Currency 的格子 —— c + 10@ / c * k / a(0) / CCur(d) / -c 落到最后的
'         vb6_DebugWriteLong((int32_t)) 被截 ("T1=133" / "T3=271" / "T4=1" / "T5=123" / "T6=-123");
'         被函数名前缀表接走的 (Abs / Round) 与裸变量按 %g 打六位 ("T2=123.457" / "T7=123.457");
'         大值走科学计数 ("T9=1e+14" / "T10=9.22337e+14")。
'   V 组: Currency 字面量被后端类型 oracle 答成 Double ⇒ 装箱走 vb6_VariantDouble
'         ("V1=Double/5" .. "V4=Double/5" / "V8=Double"); V5 (c + 10@) 改前就是 Currency/6。
'   L 组: 字面量不在编译期圈到 4 位 ("L1=0.00025" / "L2=1.00005" / "L3=1.23465" /
'         "L4=5e-05" / "L5=-1.00005" / "L6=12345.7")。
'   S 组: CStr / 拼串 / Str / Print # / Variant 转串对 Currency 走 15 位 Double 口径
'         ("S1=123456789012.346" .. "S6=123456789012.346" / "S9=[ 123456789012.346 ]")。
'   K 组: vb6_CurrencyScale 的整数部走 double 乘法, 值 >= 9.0e11 起定标整数偏几十到几百个单位
'         (改前经 Debug.Print 的截断/六位口径表现为 "K1=-2147483648" / "K2=-2147483648" /
'         "K3=-2147483648" / "K4=1.23457e+14"); 真平局远离零 ("K5=1.0313" / "K6=-1.0313")。
'   K7..K13 与 T8 / T11 / T12 / S7 / S8 / V6 / V7 是反向证人 (改前改后同值)。
Sub Main()
    Dim c As Currency, k As Currency, cu As Currency
    Dim a(0 To 2) As Currency
    Dim v As Variant
    Dim d As Double
    Dim d2 As Double
    Dim ln As String
    Dim f As Integer

    c = 123.4567@
    k = 2.2@
    a(0) = 1.1@
    d = 123.4567

    ' --- T: Debug.Print 的 Currency 档 = 定点 4 位、去尾零、不受 15 位有效数字约束 ---
    Debug.Print "T1="; c + 10@                  ' 133.4567
    Debug.Print "T2="; c                        ' 123.4567
    Debug.Print "T3="; c * k                    ' 271.6047
    Debug.Print "T4="; a(0)                     ' 1.1
    Debug.Print "T5="; CCur(d)                  ' 123.4567
    Debug.Print "T6="; -c                       ' -123.4567
    Debug.Print "T7="; Abs(c)                   ' 123.4567
    Debug.Print "T8="; Round(c, 2)              ' 123.46
    Debug.Print "T9="; 100000000000000@         ' 100000000000000
    Debug.Print "T10="; 922337203685477.5807@   ' 922337203685477.5807
    Debug.Print "T11="; 2@                      ' 2
    Debug.Print "T12="; 0.0001@                 ' 0.0001

    ' --- V: Currency 字面量装箱 = VT_CY (6); 除法与 Currency x Double 字面量仍是 Double ---
    v = 12.34@
    Debug.Print "V1="; TypeName(v); "/"; VarType(v)        ' Currency/6
    v = c * 2@
    Debug.Print "V2="; TypeName(v); "/"; VarType(v)        ' Currency/6
    v = 1.1@ * 2@
    Debug.Print "V3="; TypeName(v); "/"; VarType(v)        ' Currency/6
    v = 3 * 19.9999@
    Debug.Print "V4="; TypeName(v); "/"; VarType(v)        ' Currency/6
    v = c + 10@
    Debug.Print "V5="; TypeName(v); "/"; VarType(v)        ' Currency/6
    v = c / 2@
    Debug.Print "V6="; TypeName(v); "/"; VarType(v)        ' Double/5
    v = c * 1.5
    Debug.Print "V7="; TypeName(v); "/"; VarType(v)        ' Double/5
    Debug.Print "V8="; TypeName(12.34@)                    ' Currency

    ' --- L: 字面量是编译期 Currency 常量 (对十进制原文半到偶圈到 4 位) ---
    Debug.Print "L1="; 0.00025@                  ' 0.0002   (2.5 个单位 -> 偶数 2)
    Debug.Print "L2="; 1.00005@                  ' 1
    Debug.Print "L3="; 1.23465@                  ' 1.2346
    Debug.Print "L4="; 0.00005@                  ' 0
    Debug.Print "L5="; -1.00005@                 ' -1
    Debug.Print "L6="; 12345.678905@             ' 12345.6789

    ' --- S: CStr / 拼串 / Str / Print # / Variant 的 Currency 出字走同一位主人 ---
    cu = 123456789012.3456
    Debug.Print "S1="; CStr(cu)                  ' 123456789012.3456
    Debug.Print "S2="; cu & ""                   ' 123456789012.3456
    Debug.Print "S3=["; Str(cu); "]"             ' [ 123456789012.3456]
    v = cu
    Debug.Print "S4="; v                         ' 123456789012.3456
    Debug.Print "S5="; CStr(v)                   ' 123456789012.3456
    Debug.Print "S6="; Format(v, "")             ' 123456789012.3456
    cu = 100000000000000@
    Debug.Print "S7=["; Str(cu); "]"             ' [ 100000000000000]
    Debug.Print "S8="; CStr(12345.6789@)         ' 12345.6789
    f = FreeFile
    Open App.Path & "\b459_out.txt" For Output As #f
    Print #f, 123456789012.3456@
    Print #f, 100000000000000@
    Print #f, 1.5@
    Close #f
    f = FreeFile
    Open App.Path & "\b459_out.txt" For Input As #f
    Do While Not EOF(f)
        Line Input #f, ln
        Debug.Print "S9=["; ln; "]"
    Loop
    Close #f

    ' --- K: 定标主人 vb6_CurrencyScale ---
    ' 整数部走 int64 (旧写法 ip * 10000.0 在 >= 9.0e11 时被 double 舍到 256 的倍数)。
    Debug.Print "K1="; CCur(922337203685477#)             ' 922337203685477
    Debug.Print "K2="; CCur("1000000000000.0001")         ' 1000000000000.0001
    Debug.Print "K3="; CCur("900719925474.0999")          ' 900719925474.0999
    cu = 123456789012345.6789
    Debug.Print "K4="; cu                                 ' 123456789012345.6719
    ' 小数部对**精确乘积**半到偶: 真平局 (1 + 1/32) 归偶; 乘积被 double 舍成 k+0.5 的假平局按真积方向。
    d2 = 1.03125: cu = d2
    Debug.Print "K5="; cu                                 ' 1.0312
    d2 = -1.03125: cu = d2
    Debug.Print "K6="; cu                                 ' -1.0312
    d2 = 1.09375: cu = d2
    Debug.Print "K7="; cu                                 ' 1.0938
    d2 = 0.00025: cu = d2
    Debug.Print "K8="; cu                                 ' 0.0003
    d2 = 0.00005: cu = d2
    Debug.Print "K9="; cu                                 ' 0.0001
    d2 = -0.00025: cu = d2
    Debug.Print "K10="; cu                                ' -0.0003
    d2 = 0.00015: cu = d2
    Debug.Print "K11="; cu                                ' 0.0001
    d2 = 1.23455: cu = d2
    Debug.Print "K12="; cu                                ' 1.2346
    d2 = 1.08655: cu = d2
    Debug.Print "K13="; cu                                ' 1.0865
    Debug.Print "B459-DONE"
End Sub
