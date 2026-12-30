Attribute VB_Name = "ZH"
'****************************************************************************
'人人为我，我为人人
'枕善居收藏整理
'发布日期：2007/12/17
'描    述：企事业单位人事管理系统 Ver 2007
'网    站：http://www.Mndsoft.com/  (VB6源码博客)
'网    站：http://www.VbDnet.com/   (VB.NET源码博客,主要基于.NET2005)
'e-mail  ：Mndsoft@163.com
'e-mail  ：Mndsoft@126.com
'OICQ    ：88382850
'          如果您有新的好的代码别忘记给枕善居哦!
'****************************************************************************
Public Function zhuan(Str)
If Len(Str) >= 4 Then
Str = Str & Mid(Str, 2, 2)
Str = Right(Str, 3) & Str
Str = Replace(Str, "0", "C")
Str = Replace(Str, "1", "p")
Str = Replace(Str, "2", "w")
Str = Replace(Str, "3", "x")
Str = Replace(Str, "4", "E")
Str = Replace(Str, "5", "T")
Str = Replace(Str, "6", "J")
Str = Replace(Str, "7", "q")
Str = Replace(Str, "8", "O")
Str = Replace(Str, "9", "V")
zhuan = Str
Else
Str = Str
zhuan = Str
End If

End Function
