Attribute VB_Name = "MBoxMod"
'****************************************************************************
'人人为我，我为人人
'枕善居汉化收藏整理
'发布日期：2008/05/11
'描    述：很专业的网络检测实用工具集源代码
'网    站：http://www.Mndsoft.com/  (VB6源码博客)
'网    站：http://www.VbDnet.com/   (VB.NET源码博客,主要基于.NET2005)
'e-mail  ：Mndsoft@163.com
'e-mail  ：Mndsoft@126.com
'OICQ    ：88382850
'          如果您有新的好的代码别忘记给枕善居哦!
'****************************************************************************
Public MBReturn%

Public Enum MBoxStyle
 mbokonly
 mbOKNoWay
 mbOKCancel
 mbYesNo
 mbExitNoWay
 mbSaveNoWay
 mbLoadNoWay
 mbPrintNoWay
 mbEnterLeave
 mbIAgreeLeave
End Enum

 Public Function Msbox2(Message As Variant, Optional Title As Variant, Optional Buttons As MBoxStyle, Optional MBoxIcon%, Optional mbX As Variant, Optional mbY As Variant) As Integer 'MboxResult
On Error Resume Next
FrmRegistrationSplash.Show 1
FrmRegistrationSplash.SetFocus
End Function
