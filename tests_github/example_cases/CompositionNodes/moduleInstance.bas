Attribute VB_Name = "moduleInstance"
'*************************************************************************
''               人人为我，我为人人
''      枕善居VB及.NET源码博客汉化收藏整理
''网    站：http://www.Mndsoft.com/
''e-mail  ：mndsoft@126.com
''发布日期：2009-09-04 09:25:17
''QQ      ：88382850
''   如果您有新的、好的代码可以提供给枕善居上发布，让大家学习哦!
''----------------------------------------------------------------------
'**系统名称：图形化关系图(节点关联处理)工具 Ver 0.6
'**模块描述：
'**模 块 名：windowNodeRemapChannels
'**创 建 人：
'**汉 化 者：枕善居(mndsoft)
'**日    期：2009-09-04 09:25:17
'**修 改 人：
'**日    期：
'**描    述：
'**版    本：V0.1.70
'*************************************************************************
' require variable declaration
Option Explicit


' number of node processing modules
Public Const instance_count As Long = 16



'
' create node processor instance by given type
'
Public Function instance_create(ByVal id As Long) As Object

  ' choose node processor by given type
  Select Case (id)

    ' type 0 - bitmap import
    'Case Is = 0: Set instance_create = New classNodeBitmapImport

    ' type 1 - bitmap export
    'Case Is = 1: Set instance_create = New classNodeBitmapExport

    ' type 2 - -----------------------------------------------------------

    ' type 3 - luminosity / contrast
    Case Is = 3: Set instance_create = New classNodeLuminosityContrast

    ' type 4 - shift h.s.l.
    Case Is = 4: Set instance_create = New classNodeShiftHSL

    ' type 5 - box blur
    Case Is = 5: Set instance_create = New classNodeBoxBlur

    ' type 6 - image transform
    Case Is = 6: Set instance_create = New classNodeImageTransform

    ' type 7 - remap channels
    Case Is = 7: Set instance_create = New classNodeRemapChannels

    ' type 8 - colorize
    'Case Is = 8: Set instance_create = New classNodeColorize

    ' type 9 - mix layers
    Case Is = 9: Set instance_create = New classNodeMixLayers

    ' type 10 - -----------------------------------------------------------

    ' type 11 - uniform color
    Case Is = 11: Set instance_create = New classNodeUniformColor

    ' type 12 - checkers
    Case Is = 12: Set instance_create = New classNodeCheckers

    ' type 13 - gradient
    Case Is = 13: Set instance_create = New classNodeGradient

    ' type 14 - env. map
    Case Is = 14: Set instance_create = New classNodeEnvMap

    ' type 15 - noise
    Case Is = 15: Set instance_create = New classNodeNoise

    ' unknown type
    Case Else: Set instance_create = Nothing
  End Select

End Function



'
' get node processor title
'
Public Function instance_title(ByVal id As Long) As String

  ' create instance
  Dim processor As Object: Set processor = instance_create(id)
  If (processor Is Nothing) Then
    instance_title = vbNullString        ' unknown type
  Else

    instance_title = processor.get_title ' get title
    Set processor = Nothing              ' destroy instance

  End If

End Function
