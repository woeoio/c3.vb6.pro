Attribute VB_Name = "moduleViewport"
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
Option Base 0


' viewport dimensions
Public view_width As Long
Public view_height As Long

' scale factor
Public view_zoom As Single

' pan
Public view_pan_x As Single
Public view_pan_y As Single


' thumbnail resolution
Public thumb_width As Long
Public thumb_height As Long



'
' reset viewport
'
Public Sub view_identity()

  ' look at system origin
  view_pan_x = 0
  view_pan_y = 0

  ' 1:1 scale
  view_zoom = 1

  ' default thumbnail size
  thumb_width = 128
  thumb_height = 128

  ' invalidate all thumbnails (scale changed, we need them all to be resized too)
  Dim i As Long: i = 0: Do While (i < nodes): node(i).thumb_valid = 0: i = i + 1: Loop

End Sub



'
' scale viewport (zoom)
'
Public Sub view_scale(ByVal f As Single)

  ' update scale factor
  view_zoom = clamp1f(view_zoom + f, 0.5, 2) ' clamp in range from 50% (64x64) up to 200% (256x256)

  ' update thumbnail size
  thumb_width = view_zoom * 128
  thumb_height = view_zoom * 128

  ' invalidate all thumbnails (scale changed, we need them all to be resized too)
  Dim i As Long: i = 0: Do While (i < nodes): node(i).thumb_valid = 0: i = i + 1: Loop

End Sub



'
' scroll viewport (pan)
'
Public Sub view_scroll(ByVal x As Long, ByVal y As Long)

  ' update scrolling
  view_pan_x = view_pan_x + CSng(x) / view_zoom
  view_pan_y = view_pan_y + CSng(y) / view_zoom

End Sub



'
' project x coord from world into screen space
'
Public Function map_u(ByVal u As Single) As Long

  map_u = Int(CSng(view_width) * 0.5 + (u - view_pan_x) * view_zoom)

End Function



'
' project y coord from world into screen space
'
Public Function map_v(ByVal v As Single) As Long

  map_v = Int(CSng(view_height) * 0.5 + (v - view_pan_y) * view_zoom)

End Function



'
' project x coord from screen space into world
'
Public Function unmap_u(ByVal u As Long) As Single

  unmap_u = (CSng(u) - CSng(view_width) * 0.5) / view_zoom + view_pan_x

End Function



'
' project y coord from screen space into world
'
Public Function unmap_v(ByVal v As Long) As Single

  unmap_v = (CSng(v) - CSng(view_height) * 0.5) / view_zoom + view_pan_y

End Function
