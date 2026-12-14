Attribute VB_Name = "Mod699"
Option Explicit

' b699: UC 方法桥的尾部 Optional 缺省。旧实现要求实参个数与声明完全相等,
' 晚绑定调用点拿不到形参表 ⇒ 少给尾部 Optional 一律 438。预期五条读数:
'   7/5/def  (1 个实参)
'   7/9/def  (2 个实参)
'   7/9/xy   (3 个实参, 全给)
'   Hi/      (ByRef String 省略标题)
'   3        (零实参)
Public Sub Main()
    Load B699Form
    B699Form.RunAll
    Debug.Print "B699-DONE"
    Unload B699Form
End Sub
