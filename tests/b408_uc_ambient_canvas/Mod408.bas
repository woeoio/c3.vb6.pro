Attribute VB_Name = "Mod408"
Option Explicit

' Regression fixture (账 #305 第四百八刀 / 簇D2-Controls.Add): 窗体代码里裸写 Controls.Add(ProgID, Name)
' (frmListBox.cmdNew_Click)。修前它落到 member_m22_module 的"模块名限定符"兜底发成 vb6_Controls_Add
' (无 RTL 定义) → LNK2019 _vb6_Controls_Add; 修后走 ident 的 Controls 集合 COM 标记 →
' com_bind:718 (Fix 057) 的既有出口 vb6_Form_ControlsAdd。运行期真动态建控件不追求 (link+run 口径)。
Sub Main()
    Form408.Show
    Dim c As Object
    Set c = Form408.Controls.Add("b408.Uc408", "added1")
    Debug.Print "B408-CTRL=1"
    Debug.Print "B408-OK"
    Unload Form408
    Debug.Print "B408-DONE"
End Sub
