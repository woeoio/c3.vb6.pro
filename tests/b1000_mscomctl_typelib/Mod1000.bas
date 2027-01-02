Option Explicit

' b1000: MSComctlLib (MSCOMCTL.OCX 2.2) 内置类型库回归夹具。
' 编译期 (含 C3_TEST_NO_MSCOMCTL_TLB=1 无真库腿) 必须能解析全部控件类型、
' 成员签名、枚举常量与 LongPtr 句柄宽度；脚本 check_b1000_mscomctl_typelib.ps1
' 对真库/内建两腿 emit 逐字节对比，并检查 hWnd/hImageList/Draw(hDC) 发码走 LongPtr。
Sub Main()
    Dim lv As MSComctlLib.ListView
    Dim li As MSComctlLib.ListItem
    Dim ils As MSComctlLib.ImageList
    Dim img As MSComctlLib.ListImage
    Dim tb As MSComctlLib.Toolbar
    Dim sb As MSComctlLib.StatusBar
    Dim tv As MSComctlLib.TreeView
    Dim ts As MSComctlLib.TabStrip
    Dim sl As MSComctlLib.Slider
    Dim pb As MSComctlLib.ProgressBar
    Dim ic As MSComctlLib.ImageCombo
    Dim ci As MSComctlLib.ComboItem
    Dim h As LongPtr
    Dim v As Long
    Dim s As String

    lv.View = lvwReport
    v = lvwSmallIcon
    lv.View = MSComctlLib.ListViewConstants.lvwReport
    v = MSComctlLib.BorderStyleConstants.ccFixedSingle
    v = MSComctlLib.ImageComboStyleConstants.ImgCboDropdownList
    v = MSComctlLib.TreeStyleConstants.tvwTreelinesPlusMinusPictureText
    v = MSComctlLib.ButtonStyleConstants.tbrDropdown

    li = lv.ListItems.Add(, "k", "x")
    s = li.Text
    li.Text = "item"
    v = lv.ColumnHeaders.Count
    v = lv.ListItems.Count

    img = ils.ListImages.Add(1, "i", LoadPicture("C:\Windows\win.ini"))
    h = lv.hWnd
    h = ils.hImageList
    img.Draw 0, 1, 2, 0
    img.Draw h, 1, 2, 0

    tb.Buttons.Add 1, "b", "tip"
    v = tb.Buttons.Count
    sb.Panels.Add , "p"
    v = sb.Panels.Count
    tv.Nodes.Add , , "r", "root"
    v = tv.Nodes.Count
    ts.Tabs.Add , "t", "tab"
    v = ts.Tabs.Count
    sl.Min = 0
    sl.Max = 10
    pb.Min = 0
    pb.Max = 100
    ci = ic.ComboItems.Add(1, "c", "combo")
    s = ci.Text
    v = ic.ComboItems.Count
    Debug.Print h; v; s
End Sub
