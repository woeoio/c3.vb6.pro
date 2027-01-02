Option Explicit

' b1003: MSComCtl2 (MSCOMCT2.OCX 2.0) 内置类型库回归夹具。
' 覆盖 MSComCtl2.DataObject / DataObjectFiles / Animation / UpDown /
' MonthView / DTPicker / FlatScrollBar 七个类型面, 13 个 CoClass 版本别名,
' OLE_HANDLE hWnd -> LongPtr, 以及 17 个枚举 / 132 个 cc2*/dtp*/fsb*/mvw* 常量。
Sub Main()
    Dim d As MSComCtl2.DataObject
    Dim df As MSComCtl2.DataObjectFiles
    Dim a As MSComCtl2.Animation
    Dim u As MSComCtl2.UpDown
    Dim m As MSComCtl2.MonthView
    Dim dt As MSComCtl2.DTPicker
    Dim f As MSComCtl2.FlatScrollBar
    Dim a2 As MSComCtl2.Animation2
    Dim a3 As MSComCtl2.Animation3
    Dim u2 As MSComCtl2.UpDown2
    Dim m2 As MSComCtl2.MonthView2
    Dim dt2 As MSComCtl2.DTPicker2
    Dim f2 As MSComCtl2.FlatScrollBar2
    Dim v As Long
    Dim h As LongPtr
    Dim b As Boolean
    Dim n As Integer
    Dim strText As String
    Dim varData As Variant

    ' DataObject / DataObjectFiles
    d.Clear
    b = d.GetFormat(cc2CFText)
    varData = d.GetData(cc2CFText)
    d.SetData "payload", cc2CFText
    Set df = d.Files
    v = df.Count
    strText = df.Item(1)
    df.Add "C:\tmp\a.txt"
    df.Remove 1
    df.Clear

    ' Animation (含 hWnd LongPtr)
    a.AutoPlay = True
    a.BackStyle = cc2BackstyleOpaque
    a.Center = True
    a.OLEDropMode = cc2OLEDropNone
    a.Open "C:\tmp\test.avi"
    a.Play
    a.Stop
    a.Close
    a.OLEDrag
    h = a.hWnd

    ' UpDown
    u.Value = 5
    u.Acceleration = 2
    u.Alignment = cc2AlignmentRight
    u.AutoBuddy = True
    u.Increment = 1
    u.Max = 100
    u.Min = 0
    u.Orientation = cc2OrientationVertical
    u.SyncBuddy = True
    u.Wrap = False
    u.OLEDrag
    v = u.Value
    h = u.hWnd

    ' MonthView (hWnd 可读可写)
    m.Day = 2
    m.DayOfWeek = mvwMonday
    m.Month = 3
    m.MonthBackColor = 0
    m.MultiSelect = True
    m.ShowToday = True
    m.ShowWeekNumbers = True
    m.StartOfWeek = mvwSunday
    m.Value = Now
    m.Week = 1
    m.Year = 2026
    m.Refresh
    m.hWnd = h
    h = m.hWnd
    v = m.DayOfWeek
    v = m.HitTest(10, 10)

    ' DTPicker (hWnd 可读可写)
    dt.Format = dtpLongDate
    dt.CheckBox = True
    dt.CustomFormat = "yyyy-MM-dd"
    dt.UpDown = True
    dt.Refresh
    dt.hWnd = h
    h = dt.hWnd
    v = dt.Format

    ' FlatScrollBar (hWnd 可读可写)
    f.Appearance = fsb3D
    f.Arrows = cc2Both
    f.LargeChange = 10
    f.SmallChange = 1
    f.Min = 0
    f.Max = 100
    f.Orientation = cc2OrientationHorizontal
    f.Value = 20
    f.Refresh
    f.hWnd = h
    h = f.hWnd
    v = f.Value

    ' 版本别名声明可达
    a2.AutoPlay = True
    a3.Center = True
    u2.Wrap = True
    m2.MultiSelect = True
    dt2.CheckBox = True
    f2.Arrows = cc2RightDown

    ' 三段限定常量折叠
    v = cc2OLEDropManual
    v = cc2CFRTF
    v = mvwDecember
    v = mvwTodayLink
    v = dtpTime
    v = fsbFlat
    v = MSComCtl2.FormatConstants.dtpLongDate
    v = MSComCtl2.DayConstants.mvwSunday
    v = MSComCtl2.MonthConstants.mvwJanuary
    v = MSComCtl2.FlatScrollBarAppearanceConstants.fsb3D

    Debug.Print v; strText; b; h; varData
End Sub
