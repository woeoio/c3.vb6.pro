Option Explicit

' b1001: MSComDlg (COMDLG32.OCX 1.2) 内置类型库回归夹具。
' 编译期 (含 C3_TEST_NO_COMDLG_TLB=1 无真库腿) 必须能解析 CommonDialog 类型、
' ICommonDialog 成员签名与 7 个枚举 / 102 个 cdl* 常量；脚本
' check_b1001_msdgl_typelib.ps1 对真库/内建两腿 emit 逐字节对比。
Sub Main()
    Dim d As MSComDlg.CommonDialog
    Dim v As Long
    Dim vv As Variant
    Dim s As String
    Dim b As Boolean

    d.CancelError = True
    d.DialogTitle = "Open"
    d.FileName = "a.txt"
    d.DefaultExt = "txt"
    d.InitDir = "C:\"
    d.Filter = "All|*.*"
    d.FilterIndex = 1
    d.Flags = cdlOFNAllowMultiselect Or cdlOFNExplorer
    d.Action = 1
    d.ShowOpen
    d.ShowSave
    d.ShowColor
    d.ShowFont
    d.ShowPrinter
    d.ShowHelp

    v = d.Action
    s = d.FileName
    s = d.DialogTitle
    vv = d.Filter
    s = d.DefaultExt
    s = d.InitDir
    s = d.FileTitle
    b = d.CancelError
    v = d.Color
    v = d.Flags
    v = d.FontBold
    v = d.FontSize
    s = d.FontName
    v = d.FromPage
    v = d.ToPage
    v = d.Copies
    v = d.Orientation

    v = cdlCancel
    v = cdlOFNAllowMultiselect
    v = cdlCFBoth
    v = cdlCCRGBInit
    v = cdlPDPrintSetup
    v = cdlHelpContext
    v = cdlPortrait
    v = MSComDlg.FileOpenConstants.cdlOFNLongNames
    v = MSComDlg.ErrorConstants.cdlInvalidFileName
    Debug.Print v; s; b; vv
End Sub
