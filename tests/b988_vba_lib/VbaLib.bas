Attribute VB_Name = "ModB988"
Option Explicit

' b988: VBA type library (msvbvm60.dll TYPELIB resource #1) coverage.
' Locks the 14 VBA enums (2-segment Enum.Member and 3-segment VBA.Enum.Member),
' the VBA.Constants values, the functions added for the VBA library
' (CVDate / IMEStatus / MacID / MacScript / byte-string forms / file Calls)
' and the VBA.Calendar global property.

Private Declare PtrSafe Function GetCurrentProcessId Lib "kernel32" () As Long

Public Sub Main()
    Dim d As Variant
    Dim dpath As String
    Dim a As String
    Dim conv As VbStrConv

    Debug.Print "B988-ENUM=" & VbMsgBoxResult.vbOK & "," & VbMsgBoxStyle.vbCritical & "," _
        & VbStrConv.vbUpperCase & "," & VbVarType.vbLong & "," & VbIMEStatus.vbIMEOff & "," _
        & VbIMEStatus.vbIMEDisable & "," & VbCallType.VbMethod & "," & VbCallType.VbGet & "," _
        & VbCallType.VbLet & "," & VbCallType.VbSet
    Debug.Print "B988-ENUM3=" & VBA.VbMsgBoxResult.vbCancel & "," & VBA.VbStrConv.vbUnicode & "," _
        & VBA.VbCalendar.vbCalHijri & "," & VBA.VbTriState.vbUseDefault & "," _
        & VBA.VbDayOfWeek.vbSunday & "," & VBA.VbFileAttribute.vbHidden & "," _
        & VBA.VbCompareMethod.vbTextCompare & "," & VBA.VbDateTimeFormat.vbShortDate & "," _
        & VBA.VbAppWinStyle.vbMaximizedFocus
    conv = vbProperCase
    Debug.Print "B988-TYPED=" & conv
    Debug.Print "B988-IME2=" & vbIMENoOp & "," & vbIMEKatakanaDbl & "," & vbIMEKatakanaSng & "," _
        & vbIMEAlphaDbl & "," & vbIMEAlphaSng

    Debug.Print "B988-CONST=" & vbObjectError & "," & Len(vbCrLf) & "," & Len(vbTab) & "," _
        & Len(vbNullChar) & "," & Len(vbNewLine)
    Debug.Print "B988-QCONST=" & VBA.Constants.vbObjectError & "," & VBA.vbObjectError & "," _
        & Len(VBA.Constants.vbCrLf) & "," & Len(VBA.vbTab) & "," & Len(VBA.Constants.vbNullString) & "," _
        & Asc(VBA.Constants.vbCr) & "," & Asc(VBA.Constants.vbLf) & "," & Asc(VBA.Constants.vbBack) & "," _
        & Asc(VBA.Constants.vbFormFeed) & "," & Asc(VBA.Constants.vbVerticalTab)

    d = CVDate("2020-01-02")
    Debug.Print "B988-CV=" & VarType(d) & "," & Year(d) & "," & Month(d) & "," & Day(d)
    Debug.Print "B988-CVQ=" & VarType(VBA.Conversion.CVDate("2021-03-04")) & "," & Year(VBA.Conversion.CVDate("2021-03-04"))
    Debug.Print "B988-IME=" & CStr(IMEStatus() >= 0 And IMEStatus() <= 10) & "," _
        & CStr(VBA.Information.IMEStatus() >= 0 And VBA.Information.IMEStatus() <= 10)
    Debug.Print "B988-MAC=" & MacID("TEXT") & "," & VBA.Conversion.MacID("XLS5")
    Debug.Print "B988-MSCRIPT=" & Len(MacScript("x")) & "," & Len(VBA.Interaction.MacScript("x"))
    Debug.Print "B988-ERR=" & CStr(Len(Error(5)) > 0) & "," & CStr(Len(VBA.Conversion.Error(6)) > 0)
    Debug.Print "B988-STR=" & LeftB("ABCD", 2) & "|" & RightB("ABCD", 2) & "|" & MidB("ABCD", 2, 2) & "|" _
        & LenB("ABCD") & "|" & InStrB(1, "ABCD", "B") & "|" & VBA.Strings.LeftB("WXYZ", 2)
    Debug.Print "B988-FN=" & CStr(VBA.Math.Abs(-2)) & "," & VBA.Strings.Left("xyz", 2) & "," _
        & CStr(VBA.Information.Erl) & "," & CStr(VBA.FileSystem.CurDir <> "")

    Calendar = vbCalHijri
    Debug.Print "B988-CAL=" & Calendar & "," & VBA.Calendar & "," & VBA.DateTime.Calendar
    VBA.Calendar = vbCalGreg
    Debug.Print "B988-CAL2=" & Calendar

    dpath = App.Path & "\b988_probe_" & CStr(GetCurrentProcessId())
    Call MkDir(dpath)
    Open dpath & "\src.txt" For Output As #1
    Print #1, "abc"
    Close #1
    Call FileCopy(dpath & "\src.txt", dpath & "\dst.txt")
    a = Dir(dpath & "\dst.txt")
    Debug.Print "B988-FILE=" & CStr(a = "dst.txt") & "," & CStr(FileLen(dpath & "\dst.txt") > 0)
    Call ChDir(dpath)
    Debug.Print "B988-CWD=" & CStr(LCase$(CurDir) = LCase$(dpath))
    Call ChDrive(Left$(dpath, 1))
    Debug.Print "B988-DRV=" & CStr(UCase$(Left$(CurDir, 1)) = UCase$(Left$(dpath, 1)))
    Call Kill(dpath & "\src.txt")
    Call Kill(dpath & "\dst.txt")
    Call ChDir(App.Path)
    Call RmDir(dpath)
    Call Reset()
    Debug.Print "B988-DONE"
End Sub
