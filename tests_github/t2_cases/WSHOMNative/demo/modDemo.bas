Attribute VB_Name = "modDemo"
'=====================================================================
' WSHOMNative ï¿½ï¿½Ê¾ï¿½ï¿½ï¿½Ì£ï¿½Standard EXEï¿½ï¿½Ö±ï¿½ï¿½ï¿½ï¿½Ç¶È«ï¿½ï¿½ï¿½ï¿½Ô´ï¿½ï¿½ï¿½ï¿½ë£?
' ï¿½ï¿½ï¿½ï¿½ï¿½È±ï¿½ï¿½ï¿½/×¢ï¿½ï¿½ WSHOMNative.dllï¿½ï¿½ï¿½ï¿½
' ï¿½ï¿½ cmd ï¿½ï¿½ï¿½ï¿½ demoWSHOM.exe ï¿½É¿ï¿½ï¿½ï¿½ cscript Ê½ï¿½ï¿½ï¿½ï¿½Ì¨ï¿½ï¿½ï¿½ï¿½ï¿?
'=====================================================================
Option Explicit

Public Sub Main()
    ' ï¿½ï¿½ï¿½ï¿½ï¿½ï¿½ï¿½ï¿½ï¿½ï¿½ï¿½ï¿½Ê±ï¿½ï¿½ï¿½Ó¸ï¿½ï¿½ï¿½ï¿½ï¿½Ì¨ï¿½ï¿½ï¿½ï¿½ï¿?StdOut
    WshEnsureConsole

    Dim ws As New WScript
    DemoOut "Name         = " & ws.Name
    DemoOut "Version      = " & ws.Version
    DemoOut "BuildVersion = " & ws.BuildVersion
    DemoOut "FullName     = " & ws.FullName
    DemoOut "ScriptName   = " & ws.ScriptName
    DemoOut "Interactive  = " & ws.Interactive
    DemoOut "Args.Count   = " & ws.Arguments.Count & _
            " (Named=" & ws.Arguments.Named.Count & ", Unnamed=" & ws.Arguments.Unnamed.Count & ")"

    ' Í¨ï¿½ï¿½ ProgID È¡Ô­ï¿½ï¿½ï¿½ï¿½ï¿½ï¿½ï¿½ï¿½Ö¤ CreateObject Ó³ï¿½ä£©
    Dim sh As WshShell
    Set sh = ws.CreateObject("WScript.Shell")
    DemoOut ""
    DemoOut "[WshShell]"
    DemoOut "CurrentDirectory          = " & sh.CurrentDirectory
    DemoOut "ExpandEnvironmentStrings  = " & sh.ExpandEnvironmentStrings("%SystemRoot%")
    DemoOut "RegRead ProductName       = " & CStr(sh.RegRead("HKLM\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProductName"))
    DemoOut "Environment(SYSTEM).PATH  = " & Left(CStr(sh.Environment("SYSTEM")("PATH")), 60) & "..."
    DemoOut "SpecialFolders.Desktop    = " & sh.SpecialFolders("Desktop")
    DemoOut "SpecialFolders(0)         = " & sh.SpecialFolders(0)

    ' Ò»ï¿½ï¿½ï¿½ï¿½Ð´ï¿½ï¿½ HKCU ï¿½ï¿½ï¿½Ô¼ï¿½
    On Error Resume Next
    sh.RegWrite "HKCU\Software\c3.vb6.pro\WSHOMNative\demo", 12345, "REG_DWORD"
    DemoOut "RegWrite/RegRead (DWORD)  = " & CStr(sh.RegRead("HKCU\Software\c3.vb6.pro\WSHOMNative\demo"))
    sh.RegDelete "HKCU\Software\c3.vb6.pro\WSHOMNative\demo"
    sh.RegDelete "HKCU\Software\c3.vb6.pro\WSHOMNative\"
    On Error GoTo 0

    ' ï¿½ï¿½Ý·ï¿½Ê½ï¿½ï¿½Ð´ï¿½ï¿?%TEMP%ï¿½ï¿½ï¿½Þ¸ï¿½ï¿½ï¿½ï¿½Ã£ï¿½
    On Error Resume Next
    On Error Resume Next
    Dim sc As WshShortcut
    Set sc = sh.CreateShortcut(Environ$("TEMP") & "\WSHOMNative-demo.lnk")
    sc.TargetPath = sh.ExpandEnvironmentStrings("%ComSpec%")
    sc.Arguments = "/k echo WSHOMNative demo"
    sc.Description = "WSHOMNative demo shortcut"
    sc.WorkingDirectory = Environ$("TEMP")
    sc.WindowStyle = 7
    sc.Save
    DemoOut "Shortcut saved            = " & sc.FullName & " -> " & sc.TargetPath
    If Err.Number <> 0 Then
        DemoOut "Shortcut section skipped: " & Err.Description & " (native COM vtable layer pending)"
        Err.Clear
    End If
    On Error GoTo 0
    If Err.Number <> 0 Then
        DemoOut "Shortcut section skipped: " & Err.Description & " (native COM vtable layer pending)"
        Err.Clear
    End If
    On Error GoTo 0

    ' Exec + ï¿½Üµï¿½ï¿½ï¿½ï¿½ï¿½ï¿?
    DemoOut ""
    DemoOut "[WshShell.Exec]"
    Dim e As WshScriptExec
    Set e = sh.Exec("%ComSpec% /c ver")
    DemoOut "ProcessID                 = " & e.ProcessID
    DemoOut "StdOut                    = " & Trim(e.StdOut.ReadAll)

    ' ï¿½ï¿½ï¿½ï¿½ï¿½ï¿½Ï¢
    DemoOut ""
    DemoOut "[WshNetwork]"
    Dim net As New WshNetwork
    DemoOut "ComputerName = " & net.ComputerName
    DemoOut "UserName     = " & net.UserName
    DemoOut "UserDomain   = " & net.UserDomain
    DemoOut "NetDrives    = " & net.EnumNetworkDrives.Count / 2 & " ¸ö"
    DemoOut "Printers     = " & net.EnumPrinterConnections.Count / 2 & " ¸ö"

    DemoOut ""
    sh.Popup "WSHOMNative ÑÝÊ¾Íê³É£¡5Ãëºó×Ô¶¯¹Ø±Õ¡£", 5, "demoWSHOM", 64
End Sub

Private Sub DemoOut(ByVal s As String)
    If WshHasConsole() Then
        WshConsoleWrite GetStdHandle(STD_OUTPUT_HANDLE), s & vbCrLf
    Else
        Debug.Print s
    End If
End Sub
