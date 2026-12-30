# WSHOMNative — 原生 WSH 对象模型（VB6 ActiveX DLL）

纯 VB6 + Win32 实现的 **Windows Script Host 对象模型**，替代 `wshom.ocx`：
**不依赖 wshom.ocx、不依赖 cscript.exe / wscript.exe、不依赖 VBS 引擎（VBScript/msscript）**。
所有功能全部走 Win32 API / Shell COM 基础接口（IShellLink 等），可直接嵌入
`C:\Users\Administrator\Documents\c3.vb6.pro` 中的任何 VB6 工程。

对应归档文档：`ai/116-WSH对象模型全枚举（wshom）.md`

---

## 一、文件清单

```
WSHOMNative/
├── WSHOMNative.vbp          ActiveX DLL 工程（编译为 WSHOMNative.dll）
├── modWshom.bas             Win32 支撑层：注册表/环境变量/进程/控制台/注册表/网络
├── modSendKeys.bas          原生 SendKeys（keybd_event）
├── WScript.cls              宿主根对象
├── WshShell.cls             Shell 操作
├── WshArguments.cls         参数集合（原始顺序）
├── WshNamed.cls             命名参数 /name:value
├── WshUnnamed.cls           未命名参数（兼作值对集合容器）
├── WshEnvironment.cls       环境变量集合
├── WshSpecialFolders.cls    特殊文件夹集合
├── WshShortcut.cls          .lnk 快捷方式（IShellLink + DispCallFunc vtable 直调）
├── WshUrlShortcut.cls       .url 快捷方式
├── WshNetwork.cls           计算机名/用户/驱动器/打印机
├── WshScriptExec.cls        Exec 子进程（stdio 管道重定向）
├── WshTextStream.cls        TextStream（StdIn/StdOut/StdErr 后端）
├── WshController.cls        CreateScript 入口
├── WshRemote.cls            本机异步执行
├── WshRemoteError.cls       远程错误对象
└── demo/
    ├── demoWSHOM.vbp        示例 Standard EXE（直接内嵌全部类源码，可独立编译）
    └── modDemo.bas          演示代码
```

## 二、集成方式（两种任选）

1. **源码直嵌（推荐，零注册）**：把全部 `.bas/.cls` 加入目标 VB6 工程，
   或直接打开 `demo/demoWSHOM.vbp` 参考（它用 `..\` 相对路径内嵌了全部源码）。
2. **编译 ActiveX DLL**：打开 `WSHOMNative.vbp` 编译 `WSHOMNative.dll`
   （工程内 `CreateObject("WScript.Shell")` 仍返回原生对象；外部工程引用 DLL 后
   `New WshShell` / `WSHOMNative.WshShell` 均可创建）。

## 三、wshom.ocx 全枚举对齐表

图例：✅ 原生完整实现｜⚠ 实现但语义有差异（见第四节）｜❌ 不实现（基础设施已不存在）

### WScript（宿主根对象）
| 成员 | 类型 | 状态 | 说明 |
|---|---|---|---|
| Name / Application | 属性 | ✅ | `"Windows Script Host"` |
| Version / BuildVersion | 属性 | ✅ | `5.8` / 占位 Build |
| FullName / Path | 属性 | ✅ | 指向当前宿主 EXE（原版指向 wscript.exe） |
| ScriptFullName / ScriptName | 属性 | ⚠ | 原生模式以宿主 EXE 充当“脚本” |
| Interactive | 属性 | ✅ | get/let |
| Timeout | 属性 | ✅ | 未设置时读取抛错（对齐原版） |
| Arguments | 属性 | ✅ | → WshArguments |
| StdIn / StdOut / StdErr | 属性 | ✅ | cscript 语义；无控制台时抛错（gui 宿主 Echo 落 MsgBox） |
| Echo | 方法 | ✅ | 控制台输出；无控制台且 Interactive → MessageBox |
| Sleep / Quit | 方法 | ✅ | Quit 结束宿主进程（VB6 IDE 内保护性拒绝） |
| CreateObject | 方法 | ✅ | `WScript.Shell`/`WScript.Network`/`WSHController` 映射为原生对象，其余走系统 COM |
| GetObject | 方法 | ✅ | 透传 |
| ConnectObject / DisconnectObject | 方法 | ⚠ | no-op（无宿主事件管线） |
| AppActivate / SendKeys | 方法 | ✅ | EnumWindows + keybd_event 原生实现 |

### WshShell
| 成员 | 类型 | 状态 | 说明 |
|---|---|---|---|
| CurrentDirectory | 属性 | ✅ | Get/SetCurrentDirectory |
| Environment([type]) | 属性 | ✅ | SYSTEM/USER/VOLATILE(注册表) / PROCESS(环境块) |
| SpecialFolders | 属性 | ✅ | 16 项，名称与顺序对齐 wshom |
| CreateShortcut | 方法 | ✅ | `.lnk`→WshShortcut，`.url`→WshUrlShortcut |
| ExpandEnvironmentStrings | 方法 | ✅ | |
| LogEvent(type, msg[, target]) | 方法 | ✅ | RegisterEventSource/ReportEvent |
| Popup(text[, secs][, title][, type]) | 方法 | ✅ | MessageBoxTimeoutA（带回退） |
| RegRead / RegWrite / RegDelete | 方法 | ✅ | SZ/EXPAND_SZ/DWORD/BINARY/MULTI_SZ 读；SZ/EXPAND_SZ/DWORD/BINARY 写；尾随 `\` = 键/默认值 |
| Run(cmd[, style][, wait]) | 方法 | ✅ | CreateProcess；wait 返回退出码，否则 0（对齐） |
| Exec(cmd) | 方法 | ✅ | 管道重定向 + CREATE_NO_WINDOW |
| AppActivate / SendKeys | 方法 | ✅ | |

### WshArguments / WshNamed / WshUnnamed
| 成员 | 状态 | 说明 |
|---|---|---|
| Count / length | ✅ | |
| Item(index)（默认属性） | ✅ | 原始顺序完整参数 |
| Named / Unnamed | ✅ | |
| ShowUsage | ⚠ | no-op（无 `<runtime>` usage 块） |
| WshNamed.Exists / Item（默认属性） | ✅ | `/name` → True；大小写不敏感 |
| WshUnnamed.Item（默认属性） | ✅ | 0 基索引 |

### WshEnvironment
| 成员 | 状态 | 说明 |
|---|---|---|
| Count / length | ✅ | |
| Item(name)（默认属性，读/写） | ✅ | SYSTEM/USER 写后广播 WM_SETTINGCHANGE |
| Item(index) | ✅ | 返回 `"NAME=VALUE"` |
| Remove | ✅ | PROCESS→SetEnvironmentVariable(NULL)；其余删注册表值 |

### WshSpecialFolders
| 成员 | 状态 | 说明 |
|---|---|---|
| Count / length | ✅ | 16 |
| Item（默认属性） | ✅ | AllUsersDesktop…Templates，SHGetSpecialFolderPath |

### WshShortcut / WshUrlShortcut
| 成员 | 状态 | 说明 |
|---|---|---|
| FullName | ✅ | 只读 |
| TargetPath / Arguments / Description / WorkingDirectory / RelativePath | ✅ | |
| WindowStyle / Hotkey / IconLocation | ✅ | 热键编解码 `Ctrl+Alt+T` 风格 |
| Save | ✅ | IShellLinkA + IPersistFile::Save（DispCallFunc vtable 直调） |
| WshUrlShortcut.TargetPath / Save | ✅ | `[InternetShortcut]` INI 直写 |

### WshNetwork
| 成员 | 状态 | 说明 |
|---|---|---|
| ComputerName / UserName / UserDomain | ✅ | GetUserNameEx(SamCompatible) |
| MapNetworkDrive / RemoveNetworkDrive | ✅ | WNetAddConnection2A / WNetCancelConnection2A |
| EnumNetworkDrives | ✅ | 值对：盘符, UNC |
| AddPrinterConnection | ✅ | 本地端口 ↔ 远程打印机 |
| AddWindowsPrinterConnection | ⚠ | 仅 UNC 直连；本地 INF 驱动安装不受支持 |
| RemovePrinterConnection / SetDefaultPrinter | ✅ | winspool |
| EnumPrinterConnections | ✅ | 值对：打印机名, 端口（PRINTER_INFO_2A） |

### WshScriptExec / WshTextStream
| 成员 | 状态 | 说明 |
|---|---|---|
| ProcessID / Status / ExitCode / Terminate | ✅ | Status: wshRunning/wshFinished/wshFailed |
| StdIn / StdOut / StdErr | ✅ | 管道后端，进程退出即 EOF |
| TextStream 全成员（Read/ReadLine/ReadAll/Skip/SkipLine/Write/WriteLine/WriteBlankLines/AtEndOfStream/AtEndOfLine/Line/Column/Close） | ✅ | 控制台/管道双后端 |

### WshController / WshRemote / WshRemoteError
| 成员 | 状态 | 说明 |
|---|---|---|
| WshController.CreateScript(cmd[, machine]) | ⚠ | 仅本机；远程机器抛错 |
| WshRemote.Execute / Kill / Status / ProcessID / Error | ✅ | 本机 CreateProcess；Status 0..3（见第四节） |
| WshRemoteError.Description / Line / Character / LineText / SourceText | ⚠ | 仅启动失败携带描述（无脚本引擎即无行号） |

## 四、与原版 wshom 的差异（已声明限制）

1. **无宿主事件管线**：`ConnectObject/DisconnectObject` 为 no-op，
   `CreateObject` 的 prefix 参数忽略，`WshRemote` 不触发 Start/End/Error 事件。
2. **ScriptFullName/ScriptName**：指向宿主 EXE（原生模式没有“脚本文件”概念）。
3. **ShowUsage**：no-op（usage 块是 .wsf 概念）。
4. **WshRemote.Status 常量**：0=Ready/1=Running/2=Finished/3=Failed；
   远程 WSH 基础设施微软自 Vista 起已移除，远程机器执行按错误处理。
5. **ANSI 文本**：与 cscript ANSI 行为一致；如需 UTF-8 控制台输出，可在
   `WshConsoleWrite` 处把 `StrConv(s, vbFromUnicode)` 换为 UTF-8 编码。
6. **WshRemoteError** 无脚本行号（行号是 VBS 引擎概念）。
7. **AddWindowsPrinterConnection** 仅支持 UNC 路径，本地 INF 驱动安装不受支持。
8. **集合 For Each**：VB6 无法原生实现 IEnumVARIANT，请用
   `For i = 0 To obj.Count - 1` + 默认属性 `Item`；`Item(name)` 默认属性已按
   `VB_UserMemId = 0` 声明，`sh.Environment("PROCESS")("PATH")` 等写法可用。

## 五、快速上手

```vb
Dim ws As New WScript
Dim sh As WshShell
Set sh = ws.CreateObject("WScript.Shell")   ' 返回的是原生 WshShell

sh.Run "notepad.exe", 1, False              ' CreateProcess
ws.Echo "Hello " & ws.Version               ' 控制台/消息框

sh.RegWrite "HKCU\Software\c3\demo", "ok", "REG_SZ"
Debug.Print sh.RegRead("HKCU\Software\c3\demo")

Dim sc As WshShortcut
Set sc = sh.CreateShortcut(Environ$("TEMP") & "\t.lnk")
sc.TargetPath = "%ComSpec%": sc.Save

Dim e As WshScriptExec
Set e = sh.Exec("%ComSpec% /c ver")
Debug.Print e.StdOut.ReadAll

ws.SendKeys "^{ESC}"                        ' Ctrl+Esc
```

## 六、验证

1. 直接编译 `demo/demoWSHOM.vbp`（内嵌全部源码，无需 DLL）→ `demoWSHOM.exe`。
2. 在 cmd 中运行：可看到版本/注册表/环境变量/特殊文件夹/快捷方式/Exec
   管道输出/网络信息等全部演示项，`Popup` 5 秒自动关闭。
3. `WScript.Quit` 在 VB6 IDE 中保护性抛错，编译后宿主才真正 ExitProcess。
