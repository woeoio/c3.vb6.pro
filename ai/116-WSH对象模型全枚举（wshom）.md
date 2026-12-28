# 116 - Windows Script Host 对象模型全枚举（wshom.ocx，Windows Script Host Object Model）

> 数据来源（本机抽取，方法与 ai/113/114/115 相同）：
> - 类型库：`C:\Windows\SysWOW64\wshom.ocx` 内嵌 typelib，**LIBID `{F935DC20-1CF0-11D0-ADB9-00C04FD58A0B}` v1.0**，库标识 `IWshRuntimeLibrary`；`C:\Windows\System32\wshom.ocx` 同在（64 位）。文件版本 10.0.26100.8328（"Windows Script Host Runtime Library"）。
> - 原始 dump：`.build/wshom_enum/wshom_dump.txt`（`LoadTypeLibEx` → `TypeLibConverter` → 反射）。
> - 规模：**40 接口 / 21 真 CoClass / 15 枚举节（含匿名组）/ 70 枚举值 / 125 方法 / 90 属性**。
> - ⚠️ 范围澄清：**`WScript` 顶层对象本身（`WScript.Echo / Sleep / Arguments / ScriptFullName / Quit`）不在本 typelib**——那些由 wscript.exe/cscript.exe 宿主注入；wshom.ocx 只提供 `CreateObject("WScript.Shell")` 与 `CreateObject("WScript.Network")` 这套 COM 对象。
> - ⚠️ 本 typelib **import 了 scrrun**（FileSystemObject 族在 §2.5 存档出现，主体枚举见 ai/040；两者 GUID 相同即同一套接口）。

## 0. 库身份与注册表

| 项 | 值 |
|---|---|
| 库名（引用对话框） | Windows Script Host Object Model |
| TypeLib | `{F935DC20-1CF0-11D0-ADB9-00C04FD58A0B}` v1.0（**版本键恒 1.0**，与 WSH 引擎 5.x 版本号无关） |
| VB6 工程引用（.vbp 行样式） | `Reference=*\{F935DC20-1CF0-11D0-ADB9-00C04FD58A0B}\1.0\0\..\..\..\Windows\SysWOW64\wshom.ocx#0#-2147483648` |
| ProgID（实测） | `WScript.Shell` / `WScript.Shell.1` → **{72C24DD5-D70A-438B-8A42-98424B88AFB8}**；`WScript.Network` / `.1` → **{093FF999-1EA0-4079-9525-9614C3504B74}** |
| WSH 1.0 旧壳（注册表仍在） | {F935DC22-…}=旧 Shell、{F935DC26-…}=旧 Network（typelib 里对应 `IWshShell_Class`/`IWshNetwork_Class` 一族，**代码里别用**，仅历史兼容） |
| ThreadingModel | `Apartment`（四类实测相同；进程需 CoInitialize） |
| 32/64 | 双份都注册；64 位 InprocServer32 指 System32\wshom.ocx |
## 1. CoClass 总览（typelib 实测 21 个真类）

分三种来源：WSH 现行类（2 个可 CreateObject）、派生对象类（Shortcut/Environment/Collection/Exec，由方法返回）、WSH 1.0 旧壳（`_Class` 后缀）；末尾 7 个是 scrrun 混入。
[default] 标志不经 interop 导出（同 ai/113 注），语义按 VB6 惯例：`WshShell` 类静态类型即 `WshShell` 接口（=IWshShell3 展开）。
| CoClass | CLSID (typelib) | 实现接口 | ProgID / 来源 |
|---|---|---|---|
| DriveClass | {C7C3F5B1-88A3-11D0-ABCB-00A0C90FFFC0} | IDrive,Drive | (scrrun 混入) |
| DrivesClass | {C7C3F5B2-88A3-11D0-ABCB-00A0C90FFFC0} | IDriveCollection,IEnumerable,Drives | (scrrun 混入) |
| FileClass | {C7C3F5B5-88A3-11D0-ABCB-00A0C90FFFC0} | IFile,File | (scrrun 混入) |
| FilesClass | {C7C3F5B6-88A3-11D0-ABCB-00A0C90FFFC0} | IFileCollection,IEnumerable,Files | (scrrun 混入) |
| FileSystemObjectClass | {0D43FE01-F093-11CF-8940-00A0C9054228} | IFileSystem3,IFileSystem,FileSystemObject | (scrrun 混入：Scripting.FileSystemObject) |
| FolderClass | {C7C3F5B3-88A3-11D0-ABCB-00A0C90FFFC0} | IFolder,Folder | (scrrun 混入) |
| FoldersClass | {C7C3F5B4-88A3-11D0-ABCB-00A0C90FFFC0} | IFolderCollection,IEnumerable,Folders | (scrrun 混入) |
| IWshCollection_ClassClass | {F935DC28-1CF0-11D0-ADB9-00C04FD58A0B} | IWshCollection,IEnumerable,IWshCollection_Class | (无 ProgID) |
| IWshEnvironment_ClassClass | {F935DC2A-1CF0-11D0-ADB9-00C04FD58A0B} | IWshEnvironment,IEnumerable,IWshEnvironment_Class | (无 ProgID) |
| IWshNetwork_ClassClass | {F935DC26-1CF0-11D0-ADB9-00C04FD58A0B} | IWshNetwork2,IWshNetwork,IWshNetwork_Class | (WSH 1.0 旧壳，注册表仍在) |
| IWshShell_ClassClass | {F935DC22-1CF0-11D0-ADB9-00C04FD58A0B} | IWshShell3,IWshShell2,IWshShell,IWshShell_Class | (WSH 1.0 旧壳，注册表仍在) |
| IWshShortcut_ClassClass | {F935DC24-1CF0-11D0-ADB9-00C04FD58A0B} | IWshShortcut,IWshShortcut_Class | (无 ProgID，CreateShortcut 产物) |
| IWshURLShortcut_ClassClass | {F935DC2C-1CF0-11D0-ADB9-00C04FD58A0B} | IWshURLShortcut,IWshURLShortcut_Class | (无 ProgID) |
| TextStreamClass | {0BB02EC0-EF49-11CF-8940-00A0C9054228} | ITextStream,TextStream | (scrrun 混入) |
| WshCollectionClass | {387DAFF4-DA03-44D2-B0D1-80C927C905AC} | IWshCollection,IEnumerable,WshCollection | (无 ProgID，SpecialFolders 产物) |
| WshEnvironmentClass | {F48229AF-E28C-42B5-BB92-E114E62BDD54} | IWshEnvironment,IEnumerable,WshEnvironment | (无 ProgID，Shell.Environment 产物) |
| WshExecClass | {08FED191-BE19-11D3-A28B-00104BD35090} | IWshExec,WshExec | (无 ProgID，Shell.Exec 产物) |
| WshNetworkClass | {093FF999-1EA0-4079-9525-9614C3504B74} | IWshNetwork2,IWshNetwork,WshNetwork | WScript.Network{,.1}（现行） |
| WshShellClass | {72C24DD5-D70A-438B-8A42-98424B88AFB8} | IWshShell3,IWshShell2,IWshShell,WshShell | WScript.Shell{,.1}（现行） |
| WshShortcutClass | {A548B8E4-51D5-4661-8824-DAA1D893DFB2} | IWshShortcut,WshShortcut | (无 ProgID，CreateShortcut 产物) |
| WshURLShortcutClass | {50E13488-6F1E-4450-96B0-873755403955} | IWshURLShortcut,WshURLShortcut | (无 ProgID) |

## 2. 接口全成员（40 个，按族分节）

约定同 ai/113/115：`直接父接口` 已剪枝；`DID`；类型 `WSHOM.*` = 本库，`Scripting.*` = scrrun 混入组。
注意本库 typelib 是**全量重声明**风格：`IWshShell2` 并非只声明增量成员，而是把 `IWshShell` 的成员也重新声明一遍（DID 相同）——早绑定用 `WshShell`（=3 代展开）即可，勿逐代手动叠加。
`Object&` 参数 = 传引用 VARIANT（typelib 里 Run 的 WindowStyle/WaitOnReturn 均为 `[in] VARIANT*`，interop 呈现 `Object&`；VB6 源码级就是普通可选参）。
### 2.1 WshShell 系
#### 1.1 IWshShell
- GUID: `{F935DC21-1CF0-11D0-ADB9-00C04FD58A0B}`

| 属性 | 类型 | 访问 | DID | 索引参数 |
|---|---|---|---|---|
| SpecialFolders | WSHOM.IWshCollection | R | 100 |  |
| Environment | WSHOM.IWshEnvironment | R | 200 | Object& Type[In MarshalAs=27] |

| 方法 | 返回 | 参数 | DID |
|---|---|---|---|
| Run | Int32 | String Command[In MarshalAs=19]; Object& WindowStyle[In MarshalAs=27]; Object& WaitOnReturn[In MarshalAs=27] | 1000 |
| Popup | Int32 | String Text[In MarshalAs=19]; Object& SecondsToWait[In MarshalAs=27]; Object& Title[In MarshalAs=27]; Object& Type[In MarshalAs=27] | 1001 |
| CreateShortcut | Object | String PathLink[In MarshalAs=19] | 1002 |
| ExpandEnvironmentStrings | String | String Src[In MarshalAs=19] | 1006 |
| RegRead | Object | String Name[In MarshalAs=19] | 2000 |
| RegWrite | Void | String Name[In MarshalAs=19]; Object& Value[In MarshalAs=27]; Object& Type[In MarshalAs=27] | 2001 |
| RegDelete | Void | String Name[In MarshalAs=19] | 2002 |

#### 1.2 IWshShell2
- GUID: `{24BE5A30-EDFE-11D2-B933-00104B365C9F}`
- 直接父接口: `IWshShell`

| 属性 | 类型 | 访问 | DID | 索引参数 |
|---|---|---|---|---|
| SpecialFolders | WSHOM.IWshCollection | R | 100 |  |
| Environment | WSHOM.IWshEnvironment | R | 200 | Object& Type[In MarshalAs=27] |

| 方法 | 返回 | 参数 | DID |
|---|---|---|---|
| Run | Int32 | String Command[In MarshalAs=19]; Object& WindowStyle[In MarshalAs=27]; Object& WaitOnReturn[In MarshalAs=27] | 1000 |
| Popup | Int32 | String Text[In MarshalAs=19]; Object& SecondsToWait[In MarshalAs=27]; Object& Title[In MarshalAs=27]; Object& Type[In MarshalAs=27] | 1001 |
| CreateShortcut | Object | String PathLink[In MarshalAs=19] | 1002 |
| ExpandEnvironmentStrings | String | String Src[In MarshalAs=19] | 1006 |
| RegRead | Object | String Name[In MarshalAs=19] | 2000 |
| RegWrite | Void | String Name[In MarshalAs=19]; Object& Value[In MarshalAs=27]; Object& Type[In MarshalAs=27] | 2001 |
| RegDelete | Void | String Name[In MarshalAs=19] | 2002 |
| LogEvent | Boolean | Object& Type[In MarshalAs=27]; String Message[In MarshalAs=19]; String Target[In Optional Default=""] | 3000 |
| AppActivate | Boolean | Object& App[In MarshalAs=27]; Object& Wait[In MarshalAs=27] | 3010 |
| SendKeys | Void | String Keys[In MarshalAs=19]; Object& Wait[In MarshalAs=27] | 3011 |

#### 1.3 IWshShell3
- GUID: `{41904400-BE18-11D3-A28B-00104BD35090}`
- 直接父接口: `IWshShell2`

| 属性 | 类型 | 访问 | DID | 索引参数 |
|---|---|---|---|---|
| SpecialFolders | WSHOM.IWshCollection | R | 100 |  |
| Environment | WSHOM.IWshEnvironment | R | 200 | Object& Type[In MarshalAs=27] |
| CurrentDirectory | String | RW | 3013 |  |

| 方法 | 返回 | 参数 | DID |
|---|---|---|---|
| Run | Int32 | String Command[In MarshalAs=19]; Object& WindowStyle[In MarshalAs=27]; Object& WaitOnReturn[In MarshalAs=27] | 1000 |
| Popup | Int32 | String Text[In MarshalAs=19]; Object& SecondsToWait[In MarshalAs=27]; Object& Title[In MarshalAs=27]; Object& Type[In MarshalAs=27] | 1001 |
| CreateShortcut | Object | String PathLink[In MarshalAs=19] | 1002 |
| ExpandEnvironmentStrings | String | String Src[In MarshalAs=19] | 1006 |
| RegRead | Object | String Name[In MarshalAs=19] | 2000 |
| RegWrite | Void | String Name[In MarshalAs=19]; Object& Value[In MarshalAs=27]; Object& Type[In MarshalAs=27] | 2001 |
| RegDelete | Void | String Name[In MarshalAs=19] | 2002 |
| LogEvent | Boolean | Object& Type[In MarshalAs=27]; String Message[In MarshalAs=19]; String Target[In Optional Default=""] | 3000 |
| AppActivate | Boolean | Object& App[In MarshalAs=27]; Object& Wait[In MarshalAs=27] | 3010 |
| SendKeys | Void | String Keys[In MarshalAs=19]; Object& Wait[In MarshalAs=27] | 3011 |
| Exec | WSHOM.WshExec | String Command[In MarshalAs=19] | 3012 |

#### 1.4 IWshShell_Class
- GUID: `{41904400-BE18-11D3-A28B-00104BD35090}`
- 直接父接口: `IWshShell3`

#### 1.5 WshShell
- GUID: `{41904400-BE18-11D3-A28B-00104BD35090}`
- 直接父接口: `IWshShell3`


### 2.2 WshNetwork 系
#### 2.1 IWshNetwork
- GUID: `{F935DC25-1CF0-11D0-ADB9-00C04FD58A0B}`

| 属性 | 类型 | 访问 | DID | 索引参数 |
|---|---|---|---|---|
| UserDomain | String | R | 1610743808 |  |
| UserName | String | R | 1610743809 |  |
| UserProfile | String | R | 1610743810 |  |
| ComputerName | String | R | 1610743811 |  |
| Organization | String | R | 1610743812 |  |
| Site | String | R | 1610743813 |  |

| 方法 | 返回 | 参数 | DID |
|---|---|---|---|
| MapNetworkDrive | Void | String LocalName[In MarshalAs=19]; String RemoteName[In MarshalAs=19]; Object& UpdateProfile[In MarshalAs=27]; Object& UserName[In MarshalAs=27]; Object& Password[In MarshalAs=27] | 1000 |
| RemoveNetworkDrive | Void | String Name[In MarshalAs=19]; Object& Force[In MarshalAs=27]; Object& UpdateProfile[In MarshalAs=27] | 1001 |
| EnumNetworkDrives | WSHOM.IWshCollection |  | 1002 |
| AddPrinterConnection | Void | String LocalName[In MarshalAs=19]; String RemoteName[In MarshalAs=19]; Object& UpdateProfile[In MarshalAs=27]; Object& UserName[In MarshalAs=27]; Object& Password[In MarshalAs=27] | 2000 |
| RemovePrinterConnection | Void | String Name[In MarshalAs=19]; Object& Force[In MarshalAs=27]; Object& UpdateProfile[In MarshalAs=27] | 2001 |
| EnumPrinterConnections | WSHOM.IWshCollection |  | 2002 |
| SetDefaultPrinter | Void | String Name[In MarshalAs=19] | 2003 |

#### 2.2 IWshNetwork2
- GUID: `{24BE5A31-EDFE-11D2-B933-00104B365C9F}`
- 直接父接口: `IWshNetwork`

| 属性 | 类型 | 访问 | DID | 索引参数 |
|---|---|---|---|---|
| UserDomain | String | R | 1610743808 |  |
| UserName | String | R | 1610743809 |  |
| UserProfile | String | R | 1610743810 |  |
| ComputerName | String | R | 1610743811 |  |
| Organization | String | R | 1610743812 |  |
| Site | String | R | 1610743813 |  |

| 方法 | 返回 | 参数 | DID |
|---|---|---|---|
| MapNetworkDrive | Void | String LocalName[In MarshalAs=19]; String RemoteName[In MarshalAs=19]; Object& UpdateProfile[In MarshalAs=27]; Object& UserName[In MarshalAs=27]; Object& Password[In MarshalAs=27] | 1000 |
| RemoveNetworkDrive | Void | String Name[In MarshalAs=19]; Object& Force[In MarshalAs=27]; Object& UpdateProfile[In MarshalAs=27] | 1001 |
| EnumNetworkDrives | WSHOM.IWshCollection |  | 1002 |
| AddPrinterConnection | Void | String LocalName[In MarshalAs=19]; String RemoteName[In MarshalAs=19]; Object& UpdateProfile[In MarshalAs=27]; Object& UserName[In MarshalAs=27]; Object& Password[In MarshalAs=27] | 2000 |
| RemovePrinterConnection | Void | String Name[In MarshalAs=19]; Object& Force[In MarshalAs=27]; Object& UpdateProfile[In MarshalAs=27] | 2001 |
| EnumPrinterConnections | WSHOM.IWshCollection |  | 2002 |
| SetDefaultPrinter | Void | String Name[In MarshalAs=19] | 2003 |
| AddWindowsPrinterConnection | Void | String PrinterName[In MarshalAs=19]; String DriverName[In Optional Default=""]; String Port[In Optional Default=LPT1 MarshalAs=19] | 2004 |

#### 2.3 IWshNetwork_Class
- GUID: `{24BE5A31-EDFE-11D2-B933-00104B365C9F}`
- 直接父接口: `IWshNetwork2`

#### 2.4 WshNetwork
- GUID: `{24BE5A31-EDFE-11D2-B933-00104B365C9F}`
- 直接父接口: `IWshNetwork2`


### 2.3 Shortcut 系
#### 3.1 IWshShortcut
- GUID: `{F935DC23-1CF0-11D0-ADB9-00C04FD58A0B}`

| 属性 | 类型 | 访问 | DID | 索引参数 |
|---|---|---|---|---|
| FullName | String | R | 0 |  |
| Arguments | String | RW | 1000 |  |
| Description | String | RW | 1001 |  |
| Hotkey | String | RW | 1002 |  |
| IconLocation | String | RW | 1003 |  |
| RelativePath | String | RW | 1004 |  |
| TargetPath | String | RW | 1005 |  |
| WindowStyle | Int32 | RW | 1006 |  |
| WorkingDirectory | String | RW | 1007 |  |

| 方法 | 返回 | 参数 | DID |
|---|---|---|---|
| Load | Void | String PathLink[In MarshalAs=19] | 2000 |
| Save | Void |  | 2001 |

#### 3.2 IWshShortcut_Class
- GUID: `{F935DC23-1CF0-11D0-ADB9-00C04FD58A0B}`
- 直接父接口: `IWshShortcut`

#### 3.3 WshShortcut
- GUID: `{F935DC23-1CF0-11D0-ADB9-00C04FD58A0B}`
- 直接父接口: `IWshShortcut`

#### 3.4 IWshURLShortcut
- GUID: `{F935DC2B-1CF0-11D0-ADB9-00C04FD58A0B}`

| 属性 | 类型 | 访问 | DID | 索引参数 |
|---|---|---|---|---|
| FullName | String | R | 0 |  |
| TargetPath | String | RW | 1005 |  |

| 方法 | 返回 | 参数 | DID |
|---|---|---|---|
| Load | Void | String PathLink[In MarshalAs=19] | 2000 |
| Save | Void |  | 2001 |

#### 3.5 IWshURLShortcut_Class
- GUID: `{F935DC2B-1CF0-11D0-ADB9-00C04FD58A0B}`
- 直接父接口: `IWshURLShortcut`

#### 3.6 WshURLShortcut
- GUID: `{F935DC2B-1CF0-11D0-ADB9-00C04FD58A0B}`
- 直接父接口: `IWshURLShortcut`


### 2.4 Environment / Collection / Exec
#### 4.1 IWshEnvironment
- GUID: `{F935DC29-1CF0-11D0-ADB9-00C04FD58A0B}`
- 直接父接口: `IEnumerable`

| 属性 | 类型 | 访问 | DID | 索引参数 |
|---|---|---|---|---|
| Item | String | RW | 0 | String Name[In MarshalAs=19] |
| length | Int32 | R | 2 |  |

| 方法 | 返回 | 参数 | DID |
|---|---|---|---|
| Count | Int32 |  | 1 |
| GetEnumerator | Collections.IEnumerator |  | -4 |
| Remove | Void | String Name[In MarshalAs=19] | 1001 |

#### 4.2 IWshEnvironment_Class
- GUID: `{F935DC29-1CF0-11D0-ADB9-00C04FD58A0B}`
- 直接父接口: `IWshEnvironment`

#### 4.3 WshEnvironment
- GUID: `{F935DC29-1CF0-11D0-ADB9-00C04FD58A0B}`
- 直接父接口: `IWshEnvironment`

#### 4.4 IWshCollection
- GUID: `{F935DC27-1CF0-11D0-ADB9-00C04FD58A0B}`
- 直接父接口: `IEnumerable`

| 属性 | 类型 | 访问 | DID | 索引参数 |
|---|---|---|---|---|
| length | Int32 | R | 2 |  |

| 方法 | 返回 | 参数 | DID |
|---|---|---|---|
| Item | Object | Object& Index[In MarshalAs=27] | 0 |
| Count | Int32 |  | 1 |
| GetEnumerator | Collections.IEnumerator |  | -4 |

#### 4.5 IWshCollection_Class
- GUID: `{F935DC27-1CF0-11D0-ADB9-00C04FD58A0B}`
- 直接父接口: `IWshCollection`

#### 4.6 WshCollection
- GUID: `{F935DC27-1CF0-11D0-ADB9-00C04FD58A0B}`
- 直接父接口: `IWshCollection`

#### 4.7 IWshExec
- GUID: `{08FED190-BE19-11D3-A28B-00104BD35090}`

| 属性 | 类型 | 访问 | DID | 索引参数 |
|---|---|---|---|---|
| Status | WSHOM.WshExecStatus | R | 1 |  |
| StdIn | WSHOM.TextStream | R | 3 |  |
| StdOut | WSHOM.TextStream | R | 4 |  |
| StdErr | WSHOM.TextStream | R | 5 |  |
| ProcessID | Int32 | R | 6 |  |
| ExitCode | Int32 | R | 7 |  |

| 方法 | 返回 | 参数 | DID |
|---|---|---|---|
| Terminate | Void |  | 8 |

#### 4.8 WshExec
- GUID: `{08FED190-BE19-11D3-A28B-00104BD35090}`
- 直接父接口: `IWshExec`


### 2.5 scrrun 混入组（详见 ai/040，此处仅存档）
#### 5.1 IFileSystem
- GUID: `{0AB5A3D0-E5B6-11D0-ABF5-00A0C90FFFC0}`

| 属性 | 类型 | 访问 | DID | 索引参数 |
|---|---|---|---|---|
| Drives | WSHOM.Drives | R | 10010 |  |

| 方法 | 返回 | 参数 | DID |
|---|---|---|---|
| BuildPath | String | String Path[In MarshalAs=19]; String Name[In MarshalAs=19] | 10000 |
| GetDriveName | String | String Path[In MarshalAs=19] | 10004 |
| GetParentFolderName | String | String Path[In MarshalAs=19] | 10005 |
| GetFileName | String | String Path[In MarshalAs=19] | 10006 |
| GetBaseName | String | String Path[In MarshalAs=19] | 10007 |
| GetExtensionName | String | String Path[In MarshalAs=19] | 10008 |
| GetAbsolutePathName | String | String Path[In MarshalAs=19] | 10002 |
| GetTempName | String |  | 10003 |
| DriveExists | Boolean | String DriveSpec[In MarshalAs=19] | 10015 |
| FileExists | Boolean | String FileSpec[In MarshalAs=19] | 10016 |
| FolderExists | Boolean | String FolderSpec[In MarshalAs=19] | 10017 |
| GetDrive | WSHOM.Drive | String DriveSpec[In MarshalAs=19] | 10011 |
| GetFile | WSHOM.File | String FilePath[In MarshalAs=19] | 10012 |
| GetFolder | WSHOM.Folder | String FolderPath[In MarshalAs=19] | 10013 |
| GetSpecialFolder | WSHOM.Folder | WSHOM.SpecialFolderConst SpecialFolder[In] | 10014 |
| DeleteFile | Void | String FileSpec[In MarshalAs=19]; Boolean Force[In Optional Default=False] | 1200 |
| DeleteFolder | Void | String FolderSpec[In MarshalAs=19]; Boolean Force[In Optional Default=False] | 1201 |
| MoveFile | Void | String Source[In MarshalAs=19]; String Destination[In MarshalAs=19] | 1204 |
| MoveFolder | Void | String Source[In MarshalAs=19]; String Destination[In MarshalAs=19] | 1205 |
| CopyFile | Void | String Source[In MarshalAs=19]; String Destination[In MarshalAs=19]; Boolean OverWriteFiles[In Optional Default=True] | 1202 |
| CopyFolder | Void | String Source[In MarshalAs=19]; String Destination[In MarshalAs=19]; Boolean OverWriteFiles[In Optional Default=True] | 1203 |
| CreateFolder | WSHOM.Folder | String Path[In MarshalAs=19] | 1120 |
| CreateTextFile | WSHOM.TextStream | String FileName[In MarshalAs=19]; Boolean Overwrite[In Optional Default=True]; Boolean Unicode[In Optional Default=False] | 1101 |
| OpenTextFile | WSHOM.TextStream | String FileName[In MarshalAs=19]; WSHOM.IOMode IOMode[In Optional Default=1]; Boolean Create[In Optional Default=False]; WSHOM.Tristate Format[In Optional Default=0] | 1100 |

#### 5.2 IFileSystem3
- GUID: `{2A0B9D10-4B87-11D3-A97A-00104B365C9F}`
- 直接父接口: `IFileSystem`

| 属性 | 类型 | 访问 | DID | 索引参数 |
|---|---|---|---|---|
| Drives | WSHOM.Drives | R | 10010 |  |

| 方法 | 返回 | 参数 | DID |
|---|---|---|---|
| BuildPath | String | String Path[In MarshalAs=19]; String Name[In MarshalAs=19] | 10000 |
| GetDriveName | String | String Path[In MarshalAs=19] | 10004 |
| GetParentFolderName | String | String Path[In MarshalAs=19] | 10005 |
| GetFileName | String | String Path[In MarshalAs=19] | 10006 |
| GetBaseName | String | String Path[In MarshalAs=19] | 10007 |
| GetExtensionName | String | String Path[In MarshalAs=19] | 10008 |
| GetAbsolutePathName | String | String Path[In MarshalAs=19] | 10002 |
| GetTempName | String |  | 10003 |
| DriveExists | Boolean | String DriveSpec[In MarshalAs=19] | 10015 |
| FileExists | Boolean | String FileSpec[In MarshalAs=19] | 10016 |
| FolderExists | Boolean | String FolderSpec[In MarshalAs=19] | 10017 |
| GetDrive | WSHOM.Drive | String DriveSpec[In MarshalAs=19] | 10011 |
| GetFile | WSHOM.File | String FilePath[In MarshalAs=19] | 10012 |
| GetFolder | WSHOM.Folder | String FolderPath[In MarshalAs=19] | 10013 |
| GetSpecialFolder | WSHOM.Folder | WSHOM.SpecialFolderConst SpecialFolder[In] | 10014 |
| DeleteFile | Void | String FileSpec[In MarshalAs=19]; Boolean Force[In Optional Default=False] | 1200 |
| DeleteFolder | Void | String FolderSpec[In MarshalAs=19]; Boolean Force[In Optional Default=False] | 1201 |
| MoveFile | Void | String Source[In MarshalAs=19]; String Destination[In MarshalAs=19] | 1204 |
| MoveFolder | Void | String Source[In MarshalAs=19]; String Destination[In MarshalAs=19] | 1205 |
| CopyFile | Void | String Source[In MarshalAs=19]; String Destination[In MarshalAs=19]; Boolean OverWriteFiles[In Optional Default=True] | 1202 |
| CopyFolder | Void | String Source[In MarshalAs=19]; String Destination[In MarshalAs=19]; Boolean OverWriteFiles[In Optional Default=True] | 1203 |
| CreateFolder | WSHOM.Folder | String Path[In MarshalAs=19] | 1120 |
| CreateTextFile | WSHOM.TextStream | String FileName[In MarshalAs=19]; Boolean Overwrite[In Optional Default=True]; Boolean Unicode[In Optional Default=False] | 1101 |
| OpenTextFile | WSHOM.TextStream | String FileName[In MarshalAs=19]; WSHOM.IOMode IOMode[In Optional Default=1]; Boolean Create[In Optional Default=False]; WSHOM.Tristate Format[In Optional Default=0] | 1100 |
| GetStandardStream | WSHOM.TextStream | WSHOM.StandardStreamTypes StandardStreamType[In]; Boolean Unicode[In Optional Default=False] | 20000 |
| GetFileVersion | String | String FileName[In MarshalAs=19] | 20010 |

#### 5.3 FileSystemObject
- GUID: `{2A0B9D10-4B87-11D3-A97A-00104B365C9F}`
- 直接父接口: `IFileSystem3`

#### 5.4 IDrive
- GUID: `{C7C3F5A0-88A3-11D0-ABCB-00A0C90FFFC0}`

| 属性 | 类型 | 访问 | DID | 索引参数 |
|---|---|---|---|---|
| Path | String | R | 0 |  |
| DriveLetter | String | R | 10000 |  |
| ShareName | String | R | 10001 |  |
| DriveType | WSHOM.DriveTypeConst | R | 10002 |  |
| RootFolder | WSHOM.Folder | R | 10003 |  |
| AvailableSpace | Object | R | 10005 |  |
| FreeSpace | Object | R | 10004 |  |
| TotalSize | Object | R | 10006 |  |
| VolumeName | String | RW | 10007 |  |
| FileSystem | String | R | 10008 |  |
| SerialNumber | Int32 | R | 10009 |  |
| IsReady | Boolean | R | 10010 |  |

#### 5.5 IDriveCollection
- GUID: `{C7C3F5A1-88A3-11D0-ABCB-00A0C90FFFC0}`
- 直接父接口: `IEnumerable`

| 属性 | 类型 | 访问 | DID | 索引参数 |
|---|---|---|---|---|
| Item | WSHOM.Drive | R | 0 | Object Key[In MarshalAs=27] |
| Count | Int32 | R | 1 |  |

| 方法 | 返回 | 参数 | DID |
|---|---|---|---|
| GetEnumerator | Collections.IEnumerator |  | -4 |

#### 5.6 Drive
- GUID: `{C7C3F5A0-88A3-11D0-ABCB-00A0C90FFFC0}`
- 直接父接口: `IDrive`

#### 5.7 Drives
- GUID: `{C7C3F5A1-88A3-11D0-ABCB-00A0C90FFFC0}`
- 直接父接口: `IDriveCollection`

#### 5.8 IFile
- GUID: `{C7C3F5A4-88A3-11D0-ABCB-00A0C90FFFC0}`

| 属性 | 类型 | 访问 | DID | 索引参数 |
|---|---|---|---|---|
| Path | String | R | 0 |  |
| Name | String | RW | 1000 |  |
| ShortPath | String | R | 1002 |  |
| ShortName | String | R | 1001 |  |
| Drive | WSHOM.Drive | R | 1004 |  |
| ParentFolder | WSHOM.Folder | R | 1005 |  |
| Attributes | WSHOM.FileAttribute | RW | 1003 |  |
| DateCreated | DateTime | R | 1006 |  |
| DateLastModified | DateTime | R | 1007 |  |
| DateLastAccessed | DateTime | R | 1008 |  |
| Size | Object | R | 1009 |  |
| Type | String | R | 1010 |  |

| 方法 | 返回 | 参数 | DID |
|---|---|---|---|
| Delete | Void | Boolean Force[In Optional Default=False] | 1200 |
| Copy | Void | String Destination[In MarshalAs=19]; Boolean OverWriteFiles[In Optional Default=True] | 1202 |
| Move | Void | String Destination[In MarshalAs=19] | 1204 |
| OpenAsTextStream | WSHOM.TextStream | WSHOM.IOMode IOMode[In Optional Default=1]; WSHOM.Tristate Format[In Optional Default=0] | 1100 |

#### 5.9 IFileCollection
- GUID: `{C7C3F5A5-88A3-11D0-ABCB-00A0C90FFFC0}`
- 直接父接口: `IEnumerable`

| 属性 | 类型 | 访问 | DID | 索引参数 |
|---|---|---|---|---|
| Item | WSHOM.File | R | 0 | Object Key[In MarshalAs=27] |
| Count | Int32 | R | 1 |  |

| 方法 | 返回 | 参数 | DID |
|---|---|---|---|
| GetEnumerator | Collections.IEnumerator |  | -4 |

#### 5.10 File
- GUID: `{C7C3F5A4-88A3-11D0-ABCB-00A0C90FFFC0}`
- 直接父接口: `IFile`

#### 5.11 Files
- GUID: `{C7C3F5A5-88A3-11D0-ABCB-00A0C90FFFC0}`
- 直接父接口: `IFileCollection`

#### 5.12 IFolder
- GUID: `{C7C3F5A2-88A3-11D0-ABCB-00A0C90FFFC0}`

| 属性 | 类型 | 访问 | DID | 索引参数 |
|---|---|---|---|---|
| Path | String | R | 0 |  |
| Name | String | RW | 1000 |  |
| ShortPath | String | R | 1002 |  |
| ShortName | String | R | 1001 |  |
| Drive | WSHOM.Drive | R | 1004 |  |
| ParentFolder | WSHOM.Folder | R | 1005 |  |
| Attributes | WSHOM.FileAttribute | RW | 1003 |  |
| DateCreated | DateTime | R | 1006 |  |
| DateLastModified | DateTime | R | 1007 |  |
| DateLastAccessed | DateTime | R | 1008 |  |
| Type | String | R | 1010 |  |
| IsRootFolder | Boolean | R | 10000 |  |
| Size | Object | R | 1009 |  |
| SubFolders | WSHOM.Folders | R | 10001 |  |
| Files | WSHOM.Files | R | 10002 |  |

| 方法 | 返回 | 参数 | DID |
|---|---|---|---|
| Delete | Void | Boolean Force[In Optional Default=False] | 1201 |
| Copy | Void | String Destination[In MarshalAs=19]; Boolean OverWriteFiles[In Optional Default=True] | 1203 |
| Move | Void | String Destination[In MarshalAs=19] | 1205 |
| CreateTextFile | WSHOM.TextStream | String FileName[In MarshalAs=19]; Boolean Overwrite[In Optional Default=True]; Boolean Unicode[In Optional Default=False] | 1101 |

#### 5.13 IFolderCollection
- GUID: `{C7C3F5A3-88A3-11D0-ABCB-00A0C90FFFC0}`
- 直接父接口: `IEnumerable`

| 属性 | 类型 | 访问 | DID | 索引参数 |
|---|---|---|---|---|
| Item | WSHOM.Folder | R | 0 | Object Key[In MarshalAs=27] |
| Count | Int32 | R | 1 |  |

| 方法 | 返回 | 参数 | DID |
|---|---|---|---|
| Add | WSHOM.Folder | String Name[In MarshalAs=19] | 2 |
| GetEnumerator | Collections.IEnumerator |  | -4 |

#### 5.14 Folder
- GUID: `{C7C3F5A2-88A3-11D0-ABCB-00A0C90FFFC0}`
- 直接父接口: `IFolder`

#### 5.15 Folders
- GUID: `{C7C3F5A3-88A3-11D0-ABCB-00A0C90FFFC0}`
- 直接父接口: `IFolderCollection`

#### 5.16 ITextStream
- GUID: `{53BAD8C1-E718-11CF-893D-00A0C9054228}`

| 属性 | 类型 | 访问 | DID | 索引参数 |
|---|---|---|---|---|
| Line | Int32 | R | 10000 |  |
| Column | Int32 | R | -529 |  |
| AtEndOfStream | Boolean | R | 10002 |  |
| AtEndOfLine | Boolean | R | 10003 |  |

| 方法 | 返回 | 参数 | DID |
|---|---|---|---|
| Read | String | Int32 Characters[In] | 10004 |
| ReadLine | String |  | 10005 |
| ReadAll | String |  | 10006 |
| Write | Void | String Text[In MarshalAs=19] | 10007 |
| WriteLine | Void | String Text[In Optional Default=""] | 10008 |
| WriteBlankLines | Void | Int32 Lines[In] | 10009 |
| Skip | Void | Int32 Characters[In] | 10010 |
| SkipLine | Void |  | 10011 |
| Close | Void |  | 10012 |

#### 5.17 TextStream
- GUID: `{53BAD8C1-E718-11CF-893D-00A0C9054228}`
- 直接父接口: `ITextStream`


## 3. 枚举（24 组：9 命名 + 6 匿名 + 别名对，见 §6 说明）

### 3.1 __MIDL___MIDL_itf_iwshom_0000_0000_0001（9 值）
| 属性 | 10 | 16 |
|---|---|---|
| Normal | 0 | 0x0 |
| ReadOnly | 1 | 0x1 |
| Hidden | 2 | 0x2 |
| System | 4 | 0x4 |
| Volume | 8 | 0x8 |
| Directory | 16 | 0x10 |
| Archive | 32 | 0x20 |
| Alias | 1024 | 0x400 |
| Compressed | 2048 | 0x800 |

### 3.2 __MIDL___MIDL_itf_iwshom_0000_0000_0002（6 值）
| 属性 | 10 | 16 |
|---|---|---|
| UnknownType | 0 | 0x0 |
| Removable | 1 | 0x1 |
| Fixed | 2 | 0x2 |
| Remote | 3 | 0x3 |
| CDRom | 4 | 0x4 |
| RamDisk | 5 | 0x5 |

### 3.3 __MIDL___MIDL_itf_iwshom_0000_0000_0003（3 值）
| 属性 | 10 | 16 |
|---|---|---|
| WindowsFolder | 0 | 0x0 |
| SystemFolder | 1 | 0x1 |
| TemporaryFolder | 2 | 0x2 |

### 3.4 __MIDL___MIDL_itf_iwshom_0000_0000_0004（3 值）
| 属性 | 10 | 16 |
|---|---|---|
| StdIn | 0 | 0x0 |
| StdOut | 1 | 0x1 |
| StdErr | 2 | 0x2 |

### 3.5 __MIDL___MIDL_itf_iwshom_0001_0016_0001（6 值）
| 属性 | 10 | 16 |
|---|---|---|
| WshHide | 0 | 0x0 |
| WshNormalFocus | 1 | 0x1 |
| WshMinimizedFocus | 2 | 0x2 |
| WshMaximizedFocus | 3 | 0x3 |
| WshNormalNoFocus | 4 | 0x4 |
| WshMinimizedNoFocus | 6 | 0x6 |

### 3.6 __MIDL___MIDL_itf_iwshom_0001_0037_0001（3 值）
| 属性 | 10 | 16 |
|---|---|---|
| WshRunning | 0 | 0x0 |
| WshFinished | 1 | 0x1 |
| WshFailed | 2 | 0x2 |

### 3.7 CompareMethod（3 值）
| 属性 | 10 | 16 |
|---|---|---|
| BinaryCompare | 0 | 0x0 |
| TextCompare | 1 | 0x1 |
| DatabaseCompare | 2 | 0x2 |

### 3.8 DriveTypeConst（6 值）
| 属性 | 10 | 16 |
|---|---|---|
| UnknownType | 0 | 0x0 |
| Removable | 1 | 0x1 |
| Fixed | 2 | 0x2 |
| Remote | 3 | 0x3 |
| CDRom | 4 | 0x4 |
| RamDisk | 5 | 0x5 |

### 3.9 FileAttribute（9 值）
| 属性 | 10 | 16 |
|---|---|---|
| Normal | 0 | 0x0 |
| ReadOnly | 1 | 0x1 |
| Hidden | 2 | 0x2 |
| System | 4 | 0x4 |
| Volume | 8 | 0x8 |
| Directory | 16 | 0x10 |
| Archive | 32 | 0x20 |
| Alias | 1024 | 0x400 |
| Compressed | 2048 | 0x800 |

### 3.10 IOMode（3 值）
| 属性 | 10 | 16 |
|---|---|---|
| ForReading | 1 | 0x1 |
| ForWriting | 2 | 0x2 |
| ForAppending | 8 | 0x8 |

### 3.11 SpecialFolderConst（3 值）
| 属性 | 10 | 16 |
|---|---|---|
| WindowsFolder | 0 | 0x0 |
| SystemFolder | 1 | 0x1 |
| TemporaryFolder | 2 | 0x2 |

### 3.12 StandardStreamTypes（3 值）
| 属性 | 10 | 16 |
|---|---|---|
| StdIn | 0 | 0x0 |
| StdOut | 1 | 0x1 |
| StdErr | 2 | 0x2 |

### 3.13 Tristate（4 值）
| 属性 | 10 | 16 |
|---|---|---|
| TristateTrue | -1 | 0xFFFFFFFFFFFFFFFF |
| TristateFalse | 0 | 0x0 |
| TristateUseDefault | -2 | 0xFFFFFFFFFFFFFFFE |
| TristateMixed | -2 | 0xFFFFFFFFFFFFFFFE |

### 3.14 WshExecStatus（3 值）
| 属性 | 10 | 16 |
|---|---|---|
| WshRunning | 0 | 0x0 |
| WshFinished | 1 | 0x1 |
| WshFailed | 2 | 0x2 |

### 3.15 WshWindowStyle（6 值） `F935DC1F-1CF0-11D0-ADB9-00C04FD58A0B`
| 属性 | 10 | 16 |
|---|---|---|
| WshHide | 0 | 0x0 |
| WshNormalFocus | 1 | 0x1 |
| WshMinimizedFocus | 2 | 0x2 |
| WshMaximizedFocus | 3 | 0x3 |
| WshNormalNoFocus | 4 | 0x4 |
| WshMinimizedNoFocus | 6 | 0x6 |

## 4. VB6 惯用法画像（迁移语料对照）

```vb
Dim sh As New WshShell          ' 或 CreateObject("WScript.Shell")——名字常写作 WScript.Shell 的变量
sh.Run "notepad.exe", 1, False          ' WindowStyle/WaitOnReturn 可选
sh.RegRead "HKCU\Software\App\Version"  ' 注册表根直接路径（也支持 HKLM/HKU/…）
sh.ExpandEnvironmentStrings("%TEMP%")
Set lnk = sh.CreateShortcut("C:\x.lnk") : lnk.TargetPath = env : lnk.Save
Set env = sh.Environment("Process")     ' 索引属性取环境块（Process/User/System）
Set folders = sh.SpecialFolders("Desktop")

Dim net As New WshNetwork
net.MapNetworkDrive "U:", "\\srv\share", True, "user", "pwd"
Set drives = net.EnumNetworkDrives      ' WshCollection 平铺: [驱动,UNC,驱动,UNC…]
```

要点：
1. **`Popup` 返回值**（vbOK=1/vbCancel=2/vbAbort=3…）不在本 typelib 枚举——语料普遍直接判数字；`Type` 参数位组合（0/1/2/3 + 16/32/48 + 256/4096/8192/32768/65536）是 Win32 MessageBox 常量原样。
2. **`Run` 的 WindowStyle 枚举在本库 = `WshWindowStyle`**（§3：WshHide 0 / WshNormalFocus 1 / WshMinimizedFocus 2 / WshMaximizedFocus 3 / WshNormalNoFocus 4 / WshMinimizedNoFocus 6）；语料常直接写数字 0/1。
3. **`Exec` 才有 stdout**（`IWshExec.StdOut.ReadAll`——返回 `Scripting.TextStream`，这就是 §2.5 scrrun 混入组的实际用途）；`Run(wait=True)` 只给退出码。`Status/ExitCode/ProcessID/Terminate` 见 §2.4。
4. `RegRead` 返回 **Variant**（REG_SZ→String、REG_DWORD→Long、REG_BINARY→Byte()），C3 晚绑定路径的装箱正确性直接照 R6 线处理；`RegWrite` 的 Type 字符串 ("REG_SZ"/"REG_DWORD"/"REG_BINARY") 缺省 REG_SZ。
5. `Environment` 是**带索引的属性方法**（`sh.Environment("Process")("PATH")` 两级索引），interop DID 200——早绑定/晚绑定都常见，回归重点。
6. **WSH 1.0 `_Class` 接口族**（§1）：`IWshShell_Class` 等没有 Run 的新参数语义、RegRead 走旧路径写法——现代语料不会出现；但 VB4/5 老工程转来的引用若绑到 `IWshShell_Class`（CLSID {F935DC22}）要注意成员面差异。

## 5. C3 现状与路线建议

**现状**：无 native 实现（与 ADO/WinHttp 不同，`wshom` 在 C3 无任何专属处理痕迹；通用 IDispatch 晚绑定可消费）。

| 路线 | 判断 |
|---|---|
| A. 晚绑定真 COM（现状） | `CreateObject("WScript.Shell")` 双位注册稳定、Apartment 无碍。风险集中在：`Environment` 两级索引属性、`RegRead` Variant 三型回传、`Exec` 返回的 `WshExec` 上再取 `StdOut`(TextStream) 的**跨库链**（TextStream 若走 C3 内建 FSO 与真 scrrun 对象互认需验）。 |
| B. 早绑定 typelib | 引用 `{F935DC20-…} 1.0` 的 .vbp 语料存在时（wshom 在引用对话框里就叫 "Windows Script Host Object Model"），b847/b848/b850 线可把 §3 的 WshWindowStyle/WshExecStatus/SpecialFolderConst 折叠；**混入的 scrrun 枚举组（FileAttribute 等）与 ai/040 内建同名——早绑定引用 wshom 时注意常量来源歧义**（两套 GUID 相同，折叠结果一致，无冲突）。 |
| C. native 复刻（按需，性价比高） | `WshShell` 的多数能力 C3 已有**等价内建**（Run→Shell/WinExec、RegRead/Write→advapi32、ExpandEnvironmentStrings→kernel32、SpecialFolders→SHGetFolderPath、CreateShortcut→IShellLink 直调）。若为摆脱 wshom 依赖做"迷你 WshShell"，工作量≈一个 vb6com 文件；`WshNetwork` 的 MapNetworkDrive 等可用 WNetAddConnection2/4 直包。**建议只对高频语料做 C**，否则 A 已够。 |

**夹具建议**：`Run("cmd /c ver",0,True)` 退出码、`RegRead` REG_SZ/REG_DWORD 双型、`Environment("Process")("TEMP")` 二级索引、`ExpandEnvironmentStrings`、`CreateShortcut→Save→重载 TargetPath`（IShellLink 往返）。`Popup/MsgBox` 类交互式一律不进 CI。
## 6. 导注与勘误

1. **枚举"匿名组"与命名组是 tag/typedef 对**：`__MIDL___MIDL_itf_iwshom_0000_0000_0001`=`FileAttribute`、`…_0002`=`DriveTypeConst`、`…_0003`=`SpecialFolderConst`、`…_0004`=`StandardStreamTypes`、`…_0001_0016`=`WshWindowStyle`、`…_0001_0037`=`WshExecStatus`。登记常量表时取命名组，丢弃 `__MIDL_` 重复。
2. **scrrun 混入**：§2.5/§3 中 `FileSystemObject/Drive/File/Folder/TextStream/FileAttribute/DriveTypeConst/SpecialFolderConst/StandardStreamTypes/CompareMethod/IOMode/Tristate` 源自 typelib 的 `importlib scrrun`，**不是 wshom 自有**；GUID 与 ai/040 枚举的 Scripting 族一致。C3 的内置 FSO（vb6com_fso）与内建枚举表已覆盖它们，wshom 早绑定出现同名成员时不会产生第二套语义。
3. wshom 自有的对象只有 8 个接口族：Shell×3+_Class、Network×2+_Class、Shortcut×2、URLShortcut×2、Environment、Collection、Exec（§2.1–§2.4）。
4. `IWshShell_Class` GUID {41904400-BE18-…} 与 `IWshShell3` **同值**——WSH1.0 旧壳与 3 代接口在 interop 层撞名（typelib 里 `WshShell` coclass 的默认接口 IID 就用了这个 GUID 的历史别名），生成常量/接口表时以名字区分即可。
5. **`WScript` 全局对象面（Echo/Sleep/Arguments/CreateObject/Quit…）不在本库**，由 WSH 宿主提供；VB6 工程引用 wshom 后能用的只有 §1 的类。别把 `WScript.Echo` 当 wshom 成员实现。
6. `Popup` 的按钮/图标常量、`MsgBox` 型返回值：typelib 未提供枚举（§4-1），如需登记走 Win32 MessageBox 常量表。

---

*接口、类、枚举、GUID、DID、参数与默认值均为 wshom.ocx typelib 反射机械导出（2026-12-28，方法同 ai/113）；ProgID/CLSID/ThreadingModel 为注册表实测。原始行式 dump：`.build/wshom_enum/wshom_dump.txt`。*
