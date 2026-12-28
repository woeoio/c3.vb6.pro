# 113 - ADO 对象模型全量枚举（ADODB 2.8 / ADOX 2.8 / JRO 2.6 / RDS 2.8）

> 数据来源（非二手资料，全部本机抽取）：
> - 类型库：`C:\Program Files (x86)\Common Files\System\ado\msado28.tlb`（LIBID `{2A75196C-D9EB-4129-B803-931327F72D5C}` v2.8）、
>   `msadox28.tlb`（`{00000600-0000-0010-8000-00AA006D2EA4}` v2.8）、`msjro.dll`（`{AC3B8B4C-B6CA-11D1-9F31-00C04FC29D52}` v2.6）、`msador28.tlb`（`{00000300-0000-0010-8000-00AA006D2EA4}` v2.8）
> - 抽取方法：`oleaut32!LoadTypeLibEx`（REGISTER_NEVER，无副作用）→ .NET `TypeLibConverter` 生成互操作集 → 反射枚举全部接口/属性/方法/事件/枚举/成员常量与 GUID、DispId、参数默认值。
> - 校验：与 `adovbs.inc`（405 个 `Const`）对照，**共有 404 个常量取值 0 冲突**（另有 1 个 inc 独有、18 个 typelib 独有，见 §4）。
> - 生成脚本：`.build/ado_enum/dump_ado.ps1`（本机 `.build` 内，不入仓；数据行全部机械导出，未做人工誊写）。
>
> 用途：给 C3 的 b961 native ADO（`vb6forms_ado.c`）与后续 typelib 早绑定/常量折叠工作提供完整对象模型底座；也可作 VB6→C3 迁移语料的 ADO 覆盖面清单。

## 0. 库身份与注册表

| 项 | 值 |
|---|---|
| 库名（引用对话框） | Microsoft ActiveX Data Objects 2.8 Library |
| TypeLib GUID | `{2A75196C-D9EB-4129-B803-931327F72D5C}` 版本 2.8（历史 2.0/2.1/2.5/2.6/2.7 均随系统带 tlb） |
| VB6 工程引用（.vbp 行样式） | `Reference=*\{2A75196C-D9EB-4129-B803-931327F72D5C}\2.80\0\..\..\..\Program Files (x86)\Common Files\System\ado\msado28.tlb#0#-2147483648` |
| 运行时 DLL | `msado15.dll`（本机注册版本 6.x，即组件化 ADO；VB6 时代为 2.8） |
| 早期兄弟库 | ADOX 2.8 `msadox.dll`/`msadox28.tlb`（DDL/安全，见 §5）；JRO 2.6 `msjro.dll`（Jet 复制/压缩，见 §6）；RDS `msador28.tlb`/`msaddss.dll`（见 §6.3）；MSADOMD（OLAP MD，本库不含）；MSADR 远程数据服务（`msadrh15.dll`） |

可创建 ProgID（本机注册表实测，均映射同一 CLSID 族）：
| ProgID | CLSID | typelib CoClass | .6.0 别名已注册 |
|---|---|---|---|
| ADODB.Connection | {00000514-0000-0010-8000-00AA006D2EA4} | Connection | 是 |
| ADODB.Recordset | {00000535-0000-0010-8000-00AA006D2EA4} | Recordset | 是 |
| ADODB.Command | {00000507-0000-0010-8000-00AA006D2EA4} | Command | 是 |
| ADODB.Parameter | {0000050B-0000-0010-8000-00AA006D2EA4} | Parameter | 是 |
| ADODB.Stream | {00000566-0000-0010-8000-00AA006D2EA4} | Stream | 是 |
| ADODB.Record | {00000560-0000-0010-8000-00AA006D2EA4} | Record | 是 |
| ADODB.Error | {00000541-0000-0010-8000-00AA006D2EA4} | no CoClass in typelib | 是 |
| ADODB.ErrorLookup | {00000542-0000-0010-8000-00AA006D2EA4} | external service | 是 |

## 1. CoClass 总览（typelib 中定义的 6 个可创建类 + 注册表附加 2 个）

`New ADODB.Xxx` / `CreateObject("ADODB.Xxx")` 实际拿到的对象、默认接口与实现的接口族（接口继承展开见 §2 各节 BASE 行）：
| CoClass | CLSID | 默认接口 | 实现接口（继承展开） | VB6 创建 |
|---|---|---|---|---|
| CommandClass | {00000507-0000-0010-8000-00AA006D2EA4} | - | _Command,Command25,Command15,_ADO,Command | New Command / CreateObject("ADODB.Command") |
| ConnectionClass | {00000514-0000-0010-8000-00AA006D2EA4} | - | _Connection,Connection15,_ADO,Connection,ConnectionEvents_Event | New Connection / CreateObject("ADODB.Connection") |
| ParameterClass | {0000050B-0000-0010-8000-00AA006D2EA4} | - | _Parameter,_ADO,Parameter | New Parameter / CreateObject("ADODB.Parameter") |
| RecordClass | {00000560-0000-0010-8000-00AA006D2EA4} | - | _Record,_ADO,Record | New Record / CreateObject("ADODB.Record") |
| RecordsetClass | {00000535-0000-0010-8000-00AA006D2EA4} | - | _Recordset,Recordset21,Recordset20,Recordset15,_ADO,Recordset,RecordsetEvents_Event | New Recordset / CreateObject("ADODB.Recordset") |
| StreamClass | {00000566-0000-0010-8000-00AA006D2EA4} | - | _Stream,Stream | New Stream / CreateObject("ADODB.Stream") |

注: [default] 接口标志位于 CoClass TYPEATTR.impltypes 的 wImplFlags，互操作转换器不导出; VB6 早绑定按 `Dim x As New Xxx` 的 coclass 名取静态类型，本表 IMPL 列已含完整接口链。

## 2. 接口全成员（ADODB 2.8，44 个接口）

约定：每节 = 一个接口；`直接父接口` = 该接口在继承链上的直接父接口（transitive 已剪枝）；
`DID` = DispIdAttribute（仅部分成员在互操作生成时带出，未带 = 空）；
`[Optional Default=x]` = typelib 声明的可选参数与默认值（VARIANT 缺省常显示 `Default=Null`/`Empty`）；
类型名中 `ADODB.*` 为本库接口/枚举，`object` = VARIANT，`string` = BSTR，`Int32` = VB6 `Long`，`UInt16` = `Integer`。
接口族顺序：基础设施 → 集合/错误 → Connection 链 → Command 链 → Recordset 链 → Field 链 → Stream/Record → Construction（供 ADOX/RDS 等取底层行集/连接）→ 事件接口（ConnectionEvents/RecordsetEvents 族，即 VB6 里 `WithEvents` 能挂的两组事件源）。
### 2.1 _ADO
- GUID: `{00000534-0000-0010-8000-00AA006D2EA4}`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b961) |
|---|---|---|---|---|---|
| Properties | ADODB.Properties | R | 500 |  | Y |

### 2.2 _Collection
- GUID: `{00000512-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `IEnumerable`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b961) |
|---|---|---|---|---|---|
| Count | Int32 | R | 1 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b961) |
|---|---|---|---|---|
| GetEnumerator | Collections.IEnumerator |  | -4 | - |
| Refresh | Void |  | 2 | Y |

### 2.3 _DynaCollection
- GUID: `{00000513-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `_Collection`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b961) |
|---|---|---|---|---|---|
| Count | Int32 | R | 1 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b961) |
|---|---|---|---|---|
| GetEnumerator | Collections.IEnumerator |  | -4 | - |
| Refresh | Void |  | 2 | Y |
| Append | Void | Object Object[In MarshalAs=26] | 1610809344 | Y |
| Delete | Void | Object Index[In MarshalAs=27] | 1610809345 | Y |

### 2.4 Property
- GUID: `{00000503-0000-0010-8000-00AA006D2EA4}`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b961) |
|---|---|---|---|---|---|
| Value | Object | RW | 0 |  | Y |
| Name | String | R | 1610743810 |  | Y |
| Type | ADODB.DataTypeEnum | R | 1610743811 |  | Y |
| Attributes | Int32 | RW | 1610743812 |  | Y |

### 2.5 Properties
- GUID: `{00000504-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `_Collection`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b961) |
|---|---|---|---|---|---|
| Count | Int32 | R | 1 |  | Y |
| Item | ADODB.Property | R | 0 | Object Index[In MarshalAs=27] | Y |

| 方法 | 返回 | 参数 | DID | C3(b961) |
|---|---|---|---|---|
| GetEnumerator | Collections.IEnumerator |  | -4 | - |
| Refresh | Void |  | 2 | Y |

### 2.6 Error
- GUID: `{00000500-0000-0010-8000-00AA006D2EA4}`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b961) |
|---|---|---|---|---|---|
| Number | Int32 | R | 1 |  | Y |
| Source | String | R | 2 |  | Y |
| Description | String | R | 0 |  | Y |
| HelpFile | String | R | 3 |  | Y |
| HelpContext | Int32 | R | 4 |  | Y |
| SQLState | String | R | 5 |  | Y |
| NativeError | Int32 | R | 6 |  | Y |

### 2.7 Errors
- GUID: `{00000501-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `_Collection`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b961) |
|---|---|---|---|---|---|
| Count | Int32 | R | 1 |  | Y |
| Item | ADODB.Error | R | 0 | Object Index[In MarshalAs=27] | Y |

| 方法 | 返回 | 参数 | DID | C3(b961) |
|---|---|---|---|---|
| GetEnumerator | Collections.IEnumerator |  | -4 | - |
| Refresh | Void |  | 2 | Y |
| Clear | Void |  | 1610809345 | Y |

### 2.8 _Connection
- GUID: `{00000550-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `Connection15`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b961) |
|---|---|---|---|---|---|
| Properties | ADODB.Properties | R | 500 |  | Y |
| ConnectionString | String | RW | 0 |  | Y |
| CommandTimeout | Int32 | RW | 2 |  | Y |
| ConnectionTimeout | Int32 | RW | 3 |  | Y |
| Version | String | R | 4 |  | Y |
| Errors | ADODB.Errors | R | 11 |  | Y |
| DefaultDatabase | String | RW | 12 |  | Y |
| IsolationLevel | ADODB.IsolationLevelEnum | RW | 13 |  | - |
| Attributes | Int32 | RW | 14 |  | Y |
| CursorLocation | ADODB.CursorLocationEnum | RW | 15 |  | Y |
| Mode | ADODB.ConnectModeEnum | RW | 16 |  | Y |
| Provider | String | RW | 17 |  | Y |
| State | Int32 | R | 18 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b961) |
|---|---|---|---|---|
| Close | Void |  | 5 | Y |
| Execute | ADODB.Recordset | String CommandText[In MarshalAs=19]; Object& RecordsAffected[Out MarshalAs=27]; Int32 Options[In Optional Default=-1] | 6 | Y |
| BeginTrans | Int32 |  | 7 | Y |
| CommitTrans | Void |  | 8 | Y |
| RollbackTrans | Void |  | 9 | Y |
| Open | Void | String ConnectionString[In Optional Default=""]; String UserID[In Optional Default=""]; String Password[In Optional Default=""]; Int32 Options[In Optional Default=-1] | 10 | Y |
| OpenSchema | ADODB.Recordset | ADODB.SchemaEnum Schema[In]; Object Restrictions[In MarshalAs=27]; Object SchemaID[In MarshalAs=27] | 19 | - |
| Cancel | Void |  | 21 | Y |

### 2.9 Connection15
- GUID: `{00000515-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `_ADO`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b961) |
|---|---|---|---|---|---|
| Properties | ADODB.Properties | R | 500 |  | Y |
| ConnectionString | String | RW | 0 |  | Y |
| CommandTimeout | Int32 | RW | 2 |  | Y |
| ConnectionTimeout | Int32 | RW | 3 |  | Y |
| Version | String | R | 4 |  | Y |
| Errors | ADODB.Errors | R | 11 |  | Y |
| DefaultDatabase | String | RW | 12 |  | Y |
| IsolationLevel | ADODB.IsolationLevelEnum | RW | 13 |  | - |
| Attributes | Int32 | RW | 14 |  | Y |
| CursorLocation | ADODB.CursorLocationEnum | RW | 15 |  | Y |
| Mode | ADODB.ConnectModeEnum | RW | 16 |  | Y |
| Provider | String | RW | 17 |  | Y |
| State | Int32 | R | 18 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b961) |
|---|---|---|---|---|
| Close | Void |  | 5 | Y |
| Execute | ADODB.Recordset | String CommandText[In MarshalAs=19]; Object& RecordsAffected[Out MarshalAs=27]; Int32 Options[In Optional Default=-1] | 6 | Y |
| BeginTrans | Int32 |  | 7 | Y |
| CommitTrans | Void |  | 8 | Y |
| RollbackTrans | Void |  | 9 | Y |
| Open | Void | String ConnectionString[In Optional Default=""]; String UserID[In Optional Default=""]; String Password[In Optional Default=""]; Int32 Options[In Optional Default=-1] | 10 | Y |
| OpenSchema | ADODB.Recordset | ADODB.SchemaEnum Schema[In]; Object Restrictions[In MarshalAs=27]; Object SchemaID[In MarshalAs=27] | 19 | - |

### 2.10 Connection
- GUID: `{00000550-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `_Connection`, `ConnectionEvents_Event`

### 2.11 ConnectionEventsVt
- GUID: `{00000402-0000-0010-8000-00AA006D2EA4}`

| 方法 | 返回 | 参数 | DID | C3(b961) |
|---|---|---|---|---|
| InfoMessage | Void | ADODB.Error pError[In MarshalAs=28]; ADODB.EventStatusEnum& adStatus[In Out]; ADODB.Connection pConnection[In MarshalAs=28] |  | - |
| BeginTransComplete | Void | Int32 TransactionLevel[In]; ADODB.Error pError[In MarshalAs=28]; ADODB.EventStatusEnum& adStatus[In Out]; ADODB.Connection pConnection[In MarshalAs=28] |  | - |
| CommitTransComplete | Void | ADODB.Error pError[In MarshalAs=28]; ADODB.EventStatusEnum& adStatus[In Out]; ADODB.Connection pConnection[In MarshalAs=28] |  | - |
| RollbackTransComplete | Void | ADODB.Error pError[In MarshalAs=28]; ADODB.EventStatusEnum& adStatus[In Out]; ADODB.Connection pConnection[In MarshalAs=28] |  | - |
| WillExecute | Void | String& Source[In Out MarshalAs=19]; ADODB.CursorTypeEnum& CursorType[In Out]; ADODB.LockTypeEnum& LockType[In Out]; Int32& Options[In Out]; ADODB.EventStatusEnum& adStatus[In Out]; ADODB.Command pCommand[In MarshalAs=28]; ADODB.Recordset pRecordset[In MarshalAs=28]; ADODB.Connection pConnection[In MarshalAs=28] |  | - |
| ExecuteComplete | Void | Int32 RecordsAffected[In]; ADODB.Error pError[In MarshalAs=28]; ADODB.EventStatusEnum& adStatus[In Out]; ADODB.Command pCommand[In MarshalAs=28]; ADODB.Recordset pRecordset[In MarshalAs=28]; ADODB.Connection pConnection[In MarshalAs=28] |  | - |
| WillConnect | Void | String& ConnectionString[In Out MarshalAs=19]; String& UserID[In Out MarshalAs=19]; String& Password[In Out MarshalAs=19]; Int32& Options[In Out]; ADODB.EventStatusEnum& adStatus[In Out]; ADODB.Connection pConnection[In MarshalAs=28] |  | - |
| ConnectComplete | Void | ADODB.Error pError[In MarshalAs=28]; ADODB.EventStatusEnum& adStatus[In Out]; ADODB.Connection pConnection[In MarshalAs=28] |  | - |
| Disconnect | Void | ADODB.EventStatusEnum& adStatus[In Out]; ADODB.Connection pConnection[In MarshalAs=28] |  | - |

### 2.12 ConnectionEvents
- GUID: `{00000400-0000-0010-8000-00AA006D2EA4}`

| 方法 | 返回 | 参数 | DID | C3(b961) |
|---|---|---|---|---|
| InfoMessage | Void | ADODB.Error pError[In MarshalAs=28]; ADODB.EventStatusEnum& adStatus[In Out]; ADODB.Connection pConnection[In MarshalAs=28] | 0 | - |
| BeginTransComplete | Void | Int32 TransactionLevel[In]; ADODB.Error pError[In MarshalAs=28]; ADODB.EventStatusEnum& adStatus[In Out]; ADODB.Connection pConnection[In MarshalAs=28] | 1 | - |
| CommitTransComplete | Void | ADODB.Error pError[In MarshalAs=28]; ADODB.EventStatusEnum& adStatus[In Out]; ADODB.Connection pConnection[In MarshalAs=28] | 3 | - |
| RollbackTransComplete | Void | ADODB.Error pError[In MarshalAs=28]; ADODB.EventStatusEnum& adStatus[In Out]; ADODB.Connection pConnection[In MarshalAs=28] | 2 | - |
| WillExecute | Void | String& Source[In Out MarshalAs=19]; ADODB.CursorTypeEnum& CursorType[In Out]; ADODB.LockTypeEnum& LockType[In Out]; Int32& Options[In Out]; ADODB.EventStatusEnum& adStatus[In Out]; ADODB.Command pCommand[In MarshalAs=28]; ADODB.Recordset pRecordset[In MarshalAs=28]; ADODB.Connection pConnection[In MarshalAs=28] | 4 | - |
| ExecuteComplete | Void | Int32 RecordsAffected[In]; ADODB.Error pError[In MarshalAs=28]; ADODB.EventStatusEnum& adStatus[In Out]; ADODB.Command pCommand[In MarshalAs=28]; ADODB.Recordset pRecordset[In MarshalAs=28]; ADODB.Connection pConnection[In MarshalAs=28] | 5 | - |
| WillConnect | Void | String& ConnectionString[In Out MarshalAs=19]; String& UserID[In Out MarshalAs=19]; String& Password[In Out MarshalAs=19]; Int32& Options[In Out]; ADODB.EventStatusEnum& adStatus[In Out]; ADODB.Connection pConnection[In MarshalAs=28] | 6 | - |
| ConnectComplete | Void | ADODB.Error pError[In MarshalAs=28]; ADODB.EventStatusEnum& adStatus[In Out]; ADODB.Connection pConnection[In MarshalAs=28] | 7 | - |
| Disconnect | Void | ADODB.EventStatusEnum& adStatus[In Out]; ADODB.Connection pConnection[In MarshalAs=28] | 8 | - |

### 2.13 ConnectionEvents_Event
- 事件: InfoMessage (ADODB.ConnectionEvents_InfoMessageEventHandler), BeginTransComplete (ADODB.ConnectionEvents_BeginTransCompleteEventHandler), CommitTransComplete (ADODB.ConnectionEvents_CommitTransCompleteEventHandler), RollbackTransComplete (ADODB.ConnectionEvents_RollbackTransCompleteEventHandler), WillExecute (ADODB.ConnectionEvents_WillExecuteEventHandler), ExecuteComplete (ADODB.ConnectionEvents_ExecuteCompleteEventHandler), WillConnect (ADODB.ConnectionEvents_WillConnectEventHandler), ConnectComplete (ADODB.ConnectionEvents_ConnectCompleteEventHandler), Disconnect (ADODB.ConnectionEvents_DisconnectEventHandler)

| 方法 | 返回 | 参数 | DID | C3(b961) |
|---|---|---|---|---|
| add_InfoMessage | Void | ADODB.ConnectionEvents_InfoMessageEventHandler [] |  | - |
| remove_InfoMessage | Void | ADODB.ConnectionEvents_InfoMessageEventHandler [] |  | - |
| add_BeginTransComplete | Void | ADODB.ConnectionEvents_BeginTransCompleteEventHandler [] |  | - |
| remove_BeginTransComplete | Void | ADODB.ConnectionEvents_BeginTransCompleteEventHandler [] |  | - |
| add_CommitTransComplete | Void | ADODB.ConnectionEvents_CommitTransCompleteEventHandler [] |  | - |
| remove_CommitTransComplete | Void | ADODB.ConnectionEvents_CommitTransCompleteEventHandler [] |  | - |
| add_RollbackTransComplete | Void | ADODB.ConnectionEvents_RollbackTransCompleteEventHandler [] |  | - |
| remove_RollbackTransComplete | Void | ADODB.ConnectionEvents_RollbackTransCompleteEventHandler [] |  | - |
| add_WillExecute | Void | ADODB.ConnectionEvents_WillExecuteEventHandler [] |  | - |
| remove_WillExecute | Void | ADODB.ConnectionEvents_WillExecuteEventHandler [] |  | - |
| add_ExecuteComplete | Void | ADODB.ConnectionEvents_ExecuteCompleteEventHandler [] |  | - |
| remove_ExecuteComplete | Void | ADODB.ConnectionEvents_ExecuteCompleteEventHandler [] |  | - |
| add_WillConnect | Void | ADODB.ConnectionEvents_WillConnectEventHandler [] |  | - |
| remove_WillConnect | Void | ADODB.ConnectionEvents_WillConnectEventHandler [] |  | - |
| add_ConnectComplete | Void | ADODB.ConnectionEvents_ConnectCompleteEventHandler [] |  | - |
| remove_ConnectComplete | Void | ADODB.ConnectionEvents_ConnectCompleteEventHandler [] |  | - |
| add_Disconnect | Void | ADODB.ConnectionEvents_DisconnectEventHandler [] |  | - |
| remove_Disconnect | Void | ADODB.ConnectionEvents_DisconnectEventHandler [] |  | - |

### 2.14 _Command
- GUID: `{B08400BD-F9D1-4D02-B856-71D5DBA123E9}`
- 直接父接口: `Command25`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b961) |
|---|---|---|---|---|---|
| Properties | ADODB.Properties | R | 500 |  | Y |
| ActiveConnection | ADODB.Connection | RW | 1 |  | Y |
| CommandText | String | RW | 2 |  | Y |
| CommandTimeout | Int32 | RW | 3 |  | Y |
| Prepared | Boolean | RW | 4 |  | Y |
| Parameters | ADODB.Parameters | R | 0 |  | Y |
| CommandType | ADODB.CommandTypeEnum | RW | 7 |  | Y |
| Name | String | RW | 8 |  | Y |
| State | Int32 | R | 9 |  | Y |
| CommandStream | Object | RW | 11 |  | - |
| Dialect | String | RW | 12 |  | - |
| NamedParameters | Boolean | RW | 13 |  | - |

| 方法 | 返回 | 参数 | DID | C3(b961) |
|---|---|---|---|---|
| let_ActiveConnection | Void | Object ppvObject[In MarshalAs=27] | 1 | - |
| Execute | ADODB.Recordset | Object& RecordsAffected[Out MarshalAs=27]; Object& Parameters[In MarshalAs=27]; Int32 Options[In Optional Default=-1] | 5 | Y |
| CreateParameter | ADODB.Parameter | String Name[In Optional Default=""]; ADODB.DataTypeEnum Type[In Optional Default=0]; ADODB.ParameterDirectionEnum Direction[In Optional Default=1]; Int32 Size[In Optional Default=0]; Object Value[In MarshalAs=27] | 6 | Y |
| Cancel | Void |  | 10 | Y |

### 2.15 Command15
- GUID: `{00000508-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `_ADO`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b961) |
|---|---|---|---|---|---|
| Properties | ADODB.Properties | R | 500 |  | Y |
| ActiveConnection | ADODB.Connection | RW | 1 |  | Y |
| CommandText | String | RW | 2 |  | Y |
| CommandTimeout | Int32 | RW | 3 |  | Y |
| Prepared | Boolean | RW | 4 |  | Y |
| Parameters | ADODB.Parameters | R | 0 |  | Y |
| CommandType | ADODB.CommandTypeEnum | RW | 7 |  | Y |
| Name | String | RW | 8 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b961) |
|---|---|---|---|---|
| let_ActiveConnection | Void | Object ppvObject[In MarshalAs=27] | 1 | - |
| Execute | ADODB.Recordset | Object& RecordsAffected[Out MarshalAs=27]; Object& Parameters[In MarshalAs=27]; Int32 Options[In Optional Default=-1] | 5 | Y |
| CreateParameter | ADODB.Parameter | String Name[In Optional Default=""]; ADODB.DataTypeEnum Type[In Optional Default=0]; ADODB.ParameterDirectionEnum Direction[In Optional Default=1]; Int32 Size[In Optional Default=0]; Object Value[In MarshalAs=27] | 6 | Y |

### 2.16 Command25
- GUID: `{0000054E-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `Command15`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b961) |
|---|---|---|---|---|---|
| Properties | ADODB.Properties | R | 500 |  | Y |
| ActiveConnection | ADODB.Connection | RW | 1 |  | Y |
| CommandText | String | RW | 2 |  | Y |
| CommandTimeout | Int32 | RW | 3 |  | Y |
| Prepared | Boolean | RW | 4 |  | Y |
| Parameters | ADODB.Parameters | R | 0 |  | Y |
| CommandType | ADODB.CommandTypeEnum | RW | 7 |  | Y |
| Name | String | RW | 8 |  | Y |
| State | Int32 | R | 9 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b961) |
|---|---|---|---|---|
| let_ActiveConnection | Void | Object ppvObject[In MarshalAs=27] | 1 | - |
| Execute | ADODB.Recordset | Object& RecordsAffected[Out MarshalAs=27]; Object& Parameters[In MarshalAs=27]; Int32 Options[In Optional Default=-1] | 5 | Y |
| CreateParameter | ADODB.Parameter | String Name[In Optional Default=""]; ADODB.DataTypeEnum Type[In Optional Default=0]; ADODB.ParameterDirectionEnum Direction[In Optional Default=1]; Int32 Size[In Optional Default=0]; Object Value[In MarshalAs=27] | 6 | Y |
| Cancel | Void |  | 10 | Y |

### 2.17 Command
- GUID: `{B08400BD-F9D1-4D02-B856-71D5DBA123E9}`
- 直接父接口: `_Command`

### 2.18 _Recordset
- GUID: `{00000556-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `Recordset21`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b961) |
|---|---|---|---|---|---|
| Properties | ADODB.Properties | R | 500 |  | Y |
| AbsolutePosition | ADODB.PositionEnum_Param | RW | 1000 |  | Y |
| ActiveConnection | Object | RW | 1001 |  | Y |
| BOF | Boolean | R | 1002 |  | Y |
| Bookmark | Object | RW | 1003 |  | Y |
| CacheSize | Int32 | RW | 1004 |  | - |
| CursorType | ADODB.CursorTypeEnum | RW | 1005 |  | Y |
| EOF | Boolean | R | 1006 |  | Y |
| Fields | ADODB.Fields | R | 0 |  | Y |
| LockType | ADODB.LockTypeEnum | RW | 1008 |  | Y |
| MaxRecords | Int32 | RW | 1009 |  | Y |
| RecordCount | Int32 | R | 1010 |  | Y |
| Source | Object | RW | 1011 |  | Y |
| AbsolutePage | ADODB.PositionEnum_Param | RW | 1047 |  | Y |
| EditMode | ADODB.EditModeEnum | R | 1026 |  | Y |
| Filter | Object | RW | 1030 |  | Y |
| PageCount | Int32 | R | 1050 |  | Y |
| PageSize | Int32 | RW | 1048 |  | Y |
| Sort | String | RW | 1031 |  | Y |
| Status | Int32 | R | 1029 |  | Y |
| State | Int32 | R | 1054 |  | Y |
| CursorLocation | ADODB.CursorLocationEnum | RW | 1051 |  | Y |
| Collect | Object | RW | -8 | Object Index[In MarshalAs=27] | - |
| MarshalOptions | ADODB.MarshalOptionsEnum | RW | 1053 |  | - |
| DataSource | Object | RW | 1056 |  | - |
| ActiveCommand | Object | R | 1061 |  | - |
| StayInSync | Boolean | RW | 1063 |  | - |
| DataMember | String | RW | 1064 |  | - |
| Index | String | RW | 1067 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b961) |
|---|---|---|---|---|
| let_ActiveConnection | Void | Object pvar[In MarshalAs=27] | 1001 | - |
| let_Source | Void | String pvSource[In MarshalAs=19] | 1011 | - |
| AddNew | Void | Object FieldList[In MarshalAs=27]; Object Values[In MarshalAs=27] | 1012 | Y |
| CancelUpdate | Void |  | 1013 | Y |
| Close | Void |  | 1014 | Y |
| Delete | Void | ADODB.AffectEnum AffectRecords[In Optional Default=1] | 1015 | Y |
| GetRows | Object | Int32 Rows[In Optional Default=-1]; Object Start[In MarshalAs=27]; Object Fields[In MarshalAs=27] | 1016 | - |
| Move | Void | Int32 NumRecords[In]; Object Start[In MarshalAs=27] | 1017 | Y |
| MoveNext | Void |  | 1018 | Y |
| MovePrevious | Void |  | 1019 | Y |
| MoveFirst | Void |  | 1020 | Y |
| MoveLast | Void |  | 1021 | Y |
| Open | Void | Object Source[In MarshalAs=27]; Object ActiveConnection[In MarshalAs=27]; ADODB.CursorTypeEnum CursorType[In Optional Default=-1]; ADODB.LockTypeEnum LockType[In Optional Default=-1]; Int32 Options[In Optional Default=-1] | 1022 | Y |
| Requery | Void | Int32 Options[In Optional Default=-1] | 1023 | Y |
| _xResync | Void | ADODB.AffectEnum AffectRecords[In Optional Default=3] | 1610809378 | - |
| Update | Void | Object Fields[In MarshalAs=27]; Object Values[In MarshalAs=27] | 1025 | Y |
| _xClone | ADODB.Recordset |  | 1610809392 | - |
| UpdateBatch | Void | ADODB.AffectEnum AffectRecords[In Optional Default=3] | 1035 | Y |
| CancelBatch | Void | ADODB.AffectEnum AffectRecords[In Optional Default=3] | 1049 | - |
| NextRecordset | ADODB.Recordset | Object& RecordsAffected[Out MarshalAs=27] | 1052 | Y |
| Supports | Boolean | ADODB.CursorOptionEnum CursorOptions[In] | 1036 | Y |
| Find | Void | String Criteria[In MarshalAs=19]; Int32 SkipRecords[In Optional Default=0]; ADODB.SearchDirectionEnum SearchDirection[In Optional Default=1]; Object Start[In MarshalAs=27] | 1058 | Y |
| Cancel | Void |  | 1055 | Y |
| _xSave | Void | String FileName[In Optional Default=""]; ADODB.PersistFormatEnum PersistFormat[In Optional Default=0] | 1610874883 | - |
| GetString | String | ADODB.StringFormatEnum StringFormat[In Optional Default=2]; Int32 NumRows[In Optional Default=-1]; String ColumnDelimeter[In Optional Default=""]; String RowDelimeter[In Optional Default=""]; String NullExpr[In Optional Default=""] | 1062 | Y |
| CompareBookmarks | ADODB.CompareEnum | Object Bookmark1[In MarshalAs=27]; Object Bookmark2[In MarshalAs=27] | 1065 | - |
| Clone | ADODB.Recordset | ADODB.LockTypeEnum LockType[In Optional Default=-1] | 1034 | Y |
| Resync | Void | ADODB.AffectEnum AffectRecords[In Optional Default=3]; ADODB.ResyncEnum ResyncValues[In Optional Default=2] | 1024 | Y |
| Seek | Void | Object KeyValues[In MarshalAs=27]; ADODB.SeekEnum SeekOption[In Optional Default=1] | 1066 | Y |
| Save | Void | Object Destination[In MarshalAs=27]; ADODB.PersistFormatEnum PersistFormat[In Optional Default=0] | 1057 | - |

### 2.19 Recordset15
- GUID: `{0000050E-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `_ADO`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b961) |
|---|---|---|---|---|---|
| Properties | ADODB.Properties | R | 500 |  | Y |
| AbsolutePosition | ADODB.PositionEnum_Param | RW | 1000 |  | Y |
| ActiveConnection | Object | RW | 1001 |  | Y |
| BOF | Boolean | R | 1002 |  | Y |
| Bookmark | Object | RW | 1003 |  | Y |
| CacheSize | Int32 | RW | 1004 |  | - |
| CursorType | ADODB.CursorTypeEnum | RW | 1005 |  | Y |
| EOF | Boolean | R | 1006 |  | Y |
| Fields | ADODB.Fields | R | 0 |  | Y |
| LockType | ADODB.LockTypeEnum | RW | 1008 |  | Y |
| MaxRecords | Int32 | RW | 1009 |  | Y |
| RecordCount | Int32 | R | 1010 |  | Y |
| Source | Object | RW | 1011 |  | Y |
| AbsolutePage | ADODB.PositionEnum_Param | RW | 1047 |  | Y |
| EditMode | ADODB.EditModeEnum | R | 1026 |  | Y |
| Filter | Object | RW | 1030 |  | Y |
| PageCount | Int32 | R | 1050 |  | Y |
| PageSize | Int32 | RW | 1048 |  | Y |
| Sort | String | RW | 1031 |  | Y |
| Status | Int32 | R | 1029 |  | Y |
| State | Int32 | R | 1054 |  | Y |
| CursorLocation | ADODB.CursorLocationEnum | RW | 1051 |  | Y |
| Collect | Object | RW | -8 | Object Index[In MarshalAs=27] | - |
| MarshalOptions | ADODB.MarshalOptionsEnum | RW | 1053 |  | - |

| 方法 | 返回 | 参数 | DID | C3(b961) |
|---|---|---|---|---|
| let_ActiveConnection | Void | Object pvar[In MarshalAs=27] | 1001 | - |
| let_Source | Void | String pvSource[In MarshalAs=19] | 1011 | - |
| AddNew | Void | Object FieldList[In MarshalAs=27]; Object Values[In MarshalAs=27] | 1012 | Y |
| CancelUpdate | Void |  | 1013 | Y |
| Close | Void |  | 1014 | Y |
| Delete | Void | ADODB.AffectEnum AffectRecords[In Optional Default=1] | 1015 | Y |
| GetRows | Object | Int32 Rows[In Optional Default=-1]; Object Start[In MarshalAs=27]; Object Fields[In MarshalAs=27] | 1016 | - |
| Move | Void | Int32 NumRecords[In]; Object Start[In MarshalAs=27] | 1017 | Y |
| MoveNext | Void |  | 1018 | Y |
| MovePrevious | Void |  | 1019 | Y |
| MoveFirst | Void |  | 1020 | Y |
| MoveLast | Void |  | 1021 | Y |
| Open | Void | Object Source[In MarshalAs=27]; Object ActiveConnection[In MarshalAs=27]; ADODB.CursorTypeEnum CursorType[In Optional Default=-1]; ADODB.LockTypeEnum LockType[In Optional Default=-1]; Int32 Options[In Optional Default=-1] | 1022 | Y |
| Requery | Void | Int32 Options[In Optional Default=-1] | 1023 | Y |
| _xResync | Void | ADODB.AffectEnum AffectRecords[In Optional Default=3] | 1610809378 | - |
| Update | Void | Object Fields[In MarshalAs=27]; Object Values[In MarshalAs=27] | 1025 | Y |
| _xClone | ADODB.Recordset |  | 1610809392 | - |
| UpdateBatch | Void | ADODB.AffectEnum AffectRecords[In Optional Default=3] | 1035 | Y |
| CancelBatch | Void | ADODB.AffectEnum AffectRecords[In Optional Default=3] | 1049 | - |
| NextRecordset | ADODB.Recordset | Object& RecordsAffected[Out MarshalAs=27] | 1052 | Y |
| Supports | Boolean | ADODB.CursorOptionEnum CursorOptions[In] | 1036 | Y |
| Find | Void | String Criteria[In MarshalAs=19]; Int32 SkipRecords[In Optional Default=0]; ADODB.SearchDirectionEnum SearchDirection[In Optional Default=1]; Object Start[In MarshalAs=27] | 1058 | Y |

### 2.20 Recordset20
- GUID: `{0000054F-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `Recordset15`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b961) |
|---|---|---|---|---|---|
| Properties | ADODB.Properties | R | 500 |  | Y |
| AbsolutePosition | ADODB.PositionEnum_Param | RW | 1000 |  | Y |
| ActiveConnection | Object | RW | 1001 |  | Y |
| BOF | Boolean | R | 1002 |  | Y |
| Bookmark | Object | RW | 1003 |  | Y |
| CacheSize | Int32 | RW | 1004 |  | - |
| CursorType | ADODB.CursorTypeEnum | RW | 1005 |  | Y |
| EOF | Boolean | R | 1006 |  | Y |
| Fields | ADODB.Fields | R | 0 |  | Y |
| LockType | ADODB.LockTypeEnum | RW | 1008 |  | Y |
| MaxRecords | Int32 | RW | 1009 |  | Y |
| RecordCount | Int32 | R | 1010 |  | Y |
| Source | Object | RW | 1011 |  | Y |
| AbsolutePage | ADODB.PositionEnum_Param | RW | 1047 |  | Y |
| EditMode | ADODB.EditModeEnum | R | 1026 |  | Y |
| Filter | Object | RW | 1030 |  | Y |
| PageCount | Int32 | R | 1050 |  | Y |
| PageSize | Int32 | RW | 1048 |  | Y |
| Sort | String | RW | 1031 |  | Y |
| Status | Int32 | R | 1029 |  | Y |
| State | Int32 | R | 1054 |  | Y |
| CursorLocation | ADODB.CursorLocationEnum | RW | 1051 |  | Y |
| Collect | Object | RW | -8 | Object Index[In MarshalAs=27] | - |
| MarshalOptions | ADODB.MarshalOptionsEnum | RW | 1053 |  | - |
| DataSource | Object | RW | 1056 |  | - |
| ActiveCommand | Object | R | 1061 |  | - |
| StayInSync | Boolean | RW | 1063 |  | - |
| DataMember | String | RW | 1064 |  | - |

| 方法 | 返回 | 参数 | DID | C3(b961) |
|---|---|---|---|---|
| let_ActiveConnection | Void | Object pvar[In MarshalAs=27] | 1001 | - |
| let_Source | Void | String pvSource[In MarshalAs=19] | 1011 | - |
| AddNew | Void | Object FieldList[In MarshalAs=27]; Object Values[In MarshalAs=27] | 1012 | Y |
| CancelUpdate | Void |  | 1013 | Y |
| Close | Void |  | 1014 | Y |
| Delete | Void | ADODB.AffectEnum AffectRecords[In Optional Default=1] | 1015 | Y |
| GetRows | Object | Int32 Rows[In Optional Default=-1]; Object Start[In MarshalAs=27]; Object Fields[In MarshalAs=27] | 1016 | - |
| Move | Void | Int32 NumRecords[In]; Object Start[In MarshalAs=27] | 1017 | Y |
| MoveNext | Void |  | 1018 | Y |
| MovePrevious | Void |  | 1019 | Y |
| MoveFirst | Void |  | 1020 | Y |
| MoveLast | Void |  | 1021 | Y |
| Open | Void | Object Source[In MarshalAs=27]; Object ActiveConnection[In MarshalAs=27]; ADODB.CursorTypeEnum CursorType[In Optional Default=-1]; ADODB.LockTypeEnum LockType[In Optional Default=-1]; Int32 Options[In Optional Default=-1] | 1022 | Y |
| Requery | Void | Int32 Options[In Optional Default=-1] | 1023 | Y |
| _xResync | Void | ADODB.AffectEnum AffectRecords[In Optional Default=3] | 1610809378 | - |
| Update | Void | Object Fields[In MarshalAs=27]; Object Values[In MarshalAs=27] | 1025 | Y |
| _xClone | ADODB.Recordset |  | 1610809392 | - |
| UpdateBatch | Void | ADODB.AffectEnum AffectRecords[In Optional Default=3] | 1035 | Y |
| CancelBatch | Void | ADODB.AffectEnum AffectRecords[In Optional Default=3] | 1049 | - |
| NextRecordset | ADODB.Recordset | Object& RecordsAffected[Out MarshalAs=27] | 1052 | Y |
| Supports | Boolean | ADODB.CursorOptionEnum CursorOptions[In] | 1036 | Y |
| Find | Void | String Criteria[In MarshalAs=19]; Int32 SkipRecords[In Optional Default=0]; ADODB.SearchDirectionEnum SearchDirection[In Optional Default=1]; Object Start[In MarshalAs=27] | 1058 | Y |
| Cancel | Void |  | 1055 | Y |
| _xSave | Void | String FileName[In Optional Default=""]; ADODB.PersistFormatEnum PersistFormat[In Optional Default=0] | 1610874883 | - |
| GetString | String | ADODB.StringFormatEnum StringFormat[In Optional Default=2]; Int32 NumRows[In Optional Default=-1]; String ColumnDelimeter[In Optional Default=""]; String RowDelimeter[In Optional Default=""]; String NullExpr[In Optional Default=""] | 1062 | Y |
| CompareBookmarks | ADODB.CompareEnum | Object Bookmark1[In MarshalAs=27]; Object Bookmark2[In MarshalAs=27] | 1065 | - |
| Clone | ADODB.Recordset | ADODB.LockTypeEnum LockType[In Optional Default=-1] | 1034 | Y |
| Resync | Void | ADODB.AffectEnum AffectRecords[In Optional Default=3]; ADODB.ResyncEnum ResyncValues[In Optional Default=2] | 1024 | Y |

### 2.21 Recordset21
- GUID: `{00000555-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `Recordset20`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b961) |
|---|---|---|---|---|---|
| Properties | ADODB.Properties | R | 500 |  | Y |
| AbsolutePosition | ADODB.PositionEnum_Param | RW | 1000 |  | Y |
| ActiveConnection | Object | RW | 1001 |  | Y |
| BOF | Boolean | R | 1002 |  | Y |
| Bookmark | Object | RW | 1003 |  | Y |
| CacheSize | Int32 | RW | 1004 |  | - |
| CursorType | ADODB.CursorTypeEnum | RW | 1005 |  | Y |
| EOF | Boolean | R | 1006 |  | Y |
| Fields | ADODB.Fields | R | 0 |  | Y |
| LockType | ADODB.LockTypeEnum | RW | 1008 |  | Y |
| MaxRecords | Int32 | RW | 1009 |  | Y |
| RecordCount | Int32 | R | 1010 |  | Y |
| Source | Object | RW | 1011 |  | Y |
| AbsolutePage | ADODB.PositionEnum_Param | RW | 1047 |  | Y |
| EditMode | ADODB.EditModeEnum | R | 1026 |  | Y |
| Filter | Object | RW | 1030 |  | Y |
| PageCount | Int32 | R | 1050 |  | Y |
| PageSize | Int32 | RW | 1048 |  | Y |
| Sort | String | RW | 1031 |  | Y |
| Status | Int32 | R | 1029 |  | Y |
| State | Int32 | R | 1054 |  | Y |
| CursorLocation | ADODB.CursorLocationEnum | RW | 1051 |  | Y |
| Collect | Object | RW | -8 | Object Index[In MarshalAs=27] | - |
| MarshalOptions | ADODB.MarshalOptionsEnum | RW | 1053 |  | - |
| DataSource | Object | RW | 1056 |  | - |
| ActiveCommand | Object | R | 1061 |  | - |
| StayInSync | Boolean | RW | 1063 |  | - |
| DataMember | String | RW | 1064 |  | - |
| Index | String | RW | 1067 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b961) |
|---|---|---|---|---|
| let_ActiveConnection | Void | Object pvar[In MarshalAs=27] | 1001 | - |
| let_Source | Void | String pvSource[In MarshalAs=19] | 1011 | - |
| AddNew | Void | Object FieldList[In MarshalAs=27]; Object Values[In MarshalAs=27] | 1012 | Y |
| CancelUpdate | Void |  | 1013 | Y |
| Close | Void |  | 1014 | Y |
| Delete | Void | ADODB.AffectEnum AffectRecords[In Optional Default=1] | 1015 | Y |
| GetRows | Object | Int32 Rows[In Optional Default=-1]; Object Start[In MarshalAs=27]; Object Fields[In MarshalAs=27] | 1016 | - |
| Move | Void | Int32 NumRecords[In]; Object Start[In MarshalAs=27] | 1017 | Y |
| MoveNext | Void |  | 1018 | Y |
| MovePrevious | Void |  | 1019 | Y |
| MoveFirst | Void |  | 1020 | Y |
| MoveLast | Void |  | 1021 | Y |
| Open | Void | Object Source[In MarshalAs=27]; Object ActiveConnection[In MarshalAs=27]; ADODB.CursorTypeEnum CursorType[In Optional Default=-1]; ADODB.LockTypeEnum LockType[In Optional Default=-1]; Int32 Options[In Optional Default=-1] | 1022 | Y |
| Requery | Void | Int32 Options[In Optional Default=-1] | 1023 | Y |
| _xResync | Void | ADODB.AffectEnum AffectRecords[In Optional Default=3] | 1610809378 | - |
| Update | Void | Object Fields[In MarshalAs=27]; Object Values[In MarshalAs=27] | 1025 | Y |
| _xClone | ADODB.Recordset |  | 1610809392 | - |
| UpdateBatch | Void | ADODB.AffectEnum AffectRecords[In Optional Default=3] | 1035 | Y |
| CancelBatch | Void | ADODB.AffectEnum AffectRecords[In Optional Default=3] | 1049 | - |
| NextRecordset | ADODB.Recordset | Object& RecordsAffected[Out MarshalAs=27] | 1052 | Y |
| Supports | Boolean | ADODB.CursorOptionEnum CursorOptions[In] | 1036 | Y |
| Find | Void | String Criteria[In MarshalAs=19]; Int32 SkipRecords[In Optional Default=0]; ADODB.SearchDirectionEnum SearchDirection[In Optional Default=1]; Object Start[In MarshalAs=27] | 1058 | Y |
| Cancel | Void |  | 1055 | Y |
| _xSave | Void | String FileName[In Optional Default=""]; ADODB.PersistFormatEnum PersistFormat[In Optional Default=0] | 1610874883 | - |
| GetString | String | ADODB.StringFormatEnum StringFormat[In Optional Default=2]; Int32 NumRows[In Optional Default=-1]; String ColumnDelimeter[In Optional Default=""]; String RowDelimeter[In Optional Default=""]; String NullExpr[In Optional Default=""] | 1062 | Y |
| CompareBookmarks | ADODB.CompareEnum | Object Bookmark1[In MarshalAs=27]; Object Bookmark2[In MarshalAs=27] | 1065 | - |
| Clone | ADODB.Recordset | ADODB.LockTypeEnum LockType[In Optional Default=-1] | 1034 | Y |
| Resync | Void | ADODB.AffectEnum AffectRecords[In Optional Default=3]; ADODB.ResyncEnum ResyncValues[In Optional Default=2] | 1024 | Y |
| Seek | Void | Object KeyValues[In MarshalAs=27]; ADODB.SeekEnum SeekOption[In Optional Default=1] | 1066 | Y |

### 2.22 Recordset
- GUID: `{00000556-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `_Recordset`, `RecordsetEvents_Event`

### 2.23 RecordsetEventsVt
- GUID: `{00000403-0000-0010-8000-00AA006D2EA4}`

| 方法 | 返回 | 参数 | DID | C3(b961) |
|---|---|---|---|---|
| WillChangeField | Void | Int32 cFields[In]; Object Fields[In MarshalAs=27]; ADODB.EventStatusEnum& adStatus[In Out]; ADODB.Recordset pRecordset[In MarshalAs=28] |  | - |
| FieldChangeComplete | Void | Int32 cFields[In]; Object Fields[In MarshalAs=27]; ADODB.Error pError[In MarshalAs=28]; ADODB.EventStatusEnum& adStatus[In Out]; ADODB.Recordset pRecordset[In MarshalAs=28] |  | - |
| WillChangeRecord | Void | ADODB.EventReasonEnum adReason[In]; Int32 cRecords[In]; ADODB.EventStatusEnum& adStatus[In Out]; ADODB.Recordset pRecordset[In MarshalAs=28] |  | - |
| RecordChangeComplete | Void | ADODB.EventReasonEnum adReason[In]; Int32 cRecords[In]; ADODB.Error pError[In MarshalAs=28]; ADODB.EventStatusEnum& adStatus[In Out]; ADODB.Recordset pRecordset[In MarshalAs=28] |  | - |
| WillChangeRecordset | Void | ADODB.EventReasonEnum adReason[In]; ADODB.EventStatusEnum& adStatus[In Out]; ADODB.Recordset pRecordset[In MarshalAs=28] |  | - |
| RecordsetChangeComplete | Void | ADODB.EventReasonEnum adReason[In]; ADODB.Error pError[In MarshalAs=28]; ADODB.EventStatusEnum& adStatus[In Out]; ADODB.Recordset pRecordset[In MarshalAs=28] |  | - |
| WillMove | Void | ADODB.EventReasonEnum adReason[In]; ADODB.EventStatusEnum& adStatus[In Out]; ADODB.Recordset pRecordset[In MarshalAs=28] |  | - |
| MoveComplete | Void | ADODB.EventReasonEnum adReason[In]; ADODB.Error pError[In MarshalAs=28]; ADODB.EventStatusEnum& adStatus[In Out]; ADODB.Recordset pRecordset[In MarshalAs=28] |  | - |
| EndOfRecordset | Void | Boolean& fMoreData[In Out]; ADODB.EventStatusEnum& adStatus[In Out]; ADODB.Recordset pRecordset[In MarshalAs=28] |  | - |
| FetchProgress | Void | Int32 Progress[In]; Int32 MaxProgress[In]; ADODB.EventStatusEnum& adStatus[In Out]; ADODB.Recordset pRecordset[In MarshalAs=28] |  | - |
| FetchComplete | Void | ADODB.Error pError[In MarshalAs=28]; ADODB.EventStatusEnum& adStatus[In Out]; ADODB.Recordset pRecordset[In MarshalAs=28] |  | - |

### 2.24 RecordsetEvents
- GUID: `{00000266-0000-0010-8000-00AA006D2EA4}`

| 方法 | 返回 | 参数 | DID | C3(b961) |
|---|---|---|---|---|
| WillChangeField | Void | Int32 cFields[In]; Object Fields[In MarshalAs=27]; ADODB.EventStatusEnum& adStatus[In Out]; ADODB.Recordset pRecordset[In MarshalAs=28] | 9 | - |
| FieldChangeComplete | Void | Int32 cFields[In]; Object Fields[In MarshalAs=27]; ADODB.Error pError[In MarshalAs=28]; ADODB.EventStatusEnum& adStatus[In Out]; ADODB.Recordset pRecordset[In MarshalAs=28] | 10 | - |
| WillChangeRecord | Void | ADODB.EventReasonEnum adReason[In]; Int32 cRecords[In]; ADODB.EventStatusEnum& adStatus[In Out]; ADODB.Recordset pRecordset[In MarshalAs=28] | 11 | - |
| RecordChangeComplete | Void | ADODB.EventReasonEnum adReason[In]; Int32 cRecords[In]; ADODB.Error pError[In MarshalAs=28]; ADODB.EventStatusEnum& adStatus[In Out]; ADODB.Recordset pRecordset[In MarshalAs=28] | 12 | - |
| WillChangeRecordset | Void | ADODB.EventReasonEnum adReason[In]; ADODB.EventStatusEnum& adStatus[In Out]; ADODB.Recordset pRecordset[In MarshalAs=28] | 13 | - |
| RecordsetChangeComplete | Void | ADODB.EventReasonEnum adReason[In]; ADODB.Error pError[In MarshalAs=28]; ADODB.EventStatusEnum& adStatus[In Out]; ADODB.Recordset pRecordset[In MarshalAs=28] | 14 | - |
| WillMove | Void | ADODB.EventReasonEnum adReason[In]; ADODB.EventStatusEnum& adStatus[In Out]; ADODB.Recordset pRecordset[In MarshalAs=28] | 15 | - |
| MoveComplete | Void | ADODB.EventReasonEnum adReason[In]; ADODB.Error pError[In MarshalAs=28]; ADODB.EventStatusEnum& adStatus[In Out]; ADODB.Recordset pRecordset[In MarshalAs=28] | 16 | - |
| EndOfRecordset | Void | Boolean& fMoreData[In Out]; ADODB.EventStatusEnum& adStatus[In Out]; ADODB.Recordset pRecordset[In MarshalAs=28] | 17 | - |
| FetchProgress | Void | Int32 Progress[In]; Int32 MaxProgress[In]; ADODB.EventStatusEnum& adStatus[In Out]; ADODB.Recordset pRecordset[In MarshalAs=28] | 18 | - |
| FetchComplete | Void | ADODB.Error pError[In MarshalAs=28]; ADODB.EventStatusEnum& adStatus[In Out]; ADODB.Recordset pRecordset[In MarshalAs=28] | 19 | - |

### 2.25 RecordsetEvents_Event
- 事件: WillChangeField (ADODB.RecordsetEvents_WillChangeFieldEventHandler), FieldChangeComplete (ADODB.RecordsetEvents_FieldChangeCompleteEventHandler), WillChangeRecord (ADODB.RecordsetEvents_WillChangeRecordEventHandler), RecordChangeComplete (ADODB.RecordsetEvents_RecordChangeCompleteEventHandler), WillChangeRecordset (ADODB.RecordsetEvents_WillChangeRecordsetEventHandler), RecordsetChangeComplete (ADODB.RecordsetEvents_RecordsetChangeCompleteEventHandler), WillMove (ADODB.RecordsetEvents_WillMoveEventHandler), MoveComplete (ADODB.RecordsetEvents_MoveCompleteEventHandler), EndOfRecordset (ADODB.RecordsetEvents_EndOfRecordsetEventHandler), FetchProgress (ADODB.RecordsetEvents_FetchProgressEventHandler), FetchComplete (ADODB.RecordsetEvents_FetchCompleteEventHandler)

| 方法 | 返回 | 参数 | DID | C3(b961) |
|---|---|---|---|---|
| add_WillChangeField | Void | ADODB.RecordsetEvents_WillChangeFieldEventHandler [] |  | - |
| remove_WillChangeField | Void | ADODB.RecordsetEvents_WillChangeFieldEventHandler [] |  | - |
| add_FieldChangeComplete | Void | ADODB.RecordsetEvents_FieldChangeCompleteEventHandler [] |  | - |
| remove_FieldChangeComplete | Void | ADODB.RecordsetEvents_FieldChangeCompleteEventHandler [] |  | - |
| add_WillChangeRecord | Void | ADODB.RecordsetEvents_WillChangeRecordEventHandler [] |  | - |
| remove_WillChangeRecord | Void | ADODB.RecordsetEvents_WillChangeRecordEventHandler [] |  | - |
| add_RecordChangeComplete | Void | ADODB.RecordsetEvents_RecordChangeCompleteEventHandler [] |  | - |
| remove_RecordChangeComplete | Void | ADODB.RecordsetEvents_RecordChangeCompleteEventHandler [] |  | - |
| add_WillChangeRecordset | Void | ADODB.RecordsetEvents_WillChangeRecordsetEventHandler [] |  | - |
| remove_WillChangeRecordset | Void | ADODB.RecordsetEvents_WillChangeRecordsetEventHandler [] |  | - |
| add_RecordsetChangeComplete | Void | ADODB.RecordsetEvents_RecordsetChangeCompleteEventHandler [] |  | - |
| remove_RecordsetChangeComplete | Void | ADODB.RecordsetEvents_RecordsetChangeCompleteEventHandler [] |  | - |
| add_WillMove | Void | ADODB.RecordsetEvents_WillMoveEventHandler [] |  | - |
| remove_WillMove | Void | ADODB.RecordsetEvents_WillMoveEventHandler [] |  | - |
| add_MoveComplete | Void | ADODB.RecordsetEvents_MoveCompleteEventHandler [] |  | - |
| remove_MoveComplete | Void | ADODB.RecordsetEvents_MoveCompleteEventHandler [] |  | - |
| add_EndOfRecordset | Void | ADODB.RecordsetEvents_EndOfRecordsetEventHandler [] |  | - |
| remove_EndOfRecordset | Void | ADODB.RecordsetEvents_EndOfRecordsetEventHandler [] |  | - |
| add_FetchProgress | Void | ADODB.RecordsetEvents_FetchProgressEventHandler [] |  | - |
| remove_FetchProgress | Void | ADODB.RecordsetEvents_FetchProgressEventHandler [] |  | - |
| add_FetchComplete | Void | ADODB.RecordsetEvents_FetchCompleteEventHandler [] |  | - |
| remove_FetchComplete | Void | ADODB.RecordsetEvents_FetchCompleteEventHandler [] |  | - |

### 2.26 Field15
- GUID: `{00000505-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `_ADO`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b961) |
|---|---|---|---|---|---|
| Properties | ADODB.Properties | R | 500 |  | Y |
| ActualSize | Int32 | R | 1109 |  | Y |
| Attributes | Int32 | R | 1114 |  | Y |
| DefinedSize | Int32 | R | 1103 |  | Y |
| Name | String | R | 1100 |  | Y |
| Type | ADODB.DataTypeEnum | R | 1102 |  | Y |
| Value | Object | RW | 0 |  | Y |
| Precision | Byte | R | 1112 |  | Y |
| NumericScale | Byte | R | 1113 |  | Y |
| OriginalValue | Object | R | 1104 |  | Y |
| UnderlyingValue | Object | R | 1105 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b961) |
|---|---|---|---|---|
| AppendChunk | Void | Object Data[In MarshalAs=27] | 1107 | Y |
| GetChunk | Object | Int32 Length[In] | 1108 | Y |

### 2.27 Field20
- GUID: `{0000054C-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `_ADO`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b961) |
|---|---|---|---|---|---|
| Properties | ADODB.Properties | R | 500 |  | Y |
| ActualSize | Int32 | R | 1109 |  | Y |
| Attributes | Int32 | RW | 1114 |  | Y |
| DefinedSize | Int32 | RW | 1103 |  | Y |
| Name | String | R | 1100 |  | Y |
| Type | ADODB.DataTypeEnum | RW | 1102 |  | Y |
| Value | Object | RW | 0 |  | Y |
| Precision | Byte | RW | 1112 |  | Y |
| NumericScale | Byte | RW | 1113 |  | Y |
| OriginalValue | Object | R | 1104 |  | Y |
| UnderlyingValue | Object | R | 1105 |  | Y |
| DataFormat | Object | RW | 1115 |  | - |

| 方法 | 返回 | 参数 | DID | C3(b961) |
|---|---|---|---|---|
| AppendChunk | Void | Object Data[In MarshalAs=27] | 1107 | Y |
| GetChunk | Object | Int32 Length[In] | 1108 | Y |

### 2.28 Field
- GUID: `{00000569-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `Field20`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b961) |
|---|---|---|---|---|---|
| Properties | ADODB.Properties | R | 500 |  | Y |
| ActualSize | Int32 | R | 1109 |  | Y |
| Attributes | Int32 | RW | 1114 |  | Y |
| DefinedSize | Int32 | RW | 1103 |  | Y |
| Name | String | R | 1100 |  | Y |
| Type | ADODB.DataTypeEnum | RW | 1102 |  | Y |
| Value | Object | RW | 0 |  | Y |
| Precision | Byte | RW | 1112 |  | Y |
| NumericScale | Byte | RW | 1113 |  | Y |
| OriginalValue | Object | R | 1104 |  | Y |
| UnderlyingValue | Object | R | 1105 |  | Y |
| DataFormat | Object | RW | 1115 |  | - |
| Status | Int32 | R | 1116 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b961) |
|---|---|---|---|---|
| AppendChunk | Void | Object Data[In MarshalAs=27] | 1107 | Y |
| GetChunk | Object | Int32 Length[In] | 1108 | Y |

### 2.29 Fields15
- GUID: `{00000506-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `_Collection`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b961) |
|---|---|---|---|---|---|
| Count | Int32 | R | 1 |  | Y |
| Item | ADODB.Field | R | 0 | Object Index[In MarshalAs=27] | Y |

| 方法 | 返回 | 参数 | DID | C3(b961) |
|---|---|---|---|---|
| GetEnumerator | Collections.IEnumerator |  | -4 | - |
| Refresh | Void |  | 2 | Y |

### 2.30 Fields20
- GUID: `{0000054D-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `Fields15`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b961) |
|---|---|---|---|---|---|
| Count | Int32 | R | 1 |  | Y |
| Item | ADODB.Field | R | 0 | Object Index[In MarshalAs=27] | Y |

| 方法 | 返回 | 参数 | DID | C3(b961) |
|---|---|---|---|---|
| GetEnumerator | Collections.IEnumerator |  | -4 | - |
| Refresh | Void |  | 2 | Y |
| _Append | Void | String Name[In MarshalAs=19]; ADODB.DataTypeEnum Type[In]; Int32 DefinedSize[In Optional Default=0]; ADODB.FieldAttributeEnum Attrib[In Optional Default=-1] | 1610874880 | - |
| Delete | Void | Object Index[In MarshalAs=27] | 4 | Y |

### 2.31 Fields
- GUID: `{00000564-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `Fields20`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b961) |
|---|---|---|---|---|---|
| Count | Int32 | R | 1 |  | Y |
| Item | ADODB.Field | R | 0 | Object Index[In MarshalAs=27] | Y |

| 方法 | 返回 | 参数 | DID | C3(b961) |
|---|---|---|---|---|
| GetEnumerator | Collections.IEnumerator |  | -4 | - |
| Refresh | Void |  | 2 | Y |
| _Append | Void | String Name[In MarshalAs=19]; ADODB.DataTypeEnum Type[In]; Int32 DefinedSize[In Optional Default=0]; ADODB.FieldAttributeEnum Attrib[In Optional Default=-1] | 1610874880 | - |
| Delete | Void | Object Index[In MarshalAs=27] | 4 | Y |
| Append | Void | String Name[In MarshalAs=19]; ADODB.DataTypeEnum Type[In]; Int32 DefinedSize[In Optional Default=0]; ADODB.FieldAttributeEnum Attrib[In Optional Default=-1]; Object FieldValue[In MarshalAs=27] | 3 | Y |
| Update | Void |  | 5 | Y |
| Resync | Void | ADODB.ResyncEnum ResyncValues[In Optional Default=2] | 6 | Y |
| CancelUpdate | Void |  | 7 | Y |

### 2.32 _Parameter
- GUID: `{0000050C-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `_ADO`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b961) |
|---|---|---|---|---|---|
| Properties | ADODB.Properties | R | 500 |  | Y |
| Name | String | RW | 1 |  | Y |
| Value | Object | RW | 0 |  | Y |
| Type | ADODB.DataTypeEnum | RW | 2 |  | Y |
| Direction | ADODB.ParameterDirectionEnum | RW | 3 |  | Y |
| Precision | Byte | RW | 4 |  | Y |
| NumericScale | Byte | RW | 5 |  | Y |
| Size | Int32 | RW | 6 |  | Y |
| Attributes | Int32 | RW | 8 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b961) |
|---|---|---|---|---|
| AppendChunk | Void | Object Val[In MarshalAs=27] | 7 | Y |

### 2.33 Parameter
- GUID: `{0000050C-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `_Parameter`

### 2.34 Parameters
- GUID: `{0000050D-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `_DynaCollection`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b961) |
|---|---|---|---|---|---|
| Count | Int32 | R | 1 |  | Y |
| Item | ADODB.Parameter | R | 0 | Object Index[In MarshalAs=27] | Y |

| 方法 | 返回 | 参数 | DID | C3(b961) |
|---|---|---|---|---|
| GetEnumerator | Collections.IEnumerator |  | -4 | - |
| Refresh | Void |  | 2 | Y |
| Append | Void | Object Object[In MarshalAs=26] | 1610809344 | Y |
| Delete | Void | Object Index[In MarshalAs=27] | 1610809345 | Y |

### 2.35 _Stream
- GUID: `{00000565-0000-0010-8000-00AA006D2EA4}`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b961) |
|---|---|---|---|---|---|
| Size | Int32 | R | 1 |  | Y |
| EOS | Boolean | R | 2 |  | Y |
| Position | Int32 | RW | 3 |  | Y |
| Type | ADODB.StreamTypeEnum | RW | 4 |  | Y |
| LineSeparator | ADODB.LineSeparatorEnum | RW | 5 |  | Y |
| State | ADODB.ObjectStateEnum | R | 6 |  | Y |
| Mode | ADODB.ConnectModeEnum | RW | 7 |  | Y |
| Charset | String | RW | 8 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b961) |
|---|---|---|---|---|
| Read | Object | Int32 NumBytes[In Optional Default=-1] | 9 | Y |
| Open | Void | Object Source[In MarshalAs=27]; ADODB.ConnectModeEnum Mode[In Optional Default=0]; ADODB.StreamOpenOptionsEnum Options[In Optional Default=-1]; String UserName[In Optional Default=""]; String Password[In Optional Default=""] | 10 | Y |
| Close | Void |  | 11 | Y |
| SkipLine | Void |  | 12 | - |
| Write | Void | Object Buffer[In MarshalAs=27] | 13 | Y |
| SetEOS | Void |  | 14 | Y |
| CopyTo | Void | ADODB.Stream DestStream[In MarshalAs=28]; Int32 CharNumber[In Optional Default=-1] | 15 | Y |
| Flush | Void |  | 16 | Y |
| SaveToFile | Void | String FileName[In MarshalAs=19]; ADODB.SaveOptionsEnum Options[In Optional Default=1] | 17 | Y |
| LoadFromFile | Void | String FileName[In MarshalAs=19] | 18 | Y |
| ReadText | String | Int32 NumChars[In Optional Default=-1] | 19 | Y |
| WriteText | Void | String Data[In MarshalAs=19]; ADODB.StreamWriteEnum Options[In Optional Default=0] | 20 | Y |
| Cancel | Void |  | 21 | Y |

### 2.36 Stream
- GUID: `{00000565-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `_Stream`

### 2.37 _Record
- GUID: `{00000562-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `_ADO`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b961) |
|---|---|---|---|---|---|
| Properties | ADODB.Properties | R | 500 |  | Y |
| ActiveConnection | Object | RW | 1 |  | Y |
| State | ADODB.ObjectStateEnum | R | 2 |  | Y |
| Source | Object | RW | 3 |  | Y |
| Mode | ADODB.ConnectModeEnum | RW | 4 |  | Y |
| ParentURL | String | R | 5 |  | - |
| Fields | ADODB.Fields | R | 0 |  | Y |
| RecordType | ADODB.RecordTypeEnum | R | 11 |  | - |

| 方法 | 返回 | 参数 | DID | C3(b961) |
|---|---|---|---|---|
| let_ActiveConnection | Void | String pvar[In MarshalAs=19] | 1 | - |
| let_Source | Void | String pvar[In MarshalAs=19] | 3 | - |
| MoveRecord | String | String Source[In Optional Default=""]; String Destination[In Optional Default=""]; String UserName[In Optional Default=""]; String Password[In Optional Default=""]; ADODB.MoveRecordOptionsEnum Options[In Optional Default=-1]; Boolean Async[In Optional Default=False] | 6 | - |
| CopyRecord | String | String Source[In Optional Default=""]; String Destination[In Optional Default=""]; String UserName[In Optional Default=""]; String Password[In Optional Default=""]; ADODB.CopyRecordOptionsEnum Options[In Optional Default=-1]; Boolean Async[In Optional Default=False] | 7 | - |
| DeleteRecord | Void | String Source[In Optional Default=""]; Boolean Async[In Optional Default=False] | 8 | - |
| Open | Void | Object Source[In MarshalAs=27]; Object ActiveConnection[In MarshalAs=27]; ADODB.ConnectModeEnum Mode[In Optional Default=0]; ADODB.RecordCreateOptionsEnum CreateOptions[In Optional Default=-1]; ADODB.RecordOpenOptionsEnum Options[In Optional Default=-1]; String UserName[In Optional Default=""]; String Password[In Optional Default=""] | 9 | Y |
| Close | Void |  | 10 | Y |
| GetChildren | ADODB.Recordset |  | 12 | - |
| Cancel | Void |  | 13 | Y |

### 2.38 Record
- GUID: `{00000562-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `_Record`

### 2.39 ADOConnectionConstruction
- GUID: `{00000551-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `ADOConnectionConstruction15`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b961) |
|---|---|---|---|---|---|
| DSO | Object | R | 1610678272 |  | - |
| Session | Object | R | 1610678273 |  | - |

| 方法 | 返回 | 参数 | DID | C3(b961) |
|---|---|---|---|---|
| WrapDSOandSession | Void | Object pDSO[In MarshalAs=25]; Object pSession[In MarshalAs=25] |  | - |

### 2.40 ADOConnectionConstruction15
- GUID: `{00000516-0000-0010-8000-00AA006D2EA4}`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b961) |
|---|---|---|---|---|---|
| DSO | Object | R | 1610678272 |  | - |
| Session | Object | R | 1610678273 |  | - |

| 方法 | 返回 | 参数 | DID | C3(b961) |
|---|---|---|---|---|
| WrapDSOandSession | Void | Object pDSO[In MarshalAs=25]; Object pSession[In MarshalAs=25] |  | - |

### 2.41 ADOCommandConstruction
- GUID: `{00000517-0000-0010-8000-00AA006D2EA4}`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b961) |
|---|---|---|---|---|---|
| OLEDBCommand | Object | RW | 1610678272 |  | - |

### 2.42 ADORecordsetConstruction
- GUID: `{00000283-0000-0010-8000-00AA006D2EA4}`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b961) |
|---|---|---|---|---|---|
| Rowset | Object | RW | 1610743808 |  | - |
| Chapter | Int32 | RW | 1610743810 |  | - |
| RowPosition | Object | RW | 1610743812 |  | - |

### 2.43 ADORecordConstruction
- GUID: `{00000567-0000-0010-8000-00AA006D2EA4}`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b961) |
|---|---|---|---|---|---|
| Row | Object | RW | 1610743808 |  | - |
| ParentRow | Object | RW | 1610743810 |  | - |

### 2.44 ADOStreamConstruction
- GUID: `{00000568-0000-0010-8000-00AA006D2EA4}`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b961) |
|---|---|---|---|---|---|
| Stream | Object | RW | 1610743808 |  | Y |

## 3. 枚举全量（54 个枚举类型，427 个成员值）

每个枚举一节：成员名 = typelib 原名；`0x` 十六进制 / 十进制并列（负数以 typelib 有符号值为准，`-1` 即 `&HFFFFFFFF`）。
VB6 里这些名字全部可直接作常量使用（早绑定引用或 adovbs.inc）。
### 3.1 ADCPROP_ASYNCTHREADPRIORITY_ENUM (5 值) `0000054B-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adPriorityLowest | 1 | 0x1 |
| adPriorityBelowNormal | 2 | 0x2 |
| adPriorityNormal | 3 | 0x3 |
| adPriorityAboveNormal | 4 | 0x4 |
| adPriorityHighest | 5 | 0x5 |

### 3.2 ADCPROP_AUTORECALC_ENUM (2 值) `00000554-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adRecalcUpFront | 0 | 0x0 |
| adRecalcAlways | 1 | 0x1 |

### 3.3 ADCPROP_UPDATECRITERIA_ENUM (4 值) `0000054A-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adCriteriaKey | 0 | 0x0 |
| adCriteriaAllCols | 1 | 0x1 |
| adCriteriaUpdCols | 2 | 0x2 |
| adCriteriaTimeStamp | 3 | 0x3 |

### 3.4 ADCPROP_UPDATERESYNC_ENUM (6 值) `00000553-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adResyncNone | 0 | 0x0 |
| adResyncAutoIncrement | 1 | 0x1 |
| adResyncConflicts | 2 | 0x2 |
| adResyncUpdates | 4 | 0x4 |
| adResyncInserts | 8 | 0x8 |
| adResyncAll | 15 | 0xF |

### 3.5 AffectEnum (4 值) `00000543-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adAffectCurrent | 1 | 0x1 |
| adAffectGroup | 2 | 0x2 |
| adAffectAll | 3 | 0x3 |
| adAffectAllChapters | 4 | 0x4 |

### 3.6 BookmarkEnum (3 值)
| 属性 | 10 | 16 |
|---|---|---|
| adBookmarkCurrent | 0 | 0x0 |
| adBookmarkFirst | 1 | 0x1 |
| adBookmarkLast | 2 | 0x2 |

### 3.7 CommandTypeEnum (7 值) `0000052E-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adCmdUnspecified | -1 | 0xFFFFFFFFFFFFFFFF |
| adCmdUnknown | 8 | 0x8 |
| adCmdText | 1 | 0x1 |
| adCmdTable | 2 | 0x2 |
| adCmdStoredProc | 4 | 0x4 |
| adCmdFile | 256 | 0x100 |
| adCmdTableDirect | 512 | 0x200 |

### 3.8 CompareEnum (5 值) `00000545-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adCompareLessThan | 0 | 0x0 |
| adCompareEqual | 1 | 0x1 |
| adCompareGreaterThan | 2 | 0x2 |
| adCompareNotEqual | 3 | 0x3 |
| adCompareNotComparable | 4 | 0x4 |

### 3.9 ConnectModeEnum (9 值) `00000521-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adModeUnknown | 0 | 0x0 |
| adModeRead | 1 | 0x1 |
| adModeWrite | 2 | 0x2 |
| adModeReadWrite | 3 | 0x3 |
| adModeShareDenyRead | 4 | 0x4 |
| adModeShareDenyWrite | 8 | 0x8 |
| adModeShareExclusive | 12 | 0xC |
| adModeShareDenyNone | 16 | 0x10 |
| adModeRecursive | 4194304 | 0x400000 |

### 3.10 ConnectOptionEnum (2 值) `00000541-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adConnectUnspecified | -1 | 0xFFFFFFFFFFFFFFFF |
| adAsyncConnect | 16 | 0x10 |

### 3.11 ConnectPromptEnum (4 值) `00000520-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adPromptAlways | 1 | 0x1 |
| adPromptComplete | 2 | 0x2 |
| adPromptCompleteRequired | 3 | 0x3 |
| adPromptNever | 4 | 0x4 |

### 3.12 CopyRecordOptionsEnum (4 值) `00000574-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adCopyUnspecified | -1 | 0xFFFFFFFFFFFFFFFF |
| adCopyOverWrite | 1 | 0x1 |
| adCopyAllowEmulation | 4 | 0x4 |
| adCopyNonRecursive | 2 | 0x2 |

### 3.13 CursorLocationEnum (4 值) `0000052F-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adUseNone | 1 | 0x1 |
| adUseServer | 2 | 0x2 |
| adUseClient | 3 | 0x3 |
| adUseClientBatch | 3 | 0x3 |

### 3.14 CursorOptionEnum (13 值) `0000051C-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adHoldRecords | 256 | 0x100 |
| adMovePrevious | 512 | 0x200 |
| adAddNew | 16778240 | 0x1000400 |
| adDelete | 16779264 | 0x1000800 |
| adUpdate | 16809984 | 0x1008000 |
| adBookmark | 8192 | 0x2000 |
| adApproxPosition | 16384 | 0x4000 |
| adUpdateBatch | 65536 | 0x10000 |
| adResync | 131072 | 0x20000 |
| adNotify | 262144 | 0x40000 |
| adFind | 524288 | 0x80000 |
| adSeek | 4194304 | 0x400000 |
| adIndex | 8388608 | 0x800000 |

### 3.15 CursorTypeEnum (5 值) `0000051B-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adOpenUnspecified | -1 | 0xFFFFFFFFFFFFFFFF |
| adOpenForwardOnly | 0 | 0x0 |
| adOpenKeyset | 1 | 0x1 |
| adOpenDynamic | 2 | 0x2 |
| adOpenStatic | 3 | 0x3 |

### 3.16 DataTypeEnum (40 值) `0000051F-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adEmpty | 0 | 0x0 |
| adTinyInt | 16 | 0x10 |
| adSmallInt | 2 | 0x2 |
| adInteger | 3 | 0x3 |
| adBigInt | 20 | 0x14 |
| adUnsignedTinyInt | 17 | 0x11 |
| adUnsignedSmallInt | 18 | 0x12 |
| adUnsignedInt | 19 | 0x13 |
| adUnsignedBigInt | 21 | 0x15 |
| adSingle | 4 | 0x4 |
| adDouble | 5 | 0x5 |
| adCurrency | 6 | 0x6 |
| adDecimal | 14 | 0xE |
| adNumeric | 131 | 0x83 |
| adBoolean | 11 | 0xB |
| adError | 10 | 0xA |
| adUserDefined | 132 | 0x84 |
| adVariant | 12 | 0xC |
| adIDispatch | 9 | 0x9 |
| adIUnknown | 13 | 0xD |
| adGUID | 72 | 0x48 |
| adDate | 7 | 0x7 |
| adDBDate | 133 | 0x85 |
| adDBTime | 134 | 0x86 |
| adDBTimeStamp | 135 | 0x87 |
| adBSTR | 8 | 0x8 |
| adChar | 129 | 0x81 |
| adVarChar | 200 | 0xC8 |
| adLongVarChar | 201 | 0xC9 |
| adWChar | 130 | 0x82 |
| adVarWChar | 202 | 0xCA |
| adLongVarWChar | 203 | 0xCB |
| adBinary | 128 | 0x80 |
| adVarBinary | 204 | 0xCC |
| adLongVarBinary | 205 | 0xCD |
| adChapter | 136 | 0x88 |
| adFileTime | 64 | 0x40 |
| adPropVariant | 138 | 0x8A |
| adVarNumeric | 139 | 0x8B |
| adArray | 8192 | 0x2000 |

### 3.17 EditModeEnum (4 值) `00000526-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adEditNone | 0 | 0x0 |
| adEditInProgress | 1 | 0x1 |
| adEditAdd | 2 | 0x2 |
| adEditDelete | 4 | 0x4 |

### 3.18 ErrorValueEnum (64 值) `0000052A-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adErrProviderFailed | 3000 | 0xBB8 |
| adErrInvalidArgument | 3001 | 0xBB9 |
| adErrOpeningFile | 3002 | 0xBBA |
| adErrReadFile | 3003 | 0xBBB |
| adErrWriteFile | 3004 | 0xBBC |
| adErrNoCurrentRecord | 3021 | 0xBCD |
| adErrIllegalOperation | 3219 | 0xC93 |
| adErrCantChangeProvider | 3220 | 0xC94 |
| adErrInTransaction | 3246 | 0xCAE |
| adErrFeatureNotAvailable | 3251 | 0xCB3 |
| adErrItemNotFound | 3265 | 0xCC1 |
| adErrObjectInCollection | 3367 | 0xD27 |
| adErrObjectNotSet | 3420 | 0xD5C |
| adErrDataConversion | 3421 | 0xD5D |
| adErrObjectClosed | 3704 | 0xE78 |
| adErrObjectOpen | 3705 | 0xE79 |
| adErrProviderNotFound | 3706 | 0xE7A |
| adErrBoundToCommand | 3707 | 0xE7B |
| adErrInvalidParamInfo | 3708 | 0xE7C |
| adErrInvalidConnection | 3709 | 0xE7D |
| adErrNotReentrant | 3710 | 0xE7E |
| adErrStillExecuting | 3711 | 0xE7F |
| adErrOperationCancelled | 3712 | 0xE80 |
| adErrStillConnecting | 3713 | 0xE81 |
| adErrInvalidTransaction | 3714 | 0xE82 |
| adErrNotExecuting | 3715 | 0xE83 |
| adErrUnsafeOperation | 3716 | 0xE84 |
| adwrnSecurityDialog | 3717 | 0xE85 |
| adwrnSecurityDialogHeader | 3718 | 0xE86 |
| adErrIntegrityViolation | 3719 | 0xE87 |
| adErrPermissionDenied | 3720 | 0xE88 |
| adErrDataOverflow | 3721 | 0xE89 |
| adErrSchemaViolation | 3722 | 0xE8A |
| adErrSignMismatch | 3723 | 0xE8B |
| adErrCantConvertvalue | 3724 | 0xE8C |
| adErrCantCreate | 3725 | 0xE8D |
| adErrColumnNotOnThisRow | 3726 | 0xE8E |
| adErrURLDoesNotExist | 3727 | 0xE8F |
| adErrTreePermissionDenied | 3728 | 0xE90 |
| adErrInvalidURL | 3729 | 0xE91 |
| adErrResourceLocked | 3730 | 0xE92 |
| adErrResourceExists | 3731 | 0xE93 |
| adErrCannotComplete | 3732 | 0xE94 |
| adErrVolumeNotFound | 3733 | 0xE95 |
| adErrOutOfSpace | 3734 | 0xE96 |
| adErrResourceOutOfScope | 3735 | 0xE97 |
| adErrUnavailable | 3736 | 0xE98 |
| adErrURLNamedRowDoesNotExist | 3737 | 0xE99 |
| adErrDelResOutOfScope | 3738 | 0xE9A |
| adErrPropInvalidColumn | 3739 | 0xE9B |
| adErrPropInvalidOption | 3740 | 0xE9C |
| adErrPropInvalidValue | 3741 | 0xE9D |
| adErrPropConflicting | 3742 | 0xE9E |
| adErrPropNotAllSettable | 3743 | 0xE9F |
| adErrPropNotSet | 3744 | 0xEA0 |
| adErrPropNotSettable | 3745 | 0xEA1 |
| adErrPropNotSupported | 3746 | 0xEA2 |
| adErrCatalogNotSet | 3747 | 0xEA3 |
| adErrCantChangeConnection | 3748 | 0xEA4 |
| adErrFieldsUpdateFailed | 3749 | 0xEA5 |
| adErrDenyNotSupported | 3750 | 0xEA6 |
| adErrDenyTypeNotSupported | 3751 | 0xEA7 |
| adErrProviderNotSpecified | 3753 | 0xEA9 |
| adErrConnectionStringTooLong | 3754 | 0xEAA |

### 3.19 EventReasonEnum (15 值) `00000531-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adRsnAddNew | 1 | 0x1 |
| adRsnDelete | 2 | 0x2 |
| adRsnUpdate | 3 | 0x3 |
| adRsnUndoUpdate | 4 | 0x4 |
| adRsnUndoAddNew | 5 | 0x5 |
| adRsnUndoDelete | 6 | 0x6 |
| adRsnRequery | 7 | 0x7 |
| adRsnResynch | 8 | 0x8 |
| adRsnClose | 9 | 0x9 |
| adRsnMove | 10 | 0xA |
| adRsnFirstChange | 11 | 0xB |
| adRsnMoveFirst | 12 | 0xC |
| adRsnMoveNext | 13 | 0xD |
| adRsnMovePrevious | 14 | 0xE |
| adRsnMoveLast | 15 | 0xF |

### 3.20 EventStatusEnum (5 值) `00000530-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adStatusOK | 1 | 0x1 |
| adStatusErrorsOccurred | 2 | 0x2 |
| adStatusCantDeny | 3 | 0x3 |
| adStatusCancel | 4 | 0x4 |
| adStatusUnwantedEvent | 5 | 0x5 |

### 3.21 ExecuteOptionEnum (7 值) `0000051E-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adOptionUnspecified | -1 | 0xFFFFFFFFFFFFFFFF |
| adAsyncExecute | 16 | 0x10 |
| adAsyncFetch | 32 | 0x20 |
| adAsyncFetchNonBlocking | 64 | 0x40 |
| adExecuteNoRecords | 128 | 0x80 |
| adExecuteStream | 1024 | 0x400 |
| adExecuteRecord | 2048 | 0x800 |

### 3.22 FieldAttributeEnum (17 值) `00000525-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adFldUnspecified | -1 | 0xFFFFFFFFFFFFFFFF |
| adFldMayDefer | 2 | 0x2 |
| adFldUpdatable | 4 | 0x4 |
| adFldUnknownUpdatable | 8 | 0x8 |
| adFldFixed | 16 | 0x10 |
| adFldIsNullable | 32 | 0x20 |
| adFldMayBeNull | 64 | 0x40 |
| adFldLong | 128 | 0x80 |
| adFldRowID | 256 | 0x100 |
| adFldRowVersion | 512 | 0x200 |
| adFldCacheDeferred | 4096 | 0x1000 |
| adFldIsChapter | 8192 | 0x2000 |
| adFldNegativeScale | 16384 | 0x4000 |
| adFldKeyColumn | 32768 | 0x8000 |
| adFldIsRowURL | 65536 | 0x10000 |
| adFldIsDefaultStream | 131072 | 0x20000 |
| adFldIsCollection | 262144 | 0x40000 |

### 3.23 FieldEnum (2 值)
| 属性 | 10 | 16 |
|---|---|---|
| adDefaultStream | -1 | 0xFFFFFFFFFFFFFFFF |
| adRecordURL | -2 | 0xFFFFFFFFFFFFFFFE |

### 3.24 FieldStatusEnum (30 值) `0000057E-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adFieldOK | 0 | 0x0 |
| adFieldCantConvertValue | 2 | 0x2 |
| adFieldIsNull | 3 | 0x3 |
| adFieldTruncated | 4 | 0x4 |
| adFieldSignMismatch | 5 | 0x5 |
| adFieldDataOverflow | 6 | 0x6 |
| adFieldCantCreate | 7 | 0x7 |
| adFieldUnavailable | 8 | 0x8 |
| adFieldPermissionDenied | 9 | 0x9 |
| adFieldIntegrityViolation | 10 | 0xA |
| adFieldSchemaViolation | 11 | 0xB |
| adFieldBadStatus | 12 | 0xC |
| adFieldDefault | 13 | 0xD |
| adFieldIgnore | 15 | 0xF |
| adFieldDoesNotExist | 16 | 0x10 |
| adFieldInvalidURL | 17 | 0x11 |
| adFieldResourceLocked | 18 | 0x12 |
| adFieldResourceExists | 19 | 0x13 |
| adFieldCannotComplete | 20 | 0x14 |
| adFieldVolumeNotFound | 21 | 0x15 |
| adFieldOutOfSpace | 22 | 0x16 |
| adFieldCannotDeleteSource | 23 | 0x17 |
| adFieldReadOnly | 24 | 0x18 |
| adFieldResourceOutOfScope | 25 | 0x19 |
| adFieldAlreadyExists | 26 | 0x1A |
| adFieldPendingInsert | 65536 | 0x10000 |
| adFieldPendingDelete | 131072 | 0x20000 |
| adFieldPendingChange | 262144 | 0x40000 |
| adFieldPendingUnknown | 524288 | 0x80000 |
| adFieldPendingUnknownDelete | 1048576 | 0x100000 |

### 3.25 FilterGroupEnum (6 值) `00000546-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adFilterNone | 0 | 0x0 |
| adFilterPendingRecords | 1 | 0x1 |
| adFilterAffectedRecords | 2 | 0x2 |
| adFilterFetchedRecords | 3 | 0x3 |
| adFilterPredicate | 4 | 0x4 |
| adFilterConflictingRecords | 5 | 0x5 |

### 3.26 GetRowsOptionEnum (1 值) `00000542-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adGetRowsRest | -1 | 0xFFFFFFFFFFFFFFFF |

### 3.27 IsolationLevelEnum (9 值) `00000523-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adXactUnspecified | -1 | 0xFFFFFFFFFFFFFFFF |
| adXactChaos | 16 | 0x10 |
| adXactReadUncommitted | 256 | 0x100 |
| adXactBrowse | 256 | 0x100 |
| adXactCursorStability | 4096 | 0x1000 |
| adXactReadCommitted | 4096 | 0x1000 |
| adXactRepeatableRead | 65536 | 0x10000 |
| adXactSerializable | 1048576 | 0x100000 |
| adXactIsolated | 1048576 | 0x100000 |

### 3.28 LineSeparatorEnum (3 值) `00000577-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adLF | 10 | 0xA |
| adCR | 13 | 0xD |
| adCRLF | -1 | 0xFFFFFFFFFFFFFFFF |

### 3.29 LockTypeEnum (5 值) `0000051D-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adLockUnspecified | -1 | 0xFFFFFFFFFFFFFFFF |
| adLockReadOnly | 1 | 0x1 |
| adLockPessimistic | 2 | 0x2 |
| adLockOptimistic | 3 | 0x3 |
| adLockBatchOptimistic | 4 | 0x4 |

### 3.30 MarshalOptionsEnum (2 值) `00000540-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adMarshalAll | 0 | 0x0 |
| adMarshalModifiedOnly | 1 | 0x1 |

### 3.31 MoveRecordOptionsEnum (4 值) `00000573-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adMoveUnspecified | -1 | 0xFFFFFFFFFFFFFFFF |
| adMoveOverWrite | 1 | 0x1 |
| adMoveDontUpdateLinks | 2 | 0x2 |
| adMoveAllowEmulation | 4 | 0x4 |

### 3.32 ObjectStateEnum (5 值) `00000532-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adStateClosed | 0 | 0x0 |
| adStateOpen | 1 | 0x1 |
| adStateConnecting | 2 | 0x2 |
| adStateExecuting | 4 | 0x4 |
| adStateFetching | 8 | 0x8 |

### 3.33 ParameterAttributesEnum (3 值) `0000052B-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adParamSigned | 16 | 0x10 |
| adParamNullable | 64 | 0x40 |
| adParamLong | 128 | 0x80 |

### 3.34 ParameterDirectionEnum (5 值) `0000052C-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adParamUnknown | 0 | 0x0 |
| adParamInput | 1 | 0x1 |
| adParamOutput | 2 | 0x2 |
| adParamInputOutput | 3 | 0x3 |
| adParamReturnValue | 4 | 0x4 |

### 3.35 PersistFormatEnum (2 值) `00000548-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adPersistADTG | 0 | 0x0 |
| adPersistXML | 1 | 0x1 |

### 3.36 PositionEnum (3 值) `00000528-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adPosUnknown | -1 | 0xFFFFFFFFFFFFFFFF |
| adPosBOF | -2 | 0xFFFFFFFFFFFFFFFE |
| adPosEOF | -3 | 0xFFFFFFFFFFFFFFFD |

### 3.37 PositionEnum_Param (3 值) `A56187C5-D690-4037-AE32-A00EDC376AC3`
| 属性 | 10 | 16 |
|---|---|---|
| adPosUnknown | -1 | 0xFFFFFFFFFFFFFFFF |
| adPosBOF | -2 | 0xFFFFFFFFFFFFFFFE |
| adPosEOF | -3 | 0xFFFFFFFFFFFFFFFD |

### 3.38 PropertyAttributesEnum (5 值) `00000529-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adPropNotSupported | 0 | 0x0 |
| adPropRequired | 1 | 0x1 |
| adPropOptional | 2 | 0x2 |
| adPropRead | 512 | 0x200 |
| adPropWrite | 1024 | 0x400 |

### 3.39 RecordCreateOptionsEnum (6 值) `00000570-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adCreateCollection | 8192 | 0x2000 |
| adCreateStructDoc | -2147483648 | 0xFFFFFFFF80000000 |
| adCreateNonCollection | 0 | 0x0 |
| adOpenIfExists | 33554432 | 0x2000000 |
| adCreateOverwrite | 67108864 | 0x4000000 |
| adFailIfNotExists | -1 | 0xFFFFFFFFFFFFFFFF |

### 3.40 RecordOpenOptionsEnum (7 值) `00000571-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adOpenRecordUnspecified | -1 | 0xFFFFFFFFFFFFFFFF |
| adOpenSource | 8388608 | 0x800000 |
| adOpenOutput | 8388608 | 0x800000 |
| adOpenAsync | 4096 | 0x1000 |
| adDelayFetchStream | 16384 | 0x4000 |
| adDelayFetchFields | 32768 | 0x8000 |
| adOpenExecuteCommand | 65536 | 0x10000 |

### 3.41 RecordStatusEnum (18 值) `00000527-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adRecOK | 0 | 0x0 |
| adRecNew | 1 | 0x1 |
| adRecModified | 2 | 0x2 |
| adRecDeleted | 4 | 0x4 |
| adRecUnmodified | 8 | 0x8 |
| adRecInvalid | 16 | 0x10 |
| adRecMultipleChanges | 64 | 0x40 |
| adRecPendingChanges | 128 | 0x80 |
| adRecCanceled | 256 | 0x100 |
| adRecCantRelease | 1024 | 0x400 |
| adRecConcurrencyViolation | 2048 | 0x800 |
| adRecIntegrityViolation | 4096 | 0x1000 |
| adRecMaxChangesExceeded | 8192 | 0x2000 |
| adRecObjectOpen | 16384 | 0x4000 |
| adRecOutOfMemory | 32768 | 0x8000 |
| adRecPermissionDenied | 65536 | 0x10000 |
| adRecSchemaViolation | 131072 | 0x20000 |
| adRecDBDeleted | 262144 | 0x40000 |

### 3.42 RecordTypeEnum (3 值) `0000057D-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adSimpleRecord | 0 | 0x0 |
| adCollectionRecord | 1 | 0x1 |
| adStructDoc | 2 | 0x2 |

### 3.43 ResyncEnum (2 值) `00000544-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adResyncUnderlyingValues | 1 | 0x1 |
| adResyncAllValues | 2 | 0x2 |

### 3.44 SaveOptionsEnum (2 值) `0000057C-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adSaveCreateNotExist | 1 | 0x1 |
| adSaveCreateOverWrite | 2 | 0x2 |

### 3.45 SchemaEnum (46 值) `00000533-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adSchemaProviderSpecific | -1 | 0xFFFFFFFFFFFFFFFF |
| adSchemaAsserts | 0 | 0x0 |
| adSchemaCatalogs | 1 | 0x1 |
| adSchemaCharacterSets | 2 | 0x2 |
| adSchemaCollations | 3 | 0x3 |
| adSchemaColumns | 4 | 0x4 |
| adSchemaCheckConstraints | 5 | 0x5 |
| adSchemaConstraintColumnUsage | 6 | 0x6 |
| adSchemaConstraintTableUsage | 7 | 0x7 |
| adSchemaKeyColumnUsage | 8 | 0x8 |
| adSchemaReferentialContraints | 9 | 0x9 |
| adSchemaReferentialConstraints | 9 | 0x9 |
| adSchemaTableConstraints | 10 | 0xA |
| adSchemaColumnsDomainUsage | 11 | 0xB |
| adSchemaIndexes | 12 | 0xC |
| adSchemaColumnPrivileges | 13 | 0xD |
| adSchemaTablePrivileges | 14 | 0xE |
| adSchemaUsagePrivileges | 15 | 0xF |
| adSchemaProcedures | 16 | 0x10 |
| adSchemaSchemata | 17 | 0x11 |
| adSchemaSQLLanguages | 18 | 0x12 |
| adSchemaStatistics | 19 | 0x13 |
| adSchemaTables | 20 | 0x14 |
| adSchemaTranslations | 21 | 0x15 |
| adSchemaProviderTypes | 22 | 0x16 |
| adSchemaViews | 23 | 0x17 |
| adSchemaViewColumnUsage | 24 | 0x18 |
| adSchemaViewTableUsage | 25 | 0x19 |
| adSchemaProcedureParameters | 26 | 0x1A |
| adSchemaForeignKeys | 27 | 0x1B |
| adSchemaPrimaryKeys | 28 | 0x1C |
| adSchemaProcedureColumns | 29 | 0x1D |
| adSchemaDBInfoKeywords | 30 | 0x1E |
| adSchemaDBInfoLiterals | 31 | 0x1F |
| adSchemaCubes | 32 | 0x20 |
| adSchemaDimensions | 33 | 0x21 |
| adSchemaHierarchies | 34 | 0x22 |
| adSchemaLevels | 35 | 0x23 |
| adSchemaMeasures | 36 | 0x24 |
| adSchemaProperties | 37 | 0x25 |
| adSchemaMembers | 38 | 0x26 |
| adSchemaTrustees | 39 | 0x27 |
| adSchemaFunctions | 40 | 0x28 |
| adSchemaActions | 41 | 0x29 |
| adSchemaCommands | 42 | 0x2A |
| adSchemaSets | 43 | 0x2B |

### 3.46 SearchDirection (2 值) `00000547-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adSearchForward | 1 | 0x1 |
| adSearchBackward | -1 | 0xFFFFFFFFFFFFFFFF |

### 3.47 SearchDirectionEnum (2 值) `00000547-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adSearchForward | 1 | 0x1 |
| adSearchBackward | -1 | 0xFFFFFFFFFFFFFFFF |

### 3.48 SeekEnum (6 值) `00000552-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adSeekFirstEQ | 1 | 0x1 |
| adSeekLastEQ | 2 | 0x2 |
| adSeekAfterEQ | 4 | 0x4 |
| adSeekAfter | 8 | 0x8 |
| adSeekBeforeEQ | 16 | 0x10 |
| adSeekBefore | 32 | 0x20 |

### 3.49 StreamOpenOptionsEnum (3 值) `0000057A-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adOpenStreamUnspecified | -1 | 0xFFFFFFFFFFFFFFFF |
| adOpenStreamAsync | 1 | 0x1 |
| adOpenStreamFromRecord | 4 | 0x4 |

### 3.50 StreamReadEnum (2 值)
| 属性 | 10 | 16 |
|---|---|---|
| adReadAll | -1 | 0xFFFFFFFFFFFFFFFF |
| adReadLine | -2 | 0xFFFFFFFFFFFFFFFE |

### 3.51 StreamTypeEnum (2 值) `00000576-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adTypeBinary | 1 | 0x1 |
| adTypeText | 2 | 0x2 |

### 3.52 StreamWriteEnum (4 值) `0000057B-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adWriteChar | 0 | 0x0 |
| adWriteLine | 1 | 0x1 |
| stWriteChar | 0 | 0x0 |
| stWriteLine | 1 | 0x1 |

### 3.53 StringFormatEnum (1 值) `00000549-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adClipString | 2 | 0x2 |

### 3.54 XactAttributeEnum (4 值) `00000524-0000-0010-8000-00AA006D2EA4`
| 属性 | 10 | 16 |
|---|---|---|
| adXactCommitRetaining | 131072 | 0x20000 |
| adXactAbortRetaining | 262144 | 0x40000 |
| adXactAsyncPhaseOne | 524288 | 0x80000 |
| adXactSyncPhaseOne | 1048576 | 0x100000 |

## 4. 与 adovbs.inc 对照

- adovbs.inc 解析出 405 个 `Const`；typelib 枚举成员去重后 422 个。
- **共有 404 个，取值冲突 0**（含 `&H` 十六进制行）。
- inc 独有 1 个：`adErrURLIntegrViolSetColumns`（typelib 无此名；inc 里给 VB 脚本用的补充错误码）。
- typelib 独有 18 个：`adAffectAll adCmdUnspecified adConnectUnspecified adErrNotExecuting adExecuteRecord adFilterPredicate adFldUnspecified adLockUnspecified adOpenSource adOpenUnspecified adOptionUnspecified adSchemaReferentialContraints(注意 typelib 原生拼写就是 Contraints) adUseClientBatch adUseNone adXactAsyncPhaseOne adXactSyncPhaseOne stWriteChar stWriteLine`。
- 结论：以 typelib 为准做常量登记表时，inc 不是全集；反之 adovbs.inc 也不完全等价（拼写、补码）。C3 若走 typelib 折叠（b847/b848/b850 路线），msado28.tlb 可直接提供全部 422 个常量。
## 5. ADOX 2.8（msadox28.tlb，Microsoft ADO Ext. 2.8 for DDL and Security）

LibId `{00000600-0000-0010-8000-00AA006D2EA4}`；ProgID 族 `ADOX.Catalog` 等（CLSID 族 `{0000060x}`）。
结构 = 7 个 CoClass（Catalog/Table/Column/Index/Key/User/Group）+ 各自集合接口 + 10 个枚举；
其中 `_Collection / _DynaCollection` 与 ADODB 同名接口是引用复用（GUID `00000512/00000513` 相同）。
### 5.1 _Catalog
- GUID: `{00000603-0000-0010-8000-00AA006D2EA4}`

| 属性 | 类型 | 访问 | DID | 索引参数 |
|---|---|---|---|---|
| Tables | ADOX.Tables | R | 0 |  |
| ActiveConnection | Object | RW | 1 |  |
| Procedures | ADOX.Procedures | R | 2 |  |
| Views | ADOX.Views | R | 3 |  |
| Groups | ADOX.Groups | R | 4 |  |
| Users | ADOX.Users | R | 5 |  |

| 方法 | 返回 | 参数 | DID |
|---|---|---|---|
| let_ActiveConnection | Void | Object pVal[In MarshalAs=27] | 1 |
| Create | Object | String ConnectString[In MarshalAs=19] | 6 |
| GetObjectOwner | String | String ObjectName[In MarshalAs=19]; ADOX.ObjectTypeEnum ObjectType[In]; Object ObjectTypeId[In MarshalAs=27] | 7 |
| SetObjectOwner | Void | String ObjectName[In MarshalAs=19]; ADOX.ObjectTypeEnum ObjectType[In]; String UserName[In MarshalAs=19]; Object ObjectTypeId[In MarshalAs=27] | 8 |

### 5.2 Catalog
- GUID: `{00000603-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `_Catalog`

### 5.3 Tables
- GUID: `{00000611-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `_Collection`

| 属性 | 类型 | 访问 | DID | 索引参数 |
|---|---|---|---|---|
| Count | Int32 | R | 1610743808 |  |
| Item | ADOX.Table | R | 0 | Object Item[In MarshalAs=27] |

| 方法 | 返回 | 参数 | DID |
|---|---|---|---|
| GetEnumerator | Collections.IEnumerator |  | -4 |
| Refresh | Void |  | 1610743810 |
| Append | Void | Object Item[In MarshalAs=27] | 1610809345 |
| Delete | Void | Object Item[In MarshalAs=27] | 1610809346 |

### 5.4 _Table
- GUID: `{00000610-0000-0010-8000-00AA006D2EA4}`

| 属性 | 类型 | 访问 | DID | 索引参数 |
|---|---|---|---|---|
| Columns | ADOX.Columns | R | 0 |  |
| Name | String | RW | 1 |  |
| Type | String | R | 2 |  |
| Indexes | ADOX.Indexes | R | 3 |  |
| Keys | ADOX.Keys | R | 4 |  |
| Properties | ADOX.Properties | R | 5 |  |
| DateCreated | Object | R | 6 |  |
| DateModified | Object | R | 7 |  |
| ParentCatalog | ADOX.Catalog | RW | 8 |  |

| 方法 | 返回 | 参数 | DID |
|---|---|---|---|
| let_ParentCatalog | Void | ADOX.Catalog ppvObject[In MarshalAs=28] | 8 |

### 5.5 Table
- GUID: `{00000610-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `_Table`

### 5.6 Columns
- GUID: `{0000061D-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `_Collection`

| 属性 | 类型 | 访问 | DID | 索引参数 |
|---|---|---|---|---|
| Count | Int32 | R | 1610743808 |  |
| Item | ADOX.Column | R | 0 | Object Item[In MarshalAs=27] |

| 方法 | 返回 | 参数 | DID |
|---|---|---|---|
| GetEnumerator | Collections.IEnumerator |  | -4 |
| Refresh | Void |  | 1610743810 |
| Append | Void | Object Item[In MarshalAs=27]; ADOX.DataTypeEnum Type[In Optional Default=202]; Int32 DefinedSize[In Optional Default=0] | 1610809345 |
| Delete | Void | Object Item[In MarshalAs=27] | 1610809346 |

### 5.7 _Column
- GUID: `{0000061C-0000-0010-8000-00AA006D2EA4}`

| 属性 | 类型 | 访问 | DID | 索引参数 |
|---|---|---|---|---|
| Name | String | RW | 0 |  |
| Attributes | ADOX.ColumnAttributesEnum | RW | 1 |  |
| DefinedSize | Int32 | RW | 3 |  |
| NumericScale | Byte | RW | 4 |  |
| Precision | Int32 | RW | 5 |  |
| RelatedColumn | String | RW | 6 |  |
| SortOrder | ADOX.SortOrderEnum | RW | 7 |  |
| Type | ADOX.DataTypeEnum | RW | 8 |  |
| Properties | ADOX.Properties | R | 9 |  |
| ParentCatalog | ADOX.Catalog | RW | 10 |  |

| 方法 | 返回 | 参数 | DID |
|---|---|---|---|
| let_ParentCatalog | Void | ADOX.Catalog ppvObject[In MarshalAs=28] | 10 |

### 5.8 Column
- GUID: `{0000061C-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `_Column`

### 5.9 Indexes
- GUID: `{00000620-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `_Collection`

| 属性 | 类型 | 访问 | DID | 索引参数 |
|---|---|---|---|---|
| Count | Int32 | R | 1610743808 |  |
| Item | ADOX.Index | R | 0 | Object Item[In MarshalAs=27] |

| 方法 | 返回 | 参数 | DID |
|---|---|---|---|
| GetEnumerator | Collections.IEnumerator |  | -4 |
| Refresh | Void |  | 1610743810 |
| Append | Void | Object Item[In MarshalAs=27]; Object Columns[In MarshalAs=27] | 1610809345 |
| Delete | Void | Object Item[In MarshalAs=27] | 1610809346 |

### 5.10 _Index
- GUID: `{0000061F-0000-0010-8000-00AA006D2EA4}`

| 属性 | 类型 | 访问 | DID | 索引参数 |
|---|---|---|---|---|
| Name | String | RW | 0 |  |
| Clustered | Boolean | RW | 1 |  |
| IndexNulls | ADOX.AllowNullsEnum | RW | 2 |  |
| PrimaryKey | Boolean | RW | 3 |  |
| Unique | Boolean | RW | 4 |  |
| Columns | ADOX.Columns | R | 5 |  |
| Properties | ADOX.Properties | R | 6 |  |

### 5.11 Index
- GUID: `{0000061F-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `_Index`

### 5.12 Keys
- GUID: `{00000623-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `_Collection`

| 属性 | 类型 | 访问 | DID | 索引参数 |
|---|---|---|---|---|
| Count | Int32 | R | 1610743808 |  |
| Item | ADOX.Key | R | 0 | Object Item[In MarshalAs=27] |

| 方法 | 返回 | 参数 | DID |
|---|---|---|---|
| GetEnumerator | Collections.IEnumerator |  | -4 |
| Refresh | Void |  | 1610743810 |
| Append | Void | Object Item[In MarshalAs=27]; ADOX.KeyTypeEnum Type[In Optional Default=1]; Object Column[In MarshalAs=27]; String RelatedTable[In Optional Default=""]; String RelatedColumn[In Optional Default=""] | 1610809345 |
| Delete | Void | Object Item[In MarshalAs=27] | 1610809346 |

### 5.13 _Key
- GUID: `{00000622-0000-0010-8000-00AA006D2EA4}`

| 属性 | 类型 | 访问 | DID | 索引参数 |
|---|---|---|---|---|
| Name | String | RW | 0 |  |
| DeleteRule | ADOX.RuleEnum | RW | 1 |  |
| Type | ADOX.KeyTypeEnum | RW | 2 |  |
| RelatedTable | String | RW | 3 |  |
| UpdateRule | ADOX.RuleEnum | RW | 4 |  |
| Columns | ADOX.Columns | R | 5 |  |

### 5.14 Key
- GUID: `{00000622-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `_Key`

### 5.15 Procedures
- GUID: `{00000626-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `_Collection`

| 属性 | 类型 | 访问 | DID | 索引参数 |
|---|---|---|---|---|
| Count | Int32 | R | 1610743808 |  |
| Item | ADOX.Procedure | R | 0 | Object Item[In MarshalAs=27] |

| 方法 | 返回 | 参数 | DID |
|---|---|---|---|
| GetEnumerator | Collections.IEnumerator |  | -4 |
| Refresh | Void |  | 1610743810 |
| Append | Void | String Name[In MarshalAs=19]; Object Command[In MarshalAs=26] | 1610809345 |
| Delete | Void | Object Item[In MarshalAs=27] | 1610809346 |

### 5.16 Procedure
- GUID: `{00000625-0000-0010-8000-00AA006D2EA4}`

| 属性 | 类型 | 访问 | DID | 索引参数 |
|---|---|---|---|---|
| Command | Object | RW | 0 |  |
| Name | String | R | 1 |  |
| DateCreated | Object | R | 2 |  |
| DateModified | Object | R | 3 |  |

| 方法 | 返回 | 参数 | DID |
|---|---|---|---|
| let_Command | Void | Object pVar[In MarshalAs=27] | 0 |

### 5.17 Views
- GUID: `{00000614-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `_Collection`

| 属性 | 类型 | 访问 | DID | 索引参数 |
|---|---|---|---|---|
| Count | Int32 | R | 1610743808 |  |
| Item | ADOX.View | R | 0 | Object Item[In MarshalAs=27] |

| 方法 | 返回 | 参数 | DID |
|---|---|---|---|
| GetEnumerator | Collections.IEnumerator |  | -4 |
| Refresh | Void |  | 1610743810 |
| Append | Void | String Name[In MarshalAs=19]; Object Command[In MarshalAs=26] | 1610809345 |
| Delete | Void | Object Item[In MarshalAs=27] | 1610809346 |

### 5.18 View
- GUID: `{00000613-0000-0010-8000-00AA006D2EA4}`

| 属性 | 类型 | 访问 | DID | 索引参数 |
|---|---|---|---|---|
| Command | Object | RW | 0 |  |
| Name | String | R | 1 |  |
| DateCreated | Object | R | 2 |  |
| DateModified | Object | R | 3 |  |

| 方法 | 返回 | 参数 | DID |
|---|---|---|---|
| let_Command | Void | Object pVal[In MarshalAs=27] | 0 |

### 5.19 Users
- GUID: `{0000061A-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `_Collection`

| 属性 | 类型 | 访问 | DID | 索引参数 |
|---|---|---|---|---|
| Count | Int32 | R | 1610743808 |  |
| Item | ADOX.User | R | 0 | Object Item[In MarshalAs=27] |

| 方法 | 返回 | 参数 | DID |
|---|---|---|---|
| GetEnumerator | Collections.IEnumerator |  | -4 |
| Refresh | Void |  | 1610743810 |
| Append | Void | Object Item[In MarshalAs=27]; String Password[In Optional Default=""] | 1610809345 |
| Delete | Void | Object Item[In MarshalAs=27] | 1610809346 |

### 5.20 _User
- GUID: `{00000627-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `_User25`

| 属性 | 类型 | 访问 | DID | 索引参数 |
|---|---|---|---|---|
| Name | String | RW | 0 |  |
| Groups | ADOX.Groups | R | 5 |  |
| Properties | ADOX.Properties | R | 6 |  |
| ParentCatalog | ADOX.Catalog | RW | 7 |  |

| 方法 | 返回 | 参数 | DID |
|---|---|---|---|
| GetPermissions | ADOX.RightsEnum | Object Name[In MarshalAs=27]; ADOX.ObjectTypeEnum ObjectType[In]; Object ObjectTypeId[In MarshalAs=27] | 2 |
| SetPermissions | Void | Object Name[In MarshalAs=27]; ADOX.ObjectTypeEnum ObjectType[In]; ADOX.ActionEnum Action[In]; ADOX.RightsEnum Rights[In]; ADOX.InheritTypeEnum Inherit[In Optional Default=0]; Object ObjectTypeId[In MarshalAs=27] | 3 |
| ChangePassword | Void | String OldPassword[In MarshalAs=19]; String NewPassword[In MarshalAs=19] | 4 |
| let_ParentCatalog | Void | ADOX.Catalog ppvObject[In MarshalAs=28] | 7 |

### 5.21 _User25
- GUID: `{00000619-0000-0010-8000-00AA006D2EA4}`

| 属性 | 类型 | 访问 | DID | 索引参数 |
|---|---|---|---|---|
| Name | String | RW | 0 |  |
| Groups | ADOX.Groups | R | 5 |  |

| 方法 | 返回 | 参数 | DID |
|---|---|---|---|
| GetPermissions | ADOX.RightsEnum | Object Name[In MarshalAs=27]; ADOX.ObjectTypeEnum ObjectType[In]; Object ObjectTypeId[In MarshalAs=27] | 2 |
| SetPermissions | Void | Object Name[In MarshalAs=27]; ADOX.ObjectTypeEnum ObjectType[In]; ADOX.ActionEnum Action[In]; ADOX.RightsEnum Rights[In]; ADOX.InheritTypeEnum Inherit[In Optional Default=0]; Object ObjectTypeId[In MarshalAs=27] | 3 |
| ChangePassword | Void | String OldPassword[In MarshalAs=19]; String NewPassword[In MarshalAs=19] | 4 |

### 5.22 User
- GUID: `{00000627-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `_User`

### 5.23 Groups
- GUID: `{00000617-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `_Collection`

| 属性 | 类型 | 访问 | DID | 索引参数 |
|---|---|---|---|---|
| Count | Int32 | R | 1610743808 |  |
| Item | ADOX.Group | R | 0 | Object Item[In MarshalAs=27] |

| 方法 | 返回 | 参数 | DID |
|---|---|---|---|
| GetEnumerator | Collections.IEnumerator |  | -4 |
| Refresh | Void |  | 1610743810 |
| Append | Void | Object Item[In MarshalAs=27] | 1610809345 |
| Delete | Void | Object Item[In MarshalAs=27] | 1610809346 |

### 5.24 _Group
- GUID: `{00000628-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `_Group25`

| 属性 | 类型 | 访问 | DID | 索引参数 |
|---|---|---|---|---|
| Name | String | RW | 0 |  |
| Users | ADOX.Users | R | 4 |  |
| Properties | ADOX.Properties | R | 5 |  |
| ParentCatalog | ADOX.Catalog | RW | 6 |  |

| 方法 | 返回 | 参数 | DID |
|---|---|---|---|
| GetPermissions | ADOX.RightsEnum | Object Name[In MarshalAs=27]; ADOX.ObjectTypeEnum ObjectType[In]; Object ObjectTypeId[In MarshalAs=27] | 2 |
| SetPermissions | Void | Object Name[In MarshalAs=27]; ADOX.ObjectTypeEnum ObjectType[In]; ADOX.ActionEnum Action[In]; ADOX.RightsEnum Rights[In]; ADOX.InheritTypeEnum Inherit[In Optional Default=0]; Object ObjectTypeId[In MarshalAs=27] | 3 |
| let_ParentCatalog | Void | ADOX.Catalog ppvObject[In MarshalAs=28] | 6 |

### 5.25 _Group25
- GUID: `{00000616-0000-0010-8000-00AA006D2EA4}`

| 属性 | 类型 | 访问 | DID | 索引参数 |
|---|---|---|---|---|
| Name | String | RW | 0 |  |
| Users | ADOX.Users | R | 4 |  |

| 方法 | 返回 | 参数 | DID |
|---|---|---|---|
| GetPermissions | ADOX.RightsEnum | Object Name[In MarshalAs=27]; ADOX.ObjectTypeEnum ObjectType[In]; Object ObjectTypeId[In MarshalAs=27] | 2 |
| SetPermissions | Void | Object Name[In MarshalAs=27]; ADOX.ObjectTypeEnum ObjectType[In]; ADOX.ActionEnum Action[In]; ADOX.RightsEnum Rights[In]; ADOX.InheritTypeEnum Inherit[In Optional Default=0]; Object ObjectTypeId[In MarshalAs=27] | 3 |

### 5.26 Group
- GUID: `{00000628-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `_Group`

### 5.27 _Collection (同名接口，GUID 与 ADODB 一致，成员表见 §2)

### 5.28 _DynaCollection (同名接口，GUID 与 ADODB 一致，成员表见 §2)

### 5.29 Properties
- GUID: `{00000504-0000-0010-8000-00AA006D2EA4}`
- 直接父接口: `_Collection`

| 属性 | 类型 | 访问 | DID | 索引参数 |
|---|---|---|---|---|
| Count | Int32 | R | 1610743808 |  |
| Item | ADOX.Property | R | 0 | Object Item[In MarshalAs=27] |

| 方法 | 返回 | 参数 | DID |
|---|---|---|---|
| GetEnumerator | Collections.IEnumerator |  | -4 |
| Refresh | Void |  | 1610743810 |

### 5.30 Property
- GUID: `{00000503-0000-0010-8000-00AA006D2EA4}`

| 属性 | 类型 | 访问 | DID | 索引参数 |
|---|---|---|---|---|
| Value | Object | RW | 0 |  |
| Name | String | R | 1 |  |
| Type | ADOX.DataTypeEnum | R | 2 |  |
| Attributes | Int32 | RW | 3 |  |

### 5.C ADOX CoClass
| CoClass | CLSID | 默认接口 | 实现接口 | ProgID |
|---|---|---|---|---|
| CatalogClass | {00000602-0000-0010-8000-00AA006D2EA4} |  | _Catalog,Catalog | ADOX.Catalog |
| ColumnClass | {0000061B-0000-0010-8000-00AA006D2EA4} |  | _Column,Column | ADOX.Column |
| GroupClass | {00000615-0000-0010-8000-00AA006D2EA4} |  | _Group,_Group25,Group | ADOX.Group |
| IndexClass | {0000061E-0000-0010-8000-00AA006D2EA4} |  | _Index,Index | ADOX.Index |
| KeyClass | {00000621-0000-0010-8000-00AA006D2EA4} |  | _Key,Key | ADOX.Key |
| TableClass | {00000609-0000-0010-8000-00AA006D2EA4} |  | _Table,Table | ADOX.Table |
| UserClass | {00000618-0000-0010-8000-00AA006D2EA4} |  | _User,_User25,User | ADOX.User |

### 5.E1 ActionEnum (4 值)
| 属性 | 10 | 16 |
|---|---|---|
| adAccessGrant | 1 | 0x1 |
| adAccessSet | 2 | 0x2 |
| adAccessDeny | 3 | 0x3 |
| adAccessRevoke | 4 | 0x4 |

### 5.E2 AllowNullsEnum (4 值)
| 属性 | 10 | 16 |
|---|---|---|
| adIndexNullsAllow | 0 | 0x0 |
| adIndexNullsDisallow | 1 | 0x1 |
| adIndexNullsIgnore | 2 | 0x2 |
| adIndexNullsIgnoreAny | 4 | 0x4 |

### 5.E3 ColumnAttributesEnum (2 值)
| 属性 | 10 | 16 |
|---|---|---|
| adColFixed | 1 | 0x1 |
| adColNullable | 2 | 0x2 |

### 5.E4 DataTypeEnum (39 值)
| 属性 | 10 | 16 |
|---|---|---|
| adEmpty | 0 | 0x0 |
| adTinyInt | 16 | 0x10 |
| adSmallInt | 2 | 0x2 |
| adInteger | 3 | 0x3 |
| adBigInt | 20 | 0x14 |
| adUnsignedTinyInt | 17 | 0x11 |
| adUnsignedSmallInt | 18 | 0x12 |
| adUnsignedInt | 19 | 0x13 |
| adUnsignedBigInt | 21 | 0x15 |
| adSingle | 4 | 0x4 |
| adDouble | 5 | 0x5 |
| adCurrency | 6 | 0x6 |
| adDecimal | 14 | 0xE |
| adNumeric | 131 | 0x83 |
| adBoolean | 11 | 0xB |
| adError | 10 | 0xA |
| adUserDefined | 132 | 0x84 |
| adVariant | 12 | 0xC |
| adIDispatch | 9 | 0x9 |
| adIUnknown | 13 | 0xD |
| adGUID | 72 | 0x48 |
| adDate | 7 | 0x7 |
| adDBDate | 133 | 0x85 |
| adDBTime | 134 | 0x86 |
| adDBTimeStamp | 135 | 0x87 |
| adBSTR | 8 | 0x8 |
| adChar | 129 | 0x81 |
| adVarChar | 200 | 0xC8 |
| adLongVarChar | 201 | 0xC9 |
| adWChar | 130 | 0x82 |
| adVarWChar | 202 | 0xCA |
| adLongVarWChar | 203 | 0xCB |
| adBinary | 128 | 0x80 |
| adVarBinary | 204 | 0xCC |
| adLongVarBinary | 205 | 0xCD |
| adChapter | 136 | 0x88 |
| adFileTime | 64 | 0x40 |
| adPropVariant | 138 | 0x8A |
| adVarNumeric | 139 | 0x8B |

### 5.E5 InheritTypeEnum (5 值)
| 属性 | 10 | 16 |
|---|---|---|
| adInheritNone | 0 | 0x0 |
| adInheritObjects | 1 | 0x1 |
| adInheritContainers | 2 | 0x2 |
| adInheritBoth | 3 | 0x3 |
| adInheritNoPropogate | 4 | 0x4 |

### 5.E6 KeyTypeEnum (3 值)
| 属性 | 10 | 16 |
|---|---|---|
| adKeyPrimary | 1 | 0x1 |
| adKeyForeign | 2 | 0x2 |
| adKeyUnique | 3 | 0x3 |

### 5.E7 ObjectTypeEnum (6 值)
| 属性 | 10 | 16 |
|---|---|---|
| adPermObjProviderSpecific | -1 | 0xFFFFFFFFFFFFFFFF |
| adPermObjTable | 1 | 0x1 |
| adPermObjColumn | 2 | 0x2 |
| adPermObjDatabase | 3 | 0x3 |
| adPermObjProcedure | 4 | 0x4 |
| adPermObjView | 5 | 0x5 |

### 5.E8 RightsEnum (18 值)
| 属性 | 10 | 16 |
|---|---|---|
| adRightNone | 0 | 0x0 |
| adRightDrop | 256 | 0x100 |
| adRightExclusive | 512 | 0x200 |
| adRightReadDesign | 1024 | 0x400 |
| adRightWriteDesign | 2048 | 0x800 |
| adRightWithGrant | 4096 | 0x1000 |
| adRightReference | 8192 | 0x2000 |
| adRightCreate | 16384 | 0x4000 |
| adRightInsert | 32768 | 0x8000 |
| adRightDelete | 65536 | 0x10000 |
| adRightReadPermissions | 131072 | 0x20000 |
| adRightWritePermissions | 262144 | 0x40000 |
| adRightWriteOwner | 524288 | 0x80000 |
| adRightMaximumAllowed | 33554432 | 0x2000000 |
| adRightFull | 268435456 | 0x10000000 |
| adRightExecute | 536870912 | 0x20000000 |
| adRightUpdate | 1073741824 | 0x40000000 |
| adRightRead | -2147483648 | 0xFFFFFFFF80000000 |

### 5.E9 RuleEnum (4 值)
| 属性 | 10 | 16 |
|---|---|---|
| adRINone | 0 | 0x0 |
| adRICascade | 1 | 0x1 |
| adRISetNull | 2 | 0x2 |
| adRISetDefault | 3 | 0x3 |

### 5.E10 SortOrderEnum (2 值)
| 属性 | 10 | 16 |
|---|---|---|
| adSortAscending | 1 | 0x1 |
| adSortDescending | 2 | 0x2 |

## 6. JRO 2.6 与 RDS 备注
### 6.1 JRO 接口 (JRO 2.6.0 Type Library, LibId `AC3B8B4C-B6CA-11D1-9F31-00C04FC29D52`)
### 6.1.1 Filter
- GUID: `{D2D139E1-B6CA-11D1-9F31-00C04FC29D52}`

| 属性 | 类型 | 访问 | DID | 索引参数 |
|---|---|---|---|---|
| TableName | String | R | 1610743808 |  |
| FilterType | JRO.FilterTypeEnum | R | 1610743809 |  |
| FilterCriteria | String | R | 1610743810 |  |

### 6.1.2 Filters
- GUID: `{D2D139E2-B6CA-11D1-9F31-00C04FC29D52}`
- 直接父接口: `IEnumerable`

| 属性 | 类型 | 访问 | DID | 索引参数 |
|---|---|---|---|---|
| Count | Int32 | R | 1610743810 |  |
| Item | JRO.Filter | R | 0 | Object Index[In MarshalAs=27] |

| 方法 | 返回 | 参数 | DID |
|---|---|---|---|
| Refresh | Void |  | 1610743808 |
| GetEnumerator | Collections.IEnumerator |  | -4 |
| Append | Void | String TableName[In MarshalAs=19]; JRO.FilterTypeEnum FilterType[In]; String FilterCriteria[In MarshalAs=19] | 1610743812 |
| Delete | Void | Object Index[In MarshalAs=27] | 1610743813 |

### 6.1.3 IJetEngine
- GUID: `{9F63D980-FF25-11D1-BB6F-00C04FAE22DA}`

| 方法 | 返回 | 参数 | DID |
|---|---|---|---|
| CompactDatabase | Void | String SourceConnection[In MarshalAs=19]; String Destconnection[In MarshalAs=19] | 1610743808 |
| RefreshCache | Void | ADODB.Connection Connection[In MarshalAs=28] | 1610743809 |

### 6.1.4 IReplica
- GUID: `{D2D139E0-B6CA-11D1-9F31-00C04FC29D52}`

| 属性 | 类型 | 访问 | DID | 索引参数 |
|---|---|---|---|---|
| ActiveConnection | Object | RW | 1610743808 |  |
| ConflictFunction | String | RW | 1610743811 |  |
| ConflictTables | ADODB.Recordset | R | 1610743813 |  |
| DesignMasterId | Object | RW | 1610743814 |  |
| Priority | Int32 | R | 1610743816 |  |
| ReplicaId | Object | R | 1610743817 |  |
| ReplicaType | JRO.ReplicaTypeEnum | R | 1610743818 |  |
| RetentionPeriod | Int32 | RW | 1610743819 |  |
| Visibility | JRO.VisibilityEnum | R | 1610743821 |  |
| Filters | JRO.Filters | R | 1610743828 |  |

| 方法 | 返回 | 参数 | DID |
|---|---|---|---|
| let_ActiveConnection | Void | Object ppconn[In MarshalAs=27] | 1610743808 |
| CreateReplica | Void | String replicaName[In MarshalAs=19]; String description[In MarshalAs=19]; JRO.ReplicaTypeEnum ReplicaType[In Optional Default=2]; JRO.VisibilityEnum Visibility[In Optional Default=1]; Int32 Priority[In Optional Default=-1]; JRO.UpdatabilityEnum updatability[In Optional Default=0] | 1610743822 |
| GetObjectReplicability | Boolean | String objectName[In MarshalAs=19]; String objectType[In MarshalAs=19] | 1610743823 |
| SetObjectReplicability | Void | String objectName[In MarshalAs=19]; String objectType[In MarshalAs=19]; Boolean replicability[In] | 1610743824 |
| MakeReplicable | Void | String connectionString[In Optional Default=""]; Boolean columnTracking[In Optional Default=True] | 1610743825 |
| PopulatePartial | Void | String FullReplica[In MarshalAs=19] | 1610743826 |
| Synchronize | Void | String target[In MarshalAs=19]; JRO.SyncTypeEnum syncType[In Optional Default=3]; JRO.SyncModeEnum syncMode[In Optional Default=1] | 1610743827 |

### 6.1.5 JetEngine
- GUID: `{9F63D980-FF25-11D1-BB6F-00C04FAE22DA}`
- 直接父接口: `IJetEngine`

### 6.1.6 Replica
- GUID: `{D2D139E0-B6CA-11D1-9F31-00C04FC29D52}`
- 直接父接口: `IReplica`

### 6.2 JRO CoClass / 枚举
| CoClass | CLSID | 默认接口 | 实现接口 | ProgID |
|---|---|---|---|---|
| JetEngineClass | {DE88C160-FF2C-11D1-BB6F-00C04FAE22DA} |  | IJetEngine,JetEngine | JRO.JetEngine |
| ReplicaClass | {D2D139E3-B6CA-11D1-9F31-00C04FC29D52} |  | IReplica,Replica | JRO.Replica |

### 6.2.E1 FilterTypeEnum (2 值) `72769F94-BF78-11D1-AC4D-00C04FC29F8F`
| 属性 | 10 | 16 |
|---|---|---|
| jrFilterTypeTable | 1 | 0x1 |
| jrFilterTypeRelationship | 2 | 0x2 |

### 6.2.E2 ReplicaTypeEnum (4 值) `D2D139DF-B6CA-11D1-9F31-00C04FC29D52`
| 属性 | 10 | 16 |
|---|---|---|
| jrRepTypeNotReplicable | 0 | 0x0 |
| jrRepTypeDesignMaster | 1 | 0x1 |
| jrRepTypeFull | 2 | 0x2 |
| jrRepTypePartial | 3 | 0x3 |

### 6.2.E3 SyncModeEnum (3 值) `5EBA3970-061E-11D2-BB77-00C04FAE22DA`
| 属性 | 10 | 16 |
|---|---|---|
| jrSyncModeIndirect | 1 | 0x1 |
| jrSyncModeDirect | 2 | 0x2 |
| jrSyncModeInternet | 3 | 0x3 |

### 6.2.E4 SyncTypeEnum (3 值) `60C05416-B6D0-11D1-9F31-00C04FC29D52`
| 属性 | 10 | 16 |
|---|---|---|
| jrSyncTypeExport | 1 | 0x1 |
| jrSyncTypeImport | 2 | 0x2 |
| jrSyncTypeImpExp | 3 | 0x3 |

### 6.2.E5 UpdatabilityEnum (2 值) `B42FBFF6-B6CF-11D1-9F31-00C04FC29D52`
| 属性 | 10 | 16 |
|---|---|---|
| jrRepUpdFull | 0 | 0x0 |
| jrRepUpdReadOnly | 2 | 0x2 |

### 6.2.E6 VisibilityEnum (3 值) `6877D21A-B6CE-11D1-9F31-00C04FC29D52`
| 属性 | 10 | 16 |
|---|---|---|
| jrRepVisibilityGlobal | 1 | 0x1 |
| jrRepVisibilityLocal | 2 | 0x2 |
| jrRepVisibilityAnon | 4 | 0x4 |

### 6.3 RDS (msador28.tlb)
msador28.tlb，LibId `{00000300-0000-0010-8000-00AA006D2EA4}` v2.8）经同样方法转换后：**类型集是 ADODB 的引用子集**（Field/Fields/Recordset/Properties/_Collection 等 17 个接口 + 39 个枚举 + RecordsetClass，无 RDS 特有接口/CoClass），推断为 ADO 6.x 组件化包对 ADODB 接口布局的快照，供 RDS 客户端组件链接使用。经典 RDS 服务端/客户端对象（`RDSServer.DataFactory`、`DataSpace`、`MSDASC.DataFactory` 等）在本机注册表与上述 tlb 中均不可见（属 `msaddss.dll`，MDAC 组件化安装项，本机未装），如需枚举需另取带 msaddss.dll 的样本机。


## 7. C3 现状对照（b961 native ADO）与后续建议

### 7.1 现状
- `src/rtl/core/vb6forms/vb6forms_ado.c`（约 3140 行）实现 **native ADODB 对象模型**：
  `Connection / Recordset / Command / Stream / Fields / Field / Parameters / Parameter / Errors / Error / Properties / Property`
  全部为**进程内 raw IDispatch 对象**，底层走 **odbc32.dll 动态加载**（零导入库），**永不 CoCreateInstance msado*.dll**（见文件头注释与 `vb6com.c` b961 注释）。
- `vb6_CreateObject / vb6_NewObject` 对 `ADODB.*` ProgID 一律先命中 native 构造器（含不带版本号名，`TypeName` 保持 `Connection`/`Recordset`）。
- 动机（`vb6com.c` 注释记载）：目标机 Wow6432Node 下 `ADODB.Connection` 等 ProgID 可能**根本没注册** → `CLSIDFromProgID` 失败报 429；native 化后离线 Recordset/常见 ODBC 操作不再依赖 msado 注册状态。
- Adodc 控件（`vb6forms_adodc.c`，C30-5）把 ConnectionString 里的 OLEDB 串翻译成等价 ODBC 串，"底座"仍是 ACE。
- 前端 `driver_frontend.cpp commonProgIds` 仍含 `ADODB.Connection`（auto-typelib 探测）——若工程显式引用 msado28.tlb，早绑定走 b847/b848/b850 typelib 常量/枚举路线。

### 7.2 覆盖率（机械统计，名字出现在 vb6forms_ado.c 记为已接）

（下表由生成器自动计算，见"已接"列；注意仅按成员名去重匹配，未按对象种类细分——同名成员在不同接口出现时会同时标记。）

| 接口 | 属性 | 方法 | 已接 | 未接 | % |
|---|---|---|---|---|---|
| _ADO | 1 | 0 | 1 | 0 | 100% |
| _Collection | 1 | 2 | 2 | 1 | 67% |
| _Command | 12 | 4 | 12 | 4 | 75% |
| _Connection | 13 | 8 | 19 | 2 | 90% |
| _DynaCollection | 1 | 4 | 4 | 1 | 80% |
| _Parameter | 9 | 1 | 10 | 0 | 100% |
| _Record | 8 | 9 | 9 | 8 | 53% |
| _Recordset | 29 | 30 | 43 | 16 | 73% |
| _Stream | 8 | 13 | 20 | 1 | 95% |
| Command15 | 8 | 3 | 10 | 1 | 91% |
| Command25 | 9 | 4 | 12 | 1 | 92% |
| Connection15 | 13 | 7 | 18 | 2 | 90% |
| Error | 7 | 0 | 7 | 0 | 100% |
| Errors | 2 | 3 | 4 | 1 | 80% |
| Field | 13 | 2 | 14 | 1 | 93% |
| Field15 | 11 | 2 | 13 | 0 | 100% |
| Field20 | 12 | 2 | 13 | 1 | 93% |
| Fields | 2 | 8 | 8 | 2 | 80% |
| Fields15 | 2 | 2 | 3 | 1 | 75% |
| Fields20 | 2 | 4 | 4 | 2 | 67% |
| Parameters | 2 | 4 | 5 | 1 | 83% |
| Properties | 2 | 2 | 3 | 1 | 75% |
| Property | 4 | 0 | 4 | 0 | 100% |
| Recordset15 | 24 | 22 | 37 | 9 | 80% |
| Recordset20 | 28 | 28 | 41 | 15 | 73% |
| Recordset21 | 29 | 29 | 43 | 15 | 74% |

主力 12 类接口（不含事件与构造接口）合计成员 178，名字命中 native 149，覆盖率 84% ，未接面 29个



### 7.3 缺口与建议
1. **ADOX/JRO 完全未 native**（仓库无 `ADOX.`/`JRO.` 处理路径）。VB6 语料里 ADOX 常见于建库/压缩/权限；JRO 常见 `JetEngine.CompactDatabase`。如需补，JRO 一个类即可覆盖 90% 用例。
2. **事件族未接**：`ConnectionEventsVt / RecordsetEventsVt`（WillExecute/ConnectComplete/WillChangeRecord 等）——`WithEvents AdoConn As ADODB.Connection` 场景目前落空；与 form 事件源同族（A4 线），接线时参考本文 §2 事件节签名表。
3. **`Record` 族**（`ADODB.Record`，Recordset/Stream 之上的 URI 模型）未见 native 实现，语料若出现 `New ADODB.Record` 目前会失败；建议按 §2 表驱动补齐。
4. 常量面：422 个枚举成员可直接经 typelib 折叠（b847/b850 路线）从 msado28.tlb 取得，**无需**把 adovbs.inc 编进 RTL；且注意 §4 拼写差异（`adSchemaReferentialContraints`）。
5. DispId 表（§2 各表 DID 列）可作 raw-vtable 优化（b951 DispidCache 路线）时 msado 的期望值参照；但 DID 未覆盖全部成员，硬编码前需以 `IDispatch::GetIDsOfNames` 实测为准。

---
*接口、枚举、类、信息均为 msado28.tlb / msadox28.tlb / msjro.dll 反射机械导出， 2026-12-28 ，方法见文首。raw dump: `.build/ado_enum/{ado,adox,jro,rds}_dump.txt`*
