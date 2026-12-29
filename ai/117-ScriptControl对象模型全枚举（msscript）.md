# 117 - Microsoft Script Control 1.0 对象模型全枚举（msscript.ocx）

> 数据来源（本机抽取，方法同 ai/113–116）：
> - 类型库：`C:\Windows\SysWOW64\msscript.ocx` 内嵌 typelib，**LIBID `{0E59F1D2-1FBE-11D0-8FF2-00A0D10038BC}` v1.0**，库标识 `MSScriptControl`；原始 dump：`.build/sc_enum/sc_dump.txt`。
> - 文件版本 1.0.10240.16384（"Microsoft ? Script Control"）。
> - **⚠️ 本控件仅有 32 位**：`C:\Windows\System32\msscript.ocx` 不存在、64 位 CLSID 键 ABSENT、64 位进程创建实测 `REGDB_E_CLASSNOTREG (0x80040154)`。它包装的脚本引擎 `vbscript.dll`/`jscript.dll` 倒是有 64 位版——缺的只是 ScriptControl 宿主。
> - 活体证据（32 位进程实测）：`Language` 双引擎切换、`Eval`、`AddCode`+`Run`、`Procedures`/`Modules` 枚举、错误面、默认属性值——全部跑通，关键结论见 §4。
> - C3 现状：**未实现**（源码中 `ScriptControl` 字样仅命中 `ScriptItemize` DI 桩的同名参数，非实现）。

## 0. 库身份与注册表

| 项 | 值 |
|---|---|
| 库名 | Microsoft Script Control 1.0 |
| TypeLib | `{0E59F1D2-1FBE-11D0-8FF2-00A0D10038BC}` v1.0 |
| VB6 工程引用（.vbp 行样式） | `Reference=*\{0E59F1D2-1FBE-11D0-8FF2-00A0D10038BC}\1.0\0\..\..\..\Windows\SysWOW64\msscript.ocx#0#-2147483648` |
| ProgID（三个，同 CLSID） | `MSScriptControl.ScriptControl`、`MSScriptControl.ScriptControl.1`、**裸 `ScriptControl`** → 均 {0E59F1D5-1FBE-11D0-8FF2-00A0D10038BC}（`ScriptControl Object`） |
| 位宽 | **仅 32 位**（WOW 视图 InprocServer32=`SysWOW64\msscript.ocx`，ThreadingModel=`Apartment`；64 位视图整键缺失） |
| 依赖引擎 | VBScript（`vbscript.dll`，双位）/ JScript（`jscript.dll`，双位）；引擎 ProgID `VBScript`={B54F3741-…}、`JScript`={F414C260-…} |
| 规模 | 14 接口 / 6 CoClass + 1 常量模块 / 1 枚举（2 值）/ 21 方法 / 28 属性 |

---

## 1. CoClass

| CoClass | CLSID | 实现接口 | ProgID / 来源 |
|---|---|---|---|
| `ScriptControlClass` | {0E59F1D5-1FBE-11D0-8FF2-00A0D10038BC} | IScriptControl, ScriptControl, DScriptControlSource_Event | MSScriptControl.ScriptControl（唯一可 CreateObject） |
| `ErrorClass` | {0E59F1DE-…} | IScriptError, Error | 由 `.Error` 属性返回 |
| `ModuleClass` | {0E59F1DC-…} | IScriptModule, Module | 由 `.Modules` 返回 |
| `ModulesClass` | {0E59F1DD-…} | IScriptModuleCollection, Modules | `.Modules` |
| `ProcedureClass` | {0E59F1DA-…} | IScriptProcedure, Procedure | `.Procedures` 元素 |
| `ProceduresClass` | {0E59F1DB-…} | IScriptProcedureCollection, Procedures | `.Procedures` |
| （常量模块） | `ScriptControlConstants` {AE311340-082C-11D0-95DE-00A02463AB28} | TKIND_MODULE（interop 落成 CLASS 空实现）——内含 §3 状态常量的模块级镜像 | — |

---

## 2. 接口全成员

### 2.1 `IScriptControl`
- GUID: `{0E59F1D3-1FBE-11D0-8FF2-00A0D10038BC}`

| 属性 | 类型 | 访问 | DID | 备注（实测默认值） |
|---|---|---|---|---|
| Language | String | RW | 1500 | 写 `"VBScript"`/`"JScript"`（实测双引擎切换 OK） |
| State | ScriptControlStates | RW | 1501 | **实测陷阱**：Language 设置成功、Eval/Run 均正常执行后，`State` 回读仍为 **0(Initialized)**——与"设 Language 变 Connected"的文档预期不符，勿依赖该属性做状态判断 |
| SitehWnd | Long | RW | 1502 | 脚本 UI 挂靠窗口 |
| Timeout | Long | RW | 1503 | **默认 10000**（毫秒；0=无限） |
| AllowUI | Boolean | RW | 1504 | **默认 True** |
| UseSafeSubset | Boolean | RW | 1505 | **默认 False** |
| Modules | MSScriptControl.Modules | R | 1506 | AddCode 后含 "Global" |
| Error | MSScriptControl.Error | R | 1507 | 永不为 Nothing，见 §2.3 |
| CodeObject | Object | R | 1000 | 脚本全局对象（可 `.属性` 直读全局变量/对象） |
| Procedures | MSScriptControl.Procedures | R | 1001 | AddCode 定义的 Sub/Function 目录 |

| 方法 | 返回 | 参数（DID） |
|---|---|---|
| AddCode | Void | `Code As String`（2000） |
| Eval | Variant | `Expression As String`（2001） |
| ExecuteStatement | Void | `Statement As String`（2002） |
| Run | Variant | `ProcedureName As String, ParamArray`——typelib 签名 `ProcedureName As String; Parameters As Variant()` 按引用（2003）；**VB6 惯写 `sc.Run "Proc", Array(a,b)`**，实测 dispatch 层散参亦可 |
| AddObject | Void | `Name As String, Object As Object, [AddMembers As Boolean=False]`（2500）——把宿主对象注入脚本命名空间 |
| Reset | Void | 无（2501）——清空代码与注入对象，Language 保留 |
| _AboutBox | Void | 无（-552） |

### 2.2 `ScriptControl`（对象接口）
- GUID: `{0E59F1D3-…}`（同 IScriptControl 值）；父：`IScriptControl` + `DScriptControlSource_Event`

### 2.3 `IScriptError` / `Error`
- GUID: `{70841C78-067D-11D0-95D8-00A02463AB28}`

| 属性/方法 | 类型 | DID | 实测 |
|---|---|---|---|
| Number | Long | 201 | VBScript 原生错误号（如语法错=**1010**；`&H800A03F2` 的 dispid 面） |
| Source | String | 202 | "Microsoft VBScript 编译器错误" 等 |
| Description | String | 203 |
| HelpFile | String | 204 |
| HelpContext | Long | 205 |
| Text | String | -517 | 完整错误行文本 |
| Line | Long | 206 | **1-based 行号**（实测语法错 Line=1） |
| Column | Long | -529 | 1-based 列 |
| Clear | Void 方法 | 208 | 复位错误状态 |

### 2.4 `IScriptModule` / `IScriptModuleCollection`（Modules/Module）
- 模块 GUID `{70841C70-…}`：Name(0)/CodeObject(1000)/Procedures(1001) + AddCode/Eval/ExecuteStatement/Run（DID 同 §2.1 的 2000–2003）——**每模块独立代码域**。
- 集合 GUID `{70841C6F-…}`：`Item(Variant)`(0)/`Count`(1)/`Add(Name, [Object])`(2)/GetEnumerator(-4)。
- 实测：AddCode 后 `Modules.Item(1).Name="Global"`（`Item(0)` 越界，见 §4-1）。

### 2.5 `IScriptProcedure` / `IScriptProcedureCollection`（Procedures）
- 过程 GUID `{70841C73-…}`：Name(0)/NumArgs(100)/HasReturnValue(101)。
- 集合 GUID `{70841C71-…}`：`Item(Variant)`(0)/`Count`(1)/GetEnumerator(-4)。

### 2.6 `DScriptControlSource`（事件源）
- GUID: `{8B167D60-8605-11D0-ABCB-00A0C90FFFC0}`，**IUnknown 派生 vtable 事件接口**（同 ai/114 §2.2 的形态）

| 事件 | 参数 | DID |
|---|---|---|
| Error | （无参——详情走 `.Error` 属性） | 3000 |
| Timeout | （无参——超时中断） | 3001 |

- VB6 `WithEvents sc As MSScriptControl.ScriptControl` 可挂；`_Event`/`SinkHelper`/`EventProvider` 为 interop 产物不计入原始模型。

---

## 3. 枚举（唯一，2 值）

### 3.1 `ScriptControlStates`
| 成员 | 10 | 16 |
|---|---|---|
| Initialized | 0 | 0x0 |
| Connected | 1 | 0x1 |

注意：**没有 `Live` 值**（个别旧文档提及第三态，本 typelib 只有两个）。`ScriptControlConstants` 模块镜像同名常量（interop 不导出模块常量，登记时以本表为准）。

---

## 4. 活体实测结论（本批最有价值的部分，32 位进程全部复验）

1. **集合是 1-based**：`Procedures.Item(0)` / `Modules.Item(0)` 直接抛 **`0x800A0009`**（VBScript "下标越界"），`Item(1)` 才取到 `Add3`；`Item("Add3")` 按名索引亦可；`For Each` 遍历正常。**MS 早期示例代码里的 0 基写法在真机是错的**——C3 若做内置镜像，必须按 1 基对齐（连异常码一起）。
2. `Run("Add3",1,2,3)` 与 `Run("Add3",Array(1,2,3))` 两形态在 dispatch 层都归一（typelib 声明 `Object[]& Parameters`），实测求值 6 ✓。
3. 默认属性实测：`Timeout=10000`、`AllowUI=True`、`UseSafeSubset=False`；`State` 全程回读 0（见 §2.1 陷阱注记，语法错前后皆 0）。
4. 语法错误链：`AddCode "Function broken("` → 抛 **`0x800A03F2`**（"缺少 ')'"），`State` 回落 0，`Error.Number=1010`、`Error.Line=1`、`Source="Microsoft VBScript 编译器错误"`——异常 HRESULT 与 Error 对象双通道都在，C3 转发时勿吞 `Error.*` 面。
5. 双引擎切换同一实例 OK（JScript 6*7=42、VBScript 6*7=42）。

---

## 5. VB6 惯用法画像

```vb
Dim sc As New MSScriptControl.ScriptControl   ' 或 CreateObject("MSScriptControl.ScriptControl")
sc.Language = "VBScript"
sc.AddObject "Host", Me, True                  ' 脚本里可直接调宿主窗体方法
sc.AddCode "Function F(x): F = x * 2: End Function"
Debug.Print sc.Run("F", Array(21))             ' 42
Debug.Print sc.Procedures(1).Name              ' 注意 1-based
sc.ExecuteStatement "Host.Caption = ""done"""
```

语料检索特征：`CreateObject("MSScriptControl.ScriptControl")`、`sc.Language = "VBScript"`、`.AddCode`、`.Run `、`CodeObject`。

## 6. C3 现状与路线建议

**现状**：无实现。

| 路线 | 判断 |
|---|---|
| A. 晚绑定真 COM（x86） | 可行且最顺——IScriptControl 是标准 dual 接口（DID 全带），通用 IDispatch 底座直接可用；**但 x64 产物必死**（64 位无此控件，实测 0x80040154），CI 只在 x86 gui job 有意义。回归点：`Run` 的 SAFEARRAY(VARIANT) 装箱、`Eval` 返回 Variant、`Error` 子对象链。 |
| B. 早绑定 typelib 引用 | `{0E59F1D2-…}` 1.0 走 b847/b850 线；本库常量面极小（1 枚举 2 值），收益主要是 `Dim sc As New ScriptControl` 静态化。 |
| C. native 复刻（x64 补位/摆脱 msscript 依赖时） | ScriptControl 本质是 `vbscript.dll` 的薄宿主：CoCreate CLSID_VBScript({B54F3741-…})/JScript({F414C260-…}) 语言对象后即得 `Eval/ExecuteStatement/AddCode` 同款 dispid（引擎本身暴露同名成员），`Procedures/Modules` 目录与 `Timeout/State` 状态机需要自记账——量级约等于 ai/040 FSO 的一小节；且双位可用（vbscript.dll 有 64 位）。与 ai/036/037 的 VBScript 内建引擎规划同源，可并线考虑。 |

**建议**：语料出现即走 A（x86）；要支持 x64 或"无 msscript 环境"才启动 C，并同步吸收 §4 的 1-based/异常码行为差异。

## 7. 导注与勘误

1. interop 把常量模块 `ScriptControlConstants` 落成空 CLASS（IMPL 为空）——非接口非真类，登记接口表时剔除（§1 已注明）。
2. `ScriptControl` 与 `IScriptControl` **GUID 同值** {0E59F1D3-…}（对象接口=方法接口 IID 复用），`Error`/`IScriptError` 同理 {70841C78-…}；本库其余"裸名接口"（Module/Modules/Procedure/Procedures）也都是别名对，成员表只在带 `I` 前缀节展开。
3. `Run` 的 `Parameters` 在 typelib 是**按引用 VARIANT 数组**（interop 呈现 `Object[]&`），`RegRead` 无此参数形态——与 ai/116 的 `Object&` 同类，装箱走 R6 线。
4. 裸 ProgID `ScriptControl`（不带前缀）也注册了——语料检索别漏。
5. 本控件 XP 起 32 位常驻、从未出 64 位版；微软已宣布 Script Control 属遗留组件但至今随系统提供。**若目标含 x64 产物，§6-C 是唯一路**。

---

## 8. 依赖面实测（dumpbin /dependents + 32 位进程模块快照）

**静态导入（dumpbin）**：

| 模块 | 导入表 |
|---|---|
| `msscript.ocx` | msvcrt / USER32 / OLEAUT32 / OLE32 / KERNEL32 / ADVAPI32 / GDI32 —— **不直链任何脚本引擎**（引擎是运行期 CoCreate） |
| `vbscript.dll` | 基础 7 + **iertutil.dll** |
| `jscript.dll` | 基础 + **iertutil.dll**、SHLWAPI、api-ms-win-downlevel-version |

**运行期新增模块（Get-Process.Modules 差分，32 位）**：

| 动作 | 新载入 |
|---|---|
| `CreateObject("MSScriptControl.ScriptControl")` | msscript.ocx、sxs.dll（manifest 激活） |
| `Language = "VBScript"`（首次执行） | **vbscript.dll**（延迟加载证实）、iertutil.dll、coml2.dll、netutils.dll、srvcli.dll（后三个是 vbscript→iertutil 的间接链） |
| `Language = "JScript"` | **jscript.dll**、**jscript9legacy.dll**（Win7+ 经典 JScript 实为 jscript9 的 legacy 壳） |

**结论**：
1. 依赖全部是 **Windows 自带系统 DLL**，无第三方/无随 VB6 分发的额外文件；目标机（Vista+）默认齐。
2. msscript 与引擎解耦：真正干活的是 `vbscript.dll`/`jscript.dll`，msscript 只是记账宿主（Procedure/Module 目录、State/Timeout 状态机）。
3. 对 §6 路线的含义：**路线 A** 需要 msscript.ocx（仅 32 位）+ 引擎（双位）；**路线 C（直包 CoCreate CLSID_VBScript {B54F3741-…}）依赖面反而更小**——只要 vbscript.dll + iertutil 链，绕开 msscript.ocx 与 sxs，且天然支持 x64（64 位 vbscript.dll 存在）。语言对象本身即暴露 `Eval/AddCode/Run` 同款 dispid，msscript 之上无需再引任何 DLL。
4. `AddObject` 注入宿主对象走标准 IDispatch，无额外依赖。

### 8b. 裸引擎对象 ≠ ScriptControl 替身（2026-12-28 实测，双位）

`New-Object -ComObject VBScript`（即 CoCreate {B54F3741-…}）在 32/64 位都能创建，但其 IDispatch 面**没有 `Eval/AddCode/Run`**（GetIDsOfNames 失败），只有空目录属性（Procedures/Modules 可读、Count=0）。结论：
- msscript 不是"把成员转发给 CoCreate 裸对象"的壳——它走 **`IActiveScript`/`IActiveScriptParse` 协议**（`jscript.h` 为公开 SDK 头，GUID 常量齐）：SetScriptSite → ParseScriptText → GetScriptDispatch("") 拿脚本根 dispatch → 过程调用在 dispatch 上做。
- 因此 §6 路线 C 的正确形态 = **"迷你 msscript"**：`IActiveScript`(引擎) + C3 自记账 `Procedures/Modules/State/Timeout/Reset/AddObject` 目录面 + `IActiveScriptSite::OnScriptError` 转 `Error` 对象（IActiveScriptError 的 exception 就是 0x800A… VBScript 原生错误码，Line/Column/Source 天然对齐 §2.3）。
- 收益：**去 msscript.ocx + 去 sxs + x64 可用**（vbscript.dll/jscript.dll 双位）；保留 vbscript→iertutil 链（要连引擎一起砍=ai/037 内建引擎课题，另一量级，触发条件见 §9-3）。

---

## 9. 砍依赖的分层结论（源码零改动前提下）

| 层 | 砍掉 | 保住 | 手段 | 工作量 |
|---|---|---|---|---|
| **L0 免注册**（ComLib=/manifest，Fix 160 已有） | 注册表依赖 | 仅 32 位 | 现成 | ≈0，**但 x64 无解（64 位 DLL 根本不存在）**，不推荐 |
| **L2 内建引擎（终态，2026-12-28 升级为正式方向）** | vbscript.dll/jscript.dll/msscript.ocx 全链 | —— | **两板斧**：①编译期提取——AddCode/Eval 实参为源码字面量时，C3 直接用自家 VB6 前端把 VBScript（⊂VB6 语法，见 ai/012）编成原生过程表，运行时 ScriptControl 只是目录门面；②动态文本兜底——内置 VB 表达式子集解释器（与 ai/025 Lambda 线同基座），覆盖"公式串来自 DB/用户输入"场景 | 中等（远小于全量 VBScript 引擎）。**驱动因素已核实**：微软 2023-10 正式弃用 VBScript（仅 vbscript.dll），Phase 1=FOD 化（24H2 起默认开），Phase 2≈**2027 默认禁用**，Phase 3=从 Windows 整体删除。依赖 vbscript 的 L1 只剩桥梁价值 |

**真 COM（路线 A）保留为对照组**：仿 C3_REGEXP_PREFER_MS/C3_DICT_PREFER_MS 先例加 `C3_SCRIPT_PREFER_MS` 环境开关——在 Win10 LTSC 2021/早期 Win11（不在弃用范围）上仍可用真引擎交叉验证内建实现的语义偏差。

| **L1 迷你 msscript（降级为桥梁）** | msscript.ocx | vbscript/jscript 引擎 | 见 §8b | 仅当"2027 前需要 x64 且内建线未就绪"才做 |

"不影响已有代码运行方式"的保证点（L1）：VB6 源码的 `CreateObject` 串、ProgID 大小写、`New MSScriptControl.ScriptControl` 早绑定（引用 typelib 时走 b847 线）、成员名/DID、`Error.Number` 0x800A… 域、集合 1-based——全部按本文档 §0–§4 原样实现即可，源码一行不动；唯一需自测对齐的是 msscript 的怪癖（State 恒 0、`0x800A0009` 越界码）。

---

## 10. C3 实现：QuickJS 后端（2026-12-29）与差异标注

C3 已内建原生 `MSScriptControl.ScriptControl`（ComLib 注册；裸 `ScriptControl` 同样路由），**不依赖 msscript.ocx / vbscript.dll / jscript.dll**，x64 与 x86 均可运行。实现：`src/rtl/core/vb6com/vb6com_script.c`；脚本引擎为 vendored **QuickJS-ng v0.19.0**（`src/rtl/core/quickjs/`，MIT）。测试夹具：`tests/scriptcontrol_qjs/sc_qjs.vbp`（`run_tests.ps1` 的 `scriptcontrol_qjs` / `scriptcontrol_qjs_x86`）。

**Language 选项一律忽略（用户决定）**：`Language` 属性照常可读可写（读回最后一次写入值；从未设置时返回 `"JScript"`），但无论设置 `"VBScript"`、`"JScript"` 还是其它值，实际执行的永远是 QuickJS 的 **JavaScript（ES2025）语法**。VBScript 语法与旧 js9 专有扩展（`ActiveXObject` 等）不兼容——两者语法均已过时，统一到现代 JS。

与微软 msscript 的行为差异（语义以 QuickJS 为准）：

| 项 | 微软 msscript | C3 实现（QuickJS） |
|---|---|---|
| 脚本语言 | Language 选择 VBScript / JScript | **Language 忽略**，恒为 QuickJS JS（ES2025） |
| 脚本错误码 | `0x800A…` 域（如语法错 0x800A03EA） | `Err.Number` 恒为 **1000**（`Error.Number` 同）；`Error.Source="QuickJS"`；`Line`/`Column` 取自 QuickJS 异常栈；`Description` 为 `"<ErrorName>: <message>"` |
| 越界下标（Procedures(i)/Modules(i)） | 0x800A0009 | 沿用 9（"下标越界"） |
| 枚举 `_NewEnum` | 有（支持 For Each） | **无 `_NewEnum`**；集合按 1-based 索引或名字取值 |
| `Modules` | Global + 代码块模块 | 仅 `Global`（`Modules.Count=1`） |
| `Procedures` | 过程目录 | globalThis 上非内建函数（内建名在建引擎时快照剔除）；`NumArgs` = JS `function.length`；`HasReturnValue` = 是否返回非 undefined |
| `CodeObject` | 模块级代码对象 | 读写 globalThis 变量（未定义返回 Empty） |
| `AddObject` 注入对象 | IDispatch 属性/方法 | 经 JS Proxy 暴露：属性读/写、方法调用、默认成员调用 `Host('k')`、`Host.Item('k')` 均可用；**零参成员按属性取值**（`Host.Keys` 返回数组；`Host.Keys()` 会报 "not a function"） |
| 返回值转换 | VARIANT | JS 数组→Variant 数组（1-based SAFEARRAY of VARIANT，可作 `Run` 参数回传）；字符串/数字/布尔/null→对应 VARIANT；对象→VT_DISPATCH |
| `Timeout` | 毫秒 | 毫秒（默认 10000），用 `JS_SetInterruptHandler` 中断超时脚本 |
| `Reset` | 清代码/对象 | 销毁并重建 QuickJS 引擎，释放全部 AddObject 宿主引用 |
| `Run` | `Run "F", a, b` / 数组 | 两者皆可；支持 `Run "F"`（无参）、过程名大小写敏感（JS 全局） |
| `State` / `SiteHWND` / `AllowUI` / `UseSafeSubset` | 有状态机 / OCR 安全子集 | 仅存值（`State` 恒 0；`AllowUI`/`UseSafeSubset` 不影响执行） |

---

*接口/类/GUID/DID/枚举为 msscript.ocx typelib 反射机械导出；§0 注册表、§4 全部行为、§8 依赖链为 32 位活体实测（2026-12-28）。原始 dump：`.build/sc_enum/sc_dump.txt`。*
