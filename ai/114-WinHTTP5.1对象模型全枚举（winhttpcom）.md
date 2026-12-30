# 114 - WinHTTP 5.1 对象模型全枚举（winhttpcom.dll，Microsoft WinHTTP Services, version 5.1）

> 数据来源（本机抽取，非二手资料）：
> - 类型库：`C:\Windows\System32\winhttpcom.dll` 内嵌 typelib，**LIBID `{662901FC-6951-4854-9EB2-D9A2570F2B2E}` v5.1**。
> - 抽取方法：`oleaut32!LoadTypeLibEx`（REGISTER_NEVER）→ `TypeLibConverter` 互操作集 → 反射枚举（同 ai/113 管线；脚本 `.build/winhttp_enum/`，dump 原始行 `.build/winhttp_enum/winhttp_dump.txt`）。
> - 实测环境：Windows 11 24H2（`winhttpcom.dll` 文件版本 10.0.26100.8328，FileDescription "Windows COM interface for WinHttp"；COM 接口版本恒为 5.1，即 WinHTTP API 的长期 ABI 版本号）。
> - 活体校验：**32 位与 64 位进程** `CLSIDFromProgID + CreateInstance("WinHttp.WinHttpRequest.5.1")` 均成功（`SysWOW64\WindowsPowerShell` 实测）。
> - C3 现状：**从未实现**（用户确认，未查源码）。本文即该组件的完整对象模型底座。

---

## 0. 库身份与注册表（实测）

| 项 | 值 |
|---|---|
| 库名 | Microsoft WinHTTP Services, version 5.1 |
| TypeLib GUID | `{662901FC-6951-4854-9EB2-D9A2570F2B2E}`，版本 5.1（注册表仅此一版） |
| DLL | `C:\Windows\System32\winhttpcom.dll`（64 位）+ `C:\Windows\SysWOW64\winhttpcom.dll`（32 位）；Wow6432Node 注册路径写 `system32`，由 WOW 文件重定向解析到 SysWOW64 |
| VB6 工程引用（.vbp 行样式） | `Reference=*\{662901FC-6951-4854-9EB2-D9A2570F2B2E}\5.1\0\..\..\..\Windows\System32\winhttpcom.dll#0#-2147483648` |
| ThreadingModel | `Apartment`（32/64 相同；进程需先 `CoInitialize`） |
| ProgID | **仅 `WinHttp.WinHttpRequest.5.1` 一个**。无版本无关别名：`WinHttp.WinHttpRequest` 双位实测均 `CO_E_CLASSSTRING (0x800401F3)`——写代码必须带 `.5.1` |
| CoClass CLSID | `{2087C2F4-2CEF-4953-A8AB-66779B670495}`（注册表与 typelib `WinHttpRequestClass` 一致） |
| 依赖 | 底层即系统 `winhttp.dll`（非 COM 的原生 WinHTTP API），无额外运行时安装需求，所有现代 Windows 自带 |

类型总量（typelib 实测）：**1 CoClass、4 接口（其中 2 个为 interop 派生件）、4 枚举、34 枚举值、12 方法、6 属性、4 事件**。

---

## 1. CoClass

| CoClass | CLSID | 实现接口 | ProgID | VB6 创建 |
|---|---|---|---|---|
| `WinHttpRequestClass` | `{2087C2F4-2CEF-4953-A8AB-66779B670495}` | `IWinHttpRequest`, `WinHttpRequest`, `IWinHttpRequestEvents_Event`（connect point 事件源） | `WinHttp.WinHttpRequest.5.1` | `CreateObject("WinHttp.WinHttpRequest.5.1")` |

- typelib 中 `WinHttpRequest` **接口**（GUID 与 `IWinHttpRequest` 相同 `{016FE2EC-…}`）是 "对象接口 = 方法接口 + 事件接口" 的组合声明；早绑定引用时 `Dim xhr As WinHttpRequest` 即可同时拿到方法 + `WithEvents`。
- 该库**只有这一个类**；无集合类、无工厂。

---

## 2. 接口全成员

### 2.1 `IWinHttpRequest`
- GUID: `{016FE2EC-B2C8-45F8-B23B-39E53A75396B}`（`WinHttpRequest` 接口同 GUID）
- IDispatch 派生（成员带 DispId，可晚绑定）

| 属性 | 类型 | 访问 | DID | 索引参数 |
|---|---|---|---|---|
| `Option` | Variant | RW | 6 | `WinHttpRequestOption Option`（**索引属性，但非默认成员**——本 typelib 无 DID 0 成员，VB6 必须写全 `xhr.Option(9)`，不能缩写 `xhr(9)`） |
| `Status` | Long | R | 7 | |
| `StatusText` | String | R | 8 | |
| `ResponseText` | String | R | 9 | 按响应头 charset 解码；无 charset 时按系统 ANSI |
| `ResponseBody` | Variant(Byte()) | R | 10 | 原始字节数组 |
| `ResponseStream` | Variant(IStream) | R | 11 | 供 ADODB.Stream/IStream 消费者 |

| 方法 | 返回 | 参数（DID） |
|---|---|---|
| `Open` | Void | `Method As String, Url As String, [Async As Variant=False]`（1） |
| `SetRequestHeader` | Void | `Header As String, Value As String`（2） |
| `GetResponseHeader` | String | `Header As String`（3） |
| `GetAllResponseHeaders` | String | 无（4） |
| `Send` | Void | `[Body As Variant]`（5）——省略=GET 无体；String/Byte()/VT_EMPTY 皆可 |
| `Abort` | Void | 无（12） |
| `SetProxy` | Void | `ProxySetting As Long, [ProxyServer As Variant], [BypassList As Variant]`（13） |
| `SetCredentials` | Void | `UserName As String, Password As String, Flags As Long`（14） |
| `WaitForResponse` | Boolean | `[Timeout As Variant]`（15）——仅 `Async=True` 时有意义，超时返回 False 不报错 |
| `SetTimeouts` | Void | `ResolveTimeout, ConnectTimeout, SendTimeout, ReceiveTimeout As Long`（毫秒，默认 0/60000/30000/30000）（16） |
| `SetClientCertificate` | Void | `ClientCertificate As String`（证书存储路径，双向 TLS）（17） |
| `SetAutoLogonPolicy` | Void | `AutoLogonPolicy As WinHttpRequestAutoLogonPolicy`（18） |

DID 19/20 未见（typelib 无 `PutRequestHeader` 之类），集合即上表 **12 个方法、6 个属性，全量无遗漏**。

### 2.2 `IWinHttpRequestEvents`（事件源接口）
- GUID: `{F97F4E15-B787-4212-80D1-D380CBBF982E}`
- 互操作标记 InterfaceType=`1`（IUnknown 派生 **vtable 事件接口，非 dispinterface**；经 connect point 挂接）

| 事件方法 | 返回 | 参数 |
|---|---|---|
| `OnResponseStart` | Void | `Status As Long, ContentType As String` |
| `OnResponseDataAvailable` | Void | `Data As Byte()`（ByRef，`MarshalAs=29` = VT_ARRAY\|VT_UI1） |
| `OnResponseFinished` | Void | 无 |
| `OnError` | Void | `ErrorNumber As Long, ErrorDescription As String` |

- interop 同时生成了 `IWinHttpRequestEvents_Event`（add_/remove_ 对）与各 `*EventHandler`/`SinkHelper` 类——这些是 **TypeLibConverter 的 .NET 产物，不在原始 typelib 的接口语义内**，枚举原始对象时无需关心；C3 若接事件需按 vtable sink（同 WinSubHook.iSubclass / Implements 路线）实现 `F97F4E15-…`。
- VB6 用法：`Private WithEvents xhr As WinHttp.WinHttpRequest` 收这 4 个事件（IDE 按 typelib source 接口生成 sink；早期绑定引用可用）。

### 2.3 `WinHttpRequest`
- GUID: `{016FE2EC-B2C8-45F8-B23B-39E53A75396B}`
- 组合：`IWinHttpRequest` + `IWinHttpRequestEvents_Event`（无自有成员）

---

## 3. 枚举全量（4 个，34 值）

### 3.1 `WinHttpRequestOption`（20 值）`{12782009-FE90-4877-9730-E5E183669B19}`
`xhr.Option(…)` 的索引常量，也是最常用的数字硬编码来源：

| 成员 | 10 | 16 | 说明（常用度排序阅读） |
|---|---|---|---|
| WinHttpRequestOption_UserAgentString | 0 | 0x0 | 默认 `Mozilla/5.0 (Windows NT ...) WinHTTP/...` |
| WinHttpRequestOption_URL | 1 | 0x1 | 读当前 URL（重定向后） |
| WinHttpRequestOption_URLCodePage | 2 | 0x2 | URL 编码页 |
| WinHttpRequestOption_EscapePercentInURL | 3 | 0x3 | |
| WinHttpRequestOption_SslErrorIgnoreFlags | 4 | 0x4 | 见 §3.4 |
| WinHttpRequestOption_SelectCertificate | 5 | 0x5 | |
| WinHttpRequestOption_EnableRedirects | 6 | 0x6 | 默认 True |
| WinHttpRequestOption_UrlEscapeDisable | 7 | 0x7 | |
| WinHttpRequestOption_UrlEscapeDisableQuery | 8 | 0x8 | |
| **WinHttpRequestOption_SecureProtocols** | **9** | **0x9** | **TLS 掩码，见 §3.3；头号坑位** |
| WinHttpRequestOption_EnableTracing | 10 | 0xA | |
| WinHttpRequestOption_RevertImpersonationOverSsl | 11 | 0xB | |
| WinHttpRequestOption_EnableHttpsToHttpRedirects | 12 | 0xC | |
| WinHttpRequestOption_EnablePassportAuthentication | 13 | 0xD | |
| WinHttpRequestOption_MaxAutomaticRedirects | 14 | 0xE | 默认 10 |
| WinHttpRequestOption_MaxResponseHeaderSize | 15 | 0xF | 默认 22KB |
| WinHttpRequestOption_MaxResponseDrainSize | 16 | 0x10 | |
| WinHttpRequestOption_EnableHttp1_1 | 17 | 0x11 | False=HTTP/1.0 |
| WinHttpRequestOption_EnableCertificateRevocationCheck | 18 | 0x12 | |
| WinHttpRequestOption_RejectUserpwd | 19 | 0x13 | 拒 URL 内嵌账密 |

### 3.2 `WinHttpRequestAutoLogonPolicy`（3 值）`{9D8A6DF8-13DE-4B1F-A330-67C719D62514}`
| 成员 | 10 | 16 |
|---|---|---|
| AutoLogonPolicy_Always | 0 | 0x0 |
| AutoLogonPolicy_OnlyIfBypassProxy | 1 | 0x1 |
| AutoLogonPolicy_Never | 2 | 0x2 |

### 3.3 `WinHttpRequestSecureProtocols`（6 值）`{6B2C51C1-A8EA-46BD-B928-C9B76F9F14DD}`
| 成员 | 10 | 16 |
|---|---|---|
| SecureProtocol_SSL2 | 8 | 0x8 |
| SecureProtocol_SSL3 | 32 | 0x20 |
| SecureProtocol_TLS1 | 128 | 0x80 |
| SecureProtocol_TLS1_1 | 512 | 0x200 |
| SecureProtocol_TLS1_2 | 2048 | 0x800 |
| **SecureProtocol_ALL** | **168** | **0xA8** |

⚠️ **本枚举即 VB6 WinHttp 最大历史坑**：`SecureProtocol_ALL = 0xA8 = SSL2|SSL3|TLS1.0`，**不含 TLS1.1/1.2**（枚举随 XP 时代定版，从未更新）。现代 HTTPS 站点必须显式：
`xhr.Option(9) = 2048`（仅 TLS1.2）或 `xhr.Option(9) = 2048 Or 512 Or 128`；否则典型报错 `WinHttp: 0x80072F0D`（客户端不支持协议）/VB6 侧 `(-2146697204)` 一类握手失败。

### 3.4 `WinHttpRequestSslErrorFlags`（5 值）`{152A1CA2-55A9-43A3-B187-0605BB886349}`
| 成员 | 10 | 16 |
|---|---|---|
| SslErrorFlag_UnknownCA | 256 | 0x100 |
| SslErrorFlag_CertWrongUsage | 512 | 0x200 |
| SslErrorFlag_CertCNInvalid | 4096 | 0x1000 |
| SslErrorFlag_CertDateInvalid | 8192 | 0x2000 |
| SslErrorFlag_Ignore_All | 13056 | 0x3300 |

（配 `Option(4)` 用于自签证书调试；生产慎用 Ignore_All。）

---

## 4. typelib 之外的常用 int 常量（非本次导出物，供对照 MSDN）

typelib **不含**以下枚举，VB6 语料按文档硬编码：

- `SetProxy` 的 ProxySetting：`WinHttpRequestOption_ProxyPreconfig=0`、`ProxyDirect=1`、`ProxyLocalProxy=2`、`ProxyPAC=3`
- `SetCredentials` 的 Flags：`WINHTTP_AUTH_TARGET_SERVER=0`、`WINHTTP_AUTH_TARGET_PROXY=1`（basic/digest/NTLM 协商由系统完成）
- 错误码段：`0x80072xxx`（winhttp 底层转 COM），高频：`0x80072EE2` 超时、`0x80072EE7` 名称无法解析、`0x80072F0D` SSL/TLS 握手失败、`0x80072F78/2F79` 无 HTTP 响应/非 HTTP 响应、`0x80070057` 参数错误。

---

## 5. VB6 惯用法画像（迁移语料对照）

```vb
Dim xhr As WinHttp.WinHttpRequest            ' 早绑定（引用 winhttpcom）
Set xhr = CreateObject("WinHttp.WinHttpRequest.5.1")   ' 晚绑定（须带 .5.1）
xhr.Option(9) = 2048                          ' TLS1.2（必写，见 §3.3）
xhr.Open "POST", "https://api.example.com/v1", False
xhr.SetRequestHeader "Content-Type", "application/json"
xhr.Send "{""k"":1}"
If xhr.Status = 200 Then Debug.Print xhr.ResponseText
Dim b() As Byte: b = xhr.ResponseBody          ' 字节数组路径
```

事件版（早绑定）：模块级 `Private WithEvents xhr As WinHttp.WinHttpRequest`，收 §2.2 四事件。

---

## 6. C3 关系与实现路线建议

**现状**：C3 无 WinHttp 专属实现（用户确认）。

| 路线 | 说明 | 预判成本/风险 |
|---|---|---|
| **A. 晚绑定直接用真 COM** | `CreateObject("WinHttp.WinHttpRequest.5.1")` 走 C3 现有通用 IDispatch 底座（vb6com）。本机 32/64 均激活成功；组件 ApThreadModel。 | 应基本即通。风险点：① `Option` 索引属性带枚举实参的 GetID/参数装箱（R6 线）；② `ResponseBody` Variant(Byte()) 直传（b828 类问题，byte 数组回 VB 的 `As Any`/Variant 路径）；③ 语料大量硬编码数字 `Option(9)`——无枚举名也可用。 |
| **B. 早绑定 + typelib** | .vbp 带 `Reference=*\{662901FC-…}\5.1` 或直接 `--typelib winhttpcom.dll`；b847/b848/b850 系 typelib 常量/枚举折叠已可把 §3 的 34 个常量名折成值，成员走 m13/m22 已打通形状。 | 低。是本库最顺路的一条，语料含"引用 WinHTTP"时首选验证方向。 |
| **C. native 复刻（b961 模式）** | 绕开 winhttpcom，直接包 `winhttp.dll`（WinHttpOpen/Connect/OpenRequest/AddRequestHeaders/SendRequest/ReceiveResponse/QueryHeaders + WinHttpSetOption），做一个 raw IDispatch 对象；§2.1 的 DID 表即 GetIDsOfNames 依据。 | 中。收益：不依赖 COM 注册（无 429 面）、TLS 默认协议可自控、无 Apartment 依赖；且 `WinHttpRequestOption` 值可编进 RTL 常量表。 |

**建议顺序**：先跑 A 的最小语料（CreateObject+Open/Send/Status/ResponseText，含 TLS 坑行）确认通用 IDispatch 面；再补 B（typelib 早绑定 + 枚举折叠回归夹具）；只有当出现"目标机 winhttpcom 注册缺失/必须 x64/想默认 TLS1.2"类需求时才做 C。

**夹具提示**：`Option(9)=2048` 与 `Open` 第三参 `False` 是最易回归的两处（默认属性装箱 + VARIANT 布尔直传），与 ai/113 §7.3 的常量折叠结论共用 b847/b850 路线。

---

*接口、属性、方法、事件、枚举、GUID、DID、参数类型与默认值均为 winhttpcom.dll typelib 反射机械导出（2026-12-28，方法见文首）；§4 明确标注为非 typelib 内容。原始行式 dump：`.build/winhttp_enum/winhttp_dump.txt`。*
