# 115 - MSXML 3.0 对象模型全枚举（msxml3.dll，Microsoft XML, v3.0）

> 数据来源（本机抽取，非二手资料）：
> - 类型库：`C:\Windows\SysWOW64\msxml3.dll` 内嵌 typelib，**LIBID `{F5078F18-C551-11D3-89B9-0000F81FE221}` v3.0**（库标识符前缀 `MSXML3`；同 DLL 还注册了 v6.0 版本键指向 `msxml6.dll` 的 `{F5078F18…}` 兼容项，见 §0）。
> - 抽取方法：与 ai/113、ai/114 相同——`oleaut32!LoadTypeLibEx`（REGISTER_NEVER）→ `TypeLibConverter` → 反射全枚举；原始 dump：`.build/msxml_enum/msxml_dump.txt`。
> - 实测环境：Windows 11 24H2，`msxml3.dll` 文件版本 **8.110.26100.8328**，描述 "MSXML 3.0"；32 位（SysWOW64）导出，64 位同名 DLL 在 System32 亦存在。
> - 规模：**24 枚举 / 113 接口 / 30 真 CoClass / 268 枚举值 / 540 方法 / 729 属性**——C3 语料里最大的系统 COM 库之一。
> - C3 现状：b963 起**已有 native 实现**（`src/rtl/core/vb6forms/vb6forms_msxml.c`，忽略版本号；覆盖 DOM/XPath/XSLT/XMLHTTP/Writer/SchemaCache 主要对象，见 §7）。未覆盖对象仍走通用 IDispatch 晚绑定。

## 0. 库身份与注册表

| 项 | 值 |
|---|---|
| 库名 | Microsoft XML, v3.0（引用对话框名）；TypeLib 库标识 `MSXML3` |
| TypeLib GUID | `{F5078F18-C551-11D3-89B9-0000F81FE221}`；本机注册版本键：**3.0 → msxml3.dll**、6.0 → msxml6.dll（同 GUID 多版本共存，属 MSXML side-by-side 设计） |
| VB6 工程引用（.vbp 行样式） | `Reference=*\{F5078F18-C551-11D3-89B9-0000F81FE221}\3.0\0\..\..\..\Windows\SysWOW64\msxml3.dll#0#-2147483648` |
| 文件 | 32 位 `C:\Windows\SysWOW64\msxml3.dll` + 64 位 `C:\Windows\System32\msxml3.dll`（都随系统） |
| ThreadingModel | 本次未逐类核验（本文只担保 typelib 与 ProgID/CLSID 实测部分；异步/套间行为以 MSDN 与真机为准） |

**ProgID 全清单（本机注册表实测）**——按时代分三族：

### 0.1 Msxml2.\* 3.0 族（msxml3.dll 提供，推荐）

| ProgID | CLSID | 类 |
|---|---|---|
| `Msxml2.DOMDocument` | {F6D90F11-9C73-11D3-B32E-00C04F990BB4} | 无版本名，CurVer→`.3.0` |
| `Msxml2.DOMDocument.3.0` | {F5078F32-C551-11D3-89B9-0000F81FE221} | 同上（当前版直连） |
| `Msxml2.FreeThreadedDOMDocument` / `.3.0` | {F6D90F12-…} / {F5078F33-…} | 线程池 DOM |
| `Msxml2.XMLHTTP` / `.3.0` | {F6D90F16-…} / {F5078F35-…} | 客户端 XHR |
| `Msxml2.ServerXMLHTTP` / `.3.0` | {AFBA6B42-5692-48EA-8141-DC517DCF0EF1} / {AFB40FFD-B609-40A3-9828-F88BBE11E4E3} | 服务端 HTTP（无事件） |
| `Msxml2.XSLTemplate` / `.3.0` | {2933BF94-7B36-11D2-B20E-00C04F983E60} / {F5078F36-…} | XSLT 编译模板 |
| `Msxml2.XMLSchemaCache` / `.3.0` | {373984C9-B845-449B-91E7-45AC83036ADE} / {F5078F34-…} | 架构缓存 |
| `Msxml2.SAXXMLReader` / `.3.0` | {079AA557-4A18-424A-8EEE-E39F0A8D41B9} / {3124C396-FB13-4836-A6AD-1317F1713688} | SAX2 阅读器 |
| `Msxml2.SAXAttributes` / `.3.0` | {4DD441AD-526D-4A77-9F1B-9841ED802FB0} / {3E784A01-F3AE-4DC0-9354-9526B9370EBA} | SAX 属性表 |
| `Msxml2.MXXMLWriter` / `.3.0` | {FC220AD8-A72A-4EE8-926E-0B7AD152A020} / {3D813DFE-6C91-4A4E-8F41-04346A841D9C} | XML 序列化写出器 |
| `Msxml2.MXHTMLWriter`（本机未注册） | typelib CLSID {A4C23EC3-6B70-4466-9127-550077239978}（无版本）/ {853D1540-C1A7-4AA9-A226-4D3BD301146D}（30 版）；本机仅 `.6.0`={88d96a10-…}→msxml6 | HTML 写出器 |
| `Msxml2.MXNamespaceManager`（本机未注册） | typelib CLSID {88D969D5-F192-11D4-A65F-0040963251E5}；本机仅 `.6.0`={88d96a11-…}→msxml6 | 命名空间管理 |
| `Msxml2.DSOControl` / `.3.0` | {F6D90F14-…} / {F5078F39-…} | RDS 数据源控件桥 |
| `Msxml2.XMLParser` / `.3.0` | {F5078F19-…} / {F5078F31-…} | 底层 parser |

### 0.2 旧世代兼容族（同样由 msxml3.dll 响应）

| ProgID | CLSID |
|---|---|
| `Microsoft.XMLDOM` / `.1.0` | {2933BF90-7B36-11D2-B20E-00C04F983E60} |
| `Microsoft.XMLHTTP` / `.1.0` | {ED8C108E-4349-11D2-91A4-00C04F7969E8} |
| `Microsoft.XMLParser` / `.1.0` | {D2423620-51A0-11D2-9CAF-0060B0EC3D39} |
| `Microsoft.XMLDSO` / `.1.0` | {550DDA30-0541-11D2-9CA9-0060B0EC3D39} |
| `MSXML.DOMDocument` | {2933BF90-…}（→Microsoft.XMLDOM.1.0） |
| `MSXML.FreeThreadedDOMDocument` | {2933BF91-…} |
| `Msxml` | {CFC399AF-D876-11D0-9C10-00C04FC99C8E}（= typelib `XMLDocumentClass`，MSXML 1.0 时代的对象模型入口，见 §2.8） |

### 0.3 6.0 别名（本机由 msxml6.dll 服务，列出防混淆）

`Msxml2.DOMDocument.6.0`={88d96a05-…}、`.XMLHTTP.6.0`={88d96a0a-…}、`.ServerXMLHTTP.6.0`={88d96a0b-…}、`.XSLTemplate.6.0`={88d96a08-…} 等——**带 `.6.0` 后缀的创建不走 msxml3**，语义差异（如 `IXMLHTTPRequest2` 不存在于 3.0、`async` 行为、XPath 2.0 仅 6.0）见 §4。

注：`.2.6` 后缀 ProgID 本机未注册（历史属 msxml4 并行安装）；typelib 内 26 系 CoClass（DOMDocument26Class 等）CLSID 保留但无 ProgID 映射。
## 1. CoClass 总览（typelib 实测 30 个真类）

三组：无后缀 = MSXML 1.0/2.x 兼容壳（旧 CLSID 族 `F6D90Fxx` / 更早），`30` = 3.0 当前版（`F5078F3x` 族），`26` = 2.6 过渡版（本机无 ProgID）。
`IWinHttpRequest` 式的默认接口标志（[default]）不经 interop 导出，默认接口列以 '-' 略过，语义看 IMPL 列首项即可。
| CoClass | CLSID (typelib) | 实现接口 | ProgID (local) |
|---|---|---|---|
| _xml_error | {} |  |  |
| DOMDocument26Class | {F5078F1B-C551-11D3-89B9-0000F81FE221} | IXMLDOMDocument2,IXMLDOMDocument,IXMLDOMNode,DOMDocument26,XMLDOMDocumentEvents_Event | (2.6 CLSID, no local ProgID) |
| DOMDocument30Class | {F5078F32-C551-11D3-89B9-0000F81FE221} | IXMLDOMDocument2,IXMLDOMDocument,IXMLDOMNode,DOMDocument30,XMLDOMDocumentEvents_Event | Msxml2.DOMDocument.3.0 |
| DOMDocumentClass | {F6D90F11-9C73-11D3-B32E-00C04F990BB4} | IXMLDOMDocument2,IXMLDOMDocument,IXMLDOMNode,DOMDocument,XMLDOMDocumentEvents_Event | Msxml2.DOMDocument{,.3.0}; Microsoft.XMLDOM; MSXML.DOMDocument |
| DSOControl26Class | {F5078F1F-C551-11D3-89B9-0000F81FE221} | IDSOControl,DSOControl26 | (2.6) |
| DSOControl30Class | {F5078F39-C551-11D3-89B9-0000F81FE221} | IDSOControl,DSOControl30 | Msxml2.DSOControl.3.0 |
| DSOControlClass | {F6D90F14-9C73-11D3-B32E-00C04F990BB4} | IDSOControl,DSOControl | Msxml2.DSOControl; Microsoft.XMLDSO |
| FreeThreadedDOMDocument26Class | {F5078F1C-C551-11D3-89B9-0000F81FE221} | IXMLDOMDocument2,IXMLDOMDocument,IXMLDOMNode,FreeThreadedDOMDocument26,XMLDOMDocumentEvents_Event | (2.6) |
| FreeThreadedDOMDocument30Class | {F5078F33-C551-11D3-89B9-0000F81FE221} | IXMLDOMDocument2,IXMLDOMDocument,IXMLDOMNode,FreeThreadedDOMDocument30,XMLDOMDocumentEvents_Event | Msxml2.FreeThreadedDOMDocument.3.0 |
| FreeThreadedDOMDocumentClass | {F6D90F12-9C73-11D3-B32E-00C04F990BB4} | IXMLDOMDocument2,IXMLDOMDocument,IXMLDOMNode,FreeThreadedDOMDocument,XMLDOMDocumentEvents_Event | Msxml2.FreeThreadedDOMDocument{,.3.0}; MSXML.FreeThreadedDOMDocument |
| MXHTMLWriter30Class | {853D1540-C1A7-4AA9-A226-4D3BD301146D} | IMXWriter,MXHTMLWriter30,ISAXContentHandler,ISAXDeclHandler,ISAXDTDHandler,ISAXErrorHandler,ISAXLexicalHandler,IVBSAXContentHandler,IVBSAXDeclHandler,IVBSAXDTDHandler,IVBSAXErrorHandler,IVBSAXLexicalHandler | (3.0) |
| MXHTMLWriterClass | {A4C23EC3-6B70-4466-9127-550077239978} | IMXWriter,MXHTMLWriter,ISAXContentHandler,ISAXErrorHandler,ISAXDTDHandler,ISAXLexicalHandler,ISAXDeclHandler,IVBSAXContentHandler,IVBSAXDeclHandler,IVBSAXDTDHandler,IVBSAXErrorHandler,IVBSAXLexicalHandler | (local only via .6.0 alias) |
| MXNamespaceManagerClass | {88D969D5-F192-11D4-A65F-0040963251E5} | IVBMXNamespaceManager,MXNamespaceManager,IMXNamespaceManager | (local only via .6.0 alias) |
| MXXMLWriter30Class | {3D813DFE-6C91-4A4E-8F41-04346A841D9C} | IMXWriter,MXXMLWriter30,ISAXContentHandler,ISAXDeclHandler,ISAXDTDHandler,ISAXErrorHandler,ISAXLexicalHandler,IVBSAXContentHandler,IVBSAXDeclHandler,IVBSAXDTDHandler,IVBSAXErrorHandler,IVBSAXLexicalHandler | Msxml2.MXXMLWriter.3.0 |
| MXXMLWriterClass | {FC220AD8-A72A-4EE8-926E-0B7AD152A020} | IMXWriter,MXXMLWriter,ISAXContentHandler,ISAXErrorHandler,ISAXDTDHandler,ISAXLexicalHandler,ISAXDeclHandler,IVBSAXContentHandler,IVBSAXDeclHandler,IVBSAXDTDHandler,IVBSAXErrorHandler,IVBSAXLexicalHandler | Msxml2.MXXMLWriter |
| SAXAttributes30Class | {3E784A01-F3AE-4DC0-9354-9526B9370EBA} | IMXAttributes,SAXAttributes30,IVBSAXAttributes,ISAXAttributes | Msxml2.SAXAttributes.3.0 |
| SAXAttributesClass | {4DD441AD-526D-4A77-9F1B-9841ED802FB0} | IMXAttributes,SAXAttributes,IVBSAXAttributes,ISAXAttributes | Msxml2.SAXAttributes |
| SAXXMLReader30Class | {3124C396-FB13-4836-A6AD-1317F1713688} | IVBSAXXMLReader,SAXXMLReader30,ISAXXMLReader,IMXReaderControl | Msxml2.SAXXMLReader.3.0 |
| SAXXMLReaderClass | {079AA557-4A18-424A-8EEE-E39F0A8D41B9} | IVBSAXXMLReader,SAXXMLReader,ISAXXMLReader,IMXReaderControl | Msxml2.SAXXMLReader |
| ServerXMLHTTP30Class | {AFB40FFD-B609-40A3-9828-F88BBE11E4E3} | IServerXMLHTTPRequest,IXMLHTTPRequest,ServerXMLHTTP30 | Msxml2.ServerXMLHTTP.3.0 |
| ServerXMLHTTPClass | {AFBA6B42-5692-48EA-8141-DC517DCF0EF1} | IServerXMLHTTPRequest,IXMLHTTPRequest,ServerXMLHTTP | Msxml2.ServerXMLHTTP |
| XMLDocumentClass | {CFC399AF-D876-11D0-9C10-00C04FC99C8E} | IXMLDocument2,XMLDocument | Msxml (1.0 SOM entry) |
| XMLHTTP26Class | {F5078F1E-C551-11D3-89B9-0000F81FE221} | IXMLHTTPRequest,XMLHTTP26 | (2.6) |
| XMLHTTP30Class | {F5078F35-C551-11D3-89B9-0000F81FE221} | IXMLHTTPRequest,XMLHTTP30 | Msxml2.XMLHTTP.3.0 |
| XMLHTTPClass | {F6D90F16-9C73-11D3-B32E-00C04F990BB4} | IXMLHTTPRequest,XMLHTTP | Msxml2.XMLHTTP; Microsoft.XMLHTTP |
| XMLSchemaCache26Class | {F5078F1D-C551-11D3-89B9-0000F81FE221} | IXMLDOMSchemaCollection,IEnumerable,XMLSchemaCache26 | (2.6) |
| XMLSchemaCache30Class | {F5078F34-C551-11D3-89B9-0000F81FE221} | IXMLDOMSchemaCollection,IEnumerable,XMLSchemaCache30 | Msxml2.XMLSchemaCache.3.0 |
| XMLSchemaCacheClass | {373984C9-B845-449B-91E7-45AC83036ADE} | IXMLDOMSchemaCollection,IEnumerable,XMLSchemaCache | Msxml2.XMLSchemaCache |
| XSLTemplate26Class | {F5078F21-C551-11D3-89B9-0000F81FE221} | IXSLTemplate,XSLTemplate26 | (2.6) |
| XSLTemplate30Class | {F5078F36-C551-11D3-89B9-0000F81FE221} | IXSLTemplate,XSLTemplate30 | Msxml2.XSLTemplate.3.0 |
| XSLTemplateClass | {2933BF94-7B36-11D2-B20E-00C04F983E60} | IXSLTemplate,XSLTemplate | Msxml2.XSLTemplate |

## 2. 接口全成员（113 个，按族分节）

约定（同 ai/113）：每节 = 一个接口；`直接父接口` 已做 transitive 剪枝；`DID` = interop 带出的 DispId（未带 = 空）；类型 `MSXML3.*` 为本库接口/枚举，`Variant`=VARIANT，`String`=BSTR，`Long`=VB6 Long。
注意 `ISchema*`（§2.8）是 **XML Schema 对象模型**（供 `XMLSchemaCache2`/`DOMDocument3` 的 `Schemas` 与架构内省用），与 §2.8 前半的 **XML Data Binding SOM**（`IXMLDocument/IXMLElement` 系，配合 msxml 生成的 .jsl 代码）是两套不同东西，同节呈现。
### 2.1 DOM (IXMLDOM*, 25)
#### 1 IXMLDOMAttribute
- GUID: `{2933BF85-7B36-11D2-B20E-00C04F983E60}`
- 直接父接口: `IXMLDOMNode`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| nodeName | String | R | 2 |  | Y |
| nodeValue | Object | RW | 3 |  | Y |
| nodeType | MSXML3.DOMNodeType | R | 4 |  | Y |
| parentNode | MSXML3.IXMLDOMNode | R | 6 |  | Y |
| childNodes | MSXML3.IXMLDOMNodeList | R | 7 |  | Y |
| firstChild | MSXML3.IXMLDOMNode | R | 8 |  | Y |
| lastChild | MSXML3.IXMLDOMNode | R | 9 |  | Y |
| previousSibling | MSXML3.IXMLDOMNode | R | 10 |  | Y |
| nextSibling | MSXML3.IXMLDOMNode | R | 11 |  | Y |
| attributes | MSXML3.IXMLDOMNamedNodeMap | R | 12 |  | Y |
| ownerDocument | MSXML3.IXMLDOMDocument | R | 18 |  | Y |
| nodeTypeString | String | R | 21 |  | Y |
| text | String | RW | 24 |  | Y |
| specified | Boolean | R | 22 |  | Y |
| definition | MSXML3.IXMLDOMNode | R | 23 |  | Y |
| nodeTypedValue | Object | RW | 25 |  | Y |
| dataType | Object | RW | 26 |  | Y |
| xml | String | R | 27 |  | Y |
| parsed | Boolean | R | 31 |  | Y |
| namespaceURI | String | R | 32 |  | Y |
| prefix | String | R | 33 |  | Y |
| baseName | String | R | 34 |  | Y |
| name | String | R | 118 |  | Y |
| value | Object | RW | 120 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| insertBefore | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28]; Object refChild[In MarshalAs=27] | 13 | Y |
| replaceChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28]; MSXML3.IXMLDOMNode oldChild[In MarshalAs=28] | 14 | Y |
| removeChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode childNode[In MarshalAs=28] | 15 | Y |
| appendChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28] | 16 | Y |
| hasChildNodes | Boolean |  | 17 | Y |
| cloneNode | MSXML3.IXMLDOMNode | Boolean deep[In] | 19 | Y |
| transformNode | String | MSXML3.IXMLDOMNode stylesheet[In MarshalAs=28] | 28 | Y |
| selectNodes | MSXML3.IXMLDOMNodeList | String queryString[In MarshalAs=19] | 29 | Y |
| selectSingleNode | MSXML3.IXMLDOMNode | String queryString[In MarshalAs=19] | 30 | Y |
| transformNodeToObject | Void | MSXML3.IXMLDOMNode stylesheet[In MarshalAs=28]; Object outputObject[In MarshalAs=27] | 35 | Y |

#### 2 IXMLDOMCDATASection
- GUID: `{2933BF8A-7B36-11D2-B20E-00C04F983E60}`
- 直接父接口: `IXMLDOMText`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| nodeName | String | R | 2 |  | Y |
| nodeValue | Object | RW | 3 |  | Y |
| nodeType | MSXML3.DOMNodeType | R | 4 |  | Y |
| parentNode | MSXML3.IXMLDOMNode | R | 6 |  | Y |
| childNodes | MSXML3.IXMLDOMNodeList | R | 7 |  | Y |
| firstChild | MSXML3.IXMLDOMNode | R | 8 |  | Y |
| lastChild | MSXML3.IXMLDOMNode | R | 9 |  | Y |
| previousSibling | MSXML3.IXMLDOMNode | R | 10 |  | Y |
| nextSibling | MSXML3.IXMLDOMNode | R | 11 |  | Y |
| attributes | MSXML3.IXMLDOMNamedNodeMap | R | 12 |  | Y |
| ownerDocument | MSXML3.IXMLDOMDocument | R | 18 |  | Y |
| nodeTypeString | String | R | 21 |  | Y |
| text | String | RW | 24 |  | Y |
| specified | Boolean | R | 22 |  | Y |
| definition | MSXML3.IXMLDOMNode | R | 23 |  | Y |
| nodeTypedValue | Object | RW | 25 |  | Y |
| dataType | Object | RW | 26 |  | Y |
| xml | String | R | 27 |  | Y |
| parsed | Boolean | R | 31 |  | Y |
| namespaceURI | String | R | 32 |  | Y |
| prefix | String | R | 33 |  | Y |
| baseName | String | R | 34 |  | Y |
| data | String | RW | 109 |  | Y |
| length | Int32 | R | 110 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| insertBefore | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28]; Object refChild[In MarshalAs=27] | 13 | Y |
| replaceChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28]; MSXML3.IXMLDOMNode oldChild[In MarshalAs=28] | 14 | Y |
| removeChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode childNode[In MarshalAs=28] | 15 | Y |
| appendChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28] | 16 | Y |
| hasChildNodes | Boolean |  | 17 | Y |
| cloneNode | MSXML3.IXMLDOMNode | Boolean deep[In] | 19 | Y |
| transformNode | String | MSXML3.IXMLDOMNode stylesheet[In MarshalAs=28] | 28 | Y |
| selectNodes | MSXML3.IXMLDOMNodeList | String queryString[In MarshalAs=19] | 29 | Y |
| selectSingleNode | MSXML3.IXMLDOMNode | String queryString[In MarshalAs=19] | 30 | Y |
| transformNodeToObject | Void | MSXML3.IXMLDOMNode stylesheet[In MarshalAs=28]; Object outputObject[In MarshalAs=27] | 35 | Y |
| substringData | String | Int32 offset[In]; Int32 count[In] | 111 | Y |
| appendData | Void | String data[In MarshalAs=19] | 112 | Y |
| insertData | Void | Int32 offset[In]; String data[In MarshalAs=19] | 113 | Y |
| deleteData | Void | Int32 offset[In]; Int32 count[In] | 114 | Y |
| replaceData | Void | Int32 offset[In]; Int32 count[In]; String data[In MarshalAs=19] | 115 | Y |
| splitText | MSXML3.IXMLDOMText | Int32 offset[In] | 123 | Y |

#### 3 IXMLDOMCharacterData
- GUID: `{2933BF84-7B36-11D2-B20E-00C04F983E60}`
- 直接父接口: `IXMLDOMNode`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| nodeName | String | R | 2 |  | Y |
| nodeValue | Object | RW | 3 |  | Y |
| nodeType | MSXML3.DOMNodeType | R | 4 |  | Y |
| parentNode | MSXML3.IXMLDOMNode | R | 6 |  | Y |
| childNodes | MSXML3.IXMLDOMNodeList | R | 7 |  | Y |
| firstChild | MSXML3.IXMLDOMNode | R | 8 |  | Y |
| lastChild | MSXML3.IXMLDOMNode | R | 9 |  | Y |
| previousSibling | MSXML3.IXMLDOMNode | R | 10 |  | Y |
| nextSibling | MSXML3.IXMLDOMNode | R | 11 |  | Y |
| attributes | MSXML3.IXMLDOMNamedNodeMap | R | 12 |  | Y |
| ownerDocument | MSXML3.IXMLDOMDocument | R | 18 |  | Y |
| nodeTypeString | String | R | 21 |  | Y |
| text | String | RW | 24 |  | Y |
| specified | Boolean | R | 22 |  | Y |
| definition | MSXML3.IXMLDOMNode | R | 23 |  | Y |
| nodeTypedValue | Object | RW | 25 |  | Y |
| dataType | Object | RW | 26 |  | Y |
| xml | String | R | 27 |  | Y |
| parsed | Boolean | R | 31 |  | Y |
| namespaceURI | String | R | 32 |  | Y |
| prefix | String | R | 33 |  | Y |
| baseName | String | R | 34 |  | Y |
| data | String | RW | 109 |  | Y |
| length | Int32 | R | 110 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| insertBefore | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28]; Object refChild[In MarshalAs=27] | 13 | Y |
| replaceChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28]; MSXML3.IXMLDOMNode oldChild[In MarshalAs=28] | 14 | Y |
| removeChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode childNode[In MarshalAs=28] | 15 | Y |
| appendChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28] | 16 | Y |
| hasChildNodes | Boolean |  | 17 | Y |
| cloneNode | MSXML3.IXMLDOMNode | Boolean deep[In] | 19 | Y |
| transformNode | String | MSXML3.IXMLDOMNode stylesheet[In MarshalAs=28] | 28 | Y |
| selectNodes | MSXML3.IXMLDOMNodeList | String queryString[In MarshalAs=19] | 29 | Y |
| selectSingleNode | MSXML3.IXMLDOMNode | String queryString[In MarshalAs=19] | 30 | Y |
| transformNodeToObject | Void | MSXML3.IXMLDOMNode stylesheet[In MarshalAs=28]; Object outputObject[In MarshalAs=27] | 35 | Y |
| substringData | String | Int32 offset[In]; Int32 count[In] | 111 | Y |
| appendData | Void | String data[In MarshalAs=19] | 112 | Y |
| insertData | Void | Int32 offset[In]; String data[In MarshalAs=19] | 113 | Y |
| deleteData | Void | Int32 offset[In]; Int32 count[In] | 114 | Y |
| replaceData | Void | Int32 offset[In]; Int32 count[In]; String data[In MarshalAs=19] | 115 | Y |

#### 4 IXMLDOMComment
- GUID: `{2933BF88-7B36-11D2-B20E-00C04F983E60}`
- 直接父接口: `IXMLDOMCharacterData`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| nodeName | String | R | 2 |  | Y |
| nodeValue | Object | RW | 3 |  | Y |
| nodeType | MSXML3.DOMNodeType | R | 4 |  | Y |
| parentNode | MSXML3.IXMLDOMNode | R | 6 |  | Y |
| childNodes | MSXML3.IXMLDOMNodeList | R | 7 |  | Y |
| firstChild | MSXML3.IXMLDOMNode | R | 8 |  | Y |
| lastChild | MSXML3.IXMLDOMNode | R | 9 |  | Y |
| previousSibling | MSXML3.IXMLDOMNode | R | 10 |  | Y |
| nextSibling | MSXML3.IXMLDOMNode | R | 11 |  | Y |
| attributes | MSXML3.IXMLDOMNamedNodeMap | R | 12 |  | Y |
| ownerDocument | MSXML3.IXMLDOMDocument | R | 18 |  | Y |
| nodeTypeString | String | R | 21 |  | Y |
| text | String | RW | 24 |  | Y |
| specified | Boolean | R | 22 |  | Y |
| definition | MSXML3.IXMLDOMNode | R | 23 |  | Y |
| nodeTypedValue | Object | RW | 25 |  | Y |
| dataType | Object | RW | 26 |  | Y |
| xml | String | R | 27 |  | Y |
| parsed | Boolean | R | 31 |  | Y |
| namespaceURI | String | R | 32 |  | Y |
| prefix | String | R | 33 |  | Y |
| baseName | String | R | 34 |  | Y |
| data | String | RW | 109 |  | Y |
| length | Int32 | R | 110 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| insertBefore | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28]; Object refChild[In MarshalAs=27] | 13 | Y |
| replaceChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28]; MSXML3.IXMLDOMNode oldChild[In MarshalAs=28] | 14 | Y |
| removeChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode childNode[In MarshalAs=28] | 15 | Y |
| appendChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28] | 16 | Y |
| hasChildNodes | Boolean |  | 17 | Y |
| cloneNode | MSXML3.IXMLDOMNode | Boolean deep[In] | 19 | Y |
| transformNode | String | MSXML3.IXMLDOMNode stylesheet[In MarshalAs=28] | 28 | Y |
| selectNodes | MSXML3.IXMLDOMNodeList | String queryString[In MarshalAs=19] | 29 | Y |
| selectSingleNode | MSXML3.IXMLDOMNode | String queryString[In MarshalAs=19] | 30 | Y |
| transformNodeToObject | Void | MSXML3.IXMLDOMNode stylesheet[In MarshalAs=28]; Object outputObject[In MarshalAs=27] | 35 | Y |
| substringData | String | Int32 offset[In]; Int32 count[In] | 111 | Y |
| appendData | Void | String data[In MarshalAs=19] | 112 | Y |
| insertData | Void | Int32 offset[In]; String data[In MarshalAs=19] | 113 | Y |
| deleteData | Void | Int32 offset[In]; Int32 count[In] | 114 | Y |
| replaceData | Void | Int32 offset[In]; Int32 count[In]; String data[In MarshalAs=19] | 115 | Y |

#### 5 IXMLDOMDocument
- GUID: `{2933BF81-7B36-11D2-B20E-00C04F983E60}`
- 直接父接口: `IXMLDOMNode`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| nodeName | String | R | 2 |  | Y |
| nodeValue | Object | RW | 3 |  | Y |
| nodeType | MSXML3.DOMNodeType | R | 4 |  | Y |
| parentNode | MSXML3.IXMLDOMNode | R | 6 |  | Y |
| childNodes | MSXML3.IXMLDOMNodeList | R | 7 |  | Y |
| firstChild | MSXML3.IXMLDOMNode | R | 8 |  | Y |
| lastChild | MSXML3.IXMLDOMNode | R | 9 |  | Y |
| previousSibling | MSXML3.IXMLDOMNode | R | 10 |  | Y |
| nextSibling | MSXML3.IXMLDOMNode | R | 11 |  | Y |
| attributes | MSXML3.IXMLDOMNamedNodeMap | R | 12 |  | Y |
| ownerDocument | MSXML3.IXMLDOMDocument | R | 18 |  | Y |
| nodeTypeString | String | R | 21 |  | Y |
| text | String | RW | 24 |  | Y |
| specified | Boolean | R | 22 |  | Y |
| definition | MSXML3.IXMLDOMNode | R | 23 |  | Y |
| nodeTypedValue | Object | RW | 25 |  | Y |
| dataType | Object | RW | 26 |  | Y |
| xml | String | R | 27 |  | Y |
| parsed | Boolean | R | 31 |  | Y |
| namespaceURI | String | R | 32 |  | Y |
| prefix | String | R | 33 |  | Y |
| baseName | String | R | 34 |  | Y |
| doctype | MSXML3.IXMLDOMDocumentType | R | 38 |  | Y |
| implementation | MSXML3.IXMLDOMImplementation | R | 39 |  | Y |
| documentElement | MSXML3.IXMLDOMElement | RW | 40 |  | Y |
| readyState | Int32 | R | -525 |  | Y |
| parseError | MSXML3.IXMLDOMParseError | R | 59 |  | Y |
| url | String | R | 60 |  | Y |
| async | Boolean | RW | 61 |  | Y |
| validateOnParse | Boolean | RW | 65 |  | Y |
| resolveExternals | Boolean | RW | 66 |  | Y |
| preserveWhiteSpace | Boolean | RW | 67 |  | Y |
| onreadystatechange | Object | RW | 68 |  | Y |
| ondataavailable | Object | RW | 69 |  | Y |
| ontransformnode | Object | RW | 70 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| insertBefore | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28]; Object refChild[In MarshalAs=27] | 13 | Y |
| replaceChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28]; MSXML3.IXMLDOMNode oldChild[In MarshalAs=28] | 14 | Y |
| removeChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode childNode[In MarshalAs=28] | 15 | Y |
| appendChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28] | 16 | Y |
| hasChildNodes | Boolean |  | 17 | Y |
| cloneNode | MSXML3.IXMLDOMNode | Boolean deep[In] | 19 | Y |
| transformNode | String | MSXML3.IXMLDOMNode stylesheet[In MarshalAs=28] | 28 | Y |
| selectNodes | MSXML3.IXMLDOMNodeList | String queryString[In MarshalAs=19] | 29 | Y |
| selectSingleNode | MSXML3.IXMLDOMNode | String queryString[In MarshalAs=19] | 30 | Y |
| transformNodeToObject | Void | MSXML3.IXMLDOMNode stylesheet[In MarshalAs=28]; Object outputObject[In MarshalAs=27] | 35 | Y |
| createElement | MSXML3.IXMLDOMElement | String tagName[In MarshalAs=19] | 41 | Y |
| createDocumentFragment | MSXML3.IXMLDOMDocumentFragment |  | 42 | Y |
| createTextNode | MSXML3.IXMLDOMText | String data[In MarshalAs=19] | 43 | Y |
| createComment | MSXML3.IXMLDOMComment | String data[In MarshalAs=19] | 44 | Y |
| createCDATASection | MSXML3.IXMLDOMCDATASection | String data[In MarshalAs=19] | 45 | Y |
| createProcessingInstruction | MSXML3.IXMLDOMProcessingInstruction | String target[In MarshalAs=19]; String data[In MarshalAs=19] | 46 | Y |
| createAttribute | MSXML3.IXMLDOMAttribute | String name[In MarshalAs=19] | 47 | Y |
| createEntityReference | MSXML3.IXMLDOMEntityReference | String name[In MarshalAs=19] | 49 | Y |
| getElementsByTagName | MSXML3.IXMLDOMNodeList | String tagName[In MarshalAs=19] | 50 | Y |
| createNode | MSXML3.IXMLDOMNode | Object type[In MarshalAs=27]; String name[In MarshalAs=19]; String namespaceURI[In MarshalAs=19] | 54 | Y |
| nodeFromID | MSXML3.IXMLDOMNode | String idString[In MarshalAs=19] | 56 | Y |
| load | Boolean | Object xmlSource[In MarshalAs=27] | 58 | Y |
| abort | Void |  | 62 | Y |
| loadXML | Boolean | String bstrXML[In MarshalAs=19] | 63 | Y |
| save | Void | Object destination[In MarshalAs=27] | 64 | Y |

#### 6 IXMLDOMDocument2
- GUID: `{2933BF95-7B36-11D2-B20E-00C04F983E60}`
- 直接父接口: `IXMLDOMDocument`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| nodeName | String | R | 2 |  | Y |
| nodeValue | Object | RW | 3 |  | Y |
| nodeType | MSXML3.DOMNodeType | R | 4 |  | Y |
| parentNode | MSXML3.IXMLDOMNode | R | 6 |  | Y |
| childNodes | MSXML3.IXMLDOMNodeList | R | 7 |  | Y |
| firstChild | MSXML3.IXMLDOMNode | R | 8 |  | Y |
| lastChild | MSXML3.IXMLDOMNode | R | 9 |  | Y |
| previousSibling | MSXML3.IXMLDOMNode | R | 10 |  | Y |
| nextSibling | MSXML3.IXMLDOMNode | R | 11 |  | Y |
| attributes | MSXML3.IXMLDOMNamedNodeMap | R | 12 |  | Y |
| ownerDocument | MSXML3.IXMLDOMDocument | R | 18 |  | Y |
| nodeTypeString | String | R | 21 |  | Y |
| text | String | RW | 24 |  | Y |
| specified | Boolean | R | 22 |  | Y |
| definition | MSXML3.IXMLDOMNode | R | 23 |  | Y |
| nodeTypedValue | Object | RW | 25 |  | Y |
| dataType | Object | RW | 26 |  | Y |
| xml | String | R | 27 |  | Y |
| parsed | Boolean | R | 31 |  | Y |
| namespaceURI | String | R | 32 |  | Y |
| prefix | String | R | 33 |  | Y |
| baseName | String | R | 34 |  | Y |
| doctype | MSXML3.IXMLDOMDocumentType | R | 38 |  | Y |
| implementation | MSXML3.IXMLDOMImplementation | R | 39 |  | Y |
| documentElement | MSXML3.IXMLDOMElement | RW | 40 |  | Y |
| readyState | Int32 | R | -525 |  | Y |
| parseError | MSXML3.IXMLDOMParseError | R | 59 |  | Y |
| url | String | R | 60 |  | Y |
| async | Boolean | RW | 61 |  | Y |
| validateOnParse | Boolean | RW | 65 |  | Y |
| resolveExternals | Boolean | RW | 66 |  | Y |
| preserveWhiteSpace | Boolean | RW | 67 |  | Y |
| onreadystatechange | Object | RW | 68 |  | Y |
| ondataavailable | Object | RW | 69 |  | Y |
| ontransformnode | Object | RW | 70 |  | Y |
| namespaces | MSXML3.IXMLDOMSchemaCollection | R | 201 |  | Y |
| schemas | Object | RW | 202 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| insertBefore | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28]; Object refChild[In MarshalAs=27] | 13 | Y |
| replaceChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28]; MSXML3.IXMLDOMNode oldChild[In MarshalAs=28] | 14 | Y |
| removeChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode childNode[In MarshalAs=28] | 15 | Y |
| appendChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28] | 16 | Y |
| hasChildNodes | Boolean |  | 17 | Y |
| cloneNode | MSXML3.IXMLDOMNode | Boolean deep[In] | 19 | Y |
| transformNode | String | MSXML3.IXMLDOMNode stylesheet[In MarshalAs=28] | 28 | Y |
| selectNodes | MSXML3.IXMLDOMNodeList | String queryString[In MarshalAs=19] | 29 | Y |
| selectSingleNode | MSXML3.IXMLDOMNode | String queryString[In MarshalAs=19] | 30 | Y |
| transformNodeToObject | Void | MSXML3.IXMLDOMNode stylesheet[In MarshalAs=28]; Object outputObject[In MarshalAs=27] | 35 | Y |
| createElement | MSXML3.IXMLDOMElement | String tagName[In MarshalAs=19] | 41 | Y |
| createDocumentFragment | MSXML3.IXMLDOMDocumentFragment |  | 42 | Y |
| createTextNode | MSXML3.IXMLDOMText | String data[In MarshalAs=19] | 43 | Y |
| createComment | MSXML3.IXMLDOMComment | String data[In MarshalAs=19] | 44 | Y |
| createCDATASection | MSXML3.IXMLDOMCDATASection | String data[In MarshalAs=19] | 45 | Y |
| createProcessingInstruction | MSXML3.IXMLDOMProcessingInstruction | String target[In MarshalAs=19]; String data[In MarshalAs=19] | 46 | Y |
| createAttribute | MSXML3.IXMLDOMAttribute | String name[In MarshalAs=19] | 47 | Y |
| createEntityReference | MSXML3.IXMLDOMEntityReference | String name[In MarshalAs=19] | 49 | Y |
| getElementsByTagName | MSXML3.IXMLDOMNodeList | String tagName[In MarshalAs=19] | 50 | Y |
| createNode | MSXML3.IXMLDOMNode | Object type[In MarshalAs=27]; String name[In MarshalAs=19]; String namespaceURI[In MarshalAs=19] | 54 | Y |
| nodeFromID | MSXML3.IXMLDOMNode | String idString[In MarshalAs=19] | 56 | Y |
| load | Boolean | Object xmlSource[In MarshalAs=27] | 58 | Y |
| abort | Void |  | 62 | Y |
| loadXML | Boolean | String bstrXML[In MarshalAs=19] | 63 | Y |
| save | Void | Object destination[In MarshalAs=27] | 64 | Y |
| validate | MSXML3.IXMLDOMParseError |  | 203 | Y |
| setProperty | Void | String name[In MarshalAs=19]; Object value[In MarshalAs=27] | 204 | Y |
| getProperty | Object | String name[In MarshalAs=19] | 205 | Y |

#### 7 IXMLDOMDocument3
- GUID: `{2933BF96-7B36-11D2-B20E-00C04F983E60}`
- 直接父接口: `IXMLDOMDocument2`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| nodeName | String | R | 2 |  | Y |
| nodeValue | Object | RW | 3 |  | Y |
| nodeType | MSXML3.DOMNodeType | R | 4 |  | Y |
| parentNode | MSXML3.IXMLDOMNode | R | 6 |  | Y |
| childNodes | MSXML3.IXMLDOMNodeList | R | 7 |  | Y |
| firstChild | MSXML3.IXMLDOMNode | R | 8 |  | Y |
| lastChild | MSXML3.IXMLDOMNode | R | 9 |  | Y |
| previousSibling | MSXML3.IXMLDOMNode | R | 10 |  | Y |
| nextSibling | MSXML3.IXMLDOMNode | R | 11 |  | Y |
| attributes | MSXML3.IXMLDOMNamedNodeMap | R | 12 |  | Y |
| ownerDocument | MSXML3.IXMLDOMDocument | R | 18 |  | Y |
| nodeTypeString | String | R | 21 |  | Y |
| text | String | RW | 24 |  | Y |
| specified | Boolean | R | 22 |  | Y |
| definition | MSXML3.IXMLDOMNode | R | 23 |  | Y |
| nodeTypedValue | Object | RW | 25 |  | Y |
| dataType | Object | RW | 26 |  | Y |
| xml | String | R | 27 |  | Y |
| parsed | Boolean | R | 31 |  | Y |
| namespaceURI | String | R | 32 |  | Y |
| prefix | String | R | 33 |  | Y |
| baseName | String | R | 34 |  | Y |
| doctype | MSXML3.IXMLDOMDocumentType | R | 38 |  | Y |
| implementation | MSXML3.IXMLDOMImplementation | R | 39 |  | Y |
| documentElement | MSXML3.IXMLDOMElement | RW | 40 |  | Y |
| readyState | Int32 | R | -525 |  | Y |
| parseError | MSXML3.IXMLDOMParseError | R | 59 |  | Y |
| url | String | R | 60 |  | Y |
| async | Boolean | RW | 61 |  | Y |
| validateOnParse | Boolean | RW | 65 |  | Y |
| resolveExternals | Boolean | RW | 66 |  | Y |
| preserveWhiteSpace | Boolean | RW | 67 |  | Y |
| onreadystatechange | Object | RW | 68 |  | Y |
| ondataavailable | Object | RW | 69 |  | Y |
| ontransformnode | Object | RW | 70 |  | Y |
| namespaces | MSXML3.IXMLDOMSchemaCollection | R | 201 |  | Y |
| schemas | Object | RW | 202 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| insertBefore | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28]; Object refChild[In MarshalAs=27] | 13 | Y |
| replaceChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28]; MSXML3.IXMLDOMNode oldChild[In MarshalAs=28] | 14 | Y |
| removeChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode childNode[In MarshalAs=28] | 15 | Y |
| appendChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28] | 16 | Y |
| hasChildNodes | Boolean |  | 17 | Y |
| cloneNode | MSXML3.IXMLDOMNode | Boolean deep[In] | 19 | Y |
| transformNode | String | MSXML3.IXMLDOMNode stylesheet[In MarshalAs=28] | 28 | Y |
| selectNodes | MSXML3.IXMLDOMNodeList | String queryString[In MarshalAs=19] | 29 | Y |
| selectSingleNode | MSXML3.IXMLDOMNode | String queryString[In MarshalAs=19] | 30 | Y |
| transformNodeToObject | Void | MSXML3.IXMLDOMNode stylesheet[In MarshalAs=28]; Object outputObject[In MarshalAs=27] | 35 | Y |
| createElement | MSXML3.IXMLDOMElement | String tagName[In MarshalAs=19] | 41 | Y |
| createDocumentFragment | MSXML3.IXMLDOMDocumentFragment |  | 42 | Y |
| createTextNode | MSXML3.IXMLDOMText | String data[In MarshalAs=19] | 43 | Y |
| createComment | MSXML3.IXMLDOMComment | String data[In MarshalAs=19] | 44 | Y |
| createCDATASection | MSXML3.IXMLDOMCDATASection | String data[In MarshalAs=19] | 45 | Y |
| createProcessingInstruction | MSXML3.IXMLDOMProcessingInstruction | String target[In MarshalAs=19]; String data[In MarshalAs=19] | 46 | Y |
| createAttribute | MSXML3.IXMLDOMAttribute | String name[In MarshalAs=19] | 47 | Y |
| createEntityReference | MSXML3.IXMLDOMEntityReference | String name[In MarshalAs=19] | 49 | Y |
| getElementsByTagName | MSXML3.IXMLDOMNodeList | String tagName[In MarshalAs=19] | 50 | Y |
| createNode | MSXML3.IXMLDOMNode | Object type[In MarshalAs=27]; String name[In MarshalAs=19]; String namespaceURI[In MarshalAs=19] | 54 | Y |
| nodeFromID | MSXML3.IXMLDOMNode | String idString[In MarshalAs=19] | 56 | Y |
| load | Boolean | Object xmlSource[In MarshalAs=27] | 58 | Y |
| abort | Void |  | 62 | Y |
| loadXML | Boolean | String bstrXML[In MarshalAs=19] | 63 | Y |
| save | Void | Object destination[In MarshalAs=27] | 64 | Y |
| validate | MSXML3.IXMLDOMParseError |  | 203 | Y |
| setProperty | Void | String name[In MarshalAs=19]; Object value[In MarshalAs=27] | 204 | Y |
| getProperty | Object | String name[In MarshalAs=19] | 205 | Y |
| validateNode | MSXML3.IXMLDOMParseError | MSXML3.IXMLDOMNode node[In MarshalAs=28] | 208 | Y |
| importNode | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode node[In MarshalAs=28]; Boolean deep[In] | 209 | Y |

#### 8 IXMLDOMDocumentFragment
- GUID: `{3EFAA413-272F-11D2-836F-0000F87A7782}`
- 直接父接口: `IXMLDOMNode`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| nodeName | String | R | 2 |  | Y |
| nodeValue | Object | RW | 3 |  | Y |
| nodeType | MSXML3.DOMNodeType | R | 4 |  | Y |
| parentNode | MSXML3.IXMLDOMNode | R | 6 |  | Y |
| childNodes | MSXML3.IXMLDOMNodeList | R | 7 |  | Y |
| firstChild | MSXML3.IXMLDOMNode | R | 8 |  | Y |
| lastChild | MSXML3.IXMLDOMNode | R | 9 |  | Y |
| previousSibling | MSXML3.IXMLDOMNode | R | 10 |  | Y |
| nextSibling | MSXML3.IXMLDOMNode | R | 11 |  | Y |
| attributes | MSXML3.IXMLDOMNamedNodeMap | R | 12 |  | Y |
| ownerDocument | MSXML3.IXMLDOMDocument | R | 18 |  | Y |
| nodeTypeString | String | R | 21 |  | Y |
| text | String | RW | 24 |  | Y |
| specified | Boolean | R | 22 |  | Y |
| definition | MSXML3.IXMLDOMNode | R | 23 |  | Y |
| nodeTypedValue | Object | RW | 25 |  | Y |
| dataType | Object | RW | 26 |  | Y |
| xml | String | R | 27 |  | Y |
| parsed | Boolean | R | 31 |  | Y |
| namespaceURI | String | R | 32 |  | Y |
| prefix | String | R | 33 |  | Y |
| baseName | String | R | 34 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| insertBefore | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28]; Object refChild[In MarshalAs=27] | 13 | Y |
| replaceChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28]; MSXML3.IXMLDOMNode oldChild[In MarshalAs=28] | 14 | Y |
| removeChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode childNode[In MarshalAs=28] | 15 | Y |
| appendChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28] | 16 | Y |
| hasChildNodes | Boolean |  | 17 | Y |
| cloneNode | MSXML3.IXMLDOMNode | Boolean deep[In] | 19 | Y |
| transformNode | String | MSXML3.IXMLDOMNode stylesheet[In MarshalAs=28] | 28 | Y |
| selectNodes | MSXML3.IXMLDOMNodeList | String queryString[In MarshalAs=19] | 29 | Y |
| selectSingleNode | MSXML3.IXMLDOMNode | String queryString[In MarshalAs=19] | 30 | Y |
| transformNodeToObject | Void | MSXML3.IXMLDOMNode stylesheet[In MarshalAs=28]; Object outputObject[In MarshalAs=27] | 35 | Y |

#### 9 IXMLDOMDocumentType
- GUID: `{2933BF8B-7B36-11D2-B20E-00C04F983E60}`
- 直接父接口: `IXMLDOMNode`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| nodeName | String | R | 2 |  | Y |
| nodeValue | Object | RW | 3 |  | Y |
| nodeType | MSXML3.DOMNodeType | R | 4 |  | Y |
| parentNode | MSXML3.IXMLDOMNode | R | 6 |  | Y |
| childNodes | MSXML3.IXMLDOMNodeList | R | 7 |  | Y |
| firstChild | MSXML3.IXMLDOMNode | R | 8 |  | Y |
| lastChild | MSXML3.IXMLDOMNode | R | 9 |  | Y |
| previousSibling | MSXML3.IXMLDOMNode | R | 10 |  | Y |
| nextSibling | MSXML3.IXMLDOMNode | R | 11 |  | Y |
| attributes | MSXML3.IXMLDOMNamedNodeMap | R | 12 |  | Y |
| ownerDocument | MSXML3.IXMLDOMDocument | R | 18 |  | Y |
| nodeTypeString | String | R | 21 |  | Y |
| text | String | RW | 24 |  | Y |
| specified | Boolean | R | 22 |  | Y |
| definition | MSXML3.IXMLDOMNode | R | 23 |  | Y |
| nodeTypedValue | Object | RW | 25 |  | Y |
| dataType | Object | RW | 26 |  | Y |
| xml | String | R | 27 |  | Y |
| parsed | Boolean | R | 31 |  | Y |
| namespaceURI | String | R | 32 |  | Y |
| prefix | String | R | 33 |  | Y |
| baseName | String | R | 34 |  | Y |
| name | String | R | 131 |  | Y |
| entities | MSXML3.IXMLDOMNamedNodeMap | R | 132 |  | Y |
| notations | MSXML3.IXMLDOMNamedNodeMap | R | 133 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| insertBefore | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28]; Object refChild[In MarshalAs=27] | 13 | Y |
| replaceChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28]; MSXML3.IXMLDOMNode oldChild[In MarshalAs=28] | 14 | Y |
| removeChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode childNode[In MarshalAs=28] | 15 | Y |
| appendChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28] | 16 | Y |
| hasChildNodes | Boolean |  | 17 | Y |
| cloneNode | MSXML3.IXMLDOMNode | Boolean deep[In] | 19 | Y |
| transformNode | String | MSXML3.IXMLDOMNode stylesheet[In MarshalAs=28] | 28 | Y |
| selectNodes | MSXML3.IXMLDOMNodeList | String queryString[In MarshalAs=19] | 29 | Y |
| selectSingleNode | MSXML3.IXMLDOMNode | String queryString[In MarshalAs=19] | 30 | Y |
| transformNodeToObject | Void | MSXML3.IXMLDOMNode stylesheet[In MarshalAs=28]; Object outputObject[In MarshalAs=27] | 35 | Y |

#### 10 IXMLDOMElement
- GUID: `{2933BF86-7B36-11D2-B20E-00C04F983E60}`
- 直接父接口: `IXMLDOMNode`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| nodeName | String | R | 2 |  | Y |
| nodeValue | Object | RW | 3 |  | Y |
| nodeType | MSXML3.DOMNodeType | R | 4 |  | Y |
| parentNode | MSXML3.IXMLDOMNode | R | 6 |  | Y |
| childNodes | MSXML3.IXMLDOMNodeList | R | 7 |  | Y |
| firstChild | MSXML3.IXMLDOMNode | R | 8 |  | Y |
| lastChild | MSXML3.IXMLDOMNode | R | 9 |  | Y |
| previousSibling | MSXML3.IXMLDOMNode | R | 10 |  | Y |
| nextSibling | MSXML3.IXMLDOMNode | R | 11 |  | Y |
| attributes | MSXML3.IXMLDOMNamedNodeMap | R | 12 |  | Y |
| ownerDocument | MSXML3.IXMLDOMDocument | R | 18 |  | Y |
| nodeTypeString | String | R | 21 |  | Y |
| text | String | RW | 24 |  | Y |
| specified | Boolean | R | 22 |  | Y |
| definition | MSXML3.IXMLDOMNode | R | 23 |  | Y |
| nodeTypedValue | Object | RW | 25 |  | Y |
| dataType | Object | RW | 26 |  | Y |
| xml | String | R | 27 |  | Y |
| parsed | Boolean | R | 31 |  | Y |
| namespaceURI | String | R | 32 |  | Y |
| prefix | String | R | 33 |  | Y |
| baseName | String | R | 34 |  | Y |
| tagName | String | R | 97 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| insertBefore | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28]; Object refChild[In MarshalAs=27] | 13 | Y |
| replaceChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28]; MSXML3.IXMLDOMNode oldChild[In MarshalAs=28] | 14 | Y |
| removeChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode childNode[In MarshalAs=28] | 15 | Y |
| appendChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28] | 16 | Y |
| hasChildNodes | Boolean |  | 17 | Y |
| cloneNode | MSXML3.IXMLDOMNode | Boolean deep[In] | 19 | Y |
| transformNode | String | MSXML3.IXMLDOMNode stylesheet[In MarshalAs=28] | 28 | Y |
| selectNodes | MSXML3.IXMLDOMNodeList | String queryString[In MarshalAs=19] | 29 | Y |
| selectSingleNode | MSXML3.IXMLDOMNode | String queryString[In MarshalAs=19] | 30 | Y |
| transformNodeToObject | Void | MSXML3.IXMLDOMNode stylesheet[In MarshalAs=28]; Object outputObject[In MarshalAs=27] | 35 | Y |
| getAttribute | Object | String name[In MarshalAs=19] | 99 | Y |
| setAttribute | Void | String name[In MarshalAs=19]; Object value[In MarshalAs=27] | 100 | Y |
| removeAttribute | Void | String name[In MarshalAs=19] | 101 | Y |
| getAttributeNode | MSXML3.IXMLDOMAttribute | String name[In MarshalAs=19] | 102 | Y |
| setAttributeNode | MSXML3.IXMLDOMAttribute | MSXML3.IXMLDOMAttribute DOMAttribute[In MarshalAs=28] | 103 | Y |
| removeAttributeNode | MSXML3.IXMLDOMAttribute | MSXML3.IXMLDOMAttribute DOMAttribute[In MarshalAs=28] | 104 | Y |
| getElementsByTagName | MSXML3.IXMLDOMNodeList | String tagName[In MarshalAs=19] | 105 | Y |
| normalize | Void |  | 106 | Y |

#### 11 IXMLDOMEntity
- GUID: `{2933BF8D-7B36-11D2-B20E-00C04F983E60}`
- 直接父接口: `IXMLDOMNode`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| nodeName | String | R | 2 |  | Y |
| nodeValue | Object | RW | 3 |  | Y |
| nodeType | MSXML3.DOMNodeType | R | 4 |  | Y |
| parentNode | MSXML3.IXMLDOMNode | R | 6 |  | Y |
| childNodes | MSXML3.IXMLDOMNodeList | R | 7 |  | Y |
| firstChild | MSXML3.IXMLDOMNode | R | 8 |  | Y |
| lastChild | MSXML3.IXMLDOMNode | R | 9 |  | Y |
| previousSibling | MSXML3.IXMLDOMNode | R | 10 |  | Y |
| nextSibling | MSXML3.IXMLDOMNode | R | 11 |  | Y |
| attributes | MSXML3.IXMLDOMNamedNodeMap | R | 12 |  | Y |
| ownerDocument | MSXML3.IXMLDOMDocument | R | 18 |  | Y |
| nodeTypeString | String | R | 21 |  | Y |
| text | String | RW | 24 |  | Y |
| specified | Boolean | R | 22 |  | Y |
| definition | MSXML3.IXMLDOMNode | R | 23 |  | Y |
| nodeTypedValue | Object | RW | 25 |  | Y |
| dataType | Object | RW | 26 |  | Y |
| xml | String | R | 27 |  | Y |
| parsed | Boolean | R | 31 |  | Y |
| namespaceURI | String | R | 32 |  | Y |
| prefix | String | R | 33 |  | Y |
| baseName | String | R | 34 |  | Y |
| publicId | Object | R | 140 |  | Y |
| systemId | Object | R | 141 |  | Y |
| notationName | String | R | 142 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| insertBefore | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28]; Object refChild[In MarshalAs=27] | 13 | Y |
| replaceChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28]; MSXML3.IXMLDOMNode oldChild[In MarshalAs=28] | 14 | Y |
| removeChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode childNode[In MarshalAs=28] | 15 | Y |
| appendChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28] | 16 | Y |
| hasChildNodes | Boolean |  | 17 | Y |
| cloneNode | MSXML3.IXMLDOMNode | Boolean deep[In] | 19 | Y |
| transformNode | String | MSXML3.IXMLDOMNode stylesheet[In MarshalAs=28] | 28 | Y |
| selectNodes | MSXML3.IXMLDOMNodeList | String queryString[In MarshalAs=19] | 29 | Y |
| selectSingleNode | MSXML3.IXMLDOMNode | String queryString[In MarshalAs=19] | 30 | Y |
| transformNodeToObject | Void | MSXML3.IXMLDOMNode stylesheet[In MarshalAs=28]; Object outputObject[In MarshalAs=27] | 35 | Y |

#### 12 IXMLDOMEntityReference
- GUID: `{2933BF8E-7B36-11D2-B20E-00C04F983E60}`
- 直接父接口: `IXMLDOMNode`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| nodeName | String | R | 2 |  | Y |
| nodeValue | Object | RW | 3 |  | Y |
| nodeType | MSXML3.DOMNodeType | R | 4 |  | Y |
| parentNode | MSXML3.IXMLDOMNode | R | 6 |  | Y |
| childNodes | MSXML3.IXMLDOMNodeList | R | 7 |  | Y |
| firstChild | MSXML3.IXMLDOMNode | R | 8 |  | Y |
| lastChild | MSXML3.IXMLDOMNode | R | 9 |  | Y |
| previousSibling | MSXML3.IXMLDOMNode | R | 10 |  | Y |
| nextSibling | MSXML3.IXMLDOMNode | R | 11 |  | Y |
| attributes | MSXML3.IXMLDOMNamedNodeMap | R | 12 |  | Y |
| ownerDocument | MSXML3.IXMLDOMDocument | R | 18 |  | Y |
| nodeTypeString | String | R | 21 |  | Y |
| text | String | RW | 24 |  | Y |
| specified | Boolean | R | 22 |  | Y |
| definition | MSXML3.IXMLDOMNode | R | 23 |  | Y |
| nodeTypedValue | Object | RW | 25 |  | Y |
| dataType | Object | RW | 26 |  | Y |
| xml | String | R | 27 |  | Y |
| parsed | Boolean | R | 31 |  | Y |
| namespaceURI | String | R | 32 |  | Y |
| prefix | String | R | 33 |  | Y |
| baseName | String | R | 34 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| insertBefore | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28]; Object refChild[In MarshalAs=27] | 13 | Y |
| replaceChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28]; MSXML3.IXMLDOMNode oldChild[In MarshalAs=28] | 14 | Y |
| removeChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode childNode[In MarshalAs=28] | 15 | Y |
| appendChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28] | 16 | Y |
| hasChildNodes | Boolean |  | 17 | Y |
| cloneNode | MSXML3.IXMLDOMNode | Boolean deep[In] | 19 | Y |
| transformNode | String | MSXML3.IXMLDOMNode stylesheet[In MarshalAs=28] | 28 | Y |
| selectNodes | MSXML3.IXMLDOMNodeList | String queryString[In MarshalAs=19] | 29 | Y |
| selectSingleNode | MSXML3.IXMLDOMNode | String queryString[In MarshalAs=19] | 30 | Y |
| transformNodeToObject | Void | MSXML3.IXMLDOMNode stylesheet[In MarshalAs=28]; Object outputObject[In MarshalAs=27] | 35 | Y |

#### 13 IXMLDOMImplementation
- GUID: `{2933BF8F-7B36-11D2-B20E-00C04F983E60}`

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| hasFeature | Boolean | String feature[In MarshalAs=19]; String version[In MarshalAs=19] | 145 | Y |

#### 14 IXMLDOMNamedNodeMap
- GUID: `{2933BF83-7B36-11D2-B20E-00C04F983E60}`
- 直接父接口: `IEnumerable`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| item | MSXML3.IXMLDOMNode | R | 0 | Int32 index[In] | Y |
| length | Int32 | R | 74 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| getNamedItem | MSXML3.IXMLDOMNode | String name[In MarshalAs=19] | 83 | Y |
| setNamedItem | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newItem[In MarshalAs=28] | 84 | Y |
| removeNamedItem | MSXML3.IXMLDOMNode | String name[In MarshalAs=19] | 85 | Y |
| getQualifiedItem | MSXML3.IXMLDOMNode | String baseName[In MarshalAs=19]; String namespaceURI[In MarshalAs=19] | 87 | Y |
| removeQualifiedItem | MSXML3.IXMLDOMNode | String baseName[In MarshalAs=19]; String namespaceURI[In MarshalAs=19] | 88 | Y |
| nextNode | MSXML3.IXMLDOMNode |  | 89 | Y |
| reset | Void |  | 90 | Y |
| GetEnumerator | Collections.IEnumerator |  | -4 | Y |

#### 15 IXMLDOMNode
- GUID: `{2933BF80-7B36-11D2-B20E-00C04F983E60}`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| nodeName | String | R | 2 |  | Y |
| nodeValue | Object | RW | 3 |  | Y |
| nodeType | MSXML3.DOMNodeType | R | 4 |  | Y |
| parentNode | MSXML3.IXMLDOMNode | R | 6 |  | Y |
| childNodes | MSXML3.IXMLDOMNodeList | R | 7 |  | Y |
| firstChild | MSXML3.IXMLDOMNode | R | 8 |  | Y |
| lastChild | MSXML3.IXMLDOMNode | R | 9 |  | Y |
| previousSibling | MSXML3.IXMLDOMNode | R | 10 |  | Y |
| nextSibling | MSXML3.IXMLDOMNode | R | 11 |  | Y |
| attributes | MSXML3.IXMLDOMNamedNodeMap | R | 12 |  | Y |
| ownerDocument | MSXML3.IXMLDOMDocument | R | 18 |  | Y |
| nodeTypeString | String | R | 21 |  | Y |
| text | String | RW | 24 |  | Y |
| specified | Boolean | R | 22 |  | Y |
| definition | MSXML3.IXMLDOMNode | R | 23 |  | Y |
| nodeTypedValue | Object | RW | 25 |  | Y |
| dataType | Object | RW | 26 |  | Y |
| xml | String | R | 27 |  | Y |
| parsed | Boolean | R | 31 |  | Y |
| namespaceURI | String | R | 32 |  | Y |
| prefix | String | R | 33 |  | Y |
| baseName | String | R | 34 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| insertBefore | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28]; Object refChild[In MarshalAs=27] | 13 | Y |
| replaceChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28]; MSXML3.IXMLDOMNode oldChild[In MarshalAs=28] | 14 | Y |
| removeChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode childNode[In MarshalAs=28] | 15 | Y |
| appendChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28] | 16 | Y |
| hasChildNodes | Boolean |  | 17 | Y |
| cloneNode | MSXML3.IXMLDOMNode | Boolean deep[In] | 19 | Y |
| transformNode | String | MSXML3.IXMLDOMNode stylesheet[In MarshalAs=28] | 28 | Y |
| selectNodes | MSXML3.IXMLDOMNodeList | String queryString[In MarshalAs=19] | 29 | Y |
| selectSingleNode | MSXML3.IXMLDOMNode | String queryString[In MarshalAs=19] | 30 | Y |
| transformNodeToObject | Void | MSXML3.IXMLDOMNode stylesheet[In MarshalAs=28]; Object outputObject[In MarshalAs=27] | 35 | Y |

#### 16 IXMLDOMNodeList
- GUID: `{2933BF82-7B36-11D2-B20E-00C04F983E60}`
- 直接父接口: `IEnumerable`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| item | MSXML3.IXMLDOMNode | R | 0 | Int32 index[In] | Y |
| length | Int32 | R | 74 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| nextNode | MSXML3.IXMLDOMNode |  | 76 | Y |
| reset | Void |  | 77 | Y |
| GetEnumerator | Collections.IEnumerator |  | -4 | Y |

#### 17 IXMLDOMNotation
- GUID: `{2933BF8C-7B36-11D2-B20E-00C04F983E60}`
- 直接父接口: `IXMLDOMNode`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| nodeName | String | R | 2 |  | Y |
| nodeValue | Object | RW | 3 |  | Y |
| nodeType | MSXML3.DOMNodeType | R | 4 |  | Y |
| parentNode | MSXML3.IXMLDOMNode | R | 6 |  | Y |
| childNodes | MSXML3.IXMLDOMNodeList | R | 7 |  | Y |
| firstChild | MSXML3.IXMLDOMNode | R | 8 |  | Y |
| lastChild | MSXML3.IXMLDOMNode | R | 9 |  | Y |
| previousSibling | MSXML3.IXMLDOMNode | R | 10 |  | Y |
| nextSibling | MSXML3.IXMLDOMNode | R | 11 |  | Y |
| attributes | MSXML3.IXMLDOMNamedNodeMap | R | 12 |  | Y |
| ownerDocument | MSXML3.IXMLDOMDocument | R | 18 |  | Y |
| nodeTypeString | String | R | 21 |  | Y |
| text | String | RW | 24 |  | Y |
| specified | Boolean | R | 22 |  | Y |
| definition | MSXML3.IXMLDOMNode | R | 23 |  | Y |
| nodeTypedValue | Object | RW | 25 |  | Y |
| dataType | Object | RW | 26 |  | Y |
| xml | String | R | 27 |  | Y |
| parsed | Boolean | R | 31 |  | Y |
| namespaceURI | String | R | 32 |  | Y |
| prefix | String | R | 33 |  | Y |
| baseName | String | R | 34 |  | Y |
| publicId | Object | R | 136 |  | Y |
| systemId | Object | R | 137 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| insertBefore | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28]; Object refChild[In MarshalAs=27] | 13 | Y |
| replaceChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28]; MSXML3.IXMLDOMNode oldChild[In MarshalAs=28] | 14 | Y |
| removeChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode childNode[In MarshalAs=28] | 15 | Y |
| appendChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28] | 16 | Y |
| hasChildNodes | Boolean |  | 17 | Y |
| cloneNode | MSXML3.IXMLDOMNode | Boolean deep[In] | 19 | Y |
| transformNode | String | MSXML3.IXMLDOMNode stylesheet[In MarshalAs=28] | 28 | Y |
| selectNodes | MSXML3.IXMLDOMNodeList | String queryString[In MarshalAs=19] | 29 | Y |
| selectSingleNode | MSXML3.IXMLDOMNode | String queryString[In MarshalAs=19] | 30 | Y |
| transformNodeToObject | Void | MSXML3.IXMLDOMNode stylesheet[In MarshalAs=28]; Object outputObject[In MarshalAs=27] | 35 | Y |

#### 18 IXMLDOMParseError
- GUID: `{3EFAA426-272F-11D2-836F-0000F87A7782}`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| errorCode | Int32 | R | 0 |  | Y |
| url | String | R | 179 |  | Y |
| reason | String | R | 180 |  | Y |
| srcText | String | R | 181 |  | Y |
| line | Int32 | R | 182 |  | Y |
| linepos | Int32 | R | 183 |  | Y |
| filepos | Int32 | R | 184 |  | Y |

#### 19 IXMLDOMParseError2
- GUID: `{3EFAA428-272F-11D2-836F-0000F87A7782}`
- 直接父接口: `IXMLDOMParseError`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| errorCode | Int32 | R | 0 |  | Y |
| url | String | R | 179 |  | Y |
| reason | String | R | 180 |  | Y |
| srcText | String | R | 181 |  | Y |
| line | Int32 | R | 182 |  | Y |
| linepos | Int32 | R | 183 |  | Y |
| filepos | Int32 | R | 184 |  | Y |
| errorXPath | String | R | 190 |  | Y |
| allErrors | MSXML3.IXMLDOMParseErrorCollection | R | 187 |  | Y |
| errorParametersCount | Int32 | R | 189 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| errorParameters | String | Int32 index[In] | 188 | Y |

#### 20 IXMLDOMParseErrorCollection
- GUID: `{3EFAA429-272F-11D2-836F-0000F87A7782}`
- 直接父接口: `IEnumerable`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| item | MSXML3.IXMLDOMParseError2 | R | 0 | Int32 index[In] | Y |
| length | Int32 | R | 193 |  | Y |
| next | MSXML3.IXMLDOMParseError2 | R | 194 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| reset | Void |  | 195 | Y |
| GetEnumerator | Collections.IEnumerator |  | -4 | Y |

#### 21 IXMLDOMProcessingInstruction
- GUID: `{2933BF89-7B36-11D2-B20E-00C04F983E60}`
- 直接父接口: `IXMLDOMNode`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| nodeName | String | R | 2 |  | Y |
| nodeValue | Object | RW | 3 |  | Y |
| nodeType | MSXML3.DOMNodeType | R | 4 |  | Y |
| parentNode | MSXML3.IXMLDOMNode | R | 6 |  | Y |
| childNodes | MSXML3.IXMLDOMNodeList | R | 7 |  | Y |
| firstChild | MSXML3.IXMLDOMNode | R | 8 |  | Y |
| lastChild | MSXML3.IXMLDOMNode | R | 9 |  | Y |
| previousSibling | MSXML3.IXMLDOMNode | R | 10 |  | Y |
| nextSibling | MSXML3.IXMLDOMNode | R | 11 |  | Y |
| attributes | MSXML3.IXMLDOMNamedNodeMap | R | 12 |  | Y |
| ownerDocument | MSXML3.IXMLDOMDocument | R | 18 |  | Y |
| nodeTypeString | String | R | 21 |  | Y |
| text | String | RW | 24 |  | Y |
| specified | Boolean | R | 22 |  | Y |
| definition | MSXML3.IXMLDOMNode | R | 23 |  | Y |
| nodeTypedValue | Object | RW | 25 |  | Y |
| dataType | Object | RW | 26 |  | Y |
| xml | String | R | 27 |  | Y |
| parsed | Boolean | R | 31 |  | Y |
| namespaceURI | String | R | 32 |  | Y |
| prefix | String | R | 33 |  | Y |
| baseName | String | R | 34 |  | Y |
| target | String | R | 127 |  | Y |
| data | String | RW | 128 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| insertBefore | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28]; Object refChild[In MarshalAs=27] | 13 | Y |
| replaceChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28]; MSXML3.IXMLDOMNode oldChild[In MarshalAs=28] | 14 | Y |
| removeChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode childNode[In MarshalAs=28] | 15 | Y |
| appendChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28] | 16 | Y |
| hasChildNodes | Boolean |  | 17 | Y |
| cloneNode | MSXML3.IXMLDOMNode | Boolean deep[In] | 19 | Y |
| transformNode | String | MSXML3.IXMLDOMNode stylesheet[In MarshalAs=28] | 28 | Y |
| selectNodes | MSXML3.IXMLDOMNodeList | String queryString[In MarshalAs=19] | 29 | Y |
| selectSingleNode | MSXML3.IXMLDOMNode | String queryString[In MarshalAs=19] | 30 | Y |
| transformNodeToObject | Void | MSXML3.IXMLDOMNode stylesheet[In MarshalAs=28]; Object outputObject[In MarshalAs=27] | 35 | Y |

#### 22 IXMLDOMSchemaCollection
- GUID: `{373984C8-B845-449B-91E7-45AC83036ADE}`
- 直接父接口: `IEnumerable`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| length | Int32 | R | 6 |  | Y |
| namespaceURI | String | R | 0 | Int32 index[In] | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| add | Void | String namespaceURI[In MarshalAs=19]; Object var[In MarshalAs=27] | 3 | Y |
| get | MSXML3.IXMLDOMNode | String namespaceURI[In MarshalAs=19] | 4 | Y |
| remove | Void | String namespaceURI[In MarshalAs=19] | 5 | Y |
| addCollection | Void | MSXML3.IXMLDOMSchemaCollection otherCollection[In MarshalAs=28] | 8 | Y |
| GetEnumerator | Collections.IEnumerator |  | -4 | Y |

#### 23 IXMLDOMSchemaCollection2
- GUID: `{50EA08B0-DD1B-4664-9A50-C2F40F4BD79A}`
- 直接父接口: `IXMLDOMSchemaCollection`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| length | Int32 | R | 6 |  | Y |
| namespaceURI | String | R | 0 | Int32 index[In] | Y |
| validateOnLoad | Boolean | RW | 1420 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| add | Void | String namespaceURI[In MarshalAs=19]; Object var[In MarshalAs=27] | 3 | Y |
| get | MSXML3.IXMLDOMNode | String namespaceURI[In MarshalAs=19] | 4 | Y |
| remove | Void | String namespaceURI[In MarshalAs=19] | 5 | Y |
| addCollection | Void | MSXML3.IXMLDOMSchemaCollection otherCollection[In MarshalAs=28] | 8 | Y |
| GetEnumerator | Collections.IEnumerator |  | -4 | Y |
| validate | Void |  | 1419 | Y |
| getSchema | MSXML3.ISchema | String namespaceURI[In MarshalAs=19] | 1421 | Y |
| getDeclaration | MSXML3.ISchemaItem | MSXML3.IXMLDOMNode node[In MarshalAs=28] | 1422 | Y |

#### 24 IXMLDOMSelection
- GUID: `{AA634FC7-5888-44A7-A257-3A47150D3A0E}`
- 直接父接口: `IXMLDOMNodeList`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| item | MSXML3.IXMLDOMNode | R | 0 | Int32 index[In] | Y |
| length | Int32 | R | 74 |  | Y |
| expr | String | RW | 81 |  | Y |
| context | MSXML3.IXMLDOMNode | RW | 82 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| nextNode | MSXML3.IXMLDOMNode |  | 76 | Y |
| reset | Void |  | 77 | Y |
| GetEnumerator | Collections.IEnumerator |  | -4 | Y |
| peekNode | MSXML3.IXMLDOMNode |  | 83 | Y |
| matches | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode pNode[In MarshalAs=28] | 84 | Y |
| removeNext | MSXML3.IXMLDOMNode |  | 85 | Y |
| removeAll | Void |  | 86 | Y |
| clone | MSXML3.IXMLDOMSelection |  | 87 | Y |
| getProperty | Object | String name[In MarshalAs=19] | 88 | Y |
| setProperty | Void | String name[In MarshalAs=19]; Object value[In MarshalAs=27] | 89 | Y |

#### 25 IXMLDOMText
- GUID: `{2933BF87-7B36-11D2-B20E-00C04F983E60}`
- 直接父接口: `IXMLDOMCharacterData`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| nodeName | String | R | 2 |  | Y |
| nodeValue | Object | RW | 3 |  | Y |
| nodeType | MSXML3.DOMNodeType | R | 4 |  | Y |
| parentNode | MSXML3.IXMLDOMNode | R | 6 |  | Y |
| childNodes | MSXML3.IXMLDOMNodeList | R | 7 |  | Y |
| firstChild | MSXML3.IXMLDOMNode | R | 8 |  | Y |
| lastChild | MSXML3.IXMLDOMNode | R | 9 |  | Y |
| previousSibling | MSXML3.IXMLDOMNode | R | 10 |  | Y |
| nextSibling | MSXML3.IXMLDOMNode | R | 11 |  | Y |
| attributes | MSXML3.IXMLDOMNamedNodeMap | R | 12 |  | Y |
| ownerDocument | MSXML3.IXMLDOMDocument | R | 18 |  | Y |
| nodeTypeString | String | R | 21 |  | Y |
| text | String | RW | 24 |  | Y |
| specified | Boolean | R | 22 |  | Y |
| definition | MSXML3.IXMLDOMNode | R | 23 |  | Y |
| nodeTypedValue | Object | RW | 25 |  | Y |
| dataType | Object | RW | 26 |  | Y |
| xml | String | R | 27 |  | Y |
| parsed | Boolean | R | 31 |  | Y |
| namespaceURI | String | R | 32 |  | Y |
| prefix | String | R | 33 |  | Y |
| baseName | String | R | 34 |  | Y |
| data | String | RW | 109 |  | Y |
| length | Int32 | R | 110 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| insertBefore | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28]; Object refChild[In MarshalAs=27] | 13 | Y |
| replaceChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28]; MSXML3.IXMLDOMNode oldChild[In MarshalAs=28] | 14 | Y |
| removeChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode childNode[In MarshalAs=28] | 15 | Y |
| appendChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28] | 16 | Y |
| hasChildNodes | Boolean |  | 17 | Y |
| cloneNode | MSXML3.IXMLDOMNode | Boolean deep[In] | 19 | Y |
| transformNode | String | MSXML3.IXMLDOMNode stylesheet[In MarshalAs=28] | 28 | Y |
| selectNodes | MSXML3.IXMLDOMNodeList | String queryString[In MarshalAs=19] | 29 | Y |
| selectSingleNode | MSXML3.IXMLDOMNode | String queryString[In MarshalAs=19] | 30 | Y |
| transformNodeToObject | Void | MSXML3.IXMLDOMNode stylesheet[In MarshalAs=28]; Object outputObject[In MarshalAs=27] | 35 | Y |
| substringData | String | Int32 offset[In]; Int32 count[In] | 111 | Y |
| appendData | Void | String data[In MarshalAs=19] | 112 | Y |
| insertData | Void | Int32 offset[In]; String data[In MarshalAs=19] | 113 | Y |
| deleteData | Void | Int32 offset[In]; Int32 count[In] | 114 | Y |
| replaceData | Void | Int32 offset[In]; Int32 count[In]; String data[In MarshalAs=19] | 115 | Y |
| splitText | MSXML3.IXMLDOMText | Int32 offset[In] | 123 | Y |


### 2.2 DOM coclass aliases
#### 26 DOMDocument
- GUID: `{2933BF95-7B36-11D2-B20E-00C04F983E60}`
- 直接父接口: `IXMLDOMDocument2`, `XMLDOMDocumentEvents_Event`

#### 27 DOMDocument26
- GUID: `{2933BF95-7B36-11D2-B20E-00C04F983E60}`
- 直接父接口: `IXMLDOMDocument2`, `XMLDOMDocumentEvents_Event`

#### 28 DOMDocument30
- GUID: `{2933BF95-7B36-11D2-B20E-00C04F983E60}`
- 直接父接口: `IXMLDOMDocument2`, `XMLDOMDocumentEvents_Event`

#### 29 FreeThreadedDOMDocument
- GUID: `{2933BF95-7B36-11D2-B20E-00C04F983E60}`
- 直接父接口: `IXMLDOMDocument2`, `XMLDOMDocumentEvents_Event`

#### 30 FreeThreadedDOMDocument26
- GUID: `{2933BF95-7B36-11D2-B20E-00C04F983E60}`
- 直接父接口: `IXMLDOMDocument2`, `XMLDOMDocumentEvents_Event`

#### 31 FreeThreadedDOMDocument30
- GUID: `{2933BF95-7B36-11D2-B20E-00C04F983E60}`
- 直接父接口: `IXMLDOMDocument2`, `XMLDOMDocumentEvents_Event`

#### 32 XMLSchemaCache
- GUID: `{373984C8-B845-449B-91E7-45AC83036ADE}`
- 直接父接口: `IXMLDOMSchemaCollection`

#### 33 XMLSchemaCache26
- GUID: `{373984C8-B845-449B-91E7-45AC83036ADE}`
- 直接父接口: `IXMLDOMSchemaCollection`

#### 34 XMLSchemaCache30
- GUID: `{373984C8-B845-449B-91E7-45AC83036ADE}`
- 直接父接口: `IXMLDOMSchemaCollection`


### 2.3 XSL
#### 35 IXSLProcessor
- GUID: `{2933BF92-7B36-11D2-B20E-00C04F983E60}`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| input | Object | RW | 2 |  | Y |
| ownerTemplate | MSXML3.IXSLTemplate | R | 3 |  | Y |
| startMode | String | R | 5 |  | Y |
| startModeURI | String | R | 6 |  | Y |
| output | Object | RW | 7 |  | Y |
| readyState | Int32 | R | 10 |  | Y |
| stylesheet | MSXML3.IXMLDOMNode | R | 13 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| setStartMode | Void | String mode[In MarshalAs=19]; String namespaceURI[In Optional Default=""] | 4 | Y |
| transform | Boolean |  | 8 | Y |
| reset | Void |  | 9 | Y |
| addParameter | Void | String baseName[In MarshalAs=19]; Object parameter[In MarshalAs=27]; String namespaceURI[In Optional Default=""] | 11 | Y |
| addObject | Void | Object obj[In MarshalAs=26]; String namespaceURI[In MarshalAs=19] | 12 | Y |

#### 36 IXSLTemplate
- GUID: `{2933BF93-7B36-11D2-B20E-00C04F983E60}`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| stylesheet | MSXML3.IXMLDOMNode | RW | 2 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| createProcessor | MSXML3.IXSLProcessor |  | 3 | Y |

#### 37 IXTLRuntime
- GUID: `{3EFAA425-272F-11D2-836F-0000F87A7782}`
- 直接父接口: `IXMLDOMNode`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| nodeName | String | R | 2 |  | Y |
| nodeValue | Object | RW | 3 |  | Y |
| nodeType | MSXML3.DOMNodeType | R | 4 |  | Y |
| parentNode | MSXML3.IXMLDOMNode | R | 6 |  | Y |
| childNodes | MSXML3.IXMLDOMNodeList | R | 7 |  | Y |
| firstChild | MSXML3.IXMLDOMNode | R | 8 |  | Y |
| lastChild | MSXML3.IXMLDOMNode | R | 9 |  | Y |
| previousSibling | MSXML3.IXMLDOMNode | R | 10 |  | Y |
| nextSibling | MSXML3.IXMLDOMNode | R | 11 |  | Y |
| attributes | MSXML3.IXMLDOMNamedNodeMap | R | 12 |  | Y |
| ownerDocument | MSXML3.IXMLDOMDocument | R | 18 |  | Y |
| nodeTypeString | String | R | 21 |  | Y |
| text | String | RW | 24 |  | Y |
| specified | Boolean | R | 22 |  | Y |
| definition | MSXML3.IXMLDOMNode | R | 23 |  | Y |
| nodeTypedValue | Object | RW | 25 |  | Y |
| dataType | Object | RW | 26 |  | Y |
| xml | String | R | 27 |  | Y |
| parsed | Boolean | R | 31 |  | Y |
| namespaceURI | String | R | 32 |  | Y |
| prefix | String | R | 33 |  | Y |
| baseName | String | R | 34 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| insertBefore | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28]; Object refChild[In MarshalAs=27] | 13 | Y |
| replaceChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28]; MSXML3.IXMLDOMNode oldChild[In MarshalAs=28] | 14 | Y |
| removeChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode childNode[In MarshalAs=28] | 15 | Y |
| appendChild | MSXML3.IXMLDOMNode | MSXML3.IXMLDOMNode newChild[In MarshalAs=28] | 16 | Y |
| hasChildNodes | Boolean |  | 17 | Y |
| cloneNode | MSXML3.IXMLDOMNode | Boolean deep[In] | 19 | Y |
| transformNode | String | MSXML3.IXMLDOMNode stylesheet[In MarshalAs=28] | 28 | Y |
| selectNodes | MSXML3.IXMLDOMNodeList | String queryString[In MarshalAs=19] | 29 | Y |
| selectSingleNode | MSXML3.IXMLDOMNode | String queryString[In MarshalAs=19] | 30 | Y |
| transformNodeToObject | Void | MSXML3.IXMLDOMNode stylesheet[In MarshalAs=28]; Object outputObject[In MarshalAs=27] | 35 | Y |
| uniqueID | Int32 | MSXML3.IXMLDOMNode pNode[In MarshalAs=28] | 187 | Y |
| depth | Int32 | MSXML3.IXMLDOMNode pNode[In MarshalAs=28] | 188 | Y |
| childNumber | Int32 | MSXML3.IXMLDOMNode pNode[In MarshalAs=28] | 189 | Y |
| ancestorChildNumber | Int32 | String bstrNodeName[In MarshalAs=19]; MSXML3.IXMLDOMNode pNode[In MarshalAs=28] | 190 | Y |
| absoluteChildNumber | Int32 | MSXML3.IXMLDOMNode pNode[In MarshalAs=28] | 191 | Y |
| formatIndex | String | Int32 lIndex[In]; String bstrFormat[In MarshalAs=19] | 192 | Y |
| formatNumber | String | Double dblNumber[In]; String bstrFormat[In MarshalAs=19] | 193 | Y |
| formatDate | String | Object varDate[In MarshalAs=27]; String bstrFormat[In MarshalAs=19]; Object varDestLocale[In MarshalAs=27] | 194 | Y |
| formatTime | String | Object varTime[In MarshalAs=27]; String bstrFormat[In MarshalAs=19]; Object varDestLocale[In MarshalAs=27] | 195 | Y |

#### 38 XSLTemplate
- GUID: `{2933BF93-7B36-11D2-B20E-00C04F983E60}`
- 直接父接口: `IXSLTemplate`

#### 39 XSLTemplate26
- GUID: `{2933BF93-7B36-11D2-B20E-00C04F983E60}`
- 直接父接口: `IXSLTemplate`

#### 40 XSLTemplate30
- GUID: `{2933BF93-7B36-11D2-B20E-00C04F983E60}`
- 直接父接口: `IXSLTemplate`


### 2.4 XMLHTTP
#### 41 IServerXMLHTTPRequest
- GUID: `{2E9196BF-13BA-4DD4-91CA-6C571F281495}`
- 直接父接口: `IXMLHTTPRequest`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| status | Int32 | R | 7 |  | Y |
| statusText | String | R | 8 |  | Y |
| responseXML | Object | R | 9 |  | Y |
| responseText | String | R | 10 |  | Y |
| responseBody | Object | R | 11 |  | Y |
| responseStream | Object | R | 12 |  | Y |
| readyState | Int32 | R | 13 |  | Y |
| onreadystatechange | Object | RW | 14 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| open | Void | String bstrMethod[In MarshalAs=19]; String bstrUrl[In MarshalAs=19]; Object varAsync[In MarshalAs=27]; Object bstrUser[In MarshalAs=27]; Object bstrPassword[In MarshalAs=27] | 1 | Y |
| setRequestHeader | Void | String bstrHeader[In MarshalAs=19]; String bstrValue[In MarshalAs=19] | 2 | Y |
| getResponseHeader | String | String bstrHeader[In MarshalAs=19] | 3 | Y |
| getAllResponseHeaders | String |  | 4 | Y |
| send | Void | Object varBody[In MarshalAs=27] | 5 | Y |
| abort | Void |  | 6 | Y |
| setTimeouts | Void | Int32 resolveTimeout[In]; Int32 connectTimeout[In]; Int32 sendTimeout[In]; Int32 receiveTimeout[In] | 15 | Y |
| waitForResponse | Boolean | Object timeoutInSeconds[In MarshalAs=27] | 16 | Y |
| getOption | Object | MSXML3.SERVERXMLHTTP_OPTION option[In] | 17 | Y |
| setOption | Void | MSXML3.SERVERXMLHTTP_OPTION option[In]; Object value[In MarshalAs=27] | 18 | Y |

#### 42 IServerXMLHTTPRequest2
- GUID: `{2E01311B-C322-4B0A-BD77-B90CFDC8DCE7}`
- 直接父接口: `IServerXMLHTTPRequest`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| status | Int32 | R | 7 |  | Y |
| statusText | String | R | 8 |  | Y |
| responseXML | Object | R | 9 |  | Y |
| responseText | String | R | 10 |  | Y |
| responseBody | Object | R | 11 |  | Y |
| responseStream | Object | R | 12 |  | Y |
| readyState | Int32 | R | 13 |  | Y |
| onreadystatechange | Object | RW | 14 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| open | Void | String bstrMethod[In MarshalAs=19]; String bstrUrl[In MarshalAs=19]; Object varAsync[In MarshalAs=27]; Object bstrUser[In MarshalAs=27]; Object bstrPassword[In MarshalAs=27] | 1 | Y |
| setRequestHeader | Void | String bstrHeader[In MarshalAs=19]; String bstrValue[In MarshalAs=19] | 2 | Y |
| getResponseHeader | String | String bstrHeader[In MarshalAs=19] | 3 | Y |
| getAllResponseHeaders | String |  | 4 | Y |
| send | Void | Object varBody[In MarshalAs=27] | 5 | Y |
| abort | Void |  | 6 | Y |
| setTimeouts | Void | Int32 resolveTimeout[In]; Int32 connectTimeout[In]; Int32 sendTimeout[In]; Int32 receiveTimeout[In] | 15 | Y |
| waitForResponse | Boolean | Object timeoutInSeconds[In MarshalAs=27] | 16 | Y |
| getOption | Object | MSXML3.SERVERXMLHTTP_OPTION option[In] | 17 | Y |
| setOption | Void | MSXML3.SERVERXMLHTTP_OPTION option[In]; Object value[In MarshalAs=27] | 18 | Y |
| setProxy | Void | MSXML3.SXH_PROXY_SETTING proxySetting[In]; Object varProxyServer[In MarshalAs=27]; Object varBypassList[In MarshalAs=27] | 19 | Y |
| setProxyCredentials | Void | String bstrUserName[In MarshalAs=19]; String bstrPassword[In MarshalAs=19] | 20 | Y |

#### 43 IXMLHTTPRequest
- GUID: `{ED8C108D-4349-11D2-91A4-00C04F7969E8}`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| status | Int32 | R | 7 |  | Y |
| statusText | String | R | 8 |  | Y |
| responseXML | Object | R | 9 |  | Y |
| responseText | String | R | 10 |  | Y |
| responseBody | Object | R | 11 |  | Y |
| responseStream | Object | R | 12 |  | Y |
| readyState | Int32 | R | 13 |  | Y |
| onreadystatechange | Object | RW | 14 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| open | Void | String bstrMethod[In MarshalAs=19]; String bstrUrl[In MarshalAs=19]; Object varAsync[In MarshalAs=27]; Object bstrUser[In MarshalAs=27]; Object bstrPassword[In MarshalAs=27] | 1 | Y |
| setRequestHeader | Void | String bstrHeader[In MarshalAs=19]; String bstrValue[In MarshalAs=19] | 2 | Y |
| getResponseHeader | String | String bstrHeader[In MarshalAs=19] | 3 | Y |
| getAllResponseHeaders | String |  | 4 | Y |
| send | Void | Object varBody[In MarshalAs=27] | 5 | Y |
| abort | Void |  | 6 | Y |

#### 44 ServerXMLHTTP
- GUID: `{2E9196BF-13BA-4DD4-91CA-6C571F281495}`
- 直接父接口: `IServerXMLHTTPRequest`

#### 45 ServerXMLHTTP30
- GUID: `{2E9196BF-13BA-4DD4-91CA-6C571F281495}`
- 直接父接口: `IServerXMLHTTPRequest`

#### 46 XMLHTTP
- GUID: `{ED8C108D-4349-11D2-91A4-00C04F7969E8}`
- 直接父接口: `IXMLHTTPRequest`

#### 47 XMLHTTP26
- GUID: `{ED8C108D-4349-11D2-91A4-00C04F7969E8}`
- 直接父接口: `IXMLHTTPRequest`

#### 48 XMLHTTP30
- GUID: `{ED8C108D-4349-11D2-91A4-00C04F7969E8}`
- 直接父接口: `IXMLHTTPRequest`


### 2.5 SAX (ISAX* vtable / IVBSAX* dispatch)
#### 49 ISAXAttributes
- GUID: `{F078ABE1-45D2-4832-91EA-4466CE2F25C9}`

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| getLength | Int32 |  |  | Y |
| getURI | Void | Int32 nIndex[In]; IntPtr ppwchUri[Out]; Int32& pcchUri[Out] |  | Y |
| getLocalName | Void | Int32 nIndex[In]; IntPtr ppwchLocalName[Out]; Int32& pcchLocalName[Out] |  | Y |
| getQName | Void | Int32 nIndex[In]; IntPtr ppwchQName[Out]; Int32& pcchQName[Out] |  | Y |
| getName | Void | Int32 nIndex[In]; IntPtr ppwchUri[Out]; Int32& pcchUri[Out]; IntPtr ppwchLocalName[Out]; Int32& pcchLocalName[Out]; IntPtr ppwchQName[Out]; Int32& pcchQName[Out] |  | Y |
| getIndexFromName | Int32 | UInt16& pwchUri[In]; Int32 cchUri[In]; UInt16& pwchLocalName[In]; Int32 cchLocalName[In] |  | Y |
| getIndexFromQName | Int32 | UInt16& pwchQName[In]; Int32 cchQName[In] |  | Y |
| getType | Void | Int32 nIndex[In]; IntPtr ppwchType[Out]; Int32& pcchType[Out] |  | Y |
| getTypeFromName | Void | UInt16& pwchUri[In]; Int32 cchUri[In]; UInt16& pwchLocalName[In]; Int32 cchLocalName[In]; IntPtr ppwchType[Out]; Int32& pcchType[Out] |  | Y |
| getTypeFromQName | Void | UInt16& pwchQName[In]; Int32 cchQName[In]; IntPtr ppwchType[Out]; Int32& pcchType[Out] |  | Y |
| getValue | Void | Int32 nIndex[In]; IntPtr ppwchValue[Out]; Int32& pcchValue[Out] |  | Y |
| getValueFromName | Void | UInt16& pwchUri[In]; Int32 cchUri[In]; UInt16& pwchLocalName[In]; Int32 cchLocalName[In]; IntPtr ppwchValue[Out]; Int32& pcchValue[Out] |  | Y |
| getValueFromQName | Void | UInt16& pwchQName[In]; Int32 cchQName[In]; IntPtr ppwchValue[Out]; Int32& pcchValue[Out] |  | Y |

#### 50 ISAXContentHandler
- GUID: `{1545CDFA-9E4E-4497-A8A4-2BF7D0112C44}`

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| putDocumentLocator | Void | MSXML3.ISAXLocator pLocator[In MarshalAs=28] |  | Y |
| startDocument | Void |  |  | Y |
| endDocument | Void |  |  | Y |
| startPrefixMapping | Void | UInt16& pwchPrefix[In]; Int32 cchPrefix[In]; UInt16& pwchUri[In]; Int32 cchUri[In] |  | Y |
| endPrefixMapping | Void | UInt16& pwchPrefix[In]; Int32 cchPrefix[In] |  | Y |
| startElement | Void | UInt16& pwchNamespaceUri[In]; Int32 cchNamespaceUri[In]; UInt16& pwchLocalName[In]; Int32 cchLocalName[In]; UInt16& pwchQName[In]; Int32 cchQName[In]; MSXML3.ISAXAttributes pAttributes[In MarshalAs=28] |  | Y |
| endElement | Void | UInt16& pwchNamespaceUri[In]; Int32 cchNamespaceUri[In]; UInt16& pwchLocalName[In]; Int32 cchLocalName[In]; UInt16& pwchQName[In]; Int32 cchQName[In] |  | Y |
| characters | Void | UInt16& pwchChars[In]; Int32 cchChars[In] |  | Y |
| ignorableWhitespace | Void | UInt16& pwchChars[In]; Int32 cchChars[In] |  | Y |
| processingInstruction | Void | UInt16& pwchTarget[In]; Int32 cchTarget[In]; UInt16& pwchData[In]; Int32 cchData[In] |  | Y |
| skippedEntity | Void | UInt16& pwchName[In]; Int32 cchName[In] |  | Y |

#### 51 ISAXDeclHandler
- GUID: `{862629AC-771A-47B2-8337-4E6843C1BE90}`

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| elementDecl | Void | UInt16& pwchName[In]; Int32 cchName[In]; UInt16& pwchModel[In]; Int32 cchModel[In] |  | Y |
| attributeDecl | Void | UInt16& pwchElementName[In]; Int32 cchElementName[In]; UInt16& pwchAttributeName[In]; Int32 cchAttributeName[In]; UInt16& pwchType[In]; Int32 cchType[In]; UInt16& pwchValueDefault[In]; Int32 cchValueDefault[In]; UInt16& pwchValue[In]; Int32 cchValue[In] |  | Y |
| internalEntityDecl | Void | UInt16& pwchName[In]; Int32 cchName[In]; UInt16& pwchValue[In]; Int32 cchValue[In] |  | Y |
| externalEntityDecl | Void | UInt16& pwchName[In]; Int32 cchName[In]; UInt16& pwchPublicId[In]; Int32 cchPublicId[In]; UInt16& pwchSystemId[In]; Int32 cchSystemId[In] |  | Y |

#### 52 ISAXDTDHandler
- GUID: `{E15C1BAF-AFB3-4D60-8C36-19A8C45DEFED}`

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| notationDecl | Void | UInt16& pwchName[In]; Int32 cchName[In]; UInt16& pwchPublicId[In]; Int32 cchPublicId[In]; UInt16& pwchSystemId[In]; Int32 cchSystemId[In] |  | Y |
| unparsedEntityDecl | Void | UInt16& pwchName[In]; Int32 cchName[In]; UInt16& pwchPublicId[In]; Int32 cchPublicId[In]; UInt16& pwchSystemId[In]; Int32 cchSystemId[In]; UInt16& pwchNotationName[In]; Int32 cchNotationName[In] |  | Y |

#### 53 ISAXEntityResolver
- GUID: `{99BCA7BD-E8C4-4D5F-A0CF-6D907901FF07}`

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| resolveEntity | Object | UInt16& pwchPublicId[In]; UInt16& pwchSystemId[In] |  | Y |

#### 54 ISAXErrorHandler
- GUID: `{A60511C4-CCF5-479E-98A3-DC8DC545B7D0}`

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| error | Void | MSXML3.ISAXLocator pLocator[In MarshalAs=28]; UInt16& pwchErrorMessage[In]; Int32 hrErrorCode[In MarshalAs=45] |  | Y |
| fatalError | Void | MSXML3.ISAXLocator pLocator[In MarshalAs=28]; UInt16& pwchErrorMessage[In]; Int32 hrErrorCode[In MarshalAs=45] |  | Y |
| ignorableWarning | Void | MSXML3.ISAXLocator pLocator[In MarshalAs=28]; UInt16& pwchErrorMessage[In]; Int32 hrErrorCode[In MarshalAs=45] |  | Y |

#### 55 ISAXLexicalHandler
- GUID: `{7F85D5F5-47A8-4497-BDA5-84BA04819EA6}`

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| startDTD | Void | UInt16& pwchName[In]; Int32 cchName[In]; UInt16& pwchPublicId[In]; Int32 cchPublicId[In]; UInt16& pwchSystemId[In]; Int32 cchSystemId[In] |  | Y |
| endDTD | Void |  |  | Y |
| startEntity | Void | UInt16& pwchName[In]; Int32 cchName[In] |  | Y |
| endEntity | Void | UInt16& pwchName[In]; Int32 cchName[In] |  | Y |
| startCDATA | Void |  |  | Y |
| endCDATA | Void |  |  | Y |
| comment | Void | UInt16& pwchChars[In]; Int32 cchChars[In] |  | Y |

#### 56 ISAXLocator
- GUID: `{9B7E472A-0DE4-4640-BFF3-84D38A051C31}`

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| getColumnNumber | Int32 |  |  | Y |
| getLineNumber | Int32 |  |  | Y |
| getPublicId | IntPtr |  |  | Y |
| getSystemId | IntPtr |  |  | Y |

#### 57 ISAXXMLFilter
- GUID: `{70409222-CA09-4475-ACB8-40312FE8D145}`
- 直接父接口: `ISAXXMLReader`

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| getFeature | Boolean | UInt16& pwchName[In] |  | Y |
| putFeature | Void | UInt16& pwchName[In]; Boolean vfValue[In] |  | Y |
| getProperty | Object | UInt16& pwchName[In] |  | Y |
| putProperty | Void | UInt16& pwchName[In]; Object varValue[In MarshalAs=27] |  | Y |
| getEntityResolver | MSXML3.ISAXEntityResolver |  |  | Y |
| putEntityResolver | Void | MSXML3.ISAXEntityResolver pResolver[In MarshalAs=28] |  | Y |
| getContentHandler | MSXML3.ISAXContentHandler |  |  | Y |
| putContentHandler | Void | MSXML3.ISAXContentHandler pHandler[In MarshalAs=28] |  | Y |
| getDTDHandler | MSXML3.ISAXDTDHandler |  |  | Y |
| putDTDHandler | Void | MSXML3.ISAXDTDHandler pHandler[In MarshalAs=28] |  | Y |
| getErrorHandler | MSXML3.ISAXErrorHandler |  |  | Y |
| putErrorHandler | Void | MSXML3.ISAXErrorHandler pHandler[In MarshalAs=28] |  | Y |
| getBaseURL | IntPtr |  |  | Y |
| putBaseURL | Void | UInt16& pwchBaseUrl[In] |  | Y |
| getSecureBaseURL | IntPtr |  |  | Y |
| putSecureBaseURL | Void | UInt16& pwchSecureBaseUrl[In] |  | Y |
| parse | Void | Object varInput[In MarshalAs=27] |  | Y |
| parseURL | Void | UInt16& pwchUrl[In] |  | Y |
| getParent | MSXML3.ISAXXMLReader |  |  | Y |
| putParent | Void | MSXML3.ISAXXMLReader pReader[In MarshalAs=28] |  | Y |

#### 58 ISAXXMLReader
- GUID: `{A4F96ED0-F829-476E-81C0-CDC7BD2A0802}`

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| getFeature | Boolean | UInt16& pwchName[In] |  | Y |
| putFeature | Void | UInt16& pwchName[In]; Boolean vfValue[In] |  | Y |
| getProperty | Object | UInt16& pwchName[In] |  | Y |
| putProperty | Void | UInt16& pwchName[In]; Object varValue[In MarshalAs=27] |  | Y |
| getEntityResolver | MSXML3.ISAXEntityResolver |  |  | Y |
| putEntityResolver | Void | MSXML3.ISAXEntityResolver pResolver[In MarshalAs=28] |  | Y |
| getContentHandler | MSXML3.ISAXContentHandler |  |  | Y |
| putContentHandler | Void | MSXML3.ISAXContentHandler pHandler[In MarshalAs=28] |  | Y |
| getDTDHandler | MSXML3.ISAXDTDHandler |  |  | Y |
| putDTDHandler | Void | MSXML3.ISAXDTDHandler pHandler[In MarshalAs=28] |  | Y |
| getErrorHandler | MSXML3.ISAXErrorHandler |  |  | Y |
| putErrorHandler | Void | MSXML3.ISAXErrorHandler pHandler[In MarshalAs=28] |  | Y |
| getBaseURL | IntPtr |  |  | Y |
| putBaseURL | Void | UInt16& pwchBaseUrl[In] |  | Y |
| getSecureBaseURL | IntPtr |  |  | Y |
| putSecureBaseURL | Void | UInt16& pwchSecureBaseUrl[In] |  | Y |
| parse | Void | Object varInput[In MarshalAs=27] |  | Y |
| parseURL | Void | UInt16& pwchUrl[In] |  | Y |

#### 59 IVBSAXAttributes
- GUID: `{10DC0586-132B-4CAC-8BB3-DB00AC8B7EE0}`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| length | Int32 | R | 1344 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| getURI | String | Int32 nIndex[In] | 1345 | Y |
| getLocalName | String | Int32 nIndex[In] | 1346 | Y |
| getQName | String | Int32 nIndex[In] | 1347 | Y |
| getIndexFromName | Int32 | String strURI[In MarshalAs=19]; String strLocalName[In MarshalAs=19] | 1348 | Y |
| getIndexFromQName | Int32 | String strQName[In MarshalAs=19] | 1349 | Y |
| getType | String | Int32 nIndex[In] | 1350 | Y |
| getTypeFromName | String | String strURI[In MarshalAs=19]; String strLocalName[In MarshalAs=19] | 1351 | Y |
| getTypeFromQName | String | String strQName[In MarshalAs=19] | 1352 | Y |
| getValue | String | Int32 nIndex[In] | 1353 | Y |
| getValueFromName | String | String strURI[In MarshalAs=19]; String strLocalName[In MarshalAs=19] | 1354 | Y |
| getValueFromQName | String | String strQName[In MarshalAs=19] | 1355 | Y |

#### 60 IVBSAXContentHandler
- GUID: `{2ED7290A-4DD5-4B46-BB26-4E4155E77FAA}`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| documentLocator | MSXML3.IVBSAXLocator | RW | 1322 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| startDocument | Void |  | 1323 | Y |
| endDocument | Void |  | 1324 | Y |
| startPrefixMapping | Void | String& strPrefix[In Out MarshalAs=19]; String& strURI[In Out MarshalAs=19] | 1325 | Y |
| endPrefixMapping | Void | String& strPrefix[In Out MarshalAs=19] | 1326 | Y |
| startElement | Void | String& strNamespaceURI[In Out MarshalAs=19]; String& strLocalName[In Out MarshalAs=19]; String& strQName[In Out MarshalAs=19]; MSXML3.IVBSAXAttributes oAttributes[In MarshalAs=28] | 1327 | Y |
| endElement | Void | String& strNamespaceURI[In Out MarshalAs=19]; String& strLocalName[In Out MarshalAs=19]; String& strQName[In Out MarshalAs=19] | 1328 | Y |
| characters | Void | String& strChars[In Out MarshalAs=19] | 1329 | Y |
| ignorableWhitespace | Void | String& strChars[In Out MarshalAs=19] | 1330 | Y |
| processingInstruction | Void | String& strTarget[In Out MarshalAs=19]; String& strData[In Out MarshalAs=19] | 1331 | Y |
| skippedEntity | Void | String& strName[In Out MarshalAs=19] | 1332 | Y |

#### 61 IVBSAXDeclHandler
- GUID: `{E8917260-7579-4BE1-B5DD-7AFBFA6F077B}`

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| elementDecl | Void | String& strName[In Out MarshalAs=19]; String& strModel[In Out MarshalAs=19] | 1367 | Y |
| attributeDecl | Void | String& strElementName[In Out MarshalAs=19]; String& strAttributeName[In Out MarshalAs=19]; String& strType[In Out MarshalAs=19]; String& strValueDefault[In Out MarshalAs=19]; String& strValue[In Out MarshalAs=19] | 1368 | Y |
| internalEntityDecl | Void | String& strName[In Out MarshalAs=19]; String& strValue[In Out MarshalAs=19] | 1369 | Y |
| externalEntityDecl | Void | String& strName[In Out MarshalAs=19]; String& strPublicId[In Out MarshalAs=19]; String& strSystemId[In Out MarshalAs=19] | 1370 | Y |

#### 62 IVBSAXDTDHandler
- GUID: `{24FB3297-302D-4620-BA39-3A732D850558}`

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| notationDecl | Void | String& strName[In Out MarshalAs=19]; String& strPublicId[In Out MarshalAs=19]; String& strSystemId[In Out MarshalAs=19] | 1335 | Y |
| unparsedEntityDecl | Void | String& strName[In Out MarshalAs=19]; String& strPublicId[In Out MarshalAs=19]; String& strSystemId[In Out MarshalAs=19]; String& strNotationName[In Out MarshalAs=19] | 1336 | Y |

#### 63 IVBSAXEntityResolver
- GUID: `{0C05D096-F45B-4ACA-AD1A-AA0BC25518DC}`

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| resolveEntity | Object | String& strPublicId[In Out MarshalAs=19]; String& strSystemId[In Out MarshalAs=19] | 1319 | Y |

#### 64 IVBSAXErrorHandler
- GUID: `{D963D3FE-173C-4862-9095-B92F66995F52}`

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| error | Void | MSXML3.IVBSAXLocator oLocator[In MarshalAs=28]; String& strErrorMessage[In Out MarshalAs=19]; Int32 nErrorCode[In] | 1339 | Y |
| fatalError | Void | MSXML3.IVBSAXLocator oLocator[In MarshalAs=28]; String& strErrorMessage[In Out MarshalAs=19]; Int32 nErrorCode[In] | 1340 | Y |
| ignorableWarning | Void | MSXML3.IVBSAXLocator oLocator[In MarshalAs=28]; String& strErrorMessage[In Out MarshalAs=19]; Int32 nErrorCode[In] | 1341 | Y |

#### 65 IVBSAXLexicalHandler
- GUID: `{032AAC35-8C0E-4D9D-979F-E3B702935576}`

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| startDTD | Void | String& strName[In Out MarshalAs=19]; String& strPublicId[In Out MarshalAs=19]; String& strSystemId[In Out MarshalAs=19] | 1358 | Y |
| endDTD | Void |  | 1359 | Y |
| startEntity | Void | String& strName[In Out MarshalAs=19] | 1360 | Y |
| endEntity | Void | String& strName[In Out MarshalAs=19] | 1361 | Y |
| startCDATA | Void |  | 1362 | Y |
| endCDATA | Void |  | 1363 | Y |
| comment | Void | String& strChars[In Out MarshalAs=19] | 1364 | Y |

#### 66 IVBSAXLocator
- GUID: `{796E7AC5-5AA2-4EFF-ACAD-3FAAF01A3288}`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| columnNumber | Int32 | R | 1313 |  | Y |
| lineNumber | Int32 | R | 1314 |  | Y |
| publicId | String | R | 1315 |  | Y |
| systemId | String | R | 1316 |  | Y |

#### 67 IVBSAXXMLFilter
- GUID: `{1299EB1B-5B88-433E-82DE-82CA75AD4E04}`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| parent | MSXML3.IVBSAXXMLReader | RW | 1309 |  | Y |

#### 68 IVBSAXXMLReader
- GUID: `{8C033CAA-6CD6-4F73-B728-4531AF74945F}`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| entityResolver | MSXML3.IVBSAXEntityResolver | RW | 1286 |  | Y |
| contentHandler | MSXML3.IVBSAXContentHandler | RW | 1287 |  | Y |
| dtdHandler | MSXML3.IVBSAXDTDHandler | RW | 1288 |  | Y |
| errorHandler | MSXML3.IVBSAXErrorHandler | RW | 1289 |  | Y |
| baseURL | String | RW | 1290 |  | Y |
| secureBaseURL | String | RW | 1291 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| getFeature | Boolean | String strName[In MarshalAs=19] | 1282 | Y |
| putFeature | Void | String strName[In MarshalAs=19]; Boolean fValue[In] | 1283 | Y |
| getProperty | Object | String strName[In MarshalAs=19] | 1284 | Y |
| putProperty | Void | String strName[In MarshalAs=19]; Object varValue[In MarshalAs=27] | 1285 | Y |
| parse | Void | Object varInput[In MarshalAs=27] | 1292 | Y |
| parseURL | Void | String strURL[In MarshalAs=19] | 1293 | Y |

#### 69 SAXAttributes
- GUID: `{F10D27CC-3EC0-415C-8ED8-77AB1C5E7262}`
- 直接父接口: `IMXAttributes`

#### 70 SAXAttributes30
- GUID: `{F10D27CC-3EC0-415C-8ED8-77AB1C5E7262}`
- 直接父接口: `IMXAttributes`

#### 71 SAXXMLReader
- GUID: `{8C033CAA-6CD6-4F73-B728-4531AF74945F}`
- 直接父接口: `IVBSAXXMLReader`

#### 72 SAXXMLReader30
- GUID: `{8C033CAA-6CD6-4F73-B728-4531AF74945F}`
- 直接父接口: `IVBSAXXMLReader`


### 2.6 Writer (MX*)
#### 73 IMXAttributes
- GUID: `{F10D27CC-3EC0-415C-8ED8-77AB1C5E7262}`

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| addAttribute | Void | String strURI[In MarshalAs=19]; String strLocalName[In MarshalAs=19]; String strQName[In MarshalAs=19]; String strType[In MarshalAs=19]; String strValue[In MarshalAs=19] | 1373 | Y |
| addAttributeFromIndex | Void | Object varAtts[In MarshalAs=27]; Int32 nIndex[In] | 1383 | Y |
| clear | Void |  | 1374 | Y |
| removeAttribute | Void | Int32 nIndex[In] | 1375 | Y |
| setAttribute | Void | Int32 nIndex[In]; String strURI[In MarshalAs=19]; String strLocalName[In MarshalAs=19]; String strQName[In MarshalAs=19]; String strType[In MarshalAs=19]; String strValue[In MarshalAs=19] | 1376 | Y |
| setAttributes | Void | Object varAtts[In MarshalAs=27] | 1377 | Y |
| setLocalName | Void | Int32 nIndex[In]; String strLocalName[In MarshalAs=19] | 1378 | Y |
| setQName | Void | Int32 nIndex[In]; String strQName[In MarshalAs=19] | 1379 | Y |
| setType | Void | Int32 nIndex[In]; String strType[In MarshalAs=19] | 1380 | Y |
| setURI | Void | Int32 nIndex[In]; String strURI[In MarshalAs=19] | 1381 | Y |
| setValue | Void | Int32 nIndex[In]; String strValue[In MarshalAs=19] | 1382 | Y |

#### 74 IMXNamespaceManager
- GUID: `{C90352F6-643C-4FBC-BB23-E996EB2D51FD}`

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| putAllowOverride | Void | Boolean fOverride[In] |  | Y |
| getAllowOverride | Boolean |  |  | Y |
| reset | Void |  |  | Y |
| pushContext | Void |  |  | Y |
| pushNodeContext | Void | MSXML3.IXMLDOMNode contextNode[In MarshalAs=28]; Boolean fDeep[In] |  | Y |
| popContext | Void |  |  | Y |
| declarePrefix | Void | String prefix[In MarshalAs=21]; String namespaceURI[In MarshalAs=21] |  | Y |
| getDeclaredPrefix | Void | Int32 nIndex[In]; UInt16& pwchPrefix[In Out]; Int32& pcchPrefix[In Out] |  | Y |
| getPrefix | Void | String pwszNamespaceURI[In MarshalAs=21]; Int32 nIndex[In]; UInt16& pwchPrefix[In Out]; Int32& pcchPrefix[In Out] |  | Y |
| getURI | Void | String pwchPrefix[In MarshalAs=21]; MSXML3.IXMLDOMNode pContextNode[In MarshalAs=28]; UInt16& pwchUri[In Out]; Int32& pcchUri[In Out] |  | Y |

#### 75 IMXNamespacePrefixes
- GUID: `{C90352F4-643C-4FBC-BB23-E996EB2D51FD}`
- 直接父接口: `IEnumerable`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| item | String | R | 0 | Int32 index[In] | Y |
| length | Int32 | R | 1416 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| GetEnumerator | Collections.IEnumerator |  | -4 | Y |

#### 76 IMXReaderControl
- GUID: `{808F4E35-8D5A-4FBE-8466-33A41279ED30}`

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| abort | Void |  | 1398 | Y |
| resume | Void |  | 1399 | Y |
| suspend | Void |  | 1400 | Y |

#### 77 IMXSchemaDeclHandler
- GUID: `{FA4BB38C-FAF9-4CCA-9302-D1DD0FE520DB}`

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| schemaElementDecl | Void | MSXML3.ISchemaElement oSchemaElement[In MarshalAs=28] | 1403 | Y |

#### 78 IMXWriter
- GUID: `{4D7FF4BA-1565-4EA8-94E1-6E724A46F98D}`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| output | Object | RW | 1385 |  | Y |
| encoding | String | RW | 1387 |  | Y |
| byteOrderMark | Boolean | RW | 1388 |  | Y |
| indent | Boolean | RW | 1389 |  | Y |
| standalone | Boolean | RW | 1390 |  | Y |
| omitXMLDeclaration | Boolean | RW | 1391 |  | Y |
| version | String | RW | 1392 |  | Y |
| disableOutputEscaping | Boolean | RW | 1393 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| flush | Void |  | 1394 | Y |

#### 79 IMXXMLFilter
- GUID: `{C90352F7-643C-4FBC-BB23-E996EB2D51FD}`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| entityResolver | Object | RW | 1421 |  | Y |
| contentHandler | Object | RW | 1419 |  | Y |
| dtdHandler | Object | RW | 1420 |  | Y |
| errorHandler | Object | RW | 1422 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| getFeature | Boolean | String strName[In MarshalAs=19] | 1423 | Y |
| putFeature | Void | String strName[In MarshalAs=19]; Boolean fValue[In] | 1425 | Y |
| getProperty | Object | String strName[In MarshalAs=19] | 1424 | Y |
| putProperty | Void | String strName[In MarshalAs=19]; Object varValue[In MarshalAs=27] | 1426 | Y |

#### 80 IVBMXNamespaceManager
- GUID: `{C90352F5-643C-4FBC-BB23-E996EB2D51FD}`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| allowOverride | Boolean | RW | 1406 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| reset | Void |  | 1407 | Y |
| pushContext | Void |  | 1408 | Y |
| pushNodeContext | Void | MSXML3.IXMLDOMNode contextNode[In MarshalAs=28]; Boolean fDeep[In Optional Default=True] | 1409 | Y |
| popContext | Void |  | 1410 | Y |
| declarePrefix | Void | String prefix[In MarshalAs=19]; String namespaceURI[In MarshalAs=19] | 1411 | Y |
| getDeclaredPrefixes | MSXML3.IMXNamespacePrefixes |  | 1412 | Y |
| getPrefixes | MSXML3.IMXNamespacePrefixes | String namespaceURI[In MarshalAs=19] | 1413 | Y |
| getURI | Object | String prefix[In MarshalAs=19] | 1414 | Y |
| getURIFromNode | Object | String strPrefix[In MarshalAs=19]; MSXML3.IXMLDOMNode contextNode[In MarshalAs=28] | 1415 | Y |

#### 81 MXHTMLWriter
- GUID: `{4D7FF4BA-1565-4EA8-94E1-6E724A46F98D}`
- 直接父接口: `IMXWriter`

#### 82 MXHTMLWriter30
- GUID: `{4D7FF4BA-1565-4EA8-94E1-6E724A46F98D}`
- 直接父接口: `IMXWriter`

#### 83 MXNamespaceManager
- GUID: `{C90352F5-643C-4FBC-BB23-E996EB2D51FD}`
- 直接父接口: `IVBMXNamespaceManager`

#### 84 MXXMLWriter
- GUID: `{4D7FF4BA-1565-4EA8-94E1-6E724A46F98D}`
- 直接父接口: `IMXWriter`

#### 85 MXXMLWriter30
- GUID: `{4D7FF4BA-1565-4EA8-94E1-6E724A46F98D}`
- 直接父接口: `IMXWriter`


### 2.7 DSO
#### 86 DSOControl
- GUID: `{310AFA62-0575-11D2-9CA9-0060B0EC3D39}`
- 直接父接口: `IDSOControl`

#### 87 DSOControl26
- GUID: `{310AFA62-0575-11D2-9CA9-0060B0EC3D39}`
- 直接父接口: `IDSOControl`

#### 88 DSOControl30
- GUID: `{310AFA62-0575-11D2-9CA9-0060B0EC3D39}`
- 直接父接口: `IDSOControl`

#### 89 IDSOControl
- GUID: `{310AFA62-0575-11D2-9CA9-0060B0EC3D39}`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| XMLDocument | MSXML3.IXMLDOMDocument | RW | 65537 |  | Y |
| JavaDSOCompatible | Int32 | RW | 65538 |  | Y |
| readyState | Int32 | R | -525 |  | Y |


### 2.8 XML Data Binding SOM + Schema object model
#### 90 ISchema
- GUID: `{50EA08B4-DD1B-4664-9A50-C2F40F4BD79A}`
- 直接父接口: `ISchemaItem`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| name | String | R | 1457 |  | Y |
| namespaceURI | String | R | 1459 |  | Y |
| schema | MSXML3.ISchema | R | 1467 |  | Y |
| id | String | R | 1440 |  | Y |
| itemType | MSXML3.SOMITEMTYPE | R | 1446 |  | Y |
| unhandledAttributes | MSXML3.IVBSAXAttributes | R | 1478 |  | Y |
| targetNamespace | String | R | 1474 |  | Y |
| version | String | R | 1481 |  | Y |
| types | MSXML3.ISchemaItemCollection | R | 1477 |  | Y |
| elements | MSXML3.ISchemaItemCollection | R | 1434 |  | Y |
| attributes | MSXML3.ISchemaItemCollection | R | 1427 |  | Y |
| attributeGroups | MSXML3.ISchemaItemCollection | R | 1426 |  | Y |
| modelGroups | MSXML3.ISchemaItemCollection | R | 1456 |  | Y |
| notations | MSXML3.ISchemaItemCollection | R | 1460 |  | Y |
| schemaLocations | MSXML3.ISchemaStringCollection | R | 1468 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| writeAnnotation | Boolean | Object annotationSink[In MarshalAs=25] | 1483 | Y |

#### 91 ISchemaAny
- GUID: `{50EA08BC-DD1B-4664-9A50-C2F40F4BD79A}`
- 直接父接口: `ISchemaParticle`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| name | String | R | 1457 |  | Y |
| namespaceURI | String | R | 1459 |  | Y |
| schema | MSXML3.ISchema | R | 1467 |  | Y |
| id | String | R | 1440 |  | Y |
| itemType | MSXML3.SOMITEMTYPE | R | 1446 |  | Y |
| unhandledAttributes | MSXML3.IVBSAXAttributes | R | 1478 |  | Y |
| minOccurs | Object | R | 1455 |  | Y |
| maxOccurs | Object | R | 1451 |  | Y |
| namespaces | MSXML3.ISchemaStringCollection | R | 1458 |  | Y |
| processContents | MSXML3.SCHEMAPROCESSCONTENTS | R | 1463 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| writeAnnotation | Boolean | Object annotationSink[In MarshalAs=25] | 1483 | Y |

#### 92 ISchemaAttribute
- GUID: `{50EA08B6-DD1B-4664-9A50-C2F40F4BD79A}`
- 直接父接口: `ISchemaItem`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| name | String | R | 1457 |  | Y |
| namespaceURI | String | R | 1459 |  | Y |
| schema | MSXML3.ISchema | R | 1467 |  | Y |
| id | String | R | 1440 |  | Y |
| itemType | MSXML3.SOMITEMTYPE | R | 1446 |  | Y |
| unhandledAttributes | MSXML3.IVBSAXAttributes | R | 1478 |  | Y |
| type | MSXML3.ISchemaType | R | 1476 |  | Y |
| scope | MSXML3.ISchemaComplexType | R | 1469 |  | Y |
| defaultValue | String | R | 1431 |  | Y |
| fixedValue | String | R | 1438 |  | Y |
| use | MSXML3.SCHEMAUSE | R | 1479 |  | Y |
| isReference | Boolean | R | 1444 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| writeAnnotation | Boolean | Object annotationSink[In MarshalAs=25] | 1483 | Y |

#### 93 ISchemaAttributeGroup
- GUID: `{50EA08BA-DD1B-4664-9A50-C2F40F4BD79A}`
- 直接父接口: `ISchemaItem`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| name | String | R | 1457 |  | Y |
| namespaceURI | String | R | 1459 |  | Y |
| schema | MSXML3.ISchema | R | 1467 |  | Y |
| id | String | R | 1440 |  | Y |
| itemType | MSXML3.SOMITEMTYPE | R | 1446 |  | Y |
| unhandledAttributes | MSXML3.IVBSAXAttributes | R | 1478 |  | Y |
| anyAttribute | MSXML3.ISchemaAny | R | 1425 |  | Y |
| attributes | MSXML3.ISchemaItemCollection | R | 1427 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| writeAnnotation | Boolean | Object annotationSink[In MarshalAs=25] | 1483 | Y |

#### 94 ISchemaComplexType
- GUID: `{50EA08B9-DD1B-4664-9A50-C2F40F4BD79A}`
- 直接父接口: `ISchemaType`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| name | String | R | 1457 |  | Y |
| namespaceURI | String | R | 1459 |  | Y |
| schema | MSXML3.ISchema | R | 1467 |  | Y |
| id | String | R | 1440 |  | Y |
| itemType | MSXML3.SOMITEMTYPE | R | 1446 |  | Y |
| unhandledAttributes | MSXML3.IVBSAXAttributes | R | 1478 |  | Y |
| baseTypes | MSXML3.ISchemaItemCollection | R | 1428 |  | Y |
| final | MSXML3.SCHEMADERIVATIONMETHOD | R | 1437 |  | Y |
| variety | MSXML3.SCHEMATYPEVARIETY | R | 1480 |  | Y |
| derivedBy | MSXML3.SCHEMADERIVATIONMETHOD | R | 1432 |  | Y |
| minExclusive | String | R | 1452 |  | Y |
| minInclusive | String | R | 1453 |  | Y |
| maxExclusive | String | R | 1448 |  | Y |
| maxInclusive | String | R | 1449 |  | Y |
| totalDigits | Object | R | 1475 |  | Y |
| fractionDigits | Object | R | 1439 |  | Y |
| length | Object | R | 1447 |  | Y |
| minLength | Object | R | 1454 |  | Y |
| maxLength | Object | R | 1450 |  | Y |
| enumeration | MSXML3.ISchemaStringCollection | R | 1435 |  | Y |
| whitespace | MSXML3.SCHEMAWHITESPACE | R | 1482 |  | Y |
| patterns | MSXML3.ISchemaStringCollection | R | 1462 |  | Y |
| isAbstract | Boolean | R | 1442 |  | Y |
| anyAttribute | MSXML3.ISchemaAny | R | 1425 |  | Y |
| attributes | MSXML3.ISchemaItemCollection | R | 1427 |  | Y |
| contentType | MSXML3.SCHEMACONTENTTYPE | R | 1430 |  | Y |
| contentModel | MSXML3.ISchemaModelGroup | R | 1429 |  | Y |
| prohibitedSubstitutions | MSXML3.SCHEMADERIVATIONMETHOD | R | 1464 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| writeAnnotation | Boolean | Object annotationSink[In MarshalAs=25] | 1483 | Y |
| isValid | Boolean | String data[In MarshalAs=19] | 1445 | Y |

#### 95 ISchemaElement
- GUID: `{50EA08B7-DD1B-4664-9A50-C2F40F4BD79A}`
- 直接父接口: `ISchemaParticle`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| name | String | R | 1457 |  | Y |
| namespaceURI | String | R | 1459 |  | Y |
| schema | MSXML3.ISchema | R | 1467 |  | Y |
| id | String | R | 1440 |  | Y |
| itemType | MSXML3.SOMITEMTYPE | R | 1446 |  | Y |
| unhandledAttributes | MSXML3.IVBSAXAttributes | R | 1478 |  | Y |
| minOccurs | Object | R | 1455 |  | Y |
| maxOccurs | Object | R | 1451 |  | Y |
| type | MSXML3.ISchemaType | R | 1476 |  | Y |
| scope | MSXML3.ISchemaComplexType | R | 1469 |  | Y |
| defaultValue | String | R | 1431 |  | Y |
| fixedValue | String | R | 1438 |  | Y |
| isNillable | Boolean | R | 1443 |  | Y |
| identityConstraints | MSXML3.ISchemaItemCollection | R | 1441 |  | Y |
| substitutionGroup | MSXML3.ISchemaElement | R | 1471 |  | Y |
| substitutionGroupExclusions | MSXML3.SCHEMADERIVATIONMETHOD | R | 1472 |  | Y |
| disallowedSubstitutions | MSXML3.SCHEMADERIVATIONMETHOD | R | 1433 |  | Y |
| isAbstract | Boolean | R | 1442 |  | Y |
| isReference | Boolean | R | 1444 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| writeAnnotation | Boolean | Object annotationSink[In MarshalAs=25] | 1483 | Y |

#### 96 ISchemaIdentityConstraint
- GUID: `{50EA08BD-DD1B-4664-9A50-C2F40F4BD79A}`
- 直接父接口: `ISchemaItem`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| name | String | R | 1457 |  | Y |
| namespaceURI | String | R | 1459 |  | Y |
| schema | MSXML3.ISchema | R | 1467 |  | Y |
| id | String | R | 1440 |  | Y |
| itemType | MSXML3.SOMITEMTYPE | R | 1446 |  | Y |
| unhandledAttributes | MSXML3.IVBSAXAttributes | R | 1478 |  | Y |
| selector | String | R | 1470 |  | Y |
| fields | MSXML3.ISchemaStringCollection | R | 1436 |  | Y |
| referencedKey | MSXML3.ISchemaIdentityConstraint | R | 1466 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| writeAnnotation | Boolean | Object annotationSink[In MarshalAs=25] | 1483 | Y |

#### 97 ISchemaItem
- GUID: `{50EA08B3-DD1B-4664-9A50-C2F40F4BD79A}`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| name | String | R | 1457 |  | Y |
| namespaceURI | String | R | 1459 |  | Y |
| schema | MSXML3.ISchema | R | 1467 |  | Y |
| id | String | R | 1440 |  | Y |
| itemType | MSXML3.SOMITEMTYPE | R | 1446 |  | Y |
| unhandledAttributes | MSXML3.IVBSAXAttributes | R | 1478 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| writeAnnotation | Boolean | Object annotationSink[In MarshalAs=25] | 1483 | Y |

#### 98 ISchemaItemCollection
- GUID: `{50EA08B2-DD1B-4664-9A50-C2F40F4BD79A}`
- 直接父接口: `IEnumerable`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| item | MSXML3.ISchemaItem | R | 0 | Int32 index[In] | Y |
| length | Int32 | R | 1447 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| itemByName | MSXML3.ISchemaItem | String name[In MarshalAs=19] | 1423 | Y |
| itemByQName | MSXML3.ISchemaItem | String name[In MarshalAs=19]; String namespaceURI[In MarshalAs=19] | 1424 | Y |
| GetEnumerator | Collections.IEnumerator |  | -4 | Y |

#### 99 ISchemaModelGroup
- GUID: `{50EA08BB-DD1B-4664-9A50-C2F40F4BD79A}`
- 直接父接口: `ISchemaParticle`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| name | String | R | 1457 |  | Y |
| namespaceURI | String | R | 1459 |  | Y |
| schema | MSXML3.ISchema | R | 1467 |  | Y |
| id | String | R | 1440 |  | Y |
| itemType | MSXML3.SOMITEMTYPE | R | 1446 |  | Y |
| unhandledAttributes | MSXML3.IVBSAXAttributes | R | 1478 |  | Y |
| minOccurs | Object | R | 1455 |  | Y |
| maxOccurs | Object | R | 1451 |  | Y |
| particles | MSXML3.ISchemaItemCollection | R | 1461 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| writeAnnotation | Boolean | Object annotationSink[In MarshalAs=25] | 1483 | Y |

#### 100 ISchemaNotation
- GUID: `{50EA08BE-DD1B-4664-9A50-C2F40F4BD79A}`
- 直接父接口: `ISchemaItem`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| name | String | R | 1457 |  | Y |
| namespaceURI | String | R | 1459 |  | Y |
| schema | MSXML3.ISchema | R | 1467 |  | Y |
| id | String | R | 1440 |  | Y |
| itemType | MSXML3.SOMITEMTYPE | R | 1446 |  | Y |
| unhandledAttributes | MSXML3.IVBSAXAttributes | R | 1478 |  | Y |
| systemIdentifier | String | R | 1473 |  | Y |
| publicIdentifier | String | R | 1465 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| writeAnnotation | Boolean | Object annotationSink[In MarshalAs=25] | 1483 | Y |

#### 101 ISchemaParticle
- GUID: `{50EA08B5-DD1B-4664-9A50-C2F40F4BD79A}`
- 直接父接口: `ISchemaItem`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| name | String | R | 1457 |  | Y |
| namespaceURI | String | R | 1459 |  | Y |
| schema | MSXML3.ISchema | R | 1467 |  | Y |
| id | String | R | 1440 |  | Y |
| itemType | MSXML3.SOMITEMTYPE | R | 1446 |  | Y |
| unhandledAttributes | MSXML3.IVBSAXAttributes | R | 1478 |  | Y |
| minOccurs | Object | R | 1455 |  | Y |
| maxOccurs | Object | R | 1451 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| writeAnnotation | Boolean | Object annotationSink[In MarshalAs=25] | 1483 | Y |

#### 102 ISchemaStringCollection
- GUID: `{50EA08B1-DD1B-4664-9A50-C2F40F4BD79A}`
- 直接父接口: `IEnumerable`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| item | String | R | 0 | Int32 index[In] | Y |
| length | Int32 | R | 1447 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| GetEnumerator | Collections.IEnumerator |  | -4 | Y |

#### 103 ISchemaType
- GUID: `{50EA08B8-DD1B-4664-9A50-C2F40F4BD79A}`
- 直接父接口: `ISchemaItem`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| name | String | R | 1457 |  | Y |
| namespaceURI | String | R | 1459 |  | Y |
| schema | MSXML3.ISchema | R | 1467 |  | Y |
| id | String | R | 1440 |  | Y |
| itemType | MSXML3.SOMITEMTYPE | R | 1446 |  | Y |
| unhandledAttributes | MSXML3.IVBSAXAttributes | R | 1478 |  | Y |
| baseTypes | MSXML3.ISchemaItemCollection | R | 1428 |  | Y |
| final | MSXML3.SCHEMADERIVATIONMETHOD | R | 1437 |  | Y |
| variety | MSXML3.SCHEMATYPEVARIETY | R | 1480 |  | Y |
| derivedBy | MSXML3.SCHEMADERIVATIONMETHOD | R | 1432 |  | Y |
| minExclusive | String | R | 1452 |  | Y |
| minInclusive | String | R | 1453 |  | Y |
| maxExclusive | String | R | 1448 |  | Y |
| maxInclusive | String | R | 1449 |  | Y |
| totalDigits | Object | R | 1475 |  | Y |
| fractionDigits | Object | R | 1439 |  | Y |
| length | Object | R | 1447 |  | Y |
| minLength | Object | R | 1454 |  | Y |
| maxLength | Object | R | 1450 |  | Y |
| enumeration | MSXML3.ISchemaStringCollection | R | 1435 |  | Y |
| whitespace | MSXML3.SCHEMAWHITESPACE | R | 1482 |  | Y |
| patterns | MSXML3.ISchemaStringCollection | R | 1462 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| writeAnnotation | Boolean | Object annotationSink[In MarshalAs=25] | 1483 | Y |
| isValid | Boolean | String data[In MarshalAs=19] | 1445 | Y |

#### 104 IXMLAttribute
- GUID: `{D4D4A0FC-3B73-11D1-B2B4-00C04FB92596}`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| name | String | R | 65937 |  | Y |
| value | String | R | 65938 |  | Y |

#### 105 IXMLDocument
- GUID: `{F52E2B61-18A1-11D1-B105-00805F49916B}`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| root | MSXML3.IXMLElement | R | 65637 |  | Y |
| fileSize | String | R | 65638 |  | Y |
| fileModifiedDate | String | R | 65639 |  | Y |
| fileUpdatedDate | String | R | 65640 |  | Y |
| url | String | RW | 65641 |  | Y |
| mimeType | String | R | 65642 |  | Y |
| readyState | Int32 | R | 65643 |  | Y |
| charset | String | RW | 65645 |  | Y |
| version | String | R | 65646 |  | Y |
| doctype | String | R | 65647 |  | Y |
| dtdURL | String | R | 65648 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| createElement | MSXML3.IXMLElement | Object vType[In MarshalAs=27]; Object var1[In MarshalAs=27] | 65644 | Y |

#### 106 IXMLDocument2
- GUID: `{2B8DE2FE-8D2D-11D1-B2FC-00C04FD915A9}`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| root | MSXML3.IXMLElement2 | R | 65637 |  | Y |
| fileSize | String | R | 65638 |  | Y |
| fileModifiedDate | String | R | 65639 |  | Y |
| fileUpdatedDate | String | R | 65640 |  | Y |
| url | String | RW | 65641 |  | Y |
| mimeType | String | R | 65642 |  | Y |
| readyState | Int32 | R | 65643 |  | Y |
| charset | String | RW | 65645 |  | Y |
| version | String | R | 65646 |  | Y |
| doctype | String | R | 65647 |  | Y |
| dtdURL | String | R | 65648 |  | Y |
| async | Boolean | RW | 65649 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| createElement | MSXML3.IXMLElement2 | Object vType[In MarshalAs=27]; Object var1[In MarshalAs=27] |  | Y |

#### 107 IXMLElement
- GUID: `{3F7F31AC-E15F-11D0-9C25-00C04FC99C8E}`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| tagName | String | RW | 65737 |  | Y |
| parent | MSXML3.IXMLElement | R | 65738 |  | Y |
| children | MSXML3.IXMLElementCollection | R | 65742 |  | Y |
| type | Int32 | R | 65743 |  | Y |
| text | String | RW | 65744 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| setAttribute | Void | String strPropertyName[In MarshalAs=19]; Object PropertyValue[In MarshalAs=27] | 65739 | Y |
| getAttribute | Object | String strPropertyName[In MarshalAs=19] | 65740 | Y |
| removeAttribute | Void | String strPropertyName[In MarshalAs=19] | 65741 | Y |
| addChild | Void | MSXML3.IXMLElement pChildElem[In MarshalAs=28]; Int32 lIndex[]; Int32 lReserved[] | 65745 | Y |
| removeChild | Void | MSXML3.IXMLElement pChildElem[In MarshalAs=28] | 65746 | Y |

#### 108 IXMLElement2
- GUID: `{2B8DE2FF-8D2D-11D1-B2FC-00C04FD915A9}`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| tagName | String | RW | 65737 |  | Y |
| parent | MSXML3.IXMLElement2 | R | 65738 |  | Y |
| children | MSXML3.IXMLElementCollection | R | 65742 |  | Y |
| type | Int32 | R | 65743 |  | Y |
| text | String | RW | 65744 |  | Y |
| attributes | MSXML3.IXMLElementCollection | R | 65747 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| setAttribute | Void | String strPropertyName[In MarshalAs=19]; Object PropertyValue[In MarshalAs=27] | 65739 | Y |
| getAttribute | Object | String strPropertyName[In MarshalAs=19] | 65740 | Y |
| removeAttribute | Void | String strPropertyName[In MarshalAs=19] | 65741 | Y |
| addChild | Void | MSXML3.IXMLElement2 pChildElem[In MarshalAs=28]; Int32 lIndex[]; Int32 lReserved[] | 65745 | Y |
| removeChild | Void | MSXML3.IXMLElement2 pChildElem[In MarshalAs=28] | 65746 | Y |

#### 109 IXMLElementCollection
- GUID: `{65725580-9B5D-11D0-9BFE-00C04FC99C8E}`
- 直接父接口: `IEnumerable`

| 属性 | 类型 | 访问 | DID | 索引参数 | C3(b963) |
|---|---|---|---|---|---|
| length | Int32 | RW | 65537 |  | Y |

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| GetEnumerator | Collections.IEnumerator |  | -4 | Y |
| item | Object | Object var1[In MarshalAs=27]; Object var2[In MarshalAs=27] | 65539 | Y |

#### 110 XMLDocument
- GUID: `{2B8DE2FE-8D2D-11D1-B2FC-00C04FD915A9}`
- 直接父接口: `IXMLDocument2`


### 2.9 Events and misc
#### 111 IXMLError
- GUID: `{948C5AD3-C58D-11D0-9C0B-00C04FC99C8E}`

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| GetErrorInfo | Void | MSXML3._xml_error& pErrorReturn[] |  | Y |

#### 112 XMLDOMDocumentEvents
- GUID: `{3EFAA427-272F-11D2-836F-0000F87A7782}`

| 方法 | 返回 | 参数 | DID | C3(b963) |
|---|---|---|---|---|
| ondataavailable | Void |  | 198 | Y |
| onreadystatechange | Void |  | -609 | Y |

#### 113 XMLDOMDocumentEvents_Event
- 事件 (互操作产物): ondataavailable, onreadystatechange


## 3. 枚举 (全量, 24)

### 3.1 _SCHEMACONTENTTYPE (4 值)
| 属性 | 10 | 16 |
|---|---|---|
| SCHEMACONTENTTYPE_EMPTY | 0 | 0x0 |
| SCHEMACONTENTTYPE_TEXTONLY | 1 | 0x1 |
| SCHEMACONTENTTYPE_ELEMENTONLY | 2 | 0x2 |
| SCHEMACONTENTTYPE_MIXED | 3 | 0x3 |

### 3.2 _SCHEMADERIVATIONMETHOD (8 值)
| 属性 | 10 | 16 |
|---|---|---|
| SCHEMADERIVATIONMETHOD_EMPTY | 0 | 0x0 |
| SCHEMADERIVATIONMETHOD_SUBSTITUTION | 1 | 0x1 |
| SCHEMADERIVATIONMETHOD_EXTENSION | 2 | 0x2 |
| SCHEMADERIVATIONMETHOD_RESTRICTION | 4 | 0x4 |
| SCHEMADERIVATIONMETHOD_LIST | 8 | 0x8 |
| SCHEMADERIVATIONMETHOD_UNION | 16 | 0x10 |
| SCHEMADERIVATIONMETHOD_ALL | 255 | 0xFF |
| SCHEMADERIVATIONMETHOD_NONE | 256 | 0x100 |

### 3.3 _SCHEMAPROCESSCONTENTS (4 值)
| 属性 | 10 | 16 |
|---|---|---|
| SCHEMAPROCESSCONTENTS_NONE | 0 | 0x0 |
| SCHEMAPROCESSCONTENTS_SKIP | 1 | 0x1 |
| SCHEMAPROCESSCONTENTS_LAX | 2 | 0x2 |
| SCHEMAPROCESSCONTENTS_STRICT | 3 | 0x3 |

### 3.4 _SCHEMATYPEVARIETY (4 值)
| 属性 | 10 | 16 |
|---|---|---|
| SCHEMATYPEVARIETY_NONE | -1 | 0xFFFFFFFFFFFFFFFF |
| SCHEMATYPEVARIETY_ATOMIC | 0 | 0x0 |
| SCHEMATYPEVARIETY_LIST | 1 | 0x1 |
| SCHEMATYPEVARIETY_UNION | 2 | 0x2 |

### 3.5 _SCHEMAUSE (3 值)
| 属性 | 10 | 16 |
|---|---|---|
| SCHEMAUSE_OPTIONAL | 0 | 0x0 |
| SCHEMAUSE_PROHIBITED | 1 | 0x1 |
| SCHEMAUSE_REQUIRED | 2 | 0x2 |

### 3.6 _SCHEMAWHITESPACE (4 值)
| 属性 | 10 | 16 |
|---|---|---|
| SCHEMAWHITESPACE_NONE | -1 | 0xFFFFFFFFFFFFFFFF |
| SCHEMAWHITESPACE_PRESERVE | 0 | 0x0 |
| SCHEMAWHITESPACE_REPLACE | 1 | 0x1 |
| SCHEMAWHITESPACE_COLLAPSE | 2 | 0x2 |

### 3.7 _SERVERXMLHTTP_OPTION (5 值)
| 属性 | 10 | 16 |
|---|---|---|
| SXH_OPTION_URL | -1 | 0xFFFFFFFFFFFFFFFF |
| SXH_OPTION_URL_CODEPAGE | 0 | 0x0 |
| SXH_OPTION_ESCAPE_PERCENT_IN_URL | 1 | 0x1 |
| SXH_OPTION_IGNORE_SERVER_SSL_CERT_ERROR_FLAGS | 2 | 0x2 |
| SXH_OPTION_SELECT_CLIENT_SSL_CERT | 3 | 0x3 |

### 3.8 _SOMITEMTYPE (73 值)
| 属性 | 10 | 16 |
|---|---|---|
| SOMITEM_SCHEMA | 4096 | 0x1000 |
| SOMITEM_ATTRIBUTE | 4097 | 0x1001 |
| SOMITEM_ATTRIBUTEGROUP | 4098 | 0x1002 |
| SOMITEM_NOTATION | 4099 | 0x1003 |
| SOMITEM_ANNOTATION | 4100 | 0x1004 |
| SOMITEM_IDENTITYCONSTRAINT | 4352 | 0x1100 |
| SOMITEM_KEY | 4353 | 0x1101 |
| SOMITEM_KEYREF | 4354 | 0x1102 |
| SOMITEM_UNIQUE | 4355 | 0x1103 |
| SOMITEM_ANYTYPE | 8192 | 0x2000 |
| SOMITEM_DATATYPE | 8448 | 0x2100 |
| SOMITEM_DATATYPE_ANYTYPE | 8449 | 0x2101 |
| SOMITEM_DATATYPE_ANYURI | 8450 | 0x2102 |
| SOMITEM_DATATYPE_BASE64BINARY | 8451 | 0x2103 |
| SOMITEM_DATATYPE_BOOLEAN | 8452 | 0x2104 |
| SOMITEM_DATATYPE_BYTE | 8453 | 0x2105 |
| SOMITEM_DATATYPE_DATE | 8454 | 0x2106 |
| SOMITEM_DATATYPE_DATETIME | 8455 | 0x2107 |
| SOMITEM_DATATYPE_DAY | 8456 | 0x2108 |
| SOMITEM_DATATYPE_DECIMAL | 8457 | 0x2109 |
| SOMITEM_DATATYPE_DOUBLE | 8458 | 0x210A |
| SOMITEM_DATATYPE_DURATION | 8459 | 0x210B |
| SOMITEM_DATATYPE_ENTITIES | 8460 | 0x210C |
| SOMITEM_DATATYPE_ENTITY | 8461 | 0x210D |
| SOMITEM_DATATYPE_FLOAT | 8462 | 0x210E |
| SOMITEM_DATATYPE_HEXBINARY | 8463 | 0x210F |
| SOMITEM_DATATYPE_ID | 8464 | 0x2110 |
| SOMITEM_DATATYPE_IDREF | 8465 | 0x2111 |
| SOMITEM_DATATYPE_IDREFS | 8466 | 0x2112 |
| SOMITEM_DATATYPE_INT | 8467 | 0x2113 |
| SOMITEM_DATATYPE_INTEGER | 8468 | 0x2114 |
| SOMITEM_DATATYPE_LANGUAGE | 8469 | 0x2115 |
| SOMITEM_DATATYPE_LONG | 8470 | 0x2116 |
| SOMITEM_DATATYPE_MONTH | 8471 | 0x2117 |
| SOMITEM_DATATYPE_MONTHDAY | 8472 | 0x2118 |
| SOMITEM_DATATYPE_NAME | 8473 | 0x2119 |
| SOMITEM_DATATYPE_NCNAME | 8474 | 0x211A |
| SOMITEM_DATATYPE_NEGATIVEINTEGER | 8475 | 0x211B |
| SOMITEM_DATATYPE_NMTOKEN | 8476 | 0x211C |
| SOMITEM_DATATYPE_NMTOKENS | 8477 | 0x211D |
| SOMITEM_DATATYPE_NONNEGATIVEINTEGER | 8478 | 0x211E |
| SOMITEM_DATATYPE_NONPOSITIVEINTEGER | 8479 | 0x211F |
| SOMITEM_DATATYPE_NORMALIZEDSTRING | 8480 | 0x2120 |
| SOMITEM_DATATYPE_NOTATION | 8481 | 0x2121 |
| SOMITEM_DATATYPE_POSITIVEINTEGER | 8482 | 0x2122 |
| SOMITEM_DATATYPE_QNAME | 8483 | 0x2123 |
| SOMITEM_DATATYPE_SHORT | 8484 | 0x2124 |
| SOMITEM_DATATYPE_STRING | 8485 | 0x2125 |
| SOMITEM_DATATYPE_TIME | 8486 | 0x2126 |
| SOMITEM_DATATYPE_TOKEN | 8487 | 0x2127 |
| SOMITEM_DATATYPE_UNSIGNEDBYTE | 8488 | 0x2128 |
| SOMITEM_DATATYPE_UNSIGNEDINT | 8489 | 0x2129 |
| SOMITEM_DATATYPE_UNSIGNEDLONG | 8490 | 0x212A |
| SOMITEM_DATATYPE_UNSIGNEDSHORT | 8491 | 0x212B |
| SOMITEM_DATATYPE_YEAR | 8492 | 0x212C |
| SOMITEM_DATATYPE_YEARMONTH | 8493 | 0x212D |
| SOMITEM_DATATYPE_ANYSIMPLETYPE | 8703 | 0x21FF |
| SOMITEM_SIMPLETYPE | 8704 | 0x2200 |
| SOMITEM_COMPLEXTYPE | 9216 | 0x2400 |
| SOMITEM_PARTICLE | 16384 | 0x4000 |
| SOMITEM_ANY | 16385 | 0x4001 |
| SOMITEM_ANYATTRIBUTE | 16386 | 0x4002 |
| SOMITEM_ELEMENT | 16387 | 0x4003 |
| SOMITEM_GROUP | 16640 | 0x4100 |
| SOMITEM_ALL | 16641 | 0x4101 |
| SOMITEM_CHOICE | 16642 | 0x4102 |
| SOMITEM_SEQUENCE | 16643 | 0x4103 |
| SOMITEM_EMPTYPARTICLE | 16644 | 0x4104 |
| SOMITEM_NULL | 2048 | 0x800 |
| SOMITEM_NULL_TYPE | 10240 | 0x2800 |
| SOMITEM_NULL_ANY | 18433 | 0x4801 |
| SOMITEM_NULL_ANYATTRIBUTE | 18434 | 0x4802 |
| SOMITEM_NULL_ELEMENT | 18435 | 0x4803 |

### 3.9 _SXH_PROXY_SETTING (4 值)
| 属性 | 10 | 16 |
|---|---|---|
| SXH_PROXY_SET_DEFAULT | 0 | 0x0 |
| SXH_PROXY_SET_PRECONFIG | 0 | 0x0 |
| SXH_PROXY_SET_DIRECT | 1 | 0x1 |
| SXH_PROXY_SET_PROXY | 2 | 0x2 |

### 3.10 _SXH_SERVER_CERT_OPTION (5 值)
| 属性 | 10 | 16 |
|---|---|---|
| SXH_SERVER_CERT_IGNORE_UNKNOWN_CA | 256 | 0x100 |
| SXH_SERVER_CERT_IGNORE_WRONG_USAGE | 512 | 0x200 |
| SXH_SERVER_CERT_IGNORE_CERT_CN_INVALID | 4096 | 0x1000 |
| SXH_SERVER_CERT_IGNORE_CERT_DATE_INVALID | 8192 | 0x2000 |
| SXH_SERVER_CERT_IGNORE_ALL_SERVER_ERRORS | 13056 | 0x3300 |

### 3.11 DOMNodeType (13 值)
| 属性 | 10 | 16 |
|---|---|---|
| NODE_INVALID | 0 | 0x0 |
| NODE_ELEMENT | 1 | 0x1 |
| NODE_ATTRIBUTE | 2 | 0x2 |
| NODE_TEXT | 3 | 0x3 |
| NODE_CDATA_SECTION | 4 | 0x4 |
| NODE_ENTITY_REFERENCE | 5 | 0x5 |
| NODE_ENTITY | 6 | 0x6 |
| NODE_PROCESSING_INSTRUCTION | 7 | 0x7 |
| NODE_COMMENT | 8 | 0x8 |
| NODE_DOCUMENT | 9 | 0x9 |
| NODE_DOCUMENT_TYPE | 10 | 0xA |
| NODE_DOCUMENT_FRAGMENT | 11 | 0xB |
| NODE_NOTATION | 12 | 0xC |

### 3.12 SCHEMACONTENTTYPE (4 值)
| 属性 | 10 | 16 |
|---|---|---|
| SCHEMACONTENTTYPE_EMPTY | 0 | 0x0 |
| SCHEMACONTENTTYPE_TEXTONLY | 1 | 0x1 |
| SCHEMACONTENTTYPE_ELEMENTONLY | 2 | 0x2 |
| SCHEMACONTENTTYPE_MIXED | 3 | 0x3 |

### 3.13 SCHEMADERIVATIONMETHOD (8 值)
| 属性 | 10 | 16 |
|---|---|---|
| SCHEMADERIVATIONMETHOD_EMPTY | 0 | 0x0 |
| SCHEMADERIVATIONMETHOD_SUBSTITUTION | 1 | 0x1 |
| SCHEMADERIVATIONMETHOD_EXTENSION | 2 | 0x2 |
| SCHEMADERIVATIONMETHOD_RESTRICTION | 4 | 0x4 |
| SCHEMADERIVATIONMETHOD_LIST | 8 | 0x8 |
| SCHEMADERIVATIONMETHOD_UNION | 16 | 0x10 |
| SCHEMADERIVATIONMETHOD_ALL | 255 | 0xFF |
| SCHEMADERIVATIONMETHOD_NONE | 256 | 0x100 |

### 3.14 SCHEMAPROCESSCONTENTS (4 值)
| 属性 | 10 | 16 |
|---|---|---|
| SCHEMAPROCESSCONTENTS_NONE | 0 | 0x0 |
| SCHEMAPROCESSCONTENTS_SKIP | 1 | 0x1 |
| SCHEMAPROCESSCONTENTS_LAX | 2 | 0x2 |
| SCHEMAPROCESSCONTENTS_STRICT | 3 | 0x3 |

### 3.15 SCHEMATYPEVARIETY (4 值)
| 属性 | 10 | 16 |
|---|---|---|
| SCHEMATYPEVARIETY_NONE | -1 | 0xFFFFFFFFFFFFFFFF |
| SCHEMATYPEVARIETY_ATOMIC | 0 | 0x0 |
| SCHEMATYPEVARIETY_LIST | 1 | 0x1 |
| SCHEMATYPEVARIETY_UNION | 2 | 0x2 |

### 3.16 SCHEMAUSE (3 值)
| 属性 | 10 | 16 |
|---|---|---|
| SCHEMAUSE_OPTIONAL | 0 | 0x0 |
| SCHEMAUSE_PROHIBITED | 1 | 0x1 |
| SCHEMAUSE_REQUIRED | 2 | 0x2 |

### 3.17 SCHEMAWHITESPACE (4 值)
| 属性 | 10 | 16 |
|---|---|---|
| SCHEMAWHITESPACE_NONE | -1 | 0xFFFFFFFFFFFFFFFF |
| SCHEMAWHITESPACE_PRESERVE | 0 | 0x0 |
| SCHEMAWHITESPACE_REPLACE | 1 | 0x1 |
| SCHEMAWHITESPACE_COLLAPSE | 2 | 0x2 |

### 3.18 SERVERXMLHTTP_OPTION (5 值)
| 属性 | 10 | 16 |
|---|---|---|
| SXH_OPTION_URL | -1 | 0xFFFFFFFFFFFFFFFF |
| SXH_OPTION_URL_CODEPAGE | 0 | 0x0 |
| SXH_OPTION_ESCAPE_PERCENT_IN_URL | 1 | 0x1 |
| SXH_OPTION_IGNORE_SERVER_SSL_CERT_ERROR_FLAGS | 2 | 0x2 |
| SXH_OPTION_SELECT_CLIENT_SSL_CERT | 3 | 0x3 |

### 3.19 SOMITEMTYPE (73 值)
| 属性 | 10 | 16 |
|---|---|---|
| SOMITEM_SCHEMA | 4096 | 0x1000 |
| SOMITEM_ATTRIBUTE | 4097 | 0x1001 |
| SOMITEM_ATTRIBUTEGROUP | 4098 | 0x1002 |
| SOMITEM_NOTATION | 4099 | 0x1003 |
| SOMITEM_ANNOTATION | 4100 | 0x1004 |
| SOMITEM_IDENTITYCONSTRAINT | 4352 | 0x1100 |
| SOMITEM_KEY | 4353 | 0x1101 |
| SOMITEM_KEYREF | 4354 | 0x1102 |
| SOMITEM_UNIQUE | 4355 | 0x1103 |
| SOMITEM_ANYTYPE | 8192 | 0x2000 |
| SOMITEM_DATATYPE | 8448 | 0x2100 |
| SOMITEM_DATATYPE_ANYTYPE | 8449 | 0x2101 |
| SOMITEM_DATATYPE_ANYURI | 8450 | 0x2102 |
| SOMITEM_DATATYPE_BASE64BINARY | 8451 | 0x2103 |
| SOMITEM_DATATYPE_BOOLEAN | 8452 | 0x2104 |
| SOMITEM_DATATYPE_BYTE | 8453 | 0x2105 |
| SOMITEM_DATATYPE_DATE | 8454 | 0x2106 |
| SOMITEM_DATATYPE_DATETIME | 8455 | 0x2107 |
| SOMITEM_DATATYPE_DAY | 8456 | 0x2108 |
| SOMITEM_DATATYPE_DECIMAL | 8457 | 0x2109 |
| SOMITEM_DATATYPE_DOUBLE | 8458 | 0x210A |
| SOMITEM_DATATYPE_DURATION | 8459 | 0x210B |
| SOMITEM_DATATYPE_ENTITIES | 8460 | 0x210C |
| SOMITEM_DATATYPE_ENTITY | 8461 | 0x210D |
| SOMITEM_DATATYPE_FLOAT | 8462 | 0x210E |
| SOMITEM_DATATYPE_HEXBINARY | 8463 | 0x210F |
| SOMITEM_DATATYPE_ID | 8464 | 0x2110 |
| SOMITEM_DATATYPE_IDREF | 8465 | 0x2111 |
| SOMITEM_DATATYPE_IDREFS | 8466 | 0x2112 |
| SOMITEM_DATATYPE_INT | 8467 | 0x2113 |
| SOMITEM_DATATYPE_INTEGER | 8468 | 0x2114 |
| SOMITEM_DATATYPE_LANGUAGE | 8469 | 0x2115 |
| SOMITEM_DATATYPE_LONG | 8470 | 0x2116 |
| SOMITEM_DATATYPE_MONTH | 8471 | 0x2117 |
| SOMITEM_DATATYPE_MONTHDAY | 8472 | 0x2118 |
| SOMITEM_DATATYPE_NAME | 8473 | 0x2119 |
| SOMITEM_DATATYPE_NCNAME | 8474 | 0x211A |
| SOMITEM_DATATYPE_NEGATIVEINTEGER | 8475 | 0x211B |
| SOMITEM_DATATYPE_NMTOKEN | 8476 | 0x211C |
| SOMITEM_DATATYPE_NMTOKENS | 8477 | 0x211D |
| SOMITEM_DATATYPE_NONNEGATIVEINTEGER | 8478 | 0x211E |
| SOMITEM_DATATYPE_NONPOSITIVEINTEGER | 8479 | 0x211F |
| SOMITEM_DATATYPE_NORMALIZEDSTRING | 8480 | 0x2120 |
| SOMITEM_DATATYPE_NOTATION | 8481 | 0x2121 |
| SOMITEM_DATATYPE_POSITIVEINTEGER | 8482 | 0x2122 |
| SOMITEM_DATATYPE_QNAME | 8483 | 0x2123 |
| SOMITEM_DATATYPE_SHORT | 8484 | 0x2124 |
| SOMITEM_DATATYPE_STRING | 8485 | 0x2125 |
| SOMITEM_DATATYPE_TIME | 8486 | 0x2126 |
| SOMITEM_DATATYPE_TOKEN | 8487 | 0x2127 |
| SOMITEM_DATATYPE_UNSIGNEDBYTE | 8488 | 0x2128 |
| SOMITEM_DATATYPE_UNSIGNEDINT | 8489 | 0x2129 |
| SOMITEM_DATATYPE_UNSIGNEDLONG | 8490 | 0x212A |
| SOMITEM_DATATYPE_UNSIGNEDSHORT | 8491 | 0x212B |
| SOMITEM_DATATYPE_YEAR | 8492 | 0x212C |
| SOMITEM_DATATYPE_YEARMONTH | 8493 | 0x212D |
| SOMITEM_DATATYPE_ANYSIMPLETYPE | 8703 | 0x21FF |
| SOMITEM_SIMPLETYPE | 8704 | 0x2200 |
| SOMITEM_COMPLEXTYPE | 9216 | 0x2400 |
| SOMITEM_PARTICLE | 16384 | 0x4000 |
| SOMITEM_ANY | 16385 | 0x4001 |
| SOMITEM_ANYATTRIBUTE | 16386 | 0x4002 |
| SOMITEM_ELEMENT | 16387 | 0x4003 |
| SOMITEM_GROUP | 16640 | 0x4100 |
| SOMITEM_ALL | 16641 | 0x4101 |
| SOMITEM_CHOICE | 16642 | 0x4102 |
| SOMITEM_SEQUENCE | 16643 | 0x4103 |
| SOMITEM_EMPTYPARTICLE | 16644 | 0x4104 |
| SOMITEM_NULL | 2048 | 0x800 |
| SOMITEM_NULL_TYPE | 10240 | 0x2800 |
| SOMITEM_NULL_ANY | 18433 | 0x4801 |
| SOMITEM_NULL_ANYATTRIBUTE | 18434 | 0x4802 |
| SOMITEM_NULL_ELEMENT | 18435 | 0x4803 |

### 3.20 SXH_PROXY_SETTING (4 值)
| 属性 | 10 | 16 |
|---|---|---|
| SXH_PROXY_SET_DEFAULT | 0 | 0x0 |
| SXH_PROXY_SET_PRECONFIG | 0 | 0x0 |
| SXH_PROXY_SET_DIRECT | 1 | 0x1 |
| SXH_PROXY_SET_PROXY | 2 | 0x2 |

### 3.21 SXH_SERVER_CERT_OPTION (5 值)
| 属性 | 10 | 16 |
|---|---|---|
| SXH_SERVER_CERT_IGNORE_UNKNOWN_CA | 256 | 0x100 |
| SXH_SERVER_CERT_IGNORE_WRONG_USAGE | 512 | 0x200 |
| SXH_SERVER_CERT_IGNORE_CERT_CN_INVALID | 4096 | 0x1000 |
| SXH_SERVER_CERT_IGNORE_CERT_DATE_INVALID | 8192 | 0x2000 |
| SXH_SERVER_CERT_IGNORE_ALL_SERVER_ERRORS | 13056 | 0x3300 |

### 3.22 tagDOMNodeType (13 值)
| 属性 | 10 | 16 |
|---|---|---|
| NODE_INVALID | 0 | 0x0 |
| NODE_ELEMENT | 1 | 0x1 |
| NODE_ATTRIBUTE | 2 | 0x2 |
| NODE_TEXT | 3 | 0x3 |
| NODE_CDATA_SECTION | 4 | 0x4 |
| NODE_ENTITY_REFERENCE | 5 | 0x5 |
| NODE_ENTITY | 6 | 0x6 |
| NODE_PROCESSING_INSTRUCTION | 7 | 0x7 |
| NODE_COMMENT | 8 | 0x8 |
| NODE_DOCUMENT | 9 | 0x9 |
| NODE_DOCUMENT_TYPE | 10 | 0xA |
| NODE_DOCUMENT_FRAGMENT | 11 | 0xB |
| NODE_NOTATION | 12 | 0xC |

### 3.23 tagXMLEMEM_TYPE (7 值)
| 属性 | 10 | 16 |
|---|---|---|
| XMLELEMTYPE_ELEMENT | 0 | 0x0 |
| XMLELEMTYPE_TEXT | 1 | 0x1 |
| XMLELEMTYPE_COMMENT | 2 | 0x2 |
| XMLELEMTYPE_DOCUMENT | 3 | 0x3 |
| XMLELEMTYPE_DTD | 4 | 0x4 |
| XMLELEMTYPE_PI | 5 | 0x5 |
| XMLELEMTYPE_OTHER | 6 | 0x6 |

### 3.24 XMLELEM_TYPE (7 值)
| 属性 | 10 | 16 |
|---|---|---|
| XMLELEMTYPE_ELEMENT | 0 | 0x0 |
| XMLELEMTYPE_TEXT | 1 | 0x1 |
| XMLELEMTYPE_COMMENT | 2 | 0x2 |
| XMLELEMTYPE_DOCUMENT | 3 | 0x3 |
| XMLELEMTYPE_DTD | 4 | 0x4 |
| XMLELEMTYPE_PI | 5 | 0x5 |
| XMLELEMTYPE_OTHER | 6 | 0x6 |

## 4. VB6 惯用法画像（迁移语料对照要点）

```vb
' --- DOM 解析 + XPath（最常见） ---
Dim xm As New MSXML2.DOMDocument60   ' 或 3.0 / Microsoft.XMLDOM（旧）
xm.async = False
xm.load "C:\data\book.xml"           ' 或 xm.loadXml s
If xm.parseError.errorCode <> 0 Then Debug.Print xm.parseError.reason
xm.setProperty "SelectionNamespaces", "xmlns:p='urn:my'"   ' DOMDocument2/3 起
Dim nl As MSXML2.IXMLDOMNodeList
Set nl = xm.selectNodes("//p:item[@id='3']")
Debug.Print nl.Item(0).text

' --- XMLHTTP 客户端（同步一行流） ---
Dim xhr As Object
Set xhr = CreateObject("Msxml2.XMLHTTP.3.0")
xhr.open "GET", "https://host/api", False
xhr.send
If xhr.Status = 200 Then s = xhr.ResponseText

' --- XSLT ---
Dim tpl As MSXML2.XSLTemplate: Set tpl = CreateObject("Msxml2.XSLTemplate.3.0")
tpl.stylesheet = xslDoc
Set proc = tpl.createProcessor(): proc.input = xmlDoc: proc.transform
out = proc.output
```

要点与坑（typelib 结构直接支撑）：
1. **`async`/`validateOnLoad`/`preserveWhiteSpace`/`resolveExternals`/`/DTDProcessing` 等布尔开关都在 `IXMLDOMDocument2/3`**（版本差异见 §2.1）——1.0 壳（Microsoft.XMLDOM→IXMLDOMDocument）没有 XPath/命名空间方法。
2. `selectNodes/selectSingleNode/selectionNamespaces/properties` 属 **IXMLDOMDocument2**（3.0 起）；`schemas(IXMLDOMSchemaCollection2)/async/validateOnParse` 等属 **IXMLDOMDocument3**。VB6 引用 3.0 库时 `DOMDocument30` 全量可用。
3. **XMLHTTP 没有 WithEvents 事件源**：`IXMLHTTPRequest.onreadystatechange`（DID 14）是**可写 Object 属性**（脚本引擎回调用），不是 connect point——**VB6 原生挂不上回调，异步只能轮询 `readyState`+DoEvents**（正是 C3 b882 DoEvents 预算注释里"XMLHTTP 等异步完成轮询"的由来）；带事件的是 **DOM 类**：`XMLDOMDocumentEvents`{3EFAA427-…}（ondataavailable / onreadystatechange DID -609，`WithEvents xm As DOMDocument` 可用）。`ServerXMLHTTP` 完全无事件，用 `waitForResponse(Timeout)`。
3b. 成员名风格：XMLHTTP/XSL 系是**全小写**（`open`/`send`/`status`/`transform`…），DOM 系是 Pascal（`selectNodes`/`appendChild`…）——VB6 大小写不敏感，但 C3 侧名字解析/DispId 缓存需按原样建表。
4. `IXMLDOMParseError2/Collection`（3.0 新增 `errorExprLine`/`xml`，多错误收集）——6.0 才有完整行为，3.0 typelib 已含声明。
5. **SAX 双接口族**：`ISAX*`（纯 IUnknown，vtable）与 `IVBSAX*`（disp/dual，VB6 友好）。VB6 收 SAX 回调**必须用 `IVBSAXContentHandler` 等 Implements**；接口语义等价，成员表两份都列（§2.5）。
6. XPath 返回 `IXMLDOMSelection`（`IXMLDOMNodeList` 的超集，带 `type/matches` 属性枚举）；`nodeType` 用 §3 `DOMNodeType` 常量。
7. **MSXML6 差异雷区**（语料带 `.6.0` 后缀时）：命名空间默认处理、`IXMLHTTPRequest2`（仅 6.0 SP 后，6.0 专属）、`DOMDocument60` ProgID 指向 msxml6——本文档只担保 3.0 typelib。
## 5. C3 现状与路线建议

**现状**：b963 起已有 **native 实现**（见 §7）；未覆盖对象仍经**通用 IDispatch 晚绑定**消费。源码与 MSXML 直接相关的两处处理仍在：
- `src/rtl/core/vb6forms/vb6forms.c`（b882 DoEvents 预算）：明确为 **"XMLHTTP 等异步完成"的轮询节奏**调过 `idleThreshold=4096`——语料存在 `async` + `readyState` 轮询的真实用法（与本库 §4 第 3 条的"无事件源、只能轮询"结论互为印证）。
- `src/rtl/core/vb6com/vb6com_invoke.c`（DispView 缓存注释）：记录过 **MSXML6 DOM 节点对象的 vtable 布局雷区**——QI(IID_IDispatch) 返回的偏移可能是"伪视图"（+0x2cd8/+0x6048 双视图），盲信首个偏移会 `AddRef` AV；已改为只信经核销的 vtable。说明 MSXML DOM 对象在 C3 的 `vb6_ComGetProp/Call` 热路径上被高频使用。
- 前端 `driver_frontend.cpp commonProgIds` 含 `MSXML2.DOMDocument`（auto-typelib 探测）。

**路线评估**：

| 路线 | 判断 |
|---|---|
| A. 晚绑定真 COM（现状） | **维持即可**。msxml3 双位注册、ProgID 稳定，429 风险低；重点是 §4-3b 的大小写成员名与 `setProperty/getParameter` Variant 装箱、`responseBody` Byte() 回传三类热路径回归。 |
| B. 早绑定 + typelib | 引用 `{F5078F18-…}` 3.0 的 .vbp 语料可直接吃 b847/b848/b850 常量/枚举线（§3 的 24 枚举、268 值可折叠）；**注意 interop 重名警告族**（§6），早期绑定名 `getBaseURL` 等在 typelib 原名为无 get 前缀方法，折叠时以 dump 的 METH 原名为准。 |
| C. native 复刻 | **b963 已落地主要对象模型**（DOM/XPath/XSLT/XMLHTTP/Writer/SchemaCache，见 §7）。剩余边界：SAX/DSOControl/XMLParser/MXNamespaceManager/ISchema* SOM 未 native；XPath/XSLT 为常用子集。 |

**夹具建议**（如开 MSXML 刀）：`Msxml2.DOMDocument.3.0` loadXml + `selectSingleNode` XPath（带 `setProperty "SelectionNamespaces"`）+ `parseError.errorCode/reason` + `XMLHTTP.open/send/status`（本地 `res://` 或 127.0.0.1 起环回）四件套；异步轮询用例配合 b882 的 DoEvents 计数断言。
## 6. 导注与勘误（抽取注意事项）

1. **SAX 系 interop 重命名警告**（TypeLibConverter code 1249648）：`ISAXXMLReader/ISAXLocator/ISAXAttributes/ISAXXMLFilter` 等在 typelib 里本就同时存在 **`getBaseURL` 之类无 dispid 前缀的原生方法** 与属性访问器（如 `baseURL` 属性 + `getBaseURL` 方法并存），互操作生成时做了避让改名。**typelib 原始成员名 = 小写属性名 + 下划线风格由 MS 文档定**；C3 若做 GetIDsOfNames 表，请以 `IDispatch::GetIDsOfNames` 实测为准，勿直接抄 interop 名。本文 §2 表保留 dump 原样并如实反映这一并存。
2. **枚举重复对**：`DOMNodeType`/`tagDOMNodeType`、`XMLELEM_TYPE`/`tagXMLEMEM_TYPE`、`SCHEMA*`/`_SCHEMA*` 等成对出现——typelib 里 `typedef enum tagXxxX { ... } XxxX` 的标准写法，interop 把 tag 名与 typedef 名各导一份，**成员与 GUID 完全相同**，登记时取无 tag 名即可。
3. **typelib 原生拼写错误**（必须保留，勿"纠正"）：`tagXMLEMEM_TYPE`（ELEM 写成 EMEM）。同 ai/113 §4 `adSchemaReferentialContraints` 性质：语料若用旧库名，名字里就带这个错。
4. 113 接口中的 `XMLDOMDocumentEvents_Event`、`IWinHttpRequest` 式的 `_Event` 变体是 interop 产物（§2.9 单独列出，不计入原始对象模型）；真源接口是 `XMLDOMDocumentEvents`。
5. `IXMLDOMDocument` 系的成员在 DOMDocument/DOMDocument26/DOMDocument30 别名接口上按继承展开（§2.2 只列自有成员，父链见"直接父接口"）。
6. 本文所有数据未查 msdn 二手表格，一切以 8.110.26100.8328 版 `msxml3.dll` typelib 反射输出为准；跨 Windows 版本该 typelib 自 XP 以来未变。


## 7. C3 现状对照（b963 native MSXML）

### 7.1 现状

- `src/rtl/core/vb6forms/vb6forms_msxml.c` 实现 **native MSXML 对象模型**（raw IDispatch，进程内，不加载 msxml3.dll/msxml6.dll）：DOM 树/解析器/序列化器、XPath 子集、最小 XSLT 1.0 引擎、XMLHTTP/ServerXMLHTTP（动态 `winhttp.dll`）、XSLTemplate/XSLProcessor、XMLSchemaCache、MXXMLWriter/MXHTMLWriter、ParseError/ParseError2/Collection、NodeList/Selection/NamedNodeMap/CharacterData/Element/Attribute/PI/DocumentType/Entity/Notation/Implementation。
- **忽略版本号**：`vb6_Msxml_IsProgramId/NewFromProgId` 去掉库前缀（`Msxml2.`/`MSXML.`/`Microsoft.`）、版本后缀（`.3.0`/`.6.0`/...）、类名尾部的 `Class` 与数字（`DOMDocument30`/`DOMDocument60`/`DOMDocument26` → `DOMDocument`）；`vb6_Msxml_NewFromClsid` 内置 3.0 / 6.0 / 旧世代 CLSID 表（DOMDocument/FreeThreadedDOMDocument/XMLHTTP/ServerXMLHTTP/XSLTemplate/XMLSchemaCache/MXXMLWriter/MXHTMLWriter）。`vb6_CreateObject`、`vb6_NewObjectClsid`、`vb6_NewVb6RuntimeClass` 三入口均先命中 native 构造器；`TypeName` 统一为无版本类名（`DOMDocument` 等）。
- 默认 `preserveWhiteSpace = False`（真 msxml6 实测：默认不保留空白文本节点；本机 A/B 可用 `C3_MSXML_PREFER_MS=1` 回退注册表 COM 对照）。
- b968：**MXNamespaceManager**（`Msxml2.MXNamespaceManager{,.6.0}`，IVBMXNamespaceManager 10 成员 + IMXNamespaceManager 原始成员 + IMXNamespacePrefixes 3 成员：上下文栈 pushContext/pushNodeContext/popContext/reset、declarePrefix、allowOverride、getURI/getURIFromNode/getDeclaredPrefixes/getPrefixes、内置 xml 前缀；allowOverride=False 重复声明不同 URI 抛 E_FAIL、根层无 pushContext 时抛 E_INVALIDARG，与真 msxml6 实测一致）、**XMLParser**（`Msxml2.XMLParser{,.3.0}` / `Microsoft.XMLParser.1.0`；真对象只实现 IUnknown（QI IDispatch=E_NOINTERFACE），C3 给一套 IDispatch 表面：version/parse/load/loadXML/xml/documentElement/parseError/readyState/async/validateOnParse/resolveExternals/preserveWhiteSpace/charset/url/line/linepos/filepos/errorCode/reason）、**legacy MSXML 1.0 SOM**（`Msxml` / `XMLDocumentClass`，IXMLDocument/IXMLDocument2 13 成员 + IXMLElement/IXMLElement2 11 成员 + IXMLElementCollection 3 成员 + IXMLAttribute 2 成员；createElement(vType, var1)、set/get/removeAttribute、addChild/removeChild、children/attributes 集合（item 按索引或名字）、For Each 枚举；标签/属性名按真对象大写；真 XMLDocumentClass 无 load 入口，C3 扩展 load/loadXML/xml，且 createElement 的首个 ELEMENT 自动成为 root）。夹具 `tests/b968_msxml_ns_parser_som.bas`（`Test-MsxmlLocal` x64+x86）。
- b969：**DSOControl**（`Msxml2.DSOControl{,.3.0}` / `Microsoft.XMLDSO`，IDSOControl：`XMLDocument` RW 接 native DOMDocument（返回同一对象；未设/清空返回 Nothing）、`JavaDSOCompatible` RW（存值）、`readyState`（取 doc 的 readyState，未设 0）；真对象是 ActiveX 控件，窗体嵌入/数据绑定未实现）；**`res://` 协议**（XMLHTTP/ServerXMLHTTP `open`+`send` 与 `DOMDocument.load` 支持 `res://C://dir//f.xml` 与 `res:///C:/dir/f.xml`：读本地文件，`status=200`/`statusText=OK`、`responseText`/`responseBody` 可用，不经过 WinHTTP）。夹具 `tests/b969_msxml_dso_res.bas`（`Test-MsxmlLocal` x64+x86）。
- b970：**SAX 原生模型 + Implements typelib-sink 回调路线**：`Msxml2.SAXXMLReader{,.3.0}`（IVBSAXXMLReader 12 成员 + IMXReaderControl 3 成员：entityResolver/contentHandler/dtdHandler/errorHandler/baseURL/secureBaseURL、getFeature/putFeature/getProperty/putProperty、parse/parseURL、abort/resume/suspend）、`Msxml2.SAXAttributes{,.3.0}`（IVBSAXAttributes 12 成员 + IMXAttributes 11 成员）、IVBSAXLocator（4 成员）。parse 解析 XML 后按真 DISPID（1323..1332；名字回退）回调 contentHandler，错误回调 errorHandler.fatalError（1340）；SAXAttributes/Locator 作为参数对象传入。C3 侧：`Implements <typelib 接口>` 的成员由 driver 投影到类符号（ImplIfaceMethod，只投影本类真实现的成员并跳过 IUnknown/IDispatch 七名），cgen 给类 COM 包装器补方法表行（成员名 + 真 DISPID）与适配器（BSTR*/接口指针按 VB 实现签名传址），Implements 实现过程改为非 static；`Set obj.Prop = clsInstance` 由 RTL `vb6_ComWrapProjectInstance` 把工程类实例包装成 IDispatch 包装器交给对端。夹具 `tests/b970_msxml_sax/`（B970.vbp 带 msxml3 typelib 引用 + cSax/cErr + modB970；Test-Vbp x64+x86）。
- b971：**`ISchema*` 对象模型 + `XMLSchemaCache` 最小 XSD 校验**：`getSchema`/`getDeclaration` 返回 native `ISchema`/`ISchemaItem` 对象（基类 name/namespaceURI/schema/id/itemType/unhandledAttributes/writeAnnotation；ISchema 的 targetNamespace/version/types/elements/attributes/attributeGroups/modelGroups/notations/schemaLocations；ISchemaType 的 baseTypes/final/variety/derivedBy/isValid；ISchemaComplexType 的 contentType/isAbstract/anyAttribute/attributes/contentModel；ISchemaParticle 的 minOccurs/maxOccurs；ISchemaElement 的 type/scope/defaultValue/fixedValue/isNillable/identityConstraints/substitutionGroup/isReference；ISchemaAttribute 的 type/use/defaultValue/fixedValue/isReference；ISchemaModelGroup 的 particles；ISchemaAny 的 namespaces/processContents；ISchemaIdentityConstraint 的 selector/fields；ISchemaNotation 的 systemIdentifier/publicIdentifier；ISchemaSimpleType 的 facets length/minLength/maxLength/enumeration/patterns/whitespace/minInclusive 等；`ISchemaItemCollection` item/length/itemByName/itemByQName/For Each、`ISchemaStringCollection` item/length/For Each）。校验为最小 XSD 子集：`XMLSchemaCache.validate` 做 schema 结构检查（root=schema、element/attribute 需 name|ref、type 引用可解析、minOccurs/maxOccurs 非负、全局 type 需 name，失败抛 `0xC00CE508`）；`validateOnParse=True` + `schemas` 在 parse 后按根元素全局声明校验（sequence/choice/all 内容模型与 minOccurs/maxOccurs、required/prohibited/未知属性、xs:integer/decimal/boolean/date 值格式、restriction facets length/minLength/maxLength/enumeration/minInclusive/maxInclusive/minExclusive/maxExclusive），失败置 parseError（`0xC00CE508`）且 parse 返回 False；`doc.validate`/`doc.validateNode` 返回 parseError；`getDeclaration` 按 schema 文档节点（name 属性）查全局 element/complexType/simpleType/attribute。夹具 `tests/b971_msxml_schema/`（B971.vbp + modB971.bas；Test-Vbp x64+x86）。
- b972：补齐 ai/115 剩余未 native 面（SAX 回调补全 + IXTLRuntime + IMXSchemaDeclHandler + IXMLError，覆盖表达 100%）：① SAX 回调：`putProperty("http://xml.org/sax/properties/lexical-handler", h)` / `(".../declaration-handler", h)` 挂 `IVBSAXLexicalHandler`/`IVBSAXDeclHandler`；解析 DOCTYPE 内联子集（`<!ELEMENT>`/`<!ATTLIST>`/`<!ENTITY>`（内部/外部/NDATA）/`<!NOTATION>`）与外部 ID（SYSTEM/PUBLIC）后按真 DISPID 回调 lexical（startDTD 1358/endDTD 1359/startEntity 1360/endEntity 1361/startCDATA 1362/endCDATA 1363/comment 1364）、decl（elementDecl 1367/attributeDecl 1368/internalEntityDecl 1369/externalEntityDecl 1370）、dtd（notationDecl 1335/unparsedEntityDecl 1336）、entityResolver（resolveEntity 1319）；parse 开始向 contentHandler 交付 documentLocator（属性 put 1322，失败再试 putDocumentLocator 1334 方法）；errorHandler error(1339)/fatalError(1340)/ignorableWarning(1341) 名字表齐备（解析器只产生致命错误，fatalError 实发）；② SAX reader 增 vtable 风格访问器名 get*/put*（getEntityResolver…putParent、lexicalHandler/declHandler）与 ISAXXMLReader/ISAXXMLFilter/ISAXAttributes（getLength/getName）/ISAXLocator（getColumnNumber…getSystemId）成员名，均可经 IDispatch 调用；③ IXTLRuntime：DOM 节点经 IDispatch 提供 9 个方法（真 DID 187..195）：uniqueID(pNode)（前序元素序号 idN）、depth(pNode)、childNumber(pNode)（同名兄弟序号）、ancestorChildNumber(name,pNode)、absoluteChildNumber(pNode)、formatIndex(index,fmt)、formatNumber(num,fmt)（#/0/分组/,/小数/%、前后缀）、formatDate/formatTime（VT_DATE + yyyy/yy/MM/M/dd/d/HH/H/mm/m/ss/s）；④ IMXSchemaDeclHandler：XMLSchemaCache 增 `schemaDeclHandler` 属性（C3 扩展），`validate` 成功后对每个全局 element 以 ISchemaElement（SOMITEM_ELEMENT 16387）回调 `schemaElementDecl`(1403)；driver 3.6b 扩展：携带真 DISPID 的纯 vtable 接口（IMXSchemaDeclHandler/IXTLRuntime）也投影到类 COM 包装器方法表，无 DISPID 的纯 vtable 接口（ISAX*/WebView2 handler）仍走 typelibSinks_；⑤ IXMLError：legacy `XMLDocument.GetErrorInfo`（C3 适配：返回 native ParseError 对象）。夹具 `tests/b972_msxml_rest/`（B972.vbp + cSax2/cLex/cDeclH/cDtd/cRes/cErr2/cSch + modB972；Test-Vbp x64+x86）。
- 夹具：`tests/b963_msxml_native.bas` + `tests/b963_msxml_serve.ps1`，`run_tests.ps1` 的 `Test-MsxmlNative`（x64 + x86）覆盖 DOM/XPath/命名空间/parseError/For Each/文件 load+save/XSLT/Writer/SchemaCache/XMLHTTP(同步+异
- b964：DOMDocument `WithEvents` 连接点（`XMLDOMDocumentEvents`）：`IConnectionPointContainer`/`IConnectionPoint` 只挂在 `MX_K_DOC` 对象上（非 doc 仍 `E_NOINTERFACE`），夹具 `tests/b964_msxml_events/`（`B964.vbp` 带 msxml3 typelib 引用 + 本地 `/xml`），`Test-MsxmlEvents` x64+x86。步)/ServerXMLHTTP/responseXML/responseBody。

### 7.2 覆盖率（机械统计：成员名以 `L"name"` 出现在 vb6forms_msxml.c 记为已接）

（口径同 ai/113 §7.2：仅按成员名去重匹配，未按对象种类细分；同名成员在不同接口出现时会同时标记。）

| 接口 | 属性 | 方法 | 已接 | 未接 | % |
|---|---|---|---|---|---|
| IXMLDOMAttribute | 24 | 10 | 34 | 0 | 100% |
| IXMLDOMCDATASection | 24 | 16 | 40 | 0 | 100% |
| IXMLDOMCharacterData | 24 | 15 | 39 | 0 | 100% |
| IXMLDOMComment | 24 | 15 | 39 | 0 | 100% |
| IXMLDOMDocument | 35 | 25 | 60 | 0 | 100% |
| IXMLDOMDocument2 | 37 | 28 | 65 | 0 | 100% |
| IXMLDOMDocument3 | 37 | 30 | 67 | 0 | 100% |
| IXMLDOMDocumentFragment | 22 | 10 | 32 | 0 | 100% |
| IXMLDOMDocumentType | 25 | 10 | 35 | 0 | 100% |
| IXMLDOMElement | 23 | 18 | 41 | 0 | 100% |
| IXMLDOMEntity | 25 | 10 | 35 | 0 | 100% |
| IXMLDOMEntityReference | 22 | 10 | 32 | 0 | 100% |
| IXMLDOMImplementation | 0 | 1 | 1 | 0 | 100% |
| IXMLDOMNamedNodeMap | 2 | 8 | 10 | 0 | 100% |
| IXMLDOMNode | 22 | 10 | 32 | 0 | 100% |
| IXMLDOMNodeList | 2 | 3 | 5 | 0 | 100% |
| IXMLDOMNotation | 24 | 10 | 34 | 0 | 100% |
| IXMLDOMParseError | 7 | 0 | 7 | 0 | 100% |
| IXMLDOMParseError2 | 10 | 1 | 11 | 0 | 100% |
| IXMLDOMParseErrorCollection | 3 | 2 | 5 | 0 | 100% |
| IXMLDOMProcessingInstruction | 24 | 10 | 34 | 0 | 100% |
| IXMLDOMSchemaCollection | 2 | 5 | 7 | 0 | 100% |
| IXMLDOMSchemaCollection2 | 3 | 8 | 11 | 0 | 100% |
| IXMLDOMSelection | 4 | 10 | 14 | 0 | 100% |
| IXMLDOMText | 24 | 16 | 40 | 0 | 100% |
| DOMDocument | 0 | 0 | 0 | 0 | - |
| DOMDocument26 | 0 | 0 | 0 | 0 | - |
| DOMDocument30 | 0 | 0 | 0 | 0 | - |
| FreeThreadedDOMDocument | 0 | 0 | 0 | 0 | - |
| FreeThreadedDOMDocument26 | 0 | 0 | 0 | 0 | - |
| FreeThreadedDOMDocument30 | 0 | 0 | 0 | 0 | - |
| XMLSchemaCache | 0 | 0 | 0 | 0 | - |
| XMLSchemaCache26 | 0 | 0 | 0 | 0 | - |
| XMLSchemaCache30 | 0 | 0 | 0 | 0 | - |
| IXSLProcessor | 7 | 5 | 12 | 0 | 100% |
| IXSLTemplate | 1 | 1 | 2 | 0 | 100% |
| IXTLRuntime | 22 | 19 | 41 | 0 | 100% |
| XSLTemplate | 0 | 0 | 0 | 0 | - |
| XSLTemplate26 | 0 | 0 | 0 | 0 | - |
| XSLTemplate30 | 0 | 0 | 0 | 0 | - |
| IServerXMLHTTPRequest | 8 | 10 | 18 | 0 | 100% |
| IServerXMLHTTPRequest2 | 8 | 12 | 20 | 0 | 100% |
| IXMLHTTPRequest | 8 | 6 | 14 | 0 | 100% |
| ServerXMLHTTP | 0 | 0 | 0 | 0 | - |
| ServerXMLHTTP30 | 0 | 0 | 0 | 0 | - |
| XMLHTTP | 0 | 0 | 0 | 0 | - |
| XMLHTTP26 | 0 | 0 | 0 | 0 | - |
| XMLHTTP30 | 0 | 0 | 0 | 0 | - |
| ISAXAttributes | 0 | 13 | 13 | 0 | 100% |
| ISAXContentHandler | 0 | 11 | 11 | 0 | 100% |
| ISAXDeclHandler | 0 | 4 | 4 | 0 | 100% |
| ISAXDTDHandler | 0 | 2 | 2 | 0 | 100% |
| ISAXEntityResolver | 0 | 1 | 1 | 0 | 100% |
| ISAXErrorHandler | 0 | 3 | 3 | 0 | 100% |
| ISAXLexicalHandler | 0 | 7 | 7 | 0 | 100% |
| ISAXLocator | 0 | 4 | 4 | 0 | 100% |
| ISAXXMLFilter | 0 | 20 | 20 | 0 | 100% |
| ISAXXMLReader | 0 | 18 | 18 | 0 | 100% |
| IVBSAXAttributes | 1 | 11 | 12 | 0 | 100% |
| IVBSAXContentHandler | 1 | 10 | 11 | 0 | 100% |
| IVBSAXDeclHandler | 0 | 4 | 4 | 0 | 100% |
| IVBSAXDTDHandler | 0 | 2 | 2 | 0 | 100% |
| IVBSAXEntityResolver | 0 | 1 | 1 | 0 | 100% |
| IVBSAXErrorHandler | 0 | 3 | 3 | 0 | 100% |
| IVBSAXLexicalHandler | 0 | 7 | 7 | 0 | 100% |
| IVBSAXLocator | 4 | 0 | 4 | 0 | 100% |
| IVBSAXXMLFilter | 1 | 0 | 1 | 0 | 100% |
| IVBSAXXMLReader | 6 | 6 | 12 | 0 | 100% |
| SAXAttributes | 0 | 0 | 0 | 0 | - |
| SAXAttributes30 | 0 | 0 | 0 | 0 | - |
| SAXXMLReader | 0 | 0 | 0 | 0 | - |
| SAXXMLReader30 | 0 | 0 | 0 | 0 | - |
| IMXAttributes | 0 | 11 | 11 | 0 | 100% |
| IMXNamespaceManager | 0 | 10 | 10 | 0 | 100% |
| IMXNamespacePrefixes | 2 | 1 | 3 | 0 | 100% |
| IMXReaderControl | 0 | 3 | 3 | 0 | 100% |
| IMXSchemaDeclHandler | 0 | 1 | 1 | 0 | 100% |
| IMXWriter | 8 | 1 | 9 | 0 | 100% |
| IMXXMLFilter | 4 | 4 | 8 | 0 | 100% |
| IVBMXNamespaceManager | 1 | 9 | 10 | 0 | 100% |
| MXHTMLWriter | 0 | 0 | 0 | 0 | - |
| MXHTMLWriter30 | 0 | 0 | 0 | 0 | - |
| MXNamespaceManager | 0 | 0 | 0 | 0 | - |
| MXXMLWriter | 0 | 0 | 0 | 0 | - |
| MXXMLWriter30 | 0 | 0 | 0 | 0 | - |
| DSOControl | 0 | 0 | 0 | 0 | - |
| DSOControl26 | 0 | 0 | 0 | 0 | - |
| DSOControl30 | 0 | 0 | 0 | 0 | - |
| IDSOControl | 3 | 0 | 3 | 0 | 100% |
| ISchema | 15 | 1 | 16 | 0 | 100% |
| ISchemaAny | 10 | 1 | 11 | 0 | 100% |
| ISchemaAttribute | 12 | 1 | 13 | 0 | 100% |
| ISchemaAttributeGroup | 8 | 1 | 9 | 0 | 100% |
| ISchemaComplexType | 28 | 2 | 30 | 0 | 100% |
| ISchemaElement | 19 | 1 | 20 | 0 | 100% |
| ISchemaIdentityConstraint | 9 | 1 | 10 | 0 | 100% |
| ISchemaItem | 6 | 1 | 7 | 0 | 100% |
| ISchemaItemCollection | 2 | 3 | 5 | 0 | 100% |
| ISchemaModelGroup | 9 | 1 | 10 | 0 | 100% |
| ISchemaNotation | 8 | 1 | 9 | 0 | 100% |
| ISchemaParticle | 8 | 1 | 9 | 0 | 100% |
| ISchemaStringCollection | 2 | 1 | 3 | 0 | 100% |
| ISchemaType | 22 | 2 | 24 | 0 | 100% |
| IXMLAttribute | 2 | 0 | 2 | 0 | 100% |
| IXMLDocument | 11 | 1 | 12 | 0 | 100% |
| IXMLDocument2 | 12 | 1 | 13 | 0 | 100% |
| IXMLElement | 5 | 5 | 10 | 0 | 100% |
| IXMLElement2 | 6 | 5 | 11 | 0 | 100% |
| IXMLElementCollection | 1 | 2 | 3 | 0 | 100% |
| XMLDocument | 0 | 0 | 0 | 0 | - |
| IXMLError | 0 | 1 | 1 | 0 | 100% |
| XMLDOMDocumentEvents | 0 | 2 | 2 | 0 | 100% |
| XMLDOMDocumentEvents_Event | 0 | 0 | 0 | 0 | - |

**主力 native 接口**（DOM 25 + XSL 2 + XMLHTTP/ServerXMLHTTP 3 + IMXWriter 1 + MXNamespaceManager 族 3 + legacy SOM 6 + SAX 族 16 + Schema 族 14 + ISAX 族 10 + IXTLRuntime/IMXSchemaDeclHandler/IXMLError 3）：属性 729（已接 729）、方法 536（已接 536），成员 1265，命中 1265，覆盖率 **100.0%**。

全表 113 接口合计：成员 1265，名字命中 1265，覆盖率 100.0%。

### 7.3 边界与未接面

1. **类/接口覆盖**：全部 30 个真 CoClass 的 ProgID/CLSID 均已 native 拦截；ai/115 §2 全部 113 接口成员名 100% 命中（纯 vtable 的 ISAX*/IMXSchemaDeclHandler/IXTLRuntime/IXMLError 以 C3 的 IDispatch 表面/适配器提供，见第 11 条）。不再落注册表 COM（`C3_MSXML_PREFER_MS=1` 可回退真 COM 对照）。
2. **XPath 子集**：支持 `/` `//` `.` `..` `@` `*` 命名空间前缀（`selectionNamespaces`）、谓词（数字/位置/比较/and/or/not/contains/starts-with/count/name/local-name/text/node/comment/string/number/boolean/concat/substring/normalize-space/string-length），轴 child/descendant(-or-self)/self/parent/ancestor/ancestor-or-self/following-sibling/preceding-sibling/following/preceding/attribute；b966 补 `translate`/`substring-before`/`substring-after`/`sum`/`floor`/`ceiling`/`round`/`namespace-uri` 与 `ancestor-or-self`/`following`/`preceding` 轴，并修正 `string-length`/`normalize-space`/`processing-instruction`/`following-sibling`/`preceding-sibling` 的长度判据（原条件永不命中）；未实现 XPath 全函数库与全部轴组合。
3. **XSLT 子集**：模板/apply-templates/value-of/for-each/if/choose/text/attribute/element/copy/copy-of/comment/processing-instruction/variable/call-template/with-param/number、AVT、output method(xml/html/text)/omit-xml-declaration；b966 补 `xsl:sort`（for-each/apply-templates，data-type=number、order=descending）、`xsl:key`+`key()`、`xsl:include`/`xsl:import`（href 相对样式表文档 url 或 http(s)，import 优先级低于主模板）；未实现 xsl:decimal-format/namespace-alias 与完整模式匹配（match 用 XPath 集合判定）。
4. **事件**：`XMLDOMDocumentEvents` 已接连接点（b964）：DOMDocument 对象实现 `IConnectionPointContainer`/`IConnectionPoint`，源 IID `{3EFAA427-272F-11D2-836F-0000F87A7782}`；`async=True` 时 `readyState` 变化触发 `onreadystatechange`（DID -609），URL 加载触发 `ondataavailable`（DID 198），进 `vb6_CreateEventSink` 的 dispinterface sink。同步加载不发事件（与真 MSXML 一致）。`XMLHTTP.onreadystatechange` 只是可写属性（与真 MSXML 一致，不是 connect point）。
5. **XMLHTTP/ServerXMLHTTP**：b965 起 `responseStream` 返回真实 IStream（`CreateStreamOnHGlobal`，内容为响应体字节；运行时 `vb6_vtUnknown` 已接入 Variant→槽/ToObject/Clear/Copy，`vb6_ComGetObjectProp` 在 `QI(IDispatch)` 失败时回交 IUnknown）；`async=True` 时 `send` 在线程上跑（`doneEvent`/`asyncRunning`），`readyState` 按 1(open)→2(send)→3(headers)→4(done) 变化并触发 `onreadystatechange`（可写对象属性，经 `DISPID_VALUE` 调其默认成员，不是 connect point）；`waitForResponse(timeout)` 等完成事件；`ServerXMLHTTP` 的 `setOption`/`setProxy` 仅存值，TLS 默认 TLS1.2|TLS1.3（回退 TLS1.2）；b967 起自动加 `Accept-Encoding: gzip, deflate`（除非调用方自设）并设 `WINHTTP_OPTION_DECOMPRESSION` 自动解压；进程内 cookie jar（至 64 条，host+path 匹配，解析 Set-Cookie 并自动附 Cookie 头）；b969 起支持 `res://`（`res://C://dir//f.xml` 与 `res:///C:/dir/f.xml`，读本地文件，status=200，responseBody/responseText 可用）。
6. **Schema / XSD 校验**：b971 起 `XMLSchemaCache.validate` 做结构检查、`validateOnParse`/`validate`/`validateNode` 做实例校验，校验引擎为**最小 XSD 子集**：支持全局/内联 complexType、simpleType（restriction 内建 base）、sequence/choice/all（含 minOccurs/maxOccurs、xs:any 占位）、attribute（use=required/prohibited、type）、simpleContent extension/restriction 文本值、内建类型 integer/decimal/float/double/boolean/date/dateTime/time 文本格式、facets length/minLength/maxLength/enumeration/minInclusive/maxInclusive/minExclusive/maxExclusive；不支持：命名空间前缀感知的 type/ref 解析（按 local-name 匹配）、element ref 跨文件/import/include 解析、group/attributeGroup 展开、complexContent 扩展/限制继承、identity constraints （key/keyref/unique 仅暴露对象模型不校验）、pattern 正则校验（仅经 ISchemaSimpleType.patterns 暴露）、totalDigits/fractionDigits/whitespace 校验、xs:list/xs:union。ISchemaItem 若干属性为占位（scope/unhandledAttributes/substitutionGroup/referencedKey 返回 Nothing，final/derivedBy 等返回 0）。
7. **b968 补充/差异**：`IMXNamespaceManager` 原始 vtable 成员（putAllowOverride/getAllowOverride/getDeclaredPrefix/getPrefix）以负 DID 经 IDispatch 暴露（真对象需 QI 到 IMXNamespaceManager 才可调）；`IXMLError` 未接（GetErrorInfo 0/1）；`XMLParser` 的真对象不实现 IDispatch，C3 的成员集合是 C3 约定（真 VB6 无法晚绑定创建它）；legacy `createElement(vType, var1)` 支持 0..6 全部 XMLELEM_TYPE，真对象只接受 0/4/5；`IXMLDocument.url`/`charset` 写与 `IXMLElement.text` 写在真 msxml3 兼容壳上报 DISP_E_PARAMNOTFOUND，C3 正常支持写。
8. **b969 补充**：`DSOControl` 仅实现 IDSOControl 对象模型（无窗口/无数据绑定消费端）；`res://` 只读本地文件（不做主机/UNC 解析）；`XMLHTTP` 的 `res://` 响应头为 `Content-Type: text/xml`。
9. **b970 补充/边界**：SAX 回调走 IDispatch（C3 Implements 类包装器按 DISPID/名字命中）；`ISAXXMLReader`/`ISAX*` 纯 vtable 客户端未接（需 QI 自定义 vtable 对象，不是 IDispatch）；DTDHandler/LexicalHandler/EntityResolver 仅存属性、未发回调；parse 输入为 BSTR XML 文本或 DOMDocument 对象；parseURL 支持本地文件/`res://`/http(s)；未实现 feature/property 语义（getFeature 恒 False、getProperty 返回 Null）。
10. **b971 补充**：`getDeclaration` 按传入 schema 文档节点的 `name` 属性查全局声明（不是实例文档节点）；`schemaLocations` 返回 include/import/redefine 的 schemaLocation 字符串；`ISchemaItemCollection.itemByQName` 的命名空间参数按单 schema targetNamespace 比较；`ISchemaType.isValid(text)` 对 simpleType/builtin 类型做值检查，complexType 恒 True。
11. **b972 补充/边界**：纯 vtable 接口按 C3 的 IDispatch 表面实现：`ISAXAttributes.getLength()/getName(index)`（getName 返回 QName）、`ISAXLocator.getColumnNumber()/getLineNumber()/getPublicId()/getSystemId()`、`ISAXXMLReader`/`ISAXXMLFilter` 的 get*/put* 方法名与属性名共用同一存储；早期绑定（`Dim r As MSXML2.ISAXXMLReader`）的 vtable 直调未提供（真 MSXML 的 LPWSTR/VARIANT 形参在 C3 typelib 直调路径下尚未对齐，仍走 IDispatch 晚绑定）；`IXTLRuntime` 以 DOM 节点方法提供（不做 IXTLRuntime 单独 CoClass）；`IXMLError.GetErrorInfo` 返回 native ParseError 而非 `_xml_error` UDT；`IMXSchemaDeclHandler.schemaElementDecl` 仅由 `XMLSchemaCache.validate` 触发；DOCTYPE 内联子集扫描为最小实现（不解析外部 DTD、不展开实体，实体引用按文本输出，故 startEntity/endEntity 仅在存在 ENTITYREF 节点时触发）；error/ignorableWarning 仅暴露接口（解析器只报 fatalError）。


---

*接口、枚举、类、GUID、DID、参数与默认值均为 msxml3.dll typelib 反射机械导出（2026-12-28，方法同 ai/113）；§4 第 4 条之外的行为差异、§0 ProgID 表均来自本机注册表实测。原始行式 dump：`.build/msxml_enum/msxml_dump.txt`（1860 行）。*
