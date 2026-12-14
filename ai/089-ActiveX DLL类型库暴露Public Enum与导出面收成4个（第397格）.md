# 089 ActiveX DLL 类型库暴露 Public Enum 与导出面收成 4 个（第397格）

- 日期：2026-12-04
- 分支：`dev`，结案提交见文末
- 前置：第396格（`72f14005` / 登记 `0bfee988`，GA `47335892692` 23/23）

## 一、这一格要回答的两个问题

用户检查 C3 生成的 `VBMAN.dll` 时发现两处与真 VB6 不一致：

| # | 现象 | VB6 的实际形状 |
|---|---|---|
| 1 | COM 浏览器里能看到 exposed 的类，**一个枚举类型都没有** | 工程内 `Public Enum` 与 coclass 并列出现在类型库里 |
| 2 | `dumpbin /exports` 有 **5** 项，多一个 `DllMain` | 只有 COM 需要的 4 个：`DllGetClassObject` / `DllCanUnloadNow` / `DllRegisterServer` / `DllUnregisterServer` |

两处都在本格收口。

## 二、先量（改前 / 改后同一套读数）

探针 = `archive\vbman\src\VBMAN.vbp --arch x86 --keep-for-debug`，中间件目录里取产物：

| 读数 | 改前（`.temp/vb397a`） | 改后（`.temp/vb397c`） |
|---|---|---|
| `VBMANLIB.tlb` 大小 | 169,620 | 203,440 |
| 类型库类型数（`tlbprobe`） | 234 | 303 |
| `TKIND_ENUM` 数 | **0** | **69** |
| 导出表 | 5 项，含 `DllMain` | 4 项，无 `DllMain` |

改后逐值抽样（`tlbprobe`）：

```
TYPE 0 kind=enum name=EnumLogLevel
  VAR 0 name=LvInfo value=0
  VAR 1 name=LvWarn value=1
  ...
TYPE ... kind=enum name=UcsAsyncSocketOptionNameEnum
  VAR 0 name=ucsSsoDebug value=1
  VAR 1 name=ucsSsoAcceptConnection value=2
  ...
```

私有枚举不在库里：`Private Enum LongPtr`、`ZipHeaderFlagsEnum`、`EnumTlsMode` 等
均未出现；`Public Enum` 的数量与 `VBMAN.vbp` 实编文件里的 69 个一一对上。

导出表（`dumpbin /exports`）：

```
1  DllCanUnloadNow
2  DllGetClassObject
3  DllRegisterServer
4  DllUnregisterServer
```

## 三、改法

### 3.1 枚举进类型库

1. **符号表记成员清单**（`src/semantics/symbol_table.hpp`）：
   `Symbol` 新增 `std::vector<std::string> enumMemberNames`。
   `visit(EnumDecl&)` pass 1 建 `EnumType` 后把每个成员名按声明顺序挂上去
   （方括号转义名去括号：`[sGoogle]` → `sGoogle`）；值不在这里存 —— pass 2 会按
   模块级 `Const` 重算并回写成员符号，TypeLib 阶段按名回表读 `constIntValue` 才是终值。
2. **TypeLib builder 加 `TKIND_ENUM`**（`src/typelib/typelib_builder.*`）：
   `addEnum()` 用 `ICreateTypeInfo::AddVarDesc` 发 `VAR_CONST + VT_I4`，
   `MEMBERID` 取 `0x40000000 + 序号`。
   这个基数不是猜的：`stdole2.tlb` 的 `LoadPictureConstants` 实测
   `Default=1073741824 / Monochrome=1073741825 / …`，名字表按 memid 索引，
   `GetDocumentation(memid)` 靠它取成员名（C3 自己的 `TypeLibParser::parseEnum` 也这么读）。
   `VARDESC` 与 `VARIANT` 一块堆分配并保存到 `SaveAllChanges` 之后 —— 它们不能挂栈上。
3. **DLL 生成段接线**（`src/driver/detail/driver_codegen_dll_typelib.inc`）：
   在 coclass 循环之前扫全部模块符号表，只收
   `EnumType && !isExternal && !isBuiltin && access != Private`，按名去重后逐个 `addEnum`。
   跳过 builtin 是因为「引用类型库注入的枚举」已经在别人的库里，不能再发一遍；
   跳过 `isExternal` 同理（跨模块注入的副本）。

### 3.2 导出面

`src/driver/driver_link.cpp` 生成的 `activex_dll.def` 删掉 `DllMain` 一行。
`DllMain` 仍由 `dll_entry.c` 定义、仍由 CRT 的 `_DllMainCRTStartup` 调用，
只是不再出现在导出表 —— 删的是导出项，不是入口。

## 四、夹具与闸

新夹具 `tests/b637_dll_enum_exports/`（`EnumShape.vbp` + `CProbe.cls` + `MProbe.bas`）：

- 类模块里的 `Public Enum ProbeMode`（`pmFirst=1 / pmSecond / pmThird`）；
- 标准模块里的 `Public Enum ProbeFlags`（`pfA=1 / pfB=4`）；
- 两处 `Private Enum`（`ProbeHidden` / `HiddenFlags`）作反证；
- 类有一个 `Public Function Mode()`。

新读数 `Test-DllEnumExports`（住在 `tests/tlb_contract.ps1`）把两处钉在同一枚产物上：

1. 编 `--arch x86|x64 --keep-for-debug`，从 `intermediates kept at:` 找 `.tlb`；
2. `tlbprobe` 必须出现 `kind=enum name=ProbeMode`、`name=pmSecond value=2`、
   `kind=enum name=ProbeFlags`、`name=pfB value=4`；
3. 必须不出现 `ProbeHidden` / `phSecret` / `HiddenFlags` / `hfX`；
4. `dumpbin /exports` 的集合必须**逐个等于**那 4 个名字 —— 多一个 `DllMain` 也红。

两条已登记 `tests/run_tests.ps1`：

```
b637_dll_enum_exports_x86  PASS (TypeLib enums + 4 COM exports)
b637_dll_enum_exports_x64  PASS (TypeLib enums + 4 COM exports)
```

本机：

- 探针 x86 / x64 均 rc=0，枚举 2 个、私有 0 个、导出 4 个；
- `archive\vbman\src\VBMAN.vbp --arch x86` rc=0，枚举 69、导出 4；
- 宿主 `tests\run_vbman_test.ps1 -Arch x86 -NoElevate` → `vbman-host:ok=6`（与 396 相同）。

## 五、CI

| 轮 | 运行 | 结果 |
|---|---|---|
| 首推 `f8bf9205` | `47346569248` | 21/23；唯一红项 = shape oracle + `manifest_coverage`，原因都是新夹具 2 份输入未登记（`发码变了 0 / 新增 2`） |
| `-Bless` 后 `91c3ffea` | `47349132735` | **23/23 全绿**；日志里两条 `[DLL-ENUM] … PASS` 分别在 vbp #10 / #11 |

manifest 登记：数据行 1180 → **1182**（改写 0 / 新增 2 / 退场 0），
`K1..K3 sets equal (inputs=1182 [.vbp=486 .bas=696])`。

## 六、仍然留着的口子

- `Enum` 没写 `Public`/`Private` 时按 Public 处理（VB6 的默认可见性）；
  若真 VB6 在某个上下文按 Private 处理，会多发一个类型。
- 成员名回表用的是 `lookupLocalByKind`；方括号别名若因重名没能建立，
  该成员的值会退回 0（名字仍在库里）。
- 枚举参与方法签名时仍按既有 `Vb6Type::Long → VT_I4` 映射，没有发
  `VT_USERDEFINED + hreftype` 指回枚举类型 —— 本格只解决「枚举类型本身不可见」。
- 枚举值按 32 位 `Long` 写入 `VARIANT.lVal`；超出 `int32` 的字面量会被截断。

## 七、提交

- 代码 + 夹具 + 闸：`f8bf9205`
- manifest 登记：`91c3ffea`
- 文档：见 `git log -- ai/089`
