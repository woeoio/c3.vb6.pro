# vbmanhandoff —— VBMAN / C3 进度交接

> 用途：新会话开工前先读这一份，不用回翻长会话。
> 最后更新：2026-12-06（第 408 格：DI 桩五枚 + CVar 出口 + CVar 值装箱）

---

## 0. 一句话现状

C3（VB6 → C 编译器）正在攻坚 **`archive\vbman`（真实 VB6 ActiveX DLL）**：
目标是由 C3 构建出可注册、可被外部工程晚绑定调用的 32 位 ActiveX DLL。

最近七格（394 / 395 / 392 重开 / 396 / 397 / 398 / 399）都已结案：

| 项 | 值 |
|---|---|
| 最近全绿 GA | **`47444863417` = 23/23**（提交 `9b45d6dc`，含第 402 格裸 Enum 语义） |
| 代码提交 | `f8bf9205`（397）、`703d8277`（398）、`e038e1fd`（399：枚举签名保真） |
| 夹具/闸 | `d20c3805`（`b639_dll_enum_signature` + `Test-DllEnumSignature`） |
| 宿主覆盖 | `2ba3630e`（`run_host.bas` +3 条读数，`ok=6→9`）；`1eb483d6`（`tests/vbman_e2e.ps1`） |
| 登记提交 | `91c3ffea`（397 manifest）、`931da769`（398 manifest）、`77392879`（399 b639） |
| HEAD | `1eb483d6`（文档随后） |
| 分支 / 远端 | `dev` / `github` = `fxl447098457/c3test`（**只推 github**） |

---

## 1. 环境

| 项 | 值 |
|---|---|
| 仓库 | `C:\Users\Administrator\Documents\c3.vb6.pro` |
| 编译器产物 | `.build\C3.exe` |
| VS2019 | `D:\Program Files (x86)\Microsoft Visual Studio\2019\Community` |
| `C3_VCVARSALL` | `…\VC\Auxiliary\Build\vcvarsall.bat`（跑 `run_tests.ps1` 才需要） |
| VB6Mini | `C:\Program Files (x86)\VB6Mini\bin\VB6.EXE`（探针 `/make`，读数落文件） |
| GH CLI | `D:\Program Files\GitHub CLI\gh.exe`，调用前设：<br>`$env:LOCALAPPDATA='C:\Users\Administrator\AppData\Local'; $env:APPDATA='C:\Users\Administrator\AppData\Roaming'` |
| VBMAN 宿主 | `tests\run_vbman_test.ps1`，`-Arch x86 -KeepWork`；默认期望 `vbman-host:ok=14` |

---

## 2. 构建与验证流程（按顺序）

### 2.1 改 `.inc` / 枚举 / 头布局 → 先顶 PCH

```powershell
Get-ChildItem '.build' -Recurse -Filter cmake_pch.hxx | ForEach-Object { $_.LastWriteTime = Get-Date }
Get-ChildItem 'src\driver' -Recurse -Filter '*.cpp' | ForEach-Object { $_.LastWriteTime = Get-Date }
cmd /c build.bat
```

验收：日志以 `[1/N] … cmake_pch.cxx.obj` 开头，结尾 `Linking CXX executable C3.exe`。

失败指纹（按这个先怀疑构建不同步，别当业务 bug）：

| 症状 | 含义 |
|---|---|
| `error C2039: "xxx": 不是 CCodeGen 的成员` | 只改 `.inc`，PCH 还是旧的 |
| 生成 C 里 `error C2043: 非法 break` | core 与 cgen 的枚举/布局不一致 |
| `--emit-c` 直接 `0xC0000005` | driver 按旧布局链接新库 |

### 2.2 单份探针（本机唯一的编译验证）

```powershell
& '.\.build\C3.exe' '<vbp>' --output-dir '.temp\<新目录>' --arch x64
& '.\.build\C3.exe' '<vbp>' --output-dir '.temp\<新目录x86>' --arch x86
```

**不要在本机跑全量测试套**（内存冲到 15.3G）。全量矩阵交给 GA。

### 2.3 真实回归闸：先编 VBMAN

改发码形状后，**提交前**至少编一次：

```powershell
& '.\.build\C3.exe' 'archive\vbman\src\VBMAN.vbp' --output-dir '.temp\vbxxx' --arch x86
# rc=0 才算过；rc=1 看 <output-dir>\c3-error.log 的 error C 行
```

这条闸拦下过两次事故（`Set o.F = …` 的左值 C2102/C2106；第392格第一版）。

### 2.4 推 `dev` → 自动 GA

```powershell
gh run list --workflow ci.yml --limit 1 --json databaseId,status,headSha
```

- **push 即自动触发，别手动 `gh workflow run`**（会并发、互相取消）。
- 轮询 >60 s 时用 `command_id` 续等，**绝不重跑**；`yield_time_ms` 上限 60000。
- 23 个作业；`gh run view <id> --json jobs` 看红项。

### 2.5 shape oracle（Emit manifest）红了怎么办

新夹具必然先红（K1「新增输入没有登记哈希」）。这是预期，不是回归。处置：

```powershell
$env:ProgramFiles='C:\Program Files'; ${env:ProgramFiles(x86)}='C:\Program Files (x86)'
pwsh scripts\rebless_emit_manifest.ps1          # 只看
pwsh scripts\rebless_emit_manifest.ps1 -Bless   # 从 CI 回传的 ci/emit-manifest 登记
```

登记完复算应打印 `K1..K3 … sets equal`，然后提交 `emit-manifest.expected.txt` 再推一次。

> **坑（2026-12-04 实测）**：本机 shell 的 `env:ProgramFiles` 为空，
> `emit_manifest.ps1:175` 的 vswhere 查找会 `Join-Path` 报 null。所以**本地全量清单不可用**，
> 必须走 CI 回传清单。那两行 env 设置是绕开它的最小手段。

---

## 3. 硬约束（违反就要返工）

1. **指针/句柄一律 `LongPtr`（`intptr_t`），不许 `Long`**；夹具不要断言这类值的 `TypeName`，
   改钉「非零 / 等值 / 能回传」。
2. **每个修复必须落回归夹具并登记**（`tests/**/*.vbp` 必须出现在 `tests/run_tests.ps1` 里，
   `scripts/check_vbp_fixture_census.ps1` 会查）。
3. **判据落在总口**（`wrapToBSTR`、赋值站、条件真假站），不要在单条语句上打补丁。
   第 391 格教训：`&` 拼接绕过赋值站。
4. **`classFieldReadExpr` 是左值+右值共用出口**：任何三元/函数形态都会破坏 `Set o.F = x`
   （C2102/C2106）。右值专用逻辑必须走 `lazyAsNew` 参数 + `memberLvalue_` 让位。
5. **`condition_truth_authority` 门禁按纯文本计数**：在 `cgen_util_type.cpp` 里连注释出现
   `vb6_ComCallObject` 都算「抄第二份名单」。出口换算实现放 `cgen_expr_binary_util.cpp`。
6. **`tests/run_tests.ps1` 必须 UTF-8 with BOM**。用 `[IO.File]::WriteAllText` 写回时
   必须显式传 `New-Object Text.UTF8Encoding($true)`，否则 CI 的 PS5.1 按 ANSI 读 → H5/H7 红，
   而本机 pwsh 7 全绿。
7. 夹具规范：只看 stdout ⇒ 一律 `Debug.Print`；`.bas`/`.cls` 必须 **CRLF + ASCII**。
8. 像素门禁永不放松，不许 SKIP；探针只放 `.temp/`。
9. 多段 commit message 写文件再 `git commit -F`（绝对路径）；`[bless-emit]` 单独一行。
10. `archive\vbman` 下会留 `*.log`（宿主跑批产物，未跟踪），**别误提交**。

---

## 4. 最近完成的刀（391–397）

| 格 | 内容 | 状态 / 证据 |
|---|---|---|
| 391 | 链式晚绑定的字符串总口（`o.Prop.Method()` 的 BSTR 结果） | 结案；夹具 `b633_chain_late_str` |
| 392 | **As New 字段右值惰性实例化**（重开结案） | 结案 `36a0aec3`；夹具 `b635_asnew_field_rvalue`；doc `ai/087` |
| 393 | 赋值站 `ComCallBSTR` 换出口 | **作废**：其病由 394/395 的通用出口消化 |
| 394 | 对象出口在标量/真假/赋值位换主 VARIANT 出口 | 结案 `cc3e3899`；夹具 `b634_byref_string_compare`；doc `ai/085` |
| 395 | 字符串赋值站 + 实参打包同样换出口 | 结案 `2ff50fd0`；doc `ai/086` |
| 396 | **With 站 + 右值读点的 As New 惰性实例化** | 结案 `72f14005`；夹具 `b636_with_asnew_field`；doc `ai/088`；GA `47335892692` |
| 397 | **ActiveX DLL 类型库暴露 Public Enum；导出面收成 VB6 的 4 个** | 结案 `f8bf9205` / 登记 `91c3ffea`；夹具 `b637_dll_enum_exports`；doc `ai/089`；GA `47349132735` |

### 392 的设计要点（后续最容易被踩）

- `classFieldReadExpr(..., bool lazyAsNew = false)`：默认裸读；
- 只有三个**只读**站点传 `true`：`cgen_expr_member_class_fallback.inc` ×2、
  `cgen_expr_member_voidptr_com.inc` ×1；
- `memberLvalue_` 在 `visit(SetStmt&)` / `visit(AssignmentStmt&)` 入口用 RAII 置位，
  函数见到即退回裸读；
- 目标类名走 driver 预扫描表 `classNewFieldMap`，查法 `classFieldNewTarget()`，
  与 `classFieldKind` 同一把尺子（原名 / `m_` 前缀）。

### 通用出口改写（394/395 的机制）

`comCallObjectToVariant()`：只认前缀 `vb6_ComCallObject(`，把函数名换成 `vb6_ComCall(`，
**形参尾巴逐字不动**。调用点：

1. `conditionTruthExpr` → `vb6_ComResultToBool(<VARIANT 出口>)`
2. `Debug.Print` 数值/布尔支 → `DebugWriteBSTR(VariantToString(VariantFromComResult(...)))`
3. 赋值站（非对象目标）→ 交给既有 Variant 拆箱
4. String 赋值提前分支（`lateBstrCom99_`）→ `CStrStrict(VariantFromComResult(ComCall(...)))`
5. `ComPackValue` 打包 → `ComPackValue(VariantFromComResult(ComCall(...)))`；**对象位不动**

---

## 5. VBMAN 宿主当前读数（x86，真 DLL）

```
vbman-host:begin
create=OK            version=OK
e1 empty10=[True]    e2 emptyXx=[False]   e3 emptySp=[True]
e4 trim10len=0       e5 trimSpLen=0       e6 isBool=True val=True
b64=OK               strempty=OK          b64rt=OK
create2=OK           ok=9                 end
```

`b64` = `ToolsBase64.Encode("abc") = "YWJj"`；`b64rt` = `Decode(Encode("hello")) = "hello"`。

---

## 6. 下一步候选（优先级从上到下）

1. **~~裸 `Enum` 的默认可见性~~**：第 402 格已结案（`a9fec687` 代码、`9b45d6dc` manifest）。
   真 VB6 实测：`.cls` 裸 `Enum` = Public（进库）；`.bas` 裸 `Enum` = Private
   （作为 `Public` 过程返回类型直接编译报错）。C3 现在按模块类型归一裸 `Enum`，
   显式 `Public` 不受影响；`b637` 已加反向针脚 `BareHidden`。
2. **record 面**：VBMAN 类型表 274/274 与真 VB6 逐项相同
   （coclass 97 / dispinterface 117 / enum 55 / record 5）。
4. **~~外部 COM As New 字段的普通右值读点~~**：第 401 格已结案（`46983752` 代码、
   `b797fc1f` manifest），`x = h.Dic` / `h.Dic.Count` 现在每个读点惰性构造。
5. **VBMAN 行为覆盖面**：`cVBMAN` 有 ~35 个 `Public Xxx As New cXxx` 成员，
   可逐个读写，把宿主 `ok` 从 9 往上推（每条断言都要真读数，不许"能跑就算"）。
6. **b633 的第二路 `C633B`**：第 391 格落地时被移除，备注「独立缺陷」，需重开探针确认。

---

## 7. 关键文件

**文档**
- `ai/083-链式晚绑定的结果出档与字符串总口（第391格）.md`
- `ai/084-AsNew字段直读的惰性实例化（第392格，进行中）.md`（含作废说明，历史价值）
- `ai/085-晚绑定对象出口在标量上下文换主VARIANT出口（第394格）.md`
- `ai/086-字符串赋值站与实参站的晚绑定结果出口（第395格）.md`
- `ai/087-AsNew字段在右值读点惰性实例化（第392格重开结案）.md`
- `ai/088-With站与右值读点的AsNew惰性实例化（第396格）.md`
- `ai/089-ActiveX DLL类型库暴露Public Enum与导出面收成4个（第397格）.md`
- `ai/090-With接收者的AsNew字段与外部COM惰性构造（第398格）.md`
- `ai/091-枚举参与方法签名的类型保真（第399格）.md`
- `ai/092-类型库枚举按VB6暴露口径收敛（第400格）.md` ← 最新

**代码**
- `src/backend/expr/cgen_expr_binary_util.cpp`：`comCallObjectToVariant`、`wrapToBSTR`、`concatOperandToBSTR`
- `src/backend/cgen_util_type.cpp`：`classFieldReadExpr`、`conditionTruthExpr`、`cExprIsBareComResult`
- `src/backend/detail/stmt/cgen_assign_value_sem.inc`：`lateBstrCom99_` 支
- `src/backend/cgen_util_com.cpp`：`comPackExpr`（`ComPackValue` 档）
- `src/backend/detail/util/cgen_api.inc`：`classFieldKind` / `classFieldNewTarget`
- `src/backend/detail/expr/cgen_expr_member_class_fallback.inc`、`cgen_expr_member_voidptr_com.inc`
- `src/driver/detail/driver_codegen_fieldkind_scan.inc`：`classNewFieldMap` 建表
- `src/backend/stmt/cgen_setlet.cpp`、`cgen_assign.cpp`：`memberLvalue_` 只在目标表达式前后置位
- `src/typelib/typelib_builder.cpp` / `.hpp`：`addEnum`（`TKIND_ENUM` + `VAR_CONST + VT_I4`）
- `src/driver/detail/driver_codegen_dll_typelib.inc`：扫 Public Enum 并接线 `addEnum`
- `src/semantics/symbol_table.hpp`：`Symbol::enumMemberNames`
- `src/driver/driver_link.cpp`：`activex_dll.def` 只留 4 个 COM 导出

**夹具**
- `tests/b633_chain_late_str/`（链式晚绑定字符串）
- `tests/b634_byref_string_compare/`（ByRef String + Optional 自调用 + 比 `""`）
- `tests/b635_asnew_field_rvalue/`（As New 右值惰性实例化，7 针脚，双架构）
- `tests/b636_with_asnew_field/`（With 站 + 右值读点，8 针脚，双架构）
- `tests/b637_dll_enum_exports/`（Public Enum 进 TypeLib + Private 不出现 + 导出面 4 个，双架构）
- `tests/b638_with_receiver_asnew/`（With 接收者的 As New 变量/字段/外部 COM 字段 + 借用不放手的终止计数，11 针脚双架构）
- `tests/b639_dll_enum_signature/`（枚举形参/返回值 → `VT_USERDEFINED`，闸 `Test-DllEnumSignature`，双架构）
- `tests/vbman_e2e.ps1`（一条命令：生成编译 → regsvr32 → 外部 32 位 cscript 调用 → 注销；连跑两遍均 PASS）
- `tests/vbman_host/run_host.bas`（宿主自检，当前 `ok=14`）

**脚本**
- `scripts/check_condition_truth_authority.ps1`（哨兵门禁）
- `scripts/rebless_emit_manifest.ps1`（`-Bless` 从 CI 清单登记）
- `scripts/check_vbp_fixture_census.ps1`（夹具必须登记）
- `tests/run_vbman_test.ps1`（`-Arch x86 -KeepWork -Expect …`）

---

## 8. 新会话开场句（可直接粘贴）

> 继续 `C:\Users\Administrator\Documents\c3.vb6.pro` 的 C3 刀工作。先读 `vbmanhandoff.md`。
> 上一格是第 404 格（`Byte()` 数组形参的晚绑定往返 + Byte 比较的 VT_UI1 档，见 `ai/099`）。
> 下一刀可做「枚举参与方法签名的类型保真」或「默认可见性的 Enum」；探针放 `.temp/`，
> 改完先编 `archive\vbman\src\VBMAN.vbp` 验证，再落夹具、登记 manifest、推 `github dev`。

---

## 9. 变更记录

| 日期 | 变更 |
|---|---|
| 2026-12-04 | 建立本文件：第 392 格结案后的完整交接（环境 / 流程 / 约束 / 已完成 / 下一步 / 文件） |
| 2026-12-04 | 第 396 格结案：With 站 lazyAsNew=true；左值档下移到目标表达式；新增 b636 夹具与 ai/088 |
| 2026-12-04 | 第 397 格结案：Public Enum 发 `TKIND_ENUM`（VBMAN 69 个）；`.def` 去掉 `DllMain`；新增 b637 夹具与 ai/089 |
| 2026-12-04 | 第 398 格结案：With 接收者的 As New 字段借用不误退；外部 COM As New 字段补惰性构造；b638；并实测 DLL 生成/编译/regsvr32 注册/外部 cscript 调用全通 |
| 2026-12-05 | 第 399 格：枚举参与方法签名发 `VT_USERDEFINED + hreftype`（探针与 VBMAN 均读回枚举名）；新增 ai/091；补 `b639` 闸并登记 manifest |
| 2026-12-05 | VBMAN 宿主覆盖面：补 `TrimEx` / 空格 `IsEmptyEx` / `Decode` 三条真读数，`ok=6→9`；第403格再补 `Collection.Count` / `ToolsMath.Ceil`，`ok=9→11`；第403格附补 `VBA.vbCr` 的 `Replace` 与 `cJson.Decode`，`ok=11→13` |
| 2026-12-05 | 第403格附2：Variant/字符串×数值比较按 VB6 隐式转数（`b643` 11 条真机读数） |
| 2026-12-05 | 第403格附3：ActiveX DLL 数组返回值按 VT_ARRAY 导出 + 值语境晚绑定走主 VARIANT 出口（`utf8=OK`，`ok=14`） |
| 2026-12-05 | 新增 `tests/vbman_e2e.ps1`：把「生成编译 → 注册 → 外部 cscript 调用 → 注销」固化成一条可复跑命令 |
| 2026-12-05 | 第404格：DLL 桩数组形参取槽不重转 + `unsigned char*` 装箱档 + Byte 比较补 `VT_UI1`（`findbyte=OK`、`typedarr=OK`，`ok=18`）；接收方向补 `vb6_ArrayAssignFromComResult`；新增 `check_dll_array_param_dispatch.ps1`（R1-R7） |
| 2026-12-05 | 第405格：Variant 值当接收者的晚绑定续链（`ctx.Request.QueryString` 一族 C2039）；夹具 `b645_variant_member_chain`；`scripts/run_vbman_demo_matrix.ps1` + `tests/vbman_demo_baseline.json` 把 gitcode vbman-demo 全部 49 个工程纳入 CI（每日 02:00 UTC），本机基线通过 35 |
| 2026-12-06 | 第406格：裸控件 `List.AddItem <Variant>` 与 With 路径同口径折 BSTR（json3/json5 的 C2172）；夹具 `b646_list_additem_variant`（修前红/修后 x64·x86 绿） |
| 2026-12-06 | 第407格：`FileAttr` 补可选参缺省、Currency/Date 事件形参走 `vb6_VariantToDouble`、`Format(<Variant 表达式>)` 不再二次装箱；夹具 `b667`/`b668`；`ZipArchive\basic` 转绿，`vbzip` 只剩链接缺桩 |
| 2026-12-06 | 第408格：补 5 枚 `vb6_di_*` 手写桩、`vb6_CVar` 走 `vb6_VariantFromValue`、`isVariantValueText` 修正 CVar 值当 BSTR 装箱；`ZipArchive\vbzip` 由 9 条错转 rc=0 |
| 2026-12-06 | 第415格：HttpServer\bs 经 VB6 真机确认上游不可编译（Insts.bas 未进工程等），矩阵支持 aseline.exclude 并排除该工程；VBMAN 48/48 PASS、回归 0（run 47654330287） |
