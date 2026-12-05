# 096-VBA 换行常量必须发 BSTR（第403格附）

## 1. 现象

VBMAN 的 `cJson.Decode("{""a"":42}")` 一进 `ToolsJsonVba.ParseJson` 就 `0xC0000005`，
宿主与 `cscript` 两路都崩，且崩点随输入变化（`""`、`"{}"` 都崩）。

## 2. 定位

在 `ParseJson` 入口与各段之间插 `Debug.Print` 标记，崩溃卡在：

```vb
JsonString = VBA.Replace(VBA.Replace(VBA.Replace(JsonString, VBA.vbCr, ""), VBA.vbLf, ""), VBA.vbTab, "")
```

对应生成码：

```c
vb6_BSTR_Assign(&JsonString,
    vb6_Replace(vb6_Replace(vb6_Replace(JsonString, 13, _own_1, 1, -1, 0),
                            10, vb6_BSTR_FromStr(L""), 1, -1, 0),
                9, vb6_BSTR_FromStr(L""), 1, -1, 0));
```

`vb6_Replace` 的第 2 位形参是 `BSTR`，这里传的是整数 `13/10/9` —— C 侧把 13 当指针，
进 `vb6_BSTR_Len` 读 `((int32_t*)13)[-1]` ⇒ `0xC0000005`。

## 3. 根因

`cgen_expr_member_precheck.inc` 的 `vbaConsts` 表把 `VBA.vbCr / VBA.vbLf / VBA.vbTab`
内联成 `"13" / "10" / "9"`。而裸名 `vbCr / vbLf / vbTab`（`cgen_expr_ident_dispatch.inc`）
发的是 `vb6_BSTR_FromStr(L"\r")` 等 —— 同一个 VB 常量两条口径，限定写法那条错。

VB6 里它们本来就是 **String**（`Chr(13)` 那族），`vbCrLf` 一直是按串发的，只有这三枚被
当成整数。

## 4. 修复

```cpp
{"vbcr", "vb6_BSTR_FromStr(L\"\\r\")"},
{"vblf", "vb6_BSTR_FromStr(L\"\\n\")"},
{"vbtab", "vb6_BSTR_FromStr(L\"\\t\")"},
```

与裸名口径对齐；`vbEmpty/vbNull/VarType` 那族仍是整数（它们本来就是 Integer）。

## 5. 验证

- `cscript` 直调：`vm.Json.Decode("{""a"":42}")` 返回 `cJson`，`RootItem.Item("a") = 42`。
- VBMAN 宿主新增两条真读数：
  - `vbman-host:vbcr=OK` —— `VBA.Replace("a" & VBA.vbCr & "b", VBA.vbCr, "|") = "a|b"`；
  - `vbman-host:json=OK` —— `Decode` 后取回 42。
  - `run_vbman_test.ps1 -Arch x86 -Expect 'vbman-host:ok=13'` PASS，`ok=11 → 13`。
- 夹具 `tests/b642_qualified_type_shadow` 增补 `b642:vbcr=[a|b]`，随同一工程进常规套件。

## 6. 顺带发现（未修）

VBMAN 宿主里 `jj.RootItem.Item("a") = 42` 判 **False**（值打印出来是 `42`）。VB6 语义
`"42" = 42` 为 True（字符串与数值比较按数值），C3 这里按文本比。本条断言暂改为
`CStr(...) = "42"`，只钉解析结果；Variant 字符串×数值比较是另一格。
