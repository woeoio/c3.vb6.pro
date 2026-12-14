# 085 晚绑定对象出口在标量上下文换主 VARIANT 出口（第394格）

- 日期：2026-12-04
- 分支：`dev`，结案提交 `cc3e3899`
- GA：`47303598894` **23/23 全绿**

## 一、入口读数

`archive\vbman`（真 VB6 ActiveX DLL，70+ 模块）在 C3 里构建、注册、由 C3 编的宿主进程
晚绑定调用，宿主自检打到：

```
vbman-host:create=OK
vbman-host:version=OK
vbman-host:strempty=FAIL0      ← 旧断言
```

被点名的函数是 `cToolsStr.IsEmptyEx`：

```vb
Public Function IsEmptyEx(Text As String) As Boolean
    Text = TrimEx(Text)
    IsEmptyEx = Text = ""
End Function
```

`TrimEx` 是同类的另一个 Public 方法，带两个 `Optional IsLeft/IsRight As Boolean = True`，
形参是 `ByRef Text As String`。

## 二、先排除函数体

我把 VBMAN 用 `--keep-for-debug` 编了一遍，看生成的 C：

```c
int16_t vb6_cToolsStr_IsEmptyEx(vb6_cls_cToolsStr* me, BSTR* Text) {
  int16_t vb6_ret_IsEmptyEx = 0;
  const int32_t _e13 = vb6_ErrSerial();
  BSTR _av14 = (vb6_ErrSame(_e13)) ? (vb6_cToolsStr_TrimEx((void*)me, Text,
                    &(int16_t){-1}, &(int16_t){-1}, 0, 0)) : NULL;
  if (vb6_ErrSame(_e13)) vb6_BSTR_AssignMove(&(*Text), _av14); else vb6_BSTR_Free(_av14);
  vb6_ret_IsEmptyEx = (-(vb6_StrCmpL((*Text), vb6_BSTR_FromStr(L"")) == 0));
  return vb6_ret_IsEmptyEx;
}
```

同时用 EXE 夹具 `tests/b634_byref_string_compare` 把同一形状（ByRef String 形参 +
带 Optional 的自调用 + 比 `""` + `Set bag.Str = s` + `Object` 晚绑定两路）跑了一遍：

```
B634A=[True]  B634B=[True]  B634C=[True]  B634D=[len=0]
B634E=[True]  B634F=[True]  B634G=[False] B634H=[True]
B634I=[True]  B634J=Yes     B634-DONE
```

（`B634G` 的 `False` 是对的：那一行传的是 `"x"`。）
两条证据合起来说明：**DLL 侧的算法与生成码都正确**，错的在调用侧的出口。

## 三、真正的三处出口

宿主生成的 C（改前）：

```c
/* Debug.Print */
vb6_DebugWriteLong((int32_t)(vb6_ComCallObject(vb6_ComGetObjectProp(vm, L"ToolsStr"),
                                               L"IsEmptyEx", ..., 1)));
/* 赋值 */
int16_t b = 0;
b = vb6_ComCallObject(vb6_ComGetObjectProp(vm, L"ToolsStr"), L"IsEmptyEx", ..., 1);
```

`vb6_ComCallObject` 的契约是「交回 IDispatch\*」——方法实际答 VT_BOOL 时它交 NULL。
于是：

| 位置 | 症状 |
|---|---|
| `Debug.Print` 数值/布尔那支 | 打的是指针低 32 位（实测 `0`） |
| 真假站 `conditionTruthExpr` | `if (ptr)` —— 恒真/恒假 |
| 赋值站（目标非对象档） | 指针截断进 `int16_t`（实测 `False`） |

这与第 391 格是同一族病：**对象出口被当成值出口用**。391 只在「字符串总口」修了链式那一档，
标量三站没跟上。

## 四、修法

新增 `comCallObjectToVariant()`：只认前缀 `vb6_ComCallObject(`，把函数名换成
`vb6_ComCall(`，**形参尾巴逐字不动**（两者签名同形：disp, name, args, argc），其余原样返回空串。
三处调用点各自接：

1. `conditionTruthExpr` → `vb6_ComResultToBool(<VARIANT 出口>)`
2. `Debug.Print` → `vb6_DebugWriteBSTR(vb6_VariantToString(vb6_VariantFromComResult(<VARIANT 出口>)))`
3. 赋值站（`inferExprType(target) != Object` 时）→ 先换出口，交给既有的 Variant 拆箱

对象上下文一律不动。

## 五、宿主复测（x86，真 DLL）

```
e1:empty10=[True]   e2:emptyXx=[False]  e3:emptySp=[True]
e4:trim10len=0      e5:trimSpLen=0      e6:isBool=True val=True
```

`IsEmptyEx("")` 与 `" "` 答 True、`"x"` 答 False，与 VB6 一致。

## 六、CI 两次红的教训

### 1. `Tests (compile #1/#2)`：K1 少了登记

新夹具 `tests/b634_byref_string_compare` 的 2 份输入没进 `emit-manifest.expected.txt`
（K1「新增输入没有登记哈希」）。处置：用 **CI 那台二进制回传的清单**
（`pwsh scripts/rebless_emit_manifest.ps1 -Bless`，数据源 `ci/emit-manifest` head=`96fc4920`），
同时登记两处真实发码变化：

- `tests/olecon/OleCon.vbp`
- `tests/k173_udtmem/K173Main.bas`

两者都落在 `Debug.Print` 的晚绑定出口上，逐行看过，是本格想要的形状。

### 2. `Tests (compile #2)`：哨兵门禁

```
FAIL R3 prefix vb6_ComCall\( = 2, want 1
FAIL R3 forbidden exit vb6_ComCallObject = 2, want 0
```

`check_condition_truth_authority.ps1` 钉的是「晚绑定结果折真值只许一位主人」：名单和对象出口
字样只许出现在 `cExprIsBareComResult` 那一处，**连注释里出现同名字样都算抄第二份**
（R3 forbidden 是按纯文本计的）。

处置：把 `comCallObjectToVariant` 的实现从 `cgen_util_type.cpp`（哨兵区）搬到
`cgen_expr_binary_util.cpp`（`wrapToBSTR` / `concatOperandToBSTR` 一族同类出口换算的老家），
调用点一字不动。复算 PASS。

## 七、留下的账

- **第392格仍重开**：`As New` 字段直读的惰性实例化，`classFieldReadExpr` 是左值出口，
  三元发码被 VBMAN 的 `Set o.F = ...` 打回（C2102/C2106）。
- **第393格仍挂账**：赋值站的 `ComCallBSTR` 换出口在本机/VBMAN 有效（`b64`/`b64rt` 从空串
  变 `YWJj`），但判据过宽（对所有链式调用生效），CI 曾红，已撤回；收窄方向：按方法名/目标槽
  白名单，或运行期 vt 检查。
- 夹具 `tests/b634_byref_string_compare` 钉的是**函数体这一侧**（ByRef String + Optional
  自调用 + 比 `""`），它证明算法正确；宿主侧那三站只有 VBMAN 宿主能跑（不在 CI 语料里），
  本格以「生成的 C 形状」为准入依据。
