# 090 With 接收者的 As New 字段：借来的载体不许放手 + 外部 COM 字段补惰性构造（第398格）

- 日期：2026-12-04
- 分支：`dev`，结案提交见文末
- 前置：第397格（`f8bf9205` / 登记 `91c3ffea`，GA `47349132735` 23/23）

## 一、这一格要回答的问题

`ai/088` §5 留了一条口子：「`With o` 的**接收者本身**是 `As New` 变量（不是字段）时，
`_vb6_with_0 = o` 仍是裸读」。按这句去探针，先量到的是**同一族里更硬的一枚**：

1. `With h.Inner`（`Public Inner As New <工程类>` 的**字段**）—— 接收者读点已经是
   第396格的三元惰性构造：
   `(vb6_cls_X*)(h->Inner ? h->Inner : (h->Inner = (void*)vb6_cls_X_New()))`。
   但块尾的「自有载体放手」判据是**文本里出现过 `vb6_cls_X_New()`**，于是把这条三元
   当成 `With New X` 自己造的对象，在 `End With` 处 `vb6_cls_X_Release` 掉 ——
   **退的是字段主人那一枚**，字段指针留成悬空。
2. `With h.Dic`（`Public Dic As New Dictionary`，外部 COM 类）—— 字段读点没有三元
   （`classNewFieldMap_` 只收工程类字段），发的是裸取值 `(void*)h->Dic`，
   首次使用拿到 NULL，体内每一档属性全部落 `not found` / 424。

裸 `As New` **变量**（模块级 / 局部 / 跨模块 `Public`）实测本来就有标识符读路的
`if (!x) x = ...` 守卫，问题只出在**字段**这一侧。

## 二、改前读数（.temp/k398，x64）

```
[G]11 [L]22 [M]33 [C]1 [S]44 [H]55 [N]93 [HD](空) [D]1 [A]abc [ST]77 [WE]88 [NEW]99
```

- `[N]93`：`With h.Inner` 块尾误放手后，紧随的嵌套 `With .Inner` 读到已释放内存
  （正确值应为 66）；`[HD]` 一档在 `With h.Dic` 上直接拿 NULL 接收者。
- 发出的 C 里同时存在：
  `if (_vb6_with_6) vb6_cls_CThing_Release(_vb6_with_6);`（借用却被放手）
  与 `void* _vb6_with_7 = (void*)h->Dic;`（无守卫）。

## 三、改法

1. **借来的载体不许放手**（`src/backend/stmt/cgen_with.cpp`）
   `withClassCarrier135` 的 `isNew135` 加一条：读点文本里含 `?` 就不算自有载体。
   `With New X` 的发码是 `(vb6_cls_X*)(vb6_cls_X_New())`，没有条件式；三元只可能来自
   「字段读点的惰性构造」，那一枚归字段主人。
2. **外部 COM 的 As New 字段**（`driver_codegen_fieldkind_scan.inc`、`cgen_api.inc`、
   `cgen_state.inc`、`driver_codegen_module_loop.inc`、`cgen_with.cpp`）
   预扫描同一趟另运一张「类 → 外部 COM As New 字段 → COM 类型名」表（`classComNewFieldMap`）；
   `With <对象>.<字段>` 的接收者若是这张表里的字段且读点没有 `?`，在临时量之前补
   `if (!h->Dic) h->Dic = <comNewObjectExpr>;`（CLSID/ProgID 三档仍交既有出口）。

## 四、改后读数

`.temp/k398`（x64）：`[N]66`、`[HD]1`，其余不变；`With New` 仍只在块尾放手一次。

夹具 `tests/b638_with_receiver_asnew/`（11 条针脚，x86/x64 双架构）：

```
B638A=[11]  模块级 As New 变量作接收者
B638B=[22]  局部 As New 变量
B638C=[44]  跨模块 Public As New 变量
B638D=[33]  类内裸名 As New 字段
B638E=[55]  工程类 As New 字段（成员访问）
B638F=[0]   Class_Terminate 计数：块尾没有误放手
B638G=[66]  嵌套 With 同一枚字段
B638H=[0]   仍未误放手
B638I=[1]   外部 COM As New 字段（Dictionary）
B638J=[99]  With New 正常
B638K=[1]   With New 的载体块尾放手一次
B638-DONE
```

「没有误放手」用 `Class_Terminate` 计数钉住，不靠读已释放内存。

## 五、ActiveX DLL 生成 / 编译 / 注册 / 外部调用（本轮实测）

| 步骤 | 读数 |
|---|---|
| C3 编译 `archive\vbman\src\VBMAN.vbp --arch x86` | PASS，`VBMAN.dll` 3,212,800 字节 |
| `regsvr32 /s`（SysWOW64） | 成功 |
| `HKLM\Software\Classes\Wow6432Node\CLSID\{105EC14F-71FE-4C86-905E-C14F71FE1C86}` | 默认值 `VBMANLIB.cVBMAN`；`InprocServer32` → DLL，`ThreadingModel=Apartment` |
| 同上 `\TypeLib` | `{B6A01703-B24C-4CB3-B6A0-1703B24CECB3}`；`TypeLib\...\1.0\409\win32` → DLL |
| `HKCR\VBMANLIB.cVBMAN\CLSID` | 同一 CLSID |
| 外部程序（32 位 `cscript.exe`，非 C3 产物） | `CreateObject("VBMANLIB.cVBMAN")` = True；`ToolsBase64.Encode("abc")` = `YWJj`；`Decode("aGVsbG8=")` = `hello`，rc=0 |
| 注销 | `regsvr32 /u /s` 后 CLSID / TypeLib 键均已消失 |

宿主回归：`run_vbman_test.ps1 -Arch x86 -NoElevate -KeepWork` → `PASS`，`vbman-host:ok=6`。

## 六、仍然留着的口子

- 枚举参与方法签名仍是 `VT_I4`（没有 `VT_USERDEFINED + hreftype` 指回枚举）；
- 未写 `Public`/`Private` 的 `Enum` 仍按 Public 发出；
- 外部 COM As New 字段的**普通右值读点**（`x = h.Dic`）仍无惰性构造，本格只补了
  `With` 接收者；
- `Private` / 外部 COM 的 As New 字段不在第392格那张表里的口径未变。

## 七、提交

- 代码 + 夹具：`703d8277`（第398格）
- manifest 登记：`931da769`
- GA：`47365960354` = 23/23（提交 `931da769`）
- 文档：本文件 + `vbmanhandoff.md`（纯文档）
