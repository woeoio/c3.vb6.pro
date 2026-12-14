# 第 409 格：小写 `Sub main()` 的入口判定

## 读数

`demos/Regedit/demo1/demo1.vbp`（Type=Exe，`Startup="Sub Main"`，Module1 + Form1 + Form2）修复前：

```
LIBCMT.lib(exe_main.obj) : error LNK2019: 无法解析的外部符号 _main
demo1.exe : fatal error LNK1120: 1 个无法解析的外部命令
```

`Module1.bas` 里写的是 **`Sub main()`**（小写 m）。

## 根因：两处按字面量 `"Main"` 办事

1. **识别**：`cgen_base_generate_entry.inc` 里
   `if (sub.name == "Main" && sub.access == AccessLevel::Public)` 逐字比。VB6 标识符大小写不敏感，
   `Sub main()` 完全合法，但这里判不中 ⇒ `hasMain = false`。
   多模块工程（`isMultiModule_`）且 `Startup="Sub Main"` 时 `isStartupModule = hasMain = false`，
   于是**每个模块都不发入口点**，链到 CRT 的 `mainCRTStartup` 就缺 `_main`。

2. **调用**：即便 `hasMain` 为真，发入口时仍是
   `cProcName("Main", AccessLevel::Public)` —— 硬编码大写 `Main`。
   C 符号大小写敏感（发射侧用源码名 `vb6_Module1_main`），于是换成
   `LNK2019 _vb6_Module1_Main`。修第一处后本机立刻撞上这一条，说明两处必须同改。

单模块工程看不到这个缺口：`shouldGenMain` 的兜底分支会取「首个 Public Sub」，不看名字。

## 修法

```cpp
bool hasMain = false;
std::string mainSubName = "Main";   // 入口名按源码大小写
...
if (Symbol::toLower(sub.name) == "main" && sub.access == AccessLevel::Public) {
    hasMain = true;
    mainSubName = sub.name;
    break;
}
...
c_.emitLine(cProcName(mainSubName, AccessLevel::Public) + "();");
```

两处 `cProcName("Main", ...)`（窗体启动的 WinMain 模板与标准模块的 main 模板）都换成 `mainSubName`。
`Symbol::toLower` 是后端既有的口径（`cgen_decl_proc.cpp`、事件处理器匹配都用它）。

## 夹具

`tests/b669_lowercase_main_entry`：`B669.vbp`（Type=Exe，Module1 + Module2，`Startup="Sub Main"`）
+ `Module1.bas` 的 `Sub main()` 打 `B669-MAIN` + `Module2.bas` 保证多模块。

| 项 | 结果 |
|---|---|
| 修前（demo1 实测） | `LNK1120 _main` |
| 修后 x86 | rc=0，输出 `B669-MAIN` |
| 修后 x64 | rc=0，输出 `B669-MAIN` |
| 登记 | `run_tests.ps1` 的 `Test-Vbp` 两条（x64 + x86） |

## 基线

`demos/Regedit/demo1/demo1.vbp` 从 `tests/vbman_demo_baseline.json` 移出。

## 未闭合（另开格）

`demos/Multiprocessor/sub/VBMANControllers.vbp` 也报 `LNK2019 _main`，但**不是**这一条：

- `Type=OleExe`（ActiveX EXE），`VbpParser::parseProjectType` 只认 `"OLE Exe"`，于是落到 `Unknown`；
- 工程只有两个类模块、`Startup="(None)"`，没有窗体也没有 `Sub Main`；
- 即便认出类型，C3 目前只有 ActiveX **DLL** 的入口（`DllGetClassObject` 族），没有 EXE 侧
  「`CoRegisterClassObject` + 消息泵」这一站。

需要单独一格：先补 `OleExe` 拼写识别，再给 ActiveX EXE 发真入口（类工厂注册 + 驻留）。
