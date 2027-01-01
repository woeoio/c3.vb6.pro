# VBG 工程组与跨工程调用处理指南

> 适用范围：C3（VB6 → C）编译 VB6 工程组 `.vbg`，把启动工程引用的同组 ActiveX DLL 工程**按源码折叠**进同一个 EXE，以及折叠后跨工程类/模块/事件调用的处理方式和边界。
>
> 实现来源：`fc07e8ae`（2026-12-29，driver/cgen 工程组源码折叠）、`b954`（`.vbg` 直接入口）。回归夹具见 `tests/ebuilder_vbg_group/`。

## 1. 一句话结论

**跨工程调用不靠宏定义区分，也不要求改写 VB6 源码里的对象创建方式。** 直接把 `.vbg` 交给 C3：

```powershell
.\.build\C3.exe "C:\path\to\YourGroup.vbg" --arch x86 --output-dir "C:\path\to\out"
```

C3 会把 `.vbg` 中**被启动工程 `Reference=` 引用到**的成员工程源码并入本次编译，删除对应二进制 DLL 引用。折叠完成后，成员工程的 `Public` 类、标准模块、枚举、UDT、常量等与启动工程源码处于同一编译符号表中：

- `Set x = New clsEngine` 直接生成为同进程工程类构造，不走 COM/注册表；
- `x.Start`、`x.p_BuildPath` 等 `Public` 成员按普通类成员直调；
- `WithEvents cEngine As clsEngine` 的事件按同工程类事件连接，不需要类型库事件绑定；
- 最终只产出启动工程一个 EXE，例如 `Hyperion.exe`，不再产出/依赖 `HyperEngine.dll`。

> 要源码折叠，输入必须是 **`.vbg`**；如果直接传启动工程的 `.vbp`，C3 按普通 VBP 流程处理，不会自动折叠同组工程，成员仍通过 DLL/TypeLib 引用。

## 2. 两种跨工程调用模式对比

| | 工程组源码折叠（同进程直调） | 独立 DLL（COM 边界） |
|---|---|---|
| C3 输入 | `.vbg` 工程组 | 分别编译成员的 `.vbp` 和启动工程 `.vbp` |
| 成员工程处理 | 源码并入启动 EXE 一起编译 | 单独编译为 `xxx.dll` |
| 类型/符号来源 | 成员源码直接进入同一编译符号表 | 成员 DLL 的类型库 / `Reference=` |
| 类实例化 | `New clsEngine` 直接构造工程类 | COM 激活（注册或免注册清单） |
| 调用路径 | C 函数直调（`me` 指针传参） | COM vtable / IDispatch（早绑定或晚绑定） |
| 事件 | 编译期事件表直连 | TypeLib `WithEvents` 连接点 |
| 运行期依赖 | 无成员 DLL，单个 EXE | 必须携带 DLL，并可能需要注册 |
| 是否需要宏/改源码 | 不需要 | 不需要 |
| 跨工程可见性 | 并入同一编译，按同一工程符号表解析 | 由 TypeLib 导出决定，受 COM 可见性限制 |

## 3. 实际操作步骤

### 3.1 直接编译工程组

```powershell
cd C:\Users\Administrator\Documents\c3.vb6.pro
.\.build\C3.exe "C:\Users\Administrator\Desktop\DesktopSearchEngine\Hyperion.vbg" `
    --arch x86 --output-dir "C:\temp\hyperion_out"
```

建议加 `--verbose` 确认是否真的发生折叠以及折叠了哪些工程：

```powershell
.\.build\C3.exe "...\Hyperion.vbg" --arch x86 --output-dir "...\out" --verbose
```

正常时日志里能看到：

```text
C3: 加载工程组: ...\Hyperion.vbg -> Hyperion\Hyperion.vbp
C3: project group source reference Engine\prjEngine.vbp (4 个源文件)
```

如果只看到“加载工程”而看不到 `project group source reference`，说明没有命中折叠条件（见第 5 节）。

### 3.2 验证确实不依赖 DLL

在源码副本上把成员 DLL/LIB/EXP 和旧 EXE 移走或删掉，再直接编译 `.vbg`：

```powershell
# 在源码副本上验证（不要动原工程）
Remove-Item .\HyperEngine.dll, .\HyperEngine.lib, .\HyperEngine.exp, .\Hyperion.exe -ErrorAction SilentlyContinue
.\.build\C3.exe .\Hyperion.vbg --arch x86 --output-dir .\out
```

预期结果：

- 编译退出码为 0；
- 输出目录里只有 `Hyperion.exe`（以及 `.map`），**没有 `HyperEngine.dll`**；
- 把单个 `Hyperion.exe` 放进空目录也能启动（Hyperion 实测：删除 DLL/LIB/EXP 后产出单个 `Hyperion.exe`，1,089,024 字节，空目录烟雾启动存活）。

### 3.3 如果确实要独立 DLL 模式

需要保留独立 ActiveX DLL / 外部 COM 调用时，按旧方式分别编译：

```powershell
# 1) 先编 Engine DLL
.\.build\C3.exe "...\Engine\prjEngine.vbp" --arch x86 --output-dir "...\out"

# 2) 再编 Hyperion EXE（让输出目录里有 HyperEngine.dll，且能解析 Reference=）
.\.build\C3.exe "...\Hyperion\Hyperion.vbp" --arch x86 --output-dir "...\out"
```

这种方式运行时要携带 `HyperEngine.dll`；外部程序或注册表需要通过 COM 使用该组件时，还要按 COM 注册流程处理。

## 4. C3 内部处理流程

入口代码在 `src/driver/driver_compile.cpp` 的“阶段0: VBP工程文件解析”：

1. **识别工程组**
   - 仅当输入是单个文件且扩展名为 `.vbg` / `.VBG` 时进入工程组流程。
2. **解析 `.vbg`**
   - 支持 UTF-8 BOM 与 `\r` 换行；
   - 读取 `StartupProject=`（缺省回退到第一个 `Project=`）；
   - 收集所有 `Project=` 成员到 `groupProjects`；
   - 启动工程路径按 `.vbg` 所在目录解析，找不到报错退出。
3. **解析启动工程 `.vbp`**
   - 得到 `project.sources`、`project.references`、`project.projectRefs` 等。
4. **遍历 `.vbg` 里的其他成员工程**
   - 成员 `.vbp` 路径按 `.vbg` 所在目录解析；文件不存在则跳过；
   - 路径规范化后与启动工程相同则跳过（不折叠自己）；
   - 解析成员 `.vbp`，得到成员源码列表与 `Name=` / `ExeName32=`；
   - 生成该成员的候选输出文件名（统一转小写）：
     - `ExeName32` 的 basename（如 `HyperEngine.dll`）；
     - `<Name>.dll`；
     - `<Name>.exe`。
5. **判断是否被启动工程引用**
   - 遍历启动工程的 `Reference=` 列表，取 `ref.path` 的 basename 与上述候选输出名做**大小写不敏感**比较；
   - 命中即认为该成员被引用，需要源码折叠；没命中则跳过该成员。
6. **折叠源码与身份**
   - 把成员 `.vbp` 里的每个源文件按**成员 `.vbp` 所在目录**解析为绝对路径，追加进本次编译的源文件列表；
   - 把成员源码里的 `clsidStr` 登记进 `classClsidMap_`；
   - 记录该成员的候选输出名到 `foldedOutputs`。
7. **删除二进制引用**
   - 从启动工程的 `project.references` 中移除 basename 命中 `foldedOutputs` 的 `Reference=` 项，避免后续 TypeLib/二进制引用管线再加载 `HyperEngine.dll`。
8. **合并启动工程源码并编译**
   - 追加启动工程自身源文件；
   - 最终只编译启动工程对应的一个目标（输出名取启动工程 `ExeName32` 去扩展名；没有则取启动 `.vbp` 文件名）；
   - 所有折叠进来的成员源码与启动工程源码进入同一符号表和代码生成流程。

### 4.1 Reference 解析规则

`.vbp` 里的典型引用形如：

```ini
Reference=*\G{7E1C9A11-2B3D-4E5F-8A6B-0C1D2E3F4A5B}#1.0#0#Lib\LibPrj.dll#
```

`vbp_parser` 解析四段/空描述形式里的路径部分，得到 `reference.path`（如 `Lib\LibPrj.dll` 或 `..\HyperEngine.dll`）。折叠判断只比较**路径 basename**，不要求引用路径与 `.vbg` 里的 `Project=` 相对路径一致。

### 4.2 其他跨工程引用入口

| 引用形式 | C3 当前处理 |
|---|---|
| `.vbg` 的启动工程 `Reference=` 指向同组 `.vbg` 成员 DLL | 命中候选输出名后折叠成员源码，删除二进制引用（本文主体） |
| `.vbp` 里的 `Object=*\A<其他工程>.vbp`（私有控件工程引用，`projectRefs`） | 无论输入 `.vbp` 还是 `.vbg`，都会把被引工程的全部源码并入、并登记其 CLSID，属于早先已有的项目引用折叠路径 |
| `Reference=` 指向工程组之外的第三方 DLL/OCX | 保留二进制引用，按 TypeLib / COM 外部组件处理，不折叠 |
| `CreateObject("ProgID")` / `GetObject(...)` 字符串 | 运行期 COM 晚绑定，不属于编译期源代码折叠范围；需要组件已注册或用免注册清单能激活 |

## 5. 跨工程调用如何生成与解析

### 5.1 编译期：同一符号表解析

成员工程源码并入后：

- **类与模块名**：`clsEngine`、`clsBuilder`、`clsSearch`、`mControl` 等成员模块在编译期按工程级模块注册，启动工程代码可直接使用其名称。
- **类型**：成员工程中 `Public Enum`、`Public Type`（UDT）、`Public Const` 等对启动工程代码可见；Hyperion 中 `clsEngine.p_EngineTask() As eTask`、`Thread_Accelerate(ByVal eLevel As ePriority)` 等签名直接按成员源码类型解析。
- **过程与属性**：成员类的 `Public Sub/Function/Property Get/Let/Set` 按普通类成员调用生成代码，例如 `cEngine.p_BuildPath = ...`、`cEngine.Start`。
- **实例化**：`Set cEngine = New clsEngine` 在 cgen 阶段生成对 `clsEngine` 工程类的直接构造（C 层 `vb6_cls_clsEngine_*` 系列函数），不会生成 `CoCreateInstance` 或通过注册表/ProgID 查找。
- **对象变量与默认成员**：`Dim cEngine As clsEngine` 是具体工程类指针/句柄；属性/方法调用通过 `me` 指针静态分派。若变量声明为 `Object`/`Variant` 或通过 `CreateObject` 获得，则会落回 COM/晚绑定路径。
- **事件**：`Private WithEvents cEngine As clsEngine` 由 `cgen_com_events` 为类事件生成连接与回调，折叠后的类事件与启动工程内部类事件机制相同，不依赖 `HyperEngine.dll` 的类型库连接点。

### 5.2 运行期：同进程直调

折叠后不存在 ActiveX DLL 边界：

- 类实例就是当前 EXE 进程内的 C 结构对象，无须 `DllGetClassObject` / `QueryInterface` / `IDispatch::Invoke`；
- 跨工程调用不会产生 COM 跨套间/跨进程激活，也没有 DLL 加载失败、429/ActiveX 无法创建对象等依赖注册的问题；
- 单文件 EXE 可直接启动；Hyperion 中 Engine 的类全部源码并入 `Hyperion.exe`，运行不要求同目录存在 `HyperEngine.dll`。

### 5.3 Hyperion 实例

- 工程组：`C:\Users\Administrator\Desktop\DesktopSearchEngine\Hyperion.vbg`
- 启动工程：`Hyperion\Hyperion.vbp`，`Reference=..\HyperEngine.dll`
- 成员工程：`Engine\prjEngine.vbp`，`Type=OleDll`，`ExeName32=HyperEngine.dll`
- 启动工程中的跨工程调用：
  ```vb
  Private WithEvents cEngine As clsEngine

  Set cEngine = New clsEngine
  cEngine.p_BuildPath = ...
  cEngine.Start
  ```
  `clsEngine` 定义在 `Engine\clsEngine.cls`，`Attribute VB_Exposed = True`，成员为 `Public`；折叠后 `clsEngine` 及 `eTask`/`ePriority` 等类型随源码进入 `Hyperion.exe` 符号表，事件 `cEngine_*` 由 `WithEvents` 正常挂接：
  ```vb
  Private Sub cEngine_eEComplete()
      ...
  End Sub

  Private Sub cEngine_eEIndStatus(bState As Boolean)
      ...
  End Sub
  ```
  这些处理过程定义在 `frmMain.frm`，声明的事件源 `clsEngine` 来自 `Engine\clsEngine.cls`，编译后按同进程类事件表直连，不需要 `HyperEngine.dll` 的类型库连接点。
- 直接编译命令与结果：

```powershell
.\.build\C3.exe "C:\Users\Administrator\Desktop\DesktopSearchEngine\Hyperion.vbg" `
    --arch x86 --output-dir "C:\temp\hyperion_out"
```

结果：输出单个 `Hyperion.exe`，无 `HyperEngine.dll` 依赖；删除原目录的 `HyperEngine.dll`、`HyperEngine.lib`、`HyperEngine.exp` 与旧 `Hyperion.exe` 后重新编译仍成功，单 EXE 放空目录可启动。

### 5.4 EBuilder 最小夹具（仓库内回归）

`tests/ebuilder_vbg_group/App.vbg`：

```ini
VBGROUP 5.0
StartupProject=App.vbp
Project=Lib\LibPrj.vbp
```

`tests/ebuilder_vbg_group/App.vbp`：

```ini
Type=Exe
Reference=*\G{7E1C9A11-2B3D-4E5F-8A6B-0C1D2E3F4A5B}#1.0#0#Lib\LibPrj.dll#
Form=frmProbe.frm
Module=ModMain; ModMain.bas
Startup="Sub Main"
Name="App"
ExeName32="App.exe"
```

`tests/ebuilder_vbg_group/Lib/LibPrj.vbp`：

```ini
Type=OleDll
Class=Helper; Helper.cls
Name="LibPrj"
ExeName32="LibPrj.dll"
```

直接编 `App.vbg` 时，`Lib\LibPrj.dll` 命中候选输出 `LibPrj.dll`，`Helper.cls` 被折叠进 `App.exe`，启动工程代码可直接 `New Helper` 并调用其 `Public` 过程，不依赖 `LibPrj.dll`。

## 6. 触发条件与不折叠的常见原因

源码折叠不是“传 `.vbg` 就无脑合并所有成员”，必须同时满足：

| 条件 | 说明 |
|---|---|
| 输入是 `.vbg` | 输入 `.vbp` 不会触发工程组折叠 |
| `.vbg` 有 `Project=` 成员 | 没有可用成员或找不到启动工程会报错 |
| 启动工程有对应二进制 `Reference=` | 引用必须是 `project.references` 里的路径型引用 |
| 引用的 basename 匹配成员输出名 | 必须匹配成员 `ExeName32` 的 basename，或 `<Name>.dll` / `<Name>.exe` |
| 成员 `.vbp` 存在 | 不存在的成员会被静默跳过（不会折叠） |
| 成员不是启动工程自身 | 启动工程自身按路径规范化跳过 |

排查跨工程调用失败时优先看：

- 是否误把 **`Hyperion.vbp`** 当输入（应传 **`Hyperion.vbg`**）；
- `Hyperion.vbp` 的 `Reference=` 路径 basename 是否为 `HyperEngine.dll`；
- `Engine\prjEngine.vbp` 的 `ExeName32=` 是否确实是 `HyperEngine.dll`（或 `Name=` 为 `HyperEngine` 使候选 `<Name>.dll` 命中）；
- `.vbg` 里是否有 `Project=Engine\prjEngine.vbp`；
- 加 `--verbose` 看有没有 `project group source reference ...` 日志；
- 若调用的是 `Object`/`Variant` 或 `CreateObject("...")`，检查是否走成运行期 COM 晚绑定而不是工程类直调。

## 7. 当前设计边界与已知限制（跨工程语义）

1. **不递归折叠传递依赖**：目前只处理启动工程 `.vbp` 的 `Reference=` 直接引用的 `.vbg` 成员；成员工程自己再引用另一个同组成员时，不会自动展开第三份工程（需要后续补强，或把依赖直接挂到启动工程）。
2. **成员工程独立编译选项不参与合并**：折叠的是成员源文件和 CLSID 映射，整体按启动工程/命令行的架构和编译选项编译；`--arch` 等以本次命令行/启动工程为准，成员 `.vbp` 独有的条件编译参数、项目级选项需人工核对。
3. **Friend 可见性边界变宽**：折叠后所有成员源码进入同一编译工程，C3 按“同一工程”解析模块/类可见性；`Friend` 成员可能对启动工程代码变为可见，而 VB6 独立 DLL 模式下 `Friend` 不应跨工程/组件暴露。依赖严格 `Friend` 隔离的代码需要检查。
4. **同名模块/类不自动消歧**：不同工程出现同名模块、类、枚举或 UDT 时会进入同一符号表，可能冲突或遮蔽；需自行避免/改名。
5. **只生成启动工程一个目标**：不生成成员 `.dll` / `.lib` / `.exp`，不注册 ActiveX 组件，也不导出成员 TypeLib；外部进程按 COM 调用该组件仍需独立 DLL 模式。
6. **运行期 COM 晚绑定不在折叠范围**：`CreateObject("ProgID")`、`GetObject(...)`、`As Object`/`Variant` 转来的调用仍按 COM/注册表路径处理；折叠只保证编译期直接引用的工程类和公开符号可用。
7. **缺失成员会被跳过**：`.vbg` 中 `Project=` 指向不存在的 `.vbp` 当前不会报错，只是不参与折叠；容易表现成 `Reference=` 找不到类型库或编译错误，需结合 `--verbose` 检查。
8. **CLSID/ProgID 归属**：折叠后成员类的 CLSID 会映射进编译，但最终 EXE 不会成为可被外部 `CoCreateInstance` 激活的 ActiveX 服务器；进程内代码用 `New clsEngine`/具体类型调用即可。

## 8. 代码与回归对照

- `.vbg` 入口解析、`projectRefs` 与源码折叠：`src/driver/driver_compile.cpp`（阶段0，`isVbg` / `groupProjects` / `foldedOutputs`）。
- VBP `Reference=` 四段路径解析：`src/project/vbp_parser.cpp`。
- 跨工程调用代码生成：cgen 类构造/成员访问与 `cgen_com_events` 事件表（折叠后与同工程类同路径）。
- 实现提交：`fc07e8ae` (`feat(driver,cgen): compile EBuilder .vbg with group source folding (no ActiveX DLL)`)。
- 回归夹具：`tests/ebuilder_vbg_group/`（`App.vbg` + `App.vbp` + `Lib\LibPrj.vbp` + `Lib\Helper.cls`）。
- Hyperion/aniGIFuc 等大型工程调试时补充的 C3 兼容修复见提交 `ac55ea71` 及 `ai/C3_FIX_HANDOFF.md`。
