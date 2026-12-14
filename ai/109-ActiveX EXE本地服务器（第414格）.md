# 109 ActiveX EXE 本地服务器（第414格）

基线上最后一条工程 `demos\Multiprocessor\sub\VBMANControllers.vbp` 是 Type=OleExe。
本格把它从「Type 拼写没认出来 + 无入口」两条缺口一起收掉；x86 / x64 本机 `rc=0`，
并用**真 COM 客户端**读出 `CoCreateInstance(IDispatch)` / `GetIDsOfNames` 全通。

## 1. 读数

```
C3: CoClass 'bUsers' identity: CLSID={937DB3D1-...} (minted) ... VB_Creatable=True VB_Exposed=True
C3: CoClass 'cHello' identity: CLSID={3A8D0DB0-...} (minted) ...
LIBCMT.lib(exe_main.obj) : error LNK2019: unresolved external symbol _main
```

- `.vbp`：`Type=OleExe`、`Startup="(None)"`、无窗体；两个类 `MultiUse=-1` / `VB_Exposed=True` /
  `VB_Creatable=True`。
- `vbp_parser.cpp` 只认 `"OLE Exe"`（带空格），真 VB6 写的是 `OleExe`（连写）⇒ 落
  `Unknown`，整条 ActiveX 分支不执行。
- 即便认出来，`driver_compile.cpp` 的 isDll 只含 ActiveXDLL/ActiveXControl，EXE 侧没有
  COM 入口；`cgen_base_generate_entry.inc` 在 `isDll_` 时什么都不发，而 `Startup=(None)`
  也没有 Sub Main/窗体可发 ⇒ 没有任何 `main`。

## 2. 语义（真 VB6 的 ActiveX EXE）

1. 产物仍是 `.exe`，但对外是 **COM 本地服务器**：注册表写 `CLSID\{...}\LocalServer32`，
   不写 `InprocServer32`/`ThreadingModel`。
2. COM 以 `-Embedding` 启动；服务器在**同一进程**里
   `CoInitializeEx(COINIT_APARTMENTTHREADED)` + `CoRegisterClassObject(CLSCTX_LOCAL_SERVER,
   REGCLS_MULTIPLEUSE)`，然后跑消息泵（STA 的跨进程调用要靠它派发）。
3. 最后一个对象释放、且没有 `LockServer(TRUE)` 之后自行退出；`-RegServer`/`-UnregServer`
   注册/反注册 `LocalServer32`、ProgID 与类型库。
4. 类型库与 coclass 表必须是**同一组 CLSID**：客户端拿类型库里的 CLSID 去激活，表里对
   不上就是 0x80040154。

## 3. 实现

**项目类型**（`src/project/vbp_parser.cpp`）：`parseProjectType` 改成「去掉全部空白 +
转小写」再比 —— `Exe`/`OleExe`/`OleDll`/`DLL`/`Control` 的大小写与空格都不再敏感。

**编译选项**（`src/driver/driver.hpp`、`driver_compile.cpp`）：新增
`CompileOptions::isActiveXExe`；`Type=OleExe` 时置位，并补 `dllProgId`（工程名，类型库/
CoClass 的确定性种子）与 `.vbp` 的 `LibID`。`isDll` 保持 false —— 产物仍是 `.exe`。

**类型库**（`driver_codegen_dll_typelib.inc`、`driver_link.cpp`）：TypeLib 构建与
「嵌入 EXE 资源」两条闸从 `isDll` 扩到 `isDll || isActiveXExe`。

**入口**（`cgen_util_dllentry_exports.inc`、`cgen_util.cpp`、`driver_codegen_dll_entry.inc`）：
`generateDllEntry` 增第 4 参 `exeServerEntry`；只有当 `isActiveXExe && 启动对象为空/(None)`
时才在 `com_entry.c` 末尾发

```c
int main(int argc, char** argv) {
    return vb6_ComExeMain(argc, argv, g_vb6_coclasses, g_vb6_coclassCount);
}
```

有 Sub Main/启动窗体的工程自己已经发入口，再补一枚就是 LNK2005。同一处把
`coclassIds_`（Pass E 唯一身份出口）接进 EXE 的 com_entry —— 普通 EXE 不接线，保持
legacy mint 逐字节不变。

**链接**（`driver_link.cpp`）：`isActiveXExe` 强制 `isGui=true` + `entryIsMain=true`
（`/SUBSYSTEM:WINDOWS` + `/ENTRY:mainCRTStartup`）—— 被 COM 启动时不能弹控制台。

**RTL**（`src/rtl/core/vb6comserver/vb6comserver.{h,c}`）：

- `vb6_ComExeMain(argc, argv, coclasses, count)`：解析 `-Embedding`/`-RegServer`/
  `-UnregServer`（`-` 与 `/` 都收）；注册时只登记 `progId` 非空的类；退出条件是
  「见过客户端之后 `g_vb6_cRef` 与 `g_vb6_cServerLock` 同时归零」——只看前者会在两次
  create 之间误退，只看后者会在不 marshaling 的客户端上不退。
- `vb6_GetExePath`：`GetModuleHandleExW` + `GetModuleFileNameW`（与 `vb6_GetDllPath` 同形）。
- 注册抽成 `vb6_WriteCoClassKeys(desc, path, localServer, view)`：DLL 走
  `HKCR\...\InprocServer32`（与改动前逐字节一致）；EXE 走
  `HKLM\Software\Classes\...\LocalServer32`，**64/32 两个视图各写一遍** —— 32 位进程写
  `HKCR\CLSID` 会被 WOW64 重定向到 `Wow6432Node`，只写一份时另一位数客户端 404。
  `LocalServer32` 的值带引号（路径含空格时 `CreateProcess` 不会拆成两段）。
- 反注册同步清两个视图（`vb6_DeleteTreeInView`：`RegDeleteTreeW` 没有 view 参数，先带
  `KEY_WOW64_*KEY` 打开再删）。

## 4. 真读数

| 项 | 读数 |
|---|---|
| 本机 x86 / x64 编译 `VBMANControllers.vbp` | `rc=0`，产物 `VBMANControllers.exe` |
| PE 子系统 | 两档均 `subsystem=2` (WINDOWS) |
| `/RegServer` 后 `CLSID\{329436DF-…}\LocalServer32` | 64 位视图与 `Wow6432Node` 都有，值指向本次产物 |
| 64 位客户端 `CoCreateInstance(IDispatch)` | `hr=0` |
| 32 位客户端 `CoCreateInstance(IDispatch)` | `hr=0`（x86 与 x64 服务器各测一轮） |
| `GetIDsOfNames(L"List")` | `hr=0, id=1` |
| 客户端 `Release` 后 | 服务器进程自行退出（`Get-Process` 计数 0） |
| `/UnregServer` 后 | 两个视图的 CLSID/ProgID 全清；再激活得 `0x80040154` |

**本机旁证（不是本格缺陷）**：同一份产物/同一条注册，`VBScript CreateObject` 与
PowerShell `New-Object -ComObject` 一律报 `80080005 CO_E_SERVER_EXEC_FAILURE`。用一份
30 行的最小 `IClassFactory` 本地服务器复现出**完全相同**的失败（它自己 `CoInitialize`/
`CoRegisterClassObject` 都返回 0，客户端仍报 80080005），因此判为本机 COM 激活环境
（脚本宿主一侧）的问题；本格的运行期判据用原始 C 客户端读数。

## 5. 未闭合

- `cHello` 的 `Class_Initialize` 里 `New VBMANLIB.cTimer` 依赖外部 VBMAN.dll；本格只验到
  类工厂/IDispatch 面，未跨服务器构造（bUsers 无依赖，已实测可创建）。
- `Startup="(None)"` 的 ActiveX EXE 独立双击时静默退出（与 VB6 一致，没有用户入口）。

## 6. 门禁

- `check_rtl_embedded.ps1` PASS（138 份 RTL 资源与 exe 内嵌逐字节一致）。
- `check_rtl_resource_ids.ps1` PASS（138 条 id 三处对齐）。
- `check_ctrl_prop_type_authority.ps1`、`check_com_latebind_guard.ps1` PASS。
- `emit_manifest.ps1 -Throttle 4` PASS：1244 行、发码变了 7（全 env，硬判 0）—— 语料里
  没有 ActiveX EXE，普通 EXE/DLL 形状未变（`exeServerEntry` 默认 false）。

## 7. 基线

`tests/vbman_demo_baseline.json` 删 `demos/Multiprocessor/sub/VBMANControllers.vbp`，
只剩 `demos/HttpServer/bs/bs.vbp`（上游工程本身不可编译，等真机核实）。
