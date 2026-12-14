# 067 `Exit Do` 只认 Do/Loop，While 自成一档（第 376 格）

## 一、病象

`tests/VBFlexGridDemo`：点 **DragRowCol**（弹框提示"按住 ALT 拖动"），确定后按住 **Alt + 左键**
拖行头/列头。真机能把整行/整列拖到新位置；C3 里拖不动，而且点完之后主程序窗口消失、
**进程卡在任务管理器里退不掉**。

## 二、根因：`Exit Do` 被内层 `While` 截走

VBFlexGrid 的行列拖动是控件自己手写的一段模态循环（`VBFlexGrid.ctl: DoDragRowCol`）：

```vb
Do
    While PeekMessage(Msg, NULL_PTR, 0, 0, PM_REMOVE) <> 0
        Select Case Msg.Message
            Case WM_QUIT
                PostQuitMessage CLng(Msg.wParam)
                Exit Do
            ...
            Case UM_CAPTURECHANGED
                Exit Do
            ...
        End Select
    Wend
    WaitMessage
Loop
```

发码时 `While...Wend` 被压进了 `ExitKind::Do` 的同一格栈（`cgen_loop.cpp` 旧注释写的是
「While...Wend 等同于 Do While...Loop」）。于是 `Exit Do` 从栈顶往下找第一枚 `Do` 时，
找到的是**这层 While**，只跳出 `While`，接着又回到 `Loop`：

- 捕获丢失（`UM_CAPTURECHANGED`）本该结束拖动，却只跳出内层循环 → 外层 `Loop` 再进
  `While`（`PeekMessage` 取不到消息）→ `WaitMessage()` 永久阻塞：窗口看起来没了，
  进程留在内存里；
- 拖动过程中 `WM_QUIT` 那条 `Exit Do` 同理被吃掉。

## 三、真机判据（`.temp/probe_exitdo`）

```vb
Do
    While i < 3
        i = i + 1
        If i = 2 Then Exit Do
        Print #f, "w" & i
    Wend
    Print #f, "after-while"
Loop
Print #f, "done " & i
```

| | 输出 |
|---|---|
| 真 VB6 | `start` / `w1` / `done 2` |
| C3 修前 | `start` / `w1` / `after-while` **无限刷屏**（进程不退出） |
| C3 修后 | `start` / `w1` / `done 2` |

## 四、修

1. `ExitKind` 增加 `While`（`src/ast/detail/ast_enums.hpp`）；
2. `WhileWendStmt` 压 `{ExitKind::While, exitLabel}`（`cgen_loop.cpp`）——不再冒充 `Do`；
3. `Expr/Exit` 解析（`cgen_jumps.cpp`）按档匹配 `Do` / `For` / `While`；栈里没有同档帧时
   **退回最内层**（保持旧行为，不让无 `Do` 的 `While` 里写 `Exit Do` 从"能跑"变"没反应"）。

## 五、验收

- 探针：`start / w1 / done 2`，与真机逐字相同，`r.txt` 只有三行（不再增长）。
- demo：重新构建成功；点 DragRowCol → 弹框 → 注入 Alt+左键拖动后
  `exited=False`、`IsHungAppWindow=False`、主窗口仍 visible（修前这一段会卡死在
  `WaitMessage`）。我这边注入的 Alt+左键拖动能确认进程不再卡死，但合成坐标没能稳定命中行头，
  视觉上的「行/列换了位置」交给用户手拖复验。
- **用户手拖复验（2026-12-03）：拖拽行列正常了。** 即本节所述两处病象
  （拖不动、点完进程卡住/退不掉）均已消失。
- 门禁：`check_condition_truth_authority` PASS、`check_com_latebind_guard` PASS、
  `check_variant_i8_coverage` PASS；GA `47075934139`（`a0c413ba`）**23/23 success**。

## 六、构建坑（本刀踩到，已写回 MEMORY.md）

PCH 是**提速手段**（`CMakeLists.txt` 原话：`the single biggest lever on incremental build time`），
代价是 `.inc` 与头里的枚举/类布局改动不会让旧 TU 重编。本刀改了 `ExitKind` 的值序：

- **真正的两个 PCH 主人**是 `vb6c3-cgen.dir` 与 `vb6c3-core.dir`；exe 目标 `c3` **没有** PCH，
  所以 `c3.dir` 并不存在。旧笔记写它，`Get-Item` 报错后 `vb6c3-core` 那颗根本没被顶；
- 于是 libcore 的 parser 按旧枚举交出 `Exit Sub`（值 2），libcgen 的发码按新枚举读成 `While`
  （值 2），生成 `break; /* fallback: no matching loop in stack */` → `C2043 非法 break`；
- 正确做法（枚举/结构/`.inc` 改动通用）：

```powershell
Get-ChildItem '.build' -Recurse -Filter cmake_pch.hxx | ForEach-Object { $_.LastWriteTime = Get-Date }
Get-ChildItem 'src\driver' -Recurse -Filter '*.cpp' | ForEach-Object { $_.LastWriteTime = Get-Date }
cmd /c build.bat
```

验收：日志以 `[1/N] ... cmake_pch.cxx.obj` 开头（改枚举 N≈128，只改 `.inc` 约 50），
结尾 `Linking CXX executable C3.exe`。兜底 `build.bat --clean`。

## 七、提交

- `a0c413ba` — `fix: Exit Do 只认 Do/Loop，While 自成一档（第376格）`
- 本文件（`[skip ci]`）