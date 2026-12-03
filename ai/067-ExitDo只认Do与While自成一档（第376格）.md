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

## 六、构建坑（本刀踩到）

`ExitKind` 是枚举，改值序后**必须全量重编**：`.build` 里 `vb6c3-cgen.dir` /
`vb6c3-core.dir`（以及 `pre\.build` 下同名两份）的 `cmake_pch.hxx` 都要顶时间戳，
`src\driver\*.cpp` 也要顶——只顶一处时旧 TU 仍按旧枚举解释 `exitKind`，
`Exit Sub`（旧值 2）会被新代码读成 `While`（新值 2），生成一串
`break; /* fallback: no matching loop in stack */`，C2043 非法 break，整工程编译失败。

## 七、提交

- `a0c413ba` — `fix: Exit Do 只认 Do/Loop，While 自成一档（第376格）`
- 本文件（`[skip ci]`）