# jmpbuf

实测 **MSVC `jmp_buf` 的真实布局**（x64 + x86 各一份）。

## 1. 为什么要有这个工具

RTL 的错误帧探针（`C3_ERR_TRACE=1`）要打「落点那枚帧」的 **saved RIP / saved RSP**：
saved RIP 能直接对 `.map` 符号化（看那枚帧属于哪个过程），saved RSP 与当前 SP 一比
（看它是活帧还是陈旧帧）。这两格在缓冲区的**哪一格**，必须**实测**——猜错的话探针会
打出看着很像样、其实是垃圾的数值，然后拿去符号化，结论一路错到底。

## 2. 实测结果（VS2019 14.29.30133，ucrt v141）

| 位宽 | `sizeof(jmp_buf)` | saved RIP | saved RSP |
|---|---|---|---|
| x64 | 256 字节（32 × 8） | **offset 0x50** | **offset 0x10** |
| x86 | 64 字节（16 × 4） | **offset 0x14** | **offset 0x10** |

与 MSVC `<setjmp.h>` 的 `_JUMP_BUFFER` 完全一致：

- x64：`Frame, Rbx, **Rsp**, Rbp, Rsi, Rdi, R12, R13, R14, R15, **Rip**, MxCsr/FpCsr/Spare, Xmm6..Xmm15`
- x86：`Ebp, Ebx, Edi, Esi, **Esp**, **Eip**, Registration, TryLevel, Cookie, UnwindFunc, UnwindData[6]`

`jmp_buf` 本身是 `_JBTYPE[16]`：x64 一格 16 字节（`SETJMP_FLOAT128`），x86 一格 4 字节（`int`）。

## 3. 用法

```bat
tools\jmpbuf\build.bat
```

产出两个二进制（**同一份源码**，只差位宽）：

| 文件 | 位宽 | 用途 |
|---|---|---|
| `jmpbuf_probe.exe` | x64 | 量 64 位程序的 `jmp_buf` |
| `jmpbuf_probe32.exe` | x86 | 量 32 位程序的 `jmp_buf`（**PhotoDemon 冒烟跑的是 x86**） |

直接跑即可（不接 CI，只服务取证）：

```powershell
tools\jmpbuf\jmpbuf_probe.exe
tools\jmpbuf\jmpbuf_probe32.exe
```

输出里两行是关键：

```
SAVED_RIP_CANDIDATE off=0x50 word=10 val=0x7ff7552f1425 (9 bytes below mark_ret)
SAVED_RSP_CANDIDATE off=0x10 word=2  val=0x38570ffda0 (delta_to_local=-32)
```

## 4. 量法（以及两个坑）

1. **锚点**：在 `setjmp()` 之后紧接着调一个 `__declspec(noinline)` 辅助函数，它用
   `_ReturnAddress()` 记下**自己那次 call 的返回地址**。这个地址落在**同一个函数**里、
   位于 setjmp 恢复地址**上方几个字节**处 ⇒ 缓冲格里「镜像内的代码地址且在其下方 64 字节内」
   的那一格，就是 saved RIP。
2. **栈锚点**：同一帧里的一个局部变量的地址 ⇒ 离它最近的那一格是 saved RSP。

两个坑（都踩过）：

- **MSVC x64 不支持内联 `__asm`**（x86 才支持）⇒ 不能用「汇编紧跟 call 取返回地址」那套写法。
- **故意制造 AV 再用 `EXCEPTION_CONTINUE_EXECUTION` 兜，是死循环**：那个值的意思是
  「回到故障指令继续执行」，于是同一条指令反复触发、永远出不来。**不要**用这个办法取故障指令地址。

## 5. 谁在用这套口径

`src/rtl/core/vb6rtl/vb6rtl.c` 的 `vb6_err_trace_raise()`（b724 接入）：
落点帧的 `saved RIP/RSP` 按上表的偏移解码，连同缓冲原始字节一起打进 `[C3_ERR_TRACE]`。
偏移若要改，**先重跑本工具量一遍**，别直接照抄别的 CRT 版本。
