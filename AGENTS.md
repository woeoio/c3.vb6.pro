# Project instructions

## CI

- 纯文档提交（只改 `ai/` 等说明性文件、对编译器产物零影响）推送时在提交信息里带 `[skip ci]`，不跑 GA。
- 动了编译器源码 / 夹具 / `emit-manifest.expected.txt` 的提交照旧跑，且**先推代码提交**、等 CI 起来再推文档提交——否则后一条的 `[skip ci]` 会让整次推送都不跑。

## 脚本约定

- **所有 PowerShell 脚本（`scripts/*.ps1`、CI 与本地调用的 .ps1）必须同时兼容 Windows PowerShell 5.1 与 pwsh 7。** CI 的 `check_ps51_joinpath` 门用 5.1 解析器扫每一份 .ps1；5.1 编不过 = Tests (compile #1) 直接红。
- **文件编码：ASCII 正文 + UTF-8 BOM + CRLF。** 5.1 无 BOM 会按 ANSI/GBK 读——注释或字符串里的 em-dash、箭头等多字节字符会破坏引号闭合，触发 `Unexpected token ... in expression or statement` 这类解析失败（本仓 build_rtl_libs.ps1 就栽过一次）。最稳：正文只用 ASCII，破折号写 ASCII 连字符。
- **只用 5.1 与 7 都有的语法/参数名**（对齐 check_ps51_joinpath）：
  - Join-Path 不要传第三个子路径或 -AdditionalChildPath（那是 7 才有的名字）；要拼多级路径就写显式内插，如 "$dir\$child\$leaf"。
  - 不用 7 独有特性：三元 ? : 、空合 ?? 、管道链 && / || 、-Parallel、Get-Error、-noinfo 之类。
  - 别把 bash/cmd 习惯混进 pwsh（如 %% 当命令、sed 当 cmdlet）。
- **改完两头都验再提交**：用 powershell.exe（5.1）与 pwsh（7）分别 [Parser]::ParseFile 得 0 错误，再跑 pwsh scripts/check_ps51_joinpath.ps1 必须绿。
