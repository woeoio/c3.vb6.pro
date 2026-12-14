#!/usr/bin/env powershell
# check_inputbox_dialog_authority.ps1 - 账 #305 第395刀 结构哨兵 (InputBox 从控制台读改真 GUI 模态框)
#
# 症状 (CheckBoxCombo 1.4.1 demo, 用户反馈): 点 cmdSelectList / cmdAdd / cmdRemove 应先弹
#   VB6 内置 InputBox (与 MsgBox 同族的真模态框), 但 C3 里点了没反应。根因: vb6_InputBox
#   是"输出 prompt + 从 stdin 读一行"的控制台实现 (Fix 161), GUI 子系统工程无控制台 stdin
#   → 读到 EOF → 静默返回 defaultstr, 永远没有对话框。
#
# 修法: vb6_InputBox 改成像 vb6_MsgBox(MessageBoxW) 那样的真 GUI 模态对话框 —— 自注册窗口类
#   + STATIC 提示 + EDIT(预填 defaultstr) + OK/Cancel + 嵌套模态消息循环; OK 返输入、Cancel 返空串。
#
# 关键危险不变量 (本哨兵重点钉): 嵌套模态循环里**绝不能 PostQuitMessage** —— 那会把 WM_QUIT
#   投进线程队列, 外层主消息循环 vb6_RunMessageLoop 的 GetMessage 一读到就退出 → 点一次 InputBox
#   之后整个程序关闭。正确做法是靠 done 标志 + PostMessage(WM_NULL) 唤醒本层循环退出, 只 DestroyWindow
#   本对话框、不 PostQuitMessage。
#
# 运行时弹框由用户真机目视验 (与 MsgBox / 色值刀同法), 进账本; 本哨兵锁发码/RTL 形状。
param(
    [string]$RepoRoot = (Split-Path -Parent $PSScriptRoot)
)
$ErrorActionPreference = 'Stop'
$fail = @()
$sep = [IO.Path]::DirectorySeparatorChar
function Load([string]$rel) {
    $p = Join-Path $RepoRoot ($rel.replace('/', $sep))
    if (-not (Test-Path $p)) { Write-Output ('FAIL: missing ' + $p); exit 1 }
    return [IO.File]::ReadAllText($p).Replace("`r`n", "`n")
}
function CodeOf([string]$txt) {
    $out = New-Object System.Text.StringBuilder
    foreach ($ln in $txt.Split([char]10)) {
        $cut = $ln.IndexOf('//')
        if ($cut -ge 0) { [void]$out.Append($ln.Substring(0, $cut)) } else { [void]$out.Append($ln) }
        [void]$out.Append([char]10)
    }
    return $out.ToString()
}
function C([string]$lit, [string]$txt) { return ([regex]::Matches($txt, [regex]::Escape($lit))).Count }
function Want([string]$rule, [int]$got, [int]$expect, [string]$why) {
    if ($got -ne $expect) { $script:fail += ($rule + ' = ' + $got + ' (want ' + $expect + '): ' + $why) }
}
function WantMin([string]$rule, [int]$got, [int]$min, [string]$why) {
    if ($got -lt $min) { $script:fail += ($rule + ' = ' + $got + ' (want >= ' + $min + '): ' + $why) }
}
# 截出一段函数体 [from 到 to 之前], 用于把判据限定在 vb6_InputBox 内 (别处仍合法用 vb6_ConReadLine = Console 输入)
function Slice([string]$txt, [string]$from, [string]$to) {
    $i = $txt.IndexOf($from); if ($i -lt 0) { return '' }
    $j = $txt.IndexOf($to, $i + $from.Length); if ($j -lt 0) { $j = $txt.Length }
    return $txt.Substring($i, $j - $i)
}

$misc = CodeOf (Load 'src/rtl/core/vb6rtl/vb6rtl_misc.c')
$ibx  = Slice $misc 'static void vb6_ib_capture(' 'void vb6_VariantSetI4('

# 1) 只有一位 InputBox 主人 (七参签名), 且按控制台 / GUI 分模式
Want 'I1-owner' (C 'BSTR vb6_InputBox(BSTR prompt, BSTR title, BSTR defaultstr, int32_t xpos, int32_t ypos, BSTR helpfile, int32_t context) {' $misc) 1 `
    'vb6_InputBox keeps its single 7-arg owner signature (emit shape unchanged)'
Want 'I1-mode-split' (C 'if (GetConsoleWindow() != NULL) {' $ibx) 1 `
    'vb6_InputBox must dispatch on console-vs-GUI (console program keeps stdin read; GUI program pops dialog)'
WantMin 'I1-console-path' (C 'vb6_ConReadLine' $ibx) 1 'console mode must still read a line from stdin (preserved for console-subsystem programs / CI pipe)'
WantMin 'I1-dialog-class' (C 'VB6_IB_CLASS' $ibx) 1 'GUI mode must CreateWindowEx with the self-registered dialog class'
Want 'I1-edit-control' (C 'L"EDIT", dTxt,' $ibx) 1 'the dialog must contain an EDIT prefilled with defaultstr'
Want 'I1-ok-cancel' (C 'IDOK, hi, NULL' $ibx) 1 'the dialog must have an OK button'
Want 'I1-cancel-btn' (C 'IDCANCEL, hi, NULL' $ibx) 1 'the dialog must have a Cancel button'

# 2) 字体必须走对话框消息字体 (SystemParametersInfo), 不得再裸取 stock DEFAULT_GUI_FONT
#    (control_dc D14 钉 src/rtl 里那句只许出现在唯一主人 vb6_Vb6DefaultGuiFont 的兜底行, 账 #305 第32刀)
Want 'I2-sysparam-font' (C 'SPI_GETNONCLIENTMETRICS' $ibx) 1 'dialog font must come from SystemParametersInfoW(lfMessageFont)'
Want 'I2-no-stock-font' (C 'GetStockObject(DEFAULT_GUI_FONT)' $ibx) 0 'vb6_InputBox must NOT grab the stock GUI font (would break control_dc D14 single-owner)'

# 3) 危险不变量: 嵌套模态循环内不得 PostQuitMessage (会连外层主循环一起杀) —— 全文件都不该出现
Want 'I3-no-postquitmessage' (C 'PostQuitMessage(' $misc) 0 `
    'vb6_InputBox modal loop must NOT PostQuitMessage - it would post WM_QUIT and terminate the app main loop'
Want 'I3-wake-loop' (C 'PostMessageW(ctx->hDlg, WM_NULL, 0, 0)' $ibx) 1 'loop exit is driven by done-flag + a self WM_NULL wake-up instead'
Want 'I3-nested-loop' (C 'while (!ctx.done)' $ibx) 1 'the modal loop runs while !done (local, non-thread-quitting)'

# 3b) 建窗没带 WS_VISIBLE -> 必须显式 ShowWindow, 否则窗口隐藏但 owner 已禁用 = 主窗体阻塞却看不到框
#     (账 #305 第395刀 用户实测: 点 Select List 窗体卡住但 InputBox 不见)
Want 'I3-showwindow' (C 'ShowWindow(hDlg, SW_SHOW)' $ibx) 1 'the dialog must be explicitly shown (built without WS_VISIBLE)'

# 4) Cancel 返空串、OK 返输入 (VB6 语义)
Want 'I4-cancel-empty' (C 'result = vb6_BSTR_Empty();   /* Cancel' $ibx) 1 'Cancel must return an empty string (VB6 semantics)'
WantMin 'I4-ok-result' (C 'vb6_BSTR_FromStr(ctx.out)' $ibx) 1 'OK must return the captured edit text'

# 5) 本哨兵自己已登记
$rt = Load 'tests/run_tests.ps1'
Want 'R7-self-registered' (C 'function Test-InputBoxDialogAuthority' $rt) 1 'one owner function'
Want 'R7-self-invoked' (C 'Test-InputBoxDialogAuthority' $rt) 2 'one definition + one call site'

if ($fail.Count -gt 0) {
    foreach ($m in $fail) { Write-Output ('FAIL ' + $m) }
    Write-Output ('FAIL check_inputbox_dialog_authority: ' + $fail.Count + ' rule(s) broken')
    exit 1
}
Write-Output 'PASS check_inputbox_dialog_authority: owner=1 modesplit=1 console>=1 class edit=1 ok=1 cancel=1 sysfont=1 nostock=0 nopostquit=0 wake=1 loop=1'
exit 0
