# 054 Debug.Print 字体标量直问窗口（第 362 格）

## 一、210 B/轮 落在哪一步

第 360 格把「代理 vs 窗口标量」判成读数不一致，撤了发码侧改写。本格先量了同一份工程的两条读法：

| 探针 | 读法 | 两万轮峰值 |
|---|---|---|
| `.temp/probe_ho/p2` | `Debug.Print Form2.Label1.Font.Size` | **18,992 KB** |
| `.temp/probe_ho/p8` | `v = Form2.Label1.Font.Size`（走直发标量） | **14,672 KB** |

p2 发出来的 C 是：

```c
wchar_t* _dbg_com_bstr = vb6_ComGetStringProp(
        vb6_ComGetObjectProp(vb6_form_ctrl_Form2_Label1(), L"Font"), L"Size");
vb6_DebugWriteBSTR(_dbg_com_bstr);
vb6_BSTR_Free(_dbg_com_bstr);
```

BSTR 是收了的，所以漏的不是这枚字符串，而是 `vb6_ComGetObjectProp(..., L"Font")`：
每轮 `Load/Unload` 都长出一条新宿主记录，记录回收（第 359 格）只收记录、不收 `fontProxy`
—— 代理是借用语义，交出去的指针脚本可能还握着，没有敢 free 的时点 ⇒ 每轮一枚 ≈210 B。

## 二、修

`src/backend/stmt/cgen_call.cpp` 的 `Debug.Print` 链读出口（`_dbg_com_bstr` 那一段），
接收者形如 `vb6_ComGetObjectProp(<hwnd>, L"Font")` 且成员是 `Size` 时改发：

```c
wchar_t* _dbg_com_bstr = vb6_CStr(vb6_VariantFromValue((double)vb6_GetControlFontSize(<hwnd>)));
```

不再造代理。只接管 `Size`：它是「量字」循环的绝对主力，并且与代理由同一批主人给值
（第 361 格已验：同一 hwnd 上两路都是 8.25）。`Name` / `Bold` 等保持原路 —— BSTR 所有权与
Boolean 文本另有一套口径，不混在这一刀里。

量测：p2 峰值 **18,992 → 14,304 KB**，与「根本不读字体」那组齐平。

## 三、顺手钉掉第 360 格那个 9

`p13`（3 轮）/ `p14`（600 轮）里，`.FontSize`（宿主 GetProp → 标量 getter）与 `.Font.Size`
（代理）**同轮同值 8.25**。`p15` 放到 20,000 轮，定点读数：

```
i=600    fs=8.25 f=8.25 cap=L
i=2000   fs=8.25 f=8.25 cap=L
i=5000   fs=9    f=9    cap=L
i=10000  fs=9    f=9    cap=L
i=20000  fs=9    f=9    cap=L
```

两条路**一起**翻成 9 ⇒ 不是两套字体语义，是**窗口上的字本身退化了**：反复 `Load/Unload`
到某个轮次之后，控件窗口挂的确实是系统 9pt（`Caption` 仍正确，说明窗口还是那一个）。

所以第 360 格「窗口被装成 9pt」的说法从猜测变成了实测，但那不是发码侧能修的：得查
`vb6_UC_ApplyFontToWindow` / 控件建窗那条链在几千轮后为什么不再带 8.25。本格没有动它。

## 四、门禁

- `ucslider_px`：`A1.bg=0.899 A2.knobPngBlue=1135 B.slider4PureBlack=0 D.dragGreen=1781->1781`
  **PASS**，与上两格绿线逐字相同。
- `check_com_latebind_guard.ps1` **PASS**。
- GA `47013192473`（`c4439c1f`）**23/23 success**。

## 五、仍未结

- 控件窗口字体在数千轮 `Load/Unload` 后退化成 9pt（新钉，下一刀的靶子）。
- `Font.Name` / `Font.Bold` 走 `Debug.Print` 时仍会现造代理（量小，未接管）。
- `Font.Weight` / `Font.Charset` 仍无单档 getter。