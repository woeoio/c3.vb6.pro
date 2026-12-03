# 045 — 内建 Collection 的元素寿命：msg 过滤器恒 True 的真因（第 353 格）

日期：2026-12-02　状态：**已结案**（修复 `3a16211e`，GA run `46935511805` 22/22 绿）

## 一句话

`Set t = col(key)` 取回的内层 Collection，在下一次使用前就已被释放；`t("m46")` 读的是
已释放内存（tag=0）⇒ 不报错、返回空 ⇒ 过滤器对**任何**消息都答 True。这正是
`ai/044` 里"真因未收敛"的那一格。

## 收口（2026-12-02）

- **修法**：`vb6_coll_itemCopy` 在 `out` 是对象时先 `vb6_UC_UnwrapHost`；解出的宿主载体若是
  Collection，就对**裸载体**加引用。此前只给 `vb6_ComObject` 包装器加引用，而调用方经
  `vb6_ComUnpackObject` 拿到的是解包后的裸指针，`Set` 退出时 `vb6_ReleaseObject` 释放的
  也是裸指针 ⇒ 裸载体从未计数却一直被释放。
- **判据**：最小探针 stderr 由 2 条归零，`FIELD-miss=False / FIELD-hit=True /
  FIELD-noouter=False` 不变；ucSlider x86 像素门
  `A1.bg=0.899 A2.knobPngBlue=1135 B.slider4PureBlack=0 D.dragGreen=1781->1781 top=256 PASS`，
  stderr 0 行。
- **GA**：run `46935511805`（head `3a16211e`）**22/22 success**。
- **提交**：`3a16211e`（RTL 一处，13 行）。
- **A/B 回证**：把 `2ac0ae8c` 的 Collection 版 `clsSubClass.cls` 放回夹具副本、用修好的 RTL 重编：
  `px A1.bg=0.899 A2=1135 B=0 D=1781->1781 top=256 PASS`，
  `wheel green_before=0 green_after=1179 alive=True PASS` ⇒ 老的 `Err` 写法本身没错，
  错的是元素寿命；`ai/044` 的“真因未收敛”据此改判。

## 复现（最小探针）

`.temp/probe_err/`：`Module1.bas`（Sub Main）+ `CollProbe.cls`（`Private m_tbl As Collection`
+ 与夹具一字不差的 `TableFor` / `InTable`）。构建：

```powershell
.build\C3.exe .temp\probe_err\ProbeErr.vbp --arch x86 --output-dir .temp\probe_err\out
```

输出（语义正确，但 stderr 有两条 miss）：

```
FIELD-miss=False
FIELD-hit=True
FIELD-noouter=False
DONE
[C3_LATEBIND_MISS #1] site=DispView      disp=009DE8C8 kind=notdispatchable
[C3_LATEBIND_MISS #2] site=ComCallByDispid disp=009DE8C8 kind=notdispatchable
```

## 证据链

### 1) 同一指针先合法、后全零

在 `vb6_ComCallByDispid` 入口打印接收者（stdout，与 `DONE` 同流可比对）：

```
[CALL] disp=009DEA28 tag=c01c01c0     ← 外层（合法）
[CALL] disp=009DEA28 tag=c01c01c0
[CALL] disp=009DE8C8 tag=c01c01c0     ← 内层（合法）
FIELD-miss=False
[CALL] disp=009DEA28 tag=c01c01c0
[CALL] disp=009DE8C8 tag=00000000     ← 同一内层指针，已被释放
FIELD-hit=True
```

`FIELD-hit=True` 不是"命中"，是"对着释放后的内存查表"：`Err` 保持 0，`InTable` 于是答真。

### 2) 引用计数：1→2→3 后三次释放归零

在 `vb6_Collection_AddRef` / `vb6_Collection_Release` 打印 `refs` 与
`_ReturnAddress() - GetModuleHandleW(NULL)`（RVA；`.map` 里 `0001:offset` 对 `RVA = offset + 0x1000`）：

```
[COLL] A p=... refs=2 rva=000156E6   → vb6_ComPackObject   +0xE6
[COLL] A p=... refs=3 rva=000105E5   → vb6_ComAddRefDispatch +0x25
[COLL] R p=... refs=3 rva=00011421   → vb6_ReleaseObject  +0x31
[COLL] R p=... refs=2 rva=00011421   → vb6_ReleaseObject  +0x31
[COLL] R p=... refs=1 rva=00011421   → vb6_ReleaseObject  +0x31
```

三次释放全部来自 `vb6_ReleaseObject`，而 AddRef 只有两枚（外加 New 的 1）。
数量上 3=3 看似平衡，问题在**所有者不对**：外层集合那一枚元素引用被提前放掉了，
于是内层在使用前就归零。

### 3) 已排除的两条岔路

| 假设 | 反证 |
|---|---|
| "类模块里 Collection 缺键不写 Err" | 平铺 / 嵌套 / 字段三档最小探针都返回 `False`、`err=5`（见 `ai/044`） |
| "把 Collection 归入宿主伪对象就能消噪" | `vb6_ComLateBindIsPseudo` 强制返回 1 ⇒ 噪声消失、输出不变，但**悬垂照旧**；只是不再报告 |

### 4) 试过但无效的修法

给 `vb6_coll_push` / `vb6_coll_itemCopy` 的"元素是内建 Collection"补 `vb6_Collection_AddRef`，
并在 `vb6_Collection_Release` / `vb6_Collection_Remove` 配对释放。实测计数**没有任何变化**
（仍是 1→2→3、三次释放），因为元素实际走的是 COM 包装器分支
（`vb6_ComObject_IsVb6Wrapper(dst->pdispVal)` 为真），新加的 `vb6_uc_isColl` 分支根本不触发。
该改动已撤回。

## 当时的排查顺序（已走完）

1. 查 `vb6_ComPackObject` +0xE6 与 `vb6_ComAddRefDispatch` +0x25 在 `outer.Add inner`
   这条链上各自加的是**谁**的引用（包装器还是 CollRec 本体）；
2. 三个 `vb6_ReleaseObject` 分别属于：`Set t = …` 的旧值、`InTable` 出口的 `t`、
   打包实参的清理——找出多出来的那一枚（很可能"包装器 + 内层载体"被当成两个独立所有者）；
3. 修好后：单份探针（应 0 条 miss）→ 门禁 1–3 个 → 单份 ucSlider 像素档 → 推 GA；
4. 若确认与 ucSlider 同源，回头把 `ai/044` 的"真因未收敛"改成指向本结论。

## 方法留档

- `_ReturnAddress()`（`<intrin.h>`）配合 `.map` 是定位"谁调的"的最短路径；
  直接打绝对地址会被 ASLR 打散，必须减 `GetModuleHandleW(NULL)` 换成 RVA 再查表；
- stdout 与 stderr 分开重定向时**没有全局时序**，要判"使用前/后"必须把探测行打到同一条流
  （本次把 `[CALL]` 打到 stdout，才看清 `FIELD-hit=True` 是查已释放内存得来的）；
- 插桩只改 RTL 文本时，`build.bat` 只重编 RC + 链接（RTL 是 RCDATA 资源），
  夹具要用 `C3_NO_OBJCACHE=1` 重编才能拿到新运行时。

## 附：本轮又排除的一条（2026-12-02 收尾）

`vb6_ComUnpackObject`（`vb6com_pack.c:348`）只做宿主包装器解包并直接返回指针，
**既不 `VariantClear` 也不 `free`**；清+free 与只 free 分别是 `vb6_ComVarClear` /
`vb6_ComVarFree` 两个独立出口。所以"`Set t = …` 取引用时多放了一枚"不在这里。
下一轮应从**谁清了 `vb6_ComCallByDispid` 返回的那枚堆 VARIANT** 入手：
`vb6_ReleaseObject` 三次调用的归属（旧 `t` / 结果清理 / 帧还原中的临时）一旦分开，
多出来的那一枚就能指认。