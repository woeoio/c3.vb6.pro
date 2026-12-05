# 046 — 内建 Collection 的元素放手侧：宿主包装器泄漏（第 354 格）

日期：2026-12-03　状态：**已结案**（修复 `5220a1cb`，GA run `46948195587` 23/23 绿）

## 一、上手时的问题：存进去那一侧到底计不计引用

045 收口时留了一条待办：集合元素的**销毁侧**只有 `vb6_ComObject_IsVb6Wrapper` 那一档会
`vb6_ReleaseObject`，宿主包装器既不减引用也不拆。最初的假设是「存的时候没计数，所以丢本地
引用就会悬空」，与 353 同一副面孔。

先写探针 P（`.temp/probe_coll4`）证伪了这个假设：

```
S0 outer.Count=1
S1 elem-isNothing=False
S1 elem.Count=1
S1 elem(1)=7
S1 err=0
S2 elem.Count=1 elem(1)=9
S3 outer.Count=1 keep.Count=1
S4 keep.Count=1 keep(1)=9
```

`Set inner = Nothing` 之后元素仍然完好 —— 因为 `vb6_ComPackObject`
（`vb6com_pack.c:104` 起）第 129 刀已经给宿主包装器打上 `ownsTarget` 并**替载体加了一份引用**。
所以「存」这一侧是有主人的，缺的是另一头。

## 二、真缺口：放手侧没有主人

`vb6_ComDropPackedHostArgs`（`vb6com_invoke.c:274`）对宿主分岔的打包实参**只 free 结构体、
不清内容** —— 那枚 `Vb6HostWrap` 的引用数是 1，等于**移交**给了接收方（集合）。而集合这一侧：

- `vb6_Collection_Release` 的逐枚循环：只认 `vb6_ComObject_IsVb6Wrapper`；
- `vb6_Collection_Remove`：同一道判据。

宿主包装器两处都不进，于是每枚元素的那一发引用永远没人放 → 包装器本体（含 24×64 的
名字表）与它替载体持有的那一份引用一起漏。

### 量出来的尺寸

探针 `.temp/probe_coll5`：`c.Add inner : c.Remove 1` 两万轮，x86。

| 作业 | 峰值工作集 |
|---|---|
| `Base.exe`（空循环两万次） | 6,144 KB |
| `Work.exe`（两万轮 Add/Remove，修前） | **73,204 KB** |
| `Work.exe`（同上，修后） | **9,564 KB** |

增量 67,060 KB / 20,000 ≈ **3.35 KB/轮**，与 `sizeof(Vb6HostWrap)` 对得上
（`IDispatch` 8 + `refs` 4 + `target` 8 + `ownsTarget` 4 + `names[24][64]` 3,072 ≈ 3.1 KB，
再加分配器开销）。

口径提醒：进程退出后 `Process.PeakWorkingSet64` 读 **0**，不能用；本格的做法是
`Start-Process -PassThru` 后 15ms 轮询 `WorkingSet64` 取最大值。

## 三、修法

`src/rtl/core/vb6forms/uc/detail/uc_collection_api.inc`（一处，34 增 7 删）：

```c
static void vb6_coll_dropHostWrap(vb6_VARIANT* v) {
    if (!v || v->vt != vb6_vtDispatch || !v->pdispVal) return;
    if (!vb6_UC_IsHostWrap((void*)v->pdispVal)) return;
    IDispatch* d = (IDispatch*)v->pdispVal;
    v->pdispVal = NULL;          /* 先摘指针再放 */
    d->lpVtbl->Release(d);
}
```

两个调用点都换成「工程类包装器 → `vb6_ReleaseObject`；其余 → `vb6_coll_dropHostWrap`」：

- `vb6_Collection_Release` 的逐枚循环；
- `vb6_Collection_Remove`。

判据用 `vb6_UC_IsHostWrap`（`uc_hostmodel.c:687`，从后往前扫表、只答包装器本人），
不碰真宿主对象（HWND / UC 实例 / 字体）一个空字段。`HW_Release` 到 0 时会按 `ownsTarget`
把载体引用还给内层 Collection，所以内层表也跟着正确回收 —— 修前那一份引用同样漏着。

## 四、读数与门禁

行为探针 P（修后，与修前逐字相同，说明改的是寿命不是语义）：

```
S0 outer.Count=1
S1 elem-isNothing=False  S1 elem.Count=1  S1 elem(1)=7  S1 err=0
S2 elem.Count=1 elem(1)=9
S3 outer.Count=1 keep.Count=1
S4 keep.Count=1 keep(1)=9
```

本机门禁（改后 RTL，`C3_NO_OBJCACHE=1`）：

- `ucslider_px.ps1`（x86）：
  `cw=1020x539 scale=1.25 A1.bg=0.899 A2.knobPngBlue=1135 B.slider4PureBlack=0 D.dragGreen=1781->1781 top=256 PASS`
- `ucslider_wheel.ps1`（x86）：
  `cw=816x431 scale=1 green_before=0 green_after=1062 alive=True PASS`
- `tests/b129_coll_lifetime`（x86）：
  `A-count=2 / A1-terms=2 / A2-terms=4 / B-alive=1 / B-terms=5 / C-inner=1`

GA：`5220a1cb` 推到 github 后**没有**触发 run（`actions/runs?head_sha=5220a1cb` 的
`total_count=0`，远端 head 已确认是该提交），按 `ci.yml` 规则 4 用
`gh workflow run ci.yml --ref dev` 补跑 → run `46948195587`，**23/23 success**。

## 五、边界与下一步

- 本格只修「集合持有宿主包装器」这一条所有权链。`vb6_ComDropPackedHostArgs` 的
  「只 free 结构体、不清内容」是宿主分岔的既有口径，未动 —— 它成立的**前提**正是接收方
  会接管那枚引用，现在集合这一侧真的接管并归还了。
- 宿主分岔里还有别的「借用不计数」落点（字体、UC 实例这些按结构体直读的伪对象）。
  它们是否也有同类漏，得用同一把工作集尺子逐档量，不能由本格的结论外推。
- 顺带记一条工具的坑：`gh api .../runs?head_sha=<sha>` 是判断「推送是否触发 CI」最快的
  答案，比 `gh run list` 的最近 N 条可靠（后者会被别的 workflow 挤掉）。