# 066 GetObject 失败要落 Err，Excel 导出才走 CreateObject（第 375 格）

## 一、病象

`tests/VBFlexGridDemo` 的 **Export to Excel**：真机点下去 Excel 启动、表格写进工作簿；
C3 编出来的同一份源码点下去**没有导出**（Excel 不启动，用户看到的是程序随即退出）。

## 二、真机对照（`.temp/probe_excel`）

把探针工程里 `Form_Load` 换成 demo 处理器开头那几行的同样写法（`On Error Resume Next` →
`GetObject` → 失败则 `CreateObject` → `Workbooks.Add` → 读 `Worksheets.Count` → `Quit`），
读数落文件。Excel 本机已装（`HKCR\Excel.Application` 有 CLSID），但**没在运行**：

| 行 | 真 VB6 | C3（修前） |
|---|---|---|
| `Set o = GetObject(, "Excel.Application")` | `g1=429 nothing=True` | `g1=0 nothing=True` |
| `Set o = CreateObject("Excel.Application")` | `c1=0 nothing=False` | 未执行 |
| `o.Workbooks.Add` | `wb=0 nothing=False` | 未执行 |
| `wb.Worksheets.Count` | `sheets=1` | 未执行 |
| 收尾 | `done`，`exit=0` | `done`，`exit=0` |

C3 只在 stderr 打了一行
`vb6_GetObject: failed for "Excel.Application": 0x800401E3`，**`Err.Number` 仍是 0**。

## 三、根因

`vb6_GetObject`（`vb6com.c`）的三条失败腿只 `fwprintf(stderr, ...)` 然后 `return NULL`：

- `CLSIDFromProgID` 失败；
- `GetActiveObject`（或 `IPersistFile::Load`）失败 —— 本例就是这一条，Excel 没在跑；
- `QueryInterface(IID_IDispatch)` 失败。

而 VB6 的 GetObject 失败是**运行期错误**：同句真机答 **429**（ActiveX component can't create object）。
demo 的处理器正是拿这个当分叉：

```vb
Set ObjExcel = GetObject(, "Excel.Application")
If Err.Number > 0 Then
    Err.Clear
    Set ObjExcel = CreateObject("Excel.Application")   ' ← C3 永远走不到
    ...
```

`Err=0` 于是整段 `CreateObject` 兜底被跳过，`ObjExcel` 保持 `Nothing`，处理器落到
`MsgBox "Connection to Microsoft Excel failed."` 后 `Exit Sub` —— 导出不发生，Excel 也不会启动。
（`MsgBox` 在 C3 里是真实的 `MessageBoxW`，不是空桩。）

## 四、修

三条失败腿一律改问同一枚错误框：

```c
vb6_ComFailCreate(hr, progId);   /* 429 + 标准描述；与 CreateObject / NewObjectClsid 同一条通道 */
return NULL;
```

即 GetObject 与建对象那五条腿共用一处分档主人，不再各写一份。

## 五、验收

1. **探针**：修后 C3 与真机逐行相同 —— `g1=429 nothing=True` / `c1=0 nothing=False` /
   `wb=0 nothing=False` / `sheets=1` / `done`，`exit=0`。
2. **真实 demo**（`tests/VBFlexGridDemo` 原样构建，`.temp/flexout375`）：`BM_CLICK` 点
   **Export to Excel** 后主进程 `alive=True`，Excel 进程数 `0 → 1`；用户复验："可以弹出 excel
   写入数据"。
3. **门禁**：`com_server_error_frame` 的 R6 原本钉 `vb6_ComFailCreate` 出现 **6** 次
   （1 def + CreateObject 3 腿 + NewObjectClsid 2 腿）。GetObject 的三腿是同一个错误框，
   按规矩**登记**：计数 6 → 9，并同批新增一条定点 —— `vb6_GetObject` 体内必须恰好 3 处
   `vb6_ComFailCreate(hr, progId);`（少一枚就是某条腿又静默交回 NULL）。
   第一次 push（`071462c3`）GA 22/23，红的就是这条未登记的 R6；登记后
   `6c89e17e` 的 GA `47068066220` **23/23 success**。
   本机同批：`check_com_latebind_guard` PASS、`check_class_refcount_authority` PASS、
   `check_variant_i8_coverage` PASS、`check_com_server_error_frame` PASS。

## 六、提交

- `071462c3` — `fix: GetObject 失败落 Err 429，Excel 导出才走 CreateObject（第375格）`
- `6c89e17e` — `test: GetObject 三腿登记进 com_server_error_frame（6→9，第375格）`
- 本文件（`[skip ci]`）

## 七、旁注

同族但未在本刀处理：`GetObject(pathName, progId)` 从文件加载失败时 VB6 的号并不总是 429
（`IPersistFile::Load` 失败有自己的描述）。本刀只把「能不能拿到对象」这一问收进统一出口，
文件加载那支的真实号要不要另分，等有语料再做。