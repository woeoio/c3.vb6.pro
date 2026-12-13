# CheckBoxCombo 1.4.1 demos —— C3 编译攻坚探针

来源: `C:\Users\Administrator\Downloads\Compressed\CheckBoxCombo 1.4.1`（作者 P.G.B. Prasanna / PGBSoft，2018-2019）。
一个多选自绘 ComboBox 用户控件（`CheckBoxCombo.ctl`，~152KB，子类化父窗体 + hook + owner-draw + MONITORINFO），配两个 demo 工程。

## 落位（本会话已放置，未 git 跟踪 → 不触发 vbp_fixture_census）
- `tests/CheckBoxComboGeneral/prjCheckBoxCombo.vbp` —— General Demo（`Control/CheckBoxCombo.ctl`）
- `tests/CheckBoxComboDatabase/prjDatabaseDemo.vbp` —— Database Demo（同一份控件 + ADODB 后期绑定 + `dbDemo.mdb`）
- 两控件**逐字节近乎一致**（151997 vs 151996），同一前端阻塞。

## 架构：必须 x86（用户明确）
VB6 遗留：`Declare` 用 `Long` 存指针（`LoadLibrary(... lpLibFileName As Long)` + `StrPtr`、`FreeLibrary(hLibModule As Long)`、子类化 hWnd/hook 存 Long），x64 会截断。所有编译一律 `--arch x86`。

## 引用路径
- General vbp: `stdole2.tlb` 绝对 `C:\Windows\SysWOW64\stdole2.tlb`（OK）。
- Database vbp: 相对 `..\..\..\..\..\..\Windows\SysWOW64\stdole2.tlb`，从新目录**碰巧**仍解析到该文件（深度凑巧），但脆弱 —— 加入 GA 前应规范化为绝对路径，与 General 一致，避免依赖目录深度。
- Database 运行期（非编译）: 需 `dbDemo.mdb` + Jet/ACE OLEDB Provider（`Microsoft.Jet.OLEDB.4.0`）；ADODB.Recordset 走 `CreateObject` 后期绑定，编译期不需要 typelib。

---

## 阻塞 1（前端，唯一 VB 错，已最小复现 + 根因钉死）
`CheckBoxCombo.ctl` 三个 `Public Enum` 各含成员 `[None]`（VB6 用方括号转义保留字 `None`）：
```
Public Enum eLTDisplayMode   : [None] / [Scrolled] / [Autosized]
Public Enum eSortOrder       : [None] / [Alphabetical] / [InverseAlphabetical]
Public Enum eDelimiterConcatChar : [Chr(28) - File separator] ... / [None]
```
C3 报 4× `VB3002 重复声明: 'none' / '[none]'`（真实行号被 C3 映射到声明区 402/412，实际枚举在 438/444/454；3 个 `[None]` → 第2、3 个撞键 → 2 次重复 × `[None]`与`None`两种登记 = 4 错）。

**根因**：`semantic_analyzer_decl_type.cpp` ~207-252 把每个枚举成员按**裸名** `symTab_.define()` 进扁平表（`[None]` 与剥离括号的 `None` 各注册一次）。跨枚举同名成员在扁平表撞键 → `symbol_table.cpp:334 define 失败 → SemDuplicateDeclaration`。现有 `Fix 018`（symbol_table.cpp:143-153）只对 **`isBuiltin`** EnumMember 做 first-wins 跳过，用户枚举没走这条路。

**VB6 语义**：枚举成员**按枚举作用域**隔离，`EnumA.None` 与 `EnumB.None` 是两个不同符号、可不同值；裸名引用仅在唯一时才合法。C3 目前是"全局裸名 + first-wins 值"，无法区分不同枚举的同名成员（本例都=0 恰好对，但不同值会错）。

**最小复现**（旧编译器必红，做 fixture 用）:
```vb
Public Enum eA : [None] : [X] : End Enum
Public Enum eB : [None] : [Y] : End Enum
Public Enum eC : [None] : [Z] : End Enum
' Main: a=eA.None : b=eB.None : c=eC.None
```
→ `error VB3002 重复声明 'none'`（×2）。`.bas` 与 UserControl `.ctl` 都触发。单枚举含 `[None]` 不触发（说明方括号转义本身 C3 支持，问题只在**跨枚举同名**）。

**修复方向（= 第375刀，语料级前端作用域改动，勿在长会话尾仓促）**：
1. 枚举成员符号按枚举分键（如 `lower(name)+"$em$"+lower(enumName)`），允许跨枚举同名共存；同时保留裸名 first-wins 别名供无限定引用（VB6 里无限定同名本应在使用点判歧义，可先宽容 first-wins，但**限定访问必须取本枚举的值**）。
2. 后端 `cgen_expr_member_m22_module.inc` 的限定成员访问（现走扁平 `lookup(member)`）需改为按**接收者枚举类型**取对应成员值 —— 否则两个同名不同值成员会取错。
3. 回归锁：b791 最小夹具（上面 eA/eB/eC，各 `[None]` 给不同值以同时锁"不报错"与"限定取值正确"）+ 全 emit-manifest 语料校验（枚举成员引用极普遍）。

---

## 阻塞 2 起（后端 cl，多刀，ComCtlsDemo 同族）
仅在**本地临时把 3 个 `[None]` 改成唯一名 + 同步引用**绕开阻塞1后，General Demo 才进发码；随后 `--arch x86` 完整编译 → **113 条 cl 错、无 exe**（错误全在 `CheckBoxCombo.c` 101 + `frmCheckBoxComboDemo.c` 11）。按码分布：

| 码 | 数 | 独特签名（去重） | 族 |
|---|---|---|---|
| C2065 未声明 | 71 | `vb6_ctrl_subproc_{chkSelectAll,cmdAdd,cmdClear,cmdRemove,cmdReset,cmdSelectList,optBackColor,optFont,optForeColor,optLongestTextMode,optSort}`；`vb6_hwnd_cmbComboCheckBox`；`cmbComboCheckBox`；`vb6_UserControl_Name`；`ActiveControl` | 控件/子控件/事件槽/UC 内建属性引用**发码缺符号** |
| C2224 | 19 | `.OLEDropMode` / `.OLEDragMode` left of '.' 非结构 | 控件属性类型给成非结构（成员访问目标档错） |
| C2440 | 9 | `void* → vb6_VARIANT`(如 1032/1535/2115/2346)；`vb6_VARIANT → int`(1373/1374/1377/1379) | 老 VARIANT↔标量/指针 coercion 族（参 353/356/358/365） |
| C2198 实参过少 | 6 | `vb6_ChkLong`、`vb6_ReleaseObject`、`vb6_ComPackVariant` | 这些 RTL 出口的实参装配缺（参历史同类） |
| C2106 | 3 | （布尔/对象操作数档） | 待展开 |
| C2102 | 2 | | 待展开 |
| C2039 | 1 | | 结构成员不存在 |
| C2064 | 1 | | 项未作为函数调用 |

**注意**：这些是**发码/后端**缺口，不是 demo 源码问题；与阻塞1（前端）分开。`vb6_ctrl_subproc_*` / `vb6_hwnd_<childCtl>` 未声明提示：UserControl 内**子控件实例/hwnd 句柄**与**控件事件子过程符号**的 codegen 没发出来（ComboBox 子控件 `cmbComboCheckBox` 是嵌在 UserControl 设计块里的），需要按 ComCtlsDemo 那套在真语料上插桩定位每条发码路径。

## 建议开刀顺序（均 --arch x86）
1. **375**：枚举 per-enum 作用域（前端，b791 夹具 + 全 GA）—— General+Database 共同的第一道门。
2. 逐族解后端：先 C2065 控件符号（最大簇 71），再 C2224 OLEDropMode/DragMode，再 C2440/C2198。
3. 每族照 ComCtlsDemo 五步闭环：throwaway 在位插桩 → 定位主人 → 最小 A/B 活靶夹具 → 修 → bless → 账本（账 #305 续刀）。
4. demo 整链编过后，再决定 `vbp_fixtures_unregistered.txt` 登记 or 升 `Test-VbpBuild` 硬门（参 ComCtlsDemo 先例）；emit-manifest 加 `tests/CheckBoxCombo*/**` 各行。

## 复现命令
```powershell
# 全量 C3 已就位 (.build\C3.exe)
.build\C3.exe tests\CheckBoxComboGeneral\prjCheckBoxCombo.vbp --arch x86 --output-dir <out>   # 前端: 4x VB3002 [None]
# 绕开枚举后看后端规模: 临时改三份 [None] 唯一名 + 同步引用, 再同上, 读 <out>\c3-error.log
```

## 本会话状态
- 两 demo 已放入 tests/，**未 git add**（不脏 census）。
- `src` 无改动；阻塞1的临时改名已回退，控制文件为原始 VB6 源。
- 未做 bless / 未登记 GA / 未补账 —— 等第375刀及后续按闭环推进。


---

## 第375刀 已完成 —— 枚举 per-enum 作用域（阻塞 1 修复）

**修法**（4 文件，无 CCodeGen 类成员改动；但改了 `Symbol` 结构 → 跨 target 布局变更 → 必须删 `.build` 全量重建，同 354 ABI 教训）:
- `symbol_table.cpp` `define`: 新符号是用户 `EnumMember` 且同键已有 `EnumMember` → first-wins 跳过、**不报 VB3002**（仅两边都是 EnumMember 才让位，别的 kind 重复照常报错）。
- `symbol_table.hpp`: `Symbol` 加 `std::unordered_map<std::string,long long> enumMemberValues`（key=去括号 lower 成员名）。
- `semantic_analyzer_decl_type.cpp` `visit(EnumDecl)`: pass1 + pass2 都把成员值写进 `enumSym->enumMemberValues`（按**本枚举**逐成员，权威值源；pass2 顺带避开扁平裸名跨枚举串值污染）。
- `cgen_expr_member_m22_module.inc` 限定 `Enum.Member`: 先查 `objSym2->enumMemberValues[lower(member)]` 命中即内联该枚举措的值；未命中回落原扁平/`vb6_enum_Enum_member` 符号名路径（跨模块外部枚举保持旧行为）。

**为什么零 emit 回归**: 现有已 bless 语料里若有跨枚举同名成员，早就在旧 C3 报 VB3002 编不过 → 不在 bless 集; 单枚举（无碰撞）时 `enumMemberValues[lower] == 扁平值 == 同一整数` → m22 内联出的数字不变。

**A/B 活靶 b791**（`tests/b791_enum_scoping_dupname/`，不同值 eA/eB/eC 各含 `[None]`）:
- 旧编译器: emit rc=1、4× `VB3002 重复声明 'none'/'[none]'`、无 exe。
- 新编译器: emit rc=0、build rc=0、运行 `B791-PASS`（eA/None=10、eB/None=100、eC/None=0、Xa=20、Yb=200、Zc=1 全对 → 限定取值 per-enum 正确）。
- run_tests 断言: `Test-Vbp 'b791_enum_scoping_dupname' ... 'B791-PASS'`（登记即 census 认可）。

**效果**: `CheckBoxComboGeneral\prjCheckBoxCombo.vbp --arch x86 --emit-c` 现在 **rc=0（0 VB3002）**，前端阻塞清除；发码里 `vb6_enum_eLTDisplayMode_None=0 / vb6_enum_eSortOrder_None=0` per-enum 声明无冲突。

## 遗留（第376刀起，后端 cl，ComCtlsDemo 同族，逐族在位插桩）
General demo 越过前端后仍 **113 条 cl 错**（无 exe）：C2065×71（`vb6_ctrl_subproc_*` / `vb6_hwnd_cmbComboCheckBox` / `vb6_UserControl_Name` 未声明）、C2224×19（OLEDropMode/DragMode 非结构）、C2440×9、C2198×6 等。

## Database Demo —— 不进 GA（用户定）
`tests/CheckBoxComboDatabase/` **不 git 跟踪、不登记 emit-manifest/census**。原因: 运行期依赖 ADODB/Jet OLEDB（`Microsoft.Jet.OLEDB.4.0` + `dbDemo.mdb`），CI runner 可能无该 provider 环境。其控件与 General 同一份（同 3× [None]），编译期阻塞与 General 一致 + modDataAccess 全 `CreateObject` 后期绑定（编译期不需要 ADO typelib）→ 编译期无独有错误面，故仅需本探针记录、不做 GA 夹具。需要时从 Downloads 源目录手动 `--emit-c`/`--output-dir` 取证。

---

## 第376刀 已完成 —— 嵌套容器控件子类化 WndProc 定义递归化 (C2065 最大簇 vb6_ctrl_subproc_*)

**根因**: 定义侧 `cgen_form_wndproc_subclass.inc` 只扫"顶层 + 容器直接子控件"(1 层), 安装侧 `cgen_form_frame_menu.inc` 的 `subclassContainerChildren` 递归多层 ⇒ ≥2 层嵌套容器里需要子类化的控件 (MouseMove/KeyDown/Click/Validate handler) 被 install 引用却没定义 `vb6_ctrl_subproc_<名>` → C2065。

**修法 (保序)**: 定义侧改 `buildAndPush(ctrl)` 一个构造器 + pass1 顶层 (= 原 loop A 顺序) + pass2 对每个顶层容器 `walkDesc` 递归 (先直接子 = 原 loop B、再深层)。⇒ **≤1 层既有 bless 工程发码逐字节不变**, 仅 depth≥2 追加定义。hwndVar 统一数组感知档。纯 .inc, 无结构变更 → 增量重编 cgen_form.cpp。

**A/B 活靶 b792**: `tests/b792_nested_ctrl_subclass` —— Form→Frame1→Picture1→Text1 (深度3) + `Text1_MouseMove`。旧编译器 build rc=1/C2065 vb6_ctrl_subproc_Text1/无 exe; 新编译器 build rc=0/`B792-PASS`。run_tests `Test-Vbp 'b792_nested_ctrl_subclass' ... 'B792-PASS'`。

**效果**: CheckBoxComboGeneral --arch x86 完整 cl **113 → 101**, `vb6_ctrl_subproc_*` C2065 归零。commit `38ae142c`。

## 剩余簇 (第377刀起, 各自独立主人 —— 别再并刀)
当前 101 cl 错:
1. **cmbComboCheckBox ×55 (C2065)** = `Dim WithEvents cmbComboCheckBox As ComboBox` (UC 里的 **WithEvents 对象变量**, 非 design 子控件; 字段是 `me->cmbComboCheckBox`)。`WithEvents ctrl prop write` (cgen_setlet / cgen_expr_member_form_builtin / cgen_expr_ident_symbol 用 `weVarName`) 把裸名 `cmbComboCheckBox` 直接喂给 `vb6_SetControlText/GetControlText` → 未声明。要么发 `me->cmbComboCheckBox` (对象走 IDispatch), 要么给该 WithEvents 变量发句柄 `#define vb6_hwnd_cmbComboCheckBox` (它是内部某控件的 WithEvents 别名)。定 owner: `knownWithEventsCtrlOrigNames_` 填充 + weVarName 兜底档。b793 拟靶: UC 内 `Dim WithEvents x As ComboBox` + `x.Text=..`。
2. **vb6_UserControl_Name / ActiveControl (C2065, ~5)** = UC 内建 `Me.Name` 属性 + `Parent.ActiveControl` 引用发码缺符号。
3. **C2224 ×19 (`.OLEDropMode`/`.OLEDragMode`)** = 控件属性档被给成非结构类型 → 成员访问崩 (与 353/357 OLEDraggedItem 邻近但不同点)。
4. **C2440 ×9 (void*↔VARIANT / VARIANT→int) + C2198 ×6 (vb6_ChkLong/ReleaseObject/ComPackVariant 实参过少) + C2106/C2102/C2039/C2064** = coercion/实参装配散点。

## Database demo
不进 GA (见上); 本地副本已从工作树移除, 源码在 `C:\Users\Administrator\Downloads\Compressed\CheckBoxCombo 1.4.1\Database Demo\Demo\`。

---

## 第377刀 已完成 —— 类模块 WithEvents 控件变量属性访问发 me-> 限定 (C2065 最大簇 cmbComboCheckBox)

**根因**: `Dim WithEvents cmbComboCheckBox As ComboBox` 在 UserControl(类模块)里绑定 `Controls.Add` 动态控件, HWND 存实例字段 `me->cmbComboCheckBox`。9 个 knownWithEventsCtrlOrigNames_ 消费者(prop get/set、With 块、事件分发、成员读写)都从该 map 取 weVarName; 旧存**裸名** → 类模块方法体内 `vb6_SetControlText(cmbComboCheckBox,...)` → C2065 (55 处)。Form 里同名是文件级全局, 裸名才对。

**修法**: cgen_decl_var.cpp:442 按 `isClassModule_` 存 `me->`+cName (类模块) / 裸名 (form)。字段**声明**走独立 cName (不经此 map) → 不受影响。cgen_with.cpp:217 的 With 块句柄构建: map 值已是 `me->` 前缀 → 直接用作句柄引用; 否则维持 `vb6_hwnd_` 拼接 (form/未命中档不变, 防 `vb6_hwnd_me__` 垃圾)。其余消费者把 map 值当引用直接用 → 类模块自动 me->x。

**效果**: demo 完整 cl **101 → 47**, cmbComboCheckBox 裸名 C2065 55→0、无 vb6_hwnd_me__ 新垃圾。

**A/B 活靶 b793** (tests/b793_withevents_ctrl_me_ref, UserControl + Dim WithEvents cmbX As ComboBox + Controls.Add + .Text=/With/.Width/读): 旧 emit bare=2/build rc=1 C2065; 新 bare=0/build rc=0。锁 `Test-CodegenNote withevents_ctrl_me_ref_shape` (needle `vb6_SetControlText(me->cmbX,`/`vb6_GetControlText(me->cmbX)`; bad `vb6_SetControlText(cmbX,`/`vb6_hwnd_me__`)。setobj/test_form 等既有 WithEvents 夹具无回归。commit `ebb7b7ae`。

## 剩余 (第378刀起, demo cl 47)
- **C2065 ×5**: `ActiveControl` (Parent.ActiveControl 引用未声明)、`vb6_UserControl_Name` (UC 内建 Name)。
- **C2224 ×19**: `.OLEDropMode`/`.OLEDragMode` left of '.' 非结构 (控件属性类型档给成非结构, 与 353/357 OLEDraggedItem 邻近不同点)。
- **C2440 ×10** (void*↔VARIANT / VARIANT→int), **C2198 ×6** (vb6_ChkLong/ReleaseObject/ComPackVariant 实参过少), C2106×3/C2102×2/C2039/C2064 各散点。
逐族在位插桩 + b79x 活靶 (五步闭环)。

---

## 第378刀 开局调查（C2224 OLEDrop/DragMode/Font/Locked/Refresh 19 条）—— 未动产品码，待用户定修法

**精确根因（ground truth，非猜）**: `Dim WithEvents cmbComboCheckBox As ComboBox` + `Set cmbComboCheckBox = Controls.Add("VB.ComboBox",...)` —— Controls.Add 返回 **IDispatch 对象**（emit: `vb6_ComCallObject(vb6_UC_Controls(), L"Add", ...)`），存进字段 `void* cmbComboCheckBox`（=`me->cmbComboCheckBox`）。成员访问分两路:
- **识别属性**(Text/Enabled/Width/ForeColor…): `controlPropWriteFn`(cgen_util_ctrl.cpp ~1015-1530) 命中 → `vb6_SetControlText(me->cmbX, ...)` —— 把对象指针**当 HWND**（`vb6_SetControlText` 实调 `SetWindowTextW((HWND)hwnd,...)`）→ **能编、运行期其实错**（对象指针≠HWND）。
- **未识别属性/方法**(OLEDragMode/OLEDropMode/Font/MouseIcon/Locked/Refresh): 兜底发**裸 C 成员** `me->cmbX.OLEDragMode = v` / `me->cmbX.Refresh()` → void* 取成员 → **C2224**（19 处）。

**blast radius（实测有限）**: 全语料 `Dim WithEvents x As <标准控件>` 仅 **3 处**: demo、`tests/setobj/frmSet.frm`、`tests/test_form/form_test_withevent.frm`（后两者是 Form 模块级）。design-placed 控件走 `vb6_hwnd_` 另一路（不受影响）。

**两种修法（待用户选）**:
- **(A 正确但多站点)**: 当接收者是 `knownWithEventsCtrlVars_` 的 WithEvents 控件变量时，成员 get/set/方法/Set对象属性 **统一改走 COM 分派**（`vb6_ComSetProp(me->x, L"Prop", v)` / `vb6_ComGetDispProp` / `vb6_ComCall(me->x,L"Refresh",...)`），弃用把对象当 HWND 的识别档。→ 编译 + **运行期都对**。影响 3 夹具 + demo 的 emit（CHANGED，需 bless），要全 GA + 逐个 vbp-build 门验证；且需确认 C3 运行期对 Controls.Add 回来的 VB 控件 IDispatch 能 put_/get_ 这些属性（大概率能，标准控件有 IDispatch）。
- **(B 窄但只治标)**: 只把**未识别成员**兜底从裸 `.member` 改成 COM 分派（消除 C2224），识别属性维持句柄访问器（其运行期 object-as-HWND 问题另计）。→ demo 编译继续推进（C2224 归零），但 object/handle 混用根问题仍在，且 Text 等运行期仍可疑。

**建议**: (A) 才是对的，但要一次覆盖 prop get/set/method/Set 四类 + 运行期验证，是独立专注一刀（新会话更稳）。(B) 只是让 demo 继续往下编。二者都配 b794 A/B 活靶（UserControl + `Dim WithEvents cmbX As ComboBox` + Set=Controls.Add + `cmbX.OLEDragMode=/Locked=/Refresh/读`，旧 C2224→新通过）。

**当前 demo 状态**: cl 47（C2065 5 [ActiveControl/vb6_UserControl_Name] + C2224 19 + C2440 10 + C2198 6 + 其余散点）。src 干净，未改产品码。


---

## 第378刀 实现蓝图（A 方案 = 类模块 WithEvents 标准控件变量走 COM 分派）—— 调查完全落定，待执行

**根因/判别（ground truth，两处 emit 对照已坐实）**:
- `decl_var.cpp:450-452` 有意 `cType="HWND"` + `knownObjectVars_.erase()` —— 假定 `Dim WithEvents x As <标准控件>` 存句柄。对 **Form 级 `Set x = <设计控件>`（真句柄）对**（setobj `static HWND cmdW`、test_form form 级）；对 **类模块 `Set x = Controls.Add(...)`（IDispatch 对象）错**（demo `void* cmbComboCheckBox`、b793 `Uc377.ctl`）→ 识别属性 object-as-HWND 运行期错、未识别属性 `me->x.OLEDragMode` 裸成员 C2224×19。
- **`isClassModule_` 判别恰好干净分离**: 全语料 `Dim WithEvents x As <标准控件>` 仅 4 处 —— setobj/test_form(Form,句柄,不受门影响) + demo/b793(类模块,对象,受门影响)。类模块 → COM；Form → 句柄（不变）。

**回归面**: 仅 b793（我的夹具，`Set cmbX = UserControl.Controls.Add(...)`，需把 Test-CodegenNote needle 从 `vb6_SetControlText(me->cmbX,` 更新为 COM 形）+ demo。setobj/test_form 发码零变化。

**COM helper 签名**（`src/rtl/core/vb6com/vb6com.h`）:
- `vb6_ComSetProp(void* disp, const wchar_t* name, void* packedValue)` — 属性写
- `vb6_ComSetPropArg(void* disp, const wchar_t* name, void** args, int32_t argc, void* packedValue)` — 参数化属性写
- `vb6_ComGetIntProp(void* disp, const wchar_t* name)` — 数值/整读
- `vb6_ComGetObjectProp(void* disp, const wchar_t* name)` — 对象读（返回 IDispatch*）
- `vb6_ComCallObject(void* disp, const wchar_t* method, void*[] args, int32_t argc)` — 方法/对象
- 值装箱：`vb6_ComPackBSTR/Int/Value/Object`（复用 `controlPropValueExpr` 同款装箱口径；参照 `cgen_util_comwrite.cpp`）
- 对象型属性 Set：`vb6_ComSetObjectProp(...)` / 参照 cgen_setlet Set 档

**接收者操作数**: 用 `knownWithEventsCtrlOrigNames_` 的值（377 已给类模块加 `me->` 前缀）→ `weVarName`，确定带 `me->`，不依赖泛型路径的字段解析（避免又丢 me->）。

**待门控站点（6 处，均: `witheventsCtrlObjVars_.count(lower)` 为真 → 不发句柄/裸成员，改发 COM）**:
1. `cgen_assign_stmt_special.inc:516-528` 识别属性**写** → 改 `vb6_ComSetProp(weVarName, L"<Member>", pack(val))`
2. `cgen_expr_member_form_builtin.inc:583-591` 识别属性**读** → 数值 `vb6_ComGetIntProp(weVarName,L"..")` / 对象 `vb6_ComGetObjectProp` / 串按现有读装箱
3. `cgen_assign_prop_write.inc:568-590` **默认属性写** + `:616` **With 块 WithEventsCtrl 写** → COM 默认成员/参数化
4. `cgen_setlet_set_rhs.inc:918`（Set 右值/对象属性绑定）→ 对象属性 Set 走 `vb6_ComSetObjectProp`；裸 `Set x = <obj>` 维持字段拷贝（已是对象，OK）
5. `cgen_util_ctrl.cpp:3040-3046`（`ctrlDefaultProp` 默认属性折叠）+ `:2872`（`ctrlObjectRefExpr`）→ 类模块对象变量不按 HWND 默认折叠（交 COM 默认成员）
6. `cgen_expr_call_arg_emit.inc:66` / `cgen_expr_ident_symbol.inc:167`（裸值/实参档位）→ 对象变量交出对象（`me->x`）非句柄
- `cgen_with.cpp:207-219` With 检测：obj-var 的 WithObjKind 仍走 WithEventsCtrl 但块内成员经 #1/#3 门 → COM（或改 WithObjKind 为 COMObject 复用既有 COM With 路径）
- 方法调用（`.Refresh`）：走既有 `knownObjectVars_` COM call 或成员 obj dispatch

**基础编辑**:
- `cgen_state.inc:842` 后加 `std::unordered_set<std::string> witheventsCtrlObjVars_;`
- `decl_var.cpp:449-452`: 拆 isClassModule_ —— 真→ `witheventsCtrlObjVars_.insert(lower16)`（不改 cType、不 erase knownObjectVars_，保留泛型 COM）；假→ 维持现有 `cType="HWND"; erase`。
- 各站点按上表加 obj-var 门改发 COM。

**验证闭环（铁律）**: 全量重建 `.build/C3.exe` → demo `--emit-c` 后 `cl` 错误里 **C2224 归零**（+ 观察 object-as-HWND 识别属性一并变 COM）；**setobj/test_form `--emit-c` 发码 diff 为空**（证明门未触及 Form）；**b793 emit 变 COM**→同步 `run_tests.ps1` 的 Test-CodegenNote needle/bad；b794 新活靶（UserControl + Controls.Add + OLEDragMode/Locked/Refresh/Font 三态 get/set/method）；authority + `check_uc_array_event_sites` 结构锁不破 + PS5.1 + census → 推 GA → 从 CI manifest `rebless -Bless`（demo CHANGED + b793 CHANGED）→ 账本 `账 #305 第378刀`（CRLF 字节级追加）。

**风险**: 6 站 × 4 形态 + 值装箱口径 + With/call-arg/default 交互，需多轮 emit 迭代；是近期最大表示级刀，务必每形态都 emit 验证，勿只消 C2224 就算成。


---

## 第379刀 蓝图（demo 剩余 C2065×5 = ActiveControl 簇 + UserControl.Name）—— 待实现

**现场（ground truth）**: demo `tests/CheckBoxComboGeneral/Control/CheckBoxCombo.ctl` 编到 C3 诊断只剩 warning，但 cl 阶段仍 exit-2，残 5 处 C2065：

1. **`UserControl.Name` ×2**（行 836/915 活动，另 985/1069/1119 注释）——`MsgBox ..., vbExclamation, UserControl.Name`。走 `hostPseudoRtlSymbol`（object="UserControl", member="Name"）→ 拼 `vb6_UserControl_Name`，但 `src/rtl/core/vb6rtl/vb6rtl_userctl.h` 宿主伪全局表**无 Name**（有 ScaleWidth/Height/ScaleMode/hDC/Enabled/MousePointer/MouseIcon/OLEDropMode/Picture/BackColor/ForeColor/Font/…）→ 未声明 → C2065。
2. **裸 `ActiveControl` ×3**（行 1490/1513/3603）——`If Not <控件> Is ActiveControl Then`。裸标识符（隐式 `Me.ActiveControl`）**不进 hostPseudo**（那是 `UserControl.<成员>` 限定访问才走）→ 落到未知裸标识符兜底 → 发全裸 `ActiveControl` → C2065。emit 形如 `vb6_hwnd_lstListCheckBox == ActiveControl`、`me->cmbComboCheckBox == ActiveControl`。

**既有可复用**:
- 限定成员 `.ActiveControl` 已处理：`cgen_expr_member_form_builtin.inc:491` → `lastExpr_ = "(int32_t)(intptr_t)vb6_Screen_ActiveControl()"`；`.ActiveForm` 同理。`vb6_Screen_ActiveControl(void)` 返回 `void*`（Active control HWND，`vb6rtl_system.c:654`）。
- UC 实例名设施：`uc_host.c` 有 `vb6_UC_HwndOf`、`vb6_UC_DesignSlotOf(inst,name)`、design slot 带 `->name`；`vb6_UC_ScaleWidthOf/ScaleHeightOf/TextWidthOf/TextHeightOf` 家族 + c3rtl.rc 导出 + `vb6forms_uc_internal.h` 声明——镜像它们加 `vb6_UC_NameOf`。
- UC 自属性影子宏表：`cgen_form.cpp:315-332`（`#undef/#define vb6_UserControl_ScaleWidth vb6_UC_ScaleWidthOf((void*)me)`）——只 .ctl 实例方法体（有 `me`）。

**修法**:
- **Fix-A（Name）**: 新增 RTL `BSTR vb6_UC_NameOf(void* inst)`（取实例注册名，回退类名/空 BSTR）→ 在 c3rtl.rc 导出、vb6forms_uc_internal.h 声明；cgen_form.cpp 影子表加 `extern BSTR vb6_UC_NameOf(void*); #undef vb6_UserControl_Name / #define vb6_UserControl_Name vb6_UC_NameOf((void*)me)`。使 `vb6_UserControl_Name` 引用展开为实例名调用。
- **Fix-B（ActiveControl）**: 在**类/窗体模块裸未知标识符兜底**处（`cgen_expr_ident_symbol.inc` 未知→裸名那条，先精确定位行）识别 `lower=="activecontrol"` → `lastExpr_ = "vb6_Screen_ActiveControl()"`（void*，供 `Is`→`==` 指针比较；**不用** int 转型版，因这里左右都是指针/HWND）。仅当非已知符号时兜底，避免遮蔽同名局部/控件。

**运行期留档（非本刀）**: 378 后 `cmbComboCheckBox` 是 IDispatch 对象，`me->cmbComboCheckBox == vb6_Screen_ActiveControl()`（HWND）运行期永不等；VB 真义是 `UserControl.ActiveControl` 返回**控件对象**做对象同一性比较。demo build-gated 先只消 C2065；对象型 ActiveControl 身份比较另起运行期刀。

**A/B 活靶 b795**: `.ctl` 含 `MsgBox "x", vbOK, UserControl.Name` + `If Not c Is ActiveControl Then`，断言 emit `vb6_UC_NameOf` / `vb6_Screen_ActiveControl` 出现、`vb6_UserControl_Name`/裸 `ActiveControl` 不出现（Test-CodegenNote 形状锁；或 Test-Vbp 若可跑）。

**验证闭环**: 重建 C3 → demo C2065 归零（`== ActiveControl`/`vb6_UserControl_Name` 裸符消失）→ 权威扫全语料无新 C2065/C2039 → setobj/test_form/b793/b794 零回归 → 结构锁/PS5.1/census → 推 GA → rebless -Bless（demo CHANGED + b795 ADDED）→ 账 #305 第379刀。

**风险**: 裸标识符兜底点要准（别误伤已知符号/其它裸名）；`vb6_UC_NameOf` 实例名来源若缺要安全回退（空串）；与 378 的对象/句柄运行期分歧已单列，不混入本刀。
---

## 第386刀已合 dev → 第387刀起点（item 已在 listbox、下拉弹窗子系统待建）

**结论先行**: demo 现在**两个 CheckBoxCombo1/2 都创建+显示、CBC.exe 不崩、item 一条没丢**——只是"点下拉弹出可勾选列表"这层是第386刀明确搁置的架构活,另开本刀。

### 运行时铁证（本会话实测,勿重复劳动）
`_probe87` 起 CBC.exe → `EnumChildWindows` + `SendMessageW(h, LB_GETCOUNT=0x018B)`:
- `L@… vis=False items=20`（FillCountryList, frm:968 `CheckBoxCombo1.AddItem arrCountryList1(i), i+1`）
- `L@… vis=False items=10`（FillItemList, frm:990-999 `.AddItem "ItemN"`）
→ **items 全进了各自隐藏的 `lstListCheckBox`**（`vis=False` 是 VB6 设计本意: 平时藏、点下拉才弹）。所以第387刀**不是 add 路径坏了,是"弹窗+显隐+自绘勾选框"没做**。
- 附: C3 给原生控件注册的 Win32 类名是**单字符**（`L`=ListBox / `C`=ComboBox / `B`=Button / `S`=Static / `E`=Edit / `V`=VB6_UserControlHost）,但 `L` 收 `LB_*` 正常（LB_GETCOUNT 拿得到）——枚举判据别按标准 `LISTBOX` 全名匹配。

### 第386刀落点（已在 dev,回顾用）
- `src/rtl/core/vb6forms/uc/uc_controls.c::vb6_UC_ControlsAdd` 加 `VB.` 前缀原生分支（ComboBox→COMBOBOX/CBS_DROPDOWNLIST 等）,用 `vb6_CreateControl` 建真子窗 + `vb6_HostObj_Register`,返裸 HWND。
- `src/backend/detail/stmt/cgen_setlet_set_prop.inc:~823` isComMarker_ SetRef 分支 emit 前补 `value = comObjectRefFromCallExpr(value)`（裸 `vb6_ComCall(...)` VARIANT* → `vb6_ComCallObject(...)` 对象指针,修 MouseIcon AV@0x9）。
- `src/rtl/core/vb6rtl/vb6rtl_compat.c::vb6_ObjPtr` 首字 NULL **且 `vb6_uc_findByInstance` 命中（仅已登记 UC 实例）** → 交共享静态 0x800 safe-scan 区,让 VB6 self-subclasser 的 `zAddressOf` 优雅返 0（修 demo UC 自指 AV@0x1C）。**注意**: 收窄前用宽判据 `[0]==NULL` 把 b445 W11-n 从 7 打成 0（类槽 refcount 回归）——第387刀若再碰 ObjPtr 务必只对已登记 UC 实例。
- dev commits: `850bad63`(①②) `744dc067`(③宽) `07e43917`(bless+b802) `df6adaa1`(③收窄) `9ecd7389`(b802 入库+manifest) `81d2cb74`(note 修) `fca94744`(账本 #305 第386刀)。CI: blade-386 run 49103201471 全绿、dev run 49104134698 全绿。emit-manifest 1396 行(K1..K3 齐、hermetic 等集)。

### 第387刀分解（有依赖顺序,① 是地基）
**① `Control.hWnd` host-pseudo 属性（最小、先做）**
- 现状: UC `SethWnd`（ctl:1584-1596）`lhWndCombo=cmbComboCheckBox.hWnd` / `lhWndListBox=lstListCheckBox.hWnd` / `lhWndEditBox=FindWindowEx(cmbComboCheckBox.hWnd,0,...)` → trace 满屏 `ComGetProp "hWnd" not found`（receiver 是原生 HWND,host 模型没暴露 `hWnd` 属性）。
- 照第380刀 `UserControl.Name` 先例: `common/host_pseudo.hpp` 加行 `{对象,"hWnd","hWnd",<整型>,HPF_*}`, `src/rtl/.../vb6forms_*.c` 给 `extern` + 定义返回该宿主窗口句柄, 同步 `scripts/check_host_pseudo_table.ps1` 行数（当前 63→64）。
- 目标控件集: `ComboBox`/`ListBox`/`Control`/`TextBox`…（至少先盖 demo 用到的 ComboBox+ListBox+Parent）。定"裸控件变量（me->cmbX / knownFormControls_ / host 登记的 HWND）`.hWnd` → 直接交 HWND"这条判据。
- 靶: 新建 b803 靶（或扩 b802）: UC 里 `Dim WithEvents c As ComboBox : Set c = Controls.Add("VB.ComboBox","c") : lh = c.hWnd` → emit 出真句柄取回、SetProp/FindWindowEx 不再 miss。

**② 动态 Add 的 combo 的 WithEvents 事件汇**
- `cmbComboCheckBox`（ctl:512 `Dim WithEvents ... As ComboBox`, 1554 动态 Add 取得）的 `KeyDown`(1417)/`Change`(1465)/`Click`/`DropDown` 要能回到 UC 的 `Private Sub cmbComboCheckBox_*`。`lstListCheckBox`（ctl:22 设计子窗, WithEvents 声明 514 被注释）同理要能接 `Click`(1373) 等。
- 关联第378刀（`Dim WithEvents x As 标准控件` → 成员 handler 落泛型 COM 分派 `witheventsCtrlObjVars_`）——本刀是**反向**: 要让外部事件**进得来**（sink 建立到动态/原生控件 HWND）。查 C3 现有设计期控件 sink 机制（`vb6_UC_Sink*` / `events`/`eventsOwned` 结构,见 CheckBoxCombo.h 类定义尾部）能否覆盖 `Controls.Add` 出来的原生控件。

**③ ShowDropDown/HideDropDown 弹窗 + 勾选框 owner-draw（最重、碰全语料 UC 风险最高）**
- `ShowDropDown`(1647-1743): `GetWindowRect lhWndCombo` 定位 → `SetWindowLong .hWnd GWL_EXSTYLE WS_EX_PALETTEWINDOW|WS_EX_CLIENTEDGE` → `ShowWindow SW_SHOWNORMAL` → `.Refresh` → `SetParent .hWnd GetDesktopWindow` → `SetWindowPos HWND_TOPMOST`。`HideDropDown`(1746+) 还原。触发口: native combo 点下拉箭头需拦 `WM_COMMAND CBN_DROPDOWN`（取消 native 空列表、改弹自绘 listbox）——正是第386刀 stub 让它 bail 的 `DoSubclass`/`SetHook`/`ssc_Subclass` 族。
- owner-draw 勾选框: combo 列表项左侧的 checkbox 位图（`bSub=0x33/0xE9` 那套方法签名扫描 + `WM_DRAWITEM`/`WM_MEASUREITEM`）。
- 决策点: (A) 给 VB6-native-vtable 兼容层真做出来（大、动 UC 类布局）, 还是 (B) 在 C3 里换一条"不靠 VB6 内存自省"的下拉实现（拦 CBN_DROPDOWN 走正常 WM 派发, 不经 ssc_Subclass thunk 那套）。倾向 B——但 B 仍是全语料 UC self-subclasser 族的共性问题,先只做 demo 需要的最小拦法、留 hook。

### 起手 checklist（新会话）
1. `git -C . rev-parse HEAD` 确认在 dev `fca94744` 或更新; `git fetch github`。
2. 建分支 `blade-387`。
3. 先只做 ①（Control.hWnd host-pseudo）→ 重建 C3.exe（touch c3rtl.rc）→ b802/b803 验 `SethWnd` 不再 miss + 全 authority/census/结构锁（**check_host_pseudo_table 63→64**）→ 分支 CI 全绿 → 合 dev。
4. ②、③ 各自独立刀、独立分支,别并一刀。
5. 一律 `--arch x86`; 改 `src/rtl/**` 必重嵌 C3.exe; 账本 `ai/C3_FIX_HANDOFF.md` CRLF+BOM 字节级追加 `账 #305 第387刀` 起。


## 第389刀 已修复 (b804, 账 #305 第389刀) —— 下拉镜像收得回去 (点别处 / 切走 / 最小化)

**用户读数**: CheckBoxCombo1/2 现在显示正常、点 dropdown 能展开 items, 但点开后鼠标点别处**收不回去**;
甚至把 exe 最小化, 下拉列表还留在桌面上。

### 根因 (388 的收起通道是死的)

388 只给 mirror 装了 `WM_KILLFOCUS → SW_HIDE`。实测 (GetGUIThreadInfo + 枚举):

```
打开后: active=form  focus=<原来的 Edit, 一直没变>  capture=<native ComboLBox>
mirror style=0x54A00001 (WS_CHILD|WS_VISIBLE|...), parent=GetDesktopWindow()
```

1. **`SetFocus(mirror)` 根本没成功** —— mirror 是 `WS_CHILD` 且父窗口是桌面, 焦点仍停在原控件上
   ⇒ 没有焦点就没有 `WM_KILLFOCUS`, 那条钩子永远不会来。
2. **真正持有 capture 的是 native ComboLBox** —— Win32 combo 弹列表时 `SetCapture` 给自己, 而它
   本身也是桌面的子窗口 (`parent=65548`, 被我们 0×1 + `SW_HIDE` 藏起来) ⇒ 用户点别处时鼠标消息
   全进了那枚**隐藏的** ComboLBox, mirror 一条都收不到。
3. 弹窗是 `HWND_TOPMOST` + 桌面子窗口 ⇒ 最小化主窗体对它没有任何影响, 它当然还挂在桌面上。

### 修法 (两条真实通道 + 状态复位)

| 通道 | 挂点 | 判据 |
|---|---|---|
| A capture 主人 | native ComboLBox 的 subclass (`vb6_uc_comboLBox389`) | `WM_LBUTTONDOWN`/`WM_NCLBUTTONDOWN` 且光标不在 mirror 矩形内 ⇒ 收起 (点里面暂时吞掉); `WM_CAPTURECHANGED` ⇒ 收起 (点了别的窗口/程序) |
| B 顶层窗体 | `GetAncestor(combo, GA_ROOT)` 的 subclass (`vb6_uc_owner389`) | `WM_ACTIVATE(WA_INACTIVE)` / `WM_ACTIVATEAPP(0)` / `WM_SIZE(SIZE_MINIMIZED)` / `WM_SHOWWINDOW(0)` ⇒ 收起 |
| 复位 | `vb6_uc_popupClear389(closeCombo)` | 收起时给 native combo 发 `CB_SHOWDROPDOWN(FALSE)` —— 否则 combo 内部仍是"已展开", 下次点箭头是"关", 要连点两下才出得来 |

`SetFocus(mirror)` 已删 (它本来就是死路)。mirror 自己的 subclass 只留 `WM_KILLFOCUS`/`WM_CAPTURECHANGED`/
`WM_KEYDOWN(ESC)` 兜底。

### 判据 (活靶 tests/b804_combo_popup_dismiss, 全程序化, 不依赖真鼠标)

| 场景 | 旧 (388) | 新 (389) |
|---|---|---|
| 开下拉 | `OPEN=1` | `OPEN=1` |
| ComboLBox `WM_CAPTURECHANGED` (点别的窗口) | `CAP=1` (还挂着) | `CAP=0` |
| 再开一次 (只发一次 CB_SHOWDROPDOWN) | `REOPEN1=1` | `REOPEN1=1` |
| 窗体 `WM_ACTIVATE(WA_INACTIVE)` (点别处) | `ACT=1` | `ACT=0` |
| 再开 | `REOPEN2=1` | `REOPEN2=1` |
| 窗体 `WM_SIZE(SIZE_MINIMIZED)` (最小化) | `MIN=1` | `MIN=0` |
| 再开 | `REOPEN3=1` | `REOPEN3=1` |

真鼠标复测 (CBC.exe, SetCursorPos + mouse_event): 点箭头开 → 点窗体空白处收起 → 点箭头再开 →
点箭头收起 → 点箭头再开, 五步全对; 最小化时 `mirror vis=False`。

### 已知边界 (第390刀)

- **条目还不能勾选**。VB6 参考 exe (`C://Users//Administrator//Desktop//curl//CBC.exe`) 里点条目会
  toggle 勾选框并保持列表打开; C3 这边: ① mirror 是普通 Win32 ListBox, `Style=1`(Checkbox) 没有
  走 `LBS_OWNERDRAWFIXED` + `WM_MEASUREITEM`/`WM_DRAWITEM` ⇒ 画不出勾选框; ② mirror 被 `SetParent`
  到桌面后, `LBN_SELCHANGE` 发给**桌面**而不是 UC host ⇒ UC 的 `lstListCheckBox_Click` 收不到。
  所以本刀对 mirror 内部的点击是"吞掉", 与 388 (点击也什么都不发生) 相比无回归。
- 第390刀需要: owner-draw 勾选框 + 行命中 toggle + 把 mirror 的鼠标消息转发 (或把 `WM_COMMAND`
  转回 UC host)。


## 第390刀 已修复 (b805, 账 #305 第390刀) —— 条目勾选框 + 点行 toggle（VB6 参考行为）

**用户读数**: VB6 编译的参考 exe (`C://Users//Administrator//Desktop//curl//CBC.exe`) 里点条目会
toggle 左侧勾选框、列表保持打开；C3 这边条目只是纯文本、点了什么都不发生。

### 三个卡点（都在实测里钉住）

1. **`Style=1` 从来没到过 RTL** —— `.ctl` 的 `Style = 1  'Checkbox` 没被 cgen 发出来，
   `vb6_UC_CreateDesignListBox` 只收 (l,t,w,h)，建出来的就是普通单选 LISTBOX。
   而 VB6 的"勾选"就是 **LISTBOX 的 per-item selection**（UC 读 `lstListCheckBox.Selected(i)`），
   单选 listbox 存不住多个勾 ⇒ 必须 `LBS_MULTIPLESEL`。
2. **owner-draw 的通知落在 UC 宿主** —— 给 mirror 加 `LBS_OWNERDRAWFIXED` 之后，
   实测 `WM_DRAWITEM.hwndItem == mirror` 但消息**送进 UC 宿主窗口过程**（即使 `SetParent(mirror, host)`
   之后 `GetParent(mirror)` 已经是弹窗宿主）。没人画 ⇒ 整块空白只剩焦点框。
3. **点一行会把弹窗关掉** —— 两个原因，各自都修了：
   - 弹窗宿主被点一下会成为**本线程的 active window**（`WS_EX_NOACTIVATE` 也拦不住），
     主窗体于是收到 `WM_ACTIVATE(WA_INACTIVE)`，而系统前台窗口仍是主窗体
     ⇒ 拿 `WA_INACTIVE` 当"切走"判据 = 点第一行就关。**该通道已撤**（改由 `WM_ACTIVATEAPP(0)`）；
   - listbox 点完松手会 `ReleaseCapture`，ComboLBox 收到 `WM_CAPTURECHANGED(lParam=NULL)`
     —— 那是"capture 被放掉"，不是"被别人抢走"。旧判据照收不误 ⇒ 点一行就关。
     现在 `gain==NULL && cap==NULL` 走"收回 capture、不收起"。

### 修法

| 面 | 改动 |
|---|---|
| cgen | `cgen_form.cpp` 给 `vb6_UC_CreateDesignListBox` 多发两个设计期属性：`Style` 与 `Visible==0` |
| RTL 建窗 | `vb6_UC_CreateDesignListBox(..., style, hidden)`：`style==1` ⇒ `LBS_MULTIPLESEL`；`style==1 && hidden` ⇒ 再给 `LBS_OWNERDRAWFIXED\|LBS_HASSTRINGS`（设计期可见的那种不加，否则 UC 宿主收到 WM_DRAWITEM 没主人画 = 空白） |
| RTL 弹窗 | 新增弹窗宿主窗口类 `VB6_ComboPopup390`（`WS_POPUP` + `WS_EX_TOOLWINDOW\|TOPMOST\|NOACTIVATE`，owner = 顶层窗体）；mirror `SetParent` 到它；`LB_SETITEMHEIGHT(0,16)` 补条目高度（`WM_MEASUREITEM` 早在建窗时发给了 UC 宿主） |
| RTL 绘制 | 宿主 `WM_DRAWITEM`：`LB_GETSEL` = 勾选态、`LB_GETCARETINDEX` = 高亮行，`DrawFrameControl(DFCS_BUTTONCHECK\|DFCS_CHECKED)` + `DrawText` |
| RTL 转发 | `vb6_UC_ComboPopupOwnerDraw390`：UC 宿主收到 `WM_DRAWITEM` 且 `hwndItem` 是弹窗那枚 mirror ⇒ 转给弹窗宿主画 |
| RTL 点击 | ComboLBox 把鼠标消息按**屏幕坐标**转给 mirror（`ClientToScreen`→`ScreenToClient`，不依赖 `GetCursorPos`，夹具可程序化驱动）；listbox 自己的多选语义完成 toggle |
| RTL 收起 | 撤 `WM_ACTIVATE` 通道；capture 被"放掉"时收回而不是收起；其余（点外面 / capture 易主 / `WM_ACTIVATEAPP(0)` / 最小化 / 隐藏）不变 |

### 判据 (活靶 tests/b805_combo_checkbox_items, 全程序化)

| 场景 | 旧 (389) | 新 (390) |
|---|---|---|
| 开下拉 | `OPEN=0`（没有弹窗宿主） | `OPEN=1` |
| mirror 是 owner-draw | `OD=0` | `OD=1` |
| 点第 2 行 | `C1=0` | `C1=1`，且 `C0=0`（别的行不受影响） |
| 再点一次 | `U1=0` | `U1=0`（toggle 掉） |
| 点第 3 行 | `C2=0` | `C2=1` |
| 全程列表不收起 | `STILL=0` | `STILL=1` |

真鼠标复测（CBC.exe）：点箭头开 → 点第 2/4 行各自打勾、列表保持打开 → 点窗体空白收起 →
点箭头再开（勾还在）→ 点箭头收起 → 点箭头再开，全对；进程不崩。

### 已知边界（下一刀）

- **UC 的 `lstListCheckBox_ItemCheck` / `_Click` 还没接上**：勾选态已经写进
  `Selected(i)`（UC 读得到），但"点一下 → UC 事件"这条通知链没通 —— C3 目前**没有**设计期子控件
  通知派发（`WM_COMMAND` 只上抛给窗体，UC 级处理器没有入口）。要单开一刀给 UC desc 加一个
  `designNotify(me, ctrlName, code, item)` 槽 + cgen 发派发表，才能让 demo 的
  "Selected Text / Count" 那几个框跟着变。
- 滚动条：wheel 已转给 mirror；滚动条上的点击按 `HTVSCROLL` 转（未逐像素验）。
- 设计期**可见**的 `Style=1` listbox 不画勾选框（保持今天的纯文本），避免 UC 宿主收到
  `WM_DRAWITEM` 却没主人画。
