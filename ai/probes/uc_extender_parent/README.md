# uc_extender_parent 探针 —— 复现 PhotoDemon IsChildInControlArray miss

忠实复现 PD `VB_Hacks.InControlArray(UserControl.Extender)`：InnerC 嵌在 OuterC 里, InnerC 的
UserControl_Initialize 调 `InControlArray(UserControl.Extender)`；InControlArray 走 else 分支
`Ctl.Parent.IsChildInControlArray(Ctl)`（Ctl.Parent 非 Form/pdContainer）。

## 未修时的基线（dev cc6cd492）
```
[ICA] PARENT_IS_NOTHING=True TYPE=Nothing      // 晚绑定 Ctl.Parent 解析成空
EXT-ICA-RES=False ERR=0                          // 在 Nothing 上调方法 → VB6 容错, 不崩
```
即 `vb6_UC_ExtenderField` 无 "Parent" 映射 ⇒ vb6com_invoke 的 Extender 读臂返回 VT_EMPTY。

## 一次"看似对"的修复会**更糟**（务必别再这么单独做）
仅把 Parent 解成容器 UC 的 me（rp->me）后：
```
[ICA] PARENT_IS_NOTHING=False TYPE=OuterC
[C3_HOST_438 #1] site=Call name="IsChildInControlArray" cls=VB6_UserControlHost
exit = 0xC0000409 (STATUS_STACK_BUFFER_OVERRUN / fastfail)   // 崩！
```
原因：容器 UC 在宿主层是 `VB6_UserControlHost`，其 **UC 自有方法（IsChildInControlArray）
没有经 Call 路派发**（438），且随后 fastfail。=> 真正的修复需要**两件事一起**：
1. 晚绑定 `Extender.Parent` 解析成直接容器对象（本探针已验证可行方向）；
2. 让 **UC 自有的 Public Function 在 VB6_UserControlHost 的 IDispatch::Invoke(Call) 上可派**
   （现缺，导致 438）+ 查那条 fastfail 崩因（疑似 438 抛出后链上二次调用/栈守卫）。

## 跑法
`c3_build.ps1 -Vbp probe.vbp`（x64）→ 跑出的 exe 看 stdout/stderr。

保留此探针供后续一刀直接复用；勿只补 Parent 不补方法派发，那会把"静默容错"变成崩。
## 进一步定位（b753 探针, 2026-12-10）
把调用拆到最内层再试: `Set u = Pfrm.Out1`（u 是 UC 实例, TypeName=OuterC），随后
`Set cc = u.cmd1`（取该 UC 的子控件）→ 直接 **`C3_HOST_438 site=GetProp name="cmd1"
cls=VB6_UserControlHost`** 未处理崩溃。⇒ 根问题比"Extender.Parent 映射"更深一层：

**`VB6_UserControlHost` 根本不经晚绑定 IDispatch 暴露 UC 的自有成员**（既不含子控件
属性 `cmd1`，也因此 `IsChildInControlArray` 那条 OwnMethodCall 拿不到正确接收者）。
`vb6_UC_OwnMethodCall`（`uc_host.c:832`，经 `uc_hostmodel_call.inc:131` 接入）本身逻辑完备
（按 instance/hwnd 找 rec、按名匹配 desc->methods、Optional 补位都在），问题在**接收者对象
形态**：PD 里 `UserControl.Extender.Parent` 内联发码直给容器对象（方法表在），而晚绑定
Extender→容器这条路要么返 Empty（现状），要么被强塞成 VB6_UserControlHost HWND/rp->me
后 OwnMethodCall 认不出方法 → 438 → 再叠一条 0xC0000409 fastfail。

## 这不是"小步能安全落"的洞
要正确修，需要设计 **VB6_UserControlHost（以及 UC 实例经晚绑定）如何把 authored
members（子控件属性 + Public Function/Property/Sub）经 IDispatch::Invoke 的
PROPGET/SET/METHOD 全量暴露**，并先复现/根除那条 fastfail（内存安全）。这动到 UC 宿主对象
模型的晚绑定核心，回归面横跨所有晚绑定碰 UC 的工程（PD 大量如此）。⇒ 定为**需要专门设计
+ 分多轮验证的中大型一刀**，不适合在本轮继续盲试。本探针 + 本文即其起点。

## 再定位 (b754, 2026-12-10) —— 分两层验证 + 撞到第三层
1. **②(UC 自有方法晚绑定派发)其实已工作**:独立探针 TEST A(`Set u = Me.Out1: u.EchoNum(41)`→42、
   `u.TouchIt`→跑,ERR=0)证明 authored Function/Sub 经 `vb6_UC_OwnMethodCall` 晚绑定正常。⇒ 438 的
   真身不在派发器,在**接收者对象**。
2. **①(把 Extender.Parent 解成容器)实现并注入 C3_UCP_TRACE 探针**:
   `[UCP] ph=0x7E0596 findByHwnd=命中 | rec[0].hwnd=0x7E0596 me=0x…740` ⇒ findByHwnd **命中**、
   Parent 解到 OuterC 实例 (`PARENT_IS_NOTHING=False TYPE=OuterC`)。候选(A)"HWND 不符"**被证伪**:
   rec->hwnd 与 ph 相等。
3. **但再往下撞第三层**:`par.IsChildInControlArray(Ctl)` 仍 `C3_HOST_438 site=Call
   obj=0x18B0650 cls=VB6_UserControlHost` —— 注意 obj=0x18B0650 **≠** rec[0].hwnd=0x7E0596,也
   ≠ rp->me。即 OuterC **实例对象**在派发方法时被解成了**另一个窗口 0x18B0650**(该 UC 的
   "对象 .hWnd"与其 UC 记录 rec->hwnd 是两个不同窗口),而 0x18B0650 不在 rec 表里 → OwnMethodCall
   找不回 rec → 438 → 随后 `0xC0000409` fastfail(内存安全)。

## 定论:非快速可修,是 UC 宿主对象/窗体身份的第二重不一致
一个 UC 实例存在**两个 HWND**:登记在 `vb6_ucRecs[].hwnd` 的那个(父链/几何用)与对象 `.hWnd`
暴露的另一个(0x18B0650)。`Extender.Parent`→容器实例→再调 authored 方法时,方法派发把实例
落到 `.hWnd`(第二者),而 OwnMethodCall 的 findByHwnd 认的是 rec->hwnd(前者)→对不上→438→崩。
**安全修复需要先厘清:UC 实例在"对象身份↔两个 HWND"上的唯一权威(哪个才是 findByHwnd/方法派发
该认的),再把 Extender.Parent 的返回值与之对齐。** 且绝不能让晚绑定命中一个会 fastfail 的对象。
=> 已回滚,dev 零改动。本探针 + 三轮 README 即完整复现+定位链,留给专门重构 UC 宿主对象身份的一刀。
