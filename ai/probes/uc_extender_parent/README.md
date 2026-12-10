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