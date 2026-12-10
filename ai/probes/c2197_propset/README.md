# c2197_propset 探针笔记 —— ComCtlsDemo `CoolBar.FBandPicture` 属性 Set 实参数错配（C2197）

## 症状（CI Tests vbp/compile 日志，dev 2a66d1f2 期）
`CbrBand.c(331/337/339): error C2197: ... too many arguments for call`。

- **被调定义**（CoolBar 侧，5 形参）:
  ```c
  void vb6_CoolBar_prop_set_FBandPicture(vb6_cls_CoolBar* me, int32_t ID,
                                         void** Picture, void* Value, int _has_Picture);
  ```
  源: `CoolBar.ctl:2420 Friend Property Set FBandPicture(ByVal ID As Long, Optional ByRef Picture As IPictureDisp, ByVal Value As IPictureDisp)`
- **生成调用**（CbrBand 侧，6 实参）:
  ```c
  vb6_CoolBar_prop_set_FBandPicture(vb6_CbrBand_ShadowCoolBar((void*)me),
      me->PropID, &(me->PropPicture), NULL, 1, Value);   // ← 多了 NULL,1 且 Value 落末尾
  ```
  源: `CbrBand.cls:274 Set ShadowCoolBar.FBandPicture(PropID, PropPicture) = Value`（另有 280/282 的 `Set ShadowCoolBar.FBandPicture(PropID) = …`）

即 prop_set 期望 `(Picture, Value, _has_Picture)`, 生成的是 `(&Picture, NULL, 1, Value)` —— 顺序/元数都不对（多一对占位、Value 位置错）。

## 已排除（别照这些改）
- 三版最小复现 **全部编译通过**（exit 0），未触发 C2197:
  1. 普通 `.cls` + `As Object` + 字段接收者;
  2. `.cls` + `As IPictureDisp` + 字段接收者 + RHS 属性get;
  3. `.cls` + `As IPictureDisp` + **函数接收者**（`Private Function Shadow() As Cool`）+ 两种调用形。
- 所以 **不是** "prop set with index args" 的一般缺陷; 也**不是** `&(void*){0}` 槽写法（见 b757: 那是合法的 void* 复合字面量取址）。
- 触发点更可能与 **接收者 CoolBar 是 UserControl(.ctl)** + **`Friend` 跨模块属性** + **函数接收者** 的组合相关（CbrBand 是 .cls 访问 CoolBar .ctl 的 Friend 属性）。

## 相关发射器（改动前先建能复现的靶，勿盲改）
- `src/backend/cgen_util_comwrite.cpp` — Pattern C/D2: `vb6_X_prop_get_Y(args) = value` 改写成 `prop_set_/prop_let_`。此处**沿用 prop_get 的实参表 + 末尾追加 Value**，对 getter/setter 签名不同（getter 有 out-slot/无 Value 槽）时会元数/顺序错位 → C2197。
- `src/backend/detail/expr/cgen_expr_call_arg_variant.inc` — ByRef/Optional 实参装配（`&(void*){0}`、_has_）。
- `src/backend/cgen_setlet*.cpp` / `cgen_util_classcall.cpp` — 类型化 `Set obj.Prop(args)=val` 的写方向装配（与 Pattern C/D2 是两路, 勿混）。
- 已有专门修: Fix 270（Set 动词重裁决）、rev9（值槽 ByRef 交槽地址）——**都是这条 emitter 上的旧补丁，改动务必逐项回归**。

## 建议的正解步骤（专刀）
1. 忠实复现: 把 `Cool` 做成 **UserControl(.ctl)**、`FBandPicture` 用 **Friend**、`Host` 经 **函数接收者** 访问 → emit 确认 C2197 复现（拿最小靶）。
2. 定位: 打印 prop_get 与 prop_set 两侧的实际 C 形参表, 比对生成调用的实参序, 找 Pattern C/D2 里"照搬 getter 实参 + 追加 value"未对齐 setter 签名处。
3. 小步改 + 每次过 `Tests (compile/vbp/gui)` 全回归（gui 是 continue-on-error, 红先看 workflow 总结论 + 必要时重跑, 别当判决——b757 教训）。
4. 若既有夹具发码形状因此变化 → 从 CI emit-manifest 工件 rebless（b742）。
5. ComCtlsDemo 修到 cl 过后, 再把它从 `vbp_fixtures_unregistered.txt` 迁到 `run_tests` 的 `Test-VbpBuild` 硬门禁。
