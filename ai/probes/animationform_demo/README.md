# AnimationForm demo (账 #305 第65刀, blade-464, b816)

Reference VB6 exe: `C:\Users\Administrator\Desktop\curl\TestBrowser.exe` is unrelated; the
AnimationForm reference exe is `C:\Users\Administrator\Desktop\AnimationForm\Animated Software.exe`.
C3 target: `Animated Software.vbp --arch x86`.

## Symptom

Compiled exe starts fine, but clicking **特效窗体测试** (`cmdAnimate` -> `frmTest.Show`)
printed `[C3_HOST_438 #1] site=GetProp name="ListIndex" ... cls=ListBox parent=Static`
and `Run-time error '438': Object doesn't support this property or method`; `frmTest`
never became visible.

Two more latent defects on the same flow:

1. `frmTest.Form_Load/Form_Unload` call `Val(frmMain.txtTime)` / `Val(frmMain.txtCount)`.
   Cross-form bare control in value context emitted `vb6_Val(vb6_form_ctrl_frmMain_txtTime())`
   (raw HWND passed as BSTR) instead of `vb6_GetControlText(...)`, unlike the same-module
   `Val(txtTime)`.
2. `frmMain.Form_Load` does `lstEffect.Selected(0) = True` on a **single-select** ListBox.
   RTL `vb6_SetSelected` only sent `LB_SETSEL`, which Win32 ignores on single-select
   (and `vb6_GetSelected` used `LB_GETSEL`, always 0 there), so ListIndex stayed -1 and the
   first item was neither selected nor highlighted (VB6 reference highlights it).

## Fix

| Surface | Change |
|---|---|
| cgen (`cgen_expr_member_form_builtin.inc`) | External form control arm (`frmMain.txtTime`) folds to its default property in value context (`vb6_GetControlText(vb6_form_ctrl_frmMain_txtTime())`), guarded by `!inMemberObjectEmit_ && !suppressDefaultProp_ && !memberLvalue_ && !suppressVirtDispatch_`. |
| cgen guards | `cgen_setlet.cpp` (Set RHS), `cgen_expr_call_arg_emit.inc` (Object-like arg), `cgen_with.cpp` (With target) suppress the fold so object contexts still hand out the control itself. |
| RTL host model (`uc_hostmodel_getprop.inc`) | ListBox/ComboBox windows answer `ListIndex` / `ListCount` / `NewIndex` via `vb6_GetListIndex` / `vb6_GetListCount` / `vb6_GetNewIndex`. Other controls still fall through to 438. |
| RTL host model (`uc_hostmodel_setprop.inc`) | ListBox/ComboBox windows accept `ListIndex` via `vb6_SetListIndex`. |
| RTL list (`vb6forms_list.c`) | Single-select `Selected(i)` reads `LB_GETCURSEL == i` and writes `LB_SETCURSEL`; `Selected(i)=False` is a no-op on single-select; multi-select keeps `LB_GETSEL` / `LB_SETSEL`. |

## Verification

- Live fixture `tests/b816_crossform_ctrl_members` (x86):
  new = `B816-SEL0=1 SEL1=0 IDX0=0 COUNT=2 STILL=0 XIDX=0 XCOUNT=2 XVAL=11 XSET=1 DONE`, exit 0, empty stderr.
  A/B old compiler = `SEL0=0 IDX0=-1 STILL=-1` then `[C3_HOST_438]` ListIndex, exit 182.
- `scripts/check_crossform_ctrl_list_authority.ps1` (R1..R7), negative control verified
  (replacing `LB_SETCURSEL` with `LB_SETSEL` makes R1 red).
- Live `Animated Software.exe` probe (real button click):
  - main ListBox `LB_GETCURSEL = 0` after startup (first item highlighted);
  - click `cmdAnimate` -> `VB6_Form_frmTest` visible, region width grows 43 -> 194 -> 301 -> 709
    (eAppearFromLeft, 33 frames x 11ms), no stderr;
  - click `frmTest` -> reverse animation, window destroyed, process alive, no stderr;
  - click item 2 in `lstEffect` -> `ListIndex=1`, `picAsh` region animates (47 -> 391), no stderr.
- Emit manifest: full local corpus compare = hard drift 0 (only env-classified 7 rows + new b816).

## Known boundaries (next cuts)

- Cross-form **indexed** control properties (`frmX.lst.List(i)` / `.Selected(i)` / `.ItemData(i)`)
  still go through `vb6_ComGetPropArg`, which has no host-model branch yet.
- Other cross-form control property reads still use the host model (late binding) rather than
  typed cgen getters; only `ListIndex/ListCount/NewIndex` were added here.
