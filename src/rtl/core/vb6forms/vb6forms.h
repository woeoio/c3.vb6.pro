#pragma once
// vb6forms.h - VB6 Win32 窗体运行时 (P7) 公共头（伞头）
// 为 C 代码生成器提供窗体/控件运行时 API 的 C 声明；编译器生成的 C 代码
// （cgen_base）与 RTL 各 vb6forms*.c 都只 include 本文件，不要直接用子头。
// 2026-09-17 按功能域拆为 9 个子头，本文件只负责按依赖顺序 include。
//
// 依赖顺序（勿调整，与拆分前的单文件声明顺序一致）：
//   window -> prop -> prop_ctrl -> prop_pic -> prop_form
//   -> ctrlarr -> mdi -> webview -> controls

#ifdef _WIN32
#include <windows.h>
#endif

#include "vb6forms_window.h"
#include "vb6forms_prop.h"
#include "vb6forms_prop_ctrl.h"
#include "vb6forms_prop_pic.h"
#include "vb6forms_prop_form.h"
#include "vb6forms_ctrlarr.h"
#include "vb6forms_mdi.h"
#include "vb6forms_webview.h"
#include "vb6forms_controls.h"
// Form/Printer 绘图方法家族 (PSet/Line/Circle/Point/Cls)。放在最后: 它 include
// vb6forms.h 自身, 靠这里的末尾位置保证前序声明都可见。
#include "vb6forms_draw.h"

// === 窗体 Public 成员晚绑定分派 (WithEvents / Object 变量调用窗体自定义属性/方法) ===
// 生成码为每个窗体登记一份按成员名分派的回调；宿主模型在通用标准属性之前问它。
// 典型: `WithEvents wCalc As frmCalculator` / `With wCalc: .Style = ...: .pLoadForm ...: .Show`
typedef int32_t (*vb6_FormPubSetPropFn)(void* hwnd, const wchar_t* name, const void* inV);
typedef int32_t (*vb6_FormPubGetPropFn)(void* hwnd, const wchar_t* name, void* outV);
typedef int32_t (*vb6_FormPubCallFn)(void* hwnd, const wchar_t* name, int32_t argc, void** argv, void* outV);
void vb6_RegisterFormPublicMembers(const char* className,
                                   vb6_FormPubSetPropFn setProp,
                                   vb6_FormPubGetPropFn getProp,
                                   vb6_FormPubCallFn call);
int32_t vb6_FormPublicSetProp(void* hwnd, const wchar_t* name, const void* inV);
int32_t vb6_FormPublicGetProp(void* hwnd, const wchar_t* name, void* outV);
int32_t vb6_FormPublicCall(void* hwnd, const wchar_t* name, int32_t argc, void** argv, void* outV);
