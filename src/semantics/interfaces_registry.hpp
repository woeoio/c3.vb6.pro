#pragma once
// vb6c3 - Interface 契约登记表 (tB 扩展; 设计依据 ai/022 记录 D2/D4, 批次 B02)
//
// stage 2.7 (Driver::runInterfacePrepass) 一次性建表, 之后只读:
// 语义层 (Implements 契约比对) 与后续发码层 (B04 槽表) 共用同一份视图。
// 与泛型的 GenRegistry 同族: plain 结构 + 指针引用 AST 节点, 不克隆、不拥有。

#include <map>
#include <string>
#include <unordered_map>
#include <vector>
#include "common/types.hpp"   // Vb6Type (账 #305 第50刀 typelib-sink 桥)

namespace vb6c3 {

class Decl;
class InterfaceDecl;
class Module;

// 单个接口槽 = COM vtable 的一席。
// 槽键规范 (D2, 属性拆三槽): Sub/Function -> 成员名; Property Get/Let/Set ->
// get_<名> / put_<名> / putref_<名>。全部小写。
struct IfaceSlotView {
    std::string key;          // 槽键 (小写, 已含 get_/put_/putref_ 前缀)
    std::string memberName;   // 声明原样成员名 (诊断可读)
    std::string ownerIface;   // 声明该槽的接口名 (原大小写)
    const Decl* sig = nullptr;  // SubDecl/FunctionDecl/PropertyDecl, body 恒空
    int32_t index = 0;        // 展平槽序 (父先己后, 同层声明序; 0 基)
};

struct IfaceView {
    std::string name;                     // 接口名 (原大小写)
    const InterfaceDecl* decl = nullptr;
    // VB6 风格接口宿主 (VbEclipse 批次): VB6 没有 `Interface ... End Interface` 语法 ——
    // 接口就是一个 VB_Creatable=False、成员全是**无体签名**的普通 .cls, 实现方写
    // `Implements IScheme` + 一组 `IScheme_<成员>` 方法。这样的接口也要进同一张登记表
    // (否则 tB 那条发码路完全看不见它, 退到 legacy 路径按实现类自己 harvest 槽, 于是每个
    // 实现类各发一份同名同结构的 `vb6_vtbl_<I>`/`vb6_iface_<I>` → C2011 重定义)。
    // 这里只记**指针**, 不克隆 AST: 槽成员直接引用该宿主模块自己的 declarations。
    // 非空时 decl 仍为 nullptr —— 一张表里两种来源, 由 hostModule() 统一取成员。
    const Module* clsHost = nullptr;
    std::string extendsKey;               // 父接口的小写键, 空 = 无父
    std::vector<IfaceSlotView> slots;     // 展平后: 继承来的在前
    std::string guid;                     // [InterfaceId("...")] 实参, 可空
    bool chainBroken = false;             // 父链有错 (未知父/环), 不再级联报错

    // 槽成员的来源: tB Interface 块的 members, 或 VB6 .cls 宿主的 declarations
    const InterfaceDecl* hostDecl() const { return decl; }
    const Module* hostModule() const { return clsHost; }
};

// key = 接口名小写 (工程级唯一, D1)
using IfaceRegistry = std::unordered_map<std::string, IfaceView>;

// ============================================================
// ai/022 B10: 委托式实现 `Implements I Via m_holder` 的裁决结果
// ============================================================
// 同样在 stage 2.7 一次建成、之后只读: 判定要跨模块看"持有字段的类型那个类实现了
// 接口没有", 而那时别的类的符号还没进本模块符号表 (stage 3.5 才注入) —— 只有这里
// 能把整工程的模块表看全。
struct ViaView {
    std::string ifaceKey;      // 被委托接口的小写键 (登记表里的规范名)
    std::string fieldName;     // 持有字段名 (源码原样大小写)
    std::string holderModule;  // 字段类型对应的类模块名 (原样大小写)
};

// key = 实现类模块名小写; 一个类可以委托多个接口, 按 `Implements` 书写序
using ViaRegistry = std::unordered_map<std::string, std::vector<ViaView>>;

// ============================================================
// 账 #305 新账 #464: legacy VB6 接口 (`.cls` 宿主、**没**进上面那张登记表) 的**槽表形状**
// ============================================================
//
// 为什么另开一张: 语义层 Pass A2 的四条例外 (VB_Creatable 写了 True / 成员带实现体 /
// 不是类模块 / 没人 Implements) 里任何一条不过, 那枚接口就不在 `IfaceRegistry` 里 ——
// 发码层因此退回 `emitInterfaceVtable`, 而它过去**在每枚实现类里各 harvest 一份**同名
// `vb6_vtbl_<I>`, 槽序与 `me` 类型都跟着实现类走。真语料 `图像/光线追踪/Ray.vbp`
// (四枚类 Implements `IRayTraceable`) 实测 cl 54 发 C2011, 四份表里槽序有两套。
//
// 这张表把「一枚接口的槽表长什么样」这个问题从实现类手里收回来:
//   键 = 接口名小写; writtenName = 类型名里用的规范拼写; slots = 按序的可实现成员声明。
// 与 IfaceRegistry 同族: plain 结构 + 只指 AST 节点, 不克隆、不拥有; stage 3.5 预扫描
// 一次建成, 之后只读。新式接口 (在登记表里) 一律不进这张表 —— 两条路各管一套类型名,
// 谁也不给谁发第二份。
struct LegacyIfaceShape {
    std::string writtenName;          // 接口名规范拼写 (宿主模块名优先, 否则取首个书写形式)
    std::vector<const Decl*> slots;   // Sub/Function/Property, 顺序 = 槽序 (见 .inc 的两段来源)
};

using LegacyIfaceShapeMap = std::map<std::string, LegacyIfaceShape>;

// ============================================================
// 账 #305 第50刀 blade-450 (typelib-sink 桥, 设计 B): typelib **纯 vtable 接口** 的
//   服务端发射表。真语料 VBWebView2: 类 `Implements IVBWebView2CreateEnvironmentCompletedHandler`
//   等 TKIND_INTERFACE 接口, 以 `vb6_ObjPtr(<实例>)` 交裸指针给外部 COM 服务器(WebView2),
//   服务器按**标准 COM 布局**(IUnknown 0-2 + 接口方法从槽 3) QI + 调 Invoke。
//
//   与 IfaceRegistry 分道: 这张表**只喂发码层**(专用薄 vtable 发射器), 绝不进语义层
//   `ifaces_`/`checkNewStyleInterface`(那是 error 级逐槽按签名文本比, wqweto 的 VB6-safe
//   写法 resultObjectAsJson As Long vs tlb BSTR 会把警告变 error 打死构建 —— 见 blade-448)。
//   数据直接来自 typelib parser 的 ComInterfaceInfo, 不伪造 AST Decl。
//   driver 侧从 typelibParser_->cachedResults() 建, 只读注入 CCodeGen。
// ============================================================
struct TypelibSinkParam {
    std::string name;
    Vb6Type type = Vb6Type::Variant;
    std::string typeName;    // 具名用户类型原名 (接口/UDT), 内置=空
    bool isByVal = true;
    bool isOptional = false;
    bool isRetval = false;   // [out, retval] 槽位 → raw COM ABI 按指针 (void* out)
    bool isParamArray = false;
    bool isVariantRef = false; // 账 #305 第62刀: PTR→VT_VARIANT 链 (wire=指针) // 账 #305 第62刀: VT_PTR→SAFEARRAY 链 —— 槽摆双指针
};
struct TypelibSinkMember {
    std::string key;         // 槽键 (小写; 属性含 get_/put_/putref_)
    std::string realName;    // 声明原样名 (诊断可读)
    Vb6Type retType = Vb6Type::Variant;
    std::string returnTypeName;
    bool isPropGet = false, isPropPut = false, isPropPutRef = false;
    int32_t memid = 0;
    int32_t vtableIndex = -1;   // 相对 vtableBase(纯接口=3) 的槽序
    std::vector<TypelibSinkParam> params;
};
struct TypelibSinkIface {
    std::string name;        // 接口名 (原大小写)
    std::string iid;         // 真 IID "{...}" (ComInterfaceInfo.iidStr)
    bool isDispatch = false; // TKIND_DISPATCH → 不走本桥 (只发纯接口)
    std::vector<TypelibSinkMember> members;  // 已按 vtableIndex 升序
    // 账 #305 第50刀 (blade-450 B3): 「多 IID 通用机件」—— 同一套薄 vtable / 同一批 impl 成员
    //   可应答的**额外 IID** ("一接口多 IID", 突破 VB6 一接口一 IID)。合并两种消费: 伴接口路只填
    //   主 iid (aliasIids 空 ⇒ 逐字旧行为); 原生 WebView2Loader 路把 raw ICoreWebView2* IID 填进
    //   aliasIids, QI 命中任一即交同一薄指针。数据源 (SDK tlb / 硬编表) 后续接, 本刀只建机件。
    std::vector<std::string> aliasIids;
};
using TypelibSinkMap = std::unordered_map<std::string, TypelibSinkIface>;  // key=接口名小写

} // namespace vb6c3
