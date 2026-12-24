#pragma once
// vb6comserver.h - VB6 COM服务端运行时 (P6.6 ActiveX DLL)
// 提供ActiveX DLL所需的基础设施:
//   - 全局引用计数 (g_vb6_cRef + g_vb6_cServerLock)
//   - IClassFactory 实现
//   - DllGetClassObject / DllCanUnloadNow 骨架
//   - 注册表辅助 (DllRegisterServer / DllUnregisterServer)
//   - 每个coclass的自注册信息表
//
// 编译器cgen为每个ActiveX DLL工程生成:
//   1. g_vb6_coclasses[] 表 (coclass描述)
//   2. DllGetClassObject() 实现
//   3. DllRegisterServer() / DllUnregisterServer() 实现
//   4. 每个Public类的IDispatch vtable + 实现

#include <windows.h>
#include <oleauto.h>
#include <stdint.h>

#ifdef __cplusplus
extern "C" {
#endif

// ============================================================
// 全局引用计数
// ============================================================

// 全局对象引用计数 (每个AddRef+1, Release-1)
extern LONG g_vb6_cRef;

// 服务器锁计数 (Class Factory LockServer TRUE+1, FALSE-1)
extern LONG g_vb6_cServerLock;

// 增加全局引用计数
static inline void vb6_ServerAddRef(void) {
    InterlockedIncrement(&g_vb6_cRef);
}

// 减少全局引用计数
static inline void vb6_ServerRelease(void) {
    InterlockedDecrement(&g_vb6_cRef);
}

// ============================================================
// coclass描述表 (由cgen生成)
// ============================================================

// P6.6: 事件描述 (source dispinterface中的每个事件)
typedef struct vb6_EventDesc {
    const wchar_t* name;    // 事件名称
    int32_t dispid;         // DISPID
} vb6_EventDesc;

// ai/022 B16: 薄指针 (vb6_ivref_<I>*) 指向的槽表首三槽 = IUnknown。生成码的
// vb6_ivtbl_<I> 与它逐字对齐 (B04 起槽号固定 0/1/2)。
// 本类型与 vb6rtl_class_com.h 里那份是**同一份声明**: 两棵编译树 (vb6rtl / vb6comserver)
// 各自要能用, 而生成码两个头都 include —— 用同一个 #ifndef 守卫, 先到的那个生效。
// `__stdcall` 是 B16 的口径: x86 下不加就是 __cdecl, 与类型库里如实写出的 CC_STDCALL 对不上。
#ifndef VB6_IVTBL_PREFIX_DEFINED
#define VB6_IVTBL_PREFIX_DEFINED
typedef struct vb6_ivtbl_prefix {
    long (__stdcall *QueryInterface)(void* self, const void* riid, void** ppv);
    unsigned long (__stdcall *AddRef)(void* self);
    unsigned long (__stdcall *Release)(void* self);
} vb6_ivtbl_prefix;
#endif

// coclass描述结构
// 每个Public类(instancing >= PublicNotCreatable)生成一条
typedef struct vb6_CoClassDesc {
    const char* progId;           // ProgID (如 "MyLib.MyClass")
    const char* clsidStr;         // CLSID字符串 (如 "{xxxxxxxx-...}")
    const char* classVariable;    // VB6类变量名 (模块名，用于查找New函数)
    // 工厂函数: 创建VB6类实例 (返回void*指针)
    void* (*factoryFunc)(void);   // vb6_cls_<Name>_New()
    // 销毁函数: 释放VB6类实例
    void (*destroyFunc)(void*);   // vb6_cls_<Name>_Destroy()
    // IDispatch vtable (由cgen生成, 可为NULL表示不支持自动化)
    const void* dispatchVtable;
    // 类方法数 (用于IDispatch::GetIDsOfNames查找)
    int methodCount;
    // 方法描述表 (name/dispid/invkind)
    const struct vb6_DispMethodDesc* methods;
    // P12.1: Implements接口IID表 (QI时遍历匹配)
    int ifaceCount;                       // 实现的接口数量 (Implements语句)
    const IID* const* ifaceIids;          // 接口IID指针数组 (每个元素指向一个静态IID)
    // P6.6: 事件源接口 (IConnectionPointContainer)
    const IID* defaultIfaceIid;            // 默认dispinterface IID (指向静态常量, 早绑定QI用)
    const char* sourceIfaceIid;           // source dispinterface IID字符串字符串 (NULL=无事件)
    int eventCount;                       // 事件数量
    const vb6_EventDesc* events;          // 事件描述表 (DISPID + 名称)
    // ai/022 B16: 新式接口 (`Interface ... End Interface`) 的对外面。两个指针同生同灭:
    // cgen 只给"实现了新式接口"的类生成它们, 其余类 (legacy `Implements` 的类模块、
    // 无接口的存量工程) 都是 NULL —— QI 与销毁照旧走胖指针那条, 存量产物零影响。
    // 为什么在**结构体末尾**追加: 除本表和空桩 `{0}` 外没有别的位置初始化者, 但末尾
    // 追加让任何"少写一个初始化器"的旧写法自动得 NULL, 不会错位到别的字段上。
    void* (*ifaceThinPtr)(void* instance, const void* riid);  // 接口 IID -> 薄指针 (vb6_ivref_<I>*)
    void  (*instanceClaimRelease)(void* instance);            // 包装器放手: 清 __comObj + 退底座引用
    // 账 #305 §11.105 (第一百二十三刀): **借用型包装器**的类引用归属。
    // 病根 (.temp/k122/fieldprobe/FProbe6): 借用型 `ownsInstance=0` 把 `__comObj` 回填进实例后
    // 既不动类引用计数, 也不负责拆实例; 而 `vb6_cls_<X>_Release` 一见 `__comObj != NULL` 就
    // `/* wrapper owns teardown */` 直接返回 ⇒ 装箱那一瞬间就把这个实例的退场永久堵死
    // (读数: 改前 `D2 term=1` + seed=51 Terminate; 装箱后 `D2 term=0` 且永远不拆)。
    // 现在借用型建的时候取一枚类引用、拆的时候退掉 —— 与 typed 变量那一枚同权:
    //   槽里还有视图 ⇒ 类不死; 视图拆了而实例另有主人 ⇒ 也不把实例带走。
    // 追加在结构体**末尾** (同上那条口径): `{0}` 空桩与少写一格的旧写法自动得 NULL,
    // NULL = 不取不退 (= 改前行为), 存量产物不会因少一格初始化器而错位。
    void* (*classAddRef)(void* instance);          // vb6_cls_<Name>_AddRef
    unsigned long (*classRelease)(void* instance); // vb6_cls_<Name>_Release
} vb6_CoClassDesc;

// IDispatch方法描述
typedef struct vb6_DispMethodDesc {
    const wchar_t* name;    // 方法/属性名
    int32_t dispid;         // DISPID
    int32_t invkind;        // INVOKE_KIND (1=Method, 2=PropertyGet, 4=PropertyPut, 8=PropertyPutRef)
    // 调用函数指针 (void* this, VARIANT* args, int argc, VARIANT* result)
    // this=VB6类实例, args=参数数组, argc=参数数, result=返回值(可NULL)
    void (*invokeFunc)(void*, void**, int32_t, void*);
    // 账 #305 §B219(第二百二十刀): 每一枚形参的**声明档**，长度 = paramVtCount。
    // Invoke 进门那一趟按它把实参换算到声明档(vb6_ComArgNormalize)，于是生成的读臂可以
    // 继续直接取联合体成员 —— 标签那一问不再散在 16 处发码里。
    // NULL = 这一条不问(字段桥那几条走 vb6_VARIANT 整槽、自己认档)；单格 VB6_ARGVT_SKIP = 那一枚形参不问。
    const VARTYPE* paramVts;
    int32_t paramVtCount;
} vb6_DispMethodDesc;

// cgen生成的全局coclass描述表
extern const vb6_CoClassDesc g_vb6_coclasses[];
extern const int g_vb6_coclassCount;

// ============================================================
// VB6 COM对象 (IDispatch包装层)
// ============================================================

// VB6 COM对象结构
// 包装VB6类实例为COM IDispatch对象
typedef struct vb6_ComObject {
    const struct vb6_IDispatchVtable* vtable;
    LONG refCount;
    const vb6_CoClassDesc* desc;
    void* vb6Instance;  // VB6类实例
    int ownsInstance;  // Fix 188: 1=包装器拥有实例(释放时销毁), 0=借用(宿主拥有)
    struct vb6_ConnectionPointContainer* cpc;  // P6.6: 事件连接点容器 (lazy init)
    struct vb6_ProvideClassInfo2* pci;  // P6.6: IProvideClassInfo2 (lazy init)
} vb6_ComObject;

// IDispatch vtable (C风格)
typedef struct vb6_IDispatchVtable {
    // IUnknown
    HRESULT (STDMETHODCALLTYPE *QueryInterface)(vb6_ComObject*, REFIID, void**);
    ULONG (STDMETHODCALLTYPE *AddRef)(vb6_ComObject*);
    ULONG (STDMETHODCALLTYPE *Release)(vb6_ComObject*);
    // IDispatch
    HRESULT (STDMETHODCALLTYPE *GetTypeInfoCount)(vb6_ComObject*, UINT*);
    HRESULT (STDMETHODCALLTYPE *GetTypeInfo)(vb6_ComObject*, UINT, LCID, ITypeInfo**);
    HRESULT (STDMETHODCALLTYPE *GetIDsOfNames)(vb6_ComObject*, REFIID, LPOLESTR*, UINT, LCID, DISPID*);
    HRESULT (STDMETHODCALLTYPE *Invoke)(vb6_ComObject*, DISPID, REFIID, LCID, WORD, DISPPARAMS*, VARIANT*, EXCEPINFO*, UINT*);
} vb6_IDispatchVtable;

// 创建VB6 COM对象 (包装VB6实例为IDispatch)
// 账 #305 §B186: 这一步会走进类体的 Class_Initialize, 所以它自带一枚错误边界 ——
// pFailHr 交回「这一趟进门失败该给客户端哪个 HRESULT」: 体里没人接住的运行期错误折成
// 0x800A0000|错误号 (这一条通道没有 EXCEPINFO), 真·分配失败交回 E_OUTOFMEMORY, 认不出
// 的档不许冒充前者。成功时不动 *pFailHr。可传 NULL (调用方不关心失败形状)。
vb6_ComObject* vb6_ComObject_Create(const vb6_CoClassDesc* desc, HRESULT* pFailHr);

// Fix 099: 包装一个**已存在**的 VB6 类实例 (不调 factoryFunc).
// 用于 Public 对象字段 getter —— 字段实例在类内部创建, 是裸结构体指针.
// 实例 __comObj 已置则 AddRef 复用, 否则新建包装并回填.
// 前置条件: 实例所在类的结构体首字段是 __comObj (ExeComBridge 01 起所有类模块
// 都有该字段, DLL 与 EXE 工程一致).
vb6_ComObject* vb6_ComObject_FromInstance(const vb6_CoClassDesc* desc, void* instance);
// b879: 判定接收者是否是本工程 C3 COM 类包装对象（晚绑定 ByRef 数组才需要穿 BYREF 桥）。
int vb6_ComIsProjectObject(void* disp);
// Fix 188: 包装**宿主已拥有**的实例 (Public 对象字段 getter / 方法返回工程类实例).
// 释放语义与 FromInstance 不同: 客户端释放到 0 只回收包装器, 不销毁 VB6 实例.
vb6_ComObject* vb6_ComObject_FromBorrowedInstance(const vb6_CoClassDesc* desc, void* instance);

// Fix 099: 按类变量名 (VB6 模块名) 在 g_vb6_coclasses[] 中查描述, 未命中返回 NULL.
const vb6_CoClassDesc* vb6_FindCoClassDesc(const char* classVariable);

// Fix <vbeclipse> rev30: **裸工程类实例 → coclass 描述** 的反查。
// cgen 在每个类工厂 (`vb6_cls_X_New`) 里登记一次, 使晚绑定调用点传进来的
// `vb6_cls_X*` 能被认出来 —— 详见 vb6comserver_obj.c 里那张表的完整论证
// (症状: `vb6_ComCall(裸实例, …)` 恒返回 VT_EMPTY, 因为首字段 __comObj 是 NULL,
//  `vb6_ComIsDispatchable` 判否 ⇒ GetIDsOfNames 失败)。未登记 ⇒ 返回 NULL。
void vb6_RegisterProjectClassInstance(void* inst, const vb6_CoClassDesc* desc);
void vb6_UnregisterProjectClassInstance(void* inst);  /* 账 #481: 与登记配对, 由 _Destroy 在 free 前调 */
const vb6_CoClassDesc* vb6_FindProjectClassDesc(const void* inst);

// Fix 099: 从 IDispatch 取回 VB6 实例裸指针; 非本 RTL 产出的对象返回 NULL.
void* vb6_ComObject_GetInstance(void* pdisp);

// 账 #305 §B187 第五腿: **值自己说明自己** —— 这枚指针是不是我们自家的 vb6_ComObject
// 包装器。问句与 vb6_ComObject_GetInstance 同一条, 差别在交进来的东西: 那边拿到的是
// 调用点**已经确定**是包装器的表达式, 这边拿到的是"一枚槽里此刻装着什么" —— 可能是裸
// 工程类实例、外部 IDispatch、控件 HWND (宿主那一路交出去的就是句柄) 或一个随机整数,
// 而 GetInstance 头一句就是 obj->vtable 的**裸读** (vb6com_foreach.c 顶部那条
// "读 0x20404 撞 NULL+0x404" 的崩记录就是同一形状)。⇒ 三闸照抄 vb6_ComIsDispatchable
// (IsWindow / IsBadReadPtr / 首字段可读), 最后一闸换成**身份**: 首字段 == g_ComObjectVtable。
// 同一枚「值自己说明自己」问题的**低层闸**: 集合的引用计数 (uc_collection_api.inc)
// 与类名那两档共用这条身份判据, 但各自用不同的名字 —— 类名那一问的消费口径只钉
// vb6_ComObject_IsBoxed, 所有权那一问走这一枚 (object_slot_boxing B7)。
int32_t vb6_ComObject_IsVb6Wrapper(void* v);

int32_t vb6_ComObject_IsBoxed(void* v);

// ucTreeView: 包装器→实例的**定点**还原 (For Each 项目类分支专用)。与上面 IsBoxed
// 同闸 (IsWindow / 可读 / vtable 身份), 非包装器原样交回; 不要并进 vb6_ComUnpackObject
// —— 接口视图/As Object 那一族要的是 IDispatch (k174_vieweach_station_a)。
void* vb6_ComObject_UnboxVb6Instance(void* v);

// 账 #305 §B189 第一档: 「这枚包装器是哪一枚工程类」—— 交类模块名 (VB6 的 TypeName 对
// 工程内类实例答的就是类模块名)。只认 vb6_ComObject_IsBoxed 说"是"的值, 其余一律 NULL:
// 调用方 (vb6rtl_conv.c 的 vb6_TypeName) 拿 NULL 就继续走它原来的答案, 本刀不改标签也不改档。
BSTR vb6_ComObject_ClassNameBStr(void* v);

// 账 #305 新账 #471 第一百七十四刀: 同一问句的**不分配**那一档。兄弟那一枚服务 TypeName
// (一年调不了几回), 每调一次 SysAllocString 一次; 而 For Each 把集合元素交进视图槽那一站
// **每迭代一枚**都要问一次类名 ⇒ 那里要的是 desc 里那根现成的 ANSI 名, 不是又一枚 BSTR。
// 交回的指针归 desc 所有 (静态寿命), 调用方只比名字不释放; 认不出口径与兄弟一字相同 (NULL)。
const char* vb6_ComObject_ClassNameA(void* v);
/* 账 #305 §11.103: `TypeOf x Is <项目类>` 要问的那一位 —— 包装器先问 ClassNameA,
 * 不是包装器 (裸实例指针落进 void* 槽 / 工程内过程交回来的那一枚) 再问 512 格反查表。
 * 两位主人都在本模块, 不新开表; 表外答 NULL (调用方按"否"处理)。
 * 不分配、不归调用方释放。 */
const char* vb6_ComObject_ClassNameOfAny(void* v);

// ExeComBridge 03: 把工程类实例包成"COM 调用实参格式"的 VARIANT* (VT_DISPATCH).
// cgen 为每个类模块生成 vb6_ComPack_<类名>(void* instance) 包一层本函数; 触发场景
// 是 `New <本工程类>` 出现在 COM 调用实参位置
// (VBMAN_DEMO: `.Router.Reg "Demo", New bHello`). 原先裸 vb6_cls_X* 被直接塞进
// VT_DISPATCH, 对端取值/释放 AddRef 时把结构体首字段当 vtable → 0xC0000005.
// 这里先经 FromInstance 包装成真 IDispatch 再转 VARIANT.
// 引用计数: FromInstance 给出的 1 个引用直接转移给 VARIANT, 不再额外 AddRef
// (额外 AddRef 会让包装器与实例永不释放). 实例所在类未进 coclass 表
// (Private / 非 MultiUse|SingleUse) 时返回 NULL, 等效 VB6 的 Nothing.
void* vb6_ComPackVB6InstanceRaw(const char* classVariable, void* instance);

// B5: 带型工程类实例**变量**当晚绑定 COM 实参 —— 与 Raw 同形, 但走
// FromBorrowedInstance (加一枚引用, 不接管销毁权). 变量在调用后还活着,
// 用 Raw 会把它的实例所有权一起交给 VARIANT ⇒ 对端释放后再用是 UAF.
void* vb6_ComPackVB6InstanceBorrowed(const char* classVariable, void* instance);

// ============================================================
// Class Factory (IClassFactory实现)
// ============================================================

typedef struct vb6_ClassFactory {
    const struct vb6_IClassFactoryVtable* vtable;
    LONG refCount;
    const vb6_CoClassDesc* desc;  // 关联的coclass描述
} vb6_ClassFactory;

// IClassFactory vtable (C风格)
typedef struct vb6_IClassFactoryVtable {
    // IUnknown
    HRESULT (STDMETHODCALLTYPE *QueryInterface)(vb6_ClassFactory*, REFIID, void**);
    ULONG (STDMETHODCALLTYPE *AddRef)(vb6_ClassFactory*);
    ULONG (STDMETHODCALLTYPE *Release)(vb6_ClassFactory*);
    // IClassFactory
    HRESULT (STDMETHODCALLTYPE *CreateInstance)(vb6_ClassFactory*, IUnknown*, REFIID, void**);
    HRESULT (STDMETHODCALLTYPE *LockServer)(vb6_ClassFactory*, BOOL);
} vb6_IClassFactoryVtable;

// 获取指定CLSID的Class Factory
// 由DllGetClassObject调用
HRESULT vb6_GetClassFactory(REFCLSID rclsid, REFIID riid, void** ppv, 
                            const vb6_CoClassDesc* coclasses, int count);

// ============================================================
// DLL导出函数 (由cgen生成的包装函数调用)
// ============================================================

// DllCanUnloadNow - 判断DLL是否可卸载
HRESULT vb6_DllCanUnloadNow(void);

// 注册表辅助
// 注册一个coclass (CLSID + ProgID + InprocServer32)
HRESULT vb6_RegisterCoClass(const vb6_CoClassDesc* desc, const wchar_t* dllPath);

// 反注册一个coclass
HRESULT vb6_UnregisterCoClass(const vb6_CoClassDesc* desc);

// 获取当前DLL路径 (用于注册InprocServer32)
HRESULT vb6_GetDllPath(wchar_t* path, DWORD size);

// 第414格: ActiveX EXE (Type=OleExe) —— 当前 EXE 路径 / LocalServer32 注册 / 入口
HRESULT vb6_GetExePath(wchar_t* path, DWORD size);
HRESULT vb6_RegisterLocalServerCoClass(const vb6_CoClassDesc* desc, const wchar_t* exePath);
int vb6_ComExeMain(int argc, char** argv, const vb6_CoClassDesc* coclasses, int count);

// P6.13: TypeLib注册辅助
// 注册嵌入DLL资源的TypeLib到注册表
HRESULT vb6_RegisterTypeLib(const wchar_t* dllPath);
// 反注册TypeLib
HRESULT vb6_UnregisterTypeLib(const wchar_t* dllPath);


// ============================================================
// P6.6: 服务端 IConnectionPointContainer + IConnectionPoint
// 允许ActiveX DLL的COM对象向客户端触发事件
// ============================================================

typedef struct vb6_ConnectionPoint vb6_ConnectionPoint;
typedef struct vb6_ConnectionPointContainer vb6_ConnectionPointContainer;

// IConnectionPoint vtable
typedef struct vb6_IConnectionPointVtable {
    HRESULT (STDMETHODCALLTYPE *QueryInterface)(vb6_ConnectionPoint*, REFIID, void**);
    ULONG (STDMETHODCALLTYPE *AddRef)(vb6_ConnectionPoint*);
    ULONG (STDMETHODCALLTYPE *Release)(vb6_ConnectionPoint*);
    HRESULT (STDMETHODCALLTYPE *GetConnectionInterface)(vb6_ConnectionPoint*, IID*);
    HRESULT (STDMETHODCALLTYPE *GetConnectionPointContainer)(vb6_ConnectionPoint*, void**);
    HRESULT (STDMETHODCALLTYPE *Advise)(vb6_ConnectionPoint*, IUnknown*, DWORD*);
    HRESULT (STDMETHODCALLTYPE *Unadvise)(vb6_ConnectionPoint*, DWORD);
    HRESULT (STDMETHODCALLTYPE *EnumConnections)(vb6_ConnectionPoint*, void**);
} vb6_IConnectionPointVtable;

// IConnectionPoint 实现
struct vb6_ConnectionPoint {
    const vb6_IConnectionPointVtable* vtable;
    LONG refCount;
    IID sourceIid;
    vb6_ConnectionPointContainer* container;
    DWORD* cookies;
    IUnknown** sinks;
    int connCount;
    int connCapacity;
    DWORD nextCookie;
};

// IConnectionPointContainer vtable
typedef struct vb6_IConnectionPointContainerVtable {
    HRESULT (STDMETHODCALLTYPE *QueryInterface)(vb6_ConnectionPointContainer*, REFIID, void**);
    ULONG (STDMETHODCALLTYPE *AddRef)(vb6_ConnectionPointContainer*);
    ULONG (STDMETHODCALLTYPE *Release)(vb6_ConnectionPointContainer*);
    HRESULT (STDMETHODCALLTYPE *EnumConnectionPoints)(vb6_ConnectionPointContainer*, void**);
    HRESULT (STDMETHODCALLTYPE *FindConnectionPoint)(vb6_ConnectionPointContainer*, REFIID, void**);
} vb6_IConnectionPointContainerVtable;

// IConnectionPointContainer 实现
struct vb6_ConnectionPointContainer {
    const vb6_IConnectionPointContainerVtable* vtable;
    LONG refCount;
    vb6_ComObject* comObj;
    vb6_ConnectionPoint* connPoint;
};

// 为COM对象创建ConnectionPointContainer
vb6_ConnectionPointContainer* vb6_CPC_Create(vb6_ComObject* comObj);

// 通过COM对象触发事件 (由RaiseEvent调用)
void vb6_FireEvent(vb6_ComObject* comObj, int32_t dispid, VARIANT* args, int argc);

/* ucTreeView (2026-11-06): RaiseEvent 的**可观测 miss**。
 * 分发形状是 `if (me->events && me->events->onX) {...}` —— sink 没挂上 / 处理器没接
 * 时整条事件被**静默吞掉**, 这与"用户点了但没反应"在现象上不可区分 (本夹具的四条
 * 缺陷全部落在这一类)。cgen 现在在每个 RaiseEvent 的分发 else 臂上调本函数:
 * 只做计数 + (C3_OCX_TRACE 时) 一行 stderr, **不改语义**。px 脚本据此断言
 * NodeClick/Expand/Collapse 一族不是被静默丢掉的。 */
void vb6_UCEventMiss(const wchar_t* evtName);
int vb6_UCEventMissCount(void);
// ============================================================
// P6.6: IProvideClassInfo2 实现
// VBScript通过此接口发现事件源dispinterface
// ============================================================

typedef struct vb6_ProvideClassInfo2 vb6_ProvideClassInfo2;

// IProvideClassInfo2 vtable
typedef struct vb6_IProvideClassInfo2Vtable {
    // IUnknown
    HRESULT (STDMETHODCALLTYPE *QueryInterface)(vb6_ProvideClassInfo2*, REFIID, void**);
    ULONG (STDMETHODCALLTYPE *AddRef)(vb6_ProvideClassInfo2*);
    ULONG (STDMETHODCALLTYPE *Release)(vb6_ProvideClassInfo2*);
    // IProvideClassInfo
    HRESULT (STDMETHODCALLTYPE *GetClassInfo)(vb6_ProvideClassInfo2*, ITypeInfo**);
    // IProvideClassInfo2
    HRESULT (STDMETHODCALLTYPE *GetGUID)(vb6_ProvideClassInfo2*, DWORD, GUID*);
} vb6_IProvideClassInfo2Vtable;

// IProvideClassInfo2 实现
struct vb6_ProvideClassInfo2 {
    const vb6_IProvideClassInfo2Vtable* vtable;
    LONG refCount;
    vb6_ComObject* comObj;
};

// 为COM对象创建IProvideClassInfo2
vb6_ProvideClassInfo2* vb6_PCI_Create(vb6_ComObject* comObj);

#ifdef __cplusplus
}
#endif
