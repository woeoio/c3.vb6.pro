// vb6forms_uc 拆分片段 uc_collection_api (函数体)
// 内容 = 拆分前 vb6forms_uc.c 第 989~1185 行，逐行未改
// 在函数体内 #include；路径一律用 basename

// ucTreeView: 只对**工程类**包装器 (vb6_ComObject) 计引用。宿主包装器
// (Vb6HostWrap / 裸 HWND) 的寿命由宿主环管，按 COM 协议再计数会双份
// (czUI 的 GUI 门禁实测: 加计数后 exit 0xC000041D + latebind-miss 0/3)。
extern int32_t vb6_ComObject_IsVb6Wrapper(void* v);   /* vb6comserver_obj.c */
extern int32_t vb6_UC_IsHostWrap(void* obj);          /* uc_hostmodel.c */

/* 账 #305 §11.110 (第三百五十四刀): 宿主包装器那一档的**放手口**。
   集合里的对象元素是 vb6_ComPackObject 现包的一枚 Vb6HostWrap; 那一发引用在宿主
   分岔里是**移交**给接收方的 (vb6_ComDropPackedHostArgs 只 free 结构体、不清内容,
   见 vb6com_invoke.c 的注), 所以集合放手时得自己 Release 到 0 —— HW_Release 顺带
   把 ownsTarget 那一份载体引用还给内层集合。
   改前这一档没人放: 每枚 Add/Remove 漏一枚 Vb6HostWrap(约 3.1KB, 内含 24x64 名字表)
   + 一份内层 Collection 的载体引用 (实测 x86 两万轮 Add/Remove: 峰值工作集
   6144KB -> 73204KB, 增量正好 3.4KB/轮)。工程类包装器 (vb6_ComObject) 仍走
   vb6_ReleaseObject, 与 vb6_ComAddRefDispatch 那一对配平, 两档不能混。 */
static void vb6_coll_dropHostWrap(vb6_VARIANT* v) {
    if (!v || v->vt != vb6_vtDispatch || !v->pdispVal) return;
    if (!vb6_UC_IsHostWrap((void*)v->pdispVal)) return;
    IDispatch* d = (IDispatch*)v->pdispVal;
    v->pdispVal = NULL;          /* 先摘指针再放: 释放链里若回看这一格不会二次进 */
    d->lpVtbl->Release(d);
}

void* vb6_Collection_New(void) {
    vb6_CollRec* c = (vb6_CollRec*)calloc(1, sizeof(vb6_CollRec));
    if (c) { c->tag = VB6_UC_COLL_TAG; c->refs = 1; }
    vb6_ucIdentityBump();   /* b944: Host_IsHostObject 的按指针缓存随集合生命周期失效 */
    return c;
}

int32_t vb6_Collection_IsCollection(void* p) { return vb6_uc_isColl(p); }

/* 账 #305 §11.111 (第一百二十九刀): 内建 Collection 的**载体寿命**。
 * 缺口: 载体是 calloc 的一枚指针, 各槽存的直接是它, 而 Set 那对出口
 * (vb6_ComAddRefDispatch / vb6_ReleaseObject) 都先问 vb6_ComIsDispatchable —— 宿主对象
 * 一律不可分派 ⇒ 两个出口双双空跑。于是 `Set c = New Collection` 之后再怎么 Set Nothing /
 * 重新赋值, 载体既不拆、元素也不出厂 (实测 .temp/k129: A1/A2/A3 三条 terms 全 0)。
 * 本刀只把「已计数」这一档补上: New 时 refs=1, * 本刀只把「已计数」这一档补上: New 时 refs=1, 与 Set 那对出口成对; 到 0 时
 * 元素按 Remove 的口径逐枚放手, 再拆载体。 */
void vb6_Collection_AddRef(void* p) {
    vb6_CollRec* c = (vb6_CollRec*)p;
    if (vb6_uc_isColl(c)) c->refs++;
}

/* 返 1 = 这一发把载体拆了 (调用方据此知道里面那些对象已经出厂)。 */
int32_t vb6_Collection_Release(void* p) {
    vb6_CollRec* c = (vb6_CollRec*)p;
    if (!vb6_uc_isColl(c)) return 0;
    if (c->refs > 1) { c->refs--; return 0; }
    /* 最后一枚引用: 元素先出厂 (与 coll_push / Item 那两处 AddRef 配对), 再拆载体。
       逐枚的口径与 vb6_Collection_Remove 一字不差 —— 两处必须是同一条路。 */
    vb6_VARIANT* items = (vb6_VARIANT*)c->items;
    for (int32_t i = 0; items && i < c->count; i++) {
        vb6_VARIANT* v = &items[i];
        vb6_VariantValueFree(v);
        if (v->vt == vb6_vtDispatch && v->pdispVal) {
            if (vb6_UC_IsHostWrap((void*)v->pdispVal)) {
                vb6_coll_dropHostWrap(v);
            } else {
                vb6_ReleaseObject((void**)&v->pdispVal);
            }
        }
        if (c->keys && c->keys[i]) { SysFreeString(c->keys[i]); c->keys[i] = NULL; }
    }
    free(c->items);
    free(c->keys);
    c->items = NULL; c->keys = NULL; c->count = 0; c->cap = 0;
    c->tag = 0;   /* 先撕标再 free: 第二发 Release 不再认它 */
    vb6_ucIdentityBump();
    free(c);
    return 1;
}

static void vb6_coll_push(void* coll, const vb6_VARIANT* v, const wchar_t* key) {
    vb6_CollRec* c = (vb6_CollRec*)coll;
    if (!vb6_uc_isColl(c) || !v) return;
    if (c->count >= c->cap) {
        int32_t nc = c->cap ? c->cap * 2 : 8;
        vb6_VARIANT* ni = (vb6_VARIANT*)realloc(c->items, sizeof(vb6_VARIANT) * (size_t)nc);
        if (!ni) return;
        c->items = ni;
        wchar_t** nk = (wchar_t**)realloc(c->keys, sizeof(wchar_t*) * (size_t)nc);
        if (!nk) return;
        c->keys = nk;
        c->cap = nc;
    }
    if (!c->keys) {
        c->keys = (wchar_t**)calloc((size_t)(c->cap ? c->cap : 8), sizeof(wchar_t*));
    }
    vb6_VARIANT* dst = &((vb6_VARIANT*)c->items)[c->count];
    memset(dst, 0, sizeof(*dst));
    /* 账 #305 §B165 (第五十四刀): 改前只有串那一档另分配，其余裸结构赋值 ⇒ x86 的 Decimal
       存进来就是**别人那 16 字节的指针**，取回时早悬空(实测读回 2066035336255469780997 那一类
       数)。存值口径问那唯一一枚出口，与 vb6_Host_ClearVariant 的放那一对配平。 */
    vb6_VariantValueCopy(dst, v);
    /* 对象档: VB6 的 Collection.Add 复制的是**引用** —— 集合自己持有一份。
       此前这里借用不计数, 打包方那次 VariantClear 就把 vb6_ComObject 包装器
       free 掉了, 集合里的 pdispVal 随即悬空: ucTreeView 的 For Each 读回
       vb6Instance=NULL, 实测 rva=0x117CE av read target=0x84
       (RecursiveDraw 里 N->Height)。加引用与 Remove 的释放配对。
       第四百二十刀: 扩大到**真实 COM 对象** (IPicture 等) —— 原判据只认 vb6_ComObject
       包装器, 导致 Declare As IUnknown 出的 raw IPicture 集合不计数, 调用方 Set p=...
       释放后集合悬空 → UAF → 0xC0000374 堆损坏 (McListBox ReDrawList 图标链)。
       排除宿主包装器 (Vb6HostWrap 寿命由宿主环管, czUI 双份教训)。 */
    if (dst->vt == vb6_vtDispatch && dst->pdispVal && !vb6_UC_IsHostWrap((void*)dst->pdispVal))
        vb6_ComAddRefDispatch(dst->pdispVal);
    if (c->keys) c->keys[c->count] = key ? SysAllocString(key) : NULL;
    c->count++;
}

// 实参是 Windows VARIANT* (vb6_ComPackXxx 打包), 转成 RTL 形式后存入。
// VB6 的 Collection.Add 存**值拷贝**, 但 cgen 对标量局部变量实参发的是
// vb6_ComPackIntRef(&v) (VT_BYREF|VT_I4, 与 VB6 默认 ByRef 传参一致), 而
// vb6_Host_FromWinVariant 刻意把 ByRef 折成 Empty ⇒ `c.Add 局部变量` 之后
// 按索引取回恒为 0 (ucTreeView 实测: ImageListCount=3, 但 `cImageList(1..3)`
// 全 0 ⇒ 节点图标画不出)。这里在入库前先解引用 —— 值语义与 VB6 一致,
// 且不影响 vb6_Host_FromWinVariant 自身"ByRef 不收"的既有口径。
static void vb6_coll_fromWin(const void* winVar, vb6_VARIANT* out) {
    const VARIANT* wv = (const VARIANT*)winVar;
    if (wv && (wv->vt & VT_ARRAY)) {
        /* Collection.Add 可以存入整枚数组（如事件队列的 Variant 参数数组）。
           vb6_Host_FromWinVariant 刻意把数组折成 Empty；集合这里需要真保留数组，
           走服务端入站同一枚数组槽转换，并把新描述符标成 OWNED 交给 Clear 释放。 */
        extern void vb6_VariantBorrowIntoSlot(const VARIANT* src, void* slot);
        memset(out, 0, sizeof(*out));
        vb6_VariantBorrowIntoSlot(wv, out);
        if ((out->vt & vb6_vtArray) && out->parray && vb6_SaIs1D(out->parray))
            ((vb6_SafeArray1D*)out->parray)->fFeatures = (uint16_t)VB6_SA1D_FFEATURES_OWNED;
        return;
    }
    if (wv && (wv->vt & VT_BYREF)) {
        VARIANT tmp;
        VariantInit(&tmp);
        if (SUCCEEDED(VariantCopyInd(&tmp, wv))) {
            vb6_Host_FromWinVariant(&tmp, out);
            VariantClear(&tmp);
            return;
        }
        VariantClear(&tmp);
    }
    vb6_Host_FromWinVariant(winVar, out);
}

// 实参是 Windows VARIANT* (vb6_ComPackXxx 打包), 转成 RTL 形式后存入
void vb6_Collection_Add(void* coll, const void* winVar) {
    vb6_VARIANT hv;
    vb6_coll_fromWin(winVar, &hv);
    vb6_coll_push(coll, &hv, NULL);
    vb6_Host_ClearVariant(&hv);
}

// 带键 Add (VB6: 集合.Add Item, Key); 键重复时报 457
void vb6_Collection_AddKeyed(void* coll, const void* winVar, const wchar_t* key) {
    vb6_CollRec* c = (vb6_CollRec*)coll;
    if (vb6_uc_isColl(c) && key && c->keys) {
        for (int32_t i = 0; i < c->count; i++) {
            if (c->keys[i] && _wcsicmp(c->keys[i], key) == 0) {
                vb6_ErrRaiseNumber(457);
                return;
            }
        }
    }
    vb6_VARIANT hv;
    vb6_coll_fromWin(winVar, &hv);
    vb6_coll_push(coll, &hv, key);
    vb6_Host_ClearVariant(&hv);
}

int32_t vb6_Collection_Count(void* coll) {
    return vb6_uc_isColl(coll) ? ((vb6_CollRec*)coll)->count : 0;
}

// Fix 134: VB6 Collection.Add 的 Before/After 位置插入。
// Charts 2020 ucTreeMaps.AddLineSeries 用 `cValues.Remove j : cValues.Add v, , i`
// 做降序排序 —— 此前 Add 忽略 Before, 排序不生效, Squarified 布局顺序与 VB6 不符。
// before1/after1 为 1 基序号; before1 使新元素占据第 before1 位, after1 插到其后。
void vb6_Collection_AddAt(void* coll, const void* winVar, int32_t pos1) {
    vb6_CollRec* c = (vb6_CollRec*)coll;
    if (!vb6_uc_isColl(c) || !winVar) return;
    vb6_Collection_Add(coll, winVar);           // 先追加到尾部
    int32_t n = c->count;
    if (n <= 1) return;
    if (pos1 < 1) pos1 = 1;
    if (pos1 > n) pos1 = n;
    vb6_VARIANT* items = (vb6_VARIANT*)c->items;
    vb6_VARIANT tmp = items[n - 1];             // 刚追加的元素
    memmove(&items[pos1 - 1 + 1], &items[pos1 - 1],
            sizeof(vb6_VARIANT) * (size_t)(n - pos1));
    items[pos1 - 1] = tmp;
    if (c->keys) {
        wchar_t* kt = c->keys[n - 1];
        memmove(&c->keys[pos1 - 1 + 1], &c->keys[pos1 - 1],
                sizeof(wchar_t*) * (size_t)(n - pos1));
        c->keys[pos1 - 1] = kt;
    }
}

void vb6_Collection_AddKeyedAt(void* coll, const void* winVar, const wchar_t* key, int32_t pos1) {
    vb6_CollRec* c = (vb6_CollRec*)coll;
    if (!vb6_uc_isColl(c) || !winVar) return;
    vb6_Collection_AddKeyed(coll, winVar, key);  // 先追加 (含键重复检查)
    int32_t n = c->count;
    if (n <= 1) return;
    if (pos1 < 1) pos1 = 1;
    if (pos1 > n) pos1 = n;
    vb6_VARIANT* items = (vb6_VARIANT*)c->items;
    vb6_VARIANT tmp = items[n - 1];
    memmove(&items[pos1 - 1 + 1], &items[pos1 - 1],
            sizeof(vb6_VARIANT) * (size_t)(n - pos1));
    items[pos1 - 1] = tmp;
    if (c->keys) {
        wchar_t* kt = c->keys[n - 1];
        memmove(&c->keys[pos1 - 1 + 1], &c->keys[pos1 - 1],
                sizeof(wchar_t*) * (size_t)(n - pos1));
        c->keys[pos1 - 1] = kt;
    }
}

void vb6_Collection_Remove(void* coll, int32_t idx1) {
    vb6_CollRec* c = (vb6_CollRec*)coll;
    if (!vb6_uc_isColl(c) || idx1 < 1 || idx1 > c->count) return;
    vb6_VARIANT* items = (vb6_VARIANT*)c->items;
    vb6_VARIANT* v = &items[idx1 - 1];
    vb6_VariantValueFree(v);   /* 账 #305 §B165: 释放口径与 vb6_coll_push 同源(对象档照旧不动) */
    /* 与 coll_push 的 AddRef 配对: 集合自己那一份引用在这里放掉。
       第四百二十刀: 宿主包装器走 dropHostWrap，真实 COM 对象 / 工程类包装器 / 字体
       一律走 vb6_ReleaseObject (内含 isColl/isFont/IsDispatchable 分派)。 */
    if (v->vt == vb6_vtDispatch && v->pdispVal) {
        if (vb6_UC_IsHostWrap((void*)v->pdispVal)) {
            vb6_coll_dropHostWrap(v);
        } else {
            vb6_ReleaseObject((void**)&v->pdispVal);
        }
    }
    if (c->keys) {
        if (c->keys[idx1 - 1]) SysFreeString(c->keys[idx1 - 1]);
        memmove(&c->keys[idx1 - 1], &c->keys[idx1], sizeof(wchar_t*) * (size_t)(c->count - idx1));
    }
    memmove(&items[idx1 - 1], &items[idx1], sizeof(vb6_VARIANT) * (size_t)(c->count - idx1));
    c->count--;
}

// 按键删除 (VB6: 集合.Remove Key)
void vb6_Collection_RemoveByKey(void* coll, const wchar_t* key) {
    vb6_CollRec* c = (vb6_CollRec*)coll;
    if (!vb6_uc_isColl(c) || !key || !c->keys) return;
    for (int32_t i = 0; i < c->count; i++) {
        if (c->keys[i] && _wcsicmp(c->keys[i], key) == 0) {
            vb6_Collection_Remove(coll, i + 1);
            return;
        }
    }
}

// Item(i): 1-based; 取回的那一格自己持有一份 (宿主管道随后按同一口径放掉)
static void vb6_coll_itemCopy(const vb6_VARIANT* src, vb6_VARIANT* out) {
    memset(out, 0, sizeof(*out));
    vb6_VariantValueCopy(out, src);   /* 账 #305 §B165: 与 vb6_coll_push 同一枚出口 */
    /* 取回的那一格自己持有一份 (见下方 Item 注释): 掌管道随后按同一口径放掉,
       所以对象档必须在这里加引用, 否则放掉的是集合自己那一份。
       第四百二十刀: 同 push 扩大 —— 真实 COM 对象 (IPicture) 在 Item 取出时也需计数,
       调用方 vb6_ReleaseObject 才能与集合的持久引用解耦。 */
    if (out->vt == vb6_vtDispatch && out->pdispVal) {
        /* 第 353 格: 元素常常是**宿主包装器** (`vb6_ComObject_IsVb6Wrapper` 不认),
           而调用方经 `vb6_ComUnpackObject` 拿到的是**解包后的裸 Collection**, 随后
           `Set` 退出时由 `vb6_ReleaseObject` 释放。原先只给包装器加引用 ⇒ 裸载体
           从未计数却被释放 (实测内层表在第二次使用前就没了, 过滤器对任何消息都答 True)。 */
        extern void* vb6_UC_UnwrapHost(void* obj);
        void* host = vb6_UC_UnwrapHost(out->pdispVal);
        if (host && vb6_uc_isColl(host)) {
            vb6_Collection_AddRef(host);
        } else if (!vb6_UC_IsHostWrap((void*)out->pdispVal)) {
            vb6_ComAddRefDispatch(out->pdispVal);
        }
    }
}

void vb6_Collection_Item(void* coll, int32_t idx1, void* outV) {
    vb6_VARIANT* out = (vb6_VARIANT*)outV;
    vb6_CollRec* c = (vb6_CollRec*)coll;
    if (!vb6_uc_isColl(c) || idx1 < 1 || idx1 > c->count) {
        vb6_ho_setVariantEmpty(out);
        return;
    }
    vb6_coll_itemCopy(&((const vb6_VARIANT*)c->items)[idx1 - 1], out);
}

// 按键查找 (VB6: 集合(Key)); 未找到时报错 5 (供 On Error Resume Next + Err 判定)
int32_t vb6_Collection_ItemByKey(void* coll, const wchar_t* key, void* outV) {
    vb6_VARIANT* out = (vb6_VARIANT*)outV;
    vb6_CollRec* c = (vb6_CollRec*)coll;
    if (vb6_uc_isColl(c) && key && c->keys) {
        for (int32_t i = 0; i < c->count; i++) {
            if (c->keys[i] && _wcsicmp(c->keys[i], key) == 0) {
                vb6_coll_itemCopy(&((const vb6_VARIANT*)c->items)[i], out);
                return 1;
            }
        }
    }
    vb6_ho_setVariantEmpty(out);
    vb6_ErrRaiseNumber(5);   // 无效的过程调用或参数 (键不存在)
    return 0;
}

// cgen 对 `As New Collection` 生成 vb6_cls_<Name>_New(); 内建 Collection 无项目类,
// 以此别名桥接 (见 cgen_decl_var.cpp / cgen_localdecl.cpp 的 Collection 注册).
void* vb6_cls_Collection_New(void) { return vb6_Collection_New(); }

// For Each 枚举器: {coll, nextIdx} 两元素句柄, 语义同 Controls 枚举
// 注意: 句柄首元素存的是指针, 必须用 intptr_t 存储 —— x64 下按 int32_t 存会
// 截断高 32 位, vb6_ForEach_Next 里再当指针解引用即 0xC0000005.
void* vb6_Collection_EnumInit(void* coll) {
    intptr_t* e = (intptr_t*)malloc(sizeof(intptr_t) * 2);
    if (e) { e[0] = (intptr_t)coll; e[1] = 0; }
    return e;
}

int32_t vb6_Collection_EnumNext(void* enumPtr, void* outV) {
    vb6_VARIANT* out = (vb6_VARIANT*)outV;
    intptr_t* e = (intptr_t*)enumPtr;
    if (!e) return 0;
    vb6_CollRec* c = (vb6_CollRec*)e[0];
    if (!vb6_uc_isColl(c) || e[1] >= c->count) return 0;
    vb6_coll_itemCopy(&((const vb6_VARIANT*)c->items)[e[1]++], out);
    return 1;
}

// blade-458: bridge raw companion IVbCollection vtable calls onto C3's
// internal vb6_CollRec object (used by New Collection). The companion TLB
// exposes VB6 Collection in a PreserveSig-style ABI where Item returns an
// HRESULT status (>= 0 when found) instead of raising VB error 5 when the
// optional out Variant is NULL. External COM Collection objects still use
// their real vtable below.
static int32_t vb6_coll_rawIndex(vb6_CollRec* c, void* pindex, int32_t* perr) {
    *perr = 5;
    if (!c || !pindex) return -1;
    const VARIANT* wv = (const VARIANT*)pindex;
    const VARTYPE vt = (VARTYPE)(wv->vt & 0x0FFF);
    if (vt == VT_BSTR && wv->bstrVal) {
        if (c->keys) {
            for (int32_t i = 0; i < c->count; i++) {
                if (c->keys[i] && _wcsicmp(c->keys[i], wv->bstrVal) == 0) {
                    *perr = 0;
                    return i;
                }
            }
        }
        return -1;
    }
    int32_t n = 0;
    if (vt == VT_I4) n = (int32_t)wv->lVal;
    else if (vt == VT_I2) n = (int32_t)wv->iVal;
    else if (vt == VT_UI4) n = (int32_t)wv->ulVal;
    else if (vt == VT_R8) n = (int32_t)wv->dblVal;
    else {
        vb6_VARIANT hv;
        memset(&hv, 0, sizeof(hv));
        vb6_coll_fromWin(pindex, &hv);
        n = vb6_VariantToLong(hv);
        vb6_Host_ClearVariant(&hv);
    }
    if (n < 1 || n > c->count) {
        *perr = 9;
        return -1;
    }
    *perr = 0;
    return n - 1;
}

int32_t vb6_IVbCollectionRawCall(void* coll, int32_t slot,
                                 void* a0, void* a1, void* a2, void* a3) {
    if (vb6_uc_isColl(coll)) {
        vb6_CollRec* c = (vb6_CollRec*)coll;
        switch (slot) {
            case 7: {  /* Item(Index, pvarRet Optional) */
                int32_t perr = 0;
                int32_t at = vb6_coll_rawIndex(c, a0, &perr);
                if (perr) return (int32_t)0x80070057;  /* E_INVALIDARG (< 0) */
                if (a1) {
                    vb6_coll_itemCopy(&((const vb6_VARIANT*)c->items)[at],
                                      (vb6_VARIANT*)a1);
                }
                return 0;
            }
            case 8: {  /* Add(Item, Key Optional, Before Optional, After Optional) */
                (void)a2; (void)a3;
                if (!a0) return (int32_t)0x80070057;
                const wchar_t* key = NULL;
                if (a1) {
                    const VARIANT* kv = (const VARIANT*)a1;
                    if ((kv->vt & 0x0FFF) == VT_BSTR) key = kv->bstrVal;
                }
                if (key && c->keys) {
                    for (int32_t i = 0; i < c->count; i++) {
                        if (c->keys[i] && _wcsicmp(c->keys[i], key) == 0)
                            return (int32_t)0x80070057;
                    }
                }
                vb6_VARIANT hv;
                memset(&hv, 0, sizeof(hv));
                vb6_coll_fromWin(a0, &hv);
                vb6_coll_push(coll, &hv, key);
                vb6_Host_ClearVariant(&hv);
                return 0;
            }
            case 9:  /* count(pcRet) */
                if (a0) *(int32_t*)a0 = c->count;
                return 0;
            case 10: {  /* Remove(Index) */
                int32_t perr = 0;
                int32_t at = vb6_coll_rawIndex(c, a0, &perr);
                if (perr) return (int32_t)0x80070057;
                vb6_Collection_Remove(coll, at + 1);
                return 0;
            }
            case 11:  /* NewEnum(ppunk): internal C3 collection has no COM enumerator */
                if (a0) *(void**)a0 = NULL;
                return (int32_t)0x80004001;  /* E_NOTIMPL */
            default:
                break;
        }
    }
    if (!coll) return (int32_t)0x80004003;  /* E_POINTER */
    void** vtbl = *(void***)coll;
    if (!vtbl) return (int32_t)0x80004003;
    switch (slot) {
        case 7: {
            int32_t (__stdcall *fn)(void*, void*, void*) =
                (int32_t (__stdcall *)(void*, void*, void*))vtbl[7];
            return fn(coll, a0, a1);
        }
        case 8: {
            int32_t (__stdcall *fn)(void*, void*, void*, void*, void*) =
                (int32_t (__stdcall *)(void*, void*, void*, void*, void*))vtbl[8];
            return fn(coll, a0, a1, a2, a3);
        }
        case 9: {
            int32_t (__stdcall *fn)(void*, void*) =
                (int32_t (__stdcall *)(void*, void*))vtbl[9];
            return fn(coll, a0);
        }
        case 10: {
            int32_t (__stdcall *fn)(void*, void*) =
                (int32_t (__stdcall *)(void*, void*))vtbl[10];
            return fn(coll, a0);
        }
        case 11: {
            int32_t (__stdcall *fn)(void*, void*) =
                (int32_t (__stdcall *)(void*, void*))vtbl[11];
            return fn(coll, a0);
        }
        default:
            return (int32_t)0x80004001;
    }
}
