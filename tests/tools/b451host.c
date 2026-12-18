/* b451host.c -- blade-451 headless fake COM server.
 *
 * Exported as FakeSrv(void** x).  The C3-built fixture hands us x = &thin, where
 * thin is the *canonical thin COM pointer* of a VB class that Implements the
 * typelib pure-vtable interface IVBWebView2CreateEnvironmentCompletedHandler
 * (IID {4E8A3389-C9D8-4BD2-B6B5-124FEE6CC14D}).  This mirrors exactly what
 * WebView2Loader receives via ObjPtr(oHandler) -> the bridge's vb6_tv_thin.
 *
 * We then act like any external COM server: QueryInterface the real IID, exercise
 * AddRef/Release (refcount balance), and call the Invoke vtable slot.  The
 * bridge's B3d trans-call must carry that raw call back into the VB _Invoke
 * implementation (which bumps a counter the VB caller reads back).  One ASCII
 * reading per line, so the test harness can assert on substrings.
 */
#include <windows.h>
#include <stdio.h>

typedef long (__stdcall *PFN_QI)(void *self, const void *riid, void **ppv);
typedef unsigned long (__stdcall *PFN_AR)(void *self);
typedef long (__stdcall *PFN_INVOKE)(void *self, long hr, void *env);

static void *slot(void *obj, int idx) {
    void **vtbl = *(void ***)obj;
    return vtbl[idx];
}

void __stdcall FakeSrv(void **x) {
    void *thin = (x ? *x : NULL);
    printf("THIN=%s\n", thin ? "OK" : "NULL");
    fflush(stdout);
    if (!thin) return;

    /* QI the real typelib IID (not IUnknown): proves the bridge answers raw IIDs. */
    GUID iid = {0x4E8A3389, 0xC9D8, 0x4BD2, {0xB6,0xB5,0x12,0x4F,0xEE,0x6C,0xC1,0x4D}};
    void *p = NULL;
    long hr = ((PFN_QI)slot(thin, 0))(thin, &iid, &p);
    printf("QI_HR=0x%08lX p=%s same=%s\n", (unsigned long)hr,
           p ? "OK" : "NULL", (p == thin) ? "yes" : "no");
    fflush(stdout);
    if (FAILED(hr) || !p) { if (p) ((PFN_AR)slot(p,2))(p); return; }

    /* refcount balance: AddRef then Release must return to the same value. */
    unsigned long a1 = ((PFN_AR)slot(p, 1))(p);   /* AddRef  -> +1 */
    unsigned long r1 = ((PFN_AR)slot(p, 2))(p);   /* Release -> back */
    printf("REF_ADDREF=%lu REF_AFTER_RELEASE=%lu delta=%ld\n",
           (unsigned long)a1, (unsigned long)r1, (long)a1 - (long)r1);
    fflush(stdout);

    /* Invoke slot 3 -> B3d trans-call into the VB _Invoke implementation. */
    long hri = ((PFN_INVOKE)slot(p, 3))(p, 0 /*S_OK*/, NULL);
    printf("INVOKE_HR=0x%08lX\n", (unsigned long)hri);
    fflush(stdout);

    /* release the ref QI gave us: back to the VB-held count (balanced). */
    unsigned long r2 = ((PFN_AR)slot(p, 2))(p);
    printf("REF_FINAL=%lu\n", (unsigned long)r2);
    fflush(stdout);
}
