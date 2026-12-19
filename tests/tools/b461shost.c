/* b461shost.c -- blade-461 native raw caller for typelib-sink CY slots.

 * Receives the canonical thin IFakeCur COM pointer of a VB class (same bridge
 * route as b451host) and drives the real vtable slots with VB6-native CY
 * encodings (8-byte scaled integers / pointers to them):
 *   slot 3 M3(long a, CY* cur): 150000 + 3*10000           => M3_OUT=180000
 *   slot 4 get_Amt(CY* p):      m_amt = 7.25@              => AMT_OUT=72500
 *   slot 5 S4(CY in, CY* out):  25000 + 100000             => S4_OUT=125000
 */
#include <windows.h>
#include <oleauto.h>
#include <oleauto.h>
#include <stdio.h>

typedef long (__stdcall *PFN_QI)(void *self, const void *riid, void **ppv);
typedef unsigned long (__stdcall *PFN_AR)(void *self);
typedef long (__stdcall *PFN_M3)(void *self, long a, long long *cur);
typedef long (__stdcall *PFN_AMT)(void *self, long long *p);
typedef long (__stdcall *PFN_S4)(void *self, long long cin, long long *cout);
typedef long (__stdcall *PFN_VR)(void *self, VARIANT *v);
typedef long (__stdcall *PFN_VB)(void *self, VARIANT v);
typedef long (__stdcall *PFN_PA2)(void *self, long n, SAFEARRAY **ppsa);
typedef long (__stdcall *PFN_VR)(void *self, VARIANT *v);
typedef long (__stdcall *PFN_VB)(void *self, VARIANT v);
typedef long (__stdcall *PFN_PA2)(void *self, long n, SAFEARRAY **ppsa);

static void *slot(void *obj, int idx) {
    void **vtbl = *(void ***)obj;
    return vtbl[idx];
}

void __stdcall HitCur(void **x) {
    void *thin = (x ? *x : NULL);
    printf("THIN=%s\n", thin ? "OK" : "NULL");
    fflush(stdout);
    if (!thin) return;

    GUID iid = {0x9B610002, 0x4610, 0x4C01, {0x90, 0x01, 0x00, 0x00, 0x00, 0x00, 0xB4, 0x61}};
    void *p = NULL;
    long hr = ((PFN_QI)slot(thin, 0))(thin, &iid, &p);
    printf("QI_HR=0x%08lX same=%s\n", (unsigned long)hr, (p == thin) ? "yes" : "no");
    fflush(stdout);
    if (FAILED(hr) || !p) return;

    unsigned long a1 = ((PFN_AR)slot(p, 1))(p);
    unsigned long r1 = ((PFN_AR)slot(p, 2))(p);
    printf("REF_DELTA=%ld\n", (long)a1 - (long)r1);

    long long c = 150000;
    long h3 = ((PFN_M3)slot(p, 3))(p, 3, &c);
    printf("M3_HR=0x%08lX M3_OUT=%lld\n", (unsigned long)h3, c);

    long long amt = -1;
    long h4 = ((PFN_AMT)slot(p, 4))(p, &amt);
    printf("AMT_HR=0x%08lX AMT_OUT=%lld\n", (unsigned long)h4, amt);

    long long o = 100000;
    long h5 = ((PFN_S4)slot(p, 5))(p, 25000LL, &o);
    printf("S4_HR=0x%08lX S4_OUT=%lld\n", (unsigned long)h5, o);

    /* blade-462: [in,out] VARIANT* — callee rewrites our storage */
    VARIANT v6; VariantInit(&v6); V_VT(&v6) = VT_I4; V_I4(&v6) = 5;
    long h6 = ((PFN_VR)slot(p, 6))(p, &v6);
    printf("VR_HR=0x%08lX VR_WRITE=%s\n", (unsigned long)h6,
           (V_VT(&v6) == VT_BSTR && V_BSTR(&v6) && !lstrcmpW(V_BSTR(&v6), L"VRX")) ? "1" : "0");
    VariantClear(&v6);

    /* [in] VARIANT struct-byval (MIDL binding from this tlb) */
    VARIANT vb; VariantInit(&vb); V_VT(&vb) = VT_R8; V_R8(&vb) = 2.5;
    long h7 = ((PFN_VB)slot(p, 7))(p, vb);
    printf("VB_HR=0x%08lX\n", (unsigned long)h7);

    /* ParamArray: &psa of VT_VARIANT {7,8,9}; callee destroys */
    SAFEARRAYBOUND bd; bd.cElements = 3; bd.lLbound = 0;
    SAFEARRAY *psa = SafeArrayCreate(VT_VARIANT, 1, &bd);
    long h8 = 0;
    if (psa) {
        VARIANT e; VariantInit(&e); V_VT(&e) = VT_I4;
        long ix;
        V_I4(&e) = 7; ix = 0; SafeArrayPutElement(psa, &ix, &e);
        V_I4(&e) = 8; ix = 1; SafeArrayPutElement(psa, &ix, &e);
        V_I4(&e) = 9; ix = 2; SafeArrayPutElement(psa, &ix, &e);
        SAFEARRAY *arg = psa;
        h8 = ((PFN_PA2)slot(p, 8))(p, 100, &arg);
    }
    printf("PA_HR=0x%08lX PSA_MADE=%s\n", (unsigned long)h8, psa ? "yes" : "no");

    ((PFN_AR)slot(p, 2))(p);   /* drop QI ref */
    fflush(stdout);
}
