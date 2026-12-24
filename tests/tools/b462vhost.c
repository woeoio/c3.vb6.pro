/* b462vhost.c -- blade-462 raw caller for the v6t combinator table, VB6-native wire:
 *   slot 7 VByRef: VARIANT* (&caller storage)      callee writes "WROTE"
 *   slot 8 VByVal: VARIANT* (&16-byte temp)        impl mS = "V" & CStr(v)
 *   slot 9 PA:     SAFEARRAY** (&psa of VT_VARIANT) impl mN = a(0) + UBound(a)
 * Prints what the raw call observed; the VB side prints its snapshot after return.
 */
#include <windows.h>
#include <oleauto.h>
#include <stdio.h>

typedef unsigned long (__stdcall *PFN_AR)(void *self);
typedef void (__stdcall *PFN_VREF)(void *self, VARIANT *v);
typedef void (__stdcall *PFN_VVAL)(void *self, VARIANT *v);
typedef void (__stdcall *PFN_PA)(void *self, SAFEARRAY **ppsa);

static void *slot(void *obj, int idx) {
    void **vtbl = *(void ***)obj;
    return vtbl[idx];
}

static void putElem(SAFEARRAY *psa, long i, VARIANT *pv) {
    long idx = i;
    SafeArrayPutElement(psa, &idx, pv);
}

void __stdcall RawVar(void *obj) {
    if (!obj) { printf("OBJ=NULL\n"); fflush(stdout); return; }

    unsigned long a1 = ((PFN_AR)slot(obj, 1))(obj);
    unsigned long r1 = ((PFN_AR)slot(obj, 2))(obj);
    printf("REF_DELTA=%ld\n", (long)a1 - (long)r1);

    /* slot 7: ByRef Variant -> callee must rewrite our storage in place */
    VARIANT vr; VariantInit(&vr);
    V_VT(&vr) = VT_I4; V_I4(&vr) = 5;
    ((PFN_VREF)slot(obj, 7))(obj, &vr);
    if (V_VT(&vr) == VT_BSTR && V_BSTR(&vr) && 0 == lstrcmpW(V_BSTR(&vr), L"WROTE"))
        printf("VRAW=WROTE\n");
    else
        printf("VRAW=BAD vt=0x%04X\n", (unsigned)V_VT(&vr));
    VariantClear(&vr);

    /* slot 8: ByVal Variant as &temp (VB6 wire) */
    VARIANT vt; VariantInit(&vt);
    V_VT(&vt) = VT_R8; V_R8(&vt) = 2.5;
    ((PFN_VVAL)slot(obj, 8))(obj, &vt);
    /* slot 9: ParamArray &psa, elements {7,8,9} */
    SAFEARRAYBOUND bd; bd.cElements = 3; bd.lLbound = 0;
    SAFEARRAY *psa = SafeArrayCreate(VT_VARIANT, 1, &bd);
    if (!psa) { printf("PSA=NULL\n"); fflush(stdout); return; }
    VARIANT e;
    VariantInit(&e); V_VT(&e) = VT_I4;
    e.lVal = 0;
    V_I4(&e) = 7; putElem(psa, 0, &e);
    V_I4(&e) = 8; putElem(psa, 1, &e);
    V_I4(&e) = 9; putElem(psa, 2, &e);
    SAFEARRAY *arg = psa;
    ((PFN_PA)slot(obj, 9))(obj, &arg);

    fflush(stdout);
    /* ownership: VB6 ParamArray = callee destroys (impl body vb6_PA_Destroy); do NOT free here */
}
