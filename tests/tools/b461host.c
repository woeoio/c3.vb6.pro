/* b461host.c -- blade-461 native raw caller for the v6t combinator table.

 * Receives the ObjPtr(o As ICur) shadow pointer from C3 VB code and behaves
 * like hand-written shellcode: vtbl[7]/vtbl[8] are the M3/M4 trampoline slots.
 * Currency is passed VB6-native: 8-byte scaled integer (CY); ByRef = pointer
 * to that integer. After the call, print the (possibly written-back) integers
 * so the harness can assert exact scaled values:
 *   M3: 150000 (15@) + 3*10000 (a=3 -> +3@)      => M3_OUT=180000
 *   M4: 25000 (2.5@) + 100000 (10@)              => M4_OUT=125000
 * Also exercises the shadow-aware IUnknown slots (AddRef/Release delta).
 */
#include <windows.h>
#include <stdio.h>

typedef long (__stdcall *PFN_QI)(void *self, const void *riid, void **ppv);
typedef unsigned long (__stdcall *PFN_AR)(void *self);
typedef void (__stdcall *PFN_M3)(void *self, long a, long long *cur);
typedef void (__stdcall *PFN_M4)(void *self, long long cin, long long *cout);

static void *slot(void *obj, int idx) {
    void **vtbl = *(void ***)obj;
    return vtbl[idx];
}

void __stdcall RawCur(void *obj) {
    if (!obj) { printf("OBJ=NULL\n"); fflush(stdout); return; }

    unsigned long a1 = ((PFN_AR)slot(obj, 1))(obj);        /* AddRef   */
    unsigned long r1 = ((PFN_AR)slot(obj, 2))(obj);        /* Release  */
    printf("REF_DELTA=%ld\n", (long)a1 - (long)r1);
    fflush(stdout);

    long long c = 150000;                                   /* 15.0000@ */
    ((PFN_M3)slot(obj, 7))(obj, 3, &c);
    printf("M3_OUT=%lld\n", c);

    long long o = 100000;                                   /* 10@      */
    ((PFN_M4)slot(obj, 8))(obj, 25000LL, &o);               /* 2.5@     */
    printf("M4_OUT=%lld\n", o);

    fflush(stdout);
}
