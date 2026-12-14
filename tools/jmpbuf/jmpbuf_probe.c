/* jmpbuf_probe.c -- measure the REAL MSVC jmp_buf layout (x64 + x86).
 *
 * Why: the RTL error-frame trace (C3_ERR_TRACE=1) has to print the saved
 * RIP/RSP of a jmp_buf that may already be dead (the frame owner returned
 * long ago).  Which word holds the saved RIP / saved RSP must be MEASURED,
 * not guessed from a header: a wrong offset prints plausible garbage and
 * poisons the symbolization of a crash.
 *
 * Method (pure C, no inline asm -- MSVC x64 has none, and a deliberate AV
 * with EXCEPTION_CONTINUE_EXECUTION just re-faults forever):
 *   1. call setjmp() into a local buffer;
 *   2. right after it, call a noinline helper that records its own return
 *      address (_ReturnAddress) -- that address sits a few bytes ABOVE the
 *      resume address setjmp stored, in the same function, so any buffer
 *      word that is an image address just below it is the saved RIP;
 *   3. dump every word of the buffer next to anchors: the module base/size
 *      (code addresses) and a local in the same frame (stack neighbourhood);
 *   4. verdict: saved RIP = the image word within 64 bytes below the helper
 *      return address; saved RSP = the word close to the local.
 *
 * Cross-check: <setjmp.h> documents the same layout (x86 _JUMP_BUFFER:
 * Ebp,Ebx,Edi,Esi,Esp,Eip,... ; x64: Frame,Rbx,Rsp,Rbp,...,Rip), so the
 * measured offsets must agree with the documented ones.
 *
 * Build: tools\jmpbuf\build.bat  (both bitnesses from this one source)
 * NOTE: keep this file ASCII-only -- cmd.exe reads UTF-8 non-ASCII as ANSI.
 */
#include <stdio.h>
#include <setjmp.h>
#include <windows.h>

#if defined(_M_X64)
typedef unsigned __int64 word_t;
#define WORD_BYTES 8
#else
typedef unsigned long word_t;
#define WORD_BYTES 4
#endif

#define JMP_WORDS ((int)(sizeof(jmp_buf) / sizeof(word_t)))

static jmp_buf          g_env;             /* the buffer being measured */
static void*            g_env_addr = 0;
static void*            g_local_addr = 0;  /* a local in the setjmp frame */
static void*            g_mark_addr = 0;   /* return address of the helper call */
static unsigned char*   g_mod_base = 0;
static unsigned long    g_mod_size = 0;

static void module_range(void) {
    unsigned char* b = (unsigned char*)GetModuleHandleA(NULL);
    DWORD pe_off;
    unsigned char* nt;
    if (!b) return;
    pe_off = *(DWORD*)(b + 0x3C);
    nt = b + pe_off;
    g_mod_base = b;
    g_mod_size = *(unsigned long*)(nt + 24 + 56);   /* SizeOfImage */
}

__declspec(noinline) static void mark(void) {
    g_mark_addr = _ReturnAddress();
}

static const char* classify(word_t v) {
    unsigned long long uv = (unsigned long long)v;
    if (v == 0) return "zero";
    if (g_mod_base && uv >= (unsigned long long)g_mod_base &&
        uv < (unsigned long long)(g_mod_base + g_mod_size))
        return "IMAGE(code)";
    if (g_local_addr) {
        long long d = (long long)uv - (long long)(size_t)g_local_addr;
        if (d > -0x20000 && d < 0x20000) return "stack?";
    }
    return "other";
}

static void dump(void) {
    int i;
    word_t* w = (word_t*)g_env;
    printf("=== MSVC jmp_buf layout probe ===\n");
#if defined(_M_X64)
    printf("ARCH=x64\n");
#else
    printf("ARCH=x86\n");
#endif
    printf("sizeof(jmp_buf)=%u bytes  words=%d  word_bytes=%d\n",
           (unsigned)sizeof(jmp_buf), JMP_WORDS, WORD_BYTES);
    printf("mod_base=%p mod_size=0x%lx\n", (void*)g_mod_base, g_mod_size);
    printf("env_addr=%p  local_addr=%p  mark_ret=%p\n",
           g_env_addr, g_local_addr, g_mark_addr);
    for (i = 0; i < JMP_WORDS; i++) {
        word_t v = w[i];
        const char* mark2 = "";
        if (g_local_addr) {
            long long d = (long long)v - (long long)(size_t)g_local_addr;
            if (d > -0x400 && d < 0x400) mark2 = "  (near local)";
        }
        printf("  [%2d] off=0x%03x val=0x%016llx %-11s%s\n",
               i, i * WORD_BYTES, (unsigned long long)v, classify(v), mark2);
    }
    printf("--- verdict ---\n");
    for (i = 0; i < JMP_WORDS; i++) {
        unsigned long long uv = (unsigned long long)w[i];
        long long below;
        if (!g_mod_base || !g_mark_addr) continue;
        if (uv < (unsigned long long)g_mod_base) continue;
        if (uv >= (unsigned long long)(g_mod_base + g_mod_size)) continue;
        below = (long long)g_mark_addr - (long long)uv;
        if (below >= 0 && below < 64)
            printf("SAVED_RIP_CANDIDATE off=0x%x word=%d val=0x%llx (%lld bytes below mark_ret)\n",
                   i * WORD_BYTES, i, uv, below);
    }
    for (i = 0; i < JMP_WORDS; i++) {
        long long d = (long long)w[i] - (long long)(size_t)g_local_addr;
        if (d > -0x200 && d < 0x200)
            printf("SAVED_RSP_CANDIDATE off=0x%x word=%d val=0x%llx (delta_to_local=%lld)\n",
                   i * WORD_BYTES, i, (unsigned long long)w[i], d);
    }
    fflush(stdout);
}

__declspec(noinline) static void measure(void) {
    volatile int anchor = 0;
    g_local_addr = (void*)&anchor;
    g_env_addr = (void*)g_env;
    if (setjmp(g_env) == 0) {
        mark();     /* g_mark_addr = return address of this call */
    }
    dump();
}

int main(void) {
    module_range();
    measure();
    return 0;
}
