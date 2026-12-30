/* Minimal <stdatomic.h> shim for MSVC 2019 (no C11 atomics). */
#ifndef MSVC_STDATOMIC_SHIM_H
#define MSVC_STDATOMIC_SHIM_H
#include <intrin.h>

#ifndef _Atomic
#define _Atomic
#endif

#define atomic_load(p)      (*(p))
#define atomic_store(p, v)  do { *(p) = (v); } while (0)

#define atomic_exchange(p, v) _Generic((p), \
    uint8_t  *: (uint8_t)_InterlockedExchange8((char*)(p), (char)(v)), \
    uint16_t *: (uint16_t)_InterlockedExchange16((short*)(p), (short)(v)), \
    uint32_t *: (uint32_t)_InterlockedExchange((long*)(p), (long)(v)), \
    uint64_t *: (uint64_t)_InterlockedExchange64((__int64*)(p), (__int64)(v)))

#define atomic_fetch_add(p, v) _Generic((p), \
    uint8_t  *: (uint8_t)_InterlockedExchangeAdd8((char*)(p), (char)(v)), \
    uint16_t *: (uint16_t)_InterlockedExchangeAdd16((short*)(p), (short)(v)), \
    uint32_t *: (uint32_t)_InterlockedExchangeAdd((long*)(p), (long)(v)), \
    uint64_t *: (uint64_t)_InterlockedExchangeAdd64((__int64*)(p), (__int64)(v)))

#define atomic_fetch_sub(p, v) _Generic((p), \
    uint8_t  *: (uint8_t)_InterlockedExchangeAdd8((char*)(p), (char)-(v)), \
    uint16_t *: (uint16_t)_InterlockedExchangeAdd16((short*)(p), (short)-(v)), \
    uint32_t *: (uint32_t)_InterlockedExchangeAdd((long*)(p), (long)-(v)), \
    uint64_t *: (uint64_t)_InterlockedExchangeAdd64((__int64*)(p), (__int64)-(v)))

#define atomic_fetch_or(p, v) _Generic((p), \
    uint8_t  *: (uint8_t)_InterlockedOr8((char*)(p), (char)(v)), \
    uint16_t *: (uint16_t)_InterlockedOr16((short*)(p), (short)(v)), \
    uint32_t *: (uint32_t)_InterlockedOr((long*)(p), (long)(v)), \
    uint64_t *: (uint64_t)_InterlockedOr64((__int64*)(p), (__int64)(v)))

#define atomic_fetch_and(p, v) _Generic((p), \
    uint8_t  *: (uint8_t)_InterlockedAnd8((char*)(p), (char)(v)), \
    uint16_t *: (uint16_t)_InterlockedAnd16((short*)(p), (short)(v)), \
    uint32_t *: (uint32_t)_InterlockedAnd((long*)(p), (long)(v)), \
    uint64_t *: (uint64_t)_InterlockedAnd64((__int64*)(p), (__int64)(v)))

#define atomic_fetch_xor(p, v) _Generic((p), \
    uint8_t  *: (uint8_t)_InterlockedXor8((char*)(p), (char)(v)), \
    uint16_t *: (uint16_t)_InterlockedXor16((short*)(p), (short)(v)), \
    uint32_t *: (uint32_t)_InterlockedXor((long*)(p), (long)(v)), \
    uint64_t *: (uint64_t)_InterlockedXor64((__int64*)(p), (__int64)(v)))

static __inline int atomic_compare_exchange_strong_u8(uint8_t* p, uint8_t* expected, uint8_t desired) {
    uint8_t old = (uint8_t)_InterlockedCompareExchange8((char*)p, (char)desired, (char)*expected);
    if (old == *expected) return 1;
    *expected = old; return 0;
}
static __inline int atomic_compare_exchange_strong_u16(uint16_t* p, uint16_t* expected, uint16_t desired) {
    uint16_t old = (uint16_t)_InterlockedCompareExchange16((short*)p, (short)desired, (short)*expected);
    if (old == *expected) return 1;
    *expected = old; return 0;
}
static __inline int atomic_compare_exchange_strong_u32(uint32_t* p, uint32_t* expected, uint32_t desired) {
    uint32_t old = (uint32_t)_InterlockedCompareExchange((long*)p, (long)desired, (long)*expected);
    if (old == *expected) return 1;
    *expected = old; return 0;
}
static __inline int atomic_compare_exchange_strong_u64(uint64_t* p, uint64_t* expected, uint64_t desired) {
    uint64_t old = (uint64_t)_InterlockedCompareExchange64((__int64*)p, (__int64)desired, (__int64)*expected);
    if (old == *expected) return 1;
    *expected = old; return 0;
}
#define atomic_compare_exchange_strong(p, e, d) _Generic((p), \
    uint8_t  *: atomic_compare_exchange_strong_u8((uint8_t*)(p), (uint8_t*)(e), (uint8_t)(d)), \
    uint16_t *: atomic_compare_exchange_strong_u16((uint16_t*)(p), (uint16_t*)(e), (uint16_t)(d)), \
    uint32_t *: atomic_compare_exchange_strong_u32((uint32_t*)(p), (uint32_t*)(e), (uint32_t)(d)), \
    uint64_t *: atomic_compare_exchange_strong_u64((uint64_t*)(p), (uint64_t*)(e), (uint64_t)(d)))

#endif
