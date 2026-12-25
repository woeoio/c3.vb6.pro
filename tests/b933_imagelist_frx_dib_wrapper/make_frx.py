"""Generate tests/b933_imagelist_frx_dib_wrapper/B933.frx.

b933: VB6 ImageList design-time image in .frx can be a legacy 22-byte-wrapped
DIB (width/height bytes + palette + H rows of color + H rows of 1bpp mask).
Homefinancing frm_main.frx uses this shape for both 24bpp and 8bpp icons.
Previously IlBitmapFromMem failed to recognize the wrapper and misused the
GDI handle returned by vb6_LoadPictureFromMemory as IPicture* -> crash.
"""
import os, struct

W = H = 4

def build_inner(bpp):
    color_stride = ((W * bpp + 31) // 32) * 4
    mask_stride = ((W + 31) // 32) * 4
    color = bytearray()
    for _ in range(H):
        row = bytearray()
        for _ in range(W):
            if bpp == 24:
                row += bytes([0x00, 0x00, 0xFF])       # BGR red
            elif bpp == 8:
                row += bytes([1])                      # palette[1] = blue
            else:
                raise ValueError(bpp)
        row += b'\x00' * (color_stride - len(row))
        color += row
    mask = bytearray()
    for _ in range(H):
        mask += b'\x00' * mask_stride                  # 0 = opaque
    payload = bytes(color) + bytes(mask)
    if bpp == 8:
        pal = bytearray(256 * 4)
        pal[1 * 4:1 * 4 + 4] = bytes([0xFF, 0x00, 0x00, 0])  # BGRA blue
        pal_blob = bytes(pal)
        clr_used = 0
        size_image = 0
    else:
        pal_blob = b''
        clr_used = 0
        size_image = len(payload)
    dib = struct.pack('<IiiHHIIiiII', 40, W, H * 2, 1, bpp, 0, size_image, 0, 0, clr_used, 0)
    dib_blob = dib + pal_blob + payload
    wrapper = bytes([0, 0, 1, 0, 1, 0, W, H]) + struct.pack('<IHII', 0, 0, len(dib_blob), 22)
    inner = wrapper + dib_blob
    if len(inner) % 4:
        inner += b'\x00' * (4 - len(inner) % 4)
    assert len(wrapper) == 22
    return inner

def rec(inner, offset):
    guid = bytes.fromhex('0452e30b918fce119de300aa004bb851')
    magic = struct.pack('<I', 0x746C)
    return struct.pack('<I', 28 + len(inner)) + guid + magic + struct.pack('<I', len(inner)) + inner

def main():
    base = os.path.dirname(os.path.abspath(__file__))
    r1 = rec(build_inner(24), 0)
    r2 = rec(build_inner(8), len(r1))
    with open(os.path.join(base, 'B933.frx'), 'wb') as f:
        f.write(r1 + r2)
    print('B933.frx bytes=%d offset2=0x%X' % (len(r1 + r2), len(r1)))

if __name__ == '__main__':
    main()
