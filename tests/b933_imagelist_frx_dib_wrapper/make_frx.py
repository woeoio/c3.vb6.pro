"""Generate tests/b933_imagelist_frx_dib_wrapper/B933.frx.

b933: VB6 ImageList design-time image in .frx can be a legacy 22-byte-wrapped
DIB (width/height bytes + DIB offset/size), followed by H rows of 24bpp color
and H rows of 1bpp AND mask. Homefinancing frm_main.frx uses this shape.
Previously IlBitmapFromMem failed to recognize the wrapper and misused the
GDI handle returned by vb6_LoadPictureFromMemory as IPicture* -> crash.
"""
import os, struct

W = H = 4

def build_inner():
    color_stride = ((W * 24 + 31) // 32) * 4
    mask_stride = ((W + 31) // 32) * 4
    color = bytearray()
    for _ in range(H):
        row = bytearray()
        for _ in range(W):
            row += bytes([0x00, 0x00, 0xFF])   # BGR red
        row += b'\x00' * (color_stride - len(row))
        color += row
    mask = bytearray()
    for _ in range(H):
        mask += b'\x00' * mask_stride          # 0 = opaque
    payload = bytes(color) + bytes(mask)
    dib = struct.pack('<IiiHHIIiiII', 40, W, H * 2, 1, 24, 0, len(payload), 0, 0, 0, 0)
    dib_blob = dib + payload
    wrapper = bytes([0, 0, 1, 0, 1, 0, W, H]) + struct.pack('<IHII', 0, 0, len(dib_blob), 22)
    inner = wrapper + dib_blob
    if len(inner) % 4:
        inner += b'\x00' * (4 - len(inner) % 4)
    assert len(wrapper) == 22
    return inner

def main():
    base = os.path.dirname(os.path.abspath(__file__))
    inner = build_inner()
    guid = bytes.fromhex('0452e30b918fce119de300aa004bb851')
    magic = struct.pack('<I', 0x746C)
    rec = struct.pack('<I', 28 + len(inner)) + guid + magic + struct.pack('<I', len(inner)) + inner
    with open(os.path.join(base, 'B933.frx'), 'wb') as f:
        f.write(rec)
    print('B933.frx bytes=%d inner=%d' % (len(rec), len(inner)))

if __name__ == '__main__':
    main()
