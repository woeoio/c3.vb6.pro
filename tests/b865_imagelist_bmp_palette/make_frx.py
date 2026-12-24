"""生成 tests/b865_imagelist_bmp_palette/B865.frx。

b865: ImageList 设计期图片以 **带 'BM' 文件头的 8bpp BMP** 存进 .frx
(KafraDesk frmPopup.frx 的 ImageList2 图标正是这种形态: 26x20 8bpp,
clrUsed=55, bfOffBits=274)。此前 vb6forms_imagelist.c 的 IlBitmapFromMem
把像素起点写死成 14+biSize=54, 把调色板字节当像素喂给 CreateDIBitmap,
图标解码成黑块、hover 图整块全黑。

本夹具生成一张 4x4 8bpp BMP: clrUsed=55、bfOffBits=274, 像素全为索引 1
(调色板[1]=红 RGB(255,0,0)); 若像素起点错成 54, GetPixel 读到的不是红。
"""
import os, struct

W = H = 4
CLR_USED = 55
PALETTE = [(0, 0, 0)] * CLR_USED
PALETTE[1] = (255, 0, 0)   # RGB; BMP palette 存 B,G,R,0

def make_bmp8():
    row = ((W + 3) // 4) * 4
    pixels = bytearray()
    for _ in range(H):
        pixels += bytes([1]) * W + b'\x00' * (row - W)
    pal = b''.join(bytes([b, g, r, 0]) for (r, g, b) in PALETTE)
    off = 14 + 40 + len(pal)
    dib = struct.pack('<IiiHHIIiiII', 40, W, H, 1, 8, 0, len(pixels), 0, 0, CLR_USED, CLR_USED)
    hdr = struct.pack('<2sIHHI', b'BM', off + len(pixels), 0, 0, off)
    bmp = hdr + dib + pal + bytes(pixels)
    assert len(hdr) == 14 and off == 274 and len(bmp) == off + len(pixels)
    return bmp

def main():
    base = os.path.dirname(os.path.abspath(__file__))
    bmp = make_bmp8()
    guid = bytes.fromhex('0452e30b918fce119de300aa004bb851')  # StdPicture CLSID
    magic = struct.pack('<I', 0x746C)
    rec = struct.pack('<I', 28 + len(bmp)) + guid + magic + struct.pack('<I', len(bmp)) + bmp
    with open(os.path.join(base, 'B865.frx'), 'wb') as f:
        f.write(rec)
    print('B865.frx bytes=%d len(BMP)=%d bfOffBits=274 clrUsed=55' % (len(rec), len(bmp)))

if __name__ == '__main__':
    main()