# check_b865_imagelist_bmp_palette.ps1 — ImageList 设计期 8bpp BM 图标按 bfOffBits 解码 (账 #b865)
#
# 病因 (KafraDesk 记事簿存储/关闭上方三个图标带黑色方块, hover 整个图标全黑):
#   frmPopup.frx 的 ImageList2 设计期图片记录是带 "BM" 文件头的 8bpp BMP
#   (26x20, clrUsed=55, bfOffBits=274)。vb6forms_imagelist.c 的 IlBitmapFromMem
#   此前把像素起点写死成 14+biSize=54, 把调色板字节当像素喂给 CreateDIBitmap,
#   8bpp 图标被解码成黑块; hover 的 over 图同理整块全黑。像素起点必须取
#   BITMAPFILEHEADER.bfOffBits (d+10)。
#
# 用法: powershell -File scripts\check_b865_imagelist_bmp_palette.ps1 ; 退出码 0=全绿

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
if ($env:C3_CHECK_ROOT) { $root = $env:C3_CHECK_ROOT }

$rtl = Join-Path $root 'src\rtl\core\vb6forms\vb6forms_imagelist.c'
$runner = Join-Path $root 'tests\run_tests.ps1'
$dir = Join-Path $root 'tests\b865_imagelist_bmp_palette'
$vbp = Join-Path $dir 'B865.vbp'
$frm = Join-Path $dir 'Frm865.frm'
$frx = Join-Path $dir 'B865.frx'
$py = Join-Path $dir 'make_frx.py'

$script:red = 0
function Read-Text($p) { return [System.IO.File]::ReadAllText($p) }
function Has($what, $cond) {
    if ($cond) { Write-Host ("  ok   " + $what) -ForegroundColor Green }
    else { Write-Host ("  RED  " + $what) -ForegroundColor Red; $script:red++ }
}

$t = Read-Text $rtl
$i0 = $t.IndexOf('static HBITMAP IlBitmapFromMem(const void* data, int size) {')
$i1 = $t.IndexOf('// ===================== IDispatch 包装 (b854) =====================', $i0)
$fn = ''
if ($i0 -ge 0 -and $i1 -gt $i0) { $fn = $t.Substring($i0, $i1 - $i0) }
Has "R1 IlBitmapFromMem 定位成功" ($fn.Length -gt 200)
Has "R1 BM 路径从文件头 d+10 读 bfOffBits 作为像素起点" (
    $fn.Contains('DWORD off = *(const DWORD*)(const void*)(d + 10);') -and
    $fn.Contains('if (off >= 14 + (DWORD)bh->biSize && off < (DWORD)size) bits = d + off;'))
Has "R1 不再把像素起点写死为 14+biSize" (-not $fn.Contains('bits = d + 14 + bh->biSize;'))
Has "R1 仍走 CreateDIBitmap(hdc, bh, CBM_INIT, bits, bh, DIB_RGB_COLORS)" (
    $fn.Contains('CreateDIBitmap(hdc, bh, CBM_INIT, bits, bh, DIB_RGB_COLORS)') -and
    $fn.Contains('if (bh && bits)'))

Has "R2 夹具四件套在位" (
    (Test-Path -LiteralPath $vbp) -and (Test-Path -LiteralPath $frm) -and
    (Test-Path -LiteralPath $frx) -and (Test-Path -LiteralPath $py))
$v = Read-Text $vbp
Has "R2 B865.vbp 以 Frm865 启动" ($v.Contains('Form=Frm865.frm') -and $v.Contains('Startup="Frm865"'))
$f = Read-Text $frm
Has "R2 Frm865 设计期 ImageList1 p8 + Picture 赋值/ListImage.Draw 双路径 GetPixel" (
    $f.Contains('.ListImage(1, "p8", "B865.frx":00000000)') -and
    $f.Contains('Set Picture1.Picture = ImageList1.ListImages("p8").Picture') -and
    $f.Contains('ImageList1.ListImages("p8").Draw Picture2.hdc, 0, 0') -and
    $f.Contains('B865-PIC=') -and $f.Contains('B865-DRAW=') -and $f.Contains('B865-DONE'))
$p = Read-Text $py
Has "R2 生成脚本明确 8bpp / clrUsed=55 / bfOffBits=274 / 调色板[1]=红" (
    $p.Contains('CLR_USED = 55') -and $p.Contains('PALETTE[1] = (255, 0, 0)') -and
    $p.Contains("struct.pack('<2sIHHI', b'BM'") -and $p.Contains('assert len(hdr) == 14 and off == 274'))

if (Test-Path -LiteralPath $frx) {
    $b = [System.IO.File]::ReadAllBytes($frx)
    $imgLen = [BitConverter]::ToInt32($b, 24)
    $payload = 28
    $bm = ($b.Length -ge $payload + 2 -and $b[$payload] -eq 0x42 -and $b[$payload + 1] -eq 0x4D)
    $bfOff = if ($b.Length -ge $payload + 14) { [BitConverter]::ToInt32($b, $payload + 10) } else { -1 }
    $bpp = if ($b.Length -ge $payload + 30) { [BitConverter]::ToInt16($b, $payload + 28) } else { -1 }
    $clrUsed = if ($b.Length -ge $payload + 50) { [BitConverter]::ToInt32($b, $payload + 46) } else { -1 }
    $px = if ($b.Length -ge $payload + $bfOff + 1) { $b[$payload + $bfOff] } else { -1 }
    Has "R2 B865.frx 是 ImageList 记录 + BM 文件头 + 8bpp + clrUsed=55 + bfOffBits=274 + 像素索引=1" (
        $b.Length -eq 318 -and $imgLen -eq 290 -and $bm -and $bpp -eq 8 -and $clrUsed -eq 55 -and $bfOff -eq 274 -and $px -eq 1)
}

$r = Read-Text $runner
Has "R3 run_tests 登记 b865 静态门" ($r.Contains('check_b865_imagelist_bmp_palette.ps1'))
Has "R3 run_tests 登记 b865 双架构运行期与像素针" (
    $r.Contains("Test-Vbp 'b865_imagelist_bmp_palette'") -and
    $r.Contains("Test-Vbp 'b865_imagelist_bmp_palette_x86'") -and
    $r.Contains('"B865-PIC=255"') -and $r.Contains('"B865-DRAW=255"') -and $r.Contains('"B865-DONE"'))

if ($script:red -gt 0) { Write-Host ("FAILED (" + $script:red + " 项)") -ForegroundColor Red; exit 1 }
Write-Host "PASS: b865 ImageList 设计期 BM 图标按 bfOffBits 解码 (bfOffBits=274/8bpp/clrUsed=55 像素红)" -ForegroundColor Green
exit 0