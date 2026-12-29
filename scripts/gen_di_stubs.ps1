# gen_di_stubs.ps1 - generate Win32 forwarding stubs for `Declare` symbols, one file per Lib family.
#
# Why: C3 maps every `Declare ... Lib "x"` to `extern <ret> __stdcall vb6_di_<alias>(...)`
# (Fix 076) and the RTL must provide the implementation. Hand-writing them one by one is
# what kept the link phase red, so this tool derives each stub from C3's own generated
# header prototype (which is the ABI the caller actually uses) and forwards 1:1.
#
# Family-aware + re-runnable (2026-09-17):
#   C3 now emits `/* vb6_di_lib: <lib> */` immediately before every generated `vb6_di_*`
#   prototype, so this tool groups the stubs by DLL family and writes one .c per family
#   (vb6_di_<family>_stubs.c). It no longer needs the external unresolved-symbol list
#   (.temp/unresolved_syms.txt, long gone) -- the input is the generated header set
#   itself, so a re-run only needs a session dir. Symbols already implemented by hand in
#   vb6_di_stubs.c are detected and skipped, and stale generated files are removed.
#
# Usage:
#   powershell -File scripts\gen_di_stubs.ps1 [-SessionDir <dir>] [-OutDir <dir>] [-HandFile <c>]
#   -SessionDir defaults to the newest %TEMP%\C3C\<id> (where C3 puts generated .c/.h)
#   -OutDir     defaults to src\rtl\core\di
#   -HandFile   defaults to <OutDir>\vb6_di_stubs.c (hand-written stubs, skipped here)
#
# ASCII-only file (PowerShell 5.1 reads .ps1 as ANSI without BOM).
param(
    [string]$SessionDir = '',
    [string]$OutDir = '',
    [string]$HandFile = ''
)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$utf8 = [System.Text.Encoding]::UTF8

if ($SessionDir -eq '') {
    $base = Join-Path $env:LOCALAPPDATA 'Temp\C3C'
    if (-not (Test-Path $base)) { $base = Join-Path $env:TEMP 'C3C' }
    $SessionDir = (Get-ChildItem $base -Directory | Sort-Object LastWriteTime -Descending |
        Select-Object -First 1).FullName
}
if ($OutDir -eq '') { $OutDir = Join-Path $root 'src\rtl\core\di' }
if ($HandFile -eq '') { $HandFile = Join-Path $OutDir 'vb6_di_stubs.c' }

# ---------- 0. family table: one output file vb6_di_<name>_stubs.c per family ----------
# Grouping follows the DLL the VB6 `Declare` actually targets. Libs that are too small to
# carry a file of their own are merged into the closest domain family (documented above).
$families = @(
    @{ name = 'win32';   libs = @('kernel32', 'winmm') },
    @{ name = 'user32';  libs = @('user32', 'gdi32', 'dwmapi', 'comctl32', 'uxtheme') },
    @{ name = 'gdiplus'; libs = @('gdiplus') },
    @{ name = 'crypto';  libs = @('crypt32', 'bcrypt', 'ncrypt') },
    @{ name = 'com';     libs = @('ole32', 'oleaut32', 'advapi32', 'comdlg32') },
    @{ name = 'net';     libs = @('ws2_32', 'iphlpapi') },
    @{ name = 'shell';   libs = @('shell32', 'shlwapi', 'imagehlp') },
    @{ name = 'propsys'; libs = @('propsys') }
)
$libToFamily = @{}
foreach ($fam in $families) { foreach ($l in $fam.libs) { $libToFamily[$l] = $fam.name } }

# ---------- 0a. extras a family needs beyond New-Banner's common prelude ----------
# $familyIncludes: SDK headers whose APIs a `Declare` can name but the common prelude never
# reaches. Without them the cast names an undeclared identifier (C2065) -- and because the di
# files are the shared RTL, one such stub turns every project's build red.
#   win32    tlhelp32.h   CreateToolhelp32Snapshot, Process32First(W), Process32Next(W)
#   unknown  icm.h        GetColorDirectoryW        (mscms)
#            psapi.h      GetProcessMemoryInfo      (psapi)
#            setupapi.h   SetupDi*                  (setupapi)
#            wininet.h    Internet*, HttpQueryInfoW (wininet)
#            usp10.h      Script*                   (usp10)
# $unknownLibs: every lib the unknown family's stubs may call. Libs with no family of their own
# land in vb6_di_unknown_stubs.c, and that file always names the whole list (same reason as the
# czUI note in the family loop): a carried-over stub keeps calling its API, and a default lib
# nobody references is never pulled in.
$familyIncludes = @{
    'win32'   = @('tlhelp32.h')
    'unknown' = @('icm.h', 'psapi.h', 'setupapi.h', 'wininet.h', 'usp10.h')
    'propsys' = @('propvarutil.h')
}
$unknownLibs = @('imm32', 'msimg32', 'version', 'winspool', 'msvfw32', 'oledlg',
                 'mscms', 'psapi', 'setupapi', 'wininet', 'usp10', 'normaliz', 'ntdll', 'shfolder',
                 'mpr', 'secur32')
# $familyForwardDecls: explicit-A entry points that NO SDK header prototypes under /DUNICODE
#   win32  GetEnvironmentStringsA   (sysinfoapi.h declares the generic form only)
#   unknown GetUserNameExA          (secext.h needs subauth.h types; declaring it costs two headers)
# The cast-name would otherwise be C2065. Keep signatures matching the real exports.
$familyForwardDecls = @{
    'win32'   = @('char* WINAPI GetEnvironmentStringsA(void);')
    'unknown' = @('int WINAPI GetUserNameExA(int NameFormat, char* lpNameBuffer, unsigned long* nSize);')
}

# ---------- 0a2. APIs with no usable SDK declaration: resolved by name ----------
# A stub forwards by casting the SDK's own declaration to C3's prototype. These APIs have no
# such declaration under the RTL's compile flags, so there is nothing to cast to; they are
# resolved by name from the DLL of the Declare instead (vb6_di_dllproc in New-Banner).
#   DllGetVersion(Ex)              comctl32's version API is not declared for C.
#   SHCreateItemFromParsingName    shobjidl_core.h keeps these behind _WIN32_IE >= 0x0700,
#   SHCreateItemFromIDList         and the driver compiles the RTL with /D_WIN32_IE=0x0600.
#   AssocGetPerceivedType          shlwapi.h gates it behind _WIN32_IE >= 0x0603.
#   IWIC*_Proxy, WIC*_Proxy        windowscodecs' C-callable WIC proxies: no SDK header declares
#     (windowscodecs only)         them; wincodec.h has only the C++ vtable macro of the base name.
$noDeclApi = @('DllGetVersion', 'DllGetVersionEx', 'SHCreateItemFromParsingName', 'SHCreateItemFromIDList', 'AssocGetPerceivedType')

# ---------- 0b. gdiplus 二级分组 (2026-09-20) ----------
# gdiplus 家族单文件已达 110 桩/828 行, 按对象域拆 5 份输出到子目录 OutDir\gdiplus\。
# 路由规则与对旧 vb6_di_gdiplus_stubs.c 的一次性拆分保持一致, 顺序敏感:
# 先 text/image/brush (PathGradient 在此吃掉), 再 Clip (拦截 SetClipPath), 再 Path, 兜底 draw。
$gdiplusSubs = @('draw', 'text', 'image', 'brush', 'path')
function Get-GdiplusSub([string]$api) {
    if ($api -match 'Font|String')                { return 'text' }
    if ($api -match 'Image|Bitmap|Effect')        { return 'image' }
    if ($api -match 'Brush|SolidFill|LineBrush|Texture|PathGradient|Pen') { return 'brush' }
    if ($api -match 'Clip')                       { return 'draw' }
    if ($api -match 'Path|PointCount')            { return 'path' }
    return 'draw'
}

Write-Output "session: $SessionDir"
Write-Output "outdir : $OutDir"

# ---------- 1. index prototypes (+ their Lib family) from generated headers ----------
$protos = @{}
$order = New-Object System.Collections.Generic.List[string]
$noLib = New-Object System.Collections.Generic.List[string]
$headers = Get-ChildItem $SessionDir -File | Where-Object { $_.Extension -eq '.h' }
foreach ($f in $headers) {
    $ls = [System.IO.File]::ReadAllLines($f.FullName, $utf8)
    $curLib = ''
    for ($i = 0; $i -lt $ls.Count; $i++) {
        $l = $ls[$i]
        if ($l -match 'vb6_di_lib:\s*([^\s*]*)\s*\*/') {
            $curLib = $matches[1].ToLower()
            if ($curLib.EndsWith('.dll')) { $curLib = $curLib.Substring(0, $curLib.Length - 4) }
            continue
        }
        if ($l -notmatch '^\s*extern\b') { continue }
        if ($l -notmatch 'vb6_di_') { continue }
        $buf = $l.Trim()
        $j = $i
        while ((($buf.ToCharArray() | Where-Object { $_ -eq '(' }).Count) -gt
               (($buf.ToCharArray() | Where-Object { $_ -eq ')' }).Count) -and $j + 1 -lt $ls.Count) {
            $j++
            $buf = $buf + ' ' + $ls[$j].Trim()
        }
        $m = [regex]::Match($buf, '^extern\s+(.+?)\s+(?:__stdcall\s+)?(vb6_di_[A-Za-z0-9_]+)\s*\(')
        if (-not $m.Success) { continue }
        $name = $m.Groups[2].Value
        if ($protos.ContainsKey($name)) { continue }
        $ret = $m.Groups[1].Value.Trim()
        # project-generated return types (vb6_*): pointer -> void*, by-value -> intptr_t
        # (ABI: pointer-sized). The RTL cannot name them, and returning void*/intptr_t is fine
        # because __stdcall decoration depends only on arg bytes, not the return type.
        if ($ret -match 'vb6_[A-Za-z0-9_]*\s*\*') {
            $ret = [regex]::Replace($ret, 'vb6_[A-Za-z0-9_]*\s*\*', 'void*')
        } elseif ($ret -match 'vb6_[A-Za-z0-9_]*') {
            $ret = 'intptr_t'
        }
        $pOpen = $buf.IndexOf('(', $m.Index + $m.Length - 1)
        $pClose = $buf.LastIndexOf(')')
        if ($pOpen -lt 0 -or $pClose -le $pOpen) { continue }
        $params = $buf.Substring($pOpen + 1, $pClose - $pOpen - 1).Trim()
        if ($params -eq 'void') { $params = '' }
        if ($curLib -eq '') { $noLib.Add($name) }
        $protos[$name] = @{ ret = $ret; params = $params; lib = $curLib }
        $order.Add($name)
    }
}
Write-Output ("prototypes found: " + $protos.Count)

# ---------- 2. symbols already implemented by hand (must not be emitted again) ----------
$hand = @{}
if (Test-Path $HandFile) {
    foreach ($ln in [System.IO.File]::ReadAllLines($HandFile, $utf8)) {
        $m = [regex]::Match($ln, '\b(vb6_di_[A-Za-z0-9_]+)\s*\(')
        if ($m.Success) { $hand[$m.Groups[1].Value] = 1 }
    }
}
Write-Output ("hand-written symbols skipped: " + $hand.Count)

# ---------- 3. split parameter list on top-level commas ----------
function Split-Params([string]$p) {
    if ($p.Trim() -eq '') { return @() }
    $out = @()
    $depth = 0
    $cur = ''
    foreach ($ch in $p.ToCharArray()) {
        if ($ch -eq '(' -or $ch -eq '[') { $depth++ }
        if ($ch -eq ')' -or $ch -eq ']') { $depth-- }
        if ($ch -eq ',' -and $depth -eq 0) { $out += $cur; $cur = ''; continue }
        $cur += $ch
    }
    if ($cur.Trim() -ne '') { $out += $cur }
    return $out
}

# ---------- 4. emit one body list per family ----------
$bodies = @{}
$usedLibs = @{}
foreach ($fam in $families) {
    $bodies[$fam.name] = New-Object System.Collections.Generic.List[string]
    $usedLibs[$fam.name] = @{}
}
$bodies['unknown'] = New-Object System.Collections.Generic.List[string]
$usedLibs['unknown'] = @{}
foreach ($sub in $gdiplusSubs) { $bodies['gdiplus_' + $sub] = New-Object System.Collections.Generic.List[string] }
$skipped = New-Object System.Collections.Generic.List[string]
$noProto = New-Object System.Collections.Generic.List[string]
$badUdt = New-Object System.Collections.Generic.List[string]
$seen = @{}
$counts = @{}

# commctrl macros that wrap a real function: they cannot be used as a function-pointer cast
# target (the identifier is undeclared -> C2065). Key = Declare alias; fn = real function to
# call; extra = literal args appended after the original ones.
# ImageList_AddIcon / ImageList_ReplaceIcon are handled by $specialBodies below because
# their correct HICON routing and 64-bit handle zero-extension are not a simple rename.
$macroMap = @{}

# Semantic fixes that used to live as hand edits in vb6_di_user32_stubs.c. They must stay
# in the generator so a symbol-level regeneration (add-only carry-over only preserves
# symbols absent from the new session) cannot silently replace them with raw forwarders:
#   * HBITMAP/HICON are 32-bit kernel handles carried in VB Long -> zero-extend before call;
#   * HIMAGELIST is a comctl32 heap pointer -> never truncate it;
#   * ImageList_AddIcon/ReplaceIcon must reach ImageList_ReplaceIcon (HICON), not
#     ImageList_Add/Replace (HBITMAP).
$specialBodies = @{
    'GetWindowLongA' = @(
        'intptr_t __stdcall {FN}(intptr_t hWnd, intptr_t nIndex) {',
        '    /* GWL_WNDPROC(-4): Common-Controls v6 manifest makes the ANSI query return a',
        '       64-bit user32 WOW64 thunk (0xFFFFxxxx) that a 32-bit process cannot execute;',
        '       use GetWindowLongW for this index so VB6 subclass thunks get a real address. */',
        '    if (nIndex == -4)',
        '        return ((intptr_t (WINAPI *)(intptr_t, intptr_t))GetWindowLongW)(hWnd, nIndex);',
        '    return ((intptr_t (WINAPI *)(intptr_t, intptr_t))GetWindowLongA)(hWnd, nIndex);',
        '}'
    )
    'SetWindowLongA' = @(
        'intptr_t __stdcall {FN}(intptr_t Hwnd, intptr_t nIndex, intptr_t dwNewLong) {',
        '    /* knife #305 (420th): the return of GWL_WNDPROC(-4) (old proc) must not use the A',
        '     * variant either - same root cause as GetWindowLongA: under a v6 manifest, the ANSI',
        '     * form of a system-class window returns a WOW64 ANSI thunk (0xFFFFxxxx, not',
        '     * executable in a 32-bit process). Use the W variant to return the real proc address. */',
        '    if (nIndex == -4)',
        '        return ((intptr_t (WINAPI *)(intptr_t, intptr_t, intptr_t))SetWindowLongW)(Hwnd, nIndex, dwNewLong);',
        '    intptr_t r = ((intptr_t (WINAPI *)(intptr_t, intptr_t, intptr_t))SetWindowLongA)(Hwnd, nIndex, dwNewLong);',
        '    if (getenv("C3_GF_TRACE")) {',
        '        fprintf(stderr, "[SWL] hwnd=%p idx=%ld new=%p old=%p\n",',
        '                (void*)Hwnd, (long)nIndex, (void*)dwNewLong, (void*)r);',
        '        fflush(stderr);',
        '    }',
        '    return r;',
        '}'
    )
    'ImageList_Add' = @(
        'intptr_t __stdcall {FN}(intptr_t hImageList, intptr_t hBmpImage, intptr_t hBMMask) {',
        '    /* knife #364: VB StdPicture.Handle is an OLE_HANDLE (uint32, not LONG); a .ctl',
        '     * calls `ImageList_Add himl, Picture.Handle, 0` where the VB Long -> LongPtr',
        '     * widening is sign-extended (bit31=1 -> high 32 bits all F). Windows x64 guarantees',
        '     * HBITMAP lies within the low 4GB (MS docs: "handles are meaningful only in the',
        '     * low 24 bits") - so zero-extend the three handle params at the DI layer, fixing',
        '     * ComCtlsDemo where every ImageList-bound icon (ListView/Toolbar/StatusBar/Menu/',
        '     * TabStrip/TreeView/ImageCombo/CoolBar) failed to display. */',
        '    hBmpImage = (intptr_t)(uintptr_t)(uint32_t)hBmpImage;',
        '    hBMMask   = (intptr_t)(uintptr_t)(uint32_t)hBMMask;',
        '    return ((intptr_t (WINAPI *)(intptr_t, intptr_t, intptr_t))ImageList_Add)(hImageList, hBmpImage, hBMMask);',
        '}'
    )
    'ImageList_AddIcon' = @(
        'intptr_t __stdcall {FN}(intptr_t hImageList, intptr_t hIcon) {',
        '    /* knife #305 (374th): do NOT fold hImageList to 32 bits. HIMAGELIST is not a kernel',
        '       handle (the #364 "handles fit in the low 4GB" holds only for HBITMAP/HICON); it is',
        '       a comctl32 heap pointer - x64 observed values like 0x1F7_00D8A790, and truncating',
        '       makes ImageList_ReplaceIcon always return -1. The #371 "icons all lost in',
        '       Toolbar/ListView/TabStrip after the icon path was added" was exactly this slot:',
        '       the icon itself is fine (the same HICON draws via DrawIconEx); it is the list',
        '       handle that got folded. hIcon is still zero-extended (it is an HICON, #364 rule). */',
        '    hIcon = (intptr_t)(uintptr_t)(uint32_t)hIcon;',
        '    /* SDK: ImageList_AddIcon(himl, hicon) is a macro for ImageList_ReplaceIcon(himl, -1, hicon).',
        '     * The old impl called ImageList_Add(himl, hIcon, 0), which is wrong (ImageList_Add',
        '     * expects an HBITMAP; passing an HICON is undefined behavior). */',
        '    return ((intptr_t (WINAPI *)(intptr_t, int, HICON))ImageList_ReplaceIcon)(hImageList, -1, (HICON)hIcon);',
        '}'
    )
    'ImageList_AddMasked' = @(
        'intptr_t __stdcall {FN}(intptr_t hImageList, intptr_t hBmpImage, intptr_t crMask) {',
        '    hBmpImage = (intptr_t)(uintptr_t)(uint32_t)hBmpImage;',
        '    return ((intptr_t (WINAPI *)(intptr_t, intptr_t, intptr_t))ImageList_AddMasked)(hImageList, hBmpImage, crMask);',
        '}'
    )
    'ImageList_ReplaceIcon' = @(
        'intptr_t __stdcall {FN}(intptr_t hImageList, intptr_t ImgIndex, intptr_t hIcon) {',
        '    hIcon = (intptr_t)(uintptr_t)(uint32_t)hIcon;',
        '    /* old impl called ImageList_Replace (wants two HBITMAPs) instead of',
        '     * ImageList_ReplaceIcon (wants an HICON). knife #374: hImageList is NOT folded to',
        '     * 32 bits (HIMAGELIST is a comctl32 heap pointer, see AddIcon above). */',
        '    return ((intptr_t (WINAPI *)(intptr_t, int, HICON))ImageList_ReplaceIcon)(hImageList, (int)ImgIndex, (HICON)hIcon);',
        '}'
    )
}

foreach ($s in $order) {
    if ($seen.ContainsKey($s)) { continue }
    $seen[$s] = 1
    $api = $s.Substring(7)
    if ($api -like 'ord_*') { $skipped.Add($s + '  (ordinal import)'); continue }
    if ($hand.ContainsKey($s)) { $skipped.Add($s + '  (hand-written in vb6_di_stubs.c)'); continue }

    $famName = $libToFamily[$protos[$s].lib]
    if (-not $famName) { $famName = 'unknown' }
    # gdiplus 桩落到 gdiplus_<sub> 桶; usedLibs 仍按家族级收集
    $bodyKey = $famName
    if ($famName -eq 'gdiplus') { $bodyKey = 'gdiplus_' + (Get-GdiplusSub $api) }
    if (-not $counts.ContainsKey($bodyKey)) { $counts[$bodyKey] = 0 }

    $ret = $protos[$s].ret
    $paramList = Split-Params $protos[$s].params
    $declParts = @()
    $typeParts = @()
    $nameParts = @()
    $n = 0
    $udtBad = $false
    foreach ($p in $paramList) {
        $pt = $p.Trim()
        $n++
        $mm = [regex]::Match($pt, '([A-Za-z_][A-Za-z0-9_]*)\s*$')
        if ($mm.Success -and $mm.Index -gt 0) {
            $pname = $mm.Groups[1].Value
            $ptype = $pt.Substring(0, $mm.Index).Trim()
        } else {
            $pname = 'p' + $n
            $ptype = $pt
        }
        if ($ptype -eq '') { $ptype = 'intptr_t' }
        # 2026-12-07: the caller-side ByVal Long is now int32_t (twinBASIC / VBA7 semantics),
        # but a stub is ONE definition shared by the whole corpus: the same API may be declared
        # as LongPtr in another project. Narrowing the stub to int32_t would truncate that
        # caller's 64-bit argument, and the linker never checks types - it would only crash at
        # run time. So the stub takes the POINTER-WIDTH slot: by-value int32_t -> intptr_t.
        #   x86: intptr_t == int32_t, decoration and stack width unchanged;
        #   x64: 32-bit args are right-justified, so a narrow value in a wide slot is harmless
        #        (the callee reads the low 32 bits).
        # Only by-value int32_t: pointer params (int32_t*) and ByVal Boolean (int16_t) are not
        # touched.
        if ($ptype -eq 'int32_t') { $ptype = 'intptr_t' }
        # VB6 `As Boolean` (16 位) 在 C3 的原型里是 int16_t, 而 GDI+/Win32 的 BOOL 是 32 位:
        # x86 stdcall 下按 16 位传会把后面的参数整体挪 2 字节 (GdipSetImageAttributesColorMatrix
        # 实测: GDI+ 读到野的 MatrixColor 指针 -> InvalidParameter -> 色矩阵静默不生效)。
        # 只在 gdiplus 家族加宽, 其余家族保持 1:1。
        if ($famName -eq 'gdiplus' -and $ptype -eq 'int16_t') { $ptype = 'int32_t' }
        # VB UDTs / project interfaces / VARIANT (vb6_type_*, vb6_ivref_*, vb6_ComIface_*,
        # vb6_VARIANT*) are project-generated types the RTL cannot see. Every Declare passes
        # them by pointer, so void* is ABI-identical. A by-value vb6_* type is not representable
        # here -> skip the stub (badUdt) rather than emit an undeclared type (which cascades into
        # C2143/C2081/C2370 for the whole TU and breaks the SHARED rtl for every project).
        if ($ptype -match 'vb6_[A-Za-z0-9_]*\s*\*') {
            $ptype = [regex]::Replace($ptype, 'vb6_[A-Za-z0-9_]*\s*\*', 'void*')
        } elseif ($ptype -match 'vb6_[A-Za-z0-9_]*') {
            $udtBad = $true
        }
        $declParts += ($ptype + ' ' + $pname)
        $typeParts += $ptype
        $nameParts += $pname
    }
    if ($udtBad) { $badUdt.Add($s + '  (by-value VB UDT parameter)'); continue }
    $decl = ($declParts -join ', ')
    $types = ($typeParts -join ', ')
    if ($types -eq '') { $types = 'void' }
    $args = ($nameParts -join ', ')

    # gdiplus: no C header in the SDK, so resolve the flat API lazily by name.
    $dyn = ($api -match '^(Gdip|Gdiplus)')
    if ($dyn) { $usedLibs[$famName]['__dynamic__'] = 1 }
    if ($protos[$s].lib -ne '') { $usedLibs[$famName][$protos[$s].lib] = 1 }

    # DllGetVersion (comctl32) is NOT declared by the SDK for C, so resolve it by name
    # through vb6_di_dllproc. Using a bare cast on an undeclared identifier is a C2065,
    # and the FATAL-HANDOFF note records that losing the prototyped loader truncated the
    # function pointer on x64 -> 0xC0000005. Route it through the loader instead.
    # Same route for every API in $noDeclApi, and for the WIC proxies (see the table above).
    $runtimeName = ''
    $byName = $noDeclApi -contains $api
    if ($protos[$s].lib -eq 'windowscodecs' -and $api -match '_Proxy$') { $byName = $true }
    if ($byName) {
        $runtimeName = $api
        $usedLibs[$famName]['__dllproc__'] = 1
    }

    $out = $bodies[$bodyKey]
    if ($specialBodies.ContainsKey($api)) {
        $out.Add('/* ' + $api + ' */')
        foreach ($ln in $specialBodies[$api]) { $out.Add($ln.Replace('{FN}', $s)) }
        $out.Add('')
        $counts[$bodyKey]++
        continue
    }
    $out.Add('/* ' + ($s -replace '^vb6_di_', '') + ' */')
    # commctrl macro aliases cannot be cast-to-function-pointer; route them through the real
    # underlying function with any literal args the macro injects.
    $targetFn = $api
    $callTypes = $types
    $callArgs = $args
    if ($macroMap.ContainsKey($api)) {
        $targetFn = $macroMap[$api].fn
        if ($macroMap[$api].extra.Count -gt 0) {
            $callTypes = $(if ($types -eq '' -or $types -eq 'void') { 'int' } else { $types + ', int' })
            $callArgs = $(if ($args -eq '') { '0' } else { $args + ', ' + ($macroMap[$api].extra -join ', ') })
        }
    }
    if ($dyn) {
        if ($ret -eq 'void') {
            $out.Add('void __stdcall ' + $s + '(' + $decl + ') {')
            $out.Add('    void (WINAPI *fn)(' + $types + ') = (void (WINAPI *)(' + $types + '))vb6_di_gdiplus_proc("' + $api + '");')
            $out.Add('    if (fn != NULL) { fn(' + $args + '); }')
            $out.Add('}')
        } else {
            $out.Add($ret + ' __stdcall ' + $s + '(' + $decl + ') {')
            $out.Add('    ' + $ret + ' (WINAPI *fn)(' + $types + ') = (' + $ret + ' (WINAPI *)(' + $types + '))vb6_di_gdiplus_proc("' + $api + '");')
            $out.Add('    if (fn == NULL) { return (' + $ret + ')2; /* GpStatus InvalidParameter */ }')
            $out.Add('    return fn(' + $args + ');')
            $out.Add('}')
        }
    } elseif ($runtimeName -ne '') {
        $dllLib = $protos[$s].lib
        if ($dllLib -eq '') { $dllLib = 'comctl32' }
        $dllLib = $dllLib + '.dll'
        if ($ret -eq 'void') {
            $out.Add('void __stdcall ' + $s + '(' + $decl + ') {')
            $out.Add('    void (WINAPI *fn)(' + $types + ') = (void (WINAPI *)(' + $types + '))vb6_di_dllproc("' + $dllLib + '", "' + $runtimeName + '");')
            $out.Add('    if (fn != NULL) { fn(' + $args + '); }')
            $out.Add('}')
        } else {
            $out.Add($ret + ' __stdcall ' + $s + '(' + $decl + ') {')
            $out.Add('    ' + $ret + ' (WINAPI *fn)(' + $types + ') = (' + $ret + ' (WINAPI *)(' + $types + '))vb6_di_dllproc("' + $dllLib + '", "' + $runtimeName + '");')
            $out.Add('    if (fn == NULL) { return (' + $ret + ')2; /* GpStatus InvalidParameter */ }')
            $out.Add('    return fn(' + $args + ');')
            $out.Add('}')
        }
    } elseif ($ret -eq 'void') {
        $out.Add('void __stdcall ' + $s + '(' + $decl + ') {')
        $out.Add('    ((' + 'void (WINAPI *)(' + $callTypes + '))' + $targetFn + ')(' + $callArgs + ');')
        $out.Add('}')
    } else {
        $out.Add($ret + ' __stdcall ' + $s + '(' + $decl + ') {')
        $out.Add('    return ((' + $ret + ' (WINAPI *)(' + $callTypes + '))' + $targetFn + ')(' + $callArgs + ');')
        $out.Add('}')
    }
    $out.Add('')
    $counts[$bodyKey]++
}

# ---------- 5. write one file per family ----------
function New-Banner([string]$family, [string[]]$libs, [bool]$needDynamic, [int]$stubs, [bool]$needDllProc = $false, [string[]]$extraIncludes = @()) {
    $b = @()
    $b += ('// vb6_di_' + $family + '_stubs.c - generated by scripts/gen_di_stubs.ps1')
    $b += '//'
    $b += '// Win32 forwarding stubs for VB6 `Declare ... Lib "x"` (Fix 076 scheme: C3 emits'
    $b += '// `extern <ret> __stdcall vb6_di_<alias>(...)` and the RTL implements it).'
    $b += '//'
    $b += ('// Family: ' + $family + '   (libs: ' + ($libs -join ', ') + ')   stubs: ' + $stubs)
    $b += '//'
    $b += '// Each stub reproduces C3''s own generated prototype''s **slot widths** and forwards'
    $b += '// 1:1 to the real API through a function-pointer cast. ByVal Long is int32_t at the'
    $b += '// caller (twinBASIC / VBA7 semantics) while ByRef Long stays int32_t*; a by-value'
    $b += '// integer slot is taken as intptr_t here so that ONE definition serves both the Long'
    $b += '// and the LongPtr spellings of the same API (x86: same width; x64: narrow values are'
    $b += '// right-justified, so the callee only reads the low 32 bits). ByVal Single stays float.'
    $b += '// cast. The cast keeps the compiler from complaining about unrelated API parameter'
    $b += '// types while preserving the register/memory passing class of every argument.'
    $b += '//'
    $b += '// generated from: a C3 compile session (pass -SessionDir to regenerate)'
    $b += ('// date: ' + (Get-Date -Format 'yyyy-MM-dd HH:mm'))
    $b += '//'
    $b += '// Hand-maintained special cases stay in vb6_di_stubs.c (ordinals, msvbvm60 runtime,'
    $b += '// dynamically loaded DLLs). Re-run the generator after a build exposes new symbols.'
    $b += ''
    $b += '/* VB6 code uses the classic winsock names (gethostbyname, inet_addr, ...) */'
    $b += '#define _WINSOCK_DEPRECATED_NO_WARNINGS'
    $b += '/* winsock2.h must come before windows.h */'
    $b += '#include <winsock2.h>'
    $b += '#include <windows.h>'
    # dwmapi family: windows.h does not declare Dwm*WindowAttribute (e.g. czUI)
    $b += '#include <dwmapi.h>'
    # Rtl*Memory are function-like macros in winnt.h; C3's cast-call stops macro
    # expansion, so drop the macros and declare the real kernel32 exports instead.
    $b += '#undef RtlMoveMemory'
    $b += '#undef RtlCopyMemory'
    $b += '#undef RtlFillMemory'
    $b += '#undef RtlZeroMemory'
    $b += 'void WINAPI RtlMoveMemory(void*, const void*, size_t);'
    $b += 'void WINAPI RtlCopyMemory(void*, const void*, size_t);'
    $b += 'void WINAPI RtlFillMemory(void*, size_t, unsigned char);'
    $b += 'void WINAPI RtlZeroMemory(void*, size_t);'
    $b += '#include <stdint.h>'
    $b += '#include <shlwapi.h>'
    $b += '#include <shlobj.h>'
    $b += '#include <mmsystem.h>'
    $b += '#include <dbghelp.h>'
    $b += '#include <iphlpapi.h>'
    $b += '#include <bcrypt.h>'
    $b += '#include <ncrypt.h>'
    $b += '#include <ole2.h>'
    $b += '#include <oleauto.h>'
    $b += '#include <olectl.h>'
    # unknown family also pulls msvfw32 (vfw.h: MCIWndRegisterClass) and oledlg
    # (oledlg.h: OleUIPasteSpecialW); neither is declared by windows.h's prelude.
    $b += '#include <vfw.h>'
    $b += '#include <oledlg.h>'
    # headers this family needs beyond the common prelude (see $familyIncludes)
    foreach ($h in $extraIncludes) { $b += ('#include <' + $h + '>') }
    # explicit-A prototypes no header gives under /DUNICODE (see $familyForwardDecls)
    if ($familyForwardDecls.ContainsKey($family)) {
        foreach ($d in $familyForwardDecls[$family]) { $b += $d }
    }
    $b += '/* NOTE: gdiplus.h is C++-only (class Gdiplus...). The GDI+ flat API is'
    $b += ' * resolved with GetProcAddress instead - see below. */'
    $b += ''
    $b += '/* Import libs for the DLLs below. Adding one that is not needed is harmless:'
    $b += ' * a static import lib is only pulled when a symbol from it is referenced. */'
    foreach ($l in $libs) { $b += ('#pragma comment(lib, "' + $l + '.lib")') }
    # Fix 111b: ChooseColorA (Charts 2020 ppProgressCircular) needs comdlg32.lib;
    # without it any project not otherwise referencing comdlg32 gets LNK2019 __imp_ChooseColorA.
    $b += '#pragma comment(lib, "comdlg32.lib")'
    $b += ''
    if ($needDynamic) {
        $b += '/* GDI+ flat API lives in gdiplus.dll but its header is C++-only, so the'
        $b += ' * symbols below are resolved by name at first use. */'
        $b += 'static void* vb6_di_gdiplus_proc(const char* name) {'
        $b += '    static HMODULE mod = NULL;'
        $b += '    if (mod == NULL) { mod = LoadLibraryA("gdiplus.dll"); }'
        $b += '    return (mod != NULL) ? (void*)GetProcAddress(mod, name) : NULL;'
        $b += '}'
        $b += ''
    }
    if ($needDllProc) {
        # comctl32's DllGetVersion is NOT declared by the SDK headers for C (it is a
        # "reserved" API resolved via GetProcAddress). The FATAL-HANDOFF merge note in
        # vb6_di_user32_stubs.c records that without a proper prototype the function
        # pointer is truncated to 32 bits on x64 and fn(pdvi) jumps to garbage -> a real
        # 0xC0000005 in the byref-UDT-out path. Resolve it by name through this loader and
        # keep it file-local so regeneration can never silently drop it again.
        # The $noDeclApi stubs and the WIC proxies take the same route through this loader.
        $b += '/* DllGetVersion is not declared by the SDK headers for C, so resolve it by'
        $b += ' * name at first use. Must stay file-local + prototyped (see FATAL-HANDOFF). */'
        $b += 'static void* vb6_di_dllproc(const char* dll, const char* name) {'
        $b += '    static HMODULE mod = NULL;'
        $b += '    static const char* dllname = NULL;'
        $b += '    if (mod != NULL && dllname != NULL && strcmp(dll, dllname) != 0) { mod = NULL; }'
        $b += '    if (mod == NULL) { mod = LoadLibraryA(dll); dllname = dll; }'
        $b += '    if (mod == NULL) { return NULL; }'
        $b += '    return (void*)GetProcAddress(mod, name);'
        $b += '}'
        $b += ''
    }
    return $b
}

# gdiplus 子文件 banner: 只需 windows.h/stdint.h (桩参数全是 C3 生成类型, 不需要 GDI+ 头),
# 每份自带 static vb6_di_gdiplus_proc (RTL 硬约束: 文件级 static 跨编译单元不可见)
function New-GdiplusBanner([string]$sub, [int]$stubs) {
    $b = @()
    $b += ('// vb6_di_gdiplus_' + $sub + '_stubs.c - generated by scripts/gen_di_stubs.ps1')
    $b += '//'
    $b += '// Win32 forwarding stubs for VB6 `Declare ... Lib "gdiplus"` (Fix 076 scheme).'
    $b += '//'
    $b += ('// Family: gdiplus/' + $sub + '   (routed by object domain, see Get-GdiplusSub)   stubs: ' + $stubs)
    $b += '//'
    $b += '// Each stub reproduces C3''s own generated prototype verbatim and forwards 1:1 to'
    $b += '// the real flat API through a function-pointer cast (gdiplus.h is C++-only, so the'
    $b += '// flat API is resolved by name at first use via the loader below).'
    $b += ('//')
    $b += ('// date: ' + (Get-Date -Format 'yyyy-MM-dd HH:mm'))
    $b += ''
    $b += '#include <windows.h>'
    $b += '#include <stdint.h>'
    $b += '#pragma comment(lib, "gdiplus.lib")'
    $b += ''
    $b += 'static void* vb6_di_gdiplus_proc(const char* name) {'
    $b += '    static HMODULE mod = NULL;'
    $b += '    if (mod == NULL) { mod = LoadLibraryA("gdiplus.dll"); }'
    $b += '    return (mod != NULL) ? (void*)GetProcAddress(mod, name) : NULL;'
    $b += '}'
    $b += ''
    return $b
}

# ---------- 2c. carry-over helpers (2026-09-20): regeneration is add-only ----------
# Wipe-on-regen bit us once: the 2026-09-19 czUI re-run replaced the accumulated
# 213-stub set with czUI's own subset, and the vbman DLL then failed on CI with ~90
# LNK2019 (its Declare stubs were gone with the uncommitted 09-18 state). A stub is a
# pure forwarder: an extra one is a few hundred bytes of dead code, a missing one is a
# link failure in any project that declares it. So family files are now merged:
# stubs present in the old file but not produced by the current session are carried
# over verbatim, appended after the fresh ones.
function Get-ExistingStubBlocks([string]$path) {
    $blocks = @{}
    if (-not (Test-Path $path)) { return $blocks }
    $lines = [System.IO.File]::ReadAllLines($path)
    $i = 0
    while ($i -lt $lines.Count) {
        # Locate the block by its DEFINITION line, not by the comment above it.
        # 2026-10-06: matching `^/\* <name> \*/$` only saw generator-emitted stubs (the
        # generator writes a lone `/* Api */` line, while hand-added restorations carry a
        # richer comment such as `/* ChooseFontA - Task #44 SSTabEx cDlg.cls:33 */`).
        # Those hand-added stubs were therefore invisible to the carry-over below and got
        # rewritten away on the next run - exactly the silent-drop this section exists to
        # prevent. Keying on `__stdcall vb6_di_X(` covers both shapes.
        if ($lines[$i] -match '^\s*[A-Za-z_][A-Za-z0-9_]*\s+__stdcall\s+(vb6_di_[A-Za-z0-9_]+)\s*\(') {
            $nm = $Matches[1]
            $end = $i
            while ($end -lt $lines.Count -and $lines[$end] -ne '}') { $end++ }
            if ($end -lt $lines.Count) {
                # Pull in the contiguous comment block directly above (ASCII only), so a
                # carried-over stub keeps its rationale. Stops at a blank line or at any
                # line that is not part of a comment.
                $start = $i
                while ($start -gt 0) {
                    $prev = $lines[$start - 1].Trim()
                    if ($prev -eq '') { break }
                    if ($prev -match '^\*' -or $prev -match '^//' -or $prev -match '^/\*' -or $prev -match '\*/$') {
                        $start--
                    } else { break }
                }
                $blocks[$nm] = $lines[$start..$end]
                $i = $end + 1
                continue
            }
        }
        $i++
    }
    return $blocks
}

function Get-StubNamesFromLines([string[]]$lines) {
    $names = @{}
    foreach ($ln in $lines) {
        if ($ln -match '__stdcall vb6_di_([A-Za-z0-9_]+)\(') { $names[$Matches[1]] = $true }
    }
    return $names
}

# names produced by the current session across ALL families (+ hand file): a carried
# stub must not duplicate any of them (two definitions of one symbol = LNK2005)
$freshAll = @{}
foreach ($k in $bodies.Keys) {
    $freshNames = Get-StubNamesFromLines $bodies[$k]
    # FIX: Get-StubNamesFromLines keys are BARE names (BeginPaint); oldBlocks keys are
    # PREFIXED (vb6_di_BeginPaint). The carry-over check below compares $nm (prefixed)
    # against $freshAll, so without the prefix it never matched -> every old block got
    # carried over -> duplicate definitions. Key both sides with the vb6_di_ prefix.
    foreach ($nm in $freshNames.Keys) { $freshAll['vb6_di_' + $nm] = $true }
}
foreach ($nm in $hand.Keys) { $freshAll[$nm] = $true }

if (-not (Test-Path $OutDir)) { New-Item -ItemType Directory -Path $OutDir | Out-Null }

$written = New-Object System.Collections.Generic.List[string]
foreach ($fam in $families) {
    $name = $fam.name
    if ($bodies[$name].Count -eq 0) {
        # gdiplus 主体不再直接输出, 走下面的子族分支
        if ($name -ne 'gdiplus') { continue }
    }
    if ($name -eq 'gdiplus') {
        $gdir = Join-Path $OutDir 'gdiplus'
        if (-not (Test-Path $gdir)) { New-Item -ItemType Directory -Path $gdir | Out-Null }
        foreach ($sub in $gdiplusSubs) {
            $key = 'gdiplus_' + $sub
            if ($bodies[$key].Count -eq 0) { continue }
            $path = Join-Path $gdir ('vb6_di_' + $key + '_stubs.c')
            $carried = @()
            $oldBlocks = Get-ExistingStubBlocks $path
            foreach ($nm in ($oldBlocks.Keys | Sort-Object)) {
                if (-not $freshAll.ContainsKey($nm)) { $carried += $oldBlocks[$nm] }
            }
            if ($carried.Count -gt 0) {
                Write-Output ('  ' + $key.PadRight(14) + '    carried over ' + $carried.Count + ' stub(s) from previous file')
            }
            $content = ((New-GdiplusBanner $sub ($counts[$key] + $carried.Count)) + $bodies[$key] + $carried) -join "`r`n"
            [System.IO.File]::WriteAllText($path, $content, (New-Object System.Text.UTF8Encoding($false)))
            $written.Add($path)
            Write-Output ('  ' + $key.PadRight(14) + ' -> gdiplus\' + (Split-Path $path -Leaf) +
                          '   stubs ' + $counts[$key])
        }
        continue
    }
    $libs = @()
    # czUI fix: 始终包含全族 lib (会话没引用的 lib 里的 API 也可能被 stub 直接调用,
    # 如 dwmapi 的 DwmSetWindowAttribute — 按需裁剪会漏 lib 导致 LNK2019)
    foreach ($l in $fam.libs) { $libs += $l }
    $needDynamic = $usedLibs[$name].ContainsKey('__dynamic__')
    $needDllProc = $usedLibs[$name].ContainsKey('__dllproc__')
    $path = Join-Path $OutDir ('vb6_di_' + $name + '_stubs.c')
    $carried = @()
    $oldBlocks = Get-ExistingStubBlocks $path
    foreach ($nm in ($oldBlocks.Keys | Sort-Object)) {
        if (-not $freshAll.ContainsKey($nm)) { $carried += $oldBlocks[$nm] }
    }
    if ($carried.Count -gt 0) {
        Write-Output ('  ' + $name.PadRight(9) + '    carried over ' + $carried.Count + ' stub(s) from previous file')
    }
    # A carried-over stub can reference the file-local vb6_di_dllproc helper (DllGetVersion)
    # even when the current session does not declare it. Emitting the helper is mandatory
    # then, otherwise the file compiles but links with LNK2019 on _vb6_di_dllproc.
    if (-not $needDllProc) {
        foreach ($blk in $carried) {
            if ($blk -match 'vb6_di_dllproc\(') { $needDllProc = $true; break }
        }
    }
    $extraInc = @()
    if ($familyIncludes.ContainsKey($name)) { $extraInc = $familyIncludes[$name] }
    $content = ((New-Banner $name $libs $needDynamic ($counts[$name] + $carried.Count) $needDllProc $extraInc) + $bodies[$name] + $carried) -join "`r`n"
    [System.IO.File]::WriteAllText($path, $content, (New-Object System.Text.UTF8Encoding($false)))
    $written.Add($path)
    Write-Output ('  ' + $name.PadRight(9) + ' -> ' + (Split-Path $path -Leaf) +
                  '   stubs ' + $counts[$name] + '   libs ' + ($libs -join ','))
}

if ($bodies['unknown'].Count -gt 0) {
    $path = Join-Path $OutDir 'vb6_di_unknown_stubs.c'
    $carried = @()
    $oldBlocks = Get-ExistingStubBlocks $path
    foreach ($nm in ($oldBlocks.Keys | Sort-Object)) {
        if (-not $freshAll.ContainsKey($nm)) { $carried += $oldBlocks[$nm] }
    }
    # FIX: unknown 家族承载"无 vb6_di_lib 标记的杂项符号"以及被生成器归到 unmapped
    # Lib 的符号 (winspool.drv / msvfw32 / oledlg / imm32 / msimg32 / version)。
    # 之前 New-Banner 收的是空 lib 表, 导致 Imm*/TransparentBlt/VerQueryValueW 的
    # import lib 被整段丢掉 -> 这些桩反过来 LNK2019。这里显式带上它们需要的 lib。
    # The unknown family resolves some of its APIs by name (WIC proxies), so it needs the
    # loader whenever a fresh or carried-over stub calls it - same rule as the family loop.
    $needDllProc = $usedLibs['unknown'].ContainsKey('__dllproc__')
    if (-not $needDllProc) {
        foreach ($blk in $carried) {
            if ($blk -match 'vb6_di_dllproc\(') { $needDllProc = $true; break }
        }
    }
    $content = ((New-Banner 'unknown' $unknownLibs $false ($counts['unknown'] + $carried.Count) $needDllProc $familyIncludes['unknown']) + $bodies['unknown'] + $carried) -join "`r`n"
    [System.IO.File]::WriteAllText($path, $content, (New-Object System.Text.UTF8Encoding($false)))
    $written.Add($path)
    Write-Output ('  unknown   -> vb6_di_unknown_stubs.c   stubs ' + $counts['unknown'] + '   !!! no vb6_di_lib marker')
}

# ---------- 6. (retired 2026-09-20) stale-file removal ----------
# This section used to delete any vb6_di_*_stubs.c not produced by the current run.
# Together with whole-file rewrites that made every re-run able to silently shrink the
# stub set (see carry-over note above). Removal is retired: a family file left over
# from an earlier run keeps its stubs and merges on the next run that produces it.
# If a file truly needs to go away, delete it by hand with git rm.

Write-Output ("files written: " + $written.Count)
Write-Output ''
Write-Output '=== skipped (hand-written or ordinal) ==='
$skipped | ForEach-Object { Write-Output ('  ' + $_) }
Write-Output ''
Write-Output '=== vb6_di_* prototype without a vb6_di_lib marker ==='
$noLib | ForEach-Object { Write-Output ('  ' + $_) }
Write-Output ''
Write-Output '=== skipped: by-value VB UDT parameter ==='
$badUdt | ForEach-Object { Write-Output ('  ' + $_) }
