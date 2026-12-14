@echo off
rem jmpbuf build: VCVARSALL env var first, then vswhere, then known fallback.
rem Builds BOTH bitnesses from the same jmpbuf_probe.c:
rem   jmpbuf_probe.exe    (x64)
rem   jmpbuf_probe32.exe  (x86)  -- PhotoDemon smoke runs x86
rem NOTE: keep this file ASCII-only -- cmd.exe reads UTF-8 non-ASCII as ANSI.
setlocal
if not defined VCVARSALL (
    set "VSWHERE=%ProgramFiles(x86)%\Microsoft Visual Studio\Installer\vswhere.exe"
    if not exist "%VSWHERE%" set "VSWHERE=%ProgramFiles%\Microsoft Visual Studio\Installer\vswhere.exe"
    if exist "%VSWHERE%" (
        for /f "usebackq delims=" %%i in (`"%VSWHERE%" -latest -products * -requires Microsoft.VisualStudio.Component.VC.Tools.x86.x64 -property installationPath`) do (
            set "VCVARSALL=%%i\VC\Auxiliary\Build\vcvarsall.bat"
        )
    )
)
if not defined VCVARSALL if exist "D:\Program Files (x86)\Microsoft Visual Studio\2019\Community\VC\Auxiliary\Build\vcvarsall.bat" (
    set "VCVARSALL=D:\Program Files (x86)\Microsoft Visual Studio\2019\Community\VC\Auxiliary\Build\vcvarsall.bat"
)
if not defined VCVARSALL (
    echo [jmpbuf] VCVARSALL not found; set it to your vcvarsall.bat path and retry.
    exit /b 2
)
cd /d "%~dp0"

rem ---- x64 ----
call "%VCVARSALL%" x64 >nul 2>&1
cl /nologo /EHsc /W3 jmpbuf_probe.c /Fo:jmpbuf_probe_x64.obj /link /out:jmpbuf_probe.exe
if errorlevel 1 goto :fail

rem ---- x86 ----
rem The second call resets PATH/INCLUDE/LIB to the x86 toolset (vcvarsall supports it).
call "%VCVARSALL%" x86 >nul 2>&1
cl /nologo /EHsc /W3 jmpbuf_probe.c /Fo:jmpbuf_probe_x86.obj /link /out:jmpbuf_probe32.exe
if errorlevel 1 goto :fail

echo [jmpbuf] built: jmpbuf_probe.exe (x64) + jmpbuf_probe32.exe (x86)
exit /b 0

:fail
echo [jmpbuf] build FAILED
exit /b 1
