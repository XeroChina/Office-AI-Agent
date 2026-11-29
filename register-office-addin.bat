@echo off
REM ============================================================
REM  Office-AI-Agent 便携版一键注册脚本
REM ------------------------------------------------------------
REM  用法：把编译后的 Release 产物放入 .\Program\ 目录，
REM  双击本脚本即可完成注册。
REM
REM  便携目录结构：
REM    Office-AI-Agent/
REM    ├── portable                ← 运行时自动创建
REM    ├── Program/                ← 编译产物（WordAi.vsto 等）
REM    ├── Data/                   ← 用户数据（运行时自动创建）
REM    ├── register-office-addin.bat
REM    └── unregister-office-addin.bat
REM ============================================================

setlocal enabledelayedexpansion
chcp 65001 >nul

set "ROOT=%~dp0"
set "PROGRAM_DIR=%ROOT%Program"
set "DATA_DIR=%ROOT%Data"
set "PORTABLE_FLAG=%ROOT%portable"

echo ============================================================
echo   Office-AI-Agent Portable Registration
echo   Root: %ROOT%
echo ============================================================
echo.

REM ---- Step 1. 创建 portable 标志文件 -----------------------
if not exist "%PORTABLE_FLAG%" (
    echo [1/5] Creating portable flag: portable
    type nul > "%PORTABLE_FLAG%"
) else (
    echo [1/5] Portable flag already exists.
)

REM ---- Step 2. 创建 Data 目录 --------------------------------
if not exist "%DATA_DIR%" (
    echo [2/5] Creating Data directory: Data
    mkdir "%DATA_DIR%"
) else (
    echo [2/5] Data directory already exists.
)

REM ---- Step 3. 检查 Program 目录 -----------------------------
if not exist "%PROGRAM_DIR%" (
    echo [ERROR] Program directory not found: %PROGRAM_DIR%
    echo         Please place the compiled Release output into .\Program\
    echo         Expected files:
    echo           - WordAi.vsto         (Word VSTO Add-in manifest)
    echo           - PowerPointAi.vsto   (PowerPoint VSTO Add-in manifest)
    echo           - ExcelAi-AddIn.dna   (ExcelDna Add-in manifest)
    echo           - ExcelAi-AddIn.xll   (ExcelDna Add-in)
    echo           - ShareRibbon.dll     (Shared library)
    pause
    exit /b 1
)

echo [3/5] Program directory found.

REM ---- Step 4. 安装 VSTO Add-ins (Word / PowerPoint) ---------
echo [4/5] Registering VSTO Add-ins ...

set "VSTO_INSTALLER=%WINDIR%\Microsoft.NET\Framework\v4.0.30319\VSTOInstaller.exe"
set "VSTO_INSTALLER64=%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\VSTOInstaller.exe"

if exist "%VSTO_INSTALLER64%" (
    set "VSTO=%VSTO_INSTALLER64%"
) else (
    set "VSTO=%VSTO_INSTALLER%"
)

if not exist "%VSTO%" (
    echo       [WARN] VSTOInstaller not found. Skipping VSTO registration.
    echo              Please install "Microsoft Visual Studio Tools for Office Runtime".
    goto :step5
)

REM WordAi
if exist "%PROGRAM_DIR%\WordAi.vsto" (
    echo       Registering WordAi.vsto ...
    "%VSTO%" /i "%PROGRAM_DIR%\WordAi.vsto"
    if errorlevel 1 (
        echo         [WARN] WordAi registration returned non-zero.
    ) else (
        echo         [OK] WordAi registered.
    )
) else (
    echo       [SKIP] WordAi.vsto not found.
)

REM PowerPointAi
if exist "%PROGRAM_DIR%\PowerPointAi.vsto" (
    echo       Registering PowerPointAi.vsto ...
    "%VSTO%" /i "%PROGRAM_DIR%\PowerPointAi.vsto"
    if errorlevel 1 (
        echo         [WARN] PowerPointAi registration returned non-zero.
    ) else (
        echo         [OK] PowerPointAi registered.
    )
) else (
    echo       [SKIP] PowerPointAi.vsto not found.
)

:step5
REM ---- Step 5. ExcelDna (Excel) ------------------------------
echo [5/5] ExcelAi (ExcelDna) registration ...

if exist "%PROGRAM_DIR%\ExcelAi-AddIn.xll" (
    echo       [INFO] ExcelDna .xll found at:
    echo              %PROGRAM_DIR%\ExcelAi-AddIn.xll
    echo       ExcelDna Add-ins do not need VSTO registration.
    echo       To enable in Excel:
    echo         File -^> Options -^> Add-ins -^> Go... (COM Add-ins)
    echo         -^> Browse -^> select the .xll above
    echo       Or just double-click the .xll to load it in Excel.
) else (
    echo       [SKIP] ExcelAi-AddIn.xll not found.
)

echo.
echo ============================================================
echo   Done! Restart Office applications to load the Add-ins.
echo   To uninstall, run: unregister-office-addin.bat
echo ============================================================
pause
endlocal
