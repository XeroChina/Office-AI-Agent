@echo off
REM ============================================================
REM  Office-AI-Agent 便携版一键注册脚本 (Word / PowerPoint / Excel)
REM ------------------------------------------------------------
REM  用法:
REM    register-office-addin.bat            (交互模式)
REM    register-office-addin.bat --silent   (命令行静默模式，不暂停)
REM
REM  便携目录结构:
REM    Office-AI-Agent/
REM    ├── portable                         (自动创建)
REM    ├── Data/                            (自动创建)
REM    ├── Program/
REM    │   ├── WordAi/WordAi.vsto           (或扁平 Program\WordAi.vsto)
REM    │   ├── PowerPointAi/PowerPointAi.vsto
REM    │   └── ExcelAi/ExcelAi.vsto
REM    ├── register-office-addin.bat
REM    └── unregister-office-addin.bat
REM ============================================================

setlocal enabledelayedexpansion
chcp 65001 >nul

set "ROOT=%~dp0"
set "PROGRAM_DIR=%ROOT%Program"
set "DATA_DIR=%ROOT%Data"
set "PORTABLE_FLAG=%ROOT%portable"
set "SILENT=0"

for %%A in (%*) do (
    if /I "%%~A"=="--silent" set "SILENT=1"
    if /I "%%~A"=="-s" set "SILENT=1"
    if /I "%%~A"=="/s" set "SILENT=1"
)

echo ============================================================
echo   Office-AI-Agent Portable Registration
echo   Root: %ROOT%
echo ============================================================
echo.

REM ---- Step 1. 创建 portable 标志文件 -----------------------
if not exist "%PORTABLE_FLAG%" (
    echo [1/4] Creating portable flag: portable
    type nul > "%PORTABLE_FLAG%"
) else (
    echo [1/4] Portable flag already exists.
)

REM ---- Step 2. 创建 Data 目录 --------------------------------
if not exist "%DATA_DIR%" (
    echo [2/4] Creating Data directory: Data
    mkdir "%DATA_DIR%"
) else (
    echo [2/4] Data directory already exists.
)

REM ---- Step 3. 检查 Program 目录 -----------------------------
if not exist "%PROGRAM_DIR%" (
    echo [ERROR] Program directory not found: %PROGRAM_DIR%
    echo         Please extract the portable package so that .\Program\ exists.
    if "%SILENT%"=="0" pause
    exit /b 1
)

echo [3/4] Program directory found: %PROGRAM_DIR%

REM ---- 检查 VSTO Runtime 是否已安装 --------------------------
set "HAS_VSTO=0"
if exist "%CommonProgramFiles%\Microsoft Shared\VSTO\10.0\VSTOInstaller.exe" set "HAS_VSTO=1"
if exist "%CommonProgramFiles(x86)%\Microsoft Shared\VSTO\10.0\VSTOInstaller.exe" set "HAS_VSTO=1"
if "%HAS_VSTO%"=="0" (
    echo       [WARN] Microsoft Visual Studio Tools for Office Runtime not detected.
    echo              If Office fails to load the add-in, install vstor_redist.exe first.
)

REM ---- Step 4. 写入 HKCU Office & WPS 插件注册表 -------------
echo [4/4] Registering Office & WPS Add-ins (HKCU, vstolocal) ...

set "REG_COUNT=0"

call :RegisterAddin "Word"       "WordAi"       "WordAi Assistant"       "WPS"
call :RegisterAddin "PowerPoint" "PowerPointAi" "PowerPointAi Assistant" "WPP"
call :RegisterAddin "Excel"      "ExcelAi"      "ExcelAi Assistant"      "ET"

echo.
if "%REG_COUNT%"=="0" (
    echo [ERROR] No .vsto files found under %PROGRAM_DIR%
    echo         Expected: Program\WordAi\WordAi.vsto, Program\PowerPointAi\PowerPointAi.vsto, Program\ExcelAi\ExcelAi.vsto
    if "%SILENT%"=="0" pause
    exit /b 1
)

echo ============================================================
echo   Registered %REG_COUNT% add-in(s) successfully!
echo   Restart Word / PowerPoint / Excel (or WPS) to take effect.
echo   To uninstall, run: unregister-office-addin.bat
echo ============================================================
if "%SILENT%"=="0" pause
exit /b 0

:RegisterAddin
set "APP_NAME=%~1"
set "PROJ_NAME=%~2"
set "DESC=%~3"
set "WPS_APP=%~4"
set "VSTO_PATH="

if exist "%PROGRAM_DIR%\%PROJ_NAME%\%PROJ_NAME%.vsto" (
    set "VSTO_PATH=%PROGRAM_DIR%\%PROJ_NAME%\%PROJ_NAME%.vsto"
) else if exist "%PROGRAM_DIR%\%PROJ_NAME%.vsto" (
    set "VSTO_PATH=%PROGRAM_DIR%\%PROJ_NAME%.vsto"
)

if "%VSTO_PATH%"=="" (
    echo       [SKIP] %PROJ_NAME%.vsto not found.
    goto :eof
)

set "MANIFEST_URI=file:///!VSTO_PATH:\=/!|vstolocal"
set "REG_KEY=HKCU\Software\Microsoft\Office\%APP_NAME%\Addins\OfficeSO"
set "WPS_KEY=HKCU\Software\Kingsoft\Office\%WPS_APP%\AddinsWL"

reg add "%REG_KEY%" /v "FriendlyName" /t REG_SZ    /d "%PROJ_NAME%"   /f >nul
reg add "%REG_KEY%" /v "Description"  /t REG_SZ    /d "%DESC%"        /f >nul
reg add "%REG_KEY%" /v "LoadBehavior" /t REG_DWORD /d 3               /f >nul
reg add "%REG_KEY%" /v "Manifest"     /t REG_SZ    /d "!MANIFEST_URI!" /f >nul
if errorlevel 1 (
    echo       [FAIL] Failed to write registry for %PROJ_NAME%.
    goto :eof
)

REM WPS Office whitelist
reg add "%WPS_KEY%" /v "OfficeSO" /t REG_SZ /d "" /f >nul 2>&1

set /a REG_COUNT+=1
echo       [OK] %APP_NAME% -^> !MANIFEST_URI!
goto :eof
