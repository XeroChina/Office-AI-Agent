@echo off
REM ============================================================
REM  Office-AI-Agent 便携版一键卸载脚本
REM ------------------------------------------------------------
REM  用法:
REM    unregister-office-addin.bat                  (保留 Data)
REM    unregister-office-addin.bat --purge          (同时删除 Data)
REM    unregister-office-addin.bat --silent         (命令行静默模式)
REM ============================================================

setlocal enabledelayedexpansion
chcp 65001 >nul

set "ROOT=%~dp0"
set "PORTABLE_FLAG=%ROOT%portable"
set "PURGE_DATA=0"
set "SILENT=0"

for %%A in (%*) do (
    if /I "%%~A"=="--purge"  set "PURGE_DATA=1"
    if /I "%%~A"=="--silent" set "SILENT=1"
    if /I "%%~A"=="-s"       set "SILENT=1"
    if /I "%%~A"=="/s"       set "SILENT=1"
)

echo ============================================================
echo   Office-AI-Agent Portable Uninstall
echo   Root: %ROOT%
echo ============================================================
echo.

REM ---- 1. 删除 Office & WPS 插件注册表项 ----------------------
echo [1/3] Removing Office & WPS Add-in registry entries ...

for %%A in (Word PowerPoint Excel) do (
    reg delete "HKCU\Software\Microsoft\Office\%%A\Addins\OfficeSO" /f >nul 2>&1
    if not errorlevel 1 (
        echo       [OK] Removed %%A Add-in registration.
    ) else (
        echo       [SKIP] %%A Add-in was not registered.
    )
)

for %%W in (WPS WPP ET) do (
    reg delete "HKCU\Software\Kingsoft\Office\%%W\AddinsWL" /v "OfficeSO" /f >nul 2>&1
)

REM ---- 2. 删除 portable 标志 ---------------------------------
echo [2/3] Removing portable flag ...
if exist "%PORTABLE_FLAG%" del "%PORTABLE_FLAG%"

REM ---- 3. 清理 Data 目录 -------------------------------------
if "%PURGE_DATA%"=="1" (
    echo [3/3] Purging Data directory ...
    if exist "%ROOT%Data" (
        rmdir /s /q "%ROOT%Data"
        echo       Data directory removed.
    )
) else (
    echo [3/3] Data directory kept. Use --purge to remove user data too.
)

echo.
echo ============================================================
echo   Uninstall complete.
echo ============================================================
if "%SILENT%"=="0" pause
endlocal
