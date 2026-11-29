@echo off
REM ============================================================
REM  Office-AI-Agent 便携版一键卸载脚本
REM ------------------------------------------------------------
REM  取消 VSTO Add-ins 注册，清理便携标志。
REM  Data 目录（用户数据）默认保留，传 --purge 可一并删除。
REM ============================================================

setlocal enabledelayedexpansion
chcp 65001 >nul

set "ROOT=%~dp0"
set "PROGRAM_DIR=%ROOT%Program"
set "PORTABLE_FLAG=%ROOT%portable"
set "PURGE_DATA=0"

if /I "%~1"=="--purge" set "PURGE_DATA=1"

echo ============================================================
echo   Office-AI-Agent Portable Uninstall
echo   Root: %ROOT%
echo ============================================================
echo.

set "VSTO_INSTALLER=%WINDIR%\Microsoft.NET\Framework\v4.0.30319\VSTOInstaller.exe"
set "VSTO_INSTALLER64=%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\VSTOInstaller.exe"

if exist "%VSTO_INSTALLER64%" (
    set "VSTO=%VSTO_INSTALLER64%"
) else (
    set "VSTO=%VSTO_INSTALLER%"
)

REM ---- 卸载 VSTO Add-ins ------------------------------------
if exist "%VSTO%" (
    echo [1/3] Unregistering VSTO Add-ins ...

    if exist "%PROGRAM_DIR%\WordAi.vsto" (
        echo       Removing WordAi.vsto ...
        "%VSTO%" /u "%PROGRAM_DIR%\WordAi.vsto"
    )
    if exist "%PROGRAM_DIR%\PowerPointAi.vsto" (
        echo       Removing PowerPointAi.vsto ...
        "%VSTO%" /u "%PROGRAM_DIR%\PowerPointAi.vsto"
    )
) else (
    echo [1/3] VSTOInstaller not found, skipping VSTO unregister.
)

REM ---- 删除 portable 标志 -----------------------------------
echo [2/3] Removing portable flag ...
if exist "%PORTABLE_FLAG%" del "%PORTABLE_FLAG%"

REM ---- 清理 Data 目录 ---------------------------------------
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
pause
endlocal
