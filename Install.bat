@echo off
chcp 65001 >nul
title Cai dat Menu Chuot Phai - Doi Ten Van Ban Hang Loat

:: Lay duong dan thu muc hien tai chua file .bat (bo dau \ o cuoi)
set "SCRIPT_DIR=%~dp0"
if "%SCRIPT_DIR:~-1%"=="\" set "SCRIPT_DIR=%SCRIPT_DIR:~0,-1%"

echo ====================================================================
echo   CAI DAT MENU CHUOT PHAI - DOI TEN FILE & VAN BAN (WIN 7 / 10 / 11)
echo ====================================================================
echo Thu muc cai dat: "%SCRIPT_DIR%"
echo.

:: 1. Kiem tra cac file bat buoc
set "MISSING=0"
for %%F in (UpdateMenu.ps1 BatchRename.ps1 RollbackRename.ps1 SingleRename.ps1 WordToExcel.ps1 config.psd1) do (
    if not exist "%SCRIPT_DIR%\%%F" (
        echo [LOI] Thieu file thanh phan: %%F
        set "MISSING=1"
    )
)

if "%MISSING%"=="1" (
    echo.
    echo Vui long dat file CaiDat.bat cung thu muc voi bo file script!
    pause
    exit /b 1
)

:: 2. Chay UpdateMenu.ps1 voi quyen Bypass de tu dong sinh va nap Registry
echo Dang khoi tao va nap cau hinh menu vao Windows...
echo.
"%WINDIR%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -ExecutionPolicy Bypass -File "%SCRIPT_DIR%\UpdateMenu.ps1"

if %ERRORLEVEL% NEQ 0 (
    echo.
    echo [CANH BAO] Qua trinh chay tu dong gap tro ngai.
    if exist "%SCRIPT_DIR%\InstallAllMenus_Win7.reg" (
        echo Dang thu nap truc tiep qua trinh quan ly Registry cua Windows...
        regedit.exe /s "%SCRIPT_DIR%\InstallAllMenus_Win7.reg"
        echo [OK] Da nap xong file Registry!
    )
    pause
)

exit /b 0