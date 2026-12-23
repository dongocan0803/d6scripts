@echo off
chcp 65001 >nul
title Go bo Menu Chuot Phai - Doi Ten Van Ban Hang Loat

echo ====================================================================
echo   GO BO MENU CHUOT PHAI - DOI TEN FILE & VAN BAN (WIN 7 / 10 / 11)
echo ====================================================================
echo.
set /p "CONFIRM=Ban co chac chan muon xoa toan bo menu chuot phai da cai? (Y/N): "
if /i not "%CONFIRM%"=="Y" (
    echo Da huy thao tac go bo.
    pause
    exit /b 0
)

echo.
echo Dang xoa cac khoa Registry...

:: 1. Xoa menu Doi ten hang loat tren cac dinh dang Excel
reg delete "HKCU\Software\Classes\SystemFileAssociations\.xlsx\shell\BatchRenameExcel" /f >nul 2>&1
reg delete "HKCU\Software\Classes\SystemFileAssociations\.xls\shell\BatchRenameExcel" /f >nul 2>&1
reg delete "HKCU\Software\Classes\SystemFileAssociations\.xlsm\shell\BatchRenameExcel" /f >nul 2>&1
reg delete "HKCU\Software\Classes\Excel.Sheet.12\shell\BatchRenameExcel" /f >nul 2>&1
reg delete "HKCU\Software\Classes\Excel.Sheet.8\shell\BatchRenameExcel" /f >nul 2>&1

:: 2. Xoa menu Hoan tac doi ten (Rollback) - bao gom ca cac khoa cu va moi
reg delete "HKCU\Software\Classes\*\shell\BatchRenameRollback" /f >nul 2>&1
reg delete "HKCU\Software\Classes\SystemFileAssociations\.csv\shell\BatchRenameRollback" /f >nul 2>&1
reg delete "HKCU\Software\Classes\Excel.CSV\shell\BatchRenameRollback" /f >nul 2>&1
reg delete "HKCU\Software\Classes\SystemFileAssociations\.xlsx\shell\BatchRenameRollback" /f >nul 2>&1
reg delete "HKCU\Software\Classes\SystemFileAssociations\.xls\shell\BatchRenameRollback" /f >nul 2>&1
reg delete "HKCU\Software\Classes\SystemFileAssociations\.xlsm\shell\BatchRenameRollback" /f >nul 2>&1
reg delete "HKCU\Software\Classes\Excel.Sheet.12\shell\BatchRenameRollback" /f >nul 2>&1

:: 3. Xoa toan bo cay Submenu Doi ten van ban (SingleDocRename)
reg delete "HKCU\Software\Classes\*\shell\SingleDocRename" /f >nul 2>&1

:: 4. Xoa menu Chuyen bang Word sang Excel
reg delete "HKCU\Software\Classes\SystemFileAssociations\.docx\shell\WordTableToExcel" /f >nul 2>&1
reg delete "HKCU\Software\Classes\SystemFileAssociations\.docm\shell\WordTableToExcel" /f >nul 2>&1

echo.
echo [OK] Da go bo sach se toan bo menu chuot phai khoi Windows!
echo (Luu y: Cac file script trong thu muc nay van duoc giu nguyen neu ban muon cai lai sau).
echo.
pause
exit /b 0