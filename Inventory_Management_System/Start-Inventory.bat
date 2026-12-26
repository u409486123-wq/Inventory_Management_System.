@echo off
setlocal
cd /d "%~dp0"
rem Prefer the platform matching a registered ACE provider.
reg query "HKCR\Microsoft.ACE.OLEDB.16.0\CLSID" /reg:64 >nul 2>&1 && goto run64
reg query "HKCR\Microsoft.ACE.OLEDB.12.0\CLSID" /reg:64 >nul 2>&1 && goto run64
reg query "HKCR\Microsoft.ACE.OLEDB.16.0\CLSID" /reg:32 >nul 2>&1 && goto run32
reg query "HKCR\Microsoft.ACE.OLEDB.12.0\CLSID" /reg:32 >nul 2>&1 && goto run32
echo Microsoft Access ACE provider not detected. Trying 32-bit.
:run32
start "" /wait "%~dp0Run\x86\InventoryManagementSystem.exe"
exit /b %errorlevel%
:run64
start "" /wait "%~dp0Run\x64\InventoryManagementSystem.exe"
exit /b %errorlevel%
