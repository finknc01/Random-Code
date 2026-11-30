@echo off
setlocal
echo RackScan - Complete Excel Installer
echo ----------------------------------
echo Creates a NEW .xlsm file; does not save or overwrite your original.
echo Requires Windows desktop Excel and permission to automate the VBA project.
echo.
powershell.exe -NoProfile -STA -File "%~dp0Install-RackScan.ps1" %*
echo.
if errorlevel 1 (
  echo Installation failed. Read the error above.
) else (
  echo Installer finished. Open the new workbook and compile the VBA project.
)
pause
