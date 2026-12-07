@echo off
setlocal enableextensions
title QCAA Word Count Tool installer
set "SRC=%~dp0QCAA Word Count Tool.dotm"
set "STARTUP=%APPDATA%\Microsoft\Word\STARTUP"
set "DEST=%STARTUP%\QCAA Word Count Tool.dotm"

if /i "%~1"=="uninstall" goto uninstall
if /i "%~1"=="rollback" goto rollback

:install
if not exist "%SRC%" goto nodotm
tasklist /fi "imagename eq winword.exe" 2>nul | find /i "winword.exe" >nul
if not errorlevel 1 (
    echo Word is running.
    echo Close Word completely ^(including any hidden window^), then run this file again.
    pause
    exit /b 1
)
if not exist "%STARTUP%" mkdir "%STARTUP%"
if exist "%DEST%" copy /y "%DEST%" "%DEST%.bak" >nul 2>&1
copy /y "%SRC%" "%DEST%" >nul
if errorlevel 1 (
    echo Could not copy the template to:
    echo   %DEST%
    echo Close Word and try again.
    pause
    exit /b 1
)
powershell -NoProfile -Command "try { Unblock-File -LiteralPath $env:DEST -ErrorAction Stop } catch { try { Remove-Item -LiteralPath ($env:DEST + ':Zone.Identifier') -ErrorAction Stop } catch {} }" >nul 2>&1
echo Installed to:
echo   %DEST%
echo.
echo The previous version, if any, was kept as:
echo   %DEST%.bak
echo Run "%~nx0" rollback to restore it.
echo.
echo Start Word. A "QCAA" tab will appear on the ribbon.
pause
exit /b 0

:rollback
if not exist "%DEST%.bak" (
    echo There is no previous version to restore.
    pause
    exit /b 1
)
tasklist /fi "imagename eq winword.exe" 2>nul | find /i "winword.exe" >nul
if not errorlevel 1 (
    echo Word is running. Close Word completely, then run this file again.
    pause
    exit /b 1
)
copy /y "%DEST%.bak" "%DEST%" >nul
if errorlevel 1 (
    echo Could not restore the previous version.
    pause
    exit /b 1
)
echo Restored the previous version to:
echo   %DEST%
echo Start Word to use it.
pause
exit /b 0

:uninstall
if not exist "%DEST%" (
    echo The tool is not installed, so there is nothing to remove.
    pause
    exit /b 0
)
del /f /q "%DEST%" 2>nul
if exist "%DEST%" (
    echo Could not delete the template. Close Word completely, then run:
    echo   "%~nx0" uninstall
    pause
    exit /b 1
)
echo Removed:
echo   %DEST%
pause
exit /b 0

:nodotm
echo Could not find "QCAA Word Count Tool.dotm" in this folder.
echo Keep this .bat and the .dotm together in the same folder.
pause
exit /b 1
