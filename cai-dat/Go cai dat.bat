@echo off
title Go add-in Chuan hoa de
tasklist /fi "imagename eq WINWORD.EXE" 2>nul | find /i "WINWORD.EXE" >nul
if not errorlevel 1 (
  echo Word dang mo. Hay luu bai, dong het Word roi chay lai file nay.
  pause
  exit /b 1
)
set "D=%APPDATA%\Microsoft\Word\STARTUP"
for /f "tokens=2,*" %%a in ('reg query "HKCU\Software\Microsoft\Office\16.0\Word\Options" /v STARTUP-PATH 2^>nul ^| find "STARTUP-PATH"') do call set "D=%%b"
if exist "%D%\ChuanHoaDe.dotm" del "%D%\ChuanHoaDe.dotm"
if exist "%LOCALAPPDATA%\ChuanHoaDe" rmdir /s /q "%LOCALAPPDATA%\ChuanHoaDe"
if exist "%APPDATA%\Microsoft\Windows\Start Menu\Programs\Cap nhat Chuan hoa de.bat" del "%APPDATA%\Microsoft\Windows\Start Menu\Programs\Cap nhat Chuan hoa de.bat"
echo Da go add-in.
pause
