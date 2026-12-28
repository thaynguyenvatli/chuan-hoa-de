@echo off
title Cai add-in Chuan hoa de
if not exist "%~dp0ChuanHoaDe.dotm" (
  echo Khong thay file ChuanHoaDe.dotm. Hay bam chuot phai vao file zip, chon Extract All, roi chay lai trong thu muc vua giai nen.
  pause
  exit /b 1
)
tasklist /fi "imagename eq WINWORD.EXE" 2>nul | find /i "WINWORD.EXE" >nul
if not errorlevel 1 (
  echo Word dang mo. Hay luu bai, dong het Word roi chay lai file nay.
  pause
  exit /b 1
)
set "D=%APPDATA%\Microsoft\Word\STARTUP"
for /f "tokens=2,*" %%a in ('reg query "HKCU\Software\Microsoft\Office\16.0\Word\Options" /v STARTUP-PATH 2^>nul ^| find "STARTUP-PATH"') do call set "D=%%b"
if not exist "%D%" mkdir "%D%"
copy /y "%~dp0ChuanHoaDe.dotm" "%D%\" >nul
if errorlevel 1 (
  echo Khong chep duoc file vao "%D%".
  pause
  exit /b 1
)
set "A=%LOCALAPPDATA%\ChuanHoaDe"
if not exist "%A%" mkdir "%A%"
copy /y "%~dp0CapNhat.ps1" "%A%\" >nul
copy /y "%~dp0CapNhat.bat" "%A%\" >nul
copy /y "%~dp0phien-ban.txt" "%A%\" >nul
copy /y "%~dp0CapNhat.bat" "%APPDATA%\Microsoft\Windows\Start Menu\Programs\Cap nhat Chuan hoa de.bat" >nul
powershell -NoProfile -Command "Unblock-File -LiteralPath (Join-Path $env:D 'ChuanHoaDe.dotm'), (Join-Path $env:A 'CapNhat.ps1'), (Join-Path $env:A 'CapNhat.bat'), (Join-Path $env:APPDATA 'Microsoft\Windows\Start Menu\Programs\Cap nhat Chuan hoa de.bat')"
echo Da cai xong. Mo Word len, tim the "Chuan hoa de" tren thanh cong cu.
pause
