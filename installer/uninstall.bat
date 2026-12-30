@echo off
chcp 65001 >nul
setlocal
set "DST=%APPDATA%\Microsoft\AddIns\PowerPoint-Add-in.ppam"
set "KEY=HKCU\Software\Microsoft\Office\16.0\PowerPoint\AddIns\PowerPoint-Add-in"
tasklist /fi "imagename eq POWERPNT.EXE" 2>nul | find /i "POWERPNT.EXE" >nul
if not errorlevel 1 (
  echo PowerPoint 正在執行，請先存檔並關閉，再重新執行移除。
  pause
  exit /b 1
)
reg delete "%KEY%" /f >nul 2>nul
if exist "%DST%" del /f /q "%DST%"
if exist "%DST%" (
  echo 檔案刪除失敗：%DST%
  pause
  exit /b 1
)
echo 已移除。
pause
