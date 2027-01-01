@echo off
chcp 65001 >nul
setlocal
set "SRC=%~dp0PowerPoint-Add-in.ppam"
set "DST=%APPDATA%\Microsoft\AddIns"
set "KEY=HKCU\Software\Microsoft\Office\16.0\PowerPoint\AddIns\PowerPoint-Add-in"

if not exist "%SRC%" (
  echo 找不到 PowerPoint-Add-in.ppam，請先把 ZIP 完整解壓縮再執行。
  pause
  exit /b 1
)
tasklist /fi "imagename eq POWERPNT.EXE" 2>nul | find /i "POWERPNT.EXE" >nul
if not errorlevel 1 (
  echo PowerPoint 正在執行，請先存檔並關閉，再重新執行安裝。
  pause
  exit /b 1
)
if not exist "%DST%" mkdir "%DST%"
copy /y "%SRC%" "%DST%\PowerPoint-Add-in.ppam" >nul
if errorlevel 1 (
  echo 複製檔案失敗，安裝沒有完成。
  pause
  exit /b 1
)
rem 清除「從網路下載」標記，避免巨集被封鎖
echo.>"%DST%\PowerPoint-Add-in.ppam:Zone.Identifier" 2>nul

reg add "%KEY%" /v Path /t REG_SZ /d "%DST%\PowerPoint-Add-in.ppam" /f >nul
reg add "%KEY%" /v AutoLoad /t REG_DWORD /d 0xffffffff /f >nul
if errorlevel 1 (
  echo 寫入設定失敗，安裝沒有完成。
  pause
  exit /b 1
)
echo 安裝完成。請開啟 PowerPoint，在「常用」分頁最右邊找到「Report Tools」。
pause
