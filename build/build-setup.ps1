# 把 dist\PowerPoint-Add-in.ppam 包成單一安裝檔 dist\PowerPoint-Add-in-Setup.exe
# 使用 Windows 內建的 .NET Framework 編譯器，不必另外安裝工具
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
$ppam = Join-Path $root 'dist\PowerPoint-Add-in.ppam'
$out  = Join-Path $root 'dist\PowerPoint-Add-in-Setup.exe'
$csc  = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
if (-not (Test-Path $ppam)) { throw '請先執行 build.ps1 產生 .ppam。' }
& $csc /nologo /target:winexe /platform:anycpu /codepage:65001 /optimize+ "/out:$out" `
    "/resource:$ppam,PowerPoint-Add-in.ppam" /reference:System.Windows.Forms.dll (Join-Path $root 'installer\Setup.cs')
if ($LASTEXITCODE -ne 0) { throw '編譯失敗。' }
"完成：$out"
