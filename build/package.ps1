# 把安裝需要的檔案包成 dist\PowerPoint-Add-in.zip（Release 用）
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
$zip  = Join-Path $root 'dist\PowerPoint-Add-in.zip'
$files = @('dist\PowerPoint-Add-in-Setup.exe', 'dist\PowerPoint-Add-in.ppam', 'installer\install.bat', 'installer\uninstall.bat') |
    ForEach-Object { Get-Item (Join-Path $root $_) }
$files += Get-Item (Join-Path $root 'installer\*.txt')
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
if (Test-Path $zip) { Remove-Item $zip }
$z = [IO.Compression.ZipFile]::Open($zip, 'Create')
try { foreach ($f in $files) { [void][IO.Compression.ZipFileExtensions]::CreateEntryFromFile($z, $f.FullName, $f.Name) } }
finally { $z.Dispose() }
"完成：$zip"
