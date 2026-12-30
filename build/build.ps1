# 產生 dist\PowerPoint-Add-in.ppam
# 需要：已安裝 PowerPoint，並開啟「信任存取 VBA 專案物件模型」（只有製作的電腦需要）
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
$out  = Join-Path $root 'dist\PowerPoint-Add-in.ppam'
$tmp  = Join-Path $env:TEMP ('ppam_' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Force $tmp, (Split-Path $out) | Out-Null
if (Get-Process POWERPNT -ErrorAction SilentlyContinue) { throw '請先關閉 PowerPoint 再製作。' }

$app = New-Object -ComObject PowerPoint.Application
$pres = $null
try {
    $pres = $app.Presentations.Add(0)
    foreach ($bas in Get-ChildItem (Join-Path $root 'src\*.bas')) {
        # 原始檔是 UTF-8，VBA 匯入只認系統字碼頁
        $text = [IO.File]::ReadAllText($bas.FullName, [Text.Encoding]::UTF8) -replace "`r?`n", "`r`n"
        $ansi = Join-Path $tmp $bas.Name
        [IO.File]::WriteAllText($ansi, $text, [Text.Encoding]::Default)
        [void]$pres.VBProject.VBComponents.Import($ansi)
    }
    $pres.SaveAs((Join-Path $tmp 'raw.ppam'), 30)   # ppSaveAsOpenXMLAddin
} finally {
    if ($pres) { $pres.Saved = -1; $pres.Close() }
    if ($app.Presentations.Count -eq 0) { $app.Quit() }
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}

# 把功能區定義放進 .ppam
# 注意：不能用 ZipArchive 的 Update 模式直接改，PowerPoint 會拒絕載入，要照原順序重建
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
function Add-Entry($zip, [string]$name, [byte[]]$bytes) {
    $level = if ($bytes.Length) { 'Optimal' } else { 'NoCompression' }
    $s = $zip.CreateEntry($name, [IO.Compression.CompressionLevel]$level).Open()
    if ($bytes.Length) { $s.Write($bytes, 0, $bytes.Length) }
    $s.Close()
}
$utf8 = New-Object Text.UTF8Encoding $false
$in   = [IO.Compression.ZipFile]::OpenRead((Join-Path $tmp 'raw.ppam'))
$zip  = [IO.Compression.ZipFile]::Open((Join-Path $tmp 'addin.ppam'), 'Create')
try {
    foreach ($e in $in.Entries) {
        $m = New-Object IO.MemoryStream; $s = $e.Open(); $s.CopyTo($m); $s.Close()
        $bytes = $m.ToArray()
        if ($e.FullName -eq '_rels/.rels') {
            $rel = '<Relationship Id="rIdCustomUI14" Type="http://schemas.microsoft.com/office/2007/relationships/ui/extensibility" Target="customUI/customUI14.xml"/>'
            $bytes = $utf8.GetBytes($utf8.GetString($bytes).Replace('</Relationships>', $rel + '</Relationships>'))
        }
        if ($e.FullName -eq '[Content_Types].xml') {
            $bytes = $utf8.GetBytes($utf8.GetString($bytes).Replace('<Default Extension="xml"', '<Default Extension="png" ContentType="image/png"/><Default Extension="xml"'))
        }
        Add-Entry $zip $e.FullName $bytes
    }
    Add-Entry $zip 'customUI/customUI14.xml' ([IO.File]::ReadAllBytes((Join-Path $root 'src\customUI14.xml')))
    # 圖示：檔名就是 customUI14.xml 裡的 image 名稱
    $imgRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    foreach ($png in Get-ChildItem (Join-Path $root 'src\icons\*.png')) {
        Add-Entry $zip ('customUI/images/' + $png.Name) ([IO.File]::ReadAllBytes($png.FullName))
        $imgRels += '<Relationship Id="' + $png.BaseName + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="images/' + $png.Name + '"/>'
    }
    Add-Entry $zip 'customUI/_rels/customUI14.xml.rels' ($utf8.GetBytes($imgRels + '</Relationships>'))
} finally { $zip.Dispose(); $in.Dispose() }
Copy-Item (Join-Path $tmp 'addin.ppam') $out -Force
Remove-Item $tmp -Recurse -Force
"完成：$out"
