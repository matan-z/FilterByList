$ErrorActionPreference = 'Stop'
$root = $PSScriptRoot
$source = Join-Path $root 'src\FilterByList.xlam'
$bin = Join-Path $root 'bin'
New-Item -ItemType Directory -Path $bin -Force | Out-Null
$target = Join-Path $bin 'FilterByList.xlam'
if (-not (Test-Path -LiteralPath $target)) { throw "Base add-in not found: $target" }
function Get-CodeBody([string]$text) {
    $lines = $text -split "`r?`n"; $i = 0
    if ($lines[$i] -match '^VERSION\s') { $i++ }
    if ($lines[$i] -match '^Begin\b') {
        $depth = 0
        do {
            if ($lines[$i] -match '^\s*Begin\b') { $depth++ }
            elseif ($lines[$i] -match '^\s*End\s*$') { $depth-- }
            $i++
        } while ($depth -gt 0 -and $i -lt $lines.Count)
    }
    while ($lines[$i] -match '^Attribute VB_') { $i++ }
    return ($lines[$i..($lines.Count - 1)] -join "`r`n").TrimEnd()
}
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
try {
    $workbook = $excel.Workbooks.Open($target)
    foreach ($name in 'm_FilteringByArray.bas', 'c_FilteringByArray.cls', 'f_FilterTool.frm') {
        $module = $workbook.VBProject.VBComponents.Item([IO.Path]::GetFileNameWithoutExtension($name)).CodeModule
        $body = Get-CodeBody ([IO.File]::ReadAllText((Join-Path $source $name)))
        if ($module.CountOfLines -gt 0) { $module.DeleteLines(1, $module.CountOfLines) }
        $module.AddFromString($body)
    }
    $workbook.Save()
    $workbook.Close($false)
} finally {
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
}
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$zip = [IO.Compression.ZipFile]::Open($target, [IO.Compression.ZipArchiveMode]::Update)
try {
    $entry = $zip.GetEntry('customUI/customUI14.xml')
    if (-not $entry) { throw 'Ribbon definition not found.' }
    $entry.Delete()
    $entry = $zip.CreateEntry('customUI/customUI14.xml')
    $writer = New-Object IO.StreamWriter($entry.Open(), (New-Object Text.UTF8Encoding $false))
    try { $writer.Write([IO.File]::ReadAllText((Join-Path $source 'customUI14.xml'))) }
    finally { $writer.Dispose() }
    $entry = $zip.GetEntry('docProps/core.xml')
    if ($entry) {
        $reader = New-Object IO.StreamReader($entry.Open())
        try { [xml]$core = $reader.ReadToEnd() } finally { $reader.Dispose() }
        $ns = New-Object Xml.XmlNamespaceManager($core.NameTable)
        $ns.AddNamespace('dc', 'http://purl.org/dc/elements/1.1/')
        $title = $core.SelectSingleNode('//dc:title', $ns)
        if (-not $title) {
            $title = $core.CreateElement('dc', 'title', 'http://purl.org/dc/elements/1.1/')
            [void]$core.DocumentElement.AppendChild($title)
        }
        $title.InnerText = 'Filter by List'
        $entry.Delete()
        $entry = $zip.CreateEntry('docProps/core.xml')
        $writer = New-Object IO.StreamWriter($entry.Open(), (New-Object Text.UTF8Encoding $false))
        try { $writer.Write($core.OuterXml) } finally { $writer.Dispose() }
    }
} finally { $zip.Dispose() }
Write-Host "Built $target"
