# Convert existing calculation workbooks using their saved cell values.
# Original XLSX files are retained. One CSV is written per worksheet.
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem

function Read-ZipXml($archive, $name) {
    $entry = $archive.GetEntry($name)
    if ($null -eq $entry) { return $null }
    $reader = [System.IO.StreamReader]::new($entry.Open())
    try { return ,([xml]$reader.ReadToEnd()) } finally { $reader.Dispose() }
}

function Write-CsvRow($writer, $values) {
    $quoted = foreach ($value in $values) {
        '"' + ([string]$value).Replace('"', '""') + '"'
    }
    $writer.WriteLine(($quoted -join ','))
}

$files = @(Get-ChildItem -LiteralPath (Join-Path $PSScriptRoot 'saved_spreadsheets') -Recurse -Filter '*.xlsx')
$sheetCount = 0
$cellCount = 0
foreach ($file in $files) {
    $archive = [System.IO.Compression.ZipFile]::OpenRead($file.FullName)
    try {
        $book = Read-ZipXml $archive 'xl/workbook.xml'
        $rels = Read-ZipXml $archive 'xl/_rels/workbook.xml.rels'
        $sharedXml = Read-ZipXml $archive 'xl/sharedStrings.xml'
        $shared = @()
        if ($null -ne $sharedXml) {
            $shared = @($sharedXml.SelectNodes('//*[local-name()="si"]') | ForEach-Object {
                ($_.SelectNodes('.//*[local-name()="t"]') | ForEach-Object { $_.InnerText }) -join ''
            })
        }
        $folder = Join-Path $file.DirectoryName $file.BaseName
        [System.IO.Directory]::CreateDirectory($folder) | Out-Null
        $index = [System.IO.StreamWriter]::new((Join-Path $folder 'index.csv'), $false, [System.Text.UTF8Encoding]::new($true))
        try {
            Write-CsvRow $index @('File', 'Title', 'Description')
            foreach ($sheet in $book.SelectNodes('//*[local-name()="sheet"]')) {
                $id = $sheet.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
                $rel = $rels.SelectNodes('//*[local-name()="Relationship"]') | Where-Object { $_.Id -eq $id }
                $target = [string]$rel.Target
                if ($target.StartsWith('/')) { $target = $target.TrimStart('/') }
                else { $target = 'xl/' + $target }
                $xml = Read-ZipXml $archive $target
                if ($null -eq $xml) { throw "Missing worksheet: $target" }
                $rows = @($xml.SelectNodes('//*[local-name()="sheetData"]/*[local-name()="row"]'))
                $header = $rows | Where-Object { $_.SelectSingleNode('*[local-name()="c"][@s="3"]') } | Select-Object -First 1
                $start = if ($null -ne $header) { [int]$header.r } else { 1 }
                $filename = $sheet.name + '.csv'
                $writer = [System.IO.StreamWriter]::new((Join-Path $folder $filename), $false, [System.Text.UTF8Encoding]::new($true))
                $title = ''; $description = ''
                try {
                    foreach ($row in $rows) {
                        $values = [System.Collections.Generic.List[string]]::new()
                        foreach ($cell in $row.SelectNodes('*[local-name()="c"]')) {
                            $column = 0
                            foreach ($letter in ([string]$cell.r -replace '\d', '').ToCharArray()) {
                                $column = $column * 26 + [int]$letter - [int][char]'A' + 1
                            }
                            while ($values.Count -lt $column) { $values.Add('') }
                            $v = $cell.SelectSingleNode('*[local-name()="v"]')
                            if ($cell.t -eq 'inlineStr') {
                                $value = ($cell.SelectNodes('.//*[local-name()="t"]') | ForEach-Object { $_.InnerText }) -join ''
                            } elseif ($cell.t -eq 's') {
                                $value = $shared[[int]$v.InnerText]
                            } elseif ($null -ne $v) {
                                $value = $v.InnerText
                            } elseif ($cell.SelectSingleNode('*[local-name()="f"]')) {
                                throw "Formula without cached value: $($file.Name), $($sheet.name), $($cell.r)"
                            } else { $value = '' }
                            $values[$column - 1] = [string]$value
                            $cellCount++
                        }
                        if ([int]$row.r -eq 1 -and $values.Count) { $title = $values[0] }
                        if ([int]$row.r -eq 2 -and $values.Count) { $description = $values[0] }
                        if ([int]$row.r -ge $start) { Write-CsvRow $writer $values }
                    }
                } finally { $writer.Dispose() }
                Write-CsvRow $index @($filename, $title, $description)
                $sheetCount++
            }
        } finally { $index.Dispose() }
    } finally { $archive.Dispose() }
}
Write-Output "Converted $($files.Count) workbooks, $sheetCount worksheets, $cellCount saved cells. Original XLSX files retained."
