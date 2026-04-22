$ErrorActionPreference = 'Stop'

$folder = Split-Path -Parent $MyInvocation.MyCommand.Path
$workbook = Get-ChildItem -LiteralPath $folder -Filter 'Time Allocation Report*.xlsm' |
  Sort-Object LastWriteTime -Descending |
  Select-Object -First 1

if (-not $workbook) {
  throw "No Time Allocation Report .xlsm file was found in $folder"
}

Add-Type -AssemblyName System.IO.Compression.FileSystem

function Read-ZipEntry {
  param(
    [System.IO.Compression.ZipArchive] $Zip,
    [string] $Name
  )

  $entry = $Zip.GetEntry($Name)
  if (-not $entry) { return $null }

  $reader = [System.IO.StreamReader]::new($entry.Open())
  try {
    return $reader.ReadToEnd()
  }
  finally {
    $reader.Dispose()
  }
}

function Get-CellValue {
  param(
    $Cell,
    [string[]] $SharedStrings
  )

  if (-not $Cell) { return '' }
  $value = $Cell.v
  if ($null -eq $value) { return '' }
  if ($Cell.t -eq 's') { return $SharedStrings[[int]$value] }
  return [string]$value
}

$zip = [System.IO.Compression.ZipFile]::OpenRead($workbook.FullName)

try {
  [xml] $workbookXml = Read-ZipEntry $zip 'xl/workbook.xml'
  [xml] $relsXml = Read-ZipEntry $zip 'xl/_rels/workbook.xml.rels'
  [xml] $sharedStringsXml = Read-ZipEntry $zip 'xl/sharedStrings.xml'

  $sharedStrings = @()
  foreach ($stringItem in $sharedStringsXml.sst.si) {
    $parts = @()
    if ($stringItem.t) { $parts += $stringItem.t }
    foreach ($run in $stringItem.r) { $parts += $run.t }
    $sharedStrings += ($parts -join '')
  }

  $relMap = @{}
  foreach ($rel in $relsXml.Relationships.Relationship) {
    $relMap[$rel.Id] = $rel.Target
  }

  $mainSheet = $workbookXml.workbook.sheets.sheet | Where-Object { $_.name -eq 'Main' } | Select-Object -First 1
  if (-not $mainSheet) {
    $mainSheet = $workbookXml.workbook.sheets.sheet | Select-Object -First 1
  }

  $relationshipId = $mainSheet.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
  $sheetPath = 'xl/' + $relMap[$relationshipId].TrimStart('/')
  [xml] $sheetXml = Read-ZipEntry $zip $sheetPath

  $headerRow = $sheetXml.worksheet.sheetData.row | Where-Object { $_.r -eq '1' } | Select-Object -First 1
  $headers = @{}
  foreach ($cell in $headerRow.c) {
    $column = ([regex]::Match($cell.r, '^[A-Z]+')).Value
    $headers[$column] = Get-CellValue $cell $sharedStrings
  }

  $rows = @()
  foreach ($row in $sheetXml.worksheet.sheetData.row) {
    if ([int]$row.r -lt 2) { continue }

    $object = [ordered]@{}
    foreach ($cell in $row.c) {
      $column = ([regex]::Match($cell.r, '^[A-Z]+')).Value
      if ($headers.ContainsKey($column)) {
        $object[$headers[$column]] = Get-CellValue $cell $sharedStrings
      }
    }

    if ($object['Employee']) {
      $rows += [PSCustomObject] $object
    }
  }

  $payload = [ordered]@{
    sourceFile = $workbook.Name
    sourceLastModified = $workbook.LastWriteTime.ToString('yyyy-MM-dd HH:mm:ss')
    generatedAt = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
    rows = $rows
  }

  $json = $payload | ConvertTo-Json -Depth 5 -Compress
  $js = "window.TIME_ALLOCATION_DATA = $json;"
  Set-Content -LiteralPath (Join-Path $folder 'dashboard-data.js') -Value $js -Encoding UTF8

  Write-Host "Dashboard data refreshed from $($workbook.Name). Rows: $($rows.Count)"
}
finally {
  $zip.Dispose()
}
