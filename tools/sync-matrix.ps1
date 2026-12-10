<#
Sync rows from the Literature Review Matrix web page into the Excel masterlist.

The web page is the source of truth: every run rewrites rows 6 onward of the
"Masterlist" sheet from the exported article JSON files, oldest first.
Row 5 (the grey example row) is kept. Edits typed directly into rows 6+ of the
Excel file are replaced on the next sync, so make edits on the web page.

Usage (needs Microsoft Excel on Windows):
  .\tools\sync-matrix.ps1 -JsonDir <folder of exported article .json files> [-Workbook <path>]

Each JSON file is one article document: {"fields": {...}, "fileName": "...", "addedAt": 123}
(or wrapped as {"data": {...}}).
#>
param(
  [Parameter(Mandatory = $true)][string]$JsonDir,
  [string]$Workbook = (Join-Path $PSScriptRoot '..\Literature_Review_Matrix_Masterlist.xlsx')
)
$ErrorActionPreference = 'Stop'

# Column order of the Masterlist sheet (A..BQ), matching the web page's field keys.
$Keys = @(
  'code','type','author','year','country','sector',
  'publisher','database','material','retrieved',
  'title','background','problem','objectives','questions','hypothesis','opdef','significance','scope','limitIntro',
  'overview','theory','support','condef','dv','iv','med','mod','ctrl','litByObj','tf','cf','rf',
  'design','philosophy','approach','strategy','instrument','interview','population','sampling','sampleSize','sizeMethod',
  'response','unit','location','horizon','ethics','validity','reliability','pilot','pilotDetail',
  'software','analysis','findings','justify',
  'discussion','contribution','limitEnd','future','conclusion',
  'appendix','appendixDetail','refstyle','relevance','myRO','unique','link','remark'
)
$FirstRow = 6

$Workbook = (Resolve-Path $Workbook).Path
$docs = @()
function Add-Doc($j, $src) {
  if ($j.PSObject.Properties.Name -contains 'data' -and -not ($j.PSObject.Properties.Name -contains 'fields')) { $j = $j.data }
  if (-not $j.fields) { Write-Warning "Skipping $($src): no fields"; return }
  $script:docs += $j
}
foreach ($f in Get-ChildItem -Path $JsonDir -Filter *.json -Recurse) {
  Add-Doc (Get-Content -Raw -Encoding UTF8 $f.FullName | ConvertFrom-Json) $f.Name
}
# .jsonl: one article document per line (as listed by the page's database)
foreach ($f in Get-ChildItem -Path $JsonDir -Filter *.jsonl -Recurse) {
  $n = 0
  foreach ($line in [IO.File]::ReadAllLines($f.FullName, [Text.Encoding]::UTF8)) {
    $n++; if ($line.Trim() -eq '') { continue }
    Add-Doc ($line | ConvertFrom-Json) "$($f.Name) line $n"
  }
}
$docs = @($docs | Sort-Object { [double]($_.addedAt) })

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
try {
  $wb = $xl.Workbooks.Open($Workbook)
  $ws = $wb.Worksheets.Item('Masterlist')
  if ($ws.Cells.Item(4, $Keys.Count).Text -ne 'Remark') { throw "Unexpected layout: column $($Keys.Count) of row 4 is not 'Remark'." }

  # clear old synced values (keep formatting, dropdowns and the example row)
  $last = $ws.Cells.Item($ws.Rows.Count, 1).End(-4162).Row
  if ($last -ge $FirstRow) { $ws.Range($ws.Cells.Item($FirstRow, 1), $ws.Cells.Item($last, $Keys.Count)).ClearContents() | Out-Null }

  $r = $FirstRow
  foreach ($d in $docs) {
    for ($c = 0; $c -lt $Keys.Count; $c++) {
      $v = $d.fields.($Keys[$c])
      if ($null -eq $v -or "$v" -eq '') { continue }
      $cell = $ws.Cells.Item($r, $c + 1)
      $s = "$v"
      # .Formula parses the text the way typing it would, so "2021" becomes a number and "72%" becomes 72%
      if ($Keys[$c] -in @('year', 'sampleSize') -and $s -match '^\d+$') { $cell.Formula = $s }
      elseif ($Keys[$c] -eq 'response' -and $s -match '^\s*\d+(\.\d+)?\s*%\s*$') { $cell.Formula = $s.Trim() }
      else { $cell.NumberFormat = '@'; $cell.Value2 = $s }
    }
    $r++
  }
  $wb.Save(); $wb.Close($false)
  "Synced $($docs.Count) article(s) into $Workbook"
} finally {
  $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
