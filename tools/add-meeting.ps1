<#
Add one supervision meeting as a new tab in supervision\Supervision_Log.xlsx
and list it on the Summary tab. Needs Microsoft Excel on Windows.

Usage:
  .\tools\add-meeting.ps1 -Json meeting.json [-Workbook supervision\Supervision_Log.xlsx]

meeting.json (UTF-8):
{
  "date": "2026-12-05",                       // required, yyyy-mm-dd
  "label": "GOK",                             // optional: names the tab "<label> <date>" instead of M1, M2...
                                              // (use for GOK, Proposal Defence and other events)
  "mode": "Online (Google Meet / Teams / Zoom)",
  "supervisors": "Main supervisor, co-supervisor",
  "chapters": "Chapter 2, conceptual framework",
  "recording": "SV meeting 5 Dec.mp4",
  "nextMeeting": "2027-01-09",                // optional
  "due": "2026-12-31",                        // optional
  "summary": "Short summary of the meeting",
  "comments": [
    { "time": "05:12", "comment": "...", "section": "2.4", "correction": "", "status": "To do", "doneDate": "" }
  ]
}
#>
param(
  [Parameter(Mandatory = $true)][string]$Json,
  [string]$Workbook = (Join-Path $PSScriptRoot '..\supervision\Supervision_Log.xlsx')
)
$ErrorActionPreference = 'Stop'
$m = Get-Content -Raw -Encoding UTF8 $Json | ConvertFrom-Json
if ($m.date -notmatch '^(\d{4})-(\d{2})-(\d{2})$') { throw "date must be yyyy-mm-dd" }
function DateFormula([string]$iso) { if ($iso -match '^(\d{4})-(\d{2})-(\d{2})$') { return "=DATE($([int]$Matches[1]),$([int]$Matches[2]),$([int]$Matches[3]))" } return $null }
function SetText($cell, $v) { if ($null -ne $v -and "$v" -ne '') { $cell.NumberFormat = '@'; $cell.Value2 = [string]$v } }
$valid = @('To do','In progress','Done','Verified')
$d = [datetime]::ParseExact($m.date, 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture)

$Workbook = (Resolve-Path $Workbook).Path
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
try {
  $wb = $xl.Workbooks.Open($Workbook)
  $tpl = $wb.Worksheets.Item('Template'); $sum = $wb.Worksheets.Item('Summary')
  $label = "$($m.label)".Trim()          # e.g. "GOK" or "Proposal Defence"; empty = ordinary meeting (M1, M2, ...)
  $n = 0; foreach ($s in $wb.Worksheets) { if ($s.Name -match '^M(\d+) ') { $n = [Math]::Max($n, [int]$Matches[1]) } }
  $n++
  $dtxt = $d.ToString('d MMM yyyy', [Globalization.CultureInfo]::InvariantCulture)
  $name = if ($label) { "$label $dtxt" } else { "M$n $dtxt" }

  $tpl.Copy($tpl)                       # copy goes just before Template
  $ws = $wb.Worksheets.Item($tpl.Index - 1)
  $ws.Name = $name
  $ws.Tab.Color = if ($label) { 3381759 } else { 2050080 }   # orange for events, teal for meetings
  $ws.Range('A1').Value2 = if ($label) { $label.ToUpper() } else { "SUPERVISION MEETING $n" }
  $ws.Range('C3').Formula = (DateFormula $m.date)
  SetText $ws.Range('C4') $m.mode
  SetText $ws.Range('C5') $m.supervisors
  SetText $ws.Range('C6') $m.chapters
  SetText $ws.Range('C7') $m.recording
  if ($m.nextMeeting) { $ws.Range('C8').Formula = (DateFormula $m.nextMeeting) }
  if ($m.due) { $ws.Range('C9').Formula = (DateFormula $m.due) }
  SetText $ws.Range('C10') $m.summary

  $r = 13
  foreach ($c in @($m.comments)) {
    if (-not $c.comment) { continue }
    if ($r -gt 112) { Write-Warning 'More than 100 comments; the rest were skipped.'; break }
    SetText $ws.Cells.Item($r, 2) $c.time
    SetText $ws.Cells.Item($r, 3) $c.comment
    SetText $ws.Cells.Item($r, 4) $c.section
    SetText $ws.Cells.Item($r, 5) $c.correction
    $st = if ($c.status -and ($valid -contains $c.status)) { $c.status } else { 'To do' }
    $ws.Cells.Item($r, 6).Value2 = $st
    if ($c.doneDate) { $ws.Cells.Item($r, 7).Formula = (DateFormula $c.doneDate) }
    $r++
  }

  # Put all meeting tabs in date order (oldest = M1), renumber them, and rebuild the Summary list.
  # Corrections already typed into the tabs are kept; only tab names, titles and Summary rows change.
  if ("$($sum.Range('A13').Text)" -like 'No meetings yet*') { $sum.Range('A13').ClearContents() | Out-Null; $sum.Range('A13').Font.Italic = $false; $sum.Range('A13').Font.Color = 0 }
  # Every tab except Summary / How to use / Template / Lists is an entry. "M<n> <date>" tabs are ordinary
  # meetings and get renumbered; any other tab ("GOK 11 Jun 2026", "Proposal Defence 24 Nov 2026") keeps its label.
  $skip = @('Summary', 'How to use', 'Template', 'Lists')
  $meet = @(); $k = 0
  foreach ($s in $wb.Worksheets) {
    if ($skip -contains $s.Name) { continue }
    $k++
    $lab = if ($s.Name -match '^M\d+ ') { '' } else { ($s.Name -replace '\s+\d{1,2} \w{3} \d{4}$', '') }
    $meet += [pscustomobject]@{ Sheet = $s; Date = [double]$s.Range('C3').Value2; Ord = $k; Label = $lab }
  }
  $meet = @($meet | Sort-Object Date, Ord)
  $i = 0; foreach ($x in $meet) { $i++; $x.Sheet.Name = "tmp_sort_$i" }   # avoid name clashes while renaming
  $mi = 0
  foreach ($x in $meet) {
    $x.Sheet.Move($tpl)                                   # each goes just before Template, so tabs end in date order
    $dd = [datetime]::FromOADate($x.Date).ToString('d MMM yyyy', [Globalization.CultureInfo]::InvariantCulture)
    if ($x.Label) { $x.Sheet.Name = "$($x.Label) $dd" }
    else { $mi++; $x.Sheet.Name = "M$mi $dd"; $x.Sheet.Range('A1').Value2 = "SUPERVISION MEETING $mi" }
  }
  $last = 13; while ("$($sum.Cells.Item($last, 2).Formula)" -ne '') { $last++ }
  if ($last -gt 13) { $sum.Range("A13:J$($last - 1)").ClearContents() | Out-Null }
  $row = 12; $i = 0
  foreach ($x in $meet) {
    $i++; $row++; $nm = $x.Sheet.Name
    $q = "'" + $nm.Replace("'", "''") + "'"
    $sum.Cells.Item($row, 1).Formula = "$i"
    $sum.Cells.Item($row, 2).Formula = "=HYPERLINK(`"#$q!A1`",`"$nm`")"
    $sum.Cells.Item($row, 3).Formula = "=$q!C3"
    $sum.Cells.Item($row, 4).Formula = "=IF($q!C4=`"`",`"`",$q!C4)"
    $sum.Cells.Item($row, 5).Formula = "=IF($q!C6=`"`",`"`",$q!C6)"
    $sum.Cells.Item($row, 6).Formula = "=$q!K3"
    $sum.Cells.Item($row, 7).Formula = "=$q!K4"
    $sum.Cells.Item($row, 8).Formula = "=$q!K5"
    $sum.Cells.Item($row, 9).Formula = "=IF($q!C8=`"`",`"`",$q!C8)"
    $sum.Cells.Item($row, 10).Formula = "=IF(F$row=0,`"`",G$row/F$row)"
    $sum.Cells.Item($row, 2).Font.Color = 12611584; $sum.Cells.Item($row, 2).Font.Underline = 2
    $sum.Range("A${row}:J$row").VerticalAlignment = -4160
  }
  $name = $ws.Name

  $sum.Activate(); $sum.Range('A1').Select() | Out-Null
  $wb.Save(); $wb.Close($false)
  "Added tab '$name' with $($r - 13) comment(s)."
} finally { $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }
