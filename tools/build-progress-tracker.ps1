# Builds progress/PhD_Progress_Tracker.xlsx (run once; afterwards edit the Excel file directly).
# Sheets: How to use | Research progress | Publications | Conferences attended | Conference plan | Lists
param([string]$Out = (Join-Path $PSScriptRoot '..\progress\PhD_Progress_Tracker.xlsx'))
$ErrorActionPreference = 'Stop'
$Out = [IO.Path]::GetFullPath($Out)
New-Item -ItemType Directory -Force -Path (Split-Path $Out) | Out-Null
if (Test-Path $Out) { throw "$Out already exists - edit it in Excel instead of rebuilding." }

$navy = 0x794E1F   # BGR of #1f4e79
$light = 0xF8F3EE  # #eef3f8
function Rgb($r,$g,$b) { $r + 256*$g + 65536*$b }

$x = New-Object -ComObject Excel.Application
$x.Visible = $false; $x.DisplayAlerts = $false
$wb = $x.Workbooks.Add()
while ($wb.Worksheets.Count -lt 6) { [void]$wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) }
$names = 'How to use','Research progress','Publications','Conferences attended','Conference plan','Lists'
for ($i = 1; $i -le 6; $i++) { $wb.Worksheets.Item($i).Name = $names[$i-1] }

# ---------- Lists ----------
$L = $wb.Worksheets.Item('Lists')
$lists = [ordered]@{
  'Publication status' = 'Planned','Drafting','With SV for review','Submitted','Under review','First correction','Second correction','Resubmitted','Accepted','Published','Rejected'
  'Publication type'   = 'Systematic review (SLR)','Scoping review','Original article','Conceptual paper','Study protocol','Conference proceeding','Book chapter'
  'Progress status'    = 'Not started','In progress','Completed','Delayed'
  'Bar type'           = 'Main activity','Continuous activity','Milestone'
  'Conference role'    = 'Oral presenter','Poster presenter','Participant','Workshop / pre-conference'
  'Plan status'        = 'Considering','Abstract in preparation','Abstract submitted','Abstract accepted','Registered','Presented','Not going'
  'Mode'               = 'Physical','Online','Hybrid'
}
$c = 1; $ref = @{}
foreach ($k in $lists.Keys) {
  $L.Cells.Item(1,$c).Value2 = $k; $L.Cells.Item(1,$c).Font.Bold = $true
  $v = $lists[$k]; for ($r = 0; $r -lt $v.Count; $r++) { $L.Cells.Item($r+2,$c).Value2 = $v[$r] }
  $col = $L.Cells.Item(1,$c).Address($false,$false) -replace '\d',''
  $ref[$k] = "=Lists!`$$col`$2:`$$col`$$($v.Count+1)"
  $c++
}
$L.Columns.AutoFit() | Out-Null

function Setup-Sheet($ws, $title, $headers, $widths) {
  $ws.Cells.Item(1,1).Value2 = $title
  $ws.Cells.Item(1,1).Font.Size = 16; $ws.Cells.Item(1,1).Font.Bold = $true; $ws.Cells.Item(1,1).Font.Color = $navy
  for ($i = 0; $i -lt $headers.Count; $i++) {
    $h = $ws.Cells.Item(3,$i+1); $h.Value2 = $headers[$i]
    $h.Font.Bold = $true; $h.Font.Color = 0xFFFFFF; $h.Interior.Color = $navy; $h.WrapText = $true; $h.VerticalAlignment = -4108
    $ws.Columns.Item($i+1).ColumnWidth = $widths[$i]
  }
  $ws.Rows.Item(3).RowHeight = 32
  $ws.Range($ws.Cells.Item(4,1), $ws.Cells.Item(60,$headers.Count)).WrapText = $true
  $ws.Range($ws.Cells.Item(4,1), $ws.Cells.Item(60,$headers.Count)).VerticalAlignment = -4160
  $ws.Activate(); $x.ActiveWindow.SplitRow = 3; $x.ActiveWindow.SplitColumn = 0; $x.ActiveWindow.FreezePanes = $true
}
function Add-List($ws, $addr, $key) {
  $dv = $ws.Range($addr).Validation; $dv.Delete(); $dv.Add(3, 1, 1, $ref[$key]) | Out-Null; $dv.IgnoreBlank = $true
}
function Set-Row($ws, $row, $vals) {
  for ($i = 0; $i -lt $vals.Count; $i++) { if ($null -ne $vals[$i] -and $vals[$i] -ne '') {
    $cell = $ws.Cells.Item($row, $i+1)
    if ("$($vals[$i])" -match '^(=|\d+(\.\d+)?$)') { $cell.Formula = "$($vals[$i])" } else { $cell.Value2 = "$($vals[$i])" } } }
}
function Pill-Colors($ws, $addr, $map) {
  foreach ($k in $map.Keys) {
    $fc = $ws.Range($addr).FormatConditions.Add(1, 3, "=""$k""")
    $fc.Interior.Color = $map[$k][0]; $fc.Font.Color = $map[$k][1]
  }
}
$green = @((Rgb 215 241 221), (Rgb 28 107 49)); $amber = @((Rgb 255 241 194), (Rgb 122 90 0))
$red = @((Rgb 253 226 225), (Rgb 155 28 28)); $blue = @((Rgb 212 230 251), (Rgb 24 72 122)); $grey = @((Rgb 236 239 242), (Rgb 80 90 100))

# ---------- Research progress (Gantt) ----------
$G = $wb.Worksheets.Item('Research progress')
Setup-Sheet $G 'Research progress (Gantt chart) - March 2026 to February 2029' @('No','Activity','Planned start','Planned end','Bar type','Status','% done','Actual dates / notes') @(5,40,12,12,14,13,8,42)
$G.Cells.Item(2,1).Value2 = 'Change Status, % done and notes as you go. The month bars colour themselves from the start/end dates (green = completed, teal = planned, orange = milestone; the current month is outlined in orange).'
$G.Cells.Item(2,1).Font.Italic = $true; $G.Cells.Item(2,1).Font.Color = (Rgb 91 102 112)
$acts = @(
  @(1,'Proposal preparation and literature review','=DATE(2026,3,1)','=DATE(2026,10,31)','Main activity','Completed','1',''),
  @(2,'Proposal defence (Nov 2026)','=DATE(2026,11,24)','=DATE(2026,11,24)','Milestone','Completed','1','Presented online 24 Nov 2026 (Progression Week). Passed with major corrections (Category B).'),
  @(3,'Proposal corrections after defence','=DATE(2026,12,1)','=DATE(2027,1,7)','Main activity','In progress','','Corrected proposal due 7 Jan 2027; revised draft to SV first (SV meeting 8 Dec 2026).'),
  @(4,'Ethics and approvals (ethics Jan 2027)','=DATE(2026,12,1)','=DATE(2027,2,28)','Main activity','In progress','',''),
  @(5,'Phase 1: document analysis and interviews','=DATE(2027,3,1)','=DATE(2027,7,31)','Main activity','Not started','0',''),
  @(6,'Phase 2: programme development','=DATE(2027,6,1)','=DATE(2027,10,31)','Main activity','Not started','0',''),
  @(7,'Expert validation and pilot study','=DATE(2027,10,1)','=DATE(2028,1,31)','Main activity','Not started','0',''),
  @(8,'Phase 3: intervention and data collection','=DATE(2028,3,1)','=DATE(2028,6,30)','Main activity','Not started','0',''),
  @(9,'Data analysis','=DATE(2028,6,1)','=DATE(2028,10,31)','Main activity','Not started','0',''),
  @(10,'Thesis writing','=DATE(2027,3,1)','=DATE(2029,1,31)','Continuous activity','Not started','0',''),
  @(11,'Publications and conferences','=DATE(2027,9,1)','=DATE(2029,2,28)','Continuous activity','In progress','','SLR paper (Ch 2) already under review at MJMHS - see Publications sheet.'),
  @(12,'Thesis submission and viva','=DATE(2028,12,1)','=DATE(2029,2,28)','Milestone','Not started','0','')
)
$r = 4; foreach ($a in $acts) { Set-Row $G $r $a; $r++ }
$last = 40
$G.Range("C4:D$last").NumberFormat = 'd mmm yyyy'
$G.Range("G4:G$last").NumberFormat = '0%'
$G.Range("A4:A$last").HorizontalAlignment = -4108
Add-List $G "E4:E$last" 'Bar type'; Add-List $G "F4:F$last" 'Progress status'
Pill-Colors $G "F4:F$last" ([ordered]@{ 'Completed' = $green; 'In progress' = $amber; 'Delayed' = $red; 'Not started' = $grey })
# month grid: columns J..AS = Mar 2026 .. Feb 2029 (36 months)
$first = 10; $n = 36
for ($m = 0; $m -lt $n; $m++) {
  $cell = $G.Cells.Item(3, $first + $m); $cell.Formula = "=DATE(2026,$(3+$m),1)"
  $cell.NumberFormat = 'mmm yy'; $cell.Orientation = 90; $cell.Font.Bold = $true; $cell.Font.Size = 8
  $cell.Interior.Color = $navy; $cell.Font.Color = 0xFFFFFF; $cell.HorizontalAlignment = -4108
  $G.Columns.Item($first + $m).ColumnWidth = 3.2
}
$G.Rows.Item(3).RowHeight = 44
$gl = $G.Cells.Item(3, $first + $n - 1).Address($false,$false) -replace '\d',''
$grid = $G.Range("J4:$gl$last")
$grid.Borders.Item(11).Color = (Rgb 221 227 234); $grid.Borders.Item(11).LineStyle = 1
$G.Activate(); $G.Range('J4').Select() | Out-Null
$fc = $grid.FormatConditions.Add(2, [Type]::Missing, '=AND($E4="Milestone",J$3=DATE(YEAR($D4),MONTH($D4),1))'); $fc.Interior.Color = (Rgb 251 176 59)
$fc = $grid.FormatConditions.Add(2, [Type]::Missing, '=AND($C4<>"",$F4="Completed",J$3>=DATE(YEAR($C4),MONTH($C4),1),J$3<=$D4)'); $fc.Interior.Color = (Rgb 58 157 93)
$fc = $grid.FormatConditions.Add(2, [Type]::Missing, '=AND($C4<>"",$E4="Continuous activity",J$3>=DATE(YEAR($C4),MONTH($C4),1),J$3<=$D4)'); $fc.Interior.Color = (Rgb 46 98 104)
$fc = $grid.FormatConditions.Add(2, [Type]::Missing, '=AND($C4<>"",J$3>=DATE(YEAR($C4),MONTH($C4),1),J$3<=$D4)'); $fc.Interior.Color = (Rgb 17 128 137)
$G.Range('J3').Select() | Out-Null
$hdr = $G.Range("J3:$($gl)3")
$fc = $hdr.FormatConditions.Add(2, [Type]::Missing, '=AND(J$3<=TODAY(),EDATE(J$3,1)>TODAY())'); $fc.Interior.Color = (Rgb 251 176 59); $fc.Font.Color = 0
$G.Range('A4').Select() | Out-Null

# ---------- Publications ----------
$P = $wb.Worksheets.Item('Publications')
Setup-Sheet $P 'Publications' @('No','Working title','Type','From thesis chapter','Target journal','Indexing / quartile','Status','Date submitted','Last update','Next action','Co-authors','Notes') @(5,40,18,12,26,14,16,13,13,32,24,40)
$P.Cells.Item(2,1).Value2 = 'Status: Planned > Drafting > With SV for review > Submitted > Under review > First correction > Second correction > Resubmitted > Accepted > Published (or Rejected).'
$P.Cells.Item(2,1).Font.Italic = $true; $P.Cells.Item(2,1).Font.Color = (Rgb 91 102 112)
Set-Row $P 4 @(1,'Ch 2 systematic literature review (SLR) paper - fill in exact title','Systematic review (SLR)','Chapter 2','Malaysian Journal of Medicine and Health Sciences (MJMHS)','Scopus','Under review','','=DATE(2026,9,8)','Follow up with MJMHS on the review status','','SV 29 Apr 2026: follow up the submission. SV 8 Sep 2026: do not rush the review, to avoid self-plagiarism flags before the proposal defence.')
$P.Range("H4:I60").NumberFormat = 'd mmm yyyy'; $P.Range("A4:A60").HorizontalAlignment = -4108
Add-List $P 'C4:C60' 'Publication type'; Add-List $P 'G4:G60' 'Publication status'
Pill-Colors $P 'G4:G60' ([ordered]@{ 'Published' = $green; 'Accepted' = $green; 'Under review' = $blue; 'Submitted' = $blue; 'Resubmitted' = $blue; 'First correction' = $amber; 'Second correction' = $amber; 'Rejected' = $red; 'Drafting' = $grey; 'Planned' = $grey; 'With SV for review' = $grey })

# ---------- Conferences attended ----------
$A = $wb.Worksheets.Item('Conferences attended')
Setup-Sheet $A 'Conferences attended' @('No','Conference name','Organiser','Date','Venue / mode','Mode','My role','Paper / poster title','Certificate received','Notes') @(5,40,26,13,26,10,20,40,12,36)
$A.Range("D4:D60").NumberFormat = 'd mmm yyyy'; $A.Range("A4:A60").HorizontalAlignment = -4108
Add-List $A 'F4:F60' 'Mode'; Add-List $A 'G4:G60' 'Conference role'

# ---------- Conference plan ----------
$C = $wb.Worksheets.Item('Conference plan')
Setup-Sheet $C 'Plan for next conferences' @('No','Conference name','Organiser','Conference date','Abstract deadline','Venue / mode','Mode','Planned paper / topic','Linked publication No','Status','Fee / funding','Notes') @(5,40,24,13,13,24,10,36,12,18,18,32)
$C.Range("D4:E60").NumberFormat = 'd mmm yyyy'; $C.Range("A4:A60").HorizontalAlignment = -4108
Add-List $C 'G4:G60' 'Mode'; Add-List $C 'J4:J60' 'Plan status'
Pill-Colors $C 'J4:J60' ([ordered]@{ 'Presented' = $green; 'Registered' = $blue; 'Abstract accepted' = $blue; 'Abstract submitted' = $amber; 'Abstract in preparation' = $amber; 'Considering' = $grey; 'Not going' = $red })

# ---------- How to use ----------
$H = $wb.Worksheets.Item('How to use')
$lines = @(
  'PhD progress tracker - Sharifah Abdul Manaf (G2526152), Kulliyyah of Nursing, IIUM',
  '',
  'Research progress  - the Gantt chart from the proposal defence (Mar 2026 - Feb 2029). Update Status, % done and notes; bars colour themselves.',
  'Publications       - every paper from idea to published. Pick Status from the drop-down: Planned, Drafting, With SV for review, Submitted, Under review, First correction, Second correction, Resubmitted, Accepted, Published, Rejected.',
  'Conferences attended - conferences, seminars and workshops already attended, with your role and certificate.',
  'Conference plan    - conferences you plan to join next, abstract deadline and status.',
  'Lists              - the drop-down choices. Add a new choice at the bottom of a list column if needed.',
  '',
  'Add a new item by typing on the next empty row. The website (Netlify / GitHub Pages) shows these sheets after the file is pushed to GitHub.'
)
for ($i = 0; $i -lt $lines.Count; $i++) { $H.Cells.Item($i+1,1).Value2 = $lines[$i] }
$H.Cells.Item(1,1).Font.Size = 16; $H.Cells.Item(1,1).Font.Bold = $true; $H.Cells.Item(1,1).Font.Color = $navy
$H.Columns.Item(1).ColumnWidth = 140; $H.Range('A3:A9').WrapText = $true

foreach ($ws in @($H,$G,$P,$A,$C,$L)) { $ws.PageSetup.Orientation = 2 }
$G.Tab.Color = (Rgb 17 128 137); $P.Tab.Color = (Rgb 46 117 182); $A.Tab.Color = (Rgb 58 157 93); $C.Tab.Color = (Rgb 251 176 59); $L.Tab.Color = (Rgb 160 160 160)
$H.Activate()
$wb.SaveAs($Out, 51)
$wb.Close($false); $x.Quit()
[void][Runtime.InteropServices.Marshal]::ReleaseComObject($x)
"Built $Out"
