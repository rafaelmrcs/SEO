$ErrorActionPreference='Stop'
$rows=Import-Csv NZIL-migration-tracker.csv -Encoding UTF8
$lookup=@{};foreach($r in $rows){$lookup[$r.'Page ID']=$r}
$cols=$rows[0].PSObject.Properties.Name
$audit=Import-Csv evidence/NZIL/jan-check/audit.csv -Encoding UTF8
$summary=@(
@('01 Jan 2027','NZIL • Webflow to GoHighLevel','Status from the latest 89-row tracker and the local review of 87 drafts. Earlier audit tabs retain historical evidence.'),
@('Design and SEO','88 / 89 reported complete','Desktop, tablet and mobile QA also marked complete for 88. STA-010 Consultation Details Form is the one outstanding record.'),
@('Video-first pages','Shorter written copy is expected','Review headings, essential facts, sources and the next step. Once recordings arrive, check the combined answers against existing search queries. Avoid word-count targets.'),
@('Content sign-off','89 pending','The tracker still has content audit, content migration, full links and media checks, functionality, approval and publication unchecked. A local test covers only part of these checks.'),
@('Link fixes','Reported complete in GHL','Seven partner profiles link to /about#nzil-partners. VIS-021 now points to INZ Special directions. Verified locally. Retest at launch.'),
@('Preview links','85 distinct saved links','VIS-011 and VIS-012 reported fixed. Discarded their outdated shared URL. STA-010 and EMP-003 have no matched preview. Confirm live paths and canonicals.'),
@('Video production','Pending','WEB-003 and three Resources videos are awaiting production. Review temporary employer films. Check captions, transcripts, mobile controls and playback. Social URLs await approval.'),
@('Metadata','67 pairs found across 87 drafts','The remaining 20 need an editor or rendered-page check. Review Crockers and Davenports independently. Their local metadata differs.'),
@('URL coverage','5 paths recovered • 18 proposed 301s','Confirm recovered routes. Launch STA-012 with 18 stories. Test old bookmarks across six visa categories and keep /webinars in scope outside the tracker.'),
@('Evidence','119 crawl records • 447 incoming links to 19 URLs','Previews returned 403 to automated checks. Current public Webflow pages cannot confirm GHL settings. Preserve linked destinations and review redirect results.'),
@('Release checks','Approval pending','Test booking to CRM, GA4 attribution, robots, sitemap, canonicals, redirects and performance. Recrawl after launch and compare complete 28-day periods.')
)
$grid=New-Object 'object[,]' 89,27
for($i=0;$i -lt 89;$i++){for($j=0;$j -lt 27;$j++){$v=$rows[$i].($cols[$j]);if($j -ge 14 -and $j -le 24){$grid[$i,$j]=[bool]($v -eq 'TRUE')}else{$grid[$i,$j]=[string]$v}}}
$src=Get-Content evidence/NZIL/workbook.ps1 -Raw -Encoding UTF8
. ([scriptblock]::Create($src.Substring($src.IndexOf('function AddGrid'),$src.IndexOf("try{")-$src.IndexOf('function AddGrid'))))
$x=New-Object -ComObject Excel.Application
$x.Visible=$false;$x.DisplayAlerts=$false;$x.ScreenUpdating=$false;$x.EnableEvents=$false
function PutCell($pos,$value){$s.Range($pos).Value2=[string]$value}
function Set-ReportLine($index,$a,$b){PutCell "B$index" $a;PutCell "C$index" $b}
try{
foreach($file in Get-Item '../NZIL/GHL/Previews/NZIL-migration-tracker.xlsx','NZIL-verification.xlsx','NZIL-87-page-audit.xlsx','NZIL-master-2027-01-01.xlsx','NZIL-master-reconciled.xlsx','NZIL-master-with-backlinks.xlsx','NZIL-migration-review.xlsx'){
$file.Name
$w=$x.Workbooks.Open($file.FullName,0,$false)
try{
if($w.ReadOnly){throw "Locked $file"}
$names=@($w.Worksheets|ForEach-Object Name)
if($names -contains 'Current status'){$w.Worksheets.Item('Current status').Delete()}
if($names -contains 'Migration tracker'){
$s=$w.Worksheets.Item('Migration tracker')
if($s.Range('A1').Text -ne 'Page ID'){throw 'tracker layout'}
$s.Range('A2:AA90').Value2=$grid
$s.Range('AA:AA').ColumnWidth=58;$s.Range('A2:AA90').WrapText=$true
if($s.Range('AB1').Text -eq 'URL review'){
for($i=2;$i -le 90;$i++){$rec=$rows[$i-2];PutCell "AC$i" $rec.Notes;if($rec.'Page ID' -in 'VIS-011','VIS-012'){PutCell "AB$i" 'Reported fixed. Verify at launch.'}}
}
$s.Range('A2:AA90').Rows.AutoFit()|Out-Null
if($x.WorksheetFunction.CountIf($s.Range('R2:R90'),$true) -ne 88){throw 'Tracker flags'}
}
foreach($sheet in 'All 87 pages','Internal paths','Media','Source checks','Consolidated SEO','Preview gallery','Priority queue','Open decisions','Content review'){
if($names -notcontains $sheet){continue}
$s=$w.Worksheets.Item($sheet);$n=$s.UsedRange.Rows.Count;$ids=$s.Range("A1:A$n").Value2
for($i=2;$i -le $n;$i++){
$id=$ids[$i,1];$r=$lookup[$id];if(!$r){continue}
$visa=$id -in 'VIS-011','VIS-012';$link=$id -eq 'VIS-021' -or ($id -like 'PTR-*' -and $id -ne 'PTR-006');$wait=$id -in 'WEB-003','STA-006'
switch($sheet){
'All 87 pages'{
if($visa -or $link -or $wait -or $id -eq 'STA-004'){PutCell "D$i" $r.Notes}
if($link){PutCell "C$i" 'Keep'}
if($visa){PutCell "C$i" 'Protect';PutCell "G$i" ''}
if($wait){PutCell "C$i" 'Pending';PutCell "Q$i" 'Awaiting production'}
}
'Internal paths'{if($link -and $id -ne 'VIS-021'){$a=$s.Range("G$i").Text;PutCell "G$i" (($a -replace '(?<!\S)/our-partners(?=\s|$)','/about#nzil-partners') -replace '/about#nzil-partners /about#nzil-partners','/about#nzil-partners')}}
'Media'{if($visa){PutCell "F$i" ''};if($wait){PutCell "C$i" 'Awaiting production'}}
'Source checks'{if($visa){PutCell "L$i" ''};if($wait){PutCell "J$i" 'Awaiting production'}}
'Preview gallery'{if($visa){PutCell "C$i" '';PutCell "D$i" 'Reported fixed. New link pending.'}}
'Open decisions'{if($visa){PutCell "D$i" $r.Notes;PutCell "E$i" 'Preview fixed'};if($id -eq 'STA-012'){PutCell "D$i" $r.Notes}}
'Consolidated SEO'{if($visa -or $link -or $wait -or $id -in 'STA-004','STA-012'){PutCell "D$i" $r.Notes};if($visa){PutCell "H$i" '';PutCell "C$i" 'Check live canonical'}}
'Priority queue'{if($visa -or $link -or $wait -or $id -eq 'STA-004'){PutCell "E$i" $r.Notes};if($visa){PutCell "O$i" ''}}
'Content review'{if($s.Range("C$i").Text -match 'reduction|half|shorter|loss'){PutCell "C$i" 'Video-first. Check search intent.'}}
}
}
$s.UsedRange.Rows.AutoFit()|Out-Null
}
if($names -contains 'Read first'){$s=$w.Worksheets.Item('Read first');Set-ReportLine 7 $summary[5][1] $summary[5][2];$s.UsedRange.Rows.AutoFit()|Out-Null}
if($names -contains 'Verified 1 Jan'){$s=$w.Worksheets.Item('Verified 1 Jan');foreach($pair in @(@(6,6),@(9,4),@(11,5))){$v=$summary[$pair[1]];Set-ReportLine $pair[0] $v[1] $v[2]};$s.UsedRange.Rows.AutoFit()|Out-Null}
if($names -contains 'Start here'){
$s=$w.Worksheets.Item('Start here')
if($names -contains 'All 87 pages'){foreach($pair in @(@(4,5),@(5,4),@(6,6))){$v=$summary[$pair[1]];Set-ReportLine $pair[0] $v[1] $v[2]}}
else{PutCell A3 'Tracker progress';foreach($pair in @(@(3,1),@(6,9),@(8,5),@(10,2))){$v=$summary[$pair[1]];Set-ReportLine $pair[0] $v[1] $v[2]};Set-ReportLine 2 '89 current tracker rows' 'The original queue includes Webinars. Current tracker includes STA-012 instead. Retain both in planning.'}
$s.UsedRange.Rows.AutoFit()|Out-Null
}
$w.Worksheets.Item(1).Activate()
AddGrid 'Current status' 'NZIL migration|Latest position|Next check' @(28,42,82) $summary
$w.Save()
}finally{$w.Close($false)}
}
}finally{$x.Quit()}
Copy-Item ../NZIL/GHL/Previews/NZIL-migration-tracker.xlsx NZIL-migration-tracker.xlsx -Force
