$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
$d=Get-Content inputs.json -Raw -Encoding UTF8|ConvertFrom-Json
$p=Import-Csv audit.csv
$excel=New-Object -ComObject Excel.Application
$excel.Visible=$false
$excel.DisplayAlerts=$false
$excel.ScreenUpdating=$false
$book=$excel.Workbooks.Add(-4167)
function Sheet($name,$header,$width,$rows){
 $s=$book.Worksheets.Add()
 $s.Name=$name
 $headers=$header.Split('|')
 $n=$rows.Count+1
 $m=$headers.Count
 $data=New-Object 'object[,]' $n,$m
 for($j=0;$j -lt $m;$j++){$data[0,$j]=$headers[$j];$s.Columns.Item($j+1).ColumnWidth=$width[$j]}
 for($i=1;$i -lt $n;$i++){ $row=$rows[$i-1];for($j=0;$j -lt $row.Count;$j++){$data[$i,$j]=[string]$row[$j]} }
 $r=$s.Range('A1').Resize($n,$m)
 $r.Value2=$data
 $r.Font.Name='Calibri'
 $r.Font.Size=11
 $r.VerticalAlignment=-4160
 $r.WrapText=$true
 $tab=$s.ListObjects.Add(1,$r,$null,1)
 $tab.TableStyle='TableStyleMedium2'
 $r.Rows.Item(1).Interior.Color=5583132
 $r.Rows.Item(1).Font.Color=16777215
 $r.Rows.Item(1).RowHeight=35
 $r.Rows.AutoFit()|Out-Null
 $r.Rows.Item(1).RowHeight=38
 $excel.ActiveWindow.SplitRow=1
 $excel.ActiveWindow.SplitColumn=1
 $excel.ActiveWindow.FreezePanes=$true
 $excel.ActiveWindow.Zoom=80
 $s.Tab.Color=8552192
}
try{
$copy=@();$old=@();$metrics=@();$claims=@();$migration=@();$tasks=@()
$i=0
foreach($a in $d.copy){
 if($a[0] -match '^\d+$'){$v=$p[[int]$a[0]];$u=$v.url;$title=($v.title -split ' / ')[0];$desc=$v.description;$h=$v.h1}
 else{$u=$a[0];$b=$d.before[$i];$i++;$title=$b[0];$h=$b[1];$desc=$b[2]}
 if(!$desc){$desc='Not captured - verify in CMS'}
 $copy+=,@($u,$a[1],$a[2],$a[3],$a[4],$a[5],$a[2].Length,$a[4].Length)
 $old+=,@($u,$title,$desc,$h)
 $metrics+=,@($u,'Draft')
}
foreach($a in $d.claims){$claims+=,@($p[[int]$a[0]].url,$a[1],$a[2],$a[3])}
foreach($a in $d.plan){$priority=if($a[1] -in 'Darryl','Fetched Co'){'Medium'}else{'High'};$tasks+=,@($a[0],$a[1],$priority,$a[2],$a[3],$a[4],$a[5])}
foreach($v in $p[0..87]){
 $path=([uri]$v.url).AbsolutePath
 $inlinks=@($p[0..87]|Where-Object {$_.url -ne $v.url -and (($_.links.Split(' ') -contains $path) -or ($_.links.Split(' ') -contains $v.url))}).Count
 $flag=if($v.id -in '2','3'){'Review form indexing'}elseif(!$inlinks){'Check discovery'}else{'Proposed keep'}
 $migration+=,@($v.url,$path,$flag,'None if unchanged','200',$inlinks,$v.title,$v.description,$v.h1,$v.h2,$v.canonical,$v.id)
}
$metrics+=,@('https://www.nzil.co.nz/','Baseline')
Sheet 'Measure' 'URL|Status|Live date|Review +28d|Clicks before|Impr. before|CTR before|Pos. before|Clicks after|Impr. after|CTR after|Pos. after|Click change|Proof or export|Baseline dates|Follow-up dates' @(44,16,15,16,13,13,13,13,13,13,13,13,13,36,24,24) $metrics
$s=$book.ActiveSheet
foreach($letter in 'D','G','K','M'){
 $rng=$s.Range($letter+'2:'+$letter+'20')
 $rng.FormulaR1C1=switch($letter){D{'=IF(ISNUMBER(RC[-1]),RC[-1]+28,"")'} M{'=IF(COUNT(RC[-8],RC[-4])=2,RC[-4]-RC[-8],"")'} default{'=IF(COUNT(RC[-2],RC[-1])=2,IFERROR(RC[-2]/RC[-1],""),"")'}}
 if($letter -in 'G','K'){$rng.NumberFormat='0.00%'}
}
$s.Range('C2:D20').NumberFormat='dd mmm yyyy'
Sheet 'Before' 'URL · 31 Dec 2026|Current title|Current description|Current H1 or visible wording' @(48,42,60,48) $old
Sheet 'NZIL migration' 'Current URL|Proposed GHL path|Decision|301 rule|Final HTTP|Other linking pages|Title|Meta description|H1|H2 sequence|Canonical|File ID|Approved final URL|QA evidence' @(45,38,21,20,12,14,38,52,36,60,42,10,40,34) $migration
Sheet 'Claims' 'Geminos URL|Claim or context|Evidence review|Action before publication|Approver and date' @(43,37,50,65,23) $claims
Sheet 'Verification' 'Website|Check|Observed or reported|Acceptance test|Proof link' @(21,23,51,70,30) $d.qa
Sheet 'Draft copy' 'URL · unpublished|Search intent|Proposed final title|Proposed H1|Proposed meta description|Content and links|Title chars|Meta chars' @(41,22,36,34,51,55,11,11) $copy
Sheet 'January 2027' 'Week|Website|Priority|Plan h|Status · 31 Dec|Work to complete|Evidence and acceptance criteria|Owner|Actual h|Proof link' @(10,20,13,11,21,58,56,18,12,30) $tasks
$s=$book.ActiveSheet
$s.Range('A16').Value2='Total'
$s.Range('D16').Formula='=SUM(D2:D14)'
$s.Range('I16').Formula='=SUM(I2:I14)'
$s.Range('A16:I16').Font.Bold=$true
$s.Range('B18:G18').Merge()
$s.Range('B18').Value2='Public audit only. No edits deployed. Dropship.net.au is a candidate domain. Verify ownership first.'
$s.Range('B19:G19').Merge()
$s.Range('B19').Value2='Measure uses 28 full days before and after launch, excluding launch day. Leave missing data blank.'
$book.Worksheets.Item('Sheet1').Delete()
$book.SaveAs((Join-Path (Split-Path $PSScriptRoot) 'January-2027-SEO.xlsx'),51)
}finally{$book.Close($false);$excel.Quit()}

