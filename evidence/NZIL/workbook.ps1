$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
$root="$HOME\OneDrive\Documents\NZIL\GHL\Previews"
$a=Import-Csv records.csv -Encoding UTF8
$old=Import-Csv ../audit.csv -Encoding UTF8
$gs=Import-Csv Pages.csv -Encoding UTF8
$ga=Import-Csv all.csv -Encoding UTF8
$og=Import-Csv org.csv -Encoding UTF8
function num($v){if("$v" -ne ''){[double]$v}}
$queue=@();$content=@();$redirects=@();$seo=@();$extras=@();$events=@();$queries=@();$tests=@();$anchors=@();$faq=@();$video=@()
foreach($v in ($a|Sort-Object Risk,@{Expression={[int]$_.Clicks};Descending=$true})){
$queue+=,@($v.ID,$v.Name,$v.Risk,$v.Decision,$v.Action,(num $v.Clicks),(num $v.Impressions),$v.CTR,(num $v.Position),(num $v.Organic),(num $v.Sessions),(num $v.Events),$v.Existing,$v.Target,$v.Preview,'Pending')
$flag=if(!$v.File){'Locate GHL destination'}elseif([double]$v.NewWords -lt 0.5*[double]$v.OldWords){'Check shortened text'}else{'Compare coverage'}
$content+=,@($v.ID,$v.Name,$flag,$v.Action,$v.OldH1,$v.NewH1,$v.OldH2,$v.NewH2,(num $v.OldWords),(num $v.NewWords),$v.File,$v.Source,'Pending')
$seo+=,@($v.ID,$v.Name,$v.OldTitle,$v.NewTitle,$v.OldDescription,$v.NewDescription,$v.Canonical,$v.Target,$v.Preview,'Unverified')
if($v.Video -eq 'True'){$video+=,@($v.ID,$v.Name,$v.Preview,'Review','Review','Review','Review','Review','Review','Review')}
if($v.Decision -eq 'Proposed 301'){$redirects+=,@($v.ID,$v.Path,$v.To,'301',$v.RedirectMatch,(num $v.Clicks),(num $v.Organic),'Pending')}
$o=$old|Where-Object {$_.url.TrimEnd('/') -eq $v.Existing.TrimEnd('/')}|Select-Object -First 1
if($o){
$h=Get-Content "../$($o.id).html" -Raw -Encoding UTF8
$questions=[regex]::Matches($h,'(?is)<h[234]\b[^>]*>(.{1,350}?)</h[234]>')|ForEach-Object {([net.webutility]::HtmlDecode(($_.Groups[1].Value -replace '<[^>]+>','')) -replace '\s+',' ').Trim()}|Where-Object {$_ -match '\?$'}|Sort-Object -Unique
foreach($q in $questions){$faq+=,@($v.ID,$v.Name,$q,$v.Existing,'Check coverage')}
}
}
$redirects|ForEach-Object {[pscustomobject]@{'Page ID'=$_[0];'Old path'=$_[1];'Proposed destination'=$_[2];'Proposed HTTP'='301';Approval='Pending'}}|Export-Csv ../../NZIL-redirect-review.csv -NoTypeInformation -Encoding UTF8
foreach($s in $gs){if($s.'Top pages' -cnotin $a.Existing){$extras+=,@('GSC',$s.'Top pages',(num $s.Clicks),(num $s.Impressions),$null,$null,$null,'Check host, parameters, fragments and canonical before mapping')}}
foreach($s in $ga){
$path=$s.'Landing page';$organic=($og|Where-Object {$_.'Landing page' -ceq $path}|Select-Object -First 1)
if($path -cnotin $a.Path){$extras+=,@('GA4',$path,$null,$null,(num $s.Sessions),(num $organic.Sessions),(num $s.'Key events'),'Verify hostname and scope. Do not redirect from path alone.')}
if([double]$s.'Key events' -gt 0){$events+=,@($path,(num $s.Sessions),(num $s.'Key events'),(num $organic.Sessions),(num $organic.'Key events'),'Check host, event name, attribution and duplicate firing')}
}
foreach($s in Import-Csv Queries.csv -Encoding UTF8){
$term=$s.'Top queries'
$label=if($term -match '\bnzil\b|aaron martin|darryl montgomery|ganesh kambli|elsa bi|gayatri kansara|sanchi atwal|simona buono|trina offenbaker'){'Brand or person'}elseif($term -match 'new zealand immigration law\b|nz immigration law\b'){'Ambiguous'}else{'Other • review'}
$queries+=,@($term,$label,(num $s.Clicks),(num $s.Impressions),$s.CTR,(num $s.Position))
}
foreach($z in 'study-visas study','visitor-visas visitor','family-and-partnership-visas family','work-and-residence-visas work','special-circumstances special','business-and-investment-visas business'){
$k=$z.Split(' ');$anchors+=,@('/visas/#'+$k[0],'/visas#nzil-category-'+$k[1],'Preserve the old fragment with an alias or scroll handler. Test both links on mobile and desktop.','Pending')
}
$anchors+=,@('/#contact','/contact-us','Check the Proving Partnership article. Test that Aaron Martin enquiries reach the right person.','Pending')
$spec=Get-Content checks.txt -Encoding UTF8
foreach($line in $spec){$tests+=,@($line.Split('|')+@('Pending'))}
$summary=@()
foreach($line in (Get-Content overview.txt -Encoding UTF8)){$summary+=,@($line.Split('|'))}
$metrics=@()
foreach($z in 'GSC clicks|1379','GSC impressions|584642','GSC CTR|0.0023587','GA4 sessions|34796','Organic sessions|2876','Organic share|0.08265318','All key events|152','Organic key events|0'){$y=$z.Split('|');$metrics+=,@($y[0],(num $y[1]))}
$x=New-Object -ComObject Excel.Application
$x.Visible=$false;$x.DisplayAlerts=$false;$x.ScreenUpdating=$false;$x.AutomationSecurity=3
$w=$x.Workbooks.Open("$root\NZIL-migration-tracker.xlsx",0,$true)
function AddGrid($name,$head,$width,$rows){
$s=$w.Worksheets.Add()
$s.Name=$name
$h=$head.Split('|');$n=$rows.Count+1;$m=$h.Count
$values=New-Object 'object[,]' $n,$m
for($j=0;$j -lt $m;$j++){$values[0,$j]=$h[$j];$s.Columns.Item($j+1).ColumnWidth=$width[$j]}
for($i=1;$i -lt $n;$i++){$rr=$rows[$i-1];for($j=0;$j -lt $rr.Count;$j++){$val=$rr[$j];if($val -is [string] -and $val -match '^[-+=@]'){$val="'"+$val};if($null -ne $val){if($val -is [double]){$values[$i,$j]=[double]$val}else{$values[$i,$j]=[string]$val}}}}
$r=$s.Range('A1').Resize($n,$m)
$r.Value2=$values
$list=$s.ListObjects.Add(1,$r,$null,1)
$list.TableStyle='TableStyleMedium2'
$r.Font.Name='Calibri';$r.Font.Size=11;$r.WrapText=$true;$r.VerticalAlignment=-4160
$r.Rows.AutoFit()|Out-Null
$r.Rows.Item(1).RowHeight=38;$r.Rows.Item(1).Interior.Color=5127186;$r.Rows.Item(1).Font.Color=16777215
$s.Tab.Color=8552192;$x.ActiveWindow.SplitRow=1;$x.ActiveWindow.SplitColumn=1;$x.ActiveWindow.FreezePanes=$true;$x.ActiveWindow.Zoom=80
if($name -eq 'Priority queue'){foreach($z in @('Critical',14019583),@('High',12316671),@('Standard',14217942)){$f=$s.Range('C2:C90').FormatConditions.Add(1,3,('="'+$z[0]+'"'));$f.Interior.Color=$z[1]}}
"$name $($rows.Count)"
}
try{
$w.Worksheets.Item(1).Activate()
AddGrid 'Query watch' 'Query|Indicative group|Clicks|Impressions|CTR|Position|Post clicks|Post position' @(54,24,12,15,13,12,14,15) $queries
AddGrid 'Other URLs' 'Source|Outside exact inventory|Clicks|Impressions|Sessions|Organic|Events|Check|Decision' @(14,69,11,15,12,12,10,45,26) $extras
AddGrid 'Event paths' 'GA4 landing path|Sessions|Key events|Organic sessions|Organic events|Test|Evidence' @(54,14,14,14,14,46,33) $events
AddGrid 'Video checks' 'ID|Page|Preview|Player and keyboard|Captions|Transcript|Poster|Text alternative|Rendered player|Schema if eligible|Evidence' @(14,34,44,20,15,16,14,18,19,20,35) $video
AddGrid 'Questions' 'ID|Page|Existing question heading|Source|Decision|New section or rationale|Reviewer' @(14,32,67,42,21,42,22) $faq
AddGrid 'Metadata' 'ID|Page|Current title|Local proposed title|Current description|Local proposed description|Old canonical|Proposed live URL|GHL preview|Rendered SEO|Evidence' @(14,26,36,36,48,48,40,40,36,18,30) $seo
AddGrid 'Content review' 'ID|Page|Screening result|Retain or test|Webflow H1|GHL file H1|Webflow H2s|GHL file H2s|Webflow text estimate|GHL text estimate|GHL source|Source to verify|Sign-off|Reviewer|Evidence' @(14,28,23,54,33,33,54,43,16,16,30,35,17,18,30) $content
AddGrid 'Menu links' 'Existing|GHL candidate|Test and preserve|Status|Proof' @(40,40,58,16,32) $anchors
AddGrid 'Redirects' 'Page ID|Existing path|Proposed path|HTTP|CSV match|Clicks|Organic|Approval|First response|Final URL|Final HTTP|Evidence' @(14,51,51,11,12,11,12,14,15,38,14,28) $redirects
AddGrid 'Monitoring' 'Metric|91-day baseline|Pre 28 days|Post 28 days|Change|Pre dates|Post dates|Notes' @(27,19,16,16,17,25,25,50) $metrics
$w.ActiveSheet.Range('E2:E9').FormulaR1C1='=IF(COUNT(RC[-2]:RC[-1])<2,"",IF(RC[-2]=0,"New / zero base",RC[-1]/RC[-2]-1))'
$w.ActiveSheet.Range('E2:E9').NumberFormat='0.00%'
$w.ActiveSheet.Range('B4:D4,B7:D7').NumberFormat='0.00%'
$w.ActiveSheet.Range('B4').Formula='=B2/B3'
$w.ActiveSheet.Range('B7').Formula='=B6/B5'
AddGrid 'Launch checks' 'When|Suggested owner|Check|Pass criteria|Status|Evidence|Date' @(17,21,31,70,16,36,16) $tests
AddGrid 'Priority queue' 'ID|Page|Risk|URL decision|First action|Clicks|Impressions|CTR|Position|Organic sessions|Sessions|Key events|Existing or recovered|Proposed live|Preview only|Audit|Owner|Evidence' @(14,29,15,24,53,11,15,12,12,15,12,12,46,46,42,15,18,36) $queue
AddGrid 'Start here' 'NZIL • 31 Dec 2026|Finding|How to use this workbook' @(32,54,80) $summary
$w.SaveAs((Resolve-Path ../..).Path+'\NZIL-migration-review.xlsx',51)
}finally{$w.Close($false);$x.Quit()}

