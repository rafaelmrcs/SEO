$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
$src=Get-Content workbook.ps1 -Raw -Encoding UTF8
. ([scriptblock]::Create($src.Substring($src.IndexOf('function AddGrid'),$src.IndexOf("try{")-$src.IndexOf('function AddGrid'))))
$c=Import-Csv "$HOME\Downloads\01 - Internal HTML.csv" -Encoding UTF8
$a=Import-Csv latest.csv -Encoding UTF8
$r=Import-Csv records.csv -Encoding UTF8
$h=Get-Content ../../GHL-page-previews.html -Raw -Encoding UTF8
$p=@{};$gallery=@()
foreach($m in [regex]::Matches($h,'<span>([^<]*)</span><strong>([^<]*)</strong><a href="(https://visas.nzil.co.nz/preview/[^"]+)"')){
$id=$m.Groups[1].Value
if($m.Groups[2].Value -eq 'Customer Success Stories'){$id='STA-012'}
$p[$id]=$m.Groups[3].Value
$gallery+=,@($id,[net.webutility]::HtmlDecode($m.Groups[2].Value),$p[$id],$(if($id -in 'VIS-011','VIS-012'){'Shared preview ID'}elseif($id -eq 'STA-012'){'Matched by name'}else{'Inferred from thumbnail'}))
}
$master=@();$queue=@();$map=@();$crawl=@();$other=@();$ids=@{};$checks=@();$decisions=@();$unmatched=@()
$fields=$a[0].psobject.Properties.Name
function valnum($n){if("$n" -ne ''){[double]$n}}
foreach($v in $a){
$id=$v.'Page ID';$b=$r|Where-Object ID -eq $id
$old=$v.'Existing URL';$new=$v.'Proposed live URL'
$flag='Proposed keep'
if(!$old){$old=$b.Existing;$new=$old;$flag='Recovered • confirm keep'}
if($old -ne $new){$flag='Proposed 301'}
$ids[$old]=$id
$sf=$c|Where-Object {$_.Address -ceq $old}
$action=switch($id){
'STA-012'{'404 now. Treat as a new hub. Confirm slug, correct the consultation template label and verify links to all stories.'}
'EMP-003'{'301 to homepage. Decide whether to keep retired or map to equivalent service. No preview.'}
'STA-010'{'200 on Webflow. No preview. Only unchecked design and SEO row. Confirm where the form will live.'}
'VIS-011'{'Preview ID shared with VIS-012. Verify distinct GHL destinations.'}
'VIS-012'{'Recovered existing path. Preview shared with VIS-011. Verify distinct GHL destinations.'}
default{if(!$v.'Existing URL'){'Crawl confirms existing path. Proposed retention needs approval.'}elseif($flag -eq 'Proposed 301'){'Confirm destination, update internal links and test single 301 to matching 200.'}elseif(!$sf){'Direct HTTP 200. Missing from crawl. Check booking flow and intended indexability.'}else{'Check final GHL path, canonical and page content.'}}}
if($id -eq 'STA-012'){$flag='New hub • 404 now'}
if($id -eq 'EMP-003'){$flag='Review existing redirect'}
if($id -eq 'STA-010'){$flag='Resolve form'}
$status=if($sf){$sf.'Status Code'}elseif($id -eq 'STA-012'){'404'}elseif($id -eq 'EMP-003'){'301'}else{'200'}
if($flag -eq 'Proposed 301'){
if($b.RedirectMatch -ne 'True' -or $b.Target -ne $new -or $b.Existing -ne $old){throw $id}
$map+=,@($id,$old,$new,'301','Matches story-redirects.csv','Pending','Untested')
}
$queue+=,@($id,$v.'Page name',$flag,$action,$old,$new,$status,$p[$id],$v.'Design completed',$v.'SEO migrated',$v.Approved,(valnum $b.Clicks),(valnum $b.Impressions),(valnum $b.Organic),(valnum $b.Sessions),(valnum $b.Events),(valnum $sf.'Word Count'),$sf.Indexability,$sf.'Canonical Link Element 1',$sf.'Title 1',$sf.'Meta Description 1',$sf.'H1-1',$sf.'H2-1',$sf.'H2-2',(valnum $sf.'Unique Inlinks'))
$row=foreach($f in $fields){switch($f){'Existing URL'{$old};'Proposed live URL'{$new};'GHL staging URL'{$p[$id]};default{$v.$f}}}
$master+=,@($row+@($flag,$action,$v.'Existing URL',$v.'Proposed live URL',$v.'GHL staging URL'))
if($flag -ne 'Proposed keep' -and $flag -ne 'Proposed 301' -or $id -eq 'VIS-011'){$decisions+=,@($id,$v.'Page name',$old,$action,'Open')}
}
foreach($s in $c){
$url=$s.Address;$id=$ids[$url]
$kind=if($id){'Master match'}elseif($url -like '*_page=*'){'Pagination'}elseif($url.EndsWith('/webinars')){'Missing hub'}elseif($url.EndsWith('/visas/')){'Slash redirect'}else{'JavaScript resource'}
$crawl+=,@($id,$kind,$url,$s.'Content Type',$s.'Status Code',$s.Indexability,$s.'Indexability Status',$s.'Canonical Link Element 1',$s.'Title 1',$s.'Meta Description 1',$s.'H1-1',$s.'H2-1',$s.'H2-2',(valnum $s.'Word Count'),(valnum $s.'Unique Inlinks'),$s.'Redirect URL',$s.'Crawl Timestamp')
if(!$id){$other+=,@($kind,$url,$s.'Status Code',$s.Indexability,$s.'Canonical Link Element 1',$s.'Redirect URL',$(switch($kind){'Pagination'{'Preserve access to listed items and review pagination canonicals.'};'Missing hub'{'Restore tracker entry and confirm final home for webinars.'};'Slash redirect'{'Retain single 301 to /visas.'};default{'Exclude from page inventory.'}}))}
}
$decisions+=,@('STA-008','Webinars','https://www.nzil.co.nz/webinars','Active 200. Earlier tracker included it. 8 clicks, 940 impressions and 12 organic sessions. Keep the URL unless a relevant alternative is approved.','Open')
foreach($s in Import-Csv Pages.csv -Encoding UTF8){if(!$ids[$s.'Top pages']){$unmatched+=,@('GSC',$s.'Top pages',(valnum $s.Clicks),(valnum $s.Impressions),$null,$null,$null)}}
$org=Import-Csv org.csv -Encoding UTF8
$paths=$ids.Keys|ForEach-Object {([uri]$_).AbsolutePath}
foreach($s in Import-Csv all.csv -Encoding UTF8){$path=$s.'Landing page';if($path -cnotin $paths){$o=$org|Where-Object {$_.'Landing page' -ceq $path};$unmatched+=,@('GA4',$path,$null,$null,(valnum $s.Sessions),(valnum $o.Sessions),(valnum $s.'Key events'))}}
$summary=@()
foreach($l in (Get-Content reconcile-notes.txt -Encoding UTF8)){$summary+=,@($l.Split('|'))}
if($map.Count -ne 18 -or $master.Count -ne 89 -or $gallery.Count -ne 87 -or $other.Count -ne 35){throw 'Count check'}
$x=New-Object -ComObject Excel.Application
$x.Visible=$false;$x.DisplayAlerts=$false;$x.ScreenUpdating=$false
$w=$x.Workbooks.Add(-4167)
try{
AddGrid 'Analytics exceptions' 'Source|Unmatched URL or landing path|Clicks|Impressions|Sessions|Organic sessions|Key events|Review' @(14,67,11,14,12,16,13,32) $unmatched
AddGrid 'Preview gallery' 'ID|Gallery name|Preview only|Verification' @(15,43,71,32) $gallery
AddGrid 'Crawl exceptions' 'Type|URL|HTTP|Indexability|Canonical|Redirect URL|Next action' @(20,55,10,18,38,35,44) $other
AddGrid 'Screaming Frog' 'ID|Match|Address|Type|HTTP|Indexability|Reason|Canonical|Title|Description|H1|H2 first|H2 second|Words|Unique inlinks|Redirect URL|Crawl timestamp' @(14,21,49,22,10,18,19,42,39,50,32,32,32,10,13,39,21) $crawl
AddGrid 'Redirect review' 'ID|From|To|Proposed HTTP|Mapping check|Approval|Live test|Evidence' @(14,53,53,15,28,14,14,29) $map
AddGrid 'Open decisions' 'ID|Page|Current or proposed URL|Action|Decision|Owner' @(14,30,45,66,16,18) $decisions
AddGrid 'Migration tracker' (($fields -join '|')+'|URL review|Next action|Original existing URL|Original proposed URL|Original staging URL') @(14,31,21,15,15,32,24,45,45,50,23,27,19,12,13,14,14,15,15,15,15,15,17,13,13,18,39,25,51,41,41,32) $master
AddGrid 'Consolidated SEO' 'ID|Page|URL review|Next action|Existing or candidate|Proposed live|Current HTTP|Inferred preview|Design|SEO flag|Approved|Clicks|Impressions|Organic sessions|Sessions|Events|SF words|Indexability|Canonical|Title|Description|H1|H2 first|H2 second|Unique inlinks' @(14,31,24,46,44,44,12,44,12,12,13,11,15,15,12,10,12,16,43,37,50,33,33,33,13) $queue
AddGrid 'Read first' 'NZIL migration|Reconciled status|Remaining action' @(25,55,76) $summary
$w.Worksheets.Item(10).Delete()
$w.SaveAs((Resolve-Path ../..).Path+'\NZIL-master-reconciled.xlsx',51)
}finally{$w.Close($false);$x.Quit()}

