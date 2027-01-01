$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
$pg="$HOME\OneDrive\Documents\NZIL\GHL\Nonhome\Pages"
$rows=Import-Csv audit.csv -Encoding UTF8
$notes=@{}
foreach($line in Get-Content review.txt,others.txt -Encoding UTF8){$z=$line.Split('|');$notes[$z[0]]=$z}
$assets=@{};$audit=@();$copy=@();$media=@();$urlRows=@();$off=@()
foreach($v in $rows){
$id=$v.id
if(!$notes[$id]){throw "Missing $id"}
$h=if($id -eq 'STA-001'){(Get-Content "$pg\..\..\Home\1.html","$pg\..\..\Home\2.html" -Raw -Encoding UTF8) -join ' '}else{Get-Content "$pg\$($v.source)" -Raw -Encoding UTF8}
$h=$h -replace '(?is)<!--.*?-->|<script.*?</script>',''
$imgs=@([regex]::Matches($h,'https://cdn\.prod\.website-files\.com/[^"''\s]+?\.(?:png|webp|avif|svg|gif|jpe?g)(?:\?[^"''\s]*)?','IgnoreCase')|ForEach-Object Value|Sort-Object -Unique)
foreach($im in $imgs){if(!$assets.ContainsKey($im)){$assets[$im]=@()};$assets[$im]+=$id}
$z=$notes[$id];$act=$z[2]
if($id -like 'PTR-*' -and $id -ne 'PTR-006'){$act='The All partners link targets /our-partners, currently 404. Use /about#nzil-partners if no directory will launch. '+$act}
if($z[1] -eq 'Redirect'){$act='Test a direct 301 to the matching 200 story and a self-canonical. '+$act}
$flag=if($id -eq 'WEB-003'){'Recording URL empty'}elseif($id -eq 'STA-006'){'Three disabled play buttons'}elseif($id -in 'EMP-001','STA-005'){'Temporary brand film'}elseif($id -like 'PTR-*' -and !$v.vimeo){'No video required'}elseif($v.vimeo){'Verify recording and captions'}else{'No Vimeo ID detected. Check intended media.'}
$v|Add-Member -NotePropertyMembers @{result=$z[1];action=$act;cdn=$imgs.Count;player=$flag}
$audit+=,@($id,$v.name,$v.result,$act,$v.old,$v.target,$v.preview,$v.http,$v.clicks,$v.organic,$v.backlinks,$v.oldWords,$v.draftWords,$v.oldCount,$v.newCount,$imgs.Count,$flag,'Pending')
$copy+=,@($id,$v.name,$v.oldH1,$v.newH1,$v.oldH2,$v.newH2,$v.questions,$v.oldExcerpt,$v.excerpt,$v.title,$v.draftTitle,$v.source)
$urlRows+=,@($id,$v.name,$v.move,$v.old,$v.target,$v.oldLinks,$v.links)
$media+=,@($id,$v.name,$flag,$v.vimeo,$imgs.Count,$v.preview)
}
$imgRows=@()
foreach($im in $assets.Keys|Sort-Object){$imgRows+=,@($im,$assets[$im].Count,($assets[$im] -join ', '),'Verify continued hosting or migrate','Pending')}
foreach($line in Get-Content official.txt){$z=$line.Split(' ');$off+=,@($z[1],$z[0])}
$rows|Group-Object result|Select-Object Name,Count
$rows|Where-Object cdn|Measure-Object|Select-Object Count
$json=ConvertTo-Json -InputObject $rows -Depth 4 -Compress
$json.Replace('<','\u003c')|Set-Content data.json -Encoding UTF8
$src=Get-Content ../workbook.ps1 -Raw -Encoding UTF8
. ([scriptblock]::Create($src.Substring($src.IndexOf('function AddGrid'),$src.IndexOf("try{")-$src.IndexOf('function AddGrid'))))
$summary=@()
foreach($l in Get-Content summary.txt -Encoding UTF8){$summary+=,@($l.Split('|'))}
$x=New-Object -ComObject Excel.Application
$x.Visible=$false;$x.DisplayAlerts=$false;$x.ScreenUpdating=$false
$w=$x.Workbooks.Add(-4167)
try{
AddGrid 'Official URLs' 'Immigration NZ URL found in visa drafts|HTTP 1 Jan' @(105,18) $off
AddGrid 'Asset inventory' 'Webflow-hosted file|Page count|Page IDs|Action|Status|Replacement URL' @(74,13,48,35,15,48) $imgRows
AddGrid 'Media' 'ID|Page|Player review|Vimeo IDs in file|Webflow files|Preview' @(14,35,45,32,16,48) $media
AddGrid 'Internal paths' 'ID|Page|Plan|Current URL|Proposed URL|Webflow body destinations|Draft body destinations' @(14,32,20,46,46,78,78) $urlRows
AddGrid 'Content comparison' 'ID|Page|Webflow H1|GHL H1|Webflow H2|GHL H2|Webflow questions to check|Old excerpt|New excerpt|Webflow title|Draft title if found|Source file' @(14,26,34,34,56,42,64,56,56,42,42,32) $copy
AddGrid 'All 87 pages' 'ID|Page|Decision|Action within approved design|Webflow|Proposed URL|GHL preview|HTTP 1 Jan|GSC clicks|Organic sessions|Incoming links|Old words|Draft words|Old internal links|Draft internal links|Webflow files|Player check|Live QA|Evidence' @(14,29,15,62,46,46,45,12,12,14,14,12,12,13,13,13,36,15,30) $audit
AddGrid 'Start here' 'NZIL • 1 Jan 2027|Finding|Action' @(27,55,77) $summary
$w.Worksheets.Item(8).Delete()
$w.SaveAs((Resolve-Path ../../..).Path+'\NZIL-87-page-audit.xlsx',51)
}finally{$w.Close($false);$x.Quit()}
