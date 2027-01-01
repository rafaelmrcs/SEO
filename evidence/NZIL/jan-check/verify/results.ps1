$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
$src=Get-Content ../../workbook.ps1 -Raw -Encoding UTF8
. ([scriptblock]::Create($src.Substring($src.IndexOf('function AddGrid'),$src.IndexOf("try{")-$src.IndexOf('function AddGrid'))))
$rows=Import-Csv ../audit.csv -Encoding UTF8
$mark=Import-Csv markup.csv -Encoding UTF8
$vid=Import-Csv players.csv
$d=Get-Content ../../comparison-data.json -Raw -Encoding UTF8|ConvertFrom-Json
$asset=Import-Csv assets.csv -Encoding UTF8
$stats=@();$movies=@();$tests=@();$outbound=@();$summary=@()
foreach($v in $rows){
$id=$v.id;$m=$mark|Where-Object id -eq $id;$p=$d|Where-Object id -eq $id;$media=$vid|Where-Object id -eq $id
$result=if($id -like 'PTR-*' -and !$v.vimeo){'No video required'}elseif($media.status -eq 'Opened and closed'){if($media.video.Split('/')[-1] -ne $v.vimeo){throw $id};'Local controls passed'}elseif($media.status){$media.status}else{'Outside control test'}
$meta=if($v.draftTitle -and $p.newDesc){'Draft pair found'}else{'Verify in GHL'}
$stats+=,@($id,$v.name,$meta,$v.draftTitle,$p.newDesc,$v.newH1,[double]$m.h1,[double]$m.imgs,[double]$m.altEmpty,$result,$media.video,$v.preview)
}
foreach($f in Get-ChildItem *.json){
$o=Get-Content $f.FullName -Raw -Encoding UTF8|ConvertFrom-Json
if(!$o.video_id -or $o.video_id -ne $f.BaseName){throw $f.Name}
$movies+=,@($f.BaseName,$o.title,[double]$o.duration,$o.author_name,(($rows|Where-Object {$_.vimeo -match $f.BaseName}).id -join ', '),'200')
}
foreach($line in Get-Content cdn.txt){$z=$line.Split(' ');$tests+=,@($z[2],$z[0],$z[1],(($asset|Where-Object url -ceq $z[2]).id -join ', '))}
$urls=Get-Content outbound.cfg|Where-Object {$_ -like 'url*'}|ForEach-Object {$_.Split('"')[1]}
foreach($line in Get-Content outbound.txt){$z=$line.Split(' ');$i=[int]$z[0];$outbound+=,@($urls[$i],$z[1],$z[2],$z[3])}
foreach($s in (Get-Content notes.txt -Encoding UTF8)){$summary+=,@($s.Split('|'))}
$x=New-Object -ComObject Excel.Application
$x.Visible=$false;$x.DisplayAlerts=$false;$x.ScreenUpdating=$false;$x.AutomationSecurity=3
$w=$x.Workbooks.Open((Resolve-Path ../../../../NZIL-87-page-audit.xlsx).Path,0,$true)
try{
$w.Worksheets.Item('Start here').Activate()
AddGrid 'Link responses' 'Requested URL|Final HTTP|Redirects|Final URL' @(70,15,14,65) $outbound
AddGrid 'CDN checks' 'Image URL|HTTP|Content type|Page IDs' @(84,14,21,52) $tests
AddGrid 'Vimeo checks' 'Video ID|Returned video title|Seconds|Provider account|Local page IDs|oEmbed HTTP' @(19,57,13,31,49,16) $movies
AddGrid 'Source checks' 'ID|Page|Metadata|Draft title|Draft description|Local H1|H1 count|Image tags|Empty alt|Edge control test|Embed requested in test|Preview' @(14,32,19,38,52,40,12,12,12,26,46,42) $stats
AddGrid 'Verified 1 Jan' 'Check|Evidence|Decision' @(27,52,73) $summary
$w.SaveAs((Resolve-Path ../../../..).Path+'\NZIL-verification.xlsx',51)
}finally{$w.Close($false);$x.Quit()}
