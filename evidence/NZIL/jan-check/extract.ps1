$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
$d=Get-Content ../comparison-data.json -Raw -Encoding UTF8|ConvertFrom-Json
$root="$HOME\OneDrive\Documents\NZIL\GHL"
$src=Get-Content ../build-compare.ps1 -Raw -Encoding UTF8
. ([scriptblock]::Create($src.Substring($src.IndexOf('function clean'),$src.IndexOf('$out=foreach')-$src.IndexOf('function clean'))))
function plain($t){([net.webutility]::HtmlDecode(($t -replace '<[^>]*>',' ')) -replace '\s+',' ').Trim()}
function heads($h,$tag){([regex]::Matches($h,"(?is)<$tag>(.*?)</$tag>")|ForEach-Object {plain $_.Groups[1].Value}|Where-Object {$_}) -join ' / '}
function paths($html){[regex]::Matches($html,'<a href="([^"]+)"')|ForEach-Object { $_.Groups[1].Value -replace '^https?://(?:www\.)?nzil.co.nz/','/' }|Where-Object {$_ -match '^/'}|Sort-Object -Unique}
$rows=foreach($g in Import-Csv gallery.csv){
$v=$d|Where-Object id -eq $g.ID
if(!$v -or $v.preview -ne $g.URL){throw $g.ID}
$id=$v.id
$h=Get-Content "$id.html" -Raw -Encoding UTF8
$title=plain ([regex]::Match($h,'(?is)<title>(.*?)</title>').Groups[1].Value)
$live=''
if($id -ne 'STA-012'){
$idx=$h.IndexOf('<h1')
if($idx -ge 0){$h=$h.Substring($idx)}
$live=clean ($h -replace '(?is)<(?:section|div) class="(?:footer-cta|footer)".*$','')
}
if($id -eq 'STA-001'){$raw=(Get-Content "$root\Home\1.html","$root\Home\2.html" -Raw -Encoding UTF8) -join ' '}
else{$raw=Get-Content "$root\Nonhome\Pages\$($v.file)" -Raw -Encoding UTF8}
$new=clean $raw
$oldlinks=@(paths $live);$links=@(paths $new)
$videos=([regex]::Matches(($raw -replace '(?s)<!--.*?-->',''),'vimeo.com/(?:video/)?(\d+)')|ForEach-Object {$_.Groups[1].Value}|Sort-Object -Unique) -join ', '
$oldqs=@([regex]::Matches($live,'(?is)<(h[1-6]|summary)>(.*?)</\1>')|ForEach-Object {plain $_.Groups[2].Value}|Where-Object {$_ -match '\?$'}|Sort-Object -Unique)
$txt=plain $new
$oldtxt=plain $live
$oldwc=if($live){$oldtxt.Split(' ').Count}else{0}
$newwc=$txt.Split(' ').Count
$test=if($id -eq 'STA-012'){'404'}else{'200'}
[pscustomobject]@{id=$id;name=$v.name;old=$v.old;http=$test;target=$v.target;preview=$g.URL;source=$v.file;title=$title;draftTitle=$v.newTitle;oldH1=heads $live 'h1';newH1=heads $new 'h1';oldH2=heads $live 'h2';newH2=heads $new 'h2';oldWords=$oldwc;draftWords=$newwc;questions=($oldqs -join ' / ');summaryCount=[regex]::Matches($new,'<summary>').Count;oldLinks=$oldlinks -join ' ';links=$links -join ' ';oldCount=$oldlinks.Count;newCount=$links.Count;vimeo=$videos;clicks=$v.clicks;organic=$v.organic;backlinks=$v.backlinks;move=$v.decision;excerpt=$txt.Substring(0,[math]::Min($txt.Length,350));oldExcerpt=$oldtxt.Substring(0,[math]::Min($oldtxt.Length,350))}
}
$rows|Export-Csv audit.csv -NoTypeInformation -Encoding UTF8
$rows|Where-Object {!$_.newH1 -or !$_.oldH1 -or $_.id -like 'WEB-*' -or $_.id -like 'STA-*'}|Format-Table id,oldWords,draftWords,oldCount,newCount,summaryCount,vimeo
$rows|Where-Object {$_.vimeo}|Measure-Object|Select-Object Count
$rows|Where-Object {$_.move -eq 'Proposed 301'}|Measure-Object|Select-Object Count

