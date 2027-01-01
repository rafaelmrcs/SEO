Set-Location $PSScriptRoot
function PlainText($s){([net.webutility]::HtmlDecode(($s -replace '<[^>]+>',' ')) -replace '\s+',' ').Trim()}
function HeadingText($tag){([regex]::Matches($h,"(?is)<$tag\b[^>]*>(.*?)</$tag>") | ForEach-Object {PlainText $_.Groups[1].Value}) -join ' / '}
$urls=@(Get-Content urls.txt)+@('https://geminos.store/','https://fetchedco.com.au/')
$pages=for($i=0;$i -lt $urls.Count;$i++){
$f=if($i -eq 95){'geminos.store'}elseif($i -eq 96){'fetchedco.com.au'}else{"$i"}
$h=(Get-Content "$f.html" -Raw -Encoding UTF8) -replace '(?is)<(script|style)\b.*?</\1>',''
$meta=@{}
foreach($m in [regex]::Matches($h,'(?is)<(?:meta|link)\s[^>]*>')){
if($m.Value -match '(?:name|rel)="(description|canonical|robots)"'){$key=$Matches[1];if($m.Value -match '(?:content|href)="([^"]*)"'){$meta[$key]=[net.webutility]::HtmlDecode($Matches[1])}}}
$links=([regex]::Matches($h,'(?i)<a\b[^>]*?\bhref="([^"]+)"')|ForEach-Object {$_.Groups[1].Value}|Sort-Object -Unique)
$imgs=[regex]::Matches($h,'(?is)<img\b[^>]*>')
if($i -ge 88){PlainText $h | Set-Content "$i.txt" -Encoding UTF8}
[pscustomobject]@{id=$i;url=$urls[$i];title=HeadingText 'title';description=$meta.description;h1=HeadingText 'h1';h2=HeadingText 'h2';canonical=$meta.canonical;robots=$meta.robots;links=$links -join ' ';images=$imgs.Count;empty=@($imgs|Where-Object {$_.Value -notmatch 'alt="[^"]+"'}).Count}
}
$pages | Export-Csv audit.csv -Encoding UTF8 -NoTypeInformation
