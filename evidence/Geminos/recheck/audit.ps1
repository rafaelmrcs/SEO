$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
function plain($s){([net.webutility]::HtmlDecode(($s -replace '<[^>]*>',' ')) -replace '\s+',' ').Trim()}
function cap($s,$p){[net.webutility]::HtmlDecode([regex]::Match($s,$p,'IgnoreCase,Singleline').Groups[1].Value)}
$u=Get-Content pages.txt
$rows=foreach($i in 0..16){
$filename="$i.html"
if(Test-Path "$i.final.html"){$filename="$i.final.html"}
$raw=Get-Content $filename -Encoding UTF8 -Raw
$h=$raw -replace '(?is)<!--.*?-->|<(style|script|svg|noscript|template)\b.*?</\1>',''
$main=[regex]::Match($h,'(?is)<main\b[^>]*>(.*?)</main>').Groups[1].Value
if($i -ge 9){$main=[regex]::Match($main,'(?is)<article\b[^>]*>(.*?)</article>').Groups[1].Value}
$text=plain $main
$text | Set-Content "$i.txt" -Encoding UTF8
$ln=@([regex]::Matches($main,'(?is)<a\b[^>]*?\bhref="([^"]+)"')|ForEach-Object {[net.webutility]::HtmlDecode($_.Groups[1].Value) -replace '^https://geminos.store',''}|Sort-Object -Unique)
$author=cap $raw '"author":\s*\{[^}]*?"name":"([^"]+)"'
$canonical=cap $h '<link[^>]*?rel="canonical"[^>]*?href="([^"]+)"'
[pscustomobject]@{ID=$i;URL=$u[$i];Status=if($raw -match '(<html|<!doctype)'){200}else{429};Title=plain (cap $h '<title>(.*?)</title>');Description=cap $h '<meta[^>]*name="description"[^>]*content="([^"]*)"';H1=([regex]::Matches($main,'(?is)<h1\b[^>]*>(.*?)</h1>')|ForEach-Object {plain $_.Groups[1].Value}) -join ' / ';Canonical=$canonical;Robots=cap $h '<meta[^>]*name="robots"[^>]*content="([^"]*)"';Author=$author;Byline=if($author){$text.Contains($author)};Words=$text.Split(' ').Count;Sources=($ln|Where-Object {$_ -match '^https?://'}) -join ' ';Internal=($ln|Where-Object {$_ -match '^/'}) -join ' ';Updated=cap $raw '"dateModified":"([^"]+)"';Schema=([regex]::Matches($raw,'"@type":\s*"([^"]+)"')|ForEach-Object {$_.Groups[1].Value}|Sort-Object -Unique) -join ', '}
}
$rows|Export-Csv crawl.csv -NoTypeInformation -Encoding UTF8
foreach($r in $rows){"$($r.ID) $($r.Words) $($r.Robots) $($r.Author) $($r.Byline) $($r.H1.Substring(0,[math]::Min(56,$r.H1.Length))) "+($r.Sources -replace 'https://([^/]+)[^ ]*','$1')}

