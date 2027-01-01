$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
$pg="$HOME\OneDrive\Documents\NZIL\GHL"
$gallery=Get-Content ../../GHL-page-previews.html -Raw -Encoding UTF8
$g=@{}
foreach($m in [regex]::Matches($gallery,'<span>([^<]*)</span><strong>([^<]*)</strong><a href="(https://visas.nzil.co.nz/preview/[^"]+)"')){
$key=$m.Groups[1].Value
if($key -eq 'No tracker ID'){$key='STA-012'}
$g[$key]=$m.Groups[3].Value
}
if($g.Count -ne 87){throw 'Gallery check'}
$old=(Import-Csv ../audit.csv -Encoding UTF8)[0..87]
$sf=Import-Csv "$HOME\Downloads\01 - Internal HTML.csv" -Encoding UTF8
$links=Import-Csv "$HOME\Downloads\nzil.co.nz-Top target pages-2027-01-01.csv"
$records=Import-Csv records.csv -Encoding UTF8
$records+=[pscustomobject]@{ID='STA-012';Name='Customer Success Stories';Risk='High';Decision='New hub';File='customer-success-stories.html';Target='https://www.nzil.co.nz/customer-success-stories';Action='Check that all moved stories can be reached from the new hub. Confirm the final path.'}
function clean([string]$h){
$h=$h -replace '(?is)<!--.*?-->|<(script|style|svg|noscript|template)\b.*?</\1>',' '
$h=$h -replace '(?is)<(img|video|source|audio|iframe|embed|link|meta|input|button|object)\b[^>]*>',' '
$h=$h -replace '(?is)<(h[1-6]|p|li|div|section|article|br|ul|ol|blockquote|td|tr|span|main|strong|summary)\b[^>]*>','<$1>'
$h=$h -replace '(?is)<a\b[^>]*?\bhref="([^"]*)"[^>]*>','<a href="$1">'
$h=$h -replace '(?is)<(?!/?(?:h[1-6]|p|li|div|section|article|br|ul|ol|blockquote|td|tr|span|main|strong|summary)>|a href="[^"]*">|/a>)[^>]*>',' '
return ($h -replace '\s+',' ').Trim()
}
$out=foreach($v in $records){
$o=$old|Where-Object {$_.url.TrimEnd('/') -eq ([string]$v.Existing).TrimEnd('/')}|Select-Object -First 1
$s=$sf|Where-Object {$_.Address -ceq $v.Existing}|Select-Object -First 1
$oldHtml='';$newHtml=''
if($o){
$oldHtml=Get-Content "../$($o.id).html" -Raw -Encoding UTF8
if($o.id -eq '2'){$oldHtml=$oldHtml.Substring($oldHtml.IndexOf('<section class="bac-form">'))}
else{$idx=$oldHtml.IndexOf('<h1');if($idx -gt 0){$oldHtml=$oldHtml.Substring($idx)}}
$oldHtml=$oldHtml -replace '(?is)<(?:section|div) class="(?:footer-cta|footer)".*$',''
}
if($v.ID -eq 'STA-001'){$newHtml=(Get-Content "$pg\Home\1.html","$pg\Home\2.html" -Raw -Encoding UTF8) -join ' '}
elseif($v.File){$newHtml=Get-Content "$pg\Nonhome\Pages\$($v.File)" -Raw -Encoding UTF8}
[pscustomobject]@{id=$v.ID;name=$v.Name;old=$v.Existing;target=$v.Target;preview=$g[$v.ID];risk=$v.Risk;decision=$v.Decision;action=$v.Action;clicks=$v.Clicks;organic=$v.Organic;backlinks=($links|Where-Object {$_.'Target page' -ceq $v.Existing}).'Incoming links';oldHtml=clean $oldHtml;newHtml=clean $newHtml;oldTitle=$v.OldTitle;newTitle=$v.NewTitle;oldDesc=$v.OldDescription;newDesc=$v.NewDescription;canonical=$v.Canonical;words=$s.'Word Count';indexable=$s.Indexability;file=$v.File;video=$v.Video}
}
if($out.Count -ne 90){throw 'Inventory count'}
$json=ConvertTo-Json -InputObject $out -Depth 4 -Compress
$json.Replace('<','\u003c')|Set-Content comparison-data.json -Encoding UTF8
"Saved $($json.Length) characters"
$out|Where-Object {!$_.oldHtml -or !$_.newHtml}|Select-Object id,name

