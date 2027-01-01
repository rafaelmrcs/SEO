$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
$e=Get-Content locations.json -Raw -Encoding UTF8|ConvertFrom-Json
$urls=Get-Content pages.txt -Encoding UTF8
$mg=Get-Content recheck/before-sources.html -Raw -Encoding UTF8
$count=0
foreach($row in $e){
$id=$row[0];$file=if($id -in 6,7){"$id.headers"}else{"$id.html"}
$a=((Get-Content "recheck/$file" -Raw -Encoding UTF8) -replace '\r\n?',"`n").Split([char]10)
$excerpts=''
foreach($v in $row[3]){
$t=$a[($v[0]-1)]
$txt=([net.webutility]::HtmlDecode(($t -replace '<[^>]+>',' ')) -replace '\s+',' ').Trim()
if(!$txt.Contains($v[1]) -and !$t.Contains($v[1])){throw "$id $($v[0])"}
$count++
$excerpts+='<li>Line '+$v[0]+' · '+[net.webutility]::HtmlEncode($v[1])+'</li>'
}
$pos=$mg.IndexOf('href="'+$urls[$id]+'"')
if($pos -lt 0){throw "URL $id"}
$pos=$mg.IndexOf('</small>',$pos)+8
$lines=($row[3]|ForEach-Object {$_[0]}|Select-Object -Unique) -join ', '
$loc='<div class="locator"><b>'+[net.webutility]::HtmlEncode($row[1])+'</b><br>'+[net.webutility]::HtmlEncode($row[2])+'<div class="lineRef">'+$file+' · L'+$lines+'</div><details><summary>View excerpts</summary><ul>'+$excerpts+'</ul></details></div>'
$mg=$mg.Insert($pos,$loc)
}
"$count excerpts verified"
$mg=$mg.Replace('</style>',@'
.locator{font-size:13px;line-height:1.45;margin-top:10px;color:#385c5b}
.locator .lineRef{font-size:12px;color:#536765;margin-top:4px}
.locator summary{color:#096350;cursor:pointer;text-decoration:underline}
.locator ul{padding-left:15px}
@media screen and (min-width:721px){.fields{grid-template-columns:27fr 32fr 41fr}}
@media print{.locator details{display:none}.locator{font:8.25pt/1.22 Arial,sans-serif;margin-top:5px}.locator .lineRef{font:7.4pt/1.2 Arial,sans-serif}.fields{grid-template-columns:30fr 31fr 39fr;padding:6px 0;font-size:9.3pt;line-height:1.28}.row small{display:none}.locator{margin-top:3px}.locator b{display:inline}.locator b+br{display:none}.locator b:after{content:" / "}.sheet h3{font-size:12pt;margin-top:10px}.sheet .muted{font-size:8.5pt}.refs a{margin-bottom:2px}.labels{font-size:8pt}.sheet h2{font-size:21pt}.sheet .eyebrow{margin-top:10px}.sheet footer{margin-top:10px}}
</style>
'@)
$mg=$mg.Replace('Storefront page</div>','Page and source</div>').Replace('What we found</div>','What we found</div>')
$mg=$mg.Replace('The supplied 28-day report','The December Search Console export in the supplied 28-day report')
$mg=$mg.Replace('The December Search Console export in the supplied 28-day report','The supplied December Search Console report covers 28 days and')
$mg=$mg.Replace('<p><b>Status</b>', '<p class="muted"><b>How to trace a finding.</b> Click the page name. The first column identifies the section or code field. File and line references (L) refer to the 1 January crawl with normalised line breaks. Source HTML can include collapsed or hidden text. Metadata progress uses the 31 December and 1 January snapshots.</p><p><b>Status</b>')
$mg=$mg.Replace('A featured review mentions three capsules while the directions list five.', 'A featured review mentions three capsules while “How to Take SereniQ?” lists five. See the testimonial and “One Bottle. Six Better Mornings.” banner further down.')
$mg=$mg.Replace('The public article says','The public article says')
$mg=$mg.Replace('from the same','from the same')
$mg=$mg.Replace('The first column identifies','The page column identifies')
$mg=$mg.Replace('the main content links to no study report','no study report was linked in the main content')
$mg|Set-Content ../../Geminos-management-review.html -Encoding UTF8
$ev=Get-Content locations.json -Raw -Encoding UTF8
$js=(Get-Content source-panel.js -Raw -Encoding UTF8).Replace('__EVIDENCE__',$ev)
$css=Get-Content source-style.css -Raw -Encoding UTF8
$before='If it is in Products → SereniQ → Description, edit it there instead.'
$after='Select Product information → SereniQ Supplement Benefits. Check the collapsible row and any connected metafield. The public description feed did not contain this wording.'
foreach($key in 'design','how','guide'){
$src=Get-Content "recheck/before-$key.$(if($key -eq 'how'){'js'}else{'html'})" -Raw -Encoding UTF8
if($key -ne 'how'){$src=$src.Replace('</style>',($css+"`n</style>")).Replace('December Search Console baseline · 28 days','Source · December Search Console report · 28 days').Replace('The numbers above come from the earlier December report.', 'The numbers above come from the earlier December report. Each page below identifies where the wording was found in the 1 January crawl.')}
if($key -ne 'design'){$src=$src.Replace('function how(p){',($js+"`nfunction how(p){")).Replace("if(p.level==='P2')first","sourcePanel(p,first)`nif(p.level==='P2')first").Replace('p.page,p.url,a[0],a[1]',"p.page,p.url,evidenceRows.find(r=>r[0]===p.id).slice(1,3).join(' · '),a[0],a[1]").Replace($before,$after)}
$dest=@{guide='../../Geminos-YMYL-review.html';design='design.html';how='how.js'}[$key]
$src|Set-Content $dest -Encoding UTF8
}
$steps=Get-Content steps.txt -Raw -Encoding UTF8;$steps.Replace($before,$after)|Set-Content steps.txt -Encoding UTF8
$root=(Resolve-Path ../..).Path
$profile=Join-Path $env:TEMP ('gemrefs-'+[guid]::NewGuid())
Start-Process -WindowStyle Hidden -FilePath 'C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe' -ArgumentList @('--headless','--disable-gpu','--no-first-run','--disable-background-networking',('--user-data-dir='+$profile),'--no-pdf-header-footer',"--print-to-pdf=$root/Geminos-management-review.pdf",([uri](Resolve-Path ../../Geminos-management-review.html).Path).AbsoluteUri) -Wait
& 'C:/Program Files/Git/ucrt64/bin/pdftotext.exe' -layout ../../Geminos-management-review.pdf recheck/sourced.txt
(Get-Content recheck/sourced.txt -Raw -Encoding UTF8).Split([char]12)|Where-Object {$_.Trim()}|ForEach-Object {$_.Length;$_.Trim().Split([char]10)[-1]}
