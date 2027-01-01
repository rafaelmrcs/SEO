$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
$file='../../../../NZIL-design-review.html'
if(!(Test-Path original-review.html)){Copy-Item $file original-review.html}
$html=Get-Content original-review.html -Raw -Encoding UTF8
$media=Import-Csv players.csv
$r=Import-Csv ../audit.csv -Encoding UTF8
$facts=@{}
foreach($a in Import-Csv markup.csv){
$id=$a.id
$vid=($r|Where-Object id -eq $id).vimeo
$dup=$false
foreach($n in ($vid -split ', ')){if($n -and @($r|Where-Object {$_.vimeo -match $n}).Count -gt 1){$dup=$true}}
$status=($media|Where-Object id -eq $id).status
if($id -like 'PTR-*' -and !$vid){$status='No video required'}
if($status -eq 'Opened and closed'){$status='Local controls passed'}
$facts[$id]=@{altEmpty=$a.altEmpty;imgs=$a.imgs;h1=$a.h1;status=$status;vimeo=$vid;shared=$dup}
}
$html=[regex]::Replace($html,'("video":"False","result":"[^"]+","player":")No Vimeo ID detected. Check intended media.', '$1No video in this draft')
$html=[regex]::Replace($html,'("id":"PTR-00[1-8]"(?:(?!\{"id":).)*?"player":")No video in this draft','$1No video required')
$start=$html.IndexOf('const pages=[')+'const pages='.Length
$end=$html.IndexOf(', $=s=>document.querySelector',$start)
$records=$html.Substring($start,$end-$start)|ConvertFrom-Json
foreach($p in $records){
if($p.id -eq 'STA-004'){$p.action=$p.action.Replace('six old fragment IDs','seven old fragment IDs across six categories')}
if($p.id -eq 'WEB-003'){$p.result='Pending';$p.player='Awaiting production';$p.action='Pending · Wait for the new webinar recording. Set the approved URL on #wb-player and test Play, audio, captions and Close.'}
if($p.id -eq 'STA-006'){$p.result='Pending';$p.player='Three videos awaiting production';$p.action='Pending · Three videos are in production. Preserve the written guide links and hide placeholders before launch. Test playback when recordings are ready.'}
if($p.id -eq 'VIS-021'){$p.result='Keep'
$p.newHtml=$p.newHtml.Replace('https://www.immigration.govt.nz/opsmanual/30955.htm">Official guidance','https://www.immigration.govt.nz/about-us/immigration-policy-and-law/special-directions/">Special directions')
$p.action='Keep · Reported updated in GHL. Special directions returned HTTP 200. Test the published link after cutover.'
}
if($p.id -in 'VIS-011','VIS-012'){
$p.action="Fixed in GHL per site editor. Check the canonical at launch against $($p.target). The saved preview link is outdated."
$p.preview=''
$p.result='Protect'
}
if($p.id -like 'PTR-*' -and $p.id -ne 'PTR-006'){$p.result='Keep';$p.action=$p.action.Replace('Resolve ·','Keep ·')
$p.newHtml=$p.newHtml.Replace('href="/our-partners"','href="/about#nzil-partners"')
$p.action=$p.action.Replace('The All partners link targets /our-partners, currently 404. Use /about#nzil-partners if no directory will launch.', 'Reported updated in GHL. The local All partners link targets /about#nzil-partners. Test it after cutover.')
}}
$html=$html.Substring(0,$start)+(ConvertTo-Json -InputObject @($records | ForEach-Object { $_ }) -Depth 8 -Compress).Replace('<','\u003c')+$html.Substring($end)
$html=$html -replace "'VIS-011':'This GHL link[^']*','VIS-012':'This GHL link[^']*',",''
$dir=Get-Content directory.html -Raw -Encoding UTF8
$js=(Get-Content directory.js -Raw -Encoding UTF8).Replace('__FACTS__',($facts|ConvertTo-Json -Compress))
$html=$html.Replace('NZIL · 87-page review','NZIL · SEO verification directory').Replace('<button id="export">','<a href="NZIL-verification.xlsx" download>Workbook ↓</a><button id="export">').Replace('<main>',$dir+'<main hidden><button id="back">← Back to directory</button>').Replace('<div id="action"','<div id="facts"></div><div id="action"')
$html=$html.Replace('current=p;pick.value=p.id;',@'
current=p;pick.value=p.id;
let f=facts[p.id],badges=$('#facts');badges.replaceChildren()
for(let text of ['H1 × '+f.h1,p.newTitle&&p.newDesc?'Draft metadata found':'Check metadata in GHL',f.altEmpty+' of '+f.imgs+' images with empty alt',f.status||'Controls not tested'])el(badges,'span',text,'pill '+(text.includes('Check')||text==='Inactive'?'Review':'Pending'))
'@)
$html=$html.Substring(0,$html.LastIndexOf('current=pages.find(p=>p.id===location.hash.slice(1))'))+$js
$test=@'
try{
function assert(x,msg){if(!x)throw Error(msg)}
assert(!dir.hidden&&viewer.hidden,'home');assert(ids['VIS-021'].result==='Keep'&&$('#liveRows').children.length===9,'launch')
assert(ids['VIS-021'].newHtml.includes($('#inzTarget').href+String.fromCharCode(34)+'>Special directions')&&!ids['VIS-021'].newHtml.includes('30955.htm'),'VIS-021 link')
assert($('#partnerShortcuts').children.length===7&&$('#partnerTarget').textContent==='/about#nzil-partners','partners')
assert($('#inzTarget').href===$('#inzTarget').textContent&&dir.querySelectorAll('[data-copy]').length===2,'destinations')
assert(ids['WEB-003'].result==='Pending'&&ids['STA-006'].result==='Pending','production')
for(const p of pages){
if(['VIS-011','VIS-012'].includes(p.id))assert(!warn(p)&&!p.preview&&p.result==='Protect',p.id)
if(buckets['Partner links'](p))assert(p.newHtml.includes('href="/about#nzil-partners"')&&!p.newHtml.includes('href="/our-partners"')&&p.result==='Keep'&&p.action.includes('Reported updated in GHL'),p.id)
}
assert($('#issueRows').children.length===3&&$('#resultRows').children.length===13,'tables')
for(let [k,n] of Object.entries({'All pages':87,'Metadata':20,'Metadata found':67,'Webflow files':82,'Partner links':7,'Visa pages':21,'Visa players':15,'Webinars':6,'Redirect':18})){
group(k);assert($('#pageRows').children.length===n+1,k)}
group('Partner links');assert(($('#pageRows').textContent.match(/Updated All partners/g)||[]).length===7,'partner actions')
for(let p of pages.filter(p=>p.id.startsWith('PTR-'))){goPage(p);assert($('#media').textContent.includes('No video required')&&$('#facts').textContent.includes('No video required'),p.id);back()}
group('All pages');term.value='WEB-003';listRows();$('#pageRows .open').click()
assert(current.id==='WEB-003'&&!viewer.hidden&&dir.hidden,'review')
$('#back').click();assert(!dir.hidden&&viewer.hidden&&term.value==='WEB-003','back')
for(let tabid of ['issues','pages','results','improve','live']){showTab(tabid,false);assert(document.body.scrollWidth<=innerWidth+1,tabid+' overflow')}
group('All pages')
for(let p of pages){goPage(p);assert($('#title').textContent===p.name&&$('#facts').children.length===4,p.id);back()}
let blob; URL.createObjectURL=b=>{blob=b;return 'blob:comparison-test'};HTMLAnchorElement.prototype.click=function(){};document.querySelector('#export').click();if(!blob||blob.size<10000)throw Error('export')
document.title='PASS 87'
}catch(e){document.title='FAIL '+e}
'@
($html+"`n"+$test+'</script></html>')|Set-Content directory-test.html -Encoding UTF8
foreach($size in '1366,900','390,844'){
$profile=Join-Path $env:TEMP ('nzil-dir-'+[guid]::NewGuid())
$proc=Start-Process -FilePath 'C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe' -WindowStyle Hidden -ArgumentList @('--headless','--disable-gpu','--no-first-run','--disable-background-networking',('--window-size='+$size),('--user-data-dir='+$profile),'--dump-dom',([uri](Resolve-Path directory-test.html).Path).AbsoluteUri) -RedirectStandardOutput 'dir-dom.txt' -RedirectStandardError 'dir-log.txt' -PassThru
$proc.WaitForExit(30000)
$h=Get-Content dir-dom.txt -Raw
[regex]::Match($h,'<title>.*?</title>').Value
if(!$h.Contains('PASS 87</title>')){throw 'Check failed'}
}
($html+'</script></html>')|Set-Content $file -Encoding UTF8