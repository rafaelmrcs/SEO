$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
$html=(Get-Content comparison-template.html -Encoding UTF8 -Raw).Replace('__DATA__',(Get-Content comparison-data.json -Encoding UTF8 -Raw))
$test=@'
try{
let n=0,paired=0
if(current.id!=='VIS-016')throw Error('wrong initial page')
for(let p of pages){
mode=0;select(p);let [a,b]=parts(p)
if(a.count&&b.count)paired++
if(p.id==='VIS-016'&&(!a.qs.length||!b.count))throw Error('no comparison')
for(mode=1;mode<5;mode++){render();if(cols.children.length!==2||document.body.scrollWidth>innerWidth+2)throw Error('width '+p.id+' '+mode)}
n++}
mode=0;select(pages.find(p=>p.id==='VIS-016'));let [a,b]=parts(current)
let blob; URL.createObjectURL=b=>{blob=b;return 'blob:comparison-test'};HTMLAnchorElement.prototype.click=function(){};document.querySelector('#export').click();if(!blob||blob.size<10000)throw Error('export')
document.title='PASS '+n+' '+paired+' '+a.count+' '+b.count+' '+a.qs.length+' '+a.links.size+' '+b.links.size
}catch(e){document.title='FAIL '+e}
'@
$html.Replace('</script>',"$test</script>")|Set-Content compare-test.html -Encoding UTF8
foreach($size in '1366,900','390,844'){
$browser='C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe'
$u=([uri](Resolve-Path compare-test.html).Path).AbsoluteUri
$profile=Join-Path $env:TEMP ('nzil-check-'+[guid]::NewGuid())
$proc=Start-Process -FilePath $browser -WindowStyle Hidden -ArgumentList @('--headless','--disable-gpu','--no-first-run','--disable-background-networking',"--window-size=$size","--user-data-dir=$profile",'--dump-dom',$u) -RedirectStandardOutput 'compare-dom.txt' -RedirectStandardError 'compare-log.txt' -PassThru
$proc.WaitForExit(30000)
$h=Get-Content compare-dom.txt -Raw
[regex]::Match($h,'<title>.*?</title>').Value
if(!$h.Contains('PASS 90 86')){throw 'Check failed'}
}
$html|Set-Content ../../NZIL-side-by-side.html -Encoding UTF8
$gallery=Get-Content ../../GHL-page-previews.html -Raw -Encoding UTF8
if(!$gallery.Contains('NZIL-side-by-side.html')){
$updated=[regex]::Replace($gallery,'<span>([^<]*)</span><strong>[^<]*</strong><a href="https://visas.nzil.co.nz/preview/[^"]+"[^>]*>[^<]+</a>',{param($m)
$id=$m.Groups[1].Value
if($id -eq 'No tracker ID'){$id='STA-012'}
$m.Value+'<a style="display:block;margin:8px 0;color:#096351;font-weight:bold" target="_blank" rel="noopener" href="NZIL-side-by-side.html#'+$id+'">Compare with Webflow ↗</a>'
})
if(([regex]::Matches($updated,'Compare with Webflow')).Count -ne 87){throw 'Gallery count'}
Copy-Item ../../GHL-page-previews.html gallery-before-comparison.html
$updated|Set-Content ../../GHL-page-previews.html -Encoding UTF8
}

