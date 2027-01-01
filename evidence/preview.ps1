$ErrorActionPreference='Stop'
$t=Get-Content evidence/compare.html -Raw -Encoding UTF8
$d=Get-Content evidence/final.json -Raw -Encoding UTF8 |ConvertFrom-Json
$d.PSObject.Properties.Remove('NZIL migration')
$j=$d|ConvertTo-Json -Depth 7 -Compress
$e=Get-Content evidence/edits.json -Raw -Encoding UTF8
$html=$t.Replace('__DATA__',$j.Replace('</','<\/')).Replace('__EDITS__',$e.Replace('</','<\/'))
$test=@'
try{
let n=0
for(let i of order){
show(i)
if(panel.querySelectorAll('section').length!==(i===19?7:4))throw Error('section '+i)
if(i!==19&&!panel.innerText.includes(pages[i][2]))throw Error('title '+i)
let c=panel.querySelector('input');c.click();if(!panel.querySelector('.done'))throw Error('check');c.click()
if(document.body.scrollWidth>window.innerWidth+1)throw Error('width '+i)
n++
}
show(17);document.title='PASS '+n
}catch(e){document.title='FAIL '+e}
'@
$html.Replace('</script>',"$test</script>")|Set-Content evidence/check.html -Encoding UTF8
foreach($size in '1366,900','390,844'){
$browser='C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe'
$u=([uri](Resolve-Path evidence/check.html).Path).AbsoluteUri
$profile=Join-Path $env:TEMP ('seo-check-'+[guid]::NewGuid())
$proc=Start-Process -FilePath $browser -WindowStyle Hidden -ArgumentList @('--headless','--disable-gpu','--no-first-run','--disable-background-networking',"--window-size=$size","--user-data-dir=$profile",'--dump-dom',$u) -RedirectStandardOutput 'evidence/dom.txt' -RedirectStandardError 'evidence/edge-log.txt' -PassThru
$proc.WaitForExit(9000)
$h=Get-Content evidence/dom.txt -Raw
[regex]::Match($h,'<title>.*?</title>').Value
if(!$h.Contains('PASS 20</title>')){throw 'Check failed'}
}
if(!(Test-Path evidence/SEO-edits-original.html)){Copy-Item SEO-edits.html evidence/SEO-edits-original.html}
$html|Set-Content SEO-edits.html -Encoding UTF8
