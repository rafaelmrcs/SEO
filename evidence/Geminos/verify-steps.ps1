$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
$test=@'
try{
let count=0, copied='';
function check(v,m){if(!v)throw Error(m)}
Object.defineProperty(navigator,'clipboard',{value:{writeText:t=>{copied=t;return Promise.resolve()}}})
for(let p of pages){
active=p;draw();check(document.querySelectorAll('.trace li').length>0,'sources');document.querySelector('.trace details').open=true
check(el('tasks').children.length>=2&&el('card').textContent.includes(p.test),p.id)
check(el('card').querySelectorAll('a').length>=2,'references')
check(document.body.scrollWidth<=innerWidth+1,'width '+p.id)
el('workCopy').click();check(copied.includes(p.url)&&copied.includes(p.test),'copy')
if(p.copy){el('copy').click();check(copied===p.copy.replace(' · ','\n\n'),'draft '+p.id)}
count+=el('tasks').children.length
}
for(let button of document.querySelectorAll('[data-start]')){button.click();check(active.id===+button.dataset.start&&el('list').children.length===6,'start')}
el('tasks').firstChild.firstChild.click();draw();check(el('tasks').firstChild.firstChild.checked,'checkbox')
el('nextPage').click();check(active.id===1,'next')
document.title='PASS '+pages.length+' pages '+count+' steps'
}catch(e){document.title='FAIL '+e}
'@
$h=Get-Content ../../Geminos-YMYL-review.html -Raw -Encoding UTF8
$h.Replace('</script>',"`n"+$test+'</script>')|Set-Content recheck/test.html -Encoding UTF8
foreach($size in '1366,900','390,844'){
$profile=Join-Path $env:TEMP ('geminos-test-'+[guid]::NewGuid())
Start-Process -WindowStyle Hidden -FilePath 'C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe' -ArgumentList @('--headless','--disable-gpu','--no-first-run','--disable-background-networking',('--window-size='+$size),('--user-data-dir='+$profile),'--dump-dom',([uri](Resolve-Path recheck/test.html).Path).AbsoluteUri) -RedirectStandardOutput 'recheck/dom.txt' -RedirectStandardError 'recheck/log.txt' -Wait
[regex]::Match((Get-Content recheck/dom.txt -Raw),'<title>.*?</title>').Value
}
Add-Type -AssemblyName System.IO.Compression.FileSystem
$z=[IO.Compression.ZipFile]::OpenRead((Resolve-Path ../../Geminos-December-follow-up.xlsx).Path)
foreach($i in 2,4){$r=[IO.StreamReader]::new($z.GetEntry("xl/worksheets/sheet$i.xml").Open());$xml=$r.ReadToEnd();$r.Close();[regex]::Match($xml,'<dimension[^>]+>').Value;[regex]::Matches($xml,'<f[ >]').Count};$z.Dispose()
