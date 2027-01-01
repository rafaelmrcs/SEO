$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
$pg="$HOME\OneDrive\Documents\NZIL\GHL\Nonhome\Pages"
$payload=foreach($v in Import-Csv ../audit.csv -Encoding UTF8|Where-Object {$_.id -match '^(VIS|WEB|EMP)-'}){
$src=Get-Content "$pg\$($v.source)" -Raw -Encoding UTF8
[pscustomobject]@{id=$v.id;html=[string]$src}
}
$page=@'
<!doctype html><meta charset=utf-8><pre id="result"></pre><div id="tests"></div><script>
let items=__PAYLOAD__;
window.onmessage=e=>{if(e.data&&e.data.check==='nzil')document.getElementById('result').textContent+=JSON.stringify(e.data)+'\n'};
function run(id){
Object.defineProperty(HTMLIFrameElement.prototype,"src",{get(){return this.dataset.testsrc||""},set(v){this.dataset.testsrc=v}});
const get=s=>document.querySelector(s),send=(status,video='')=>parent.postMessage({check:'nzil',id,status,video},'*')
{
let play=get('.nzil-detail-video-play'),close=get('.nzil-detail-video-close');
if(!play)return send(get('.nzil-pause-button')?'Background controls':'No play control')
if(play.hidden||play.disabled)return send('Inactive')
play.click()
{
let f=get('iframe[data-testsrc*="vimeo.com"],iframe[data-testsrc*="youtube.com"]')
if(!f)return send('No embed created')
let u=f.src.split('?')[0]
if(close)close.click()
send(get('iframe[data-testsrc*="vimeo.com"],iframe[data-testsrc*="youtube.com"]')?'Embed still present':'Opened and closed',u)
}
}
}
for(let row of items){
let frame=document.createElement('iframe');frame.sandbox='allow-scripts'
frame.srcdoc='<meta http-equiv="Content-Security-Policy" content="default-src \'none\'; script-src \'unsafe-inline\'; style-src \'unsafe-inline\'; form-action \'none\'">'+row.html+'<script>window.addEventListener("DOMContentLoaded",()=>('+run.toString()+')("'+row.id+'"))<\/script>'
document.getElementById('tests').append(frame)
}
</script>
'@
$page.Replace('__PAYLOAD__',(($payload|ConvertTo-Json -Compress).Replace('<','\u003c')))|Set-Content harness.html -Encoding UTF8
$profile=Join-Path $env:TEMP ('nzil-media-'+[guid]::NewGuid())
$proc=Start-Process -FilePath 'C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe' -WindowStyle Hidden -ArgumentList @('--headless','--disable-gpu','--no-first-run','--disable-background-networking',"--user-data-dir=$profile",'--virtual-time-budget=6000','--dump-dom',([uri](Resolve-Path harness.html).Path).AbsoluteUri) -RedirectStandardOutput 'players-dom.txt' -RedirectStandardError 'players-log.txt' -PassThru
$proc.WaitForExit(17000)
$results=[regex]::Match((Get-Content players-dom.txt -Raw -Encoding UTF8),'(?s)<pre id="result">(.*?)</pre>').Groups[1].Value.Trim().Split([char]10)|ForEach-Object {$_|ConvertFrom-Json}
$results|Export-Csv players.csv -NoTypeInformation -Encoding UTF8
$results|Group-Object status|ForEach-Object {$_.Name+' '+$_.Count+' '+$_.Group.id}





