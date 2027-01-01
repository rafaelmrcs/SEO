$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
$d=Get-Content ../comparison-data.json -Raw -Encoding UTF8|ConvertFrom-Json
$a=Get-Content data.json -Raw -Encoding UTF8|ConvertFrom-Json
$data=foreach($v in $a){
$p=$d|Where-Object id -eq $v.id
$p.action=$v.result+' · '+$v.action
$p|Add-Member -NotePropertyMembers @{result=$v.result;cdn=$v.cdn;player=$v.player}
$p
}
$template=Get-Content ../comparison-template.html -Raw -Encoding UTF8
$template=$template.Replace('All pages</option>','All pages</option><option>Resolve</option><option>Protect</option><option>Redirect</option><option>Keep</option>').Replace('p.risk===f','p.result===f||p.risk===f').Replace(' of 90 reviewed',' of 87 reviewed')
$template=$template.Replace('<main><details','<main><div class="bar" id="groups"></div><p class="muted">1 January 2027 · Keep the approved layout. Resolve specific issues first, protect valuable content, test redirects, then verify remaining pages. Live GHL previews were restricted. The comparison uses saved Webflow text and local GHL drafts.</p><details')
$template=$template.Replace('<div id="notice"','<p class="muted" id="media"></p><div id="notice"')
$template=$template.Replace('current=p;pick.value=p.id;',@'
current=p;pick.value=p.id;
$('#media').textContent=p.player+' · '+p.cdn+' Webflow-hosted files detected in this draft. Verify hosting before retiring Webflow.'
$('#action').classList.toggle('warn',p.result==='Resolve');
'@)
$template=$template.Replace('current=pages.find(p=>p.id===location.hash.slice(1))',@'
for(let group of ['All pages','Resolve','Protect','Redirect','Keep']){
let n=pages.filter(p=>group==='All pages'||p.result===group).length,b=el($('#groups'),'button',group+' · '+n)
b.onclick=()=>{$('#search').value='';$('#filter').value=group;filter()}
}
current=pages.find(p=>p.id===location.hash.slice(1))
'@)
$template=$template.Replace("||pages.find(p=>p.id==='VIS-016')","||pages.find(p=>p.id==='WEB-003')").Replace("['Page ID','Page','Original URL'","['Page ID','Page','Decision','Recommendation','Original URL'").Replace('lines.push([p.id,p.name,p.old','lines.push([p.id,p.name,p.result,p.action,p.old')
$template=$template.Replace('Start with General Visitor Visa.','Start with Resolve for the 15 items requiring a decision.').Replace('NZIL · Page comparison','NZIL · 87-page review')
$html=$template.Replace('__DATA__',(ConvertTo-Json -InputObject $data -Depth 5 -Compress).Replace('<','\u003c'))
$test=Get-Content ../test-comparison.ps1 -Raw -Encoding UTF8
$test=$test.Substring($test.IndexOf('$test=@'),$test.IndexOf('$gallery=')-$test.IndexOf('$test=@'))
$test=$test.Replace("current.id!=='VIS-016'","current.id!=='WEB-003'").Replace('PASS 90 86','PASS 87 86').Replace('../../NZIL-side-by-side.html','../../../NZIL-design-review.html').Replace('let blob;',"document.querySelectorAll('#groups button')[1].click();if(filtered.length!==15)throw Error('filter');let blob;")
. ([scriptblock]::Create($test))

