const guide=__GUIDE__
const marked=JSON.parse((()=>{try{return localStorage.getItem('geminosTasksV2')||'{}'}catch{return '{}'}})())
function how(p){
const a=guide[p.id],c=el('card'),steps=a.slice(2,-1),links=a.at(-1).split(',').map(n=>refs[+n])
let first=c.querySelector('section')
first.insertAdjacentHTML('beforebegin','<div class="path"><strong>'+esc(a[0])+'</strong><br>'+esc(a[1])+'</div>')
if(p.level==='P2')first.querySelector('b').textContent='Observed response · HTTP 429'
else first.insertAdjacentHTML('beforeend','<button id="findCopy">Copy search phrase</button>')
const cp=(b,t)=>{if(b)b.onclick=async()=>{let old=b.textContent;try{await navigator.clipboard.writeText(t);b.textContent='Copied';setTimeout(()=>b.textContent=old,1300)}catch{window.prompt('Copy this text',t)}}}
cp(el('findCopy'),p.find)
let h=first.nextElementSibling,body=h.nextSibling
body.remove();h.remove()
first.insertAdjacentHTML('afterend','<h3>Follow these steps</h3><div id="tasks"></div><details><summary>Why this change matters</summary><p>'+esc(p.fix)+'</p></details>')
steps.forEach((text,i)=>{
let item=document.createElement('label'),key=p.id+'-'+i
item.innerHTML='<input type="checkbox"><span><strong>'+(i+1)+'. </strong>'+esc(text)+'</span>'
let input=item.firstChild
input.checked=!!marked[key]
input.onchange=()=>{marked[key]=input.checked;try{localStorage.setItem('geminosTasksV2',JSON.stringify(marked))}catch{el('saveMsg').textContent='Browser storage unavailable. Use the workbook to save progress.'}}
el('tasks').append(item)
})
if(p.copy){
let draft=c.querySelector('.draft'),str=p.copy.replace(' · ','\n\n')
draft.querySelector('h3').textContent=p.id===13?'Optional opening · Review before use':'Suggested wording · Review before use'
draft.querySelector('p').textContent=str;cp(el('copy'),str)
}else{
first.parentElement.querySelector('#tasks').nextElementSibling.insertAdjacentHTML('afterend','<p class="path">'+(p.level==='P2'?'Check access first. No copy or URL change recommended.':'Use the verified author’s name. Do not invent a writer, medical reviewer or qualification.')+'</p>')
}
const sources=document.createElement('div')
sources.innerHTML='<h3>Sources and instructions</h3>'+links.map(([name,use,url])=>'<a href="'+esc(url)+'" target="_blank" rel="noopener">'+esc(name)+' ↗</a>').join(' &nbsp; · &nbsp; ')
c.append(sources)
let n=document.createElement('div');n.className='bar'
n.innerHTML='<button id="workCopy">Copy full checklist</button><button id="nextPage">Next page →</button>'
c.append(n)
cp(el('workCopy'),[p.page,p.url,a[0],a[1],'Find “'+p.find+'”',...steps.map((t,i)=>(i+1)+'. '+t),p.copy?'Draft for review\n'+p.copy.replace(' · ','\n\n'):'','Verify\n'+p.test,...links.map(r=>r[2])].filter(Boolean).join('\n\n'))
el('nextPage').onclick=()=>{let buttons=Array.from(el('list').children);buttons[(buttons.findIndex(b=>b.classList.contains('chosen'))+1)%buttons.length].click();c.scrollIntoView({block:'start'})}
}
document.querySelectorAll('[data-start]').forEach(b=>b.onclick=()=>{el('search').value='';el('filter').value='P0';active=pages.find(p=>p.id===+b.dataset.start);draw();el('card').scrollIntoView()})
