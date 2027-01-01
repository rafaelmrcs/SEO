const facts=__FACTS__, dir=$('#directory'),viewer=$('main'), scopes=$('#scope'),cat=$('#category'),term=$('#lookup')
const buckets={'All pages':()=>true,'Resolve':p=>p.result==='Resolve','Protect':p=>p.result==='Protect','Keep':p=>p.result==='Keep','Redirect':p=>p.result==='Redirect','Metadata':p=>!p.newTitle||!p.newDesc,'Metadata found':p=>p.newTitle&&p.newDesc,'Empty alt':p=>+facts[p.id].altEmpty>0,'Webflow files':p=>+p.cdn>0,'Partner links':p=>p.id.startsWith('PTR')&&p.id!=='PTR-006','Visa pages':p=>p.id.startsWith('VIS'),'Visa players':p=>p.id.startsWith('VIS')&&facts[p.id].status==='Local controls passed','Webinars':p=>p.id.startsWith('WEB'),'Media':p=>facts[p.id].vimeo,'Shared recordings':p=>facts[p.id].shared,'Needs changes':p=>reviews[p.id]?.state==='Needs changes','Needs verification':p=>reviews[p.id]?.state==='Needs verification','Reviewed':p=>reviews[p.id]?.state==='Reviewed','Not reviewed':p=>!reviews[p.id]||reviews[p.id].state==='Not reviewed'}
const categories={'':'All page types',STA:'Main pages',VIS:'Visas',WEB:'Webinars',PTR:'Partners',EMP:'Employers',TEAM:'Team',INF:'Stories & resources'}
for(const k of Object.keys(buckets))el(scopes,'option',k).value=k
for(const [id,name] of Object.entries(categories))el(cat,'option',name).value=id
const ids=Object.fromEntries(pages.map(p=>[p.id,p]))
let tab='issues',pos=0
function listRows(){
let q=term.value.toLowerCase().trim(),rows=pages.filter(p=>buckets[scopes.value](p)&&p.id.startsWith(cat.value)&&[p.id,p.name,p.old,p.target].join(' ').toLowerCase().includes(q))
$('#found').textContent=rows.length+' of 87 pages · '+scopes.value
let parent=$('#pageRows');parent.replaceChildren()
headerRow(parent,['Page','Decision','Source checks','Your review'])
for(const p of rows){
let l=el(parent,'div','','line'),name=el(l,'div')
el(name,'small',p.id+' · '+categories[p.id.split('-')[0]])
let b=el(name,'button',p.name,'open');b.onclick=()=>goPage(p)
el(l,'span',p.result,'pill '+p.result)
let status=el(l,'div',p.newTitle&&p.newDesc?'Metadata found':'Check metadata')
el(status,'small',p.id.startsWith('PTR-')?(p.id==='PTR-006'?'All partners → /about':'Updated All partners → /about#nzil-partners'):(facts[p.id].status||p.player))
el(l,'span',reviews[p.id]?.state||'Not reviewed','muted')
}
if(!rows.length)el(parent,'div','No matching pages. Try resetting the filters.','line')
}
function showTab(t,scroll=true){
tab=t;dir.hidden=false;viewer.hidden=true
dir.querySelectorAll('section').forEach(n=>n.hidden=n.id!==t)
dir.querySelectorAll('.switches button').forEach(n=>{n.classList.toggle('on',n.dataset.tab===t);n.setAttribute('aria-pressed',n.dataset.tab===t)})
if(t==='pages')listRows()
if(scroll)dir.querySelector('.switches').scrollIntoView()
}
function group(k){term.value='';cat.value='';scopes.value=k;showTab('pages')}
function goPage(p){
pos=window.scrollY;dir.hidden=true;viewer.hidden=false;mode=0;current=p;$('#search').value='';$('#filter').value='All pages';filter();window.scrollTo(0,0)
}
function back(){
if(location.hash)history.pushState(null,'',location.pathname+location.search+'#directory')
cols.replaceChildren();showTab(tab,false);window.scrollTo(0,pos)
}
function headerRow(parent,fields){let row=el(parent,'div','','line head');fields.forEach(s=>el(row,'span',s))}
function table(id,labels,rows){
let parent=$('#'+id+'Rows');headerRow(parent,labels)
for(let [title,desc,label,dest] of rows){let line=el(parent,'div','','line')
el(line,'b',title);el(line,'span',desc)
let slot=el(line,'div')
if(id==='result')el(slot,'span',label,'pill '+label.split(' ')[0])
if(dest){let b=el(slot,'button',id==='result'?'View pages →':label,id==='result'?'open':'');if(id==='result')b.style.display='block';b.onclick=()=>ids[dest]?goPage(ids[dest]):group(dest)}
else if(id!=='result')el(slot,'span',label,'pill Pending')
}}
table('issue',['Location','Completed edits','Open review'],[
['Ministerial Intervention','The Special directions link replaces the old manual URL. Destination verified.','VIS-021 →','VIS-021'],
['Seven partner pages','All seven top links point to the partner list on About. The local anchor matches.','Show 7 pages →','Partner links']])
for(const p of pages.filter(buckets['Partner links']).sort((a,b)=>a.id.localeCompare(b.id))){
  el($('#partnerShortcuts'),'button',p.name).onclick=()=>goPage(p)
}
for(const b of dir.querySelectorAll('[data-copy]'))b.onclick=async()=>{
  const value=document.getElementById(b.dataset.copy).textContent.trim(),label=b.textContent
  try{await navigator.clipboard.writeText(value);b.textContent='Copied';setTimeout(()=>b.textContent=label,1500)}
  catch{window.prompt('Copy this destination',value)}
}
table('result',['Check','Evidence','Status'],[
['H1 headings','87 of 87 local page bodies have exactly one H1.','Passed locally','All pages'],
['SEO titles and descriptions','67 of 87 pairs found. The other 20 need verification in GHL.','Review 20','Metadata'],
['Duplicate metadata','No duplicate titles or duplicate descriptions among the 67 available pairs.','Passed locally','Metadata found'],
['Image availability','158 of 158 distinct Webflow asset URLs returned HTTP 200 and an image content type.','Passed','Webflow files'],
['Image alternatives','446 image tags had alt attributes. 425 were empty. Check the meaningful images and leave decorative ones empty.','Review','Empty alt'],
['Vimeo recordings','37 of 37 IDs returned Vimeo metadata. Streaming and captions remain untested.','Passed metadata','Media'],
['Visa controls','15 of 15 configured players opened and closed the intended embed in local tests. Six other pages have static posters.','Passed locally','Visa players'],
['Webinar controls','Five of six worked in local tests. Employer Accreditation is awaiting production.','Pending','Webinars'],
['Partner websites','All eight external destinations returned 200 after any redirects. Seven return links verified locally and reported updated in GHL.','Passed external','Partner links'],
['Immigration sources','The original check found one 404. Its replacement returned 200 and is in the local draft.','Passed locally','VIS-021'],
['Visa directory','The local directory links to all 21 visa paths. Seven old bookmarks across six categories lack matching IDs in the draft.','Passed locally','STA-004'],
['Redirect mapping','All 18 old and proposed paths match the redirect list. Deployment and live testing are pending.','Prepared','Redirect']])
table('improve',['Area','Within the existing design','Pages'],[
['Metadata','Verify the title and description in the page settings for each unmatched draft.','Check 20 →','Metadata'],
['Contextual links','The 21 visa drafts all link back to /visas. Link relevant existing phrases to related guides and services.','Visa pages →','Visa pages'],
['Image text','Check the purpose of images with empty alt text before changing them.','Inspect pages →','Empty alt'],
['Search intent','Compare important queries with the final recording, transcript and written summary. Shorter copy is expected.','Review pages →','All pages'],['Search wording','Keep important terms in the existing headings and copy. Review the highest-value pages first.','Protect →','Protect'],
['Hosting','Confirm Webflow assets remain available after cutover or transfer them and update their URLs.','Affected pages →','Webflow files'],
['Video selection','Verify repeated or temporary films match the page topic and button label.','Shared IDs →','Shared recordings']])
table('live',['Check','Evidence to capture','Status'],[
['Updated links','After cutover, open Special directions from VIS-021 and test the All partners link on each of the seven profiles. Confirm that About scrolls to the partner section.'],['Canonical URLs','Inspect published HTML for one preferred production URL per indexable page.'],
['Meta robots','Check the rendered robots instructions and HTTP headers on the final domain.'],
['Video playback','Verify streaming, audio, captions and mobile controls.'],
['GA4 and GTM','Check consent, page views, hostnames and live event delivery.'],
['Contact forms','Test an authorised enquiry through confirmation and CRM delivery.'],
['301 redirects','Check each old address for one redirect to the intended 200 page.'],
['Core Web Vitals','Test rendered pages on mobile and desktop and monitor field data when available.']
].map(r=>[...r,'Pending']))
dir.querySelectorAll('[data-list]').forEach(b=>b.onclick=()=>group(b.dataset.list))
dir.querySelectorAll('[data-tab]').forEach(b=>b.onclick=()=>showTab(b.dataset.tab))
term.oninput=cat.onchange=scopes.onchange=listRows
$('#clear').onclick=()=>group('All pages')
$('#back').onclick=back
function route(){
let p=ids[location.hash.slice(1)]
if(p){if(!dir.hidden||p!==current)goPage(p)}
else if(!viewer.hidden){cols.replaceChildren();showTab(tab,false);window.scrollTo(0,pos)}
else showTab(tab,false)
}
window.onhashchange=route
route()




